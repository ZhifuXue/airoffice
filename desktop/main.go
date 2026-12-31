package main

import (
	"crypto/subtle"
	"embed"
	"encoding/base64"
	"encoding/json"
	"flag"
	"fmt"
	"io"
	"io/fs"
	"log"
	"net"
	"net/http"
	"net/url"
	"os"
	"os/exec"
	"os/signal"
	"path/filepath"
	"runtime"
	"strconv"
	"strings"
	"sync"
	"syscall"
	"time"
)

//go:embed all:embedded_web
var embeddedWeb embed.FS

const (
	maxSaveRequestBytes  = 160 * 1024 * 1024 // 160 MB ceiling for /api/native-save base64 JSON payloads
	maxSmallControlBytes = 1 * 1024 * 1024   // 1 MB ceiling for small JSON control endpoints
)

type saveRequest struct {
	Filename   string `json:"filename"`
	Base64Data string `json:"base64Data"`
	Path       string `json:"path,omitempty"`
}

// filterLaunchArgs strips macOS LaunchServices -psn_* arguments before Go's flag parser runs.
func filterLaunchArgs(args []string) []string {
	out := make([]string, 0, len(args))
	for _, a := range args {
		if strings.HasPrefix(a, "-psn_") {
			continue
		}
		out = append(out, a)
	}
	return out
}

// normalizeExternalOpenPath converts a POSIX path or file:// URL into a clean absolute existing file path.
func normalizeExternalOpenPath(raw string) (string, bool) {
	s := strings.TrimSpace(raw)
	if s == "" {
		return "", false
	}
	if strings.HasPrefix(strings.ToLower(s), "file://") {
		if u, err := url.Parse(s); err == nil && strings.EqualFold(u.Scheme, "file") {
			if p, uerr := url.PathUnescape(u.Path); uerr == nil && p != "" {
				s = p
				// Handle Windows file:///C:/foo -> C:/foo
				if runtime.GOOS == "windows" && len(s) >= 3 && s[0] == '/' && s[2] == ':' {
					s = s[1:]
				}
			}
		}
	}
	abs, err := filepath.Abs(s)
	if err != nil {
		abs = filepath.Clean(s)
	}
	st, err := os.Stat(abs)
	if err != nil || st.IsDir() {
		return "", false
	}
	return abs, true
}

func extractCLIFilePaths(args []string) []string {
	seen := make(map[string]bool)
	var out []string
	for _, raw := range args {
		if p, ok := normalizeExternalOpenPath(raw); ok && !seen[p] {
			seen[p] = true
			out = append(out, p)
		}
	}
	return out
}

type externalOpenQueue struct {
	mu       sync.Mutex
	paths    []string
	onQueued func(added []string)
}

func (q *externalOpenQueue) Enqueue(rawPaths []string) []string {
	valid := extractCLIFilePaths(rawPaths)
	if len(valid) == 0 {
		return nil
	}
	q.mu.Lock()
	existing := make(map[string]bool, len(q.paths))
	for _, p := range q.paths {
		existing[p] = true
	}
	added := make([]string, 0, len(valid))
	for _, p := range valid {
		if !existing[p] {
			existing[p] = true
			q.paths = append(q.paths, p)
			added = append(added, p)
		}
	}
	cb := q.onQueued
	q.mu.Unlock()
	if len(added) > 0 && cb != nil {
		cb(added)
	}
	return added
}

func (q *externalOpenQueue) Drain() []string {
	q.mu.Lock()
	if len(q.paths) == 0 {
		q.mu.Unlock()
		return []string{}
	}
	out := q.paths
	q.paths = nil
	q.mu.Unlock()
	return out
}

func isLoopbackHostname(host string) bool {
	h := strings.ToLower(strings.TrimSpace(host))
	if strings.HasPrefix(h, "[") && strings.HasSuffix(h, "]") {
		h = h[1 : len(h)-1]
	}
	return h == "127.0.0.1" || h == "localhost" || h == "::1"
}

// isAllowedLoopbackRequest defends every /api/* endpoint against cross-site browser CSRF
// and DNS-rebinding attacks from untrusted web pages open in the user's browser.
func isAllowedLoopbackRequest(r *http.Request) bool {
	if r == nil {
		return false
	}
	if rawHost := strings.TrimSpace(r.Host); rawHost != "" {
		h := rawHost
		if splitH, _, err := net.SplitHostPort(rawHost); err == nil {
			h = splitH
		}
		if !isLoopbackHostname(h) {
			return false
		}
	}
	if secSite := strings.ToLower(strings.TrimSpace(r.Header.Get("Sec-Fetch-Site"))); secSite == "cross-site" {
		return false
	}
	if origin := strings.TrimSpace(r.Header.Get("Origin")); origin != "" {
		u, err := url.Parse(origin)
		if err != nil || (u.Scheme != "http" && u.Scheme != "https") {
			return false
		}
		if !isLoopbackHostname(u.Hostname()) {
			return false
		}
	}
	return true
}

func withLoopbackSecurity(next http.Handler) http.Handler {
	return http.HandlerFunc(func(w http.ResponseWriter, r *http.Request) {
		if strings.HasPrefix(r.URL.Path, "/api/") && !isAllowedLoopbackRequest(r) {
			w.Header().Set("Content-Type", "application/json; charset=utf-8")
			w.WriteHeader(http.StatusForbidden)
			_ = json.NewEncoder(w).Encode(map[string]any{
				"ok":    false,
				"error": "forbidden cross-origin request",
			})
			return
		}
		next.ServeHTTP(w, r)
	})
}

func writeFileAtomic(destPath string, data []byte) error {
	clean := filepath.Clean(destPath)
	dir := filepath.Dir(clean)
	if err := os.MkdirAll(dir, 0o755); err != nil {
		return err
	}
	perm := os.FileMode(0o644)
	if st, err := os.Stat(clean); err == nil && !st.IsDir() {
		perm = st.Mode().Perm()
		if perm == 0 {
			perm = 0o644
		}
	}
	tmp, err := os.CreateTemp(dir, ".airoffice-save-*")
	if err != nil {
		return os.WriteFile(clean, data, perm)
	}
	tmpName := tmp.Name()
	if _, err := tmp.Write(data); err != nil {
		_ = tmp.Close()
		_ = os.Remove(tmpName)
		return err
	}
	_ = tmp.Chmod(perm)
	if err := tmp.Close(); err != nil {
		_ = os.Remove(tmpName)
		return err
	}
	if err := os.Rename(tmpName, clean); err != nil {
		_ = os.Remove(tmpName)
		return os.WriteFile(clean, data, perm)
	}
	return nil
}

func main() {
	fsFlags := flag.NewFlagSet(os.Args[0], flag.ContinueOnError)
	showVersion := fsFlags.Bool("version", false, "Print AirOffice Desktop version")
	headlessCheck := fsFlags.Bool("headless-check", false, "Verify embedded offline engine and exit 0")
	serveOnly := fsFlags.Bool("serve-only", false, "Serve local desktop API without opening native GUI (for automated testing)")
	registerDefaultApps := fsFlags.Bool("register-default-apps", false, "Register AirOffice as default opener for Office, PDF, Markdown & data documents and exit")
	_ = fsFlags.Parse(filterLaunchArgs(os.Args[1:]))
	cliFiles := extractCLIFilePaths(fsFlags.Args())

	if *showVersion {
		fmt.Printf("AirOffice (轻氧办公) Native Desktop v%s (%s/%s)\n", AppVersion, runtime.GOOS, runtime.GOARCH)
		return
	}

	homeDir, _ := os.UserHomeDir()
	defaultDocsDir := filepath.Join(homeDir, "Documents")
	appDataDir := filepath.Join(homeDir, ".airoffice")
	_ = os.MkdirAll(appDataDir, 0o755)

	if *registerDefaultApps {
		count, msg, regErr := applyDefaultFileAssociationsNow(appDataDir)
		if regErr != nil {
			log.Fatalf("default file association failed: %v", regErr)
		}
		fmt.Printf("OK: %s (count=%d)\n", msg, count)
		return
	}

	webRoot, err := fs.Sub(embeddedWeb, "embedded_web")
	if err != nil {
		log.Fatalf("failed to mount embedded offline assets: %v", err)
	}

	// If launched via OS "Open With" / double-click with file argument(s) while AirOffice is already running,
	// hand off those files securely to the active instance (opens in a new tab without closing unsaved work!).
	if len(cliFiles) > 0 && !*headlessCheck && !*serveOnly {
		if tryHandoffFilesToRunningInstance(appDataDir, cliFiles) {
			return
		}
	}

	// Automatically claim default document file associations once per install / executable path
	if !*headlessCheck && !*serveOnly {
		go ensureDefaultFileAssociationsOnFirstRun(appDataDir)
	}

	bigExcel := NewBigExcelEngine(appDataDir)
	bigText := NewBigTextEngine()

	type recentPathEntry struct {
		Path     string `json:"path"`
		Filename string `json:"filename"`
		OpenedAt int64  `json:"openedAt"`
	}

	// Persistent registry of paths explicitly chosen by the user via OS Open/Save dialogs.
	// Reloaded from ~/.airoffice/recent_paths.json and ~/.airoffice/workspace_state.json on startup
	// so Recent Files and open tabs restore in 1 click across restarts and updates!
	recentStorePath := filepath.Join(appDataDir, "recent_paths.json")
	workspaceStore := NewWorkspaceStore(appDataDir)
	var allowedMu sync.RWMutex
	allowedPaths := make(map[string]bool)
	var recentEntries []recentPathEntry

	saveRecentLocked := func() {
		snapshot := make([]recentPathEntry, len(recentEntries))
		copy(snapshot, recentEntries)
		if data, merr := json.MarshalIndent(snapshot, "", "  "); merr == nil {
			tmp := recentStorePath + ".tmp"
			if os.WriteFile(tmp, data, 0o600) == nil {
				_ = os.Rename(tmp, recentStorePath)
			}
		}
	}

	if rawRecent, rerr := os.ReadFile(recentStorePath); rerr == nil {
		var loaded []recentPathEntry
		if json.Unmarshal(rawRecent, &loaded) == nil {
			for _, item := range loaded {
				clean := filepath.Clean(strings.TrimSpace(item.Path))
				if clean == "" || clean == "." {
					continue
				}
				if st, serr := os.Stat(clean); serr == nil && !st.IsDir() {
					allowedPaths[clean] = true
					if item.Filename == "" {
						item.Filename = filepath.Base(clean)
					}
					item.Path = clean
					recentEntries = append(recentEntries, item)
					if len(recentEntries) >= 30 {
						break
					}
				}
			}
		}
	}

	for _, wsPath := range workspaceStore.Load() {
		if !allowedPaths[wsPath] {
			allowedPaths[wsPath] = true
			if len(recentEntries) < 30 {
				recentEntries = append(recentEntries, recentPathEntry{
					Path:     wsPath,
					Filename: filepath.Base(wsPath),
					OpenedAt: time.Now().UnixMilli(),
				})
			}
		}
	}

	registerAllowedPath := func(p string) string {
		if strings.TrimSpace(p) == "" {
			return ""
		}
		clean := filepath.Clean(p)
		allowedMu.Lock()
		allowedPaths[clean] = true
		filtered := make([]recentPathEntry, 0, len(recentEntries)+1)
		filtered = append(filtered, recentPathEntry{
			Path:     clean,
			Filename: filepath.Base(clean),
			OpenedAt: time.Now().UnixMilli(),
		})
		for _, item := range recentEntries {
			if item.Path != clean {
				filtered = append(filtered, item)
				if len(filtered) >= 30 {
					break
				}
			}
		}
		recentEntries = filtered
		saveRecentLocked()
		allowedMu.Unlock()
		return clean
	}
	isPathAllowed := func(p string) (string, bool) {
		if strings.TrimSpace(p) == "" {
			return "", false
		}
		clean := filepath.Clean(p)
		allowedMu.RLock()
		ok := allowedPaths[clean]
		allowedMu.RUnlock()
		return clean, ok
	}

	serveLocalFileRaw := func(w http.ResponseWriter, chosenPath string) {
		chosenPath = registerAllowedPath(chosenPath)
		stat, statErr := os.Stat(chosenPath)
		if statErr != nil {
			w.Header().Set("X-AirOffice-Status", "error")
			w.Header().Set("Content-Type", "text/plain; charset=utf-8")
			w.WriteHeader(http.StatusNotFound)
			_, _ = w.Write([]byte("文件不存在或无法读取: " + statErr.Error()))
			return
		}

		// Multi-million-row XLSX/CSV/TSV fast-path: stream-index straight from disk with ~8 bytes/row RAM!
		if _, isBigFmt := isBigSpreadsheetPath(chosenPath); isBigFmt && stat.Size() > bigExcelThresholdBytes {
			meta, idxErr := bigExcel.OpenFile(chosenPath)
			if idxErr != nil {
				w.Header().Set("X-AirOffice-Status", "error")
				w.Header().Set("Content-Type", "text/plain; charset=utf-8")
				w.WriteHeader(http.StatusInternalServerError)
				_, _ = w.Write([]byte("大表格流式解析失败: " + idxErr.Error()))
				return
			}
			w.Header().Set("X-AirOffice-Status", "bigsheet")
			w.Header().Set("X-AirOffice-Filename", url.PathEscape(filepath.Base(chosenPath)))
			w.Header().Set("X-AirOffice-Path", url.PathEscape(chosenPath))
			w.Header().Set("Content-Type", "application/json; charset=utf-8")
			_ = json.NewEncoder(w).Encode(meta)
			return
		}

		// Multi-million-line SQL/LOG/TXT/JSONL/MD/CONF fast-path: stream-index straight from disk!
		if _, isBigTxt := isBigTextPath(chosenPath); isBigTxt && stat.Size() > bigTextThresholdBytes {
			meta, idxErr := bigText.OpenFile(chosenPath)
			if idxErr != nil {
				w.Header().Set("X-AirOffice-Status", "error")
				w.Header().Set("Content-Type", "text/plain; charset=utf-8")
				w.WriteHeader(http.StatusInternalServerError)
				_, _ = w.Write([]byte("超大文本流式解析失败: " + idxErr.Error()))
				return
			}
			w.Header().Set("X-AirOffice-Status", "bigtext")
			w.Header().Set("X-AirOffice-Filename", url.PathEscape(filepath.Base(chosenPath)))
			w.Header().Set("X-AirOffice-Path", url.PathEscape(chosenPath))
			w.Header().Set("Content-Type", "application/json; charset=utf-8")
			_ = json.NewEncoder(w).Encode(meta)
			return
		}

		f, openErr := os.Open(chosenPath)
		if openErr != nil {
			w.Header().Set("X-AirOffice-Status", "error")
			w.Header().Set("Content-Type", "text/plain; charset=utf-8")
			w.WriteHeader(http.StatusInternalServerError)
			_, _ = w.Write([]byte(openErr.Error()))
			return
		}
		defer f.Close()
		w.Header().Set("X-AirOffice-Status", "ok")
		w.Header().Set("X-AirOffice-Filename", url.PathEscape(filepath.Base(chosenPath)))
		w.Header().Set("X-AirOffice-Path", url.PathEscape(chosenPath))
		w.Header().Set("Content-Type", "application/octet-stream")
		_, _ = io.Copy(w, f)
	}

	shutdownApp := func() {
		bigExcel.CloseAll()
		bigText.CloseAll()
		closePlatformNativeWindow()
		clearRunningInstance()
		time.Sleep(150 * time.Millisecond)
		os.Exit(0)
	}

	updMgr := NewUpdateManager(appDataDir, shutdownApp)
	if !*headlessCheck && !*serveOnly {
		initInstanceTracking(appDataDir)
		defer func() {
			bigExcel.CloseAll()
			bigText.CloseAll()
			closePlatformNativeWindow()
			clearRunningInstance()
		}()
		sigCh := make(chan os.Signal, 1)
		signal.Notify(sigCh, os.Interrupt, syscall.SIGTERM)
		go func() {
			<-sigCh
			shutdownApp()
		}()
		updMgr.StartHourlyAutoCheck(time.Hour)
	}

	mux := http.NewServeMux()
	mux.HandleFunc("/api/health", func(w http.ResponseWriter, r *http.Request) {
		w.Header().Set("Content-Type", "application/json; charset=utf-8")
		_ = json.NewEncoder(w).Encode(map[string]any{
			"app":             "AirOffice (轻氧办公)",
			"version":         AppVersion,
			"platform":        runtime.GOOS + "/" + runtime.GOARCH,
			"isNativeDesktop": true,
			"offline":         true,
			"status":          "ok",
		})
	})

	mux.HandleFunc("/api/desktop-info", func(w http.ResponseWriter, r *http.Request) {
		w.Header().Set("Content-Type", "application/json; charset=utf-8")
		st := updMgr.Status()
		_ = json.NewEncoder(w).Encode(map[string]any{
			"isNativeDesktop":   true,
			"workspaceApi":      true,
			"revealApi":         true,
			"os":                runtime.GOOS,
			"arch":              runtime.GOARCH,
			"version":           AppVersion,
			"buildTimestamp":    st.LocalBuildTimestamp,
			"defaultDir":        defaultDocsDir,
			"updateCacheBytes":  st.UpdateCacheBytes,
			"cleanedItemsTotal": st.CleanedItemsTotal,
			"cleanedBytesTotal": st.CleanedBytesTotal,
		})
	})

	mux.HandleFunc("/api/update/status", func(w http.ResponseWriter, r *http.Request) {
		w.Header().Set("Content-Type", "application/json; charset=utf-8")
		_ = json.NewEncoder(w).Encode(updMgr.Status())
	})

	mux.HandleFunc("/api/update/check", func(w http.ResponseWriter, r *http.Request) {
		w.Header().Set("Content-Type", "application/json; charset=utf-8")
		st, _ := updMgr.CheckNow("")
		if st.HasUpdate && st.DownloadState != "ready" {
			go updMgr.PreDownloadInBackground()
		}
		_ = json.NewEncoder(w).Encode(st)
	})

	mux.HandleFunc("/api/update/predownload", func(w http.ResponseWriter, r *http.Request) {
		w.Header().Set("Content-Type", "application/json; charset=utf-8")
		if r.Method != http.MethodPost {
			http.Error(w, "method not allowed", http.StatusMethodNotAllowed)
			return
		}
		st := updMgr.Status()
		if st.LatestManifest == nil {
			st, _ = updMgr.CheckNow("")
		}
		if st.HasUpdate && st.DownloadState != "ready" && st.DownloadState != "downloading" {
			go updMgr.PreDownloadInBackground()
		}
		_ = json.NewEncoder(w).Encode(updMgr.Status())
	})

	mux.HandleFunc("/api/update/defer-on-quit", func(w http.ResponseWriter, r *http.Request) {
		w.Header().Set("Content-Type", "application/json; charset=utf-8")
		if r.Method != http.MethodPost {
			http.Error(w, "method not allowed", http.StatusMethodNotAllowed)
			return
		}
		r.Body = http.MaxBytesReader(w, r.Body, maxSmallControlBytes)
		var req struct {
			Enabled bool `json:"enabled"`
		}
		if err := json.NewDecoder(r.Body).Decode(&req); err != nil {
			req.Enabled = true
		}
		st := updMgr.SetApplyOnQuit(req.Enabled)
		_ = json.NewEncoder(w).Encode(st)
	})

	mux.HandleFunc("/api/update/seamless", func(w http.ResponseWriter, r *http.Request) {
		w.Header().Set("Content-Type", "application/json; charset=utf-8")
		if r.Method != http.MethodPost {
			http.Error(w, "method not allowed", http.StatusMethodNotAllowed)
			return
		}
		stBefore, err := updMgr.DownloadPackage("")
		if err != nil {
			_ = json.NewEncoder(w).Encode(map[string]any{"ok": false, "error": err.Error(), "status": updMgr.Status()})
			return
		}
		targetVer := ""
		if stBefore.LatestManifest != nil {
			targetVer = stBefore.LatestManifest.Version
		}
		_ = workspaceStore.StampPostUpdateNotice(AppVersion, targetVer)
		res, err := updMgr.Apply(false)
		if err != nil {
			_ = json.NewEncoder(w).Encode(map[string]any{"ok": false, "error": err.Error(), "status": updMgr.Status()})
			return
		}
		_ = json.NewEncoder(w).Encode(res)
	})

	mux.HandleFunc("/api/update/cleanup", func(w http.ResponseWriter, r *http.Request) {
		w.Header().Set("Content-Type", "application/json; charset=utf-8")
		removed, freed := updMgr.CleanupStaleArtifacts()
		_ = json.NewEncoder(w).Encode(map[string]any{
			"ok":               true,
			"removed":          removed,
			"freedBytes":       freed,
			"updateCacheBytes": updMgr.Status().UpdateCacheBytes,
		})
	})

	// Disk-persisted full workspace state (~/.airoffice/workspace_state.json) — survives restarts & updates 100%!
	mux.HandleFunc("/api/workspace-state", func(w http.ResponseWriter, r *http.Request) {
		w.Header().Set("Content-Type", "application/json; charset=utf-8")
		if r.Method == http.MethodGet {
			allowedMu.RLock()
			snapshot := make([]recentPathEntry, len(recentEntries))
			copy(snapshot, recentEntries)
			allowedMu.RUnlock()
			validDisk := make([]recentPathEntry, 0, len(snapshot))
			for _, item := range snapshot {
				if st, serr := os.Stat(item.Path); serr == nil && !st.IsDir() {
					validDisk = append(validDisk, item)
				}
			}
			var stateVal any = nil
			if raw := workspaceStore.GetRaw(); len(raw) > 0 {
				stateVal = raw
			}
			_ = json.NewEncoder(w).Encode(map[string]any{
				"ok":              true,
				"state":           stateVal,
				"recentDiskPaths": validDisk,
			})
			return
		}
		if r.Method != http.MethodPost {
			http.Error(w, "method not allowed", http.StatusMethodNotAllowed)
			return
		}
		body, err := io.ReadAll(io.LimitReader(r.Body, maxWorkspaceStateBytes+1))
		if err != nil {
			_ = json.NewEncoder(w).Encode(map[string]any{"ok": false, "error": err.Error()})
			return
		}
		paths, saveErr := workspaceStore.Save(body)
		if saveErr != nil {
			_ = json.NewEncoder(w).Encode(map[string]any{"ok": false, "error": saveErr.Error()})
			return
		}
		if len(paths) > 0 {
			allowedMu.Lock()
			added := false
			for _, p := range paths {
				if !allowedPaths[p] {
					allowedPaths[p] = true
					if len(recentEntries) < 30 {
						recentEntries = append(recentEntries, recentPathEntry{
							Path:     p,
							Filename: filepath.Base(p),
							OpenedAt: time.Now().UnixMilli(),
						})
						added = true
					}
				}
			}
			if added {
				saveRecentLocked()
			}
			allowedMu.Unlock()
		}
		_ = json.NewEncoder(w).Encode(map[string]any{"ok": true})
	})

	mux.HandleFunc("/api/workspace-state/clear-notice", func(w http.ResponseWriter, r *http.Request) {
		w.Header().Set("Content-Type", "application/json; charset=utf-8")
		if r.Method != http.MethodPost {
			http.Error(w, "method not allowed", http.StatusMethodNotAllowed)
			return
		}
		_ = workspaceStore.ClearPostUpdateNotice()
		_ = json.NewEncoder(w).Encode(map[string]any{"ok": true})
	})

	mux.HandleFunc("/api/native-save", func(w http.ResponseWriter, r *http.Request) {
		w.Header().Set("Content-Type", "application/json; charset=utf-8")
		if r.Method != http.MethodPost {
			http.Error(w, "method not allowed", http.StatusMethodNotAllowed)
			return
		}
		r.Body = http.MaxBytesReader(w, r.Body, maxSaveRequestBytes)
		var req saveRequest
		if err := json.NewDecoder(r.Body).Decode(&req); err != nil {
			_ = json.NewEncoder(w).Encode(map[string]any{"ok": false, "error": err.Error()})
			return
		}
		rawBytes, err := base64.StdEncoding.DecodeString(req.Base64Data)
		if err != nil {
			_ = json.NewEncoder(w).Encode(map[string]any{"ok": false, "error": "invalid base64 payload"})
			return
		}
		safeBase := filepath.Base(strings.TrimSpace(req.Filename))
		if safeBase == "" || safeBase == "." || safeBase == string(filepath.Separator) {
			safeBase = "Untitled.docx"
		}
		chosenPath, canceled, err := platformSaveFileDialog(safeBase, defaultDocsDir)
		if canceled {
			_ = json.NewEncoder(w).Encode(map[string]any{"ok": false, "canceled": true})
			return
		}
		if err != nil || chosenPath == "" {
			// Fallback directly to ~/Documents/<safeBase>
			_ = os.MkdirAll(defaultDocsDir, 0o755)
			chosenPath = filepath.Join(defaultDocsDir, safeBase)
		}
		if writeErr := writeFileAtomic(chosenPath, rawBytes); writeErr != nil {
			_ = json.NewEncoder(w).Encode(map[string]any{"ok": false, "error": writeErr.Error()})
			return
		}
		chosenPath = registerAllowedPath(chosenPath)
		_ = json.NewEncoder(w).Encode(map[string]any{
			"ok":        true,
			"savedPath": chosenPath,
			"bytes":     len(rawBytes),
		})
	})

	// Direct in-place save (Cmd+S) ONLY to a user-approved path opened/saved during this session
	mux.HandleFunc("/api/native-save-direct", func(w http.ResponseWriter, r *http.Request) {
		w.Header().Set("Content-Type", "application/json; charset=utf-8")
		if r.Method != http.MethodPost {
			http.Error(w, "method not allowed", http.StatusMethodNotAllowed)
			return
		}
		r.Body = http.MaxBytesReader(w, r.Body, maxSaveRequestBytes)
		var req saveRequest
		if err := json.NewDecoder(r.Body).Decode(&req); err != nil {
			_ = json.NewEncoder(w).Encode(map[string]any{"ok": false, "error": err.Error()})
			return
		}
		cleanPath, ok := isPathAllowed(req.Path)
		if !ok {
			_ = json.NewEncoder(w).Encode(map[string]any{"ok": false, "needsDialog": true, "error": "path not authorized for direct save"})
			return
		}
		rawBytes, err := base64.StdEncoding.DecodeString(req.Base64Data)
		if err != nil {
			_ = json.NewEncoder(w).Encode(map[string]any{"ok": false, "error": "invalid base64 payload"})
			return
		}
		if writeErr := writeFileAtomic(cleanPath, rawBytes); writeErr != nil {
			_ = json.NewEncoder(w).Encode(map[string]any{"ok": false, "error": writeErr.Error()})
			return
		}
		_ = json.NewEncoder(w).Encode(map[string]any{
			"ok":        true,
			"savedPath": cleanPath,
			"bytes":     len(rawBytes),
		})
	})

	mux.HandleFunc("/api/native-open", func(w http.ResponseWriter, r *http.Request) {
		w.Header().Set("Content-Type", "application/json; charset=utf-8")
		chosenPath, canceled, err := platformOpenFileDialog(defaultDocsDir)
		if canceled {
			_ = json.NewEncoder(w).Encode(map[string]any{"ok": false, "canceled": true})
			return
		}
		if err != nil || chosenPath == "" {
			msg := "未选择文件"
			if err != nil {
				msg = err.Error()
			}
			_ = json.NewEncoder(w).Encode(map[string]any{"ok": false, "canceled": false, "error": msg})
			return
		}
		data, readErr := os.ReadFile(chosenPath)
		if readErr != nil {
			_ = json.NewEncoder(w).Encode(map[string]any{"ok": false, "error": readErr.Error()})
			return
		}
		chosenPath = registerAllowedPath(chosenPath)
		_ = json.NewEncoder(w).Encode(map[string]any{
			"ok":         true,
			"filename":   filepath.Base(chosenPath),
			"fullPath":   chosenPath,
			"base64Data": base64.StdEncoding.EncodeToString(data),
		})
	})

	// High-speed zero-copy binary file opener + automatic streaming BigExcelEngine & BigTextEngine!
	mux.HandleFunc("/api/native-open-raw", func(w http.ResponseWriter, r *http.Request) {
		chosenPath, canceled, err := platformOpenFileDialog(defaultDocsDir)
		if canceled {
			w.Header().Set("X-AirOffice-Status", "canceled")
			w.WriteHeader(http.StatusNoContent)
			return
		}
		if err != nil || chosenPath == "" {
			msg := "未选择文件"
			if err != nil {
				msg = err.Error()
			}
			w.Header().Set("X-AirOffice-Status", "error")
			w.Header().Set("Content-Type", "text/plain; charset=utf-8")
			w.WriteHeader(http.StatusBadRequest)
			_, _ = w.Write([]byte(msg))
			return
		}
		serveLocalFileRaw(w, chosenPath)
	})

	// Native multi-file selection endpoint: returns authorized paths so frontend opens each into its own tab
	mux.HandleFunc("/api/native-open-multi", func(w http.ResponseWriter, r *http.Request) {
		w.Header().Set("Content-Type", "application/json; charset=utf-8")
		chosenPaths, canceled, err := platformOpenFilesDialog(defaultDocsDir)
		if canceled {
			_ = json.NewEncoder(w).Encode(map[string]any{"ok": false, "canceled": true, "paths": []string{}})
			return
		}
		if err != nil || len(chosenPaths) == 0 {
			msg := "未选择文件"
			if err != nil {
				msg = err.Error()
			}
			_ = json.NewEncoder(w).Encode(map[string]any{"ok": false, "canceled": false, "error": msg, "paths": []string{}})
			return
		}
		registered := make([]string, 0, len(chosenPaths))
		for _, p := range chosenPaths {
			if clean := registerAllowedPath(p); clean != "" {
				registered = append(registered, clean)
			}
		}
		_ = json.NewEncoder(w).Encode(map[string]any{"ok": true, "canceled": false, "paths": registered})
	})

	// Reopen a recently opened/saved path authorized in this session
	mux.HandleFunc("/api/native-open-path", func(w http.ResponseWriter, r *http.Request) {
		if r.Method != http.MethodPost {
			http.Error(w, "method not allowed", http.StatusMethodNotAllowed)
			return
		}
		r.Body = http.MaxBytesReader(w, r.Body, maxSmallControlBytes)
		var req struct {
			Path string `json:"path"`
		}
		if err := json.NewDecoder(r.Body).Decode(&req); err != nil {
			w.Header().Set("X-AirOffice-Status", "error")
			w.WriteHeader(http.StatusBadRequest)
			_, _ = w.Write([]byte(err.Error()))
			return
		}
		cleanPath, ok := isPathAllowed(req.Path)
		if !ok {
			w.Header().Set("X-AirOffice-Status", "needs-dialog")
			w.WriteHeader(http.StatusForbidden)
			_, _ = w.Write([]byte("请通过打开对话框重新授权该本地文件"))
			return
		}
		serveLocalFileRaw(w, cleanPath)
	})

	handoffToken := generateHandoffToken()
	pendingOpens := &externalOpenQueue{
		onQueued: func(added []string) {
			for _, p := range added {
				registerAllowedPath(p)
			}
			notifyPlatformPendingFiles()
		},
	}
	setPlatformOpenFilesHook(func(paths []string) {
		pendingOpens.Enqueue(paths)
	})
	if len(cliFiles) > 0 {
		pendingOpens.Enqueue(cliFiles)
	}

	// Drain OS-launched file paths (macOS Finder double-click / Open With / Dock drop, Windows/Linux CLI args)
	mux.HandleFunc("/api/native-pending-files", func(w http.ResponseWriter, r *http.Request) {
		w.Header().Set("Content-Type", "application/json; charset=utf-8")
		if r.Method != http.MethodGet && r.Method != http.MethodPost {
			http.Error(w, "method not allowed", http.StatusMethodNotAllowed)
			return
		}
		paths := pendingOpens.Drain()
		_ = json.NewEncoder(w).Encode(map[string]any{"ok": true, "paths": paths})
	})

	// Secure single-instance handoff endpoint: requires the 0600 per-launch token from running-instance.json
	mux.HandleFunc("/api/native-handoff-open", func(w http.ResponseWriter, r *http.Request) {
		w.Header().Set("Content-Type", "application/json; charset=utf-8")
		if r.Method != http.MethodPost {
			http.Error(w, "method not allowed", http.StatusMethodNotAllowed)
			return
		}
		gotTok := strings.TrimSpace(r.Header.Get("X-AirOffice-Handoff"))
		if gotTok == "" || subtle.ConstantTimeCompare([]byte(gotTok), []byte(handoffToken)) != 1 {
			w.WriteHeader(http.StatusForbidden)
			_ = json.NewEncoder(w).Encode(map[string]any{"ok": false, "error": "invalid handoff token"})
			return
		}
		r.Body = http.MaxBytesReader(w, r.Body, maxSmallControlBytes)
		var req struct {
			Paths []string `json:"paths"`
		}
		if err := json.NewDecoder(r.Body).Decode(&req); err != nil {
			w.WriteHeader(http.StatusBadRequest)
			_ = json.NewEncoder(w).Encode(map[string]any{"ok": false, "error": err.Error()})
			return
		}
		added := pendingOpens.Enqueue(req.Paths)
		_ = json.NewEncoder(w).Encode(map[string]any{"ok": true, "queued": len(added)})
	})

	// Re-apply OS default file-type associations on demand (macOS LaunchServices / Windows HKCU / Linux xdg-mime)
	mux.HandleFunc("/api/native-set-default-apps", func(w http.ResponseWriter, r *http.Request) {
		w.Header().Set("Content-Type", "application/json; charset=utf-8")
		if r.Method != http.MethodPost {
			http.Error(w, "method not allowed", http.StatusMethodNotAllowed)
			return
		}
		count, msg, err := applyDefaultFileAssociationsNow(appDataDir)
		if err != nil {
			_ = json.NewEncoder(w).Encode(map[string]any{"ok": false, "count": count, "error": err.Error()})
			return
		}
		_ = json.NewEncoder(w).Encode(map[string]any{"ok": true, "count": count, "message": msg})
	})

	// Return disk-persisted recently opened/saved files (filtered to files that still exist on disk)
	mux.HandleFunc("/api/native-recent", func(w http.ResponseWriter, r *http.Request) {
		w.Header().Set("Content-Type", "application/json; charset=utf-8")
		allowedMu.RLock()
		snapshot := make([]recentPathEntry, len(recentEntries))
		copy(snapshot, recentEntries)
		allowedMu.RUnlock()

		valid := make([]recentPathEntry, 0, len(snapshot))
		for _, item := range snapshot {
			if st, serr := os.Stat(item.Path); serr == nil && !st.IsDir() {
				valid = append(valid, item)
			}
		}
		_ = json.NewEncoder(w).Encode(map[string]any{"ok": true, "items": valid})
	})

	mux.HandleFunc("/api/native-recent/remove", func(w http.ResponseWriter, r *http.Request) {
		w.Header().Set("Content-Type", "application/json; charset=utf-8")
		if r.Method != http.MethodPost {
			http.Error(w, "method not allowed", http.StatusMethodNotAllowed)
			return
		}
		r.Body = http.MaxBytesReader(w, r.Body, maxSmallControlBytes)
		var req struct {
			Path     string `json:"path"`
			ClearAll bool   `json:"clearAll"`
		}
		if err := json.NewDecoder(r.Body).Decode(&req); err != nil {
			_ = json.NewEncoder(w).Encode(map[string]any{"ok": false, "error": err.Error()})
			return
		}
		allowedMu.Lock()
		if req.ClearAll {
			recentEntries = nil
			allowedPaths = make(map[string]bool)
		} else if clean := filepath.Clean(strings.TrimSpace(req.Path)); clean != "" && clean != "." {
			kept := make([]recentPathEntry, 0, len(recentEntries))
			for _, item := range recentEntries {
				if item.Path != clean {
					kept = append(kept, item)
				}
			}
			recentEntries = kept
			delete(allowedPaths, clean)
		}
		saveRecentLocked()
		allowedMu.Unlock()
		_ = json.NewEncoder(w).Encode(map[string]any{"ok": true})
	})

	// Reveal an authorized local document in macOS Finder / Windows Explorer / Linux file manager
	mux.HandleFunc("/api/native-reveal", func(w http.ResponseWriter, r *http.Request) {
		w.Header().Set("Content-Type", "application/json; charset=utf-8")
		if r.Method != http.MethodPost {
			http.Error(w, "method not allowed", http.StatusMethodNotAllowed)
			return
		}
		r.Body = http.MaxBytesReader(w, r.Body, maxSmallControlBytes)
		var req struct {
			Path string `json:"path"`
		}
		if err := json.NewDecoder(r.Body).Decode(&req); err != nil {
			w.WriteHeader(http.StatusBadRequest)
			_ = json.NewEncoder(w).Encode(map[string]any{"ok": false, "error": err.Error()})
			return
		}
		cleanPath, ok := isPathAllowed(req.Path)
		if !ok {
			w.WriteHeader(http.StatusForbidden)
			_ = json.NewEncoder(w).Encode(map[string]any{"ok": false, "error": "仅支持定位已打开或已授权的本地文件"})
			return
		}
		if _, err := os.Stat(cleanPath); err != nil {
			w.WriteHeader(http.StatusNotFound)
			_ = json.NewEncoder(w).Encode(map[string]any{"ok": false, "error": "磁盘文件不存在或已被移动"})
			return
		}
		var cmd *exec.Cmd
		switch runtime.GOOS {
		case "darwin":
			cmd = exec.Command("open", "-R", cleanPath)
		case "windows":
			cmd = exec.Command("explorer", "/select,"+cleanPath)
		default:
			cmd = exec.Command("xdg-open", filepath.Dir(cleanPath))
		}
		if err := cmd.Start(); err != nil {
			w.WriteHeader(http.StatusInternalServerError)
			_ = json.NewEncoder(w).Encode(map[string]any{"ok": false, "error": err.Error()})
			return
		}
		go func() {
			_ = cmd.Wait()
		}()
		_ = json.NewEncoder(w).Encode(map[string]any{"ok": true, "path": cleanPath})
	})

	// Multi-million-line streaming text/SQL/log page & search endpoint
	mux.HandleFunc("/api/bigtext/page", func(w http.ResponseWriter, r *http.Request) {
		w.Header().Set("Content-Type", "application/json; charset=utf-8")
		q := r.URL.Query()
		sid := q.Get("session")
		startLine, _ := strconv.Atoi(q.Get("start"))
		limit, _ := strconv.Atoi(q.Get("limit"))
		if limit <= 0 {
			limit = 200
		}
		search := q.Get("q")
		resp, err := bigText.ReadPage(sid, startLine, limit, search)
		if err != nil {
			_ = json.NewEncoder(w).Encode(map[string]any{"ok": false, "error": err.Error()})
			return
		}
		_ = json.NewEncoder(w).Encode(resp)
	})

	// Multi-million-row disk-backed spreadsheet page / edit / sql / export endpoints
	mux.HandleFunc("/api/bigsheet/page", func(w http.ResponseWriter, r *http.Request) {
		w.Header().Set("Content-Type", "application/json; charset=utf-8")
		q := r.URL.Query()
		sid := q.Get("session")
		sheetIdx, _ := strconv.Atoi(q.Get("sheet"))
		startRow, _ := strconv.Atoi(q.Get("start"))
		limit, _ := strconv.Atoi(q.Get("limit"))
		if limit <= 0 {
			limit = 150
		}
		search := q.Get("q")
		resp, err := bigExcel.ReadPage(sid, sheetIdx, startRow, limit, search)
		if err != nil {
			_ = json.NewEncoder(w).Encode(map[string]any{"ok": false, "error": err.Error()})
			return
		}
		_ = json.NewEncoder(w).Encode(resp)
	})

	mux.HandleFunc("/api/bigsheet/sql", func(w http.ResponseWriter, r *http.Request) {
		w.Header().Set("Content-Type", "application/json; charset=utf-8")
		if r.Method != http.MethodPost {
			http.Error(w, "method not allowed", http.StatusMethodNotAllowed)
			return
		}
		r.Body = http.MaxBytesReader(w, r.Body, maxSmallControlBytes)
		var req struct {
			SessionID string `json:"sessionId"`
			SheetIdx  int    `json:"sheetIdx"`
			SQL       string `json:"sql"`
		}
		if err := json.NewDecoder(r.Body).Decode(&req); err != nil {
			_ = json.NewEncoder(w).Encode(map[string]any{"ok": false, "error": err.Error()})
			return
		}
		resp, err := bigExcel.QuerySQL(req.SessionID, req.SheetIdx, req.SQL)
		if err != nil {
			_ = json.NewEncoder(w).Encode(map[string]any{"ok": false, "error": err.Error()})
			return
		}
		_ = json.NewEncoder(w).Encode(resp)
	})

	mux.HandleFunc("/api/bigsheet/edit", func(w http.ResponseWriter, r *http.Request) {
		w.Header().Set("Content-Type", "application/json; charset=utf-8")
		if r.Method != http.MethodPost {
			http.Error(w, "method not allowed", http.StatusMethodNotAllowed)
			return
		}
		r.Body = http.MaxBytesReader(w, r.Body, maxSmallControlBytes)
		var req struct {
			SessionID string `json:"sessionId"`
			SheetIdx  int    `json:"sheetIdx"`
			Row       int    `json:"row"`
			Col       int    `json:"col"`
			Value     string `json:"value"`
		}
		if err := json.NewDecoder(r.Body).Decode(&req); err != nil {
			_ = json.NewEncoder(w).Encode(map[string]any{"ok": false, "error": err.Error()})
			return
		}
		if err := bigExcel.SetCellEdit(req.SessionID, req.SheetIdx, req.Row, req.Col, req.Value); err != nil {
			_ = json.NewEncoder(w).Encode(map[string]any{"ok": false, "error": err.Error()})
			return
		}
		_ = json.NewEncoder(w).Encode(map[string]any{"ok": true})
	})

	mux.HandleFunc("/api/bigsheet/export-csv", func(w http.ResponseWriter, r *http.Request) {
		w.Header().Set("Content-Type", "application/json; charset=utf-8")
		if r.Method != http.MethodPost {
			http.Error(w, "method not allowed", http.StatusMethodNotAllowed)
			return
		}
		r.Body = http.MaxBytesReader(w, r.Body, maxSmallControlBytes)
		var req struct {
			SessionID string `json:"sessionId"`
			SheetIdx  int    `json:"sheetIdx"`
			Filename  string `json:"filename"`
		}
		if err := json.NewDecoder(r.Body).Decode(&req); err != nil {
			_ = json.NewEncoder(w).Encode(map[string]any{"ok": false, "error": err.Error()})
			return
		}
		safeBase := filepath.Base(strings.TrimSpace(req.Filename))
		if safeBase == "" || safeBase == "." || safeBase == string(filepath.Separator) {
			safeBase = "export.csv"
		}
		chosenPath, canceled, err := platformSaveFileDialog(safeBase, defaultDocsDir)
		if canceled {
			_ = json.NewEncoder(w).Encode(map[string]any{"ok": false, "canceled": true})
			return
		}
		if err != nil || chosenPath == "" {
			_ = os.MkdirAll(defaultDocsDir, 0o755)
			chosenPath = filepath.Join(defaultDocsDir, safeBase)
		}
		rows, expErr := bigExcel.ExportCSVToFile(req.SessionID, req.SheetIdx, chosenPath)
		if expErr != nil {
			_ = json.NewEncoder(w).Encode(map[string]any{"ok": false, "error": expErr.Error()})
			return
		}
		chosenPath = registerAllowedPath(chosenPath)
		_ = json.NewEncoder(w).Encode(map[string]any{"ok": true, "savedPath": chosenPath, "rows": rows})
	})

	fileServer := http.FileServer(http.FS(webRoot))
	mux.HandleFunc("/", func(w http.ResponseWriter, r *http.Request) {
		http.SetCookie(w, &http.Cookie{
			Name:  "airoffice_native",
			Value: "1",
			Path:  "/",
		})
		fileServer.ServeHTTP(w, r)
	})

	ln, err := listenPreferredLocalPort(*headlessCheck)
	if err != nil {
		log.Fatalf("failed to start local memory engine: %v", err)
	}
	baseOrigin := fmt.Sprintf("http://%s", ln.Addr().String())
	localURL := baseOrigin + "/?nativeDesktop=1"

	srv := &http.Server{
		Handler:           withLoopbackSecurity(mux),
		ReadHeaderTimeout: 10 * time.Second,
	}
	go func() {
		_ = srv.Serve(ln)
	}()

	if !*headlessCheck && !*serveOnly {
		updateRunningServerEndpoint(baseOrigin, handoffToken)
	}

	if *headlessCheck {
		resp, err := http.Get(baseOrigin + "/api/desktop-info")
		if err != nil || resp.StatusCode != 200 {
			log.Fatalf("headless self-check failed: %v", err)
		}
		_ = resp.Body.Close()
		fmt.Printf("OK: AirOffice Native Desktop v%s offline engine verified\n", AppVersion)
		return
	}

	if *serveOnly {
		fmt.Printf("AIROFFICE_SERVE_URL=%s\n", localURL)
		sigCh := make(chan os.Signal, 1)
		signal.Notify(sigCh, os.Interrupt, syscall.SIGTERM)
		<-sigCh
		bigExcel.CloseAll()
		bigText.CloseAll()
		return
	}

	var quitUpdOnce sync.Once
	runQuitSilentUpdate := func() {
		quitUpdOnce.Do(func() {
			bigExcel.CloseAll()
			bigText.CloseAll()
			// Truly seamless quit-time update: if a verified update was pre-downloaded in the background
			// and the app bundle is directly writable (zero password prompt), silently swap it now!
			if updMgr.ShouldApplyOnQuit() && updMgr.CanApplyWithoutElevation() {
				st := updMgr.Status()
				targetVer := ""
				if st.LatestManifest != nil {
					targetVer = st.LatestManifest.Version
				}
				_ = workspaceStore.StampPostUpdateNotice(AppVersion, targetVer)
				_, _ = updMgr.ApplySilentlyOnQuit(false)
			}
		})
	}
	setPlatformWillTerminateHook(runQuitSilentUpdate)

	runPlatformNativeWindow(localURL)
	runQuitSilentUpdate()
}
