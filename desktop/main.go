package main

import (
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
	"os/signal"
	"path/filepath"
	"runtime"
	"strconv"
	"syscall"
	"time"
)

//go:embed all:embedded_web
var embeddedWeb embed.FS

type saveRequest struct {
	Filename   string `json:"filename"`
	Base64Data string `json:"base64Data"`
}

func main() {
	showVersion := flag.Bool("version", false, "Print AirOffice Desktop version")
	headlessCheck := flag.Bool("headless-check", false, "Verify embedded offline engine and exit 0")
	flag.Parse()

	if *showVersion {
		fmt.Printf("AirOffice (轻氧办公) Native Desktop v%s (%s/%s)\n", AppVersion, runtime.GOOS, runtime.GOARCH)
		return
	}

	webRoot, err := fs.Sub(embeddedWeb, "embedded_web")
	if err != nil {
		log.Fatalf("failed to mount embedded offline assets: %v", err)
	}

	homeDir, _ := os.UserHomeDir()
	defaultDocsDir := filepath.Join(homeDir, "Documents")
	appDataDir := filepath.Join(homeDir, ".airoffice")
	_ = os.MkdirAll(appDataDir, 0o755)

	bigExcel := NewBigExcelEngine(appDataDir)

	shutdownApp := func() {
		bigExcel.CloseAll()
		closePlatformNativeWindow()
		clearRunningInstance()
		time.Sleep(150 * time.Millisecond)
		os.Exit(0)
	}

	updMgr := NewUpdateManager(appDataDir, shutdownApp)
	if !*headlessCheck {
		initInstanceTracking(appDataDir)
		defer func() {
			bigExcel.CloseAll()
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
		_ = json.NewEncoder(w).Encode(st)
	})

	mux.HandleFunc("/api/update/seamless", func(w http.ResponseWriter, r *http.Request) {
		w.Header().Set("Content-Type", "application/json; charset=utf-8")
		if r.Method != http.MethodPost {
			http.Error(w, "method not allowed", http.StatusMethodNotAllowed)
			return
		}
		if _, err := updMgr.DownloadPackage(""); err != nil {
			_ = json.NewEncoder(w).Encode(map[string]any{"ok": false, "error": err.Error(), "status": updMgr.Status()})
			return
		}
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

	mux.HandleFunc("/api/native-save", func(w http.ResponseWriter, r *http.Request) {
		w.Header().Set("Content-Type", "application/json; charset=utf-8")
		if r.Method != http.MethodPost {
			http.Error(w, "method not allowed", http.StatusMethodNotAllowed)
			return
		}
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
		chosenPath, canceled, err := platformSaveFileDialog(req.Filename, defaultDocsDir)
		if canceled {
			_ = json.NewEncoder(w).Encode(map[string]any{"ok": false, "canceled": true})
			return
		}
		if err != nil || chosenPath == "" {
			// Fallback directly to ~/Documents/<filename>
			_ = os.MkdirAll(defaultDocsDir, 0755)
			chosenPath = filepath.Join(defaultDocsDir, filepath.Base(req.Filename))
		}
		if writeErr := os.WriteFile(chosenPath, rawBytes, 0644); writeErr != nil {
			_ = json.NewEncoder(w).Encode(map[string]any{"ok": false, "error": writeErr.Error()})
			return
		}
		_ = json.NewEncoder(w).Encode(map[string]any{
			"ok":        true,
			"savedPath": chosenPath,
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
		_ = json.NewEncoder(w).Encode(map[string]any{
			"ok":         true,
			"filename":   filepath.Base(chosenPath),
			"fullPath":   chosenPath,
			"base64Data": base64.StdEncoding.EncodeToString(data),
		})
	})

	// High-speed zero-copy binary file opener + automatic streaming BigExcelEngine for >8MB XLSX/CSV/TSV!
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

		// Multi-million-row XLSX/CSV/TSV fast-path: stream-index straight from disk with ~8 bytes/row RAM!
		if _, isBigFmt := isBigSpreadsheetPath(chosenPath); isBigFmt {
			if stat, statErr := os.Stat(chosenPath); statErr == nil && stat.Size() > bigExcelThresholdBytes {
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
				w.Header().Set("Content-Type", "application/json; charset=utf-8")
				_ = json.NewEncoder(w).Encode(meta)
				return
			}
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
		w.Header().Set("Content-Type", "application/octet-stream")
		_, _ = io.Copy(w, f)
	})

	// Multi-million-row disk-backed spreadsheet page / edit / export endpoints
	mux.HandleFunc("/api/bigsheet/page", func(w http.ResponseWriter, r *http.Request) {
		w.Header().Set("Content-Type", "application/json; charset=utf-8")
		q := r.URL.Query()
		sid := q.Get("session")
		sheetIdx, _ := strconv.Atoi(q.Get("sheet"))
		startRow, _ := strconv.Atoi(q.Get("start"))
		limit, _ := strconv.Atoi(q.Get("limit"))
		if limit <= 0 {
			limit = 200
		}
		search := q.Get("q")
		resp, err := bigExcel.ReadPage(sid, sheetIdx, startRow, limit, search)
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
		var req struct {
			SessionID string `json:"sessionId"`
			SheetIdx  int    `json:"sheetIdx"`
			Filename  string `json:"filename"`
		}
		if err := json.NewDecoder(r.Body).Decode(&req); err != nil {
			_ = json.NewEncoder(w).Encode(map[string]any{"ok": false, "error": err.Error()})
			return
		}
		fname := req.Filename
		if fname == "" {
			fname = "export.csv"
		}
		chosenPath, canceled, err := platformSaveFileDialog(fname, defaultDocsDir)
		if canceled {
			_ = json.NewEncoder(w).Encode(map[string]any{"ok": false, "canceled": true})
			return
		}
		if err != nil || chosenPath == "" {
			_ = os.MkdirAll(defaultDocsDir, 0o755)
			chosenPath = filepath.Join(defaultDocsDir, filepath.Base(fname))
		}
		rows, expErr := bigExcel.ExportCSVToFile(req.SessionID, req.SheetIdx, chosenPath)
		if expErr != nil {
			_ = json.NewEncoder(w).Encode(map[string]any{"ok": false, "error": expErr.Error()})
			return
		}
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

	ln, err := net.Listen("tcp", "127.0.0.1:0")
	if err != nil {
		log.Fatalf("failed to start local memory engine: %v", err)
	}
	baseOrigin := fmt.Sprintf("http://%s", ln.Addr().String())
	localURL := baseOrigin + "/?nativeDesktop=1"

	srv := &http.Server{
		Handler:           mux,
		ReadHeaderTimeout: 10 * time.Second,
	}
	go func() {
		_ = srv.Serve(ln)
	}()

	if *headlessCheck {
		resp, err := http.Get(baseOrigin + "/api/desktop-info")
		if err != nil || resp.StatusCode != 200 {
			log.Fatalf("headless self-check failed: %v", err)
		}
		_ = resp.Body.Close()
		fmt.Printf("OK: AirOffice Native Desktop v%s offline engine verified\n", AppVersion)
		return
	}

	runPlatformNativeWindow(localURL)
}
