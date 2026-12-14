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

	shutdownApp := func() {
		closePlatformNativeWindow()
		clearRunningInstance()
		time.Sleep(150 * time.Millisecond)
		os.Exit(0)
	}

	updMgr := NewUpdateManager(appDataDir, shutdownApp)
	if !*headlessCheck {
		initInstanceTracking(appDataDir)
		defer func() {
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

	// High-speed zero-copy binary file opener for large files (eliminates Base64 + JSON + JS byte-copy overhead!)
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
