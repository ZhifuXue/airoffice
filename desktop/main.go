package main

import (
	"embed"
	"encoding/json"
	"flag"
	"fmt"
	"io/fs"
	"log"
	"net"
	"net/http"
	"os"
	"os/exec"
	"path/filepath"
	"runtime"
	"time"
)

const AppVersion = "1.0.0"

//go:embed all:embedded_web
var embeddedWeb embed.FS

func main() {
	showVersion := flag.Bool("version", false, "Print Plume Studio version")
	headlessCheck := flag.Bool("headless-check", false, "Verify embedded assets and HTTP engine startup, then exit 0")
	portFlag := flag.Int("port", 0, "Optional TCP port (default: auto-select free loopback port)")
	flag.Parse()

	if *showVersion {
		fmt.Printf("Plume Studio (轻羽) Desktop v%s (%s/%s)\n", AppVersion, runtime.GOOS, runtime.GOARCH)
		return
	}

	webRoot, err := fs.Sub(embeddedWeb, "embedded_web")
	if err != nil {
		log.Fatalf("failed to mount embedded web workspace: %v", err)
	}

	mux := http.NewServeMux()
	mux.HandleFunc("/api/health", func(w http.ResponseWriter, r *http.Request) {
		w.Header().Set("Content-Type", "application/json; charset=utf-8")
		_ = json.NewEncoder(w).Encode(map[string]any{
			"app":      "Plume Studio (轻羽)",
			"version":  AppVersion,
			"platform": runtime.GOOS + "/" + runtime.GOARCH,
			"status":   "ok",
		})
	})
	mux.Handle("/", http.FileServer(http.FS(webRoot)))

	addr := fmt.Sprintf("127.0.0.1:%d", *portFlag)
	ln, err := net.Listen("tcp", addr)
	if err != nil {
		log.Fatalf("failed to bind local engine: %v", err)
	}
	url := fmt.Sprintf("http://%s", ln.Addr().String())

	srv := &http.Server{
		Handler:           mux,
		ReadHeaderTimeout: 5 * time.Second,
	}

	go func() {
		if serveErr := srv.Serve(ln); serveErr != nil && serveErr != http.ErrServerClosed {
			log.Fatalf("server error: %v", serveErr)
		}
	}()

	if *headlessCheck {
		resp, err := http.Get(url + "/api/health")
		if err != nil || resp.StatusCode != 200 {
			log.Fatalf("headless self-check failed: %v", err)
		}
		_ = resp.Body.Close()
		fmt.Printf("OK: Plume Studio v%s embedded engine verified at %s\n", AppVersion, url)
		return
	}

	launchNativeWindow(url)
	select {}
}

func launchNativeWindow(url string) {
	appArg := "--app=" + url
	switch runtime.GOOS {
	case "windows":
		candidates := []string{
			filepath.Join(os.Getenv("ProgramFiles(x86)"), "Microsoft", "Edge", "Application", "msedge.exe"),
			filepath.Join(os.Getenv("ProgramFiles"), "Microsoft", "Edge", "Application", "msedge.exe"),
			filepath.Join(os.Getenv("ProgramFiles"), "Google", "Chrome", "Application", "chrome.exe"),
		}
		for _, bin := range candidates {
			if bin != "" {
				if _, err := os.Stat(bin); err == nil {
					_ = exec.Command(bin, appArg, "--window-size=1440,920").Start()
					return
				}
			}
		}
		_ = exec.Command("rundll32", "url.dll,FileProtocolHandler", url).Start()

	case "darwin":
		macApps := []string{
			"/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
			"/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge",
			"/Applications/Brave Browser.app/Contents/MacOS/Brave Browser",
		}
		for _, bin := range macApps {
			if _, err := os.Stat(bin); err == nil {
				_ = exec.Command(bin, appArg, "--window-size=1440,920").Start()
				return
			}
		}
		_ = exec.Command("open", url).Start()

	default:
		linuxBins := []string{"google-chrome", "chromium", "chromium-browser", "microsoft-edge"}
		for _, name := range linuxBins {
			if path, err := exec.LookPath(name); err == nil {
				_ = exec.Command(path, appArg, "--window-size=1440,920").Start()
				return
			}
		}
		_ = exec.Command("xdg-open", url).Start()
	}
}
