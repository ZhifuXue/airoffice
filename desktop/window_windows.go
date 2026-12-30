//go:build windows

package main

import (
	"os"
	"os/exec"
	"path/filepath"
	"runtime"
	"strconv"
	"strings"
	"sync"
	"sync/atomic"
	"syscall"
	"time"
	"unsafe"

	"github.com/jchv/go-webview2"
)

var (
	winActiveMu      sync.Mutex
	winDialogMu      sync.Mutex
	winActiveWebView webview2.WebView
	winFallbackCmd   *exec.Cmd
	winShuttingDown  atomic.Bool
	comdlg32             = syscall.NewLazyDLL("comdlg32.dll")
	procGetSaveFileW     = comdlg32.NewProc("GetSaveFileNameW")
	procGetOpenFileW     = comdlg32.NewProc("GetOpenFileNameW")
	user32               = syscall.NewLazyDLL("user32.dll")
	procShowWindow       = user32.NewProc("ShowWindow")
	procSetForegroundWin = user32.NewProc("SetForegroundWindow")
	procIsIconic         = user32.NewProc("IsIconic")
)

const (
	winSupportedOpenPattern = "*.docx;*.doc;*.docm;*.xlsx;*.xls;*.xlsm;*.csv;*.tsv;*.pptx;*.ppt;*.pptm;*.pdf;*.md;*.sql;*.ddl;*.dml;*.json;*.jsonc;*.jsonl;*.yaml;*.yml;*.xml;*.conf;*.cfg;*.ini;*.toml;*.env;*.properties;*.rtf;*.odt;*.ods;*.odp;*.html;*.txt"
	swRestore               = 9
)

func setPlatformWillTerminateHook(fn func()) {}
func setPlatformOpenFilesHook(fn func([]string)) {}

func notifyPlatformPendingFiles() {
	if winShuttingDown.Load() {
		return
	}
	winActiveMu.Lock()
	w := winActiveWebView
	winActiveMu.Unlock()
	if w != nil {
		w.Dispatch(func() {
			if hwnd := uintptr(w.Window()); hwnd != 0 {
				if isMin, _, _ := procIsIconic.Call(hwnd); isMin != 0 {
					_, _, _ = procShowWindow.Call(hwnd, swRestore)
				}
				_, _, _ = procSetForegroundWin.Call(hwnd)
			}
			w.Eval(`window.AirOfficeApp && window.AirOfficeApp.drainPendingExternalFiles && window.AirOfficeApp.drainPendingExternalFiles()`)
		})
	}
}

func closePlatformNativeWindow() {
	winShuttingDown.Store(true)
	winActiveMu.Lock()
	w := winActiveWebView
	cmd := winFallbackCmd
	winActiveWebView = nil
	winFallbackCmd = nil
	winActiveMu.Unlock()

	if w != nil {
		w.Dispatch(func() {
			w.Terminate()
		})
	}
	if cmd != nil && cmd.Process != nil {
		_ = cmd.Process.Kill()
	}
}

func terminatePlatformStaleInstances() {
	cmd := exec.Command("tasklist", "/FI", "IMAGENAME eq AirOffice.exe", "/FO", "CSV", "/NH")
	cmd.SysProcAttr = &syscall.SysProcAttr{HideWindow: true}
	out, err := cmd.Output()
	if err != nil {
		return
	}
	myPID := os.Getpid()
	killedAny := false
	for _, line := range strings.Split(string(out), "\n") {
		fields := strings.Split(strings.TrimSpace(line), ",")
		if len(fields) < 2 {
			continue
		}
		pidStr := strings.Trim(fields[1], "\" ")
		if pid, perr := strconv.Atoi(pidStr); perr == nil && pid > 1 && pid != myPID {
			killProcessByPID(pid)
			killedAny = true
		}
	}
	if killedAny {
		time.Sleep(180 * time.Millisecond)
	}
}

const (
	ofnOverwritePrompt = 0x00000002
	ofnPathMustExist   = 0x00000800
	ofnFileMustExist   = 0x00001000
	ofnNoChangeDir     = 0x00000008
	ofnExplorer        = 0x00080000
)

type openFilenameW struct {
	lStructSize       uint32
	hwndOwner         uintptr
	hInstance         uintptr
	lpstrFilter       *uint16
	lpstrCustomFilter *uint16
	nMaxCustFilter    uint32
	nFilterIndex      uint32
	lpstrFile         *uint16
	nMaxFile          uint32
	lpstrFileTitle    *uint16
	nMaxFileTitle     uint32
	lpstrInitialDir   *uint16
	lpstrTitle        *uint16
	flags             uint32
	nFileOffset       uint16
	nFileExtension    uint16
	lpstrDefExt       *uint16
	lCustData         uintptr
	lpfnHook          uintptr
	lpTemplateName    *uint16
	pvReserved        unsafe.Pointer
	dwReserved        uint32
	flagsEx           uint32
}

func makeWinFilter(pairs ...string) ([]uint16, *uint16) {
	var buf []uint16
	for _, s := range pairs {
		u, _ := syscall.UTF16FromString(s)
		buf = append(buf, u...) // includes trailing 0
	}
	buf = append(buf, 0)
	return buf, &buf[0]
}

func runPlatformNativeWindow(localURL string) {
	if winShuttingDown.Load() {
		return
	}
	// Native Win32 HWND + Embedded Microsoft WebView2 Desktop Window (Zero browser tabs!)
	w := webview2.NewWithOptions(webview2.WebViewOptions{
		Debug:     false,
		AutoFocus: true,
		WindowOptions: webview2.WindowOptions{
			Title:  "AirOffice 轻氧办公 — 本地离线桌面版",
			Width:  1420,
			Height: 900,
			IconId: 1,
			Center: true,
		},
	})
	if w != nil {
		winActiveMu.Lock()
		winActiveWebView = w
		winActiveMu.Unlock()
		defer func() {
			winActiveMu.Lock()
			winActiveWebView = nil
			winActiveMu.Unlock()
			w.Destroy()
		}()
		w.Navigate(localURL)
		w.Run()
		return
	}
	if winShuttingDown.Load() {
		return
	}

	// Graceful fallback for stripped Windows 7/LTSC systems without WebView2 DLL
	profileDir := filepath.Join(os.TempDir(), "airoffice-browser-profile")
	if h, err := os.UserHomeDir(); err == nil && h != "" {
		profileDir = filepath.Join(h, ".airoffice", "browser-app-profile")
	}
	_ = os.MkdirAll(profileDir, 0o755)

	candidates := []string{
		filepath.Join(os.Getenv("ProgramFiles(x86)"), "Microsoft", "Edge", "Application", "msedge.exe"),
		filepath.Join(os.Getenv("ProgramFiles"), "Microsoft", "Edge", "Application", "msedge.exe"),
		filepath.Join(os.Getenv("ProgramFiles"), "Google", "Chrome", "Application", "chrome.exe"),
	}
	for _, bin := range candidates {
		if bin != "" {
			if _, err := os.Stat(bin); err == nil {
				cmd := exec.Command(bin, "--app="+localURL, "--user-data-dir="+profileDir, "--no-first-run", "--no-default-browser-check", "--window-size=1420,900")
				if err := cmd.Start(); err == nil {
					winActiveMu.Lock()
					winFallbackCmd = cmd
					winActiveMu.Unlock()
					updateRunningWindowPID(cmd.Process.Pid)
					_ = cmd.Wait()
					winActiveMu.Lock()
					winFallbackCmd = nil
					winActiveMu.Unlock()
					return
				}
			}
		}
	}
}

func platformSaveFileDialog(defaultFilename string, initialDir string) (string, bool, error) {
	winDialogMu.Lock()
	defer winDialogMu.Unlock()

	safeBase := filepath.Base(strings.TrimSpace(defaultFilename))
	if safeBase == "" || safeBase == "." {
		safeBase = "Untitled.docx"
	}
	fileBuf := make([]uint16, 1024)
	defNameU16, _ := syscall.UTF16FromString(safeBase)
	copy(fileBuf, defNameU16)

	initDirU16, _ := syscall.UTF16PtrFromString(initialDir)
	titleU16, _ := syscall.UTF16PtrFromString("AirOffice 另存到本地磁盘")
	ext := filepath.Ext(safeBase)
	if len(ext) > 1 {
		ext = ext[1:]
	}
	defExtU16, _ := syscall.UTF16PtrFromString(ext)
	filterSlice, filterPtr := makeWinFilter("Office & Document Files", "*.docx;*.xlsx;*.pptx;*.pdf;*.md;*.csv;*.rtf;*.json;*.yaml;*.xml;*.toml;*.sql;*.html;*.txt", "All Files (*.*)", "*.*")

	ofn := openFilenameW{
		lStructSize:     uint32(unsafe.Sizeof(openFilenameW{})),
		lpstrFilter:     filterPtr,
		nFilterIndex:    1,
		lpstrFile:       &fileBuf[0],
		nMaxFile:        uint32(len(fileBuf)),
		lpstrInitialDir: initDirU16,
		lpstrTitle:      titleU16,
		lpstrDefExt:     defExtU16,
		flags:           ofnOverwritePrompt | ofnPathMustExist | ofnNoChangeDir | ofnExplorer,
	}

	ret, _, _ := procGetSaveFileW.Call(uintptr(unsafe.Pointer(&ofn)))
	runtime.KeepAlive(&ofn)
	runtime.KeepAlive(fileBuf)
	runtime.KeepAlive(filterSlice)
	runtime.KeepAlive(initDirU16)
	runtime.KeepAlive(titleU16)
	runtime.KeepAlive(defExtU16)
	if ret == 0 {
		return "", true, nil
	}
	return syscall.UTF16ToString(fileBuf), false, nil
}

func platformOpenFileDialog(initialDir string) (string, bool, error) {
	winDialogMu.Lock()
	defer winDialogMu.Unlock()

	fileBuf := make([]uint16, 1024)
	initDirU16, _ := syscall.UTF16PtrFromString(initialDir)
	titleU16, _ := syscall.UTF16PtrFromString("打开本地办公文档 (AirOffice)")
	filterSlice, filterPtr := makeWinFilter("Supported Office & Config Files", winSupportedOpenPattern, "All Files (*.*)", "*.*")

	ofn := openFilenameW{
		lStructSize:     uint32(unsafe.Sizeof(openFilenameW{})),
		lpstrFilter:     filterPtr,
		nFilterIndex:    1,
		lpstrFile:       &fileBuf[0],
		nMaxFile:        uint32(len(fileBuf)),
		lpstrInitialDir: initDirU16,
		lpstrTitle:      titleU16,
		flags:           ofnFileMustExist | ofnPathMustExist | ofnNoChangeDir | ofnExplorer,
	}

	ret, _, _ := procGetOpenFileW.Call(uintptr(unsafe.Pointer(&ofn)))
	runtime.KeepAlive(&ofn)
	runtime.KeepAlive(fileBuf)
	runtime.KeepAlive(filterSlice)
	runtime.KeepAlive(initDirU16)
	runtime.KeepAlive(titleU16)
	if ret == 0 {
		return "", true, nil
	}
	return syscall.UTF16ToString(fileBuf), false, nil
}

func platformOpenFilesDialog(initialDir string) ([]string, bool, error) {
	winDialogMu.Lock()
	defer winDialogMu.Unlock()

	const ofnAllowMultiSelect = 0x00000200
	fileBuf := make([]uint16, 32768)
	initDirU16, _ := syscall.UTF16PtrFromString(initialDir)
	titleU16, _ := syscall.UTF16PtrFromString("打开本地办公文档，支持多选 (AirOffice)")
	filterSlice, filterPtr := makeWinFilter("Supported Office & Config Files", winSupportedOpenPattern, "All Files (*.*)", "*.*")

	ofn := openFilenameW{
		lStructSize:     uint32(unsafe.Sizeof(openFilenameW{})),
		lpstrFilter:     filterPtr,
		nFilterIndex:    1,
		lpstrFile:       &fileBuf[0],
		nMaxFile:        uint32(len(fileBuf)),
		lpstrInitialDir: initDirU16,
		lpstrTitle:      titleU16,
		flags:           ofnFileMustExist | ofnPathMustExist | ofnNoChangeDir | ofnExplorer | ofnAllowMultiSelect,
	}

	ret, _, _ := procGetOpenFileW.Call(uintptr(unsafe.Pointer(&ofn)))
	runtime.KeepAlive(&ofn)
	runtime.KeepAlive(fileBuf)
	runtime.KeepAlive(filterSlice)
	runtime.KeepAlive(initDirU16)
	runtime.KeepAlive(titleU16)
	if ret == 0 {
		return nil, true, nil
	}

	var parts []string
	start := 0
	for i := 0; i < len(fileBuf); i++ {
		if fileBuf[i] == 0 {
			if i == start {
				break // double-null terminator
			}
			parts = append(parts, syscall.UTF16ToString(fileBuf[start:i]))
			start = i + 1
		}
	}
	if len(parts) == 0 {
		return nil, true, nil
	}
	if len(parts) == 1 {
		return []string{parts[0]}, false, nil
	}
	dir := parts[0]
	out := make([]string, 0, len(parts)-1)
	for _, name := range parts[1:] {
		if name != "" {
			out = append(out, filepath.Join(dir, name))
		}
	}
	return out, false, nil
}
