//go:build !windows && !darwin

package main

import (
	"os"
	"os/exec"
	"path/filepath"
	"strings"
	"sync"
	"sync/atomic"
	"syscall"
	"time"
)

var (
	linuxWinMu        sync.Mutex
	linuxWinCmd       *exec.Cmd
	linuxShuttingDown atomic.Bool
)

func setPlatformWillTerminateHook(fn func()) {}

func closePlatformNativeWindow() {
	linuxShuttingDown.Store(true)
	linuxWinMu.Lock()
	cmd := linuxWinCmd
	linuxWinCmd = nil
	linuxWinMu.Unlock()
	if cmd != nil && cmd.Process != nil {
		_ = cmd.Process.Signal(syscall.SIGTERM)
		time.Sleep(100 * time.Millisecond)
		_ = cmd.Process.Kill()
	}
}

func terminatePlatformStaleInstances() {}

func runPlatformNativeWindow(localURL string) {
	if linuxShuttingDown.Load() {
		return
	}
	profileDir := filepath.Join(os.TempDir(), "airoffice-browser-profile")
	if h, err := os.UserHomeDir(); err == nil && h != "" {
		profileDir = filepath.Join(h, ".airoffice", "browser-app-profile")
	}
	_ = os.MkdirAll(profileDir, 0o755)

	appArg := "--app=" + localURL
	linuxBins := []string{"google-chrome", "chromium", "chromium-browser", "microsoft-edge"}
	for _, name := range linuxBins {
		if path, err := exec.LookPath(name); err == nil {
			cmd := exec.Command(path, appArg, "--user-data-dir="+profileDir, "--no-first-run", "--no-default-browser-check", "--window-size=1420,900")
			if err := cmd.Start(); err == nil {
				linuxWinMu.Lock()
				linuxWinCmd = cmd
				linuxWinMu.Unlock()
				updateRunningWindowPID(cmd.Process.Pid)
				_ = cmd.Wait()
				linuxWinMu.Lock()
				linuxWinCmd = nil
				linuxWinMu.Unlock()
				return
			}
		}
	}
	if !linuxShuttingDown.Load() {
		_ = exec.Command("xdg-open", localURL).Run()
	}
}

func platformSaveFileDialog(defaultFilename string, initialDir string) (string, bool, error) {
	if zenity, err := exec.LookPath("zenity"); err == nil {
		out, zErr := exec.Command(zenity, "--file-selection", "--save", "--confirm-overwrite", "--filename="+filepath.Join(initialDir, defaultFilename)).Output()
		if zErr != nil {
			return "", true, nil
		}
		return strings.TrimSpace(string(out)), false, nil
	}
	return filepath.Join(initialDir, defaultFilename), false, nil
}

func platformOpenFileDialog(initialDir string) (string, bool, error) {
	if zenity, err := exec.LookPath("zenity"); err == nil {
		out, zErr := exec.Command(zenity, "--file-selection", "--filename="+initialDir+"/").Output()
		if zErr != nil {
			return "", true, nil
		}
		return strings.TrimSpace(string(out)), false, nil
	}
	return "", true, nil
}

func platformOpenFilesDialog(initialDir string) ([]string, bool, error) {
	if zenity, err := exec.LookPath("zenity"); err == nil {
		out, zErr := exec.Command(zenity, "--file-selection", "--multiple", "--separator=\n", "--filename="+initialDir+"/").Output()
		if zErr != nil {
			return nil, true, nil
		}
		var paths []string
		for _, line := range strings.Split(strings.TrimSpace(string(out)), "\n") {
			p := strings.TrimSpace(line)
			if p != "" {
				paths = append(paths, p)
			}
		}
		if len(paths) == 0 {
			return nil, true, nil
		}
		return paths, false, nil
	}
	return nil, true, nil
}
