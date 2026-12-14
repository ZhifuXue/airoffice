//go:build !windows && !darwin

package main

import (
	"os/exec"
	"path/filepath"
	"strings"
)

func runPlatformNativeWindow(localURL string) {
	appArg := "--app=" + localURL
	linuxBins := []string{"google-chrome", "chromium", "chromium-browser", "microsoft-edge"}
	for _, name := range linuxBins {
		if path, err := exec.LookPath(name); err == nil {
			cmd := exec.Command(path, appArg, "--window-size=1420,900")
			_ = cmd.Run()
			return
		}
	}
	_ = exec.Command("xdg-open", localURL).Run()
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
