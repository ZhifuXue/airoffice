package main

import (
	"bytes"
	"crypto/rand"
	"encoding/hex"
	"encoding/json"
	"net/http"
	"os"
	"path/filepath"
	"strings"
	"sync"
	"time"
)

type runningInstanceRecord struct {
	PID          int    `json:"pid"`
	WindowPID    int    `json:"windowPid"`
	Version      string `json:"version"`
	Origin       string `json:"origin,omitempty"`
	HandoffToken string `json:"handoffToken,omitempty"`
}

var (
	instanceStateMu      sync.Mutex
	instanceRecordPath   string
	instanceOrigin       string
	instanceHandoffToken string
	instanceWindowPID    int
)

func generateHandoffToken() string {
	var b [24]byte
	if _, err := rand.Read(b[:]); err != nil {
		return hex.EncodeToString([]byte(time.Now().Format(time.RFC3339Nano)))
	}
	return hex.EncodeToString(b[:])
}

// tryHandoffFilesToRunningInstance forwards CLI-opened file paths (e.g. Windows/Linux double-click
// or Open With while AirOffice is already running) to the active AirOffice instance using the
// user-private handoff token stored in ~/.airoffice/running-instance.json (0600).
func tryHandoffFilesToRunningInstance(appDataDir string, paths []string) bool {
	if len(paths) == 0 || strings.TrimSpace(appDataDir) == "" {
		return false
	}
	recPath := filepath.Join(appDataDir, "running-instance.json")
	data, err := os.ReadFile(recPath)
	if err != nil {
		return false
	}
	var prev runningInstanceRecord
	if json.Unmarshal(data, &prev) != nil {
		return false
	}
	if prev.PID <= 1 || prev.PID == os.Getpid() || strings.TrimSpace(prev.Origin) == "" || strings.TrimSpace(prev.HandoffToken) == "" {
		return false
	}
	if !strings.HasPrefix(prev.Origin, "http://127.0.0.1:") {
		return false
	}
	bodyBytes, err := json.Marshal(map[string]any{"paths": paths})
	if err != nil {
		return false
	}
	req, err := http.NewRequest(http.MethodPost, strings.TrimRight(prev.Origin, "/")+"/api/native-handoff-open", bytes.NewReader(bodyBytes))
	if err != nil {
		return false
	}
	req.Header.Set("Content-Type", "application/json")
	req.Header.Set("X-AirOffice-Handoff", prev.HandoffToken)
	client := &http.Client{Timeout: 1500 * time.Millisecond}
	resp, err := client.Do(req)
	if err != nil {
		return false
	}
	defer resp.Body.Close()
	return resp.StatusCode == http.StatusOK
}

// initInstanceTracking closes any stale older AirOffice instance (including orphaned child windows
// from older versions prior to v1.3.5) and registers the current process for clean future handoff.
func initInstanceTracking(appDataDir string) {
	instanceStateMu.Lock()
	instanceRecordPath = filepath.Join(appDataDir, "running-instance.json")
	p := instanceRecordPath
	instanceStateMu.Unlock()

	if data, err := os.ReadFile(p); err == nil {
		var prev runningInstanceRecord
		if json.Unmarshal(data, &prev) == nil {
			myPID := os.Getpid()
			// Kill the old AirOffice Go host FIRST before any legacy child window (osascript),
			// otherwise pre-v1.8.2 binaries treat child-window SIGTERM as a crash and spawn a dead Chrome --app=127.0.0.1 window!
			if prev.PID > 0 && prev.PID != myPID {
				killProcessByPID(prev.PID)
				time.Sleep(50 * time.Millisecond)
			}
			if prev.WindowPID > 0 && prev.WindowPID != myPID && prev.WindowPID != prev.PID {
				killProcessByPID(prev.WindowPID)
			}
		}
	}

	terminatePlatformStaleInstances()
	writeRunningInstance(os.Getpid(), 0)
}

func updateRunningServerEndpoint(origin, handoffToken string) {
	instanceStateMu.Lock()
	instanceOrigin = strings.TrimSpace(origin)
	instanceHandoffToken = strings.TrimSpace(handoffToken)
	winPID := instanceWindowPID
	instanceStateMu.Unlock()
	writeRunningInstance(os.Getpid(), winPID)
}

func updateRunningWindowPID(winPID int) {
	instanceStateMu.Lock()
	instanceWindowPID = winPID
	instanceStateMu.Unlock()
	writeRunningInstance(os.Getpid(), winPID)
}

func clearRunningInstance() {
	instanceStateMu.Lock()
	p := instanceRecordPath
	instanceStateMu.Unlock()
	if p == "" {
		return
	}
	if data, err := os.ReadFile(p); err == nil {
		var cur runningInstanceRecord
		if json.Unmarshal(data, &cur) == nil && cur.PID == os.Getpid() {
			_ = os.Remove(p)
		}
	}
}

func writeRunningInstance(pid, winPID int) {
	instanceStateMu.Lock()
	p := instanceRecordPath
	origin := instanceOrigin
	token := instanceHandoffToken
	instanceStateMu.Unlock()
	if p == "" {
		return
	}
	rec := runningInstanceRecord{
		PID:          pid,
		WindowPID:    winPID,
		Version:      AppVersion,
		Origin:       origin,
		HandoffToken: token,
	}
	if b, err := json.Marshal(rec); err == nil {
		tmp := p + ".tmp"
		if os.WriteFile(tmp, b, 0o600) == nil {
			_ = os.Rename(tmp, p)
		} else {
			_ = os.WriteFile(p, b, 0o600)
		}
	}
}

func killProcessByPID(pid int) {
	if pid <= 1 || pid == os.Getpid() || pid == os.Getppid() {
		return
	}
	proc, err := os.FindProcess(pid)
	if err != nil || proc == nil {
		return
	}
	_ = proc.Kill()
}
