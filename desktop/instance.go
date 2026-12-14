package main

import (
	"encoding/json"
	"os"
	"path/filepath"
	"sync"
)

type runningInstanceRecord struct {
	PID       int    `json:"pid"`
	WindowPID int    `json:"windowPid"`
	Version   string `json:"version"`
}

var (
	instanceStateMu    sync.Mutex
	instanceRecordPath string
)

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
			if prev.WindowPID > 0 && prev.WindowPID != myPID {
				killProcessByPID(prev.WindowPID)
			}
			if prev.PID > 0 && prev.PID != myPID {
				killProcessByPID(prev.PID)
			}
		}
	}

	terminatePlatformStaleInstances()
	writeRunningInstance(os.Getpid(), 0)
}

func updateRunningWindowPID(winPID int) {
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
	instanceStateMu.Unlock()
	if p == "" {
		return
	}
	rec := runningInstanceRecord{
		PID:       pid,
		WindowPID: winPID,
		Version:   AppVersion,
	}
	if b, err := json.Marshal(rec); err == nil {
		_ = os.WriteFile(p, b, 0o644)
	}
}

func killProcessByPID(pid int) {
	if pid <= 1 || pid == os.Getpid() {
		return
	}
	proc, err := os.FindProcess(pid)
	if err != nil || proc == nil {
		return
	}
	_ = proc.Kill()
}
