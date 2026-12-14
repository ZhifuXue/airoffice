package main

import (
	"crypto/sha256"
	"encoding/hex"
	"encoding/json"
	"net/http"
	"net/http/httptest"
	"os"
	"os/exec"
	"path/filepath"
	"runtime"
	"strings"
	"testing"
	"time"
)

func TestCompareBuildsDualCheck(t *testing.T) {
	if ok, reason := CompareBuilds("1.2.1", 1000, "1.3.0", 1000); !ok || reason != "new_version" {
		t.Fatalf("expected new_version, got ok=%v reason=%s", ok, reason)
	}
	if ok, reason := CompareBuilds("1.3.0", 1000, "1.3.0", 1120); !ok || reason != "newer_build_timestamp" {
		t.Fatalf("expected newer_build_timestamp, got ok=%v reason=%s", ok, reason)
	}
	if ok, reason := CompareBuilds("1.3.0", 1000, "1.3.0", 1010); ok || reason != "up_to_date" {
		t.Fatalf("expected up_to_date within 30s tolerance, got ok=%v reason=%s", ok, reason)
	}
	if ok, reason := CompareBuilds("1.4.0", 1000, "1.3.0", 9999); ok || reason != "up_to_date" {
		t.Fatalf("expected up_to_date when remote semver is older, got ok=%v reason=%s", ok, reason)
	}
}

func TestCloudUpdaterDownloadVerifyAndZeroResidueCleanup(t *testing.T) {
	payload := []byte("FAKE-AIROFFICE-UPDATER-BINARY-V1.3.1-PAYLOAD")
	sum := sha256.Sum256(payload)
	sumHex := hex.EncodeToString(sum[:])

	var srv *httptest.Server
	srv = httptest.NewServer(http.HandlerFunc(func(w http.ResponseWriter, r *http.Request) {
		switch r.URL.Path {
		case "/manifest.json":
			key := RecommendedPackageKey(runtime.GOOS, runtime.GOARCH)
			mf := ReleaseManifest{
				App:            "AirOffice",
				Version:        "9.9.9",
				BuildTimestamp: 9999999999,
				Notes:          "Mock Cloud Update",
				Packages: map[string]PackageAsset{
					key: {
						Name:      "AirOffice-9.9.9-test.bin",
						URL:       srv.URL + "/pkg.bin",
						SizeBytes: int64(len(payload)),
						SHA256:    sumHex,
					},
					"bad-sha": {
						Name:      "AirOffice-bad.bin",
						URL:       srv.URL + "/pkg.bin",
						SizeBytes: int64(len(payload)),
						SHA256:    strings.Repeat("0", 64),
					},
				},
			}
			_ = json.NewEncoder(w).Encode(mf)
		case "/pkg.bin":
			_, _ = w.Write(payload)
		default:
			http.NotFound(w, r)
		}
	}))
	defer srv.Close()

	tmpDataDir := t.TempDir()
	mgr := NewUpdateManager(tmpDataDir, nil)
	mgr.localVer = "1.3.0"
	mgr.localTS = 1000

	// 1. Seed stale junk installers from hypothetical prior upgrades & confirm CleanupStaleArtifacts purges 100%
	junk1 := filepath.Join(mgr.updatesDir, "AirOffice-1.1.0-old.zip")
	junk2 := filepath.Join(mgr.updatesDir, "AirOffice-1.2.0.part")
	junkDir := filepath.Join(mgr.updatesDir, "macos-stage-9999")
	_ = os.MkdirAll(junkDir, 0o755)
	_ = os.WriteFile(junk1, make([]byte, 4096), 0o644)
	_ = os.WriteFile(junk2, make([]byte, 2048), 0o644)
	_ = os.WriteFile(filepath.Join(junkDir, "old.bin"), make([]byte, 1024), 0o644)

	removed, freed := mgr.CleanupStaleArtifacts()
	if removed < 3 || freed < 7168 {
		t.Fatalf("expected >=3 stale items and >=7168 bytes freed, got removed=%d freed=%d", removed, freed)
	}
	if remaining := dirSizeBytes(mgr.updatesDir); remaining != 0 {
		t.Fatalf("expected 0 bytes remaining in updatesDir, got %d", remaining)
	}

	// 2. Check cloud manifest
	st, err := mgr.CheckNow(srv.URL + "/manifest.json")
	if err != nil {
		t.Fatalf("CheckNow failed: %v", err)
	}
	if !st.HasUpdate || st.Reason != "new_version" || st.LatestManifest.Version != "9.9.9" {
		t.Fatalf("unexpected update status: %+v", st)
	}

	// 3. Reject tampered SHA-256 and confirm corrupted .part file is automatically deleted (0 bytes left)
	if _, err := mgr.DownloadPackage("bad-sha"); err == nil {
		t.Fatalf("expected SHA-256 mismatch error")
	}
	if remaining := dirSizeBytes(mgr.updatesDir); remaining != 0 {
		t.Fatalf("corrupted download should leave 0 bytes on disk, got %d", remaining)
	}

	// 4. Download valid package twice in a row & verify old download is purged before new download (no stacking!)
	st, err = mgr.DownloadPackage("")
	if err != nil {
		t.Fatalf("valid DownloadPackage failed: %v", err)
	}
	if !st.VerifiedSHA256 || st.DownloadState != "ready" {
		t.Fatalf("expected verified ready download, got %+v", st)
	}
	st2, err := mgr.DownloadPackage("")
	if err != nil {
		t.Fatalf("second DownloadPackage failed: %v", err)
	}
	entries, _ := os.ReadDir(mgr.updatesDir)
	if len(entries) != 1 || st2.UpdateCacheBytes != int64(len(payload)) {
		t.Fatalf("expected exactly 1 staged package with zero stacking, got count=%d bytes=%d", len(entries), st2.UpdateCacheBytes)
	}

	// 5. Verify Apply dry-run produces self-cleaning script (using /usr/bin/xattr on macOS) and final Cleanup leaves 0 bytes
	res, err := mgr.Apply(true)
	if err != nil || !res.OK || !res.OldBundleRemoved || !res.InstallerCleaned {
		t.Fatalf("Apply(dryRun=true) failed: res=%+v err=%v", res, err)
	}

	mgr.CleanupStaleArtifacts()
	if remaining := dirSizeBytes(mgr.updatesDir); remaining != 0 {
		t.Fatalf("final cleanup must leave 0 bytes in updatesDir, got %d", remaining)
	}
}

func TestInstanceHandoffAndUpdaterCloseScripts(t *testing.T) {
	tmpDir := t.TempDir()

	// 1. Spawn a real dummy child process simulating an orphaned old AirOffice window,
	//    record its PID in running-instance.json, and verify initInstanceTracking terminates it!
	dummy := exec.Command("sleep", "30")
	if err := dummy.Start(); err != nil {
		t.Fatalf("failed to start dummy child process: %v", err)
	}
	done := make(chan error, 1)
	go func() { done <- dummy.Wait() }()

	staleRec, _ := json.Marshal(runningInstanceRecord{PID: 0, WindowPID: dummy.Process.Pid, Version: "1.3.4"})
	if err := os.WriteFile(filepath.Join(tmpDir, "running-instance.json"), staleRec, 0o644); err != nil {
		t.Fatalf("failed to write stale instance file: %v", err)
	}

	initInstanceTracking(tmpDir)
	defer clearRunningInstance()

	select {
	case <-done:
		// Old child window process terminated immediately!
	case <-time.After(2 * time.Second):
		_ = dummy.Process.Kill()
		t.Fatalf("initInstanceTracking failed to terminate stale child window PID %d", dummy.Process.Pid)
	}

	// 2. Verify macOS and Windows updater scripts cleanly kill both app & Cocoa window processes
	mgr := NewUpdateManager(tmpDir, nil)
	macZip := filepath.Join(mgr.updatesDir, "AirOffice-Mac-1.3.5-AppleSilicon-arm64.zip")
	winExe := filepath.Join(mgr.updatesDir, "AirOffice-Setup-1.3.5-Windows-x64.exe")
	_ = os.WriteFile(macZip, []byte("zip"), 0o644)
	_ = os.WriteFile(winExe, []byte("exe"), 0o644)

	macRes, err := mgr.applyDarwin(macZip, true)
	if err != nil {
		t.Fatalf("applyDarwin dryRun failed: %v", err)
	}
	macScript, _ := os.ReadFile(macRes.ScriptPath)
	macStr := string(macScript)
	if !strings.Contains(macStr, `[A]irOfficeAppDelegate`) {
		t.Fatalf("macOS updater script must terminate Cocoa WKWebView child process ([A]irOfficeAppDelegate)")
	}
	if !strings.Contains(macStr, "/usr/bin/xattr") {
		t.Fatalf("macOS updater script must use absolute /usr/bin/xattr")
	}
	if strings.Contains(macStr, "/usr/bin/open -n") {
		t.Fatalf("macOS updater script must NOT force duplicate instance with open -n")
	}

	winRes, err := mgr.applyWindows(winExe, true)
	if err != nil {
		t.Fatalf("applyWindows dryRun failed: %v", err)
	}
	winScript, _ := os.ReadFile(winRes.ScriptPath)
	if !strings.Contains(string(winScript), "taskkill /F /IM AirOffice.exe") {
		t.Fatalf("Windows updater script must force-close old AirOffice.exe before silent Setup overwrite")
	}
}
