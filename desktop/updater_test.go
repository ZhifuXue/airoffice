package main

import (
	"crypto/sha256"
	"encoding/hex"
	"encoding/json"
	"net"
	"net/http"
	"net/http/httptest"
	"os"
	"os/exec"
	"path/filepath"
	"runtime"
	"strings"
	"sync/atomic"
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
	idxHost := strings.Index(macStr, `pkill -x "AirOffice"`)
	idxLegacy := strings.Index(macStr, `pkill -f "[A]irOfficeAppDelegate"`)
	if idxHost < 0 || idxLegacy < 0 || idxHost > idxLegacy {
		t.Fatalf("macOS updater script must kill AirOffice host BEFORE legacy osascript child (host=%d legacy=%d)", idxHost, idxLegacy)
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

func TestWorkspaceStatePersistenceAndSilentQuitUpdater(t *testing.T) {
	// 1. Deterministic local port preserves WebView origin (localStorage & IndexedDB) across restarts/updates
	ln1, err := listenPreferredLocalPort(false)
	if err != nil {
		t.Fatalf("listenPreferredLocalPort(false) #1 failed: %v", err)
	}
	defer ln1.Close()
	port1 := ln1.Addr().(*net.TCPAddr).Port
	if port1 < preferredLocalPorts[0] || port1 > preferredLocalPorts[len(preferredLocalPorts)-1] {
		t.Fatalf("expected port in preferred range %d..%d, got %d", preferredLocalPorts[0], preferredLocalPorts[len(preferredLocalPorts)-1], port1)
	}
	ln2, err := listenPreferredLocalPort(false)
	if err != nil {
		t.Fatalf("listenPreferredLocalPort(false) #2 failed: %v", err)
	}
	defer ln2.Close()
	port2 := ln2.Addr().(*net.TCPAddr).Port
	if port2 == port1 {
		t.Fatalf("second listener should fall back to next free port, both got %d", port2)
	}

	// 2. WorkspaceStore atomic persistence, path extraction & postUpdateNotice lifecycle
	tmpDir := t.TempDir()
	realDoc := filepath.Join(tmpDir, "quarterly.xlsx")
	if err := os.WriteFile(realDoc, []byte("xlsx-bytes"), 0o644); err != nil {
		t.Fatalf("failed to create real fixture file: %v", err)
	}
	missingDoc := filepath.Join(tmpDir, "deleted.docx")

	ws := NewWorkspaceStore(tmpDir)
	rawState, _ := json.Marshal(map[string]any{
		"schemaVersion": 1,
		"activeModule":  "excel",
		"activeTabId":   "tab_1",
		"theme":         "obsidian",
		"recentFiles": []map[string]any{
			{"id": "rec_1", "filename": "quarterly.xlsx", "path": realDoc, "module": "excel", "openedAt": 1700000000000},
			{"id": "rec_2", "filename": "deleted.docx", "path": missingDoc, "module": "word", "openedAt": 1699999999000},
		},
		"openTabs": []map[string]any{
			{"id": "tab_1", "module": "excel", "title": "quarterly", "bound": map[string]any{"path": realDoc, "filename": "quarterly.xlsx"}},
		},
	})
	paths, err := ws.Save(rawState)
	if err != nil {
		t.Fatalf("WorkspaceStore.Save failed: %v", err)
	}
	if len(paths) != 1 || paths[0] != realDoc {
		t.Fatalf("expected only existing path [%s], got %v", realDoc, paths)
	}

	// Simulate brand-new process restart loading from disk
	wsReloaded := NewWorkspaceStore(tmpDir)
	reloadedPaths := wsReloaded.Load()
	if len(reloadedPaths) != 1 || reloadedPaths[0] != realDoc {
		t.Fatalf("WorkspaceStore.Load expected [%s], got %v", realDoc, reloadedPaths)
	}
	if err := wsReloaded.StampPostUpdateNotice("1.8.2", "1.8.3"); err != nil {
		t.Fatalf("StampPostUpdateNotice failed: %v", err)
	}
	var stamped map[string]any
	if err := json.Unmarshal(wsReloaded.GetRaw(), &stamped); err != nil {
		t.Fatalf("unmarshal stamped workspace failed: %v", err)
	}
	if stamped["theme"] != "obsidian" || stamped["postUpdateNotice"] == nil {
		t.Fatalf("expected theme=obsidian and postUpdateNotice present, got %+v", stamped)
	}
	// A subsequent Save() beacon without postUpdateNotice (e.g. window pagehide) MUST NOT wipe postUpdateNotice!
	if _, err := wsReloaded.Save(rawState); err != nil {
		t.Fatalf("Save after StampPostUpdateNotice failed: %v", err)
	}
	var afterBeacon map[string]any
	_ = json.Unmarshal(wsReloaded.GetRaw(), &afterBeacon)
	if afterBeacon["postUpdateNotice"] == nil {
		t.Fatalf("Save() beacon wiped stamped postUpdateNotice: %+v", afterBeacon)
	}
	if err := wsReloaded.ClearPostUpdateNotice(); err != nil {
		t.Fatalf("ClearPostUpdateNotice failed: %v", err)
	}
	var cleared map[string]any
	_ = json.Unmarshal(wsReloaded.GetRaw(), &cleared)
	if cleared["postUpdateNotice"] != nil || cleared["theme"] != "obsidian" {
		t.Fatalf("expected postUpdateNotice cleared while keeping theme/records, got %+v", cleared)
	}

	// 3. Pre-download fast-path reuse (2nd DownloadPackage hits HTTP 0 extra times) & zero data loss during cleanup/apply
	recentPathFile := filepath.Join(tmpDir, "recent_paths.json")
	_ = os.WriteFile(recentPathFile, []byte(`[{"path":"`+filepath.ToSlash(realDoc)+`"}]`), 0o600)

	payload := []byte("FAKE-AIROFFICE-V1.8.3-PRE-DOWNLOADED-PKG")
	sum := sha256.Sum256(payload)
	sumHex := hex.EncodeToString(sum[:])
	var pkgHits atomic.Int32

	var srv *httptest.Server
	srv = httptest.NewServer(http.HandlerFunc(func(w http.ResponseWriter, r *http.Request) {
		switch r.URL.Path {
		case "/manifest.json":
			key := RecommendedPackageKey(runtime.GOOS, runtime.GOARCH)
			mf := ReleaseManifest{
				App:            "AirOffice",
				Version:        "9.9.9",
				BuildTimestamp: 9999999999,
				Packages: map[string]PackageAsset{
					key: {
						Name:      "AirOffice-9.9.9-test.bin",
						URL:       srv.URL + "/pkg.bin",
						SizeBytes: int64(len(payload)),
						SHA256:    sumHex,
					},
				},
			}
			_ = json.NewEncoder(w).Encode(mf)
		case "/pkg.bin":
			pkgHits.Add(1)
			_, _ = w.Write(payload)
		default:
			http.NotFound(w, r)
		}
	}))
	defer srv.Close()

	mgr := NewUpdateManager(tmpDir, nil)
	mgr.localVer = "1.8.2"
	mgr.localTS = 1000
	if _, err := mgr.CheckNow(srv.URL + "/manifest.json"); err != nil {
		t.Fatalf("CheckNow failed: %v", err)
	}
	if _, err := mgr.DownloadPackage(""); err != nil {
		t.Fatalf("DownloadPackage #1 failed: %v", err)
	}
	if _, err := mgr.DownloadPackage(""); err != nil {
		t.Fatalf("DownloadPackage #2 (fast-path reuse) failed: %v", err)
	}
	if hits := pkgHits.Load(); hits != 1 {
		t.Fatalf("expected 1 HTTP fetch due to pre-downloaded SHA-256 reuse, got %d", hits)
	}

	// Enable silent apply-on-quit & run dryRun
	mgr.SetApplyOnQuit(true)
	if !mgr.ShouldApplyOnQuit() {
		t.Fatalf("expected ShouldApplyOnQuit() == true when ready and enabled")
	}
	if res, err := mgr.ApplySilentlyOnQuit(true); err != nil || !res.OK {
		t.Fatalf("ApplySilentlyOnQuit(dryRun=true) failed: res=%+v err=%v", res, err)
	}
	mgr.CleanupStaleArtifacts()

	// Both recent_paths.json and workspace_state.json MUST remain untouched after updates & cleanup!
	if _, err := os.Stat(recentPathFile); err != nil {
		t.Fatalf("recent_paths.json was lost during update cleanup: %v", err)
	}
	if _, err := os.Stat(ws.Path()); err != nil {
		t.Fatalf("workspace_state.json was lost during update cleanup: %v", err)
	}

	// 4. Verify silent quit-time scripts omit relaunch AND macOS admin prompt
	macZip := filepath.Join(mgr.updatesDir, "AirOffice-Mac-1.8.3-AppleSilicon-arm64.zip")
	winExe := filepath.Join(mgr.updatesDir, "AirOffice-Setup-1.8.3-Windows-x64.exe")
	_ = os.WriteFile(macZip, []byte("zip"), 0o644)
	_ = os.WriteFile(winExe, []byte("exe"), 0o644)

	macSilentRes, err := mgr.applyDarwinWithRelaunch(macZip, true, false)
	if err != nil {
		t.Fatalf("applyDarwinWithRelaunch(relaunch=false) failed: %v", err)
	}
	macSilentBytes, _ := os.ReadFile(macSilentRes.ScriptPath)
	macSilent := string(macSilentBytes)
	if strings.Contains(macSilent, "/usr/bin/open ") {
		t.Fatalf("silent quit macOS script must NOT relaunch AirOffice on quit")
	}
	if strings.Contains(macSilent, "administrator privileges") {
		t.Fatalf("silent quit macOS script must NOT trigger an admin password prompt on quit")
	}
	if !strings.Contains(macSilent, "/usr/bin/xattr") {
		t.Fatalf("silent quit macOS script must still strip quarantine via /usr/bin/xattr")
	}

	winSilentRes, err := mgr.applyWindowsWithRelaunch(winExe, true, false)
	if err != nil {
		t.Fatalf("applyWindowsWithRelaunch(relaunch=false) failed: %v", err)
	}
	winSilentBytes, _ := os.ReadFile(winSilentRes.ScriptPath)
	if strings.Contains(string(winSilentBytes), `start ""`) {
		t.Fatalf("silent quit Windows script must NOT relaunch AirOffice on quit")
	}
}

func TestSilentBackgroundPullMirrorFallbackAndStaleInvalidation(t *testing.T) {
	payloadV1 := []byte("AIROFFICE-SILENT-PKG-V1-PAYLOAD")
	sumV1 := sha256.Sum256(payloadV1)
	sumHexV1 := hex.EncodeToString(sumV1[:])

	payloadV2 := []byte("AIROFFICE-SILENT-PKG-V2-NEWER-BUILD-PAYLOAD")
	sumV2 := sha256.Sum256(payloadV2)
	sumHexV2 := hex.EncodeToString(sumV2[:])

	var serveV2 atomic.Bool
	var primaryHits atomic.Int32
	var mirrorHits atomic.Int32

	var srv *httptest.Server
	srv = httptest.NewServer(http.HandlerFunc(func(w http.ResponseWriter, r *http.Request) {
		key := RecommendedPackageKey(runtime.GOOS, runtime.GOARCH)
		switch r.URL.Path {
		case "/manifest.json":
			if !serveV2.Load() {
				mf := ReleaseManifest{
					App:            "AirOffice",
					Version:        "9.10.0",
					BuildTimestamp: 9999999000,
					Notes:          "v9.10.0 silent pre-download test",
					Packages: map[string]PackageAsset{
						key: {
							Name:              "AirOffice-9.10.0-pkg.bin",
							URL:               srv.URL + "/primary-down",
							PortalDownloadURL: srv.URL + "/mirror-v1",
							SizeBytes:         int64(len(payloadV1)),
							SHA256:            sumHexV1,
						},
					},
				}
				_ = json.NewEncoder(w).Encode(mf)
			} else {
				// Newer build timestamp with SAME filename & DIFFERENT SHA-256
				mf := ReleaseManifest{
					App:            "AirOffice",
					Version:        "9.10.0",
					BuildTimestamp: 9999999500,
					Notes:          "v9.10.0 rebuilt",
					Packages: map[string]PackageAsset{
						key: {
							Name:              "AirOffice-9.10.0-pkg.bin",
							URL:               srv.URL + "/mirror-v2",
							PortalDownloadURL: srv.URL + "/mirror-v2",
							SizeBytes:         int64(len(payloadV2)),
							SHA256:            sumHexV2,
						},
					},
				}
				_ = json.NewEncoder(w).Encode(mf)
			}
		case "/primary-down":
			primaryHits.Add(1)
			http.Error(w, "mirror busy", http.StatusServiceUnavailable)
		case "/mirror-v1":
			mirrorHits.Add(1)
			_, _ = w.Write(payloadV1)
		case "/mirror-v2":
			mirrorHits.Add(1)
			_, _ = w.Write(payloadV2)
		default:
			http.NotFound(w, r)
		}
	}))
	defer srv.Close()

	mgr := NewUpdateManager(t.TempDir(), nil)
	mgr.localVer = "1.13.3"
	mgr.localTS = 1000

	// 1. Check finds v9.10.0 -> PreDownloadInBackground falls back from 503 primary to healthy mirror
	st, err := mgr.CheckNow(srv.URL + "/manifest.json")
	if err != nil || !st.HasUpdate {
		t.Fatalf("CheckNow v1 failed: st=%+v err=%v", st, err)
	}
	mgr.PreDownloadInBackground()

	st = mgr.Status()
	if st.DownloadState != "ready" || !st.VerifiedSHA256 || st.DownloadedVersion != "9.10.0" || st.DownloadedSHA256 != sumHexV1 || st.ReadyAt == "" {
		t.Fatalf("expected silent background download ready with v1 metadata, got %+v", st)
	}
	if primaryHits.Load() < 1 || mirrorHits.Load() != 1 {
		t.Fatalf("expected primary fallback (primary=%d mirror=%d)", primaryHits.Load(), mirrorHits.Load())
	}

	// 2. When a newer build with a DIFFERENT SHA-256 arrives (even same filename), CheckNow MUST invalidate stale ready state!
	serveV2.Store(true)
	st2, err := mgr.CheckNow(srv.URL + "/manifest.json")
	if err != nil {
		t.Fatalf("CheckNow v2 failed: %v", err)
	}
	if st2.DownloadState != "idle" || st2.VerifiedSHA256 || st2.DownloadedSHA256 != "" {
		t.Fatalf("expected stale ready state invalidated on SHA change, got %+v", st2)
	}

	// 3. Re-running PreDownloadInBackground fetches & verifies the brand-new V2 payload
	mgr.PreDownloadInBackground()
	st3 := mgr.Status()
	if st3.DownloadState != "ready" || !st3.VerifiedSHA256 || st3.DownloadedSHA256 != sumHexV2 {
		t.Fatalf("expected v2 ready after silent pull, got %+v", st3)
	}
	if st3.UpdateCacheBytes != int64(len(payloadV2)) {
		t.Fatalf("expected zero disk stacking (only v2=%d bytes), got %d", len(payloadV2), st3.UpdateCacheBytes)
	}

	// 4. Verify buildDownloadCandidateURLs synthesizes direct raw.githubusercontent.com mirror
	cands := buildDownloadCandidateURLs(PackageAsset{
		URL:               "https://github.com/ZhifuXue/airoffice/raw/main/releases/AirOffice-Mac-1.13.4-AppleSilicon-arm64.zip",
		PortalDownloadURL: "https://evergreen-8b.vercel.app/airoffice/download/mac-arm64",
	})
	if len(cands) != 3 || !strings.Contains(cands[1], "raw.githubusercontent.com") {
		t.Fatalf("expected 3 mirror candidates with raw.githubusercontent.com fallback, got %v", cands)
	}
}


