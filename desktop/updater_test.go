package main

import (
	"crypto/sha256"
	"encoding/hex"
	"encoding/json"
	"net/http"
	"net/http/httptest"
	"os"
	"path/filepath"
	"runtime"
	"strings"
	"testing"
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
