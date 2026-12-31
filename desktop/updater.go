package main

import (
	"crypto/sha256"
	"encoding/hex"
	"encoding/json"
	"errors"
	"fmt"
	"io"
	"net/http"
	"os"
	"os/exec"
	"path/filepath"
	"runtime"
	"strconv"
	"strings"
	"sync"
	"sync/atomic"
	"time"
)

// Compile-time injectable build identity:
// -ldflags "-X main.AppVersion=1.13.4 -X main.BuildTimestampStr=... -X main.BuildCommit=..."
var (
	AppVersion        = "1.13.4"
	BuildTimestampStr = "0"
	BuildCommit       = ""
	DefaultPortalURL  = "https://zhifuxue.github.io/airoffice/"
)

var DefaultManifestURLs = []string{
	"https://zhifuxue.github.io/airoffice/manifest.json",
	"https://raw.githubusercontent.com/ZhifuXue/airoffice/main/release-manifest.json",
	"https://evergreen-8b.vercel.app/airoffice/manifest.json",
}

type PackageAsset struct {
	Name              string `json:"name"`
	URL               string `json:"url"`
	PortalDownloadURL string `json:"portalDownloadUrl,omitempty"`
	DriveViewURL      string `json:"driveViewUrl,omitempty"`
	SizeBytes         int64  `json:"sizeBytes"`
	SHA256            string `json:"sha256"`
}

type ReleaseManifest struct {
	App            string                  `json:"app"`
	Version        string                  `json:"version"`
	BuildTimestamp int64                   `json:"buildTimestamp"`
	BuildTimeISO   string                  `json:"buildTimeISO"`
	Commit         string                  `json:"commit,omitempty"`
	PortalURL      string                  `json:"portalUrl,omitempty"`
	PagesURL       string                  `json:"pagesUrl,omitempty"`
	GitHubURL      string                  `json:"githubUrl,omitempty"`
	DriveFolderURL string                  `json:"driveFolderUrl,omitempty"`
	Notes          string                  `json:"notes"`
	Packages       map[string]PackageAsset `json:"packages"`
}

type UpdateStatus struct {
	LocalVersion        string           `json:"localVersion"`
	LocalCommit         string           `json:"localCommit,omitempty"`
	LocalBuildTimestamp int64            `json:"localBuildTimestamp"`
	LocalBuildTimeISO   string           `json:"localBuildTimeISO"`
	PortalURL           string           `json:"portalUrl"`
	PollIntervalSeconds int              `json:"pollIntervalSeconds"`
	HasUpdate           bool             `json:"hasUpdate"`
	Reason              string           `json:"reason"` // "up_to_date" | "new_version" | "newer_build_timestamp"
	RecommendedKey      string           `json:"recommendedKey"`
	LatestManifest      *ReleaseManifest `json:"latestManifest,omitempty"`
	ManifestSourceURL   string           `json:"manifestSourceUrl,omitempty"`
	LastCheckedAt       string           `json:"lastCheckedAt,omitempty"`
	CheckError          string           `json:"checkError,omitempty"`

	// Download & seamless apply state
	DownloadState     string `json:"downloadState"` // "idle" | "downloading" | "ready" | "applying" | "error"
	DownloadKey       string `json:"downloadKey,omitempty"`
	DownloadedVersion string `json:"downloadedVersion,omitempty"`
	DownloadedSHA256  string `json:"downloadedSha256,omitempty"`
	ReadyAt           string `json:"readyAt,omitempty"`
	DownloadedBytes   int64  `json:"downloadedBytes"`
	TotalBytes        int64  `json:"totalBytes"`
	ProgressPct       int    `json:"progressPct"`
	DownloadedPath    string `json:"downloadedPath,omitempty"`
	VerifiedSHA256    bool   `json:"verifiedSha256"`
	DownloadError     string `json:"downloadError,omitempty"`
	UpdateCacheBytes  int64  `json:"updateCacheBytes"`
	CleanedItemsTotal int    `json:"cleanedItemsTotal"`
	CleanedBytesTotal int64  `json:"cleanedBytesTotal"`
	ApplyOnQuit       bool   `json:"applyOnQuit"`
	CanSilentSwap     bool   `json:"canSilentSwap"`
}

type ApplyResult struct {
	OK               bool   `json:"ok"`
	DryRun           bool   `json:"dryRun"`
	Relaunching      bool   `json:"relaunching"`
	Strategy         string `json:"strategy"`
	Installer        string `json:"installer"`
	ScriptPath       string `json:"scriptPath,omitempty"`
	OldBundleRemoved bool   `json:"oldBundleRemoved"`
	InstallerCleaned bool   `json:"installerCleaned"`
	Message          string `json:"message"`
}

type UpdateManager struct {
	mu            sync.RWMutex
	dlMu          sync.Mutex
	dataDir       string
	updatesDir    string
	localVer      string
	localCommit   string
	localTS       int64
	status        UpdateStatus
	httpClient    *http.Client
	dlClient      *http.Client
	manifestURLs  []string
	stopCh        chan struct{}
	stopOnce      sync.Once
	onExitApp     func()
	bgDownloading atomic.Bool
	applyOnQuit   atomic.Bool
	userDeclined  atomic.Bool
	applying      atomic.Bool
}

func NewUpdateManager(dataDir string, onExitApp func()) *UpdateManager {
	updatesDir := filepath.Join(dataDir, "updates")
	_ = os.MkdirAll(updatesDir, 0o755)

	ver, ts, commit := resolveLocalBuildIdentity()
	iso := ""
	if ts > 0 {
		iso = time.Unix(ts, 0).UTC().Format(time.RFC3339)
	}

	m := &UpdateManager{
		dataDir:      dataDir,
		updatesDir:   updatesDir,
		localVer:     ver,
		localCommit:  commit,
		localTS:      ts,
		httpClient:   &http.Client{Timeout: 10 * time.Second},
		dlClient:     &http.Client{Timeout: 15 * time.Minute},
		manifestURLs: append([]string(nil), DefaultManifestURLs...),
		stopCh:       make(chan struct{}),
		onExitApp:    onExitApp,
		status: UpdateStatus{
			LocalVersion:        ver,
			LocalCommit:         commit,
			LocalBuildTimestamp: ts,
			LocalBuildTimeISO:   iso,
			PortalURL:           DefaultPortalURL,
			PollIntervalSeconds: 3600,
			HasUpdate:           false,
			Reason:              "up_to_date",
			RecommendedKey:      RecommendedPackageKey(runtime.GOOS, runtime.GOARCH),
			DownloadState:       "idle",
		},
	}

	m.status.CanSilentSwap = m.CanApplyWithoutElevation()
	// Zero-residue guarantee: immediately purge any leftover installers, .part files,
	// staging folders, .old/.new bundles, and scripts from previous updates at boot!
	m.CleanupStaleArtifacts()
	return m
}

func resolveLocalBuildIdentity() (string, int64, string) {
	ver := strings.TrimSpace(AppVersion)
	if ver == "" {
		ver = "1.13.4"
	}
	ts, _ := strconv.ParseInt(strings.TrimSpace(BuildTimestampStr), 10, 64)
	commit := strings.TrimSpace(BuildCommit)
	if ts == 0 {
		if exe, err := os.Executable(); err == nil {
			if st, err := os.Stat(exe); err == nil {
				ts = st.ModTime().UTC().Unix()
			}
		}
	}
	return ver, ts, commit
}

func RecommendedPackageKey(goos, goarch string) string {
	switch goos {
	case "windows":
		return "win-x64-setup"
	case "darwin":
		if goarch == "arm64" {
			return "mac-arm64"
		}
		return "mac-x64"
	default:
		return "linux-portable"
	}
}

func CompareSemver(a, b string) int {
	parse := func(v string) [3]int {
		v = strings.TrimPrefix(strings.TrimSpace(strings.ToLower(v)), "v")
		if dash := strings.IndexByte(v, '-'); dash >= 0 {
			v = v[:dash]
		}
		parts := strings.Split(v, ".")
		var out [3]int
		for i := 0; i < 3 && i < len(parts); i++ {
			out[i], _ = strconv.Atoi(parts[i])
		}
		return out
	}
	pa, pb := parse(a), parse(b)
	for i := 0; i < 3; i++ {
		if pa[i] > pb[i] {
			return 1
		}
		if pa[i] < pb[i] {
			return -1
		}
	}
	return 0
}

func CompareBuilds(localVer string, localTS int64, remoteVer string, remoteTS int64) (bool, string) {
	cmp := CompareSemver(remoteVer, localVer)
	if cmp > 0 {
		return true, "new_version"
	}
	if cmp < 0 {
		return false, "up_to_date"
	}
	if localTS > 0 && remoteTS > localTS+30 {
		return true, "newer_build_timestamp"
	}
	return false, "up_to_date"
}

func dirSizeBytes(path string) int64 {
	var total int64
	_ = filepath.Walk(path, func(_ string, info os.FileInfo, err error) error {
		if err == nil && info != nil && !info.IsDir() {
			total += info.Size()
		}
		return nil
	})
	return total
}

// CleanupStaleArtifacts guarantees zero disk bloat across repeated upgrades by deleting
// all downloaded installers, partial downloads, temp scripts, and stale .old/.new bundles.
func (m *UpdateManager) CleanupStaleArtifacts() (int, int64) {
	removed := 0
	var freed int64

	if entries, err := os.ReadDir(m.updatesDir); err == nil {
		for _, e := range entries {
			full := filepath.Join(m.updatesDir, e.Name())
			sz := dirSizeBytes(full)
			if os.RemoveAll(full) == nil {
				removed++
				freed += sz
			}
		}
	}

	// Clean any stale old/new binary or bundle leftovers left beside the installed app
	stalePaths := []string{"/tmp/airoffice-update.log"}
	if exe, err := os.Executable(); err == nil {
		stalePaths = append(stalePaths, exe+".old", exe+".new")
		if runtime.GOOS == "darwin" {
			if idx := strings.Index(exe, ".app/"); idx > 0 {
				bundle := exe[:idx+4]
				stalePaths = append(stalePaths, bundle+".old", bundle+".new")
			}
		}
	}
	if runtime.GOOS == "darwin" {
		home, _ := os.UserHomeDir()
		stalePaths = append(stalePaths,
			"/Applications/AirOffice.app.old",
			"/Applications/AirOffice.app.new",
			filepath.Join(home, "Applications", "AirOffice.app.old"),
			filepath.Join(home, "Applications", "AirOffice.app.new"),
		)
	}

	seen := make(map[string]bool)
	for _, p := range stalePaths {
		if p == "" || seen[p] {
			continue
		}
		seen[p] = true
		if _, err := os.Stat(p); err == nil {
			sz := dirSizeBytes(p)
			if os.RemoveAll(p) == nil {
				removed++
				freed += sz
			}
		}
	}

	remaining := dirSizeBytes(m.updatesDir)
	m.mu.Lock()
	m.status.UpdateCacheBytes = remaining
	m.status.CleanedItemsTotal += removed
	m.status.CleanedBytesTotal += freed
	if m.status.DownloadState == "ready" && remaining == 0 {
		m.status.DownloadState = "idle"
		m.status.DownloadedPath = ""
		m.status.DownloadedVersion = ""
		m.status.DownloadedSHA256 = ""
		m.status.ReadyAt = ""
		m.status.VerifiedSHA256 = false
		m.status.ProgressPct = 0
	}
	m.mu.Unlock()
	return removed, freed
}

func isDirWritable(dir string) bool {
	if strings.TrimSpace(dir) == "" {
		return false
	}
	f, err := os.CreateTemp(dir, ".airoffice-write-check-*")
	if err != nil {
		return false
	}
	name := f.Name()
	_ = f.Close()
	_ = os.Remove(name)
	return true
}

func (m *UpdateManager) CanApplyWithoutElevation() bool {
	switch runtime.GOOS {
	case "darwin":
		appDst := "/Applications/AirOffice.app"
		if exe, err := os.Executable(); err == nil {
			if idx := strings.Index(exe, ".app/"); idx > 0 {
				appDst = exe[:idx+4]
			}
		}
		parent := filepath.Dir(appDst)
		if !isDirWritable(parent) {
			return false
		}
		if st, err := os.Stat(appDst); err == nil && st.IsDir() {
			return isDirWritable(appDst)
		}
		return true
	case "windows":
		if exe, err := os.Executable(); err == nil && exe != "" {
			return isDirWritable(filepath.Dir(exe))
		}
		return isDirWritable(filepath.Join(os.Getenv("LOCALAPPDATA"), "Programs", "AirOffice"))
	default:
		if exe, err := os.Executable(); err == nil && exe != "" {
			return isDirWritable(filepath.Dir(exe))
		}
		return false
	}
}

func (m *UpdateManager) SetApplyOnQuit(enabled bool) UpdateStatus {
	m.applyOnQuit.Store(enabled)
	if enabled {
		m.userDeclined.Store(false)
		if !m.ShouldApplyOnQuit() {
			go m.PreDownloadInBackground()
		}
	} else {
		m.userDeclined.Store(true)
	}
	return m.Status()
}

func (m *UpdateManager) ShouldApplyOnQuit() bool {
	if !m.applyOnQuit.Load() || m.userDeclined.Load() {
		return false
	}
	m.mu.RLock()
	ready := m.status.HasUpdate && m.status.DownloadState == "ready" && m.status.VerifiedSHA256 && m.status.DownloadedPath != ""
	dlPath := m.status.DownloadedPath
	m.mu.RUnlock()
	if !ready {
		return false
	}
	st, err := os.Stat(dlPath)
	return err == nil && !st.IsDir()
}

// PreDownloadInBackground silently downloads and SHA-256 verifies a detected update
// with multi-mirror fallback and gentle backoff retries so the UI only prompts the user
// to restart AFTER the installer is completely ready and verified on disk.
func (m *UpdateManager) PreDownloadInBackground() {
	if !m.bgDownloading.CompareAndSwap(false, true) {
		return
	}
	defer m.bgDownloading.Store(false)

	retryWaits := []time.Duration{4 * time.Second, 12 * time.Second}
	for attempt := 0; attempt <= len(retryWaits); attempt++ {
		m.mu.RLock()
		need := m.status.HasUpdate && m.status.DownloadState != "ready" && m.status.DownloadState != "downloading" && m.status.DownloadState != "applying" && m.status.LatestManifest != nil
		m.mu.RUnlock()
		if !need {
			return
		}
		if _, err := m.DownloadPackage(""); err == nil {
			if !m.userDeclined.Load() && m.CanApplyWithoutElevation() {
				m.applyOnQuit.Store(true)
			}
			return
		}
		if attempt < len(retryWaits) {
			select {
			case <-time.After(retryWaits[attempt]):
			case <-m.stopCh:
				return
			}
		}
	}
}

func (m *UpdateManager) StartHourlyAutoCheck(interval time.Duration) {
	if interval <= 0 {
		interval = time.Hour
	}
	runCheckAndPreStage := func() {
		if st, err := m.CheckNow(""); err == nil && st.HasUpdate && st.DownloadState != "ready" {
			go m.PreDownloadInBackground()
		}
	}
	go func() {
		select {
		case <-time.After(1 * time.Second):
			runCheckAndPreStage()
		case <-m.stopCh:
			return
		}
		ticker := time.NewTicker(interval)
		defer ticker.Stop()
		for {
			select {
			case <-ticker.C:
				runCheckAndPreStage()
			case <-m.stopCh:
				return
			}
		}
	}()
}

func (m *UpdateManager) Stop() {
	m.stopOnce.Do(func() {
		close(m.stopCh)
	})
}

func (m *UpdateManager) Status() UpdateStatus {
	remaining := dirSizeBytes(m.updatesDir)
	m.mu.Lock()
	m.status.UpdateCacheBytes = remaining
	m.status.ApplyOnQuit = m.applyOnQuit.Load()
	m.status.CanSilentSwap = m.CanApplyWithoutElevation()
	st := m.status
	m.mu.Unlock()
	return st
}

func (m *UpdateManager) CheckNow(overrideURL string) (UpdateStatus, error) {
	urls := []string{}
	if strings.TrimSpace(overrideURL) != "" {
		urls = append(urls, strings.TrimSpace(overrideURL))
	} else if envURL := strings.TrimSpace(os.Getenv("AIROFFICE_UPDATE_MANIFEST_URL")); envURL != "" {
		urls = append(urls, envURL)
	} else {
		urls = append(urls, m.manifestURLs...)
	}

	var best *ReleaseManifest
	var bestSource string
	var lastErr error

	for _, u := range urls {
		mf, err := m.fetchManifest(u)
		if err != nil {
			lastErr = err
			continue
		}
		if best == nil {
			best = mf
			bestSource = u
			continue
		}
		if isNewer, _ := CompareBuilds(best.Version, best.BuildTimestamp, mf.Version, mf.BuildTimestamp); isNewer {
			best = mf
			bestSource = u
		}
	}

	nowISO := time.Now().UTC().Format(time.RFC3339)
	m.mu.Lock()
	defer m.mu.Unlock()
	m.status.LastCheckedAt = nowISO
	m.status.UpdateCacheBytes = dirSizeBytes(m.updatesDir)
	m.status.ApplyOnQuit = m.applyOnQuit.Load()
	m.status.CanSilentSwap = m.CanApplyWithoutElevation()

	if best == nil {
		if lastErr == nil {
			lastErr = errors.New("无法连接云端更新清单（当前处于离线模式，本地办公功能 100% 正常）")
		}
		m.status.CheckError = lastErr.Error()
		return m.status, lastErr
	}

	m.status.CheckError = ""
	m.status.LatestManifest = best
	m.status.ManifestSourceURL = bestSource
	if best.PagesURL != "" {
		m.status.PortalURL = best.PagesURL
	} else if best.PortalURL != "" {
		m.status.PortalURL = best.PortalURL
	}

	hasUpd, reason := CompareBuilds(m.localVer, m.localTS, best.Version, best.BuildTimestamp)
	m.status.HasUpdate = hasUpd
	m.status.Reason = reason
	// If a brand-new build/SHA arrived while an older package was staged as "ready", invalidate it so the newer one downloads!
	if m.status.DownloadState == "ready" {
		if !hasUpd {
			m.status.DownloadState = "idle"
			m.status.VerifiedSHA256 = false
			m.status.DownloadedPath = ""
			m.status.DownloadedVersion = ""
			m.status.DownloadedSHA256 = ""
			m.status.ReadyAt = ""
			m.status.ProgressPct = 0
		} else if asset, ok := best.Packages[m.status.RecommendedKey]; ok {
			latestSHA := strings.ToLower(strings.TrimSpace(asset.SHA256))
			if latestSHA != "" && m.status.DownloadedSHA256 != "" && latestSHA != m.status.DownloadedSHA256 {
				m.status.DownloadState = "idle"
				m.status.VerifiedSHA256 = false
				m.status.DownloadedPath = ""
				m.status.DownloadedVersion = ""
				m.status.DownloadedSHA256 = ""
				m.status.ReadyAt = ""
				m.status.ProgressPct = 0
			}
		}
	}
	return m.status, nil
}

func (m *UpdateManager) fetchManifest(rawURL string) (*ReleaseManifest, error) {
	req, err := http.NewRequest(http.MethodGet, rawURL, nil)
	if err != nil {
		return nil, err
	}
	req.Header.Set("Cache-Control", "no-cache")
	req.Header.Set("User-Agent", "AirOffice-Updater/"+AppVersion)

	resp, err := m.httpClient.Do(req)
	if err != nil {
		return nil, err
	}
	defer resp.Body.Close()

	if resp.StatusCode != http.StatusOK {
		return nil, fmt.Errorf("manifest HTTP %d", resp.StatusCode)
	}
	body, err := io.ReadAll(io.LimitReader(resp.Body, 2*1024*1024))
	if err != nil {
		return nil, err
	}
	var mf ReleaseManifest
	if err := json.Unmarshal(body, &mf); err != nil {
		return nil, fmt.Errorf("invalid manifest JSON: %w", err)
	}
	if strings.TrimSpace(mf.Version) == "" {
		return nil, errors.New("manifest missing version")
	}
	return &mf, nil
}

func shortHashPrefix(s string) string {
	if len(s) <= 12 {
		return s
	}
	return s[:12]
}

func buildDownloadCandidateURLs(asset PackageAsset) []string {
	seen := make(map[string]bool)
	out := make([]string, 0, 3)
	add := func(u string) {
		u = strings.TrimSpace(u)
		if u == "" || seen[u] {
			return
		}
		seen[u] = true
		out = append(out, u)
	}
	primary := strings.TrimSpace(asset.URL)
	add(primary)
	// Direct raw.githubusercontent.com fallback skips github.com redirect hop if primary throttles
	const ghPrefix = "https://github.com/ZhifuXue/airoffice/raw/main/"
	if strings.HasPrefix(primary, ghPrefix) {
		add("https://raw.githubusercontent.com/ZhifuXue/airoffice/main/" + strings.TrimPrefix(primary, ghPrefix))
	}
	add(asset.PortalDownloadURL)
	return out
}

func (m *UpdateManager) downloadFromURL(rawURL string, partPath string, fallbackTotal int64) (string, error) {
	req, err := http.NewRequest(http.MethodGet, rawURL, nil)
	if err != nil {
		return "", err
	}
	req.Header.Set("User-Agent", "AirOffice-Updater/"+AppVersion)

	resp, err := m.dlClient.Do(req)
	if err != nil {
		return "", err
	}
	defer resp.Body.Close()
	if resp.StatusCode != http.StatusOK {
		return "", fmt.Errorf("安装包下载失败 (HTTP %d)", resp.StatusCode)
	}

	out, err := os.Create(partPath)
	if err != nil {
		return "", err
	}

	total := resp.ContentLength
	if total <= 0 {
		total = fallbackTotal
	}

	hasher := sha256.New()
	buf := make([]byte, 128*1024)
	var written int64
	for {
		n, rerr := resp.Body.Read(buf)
		if n > 0 {
			if _, werr := out.Write(buf[:n]); werr != nil {
				_ = out.Close()
				_ = os.Remove(partPath)
				return "", werr
			}
			_, _ = hasher.Write(buf[:n])
			written += int64(n)
			m.mu.Lock()
			m.status.DownloadedBytes = written
			if total > 0 {
				m.status.TotalBytes = total
				pct := int((written * 100) / total)
				if pct > 99 {
					pct = 99
				}
				if pct < 1 {
					pct = 1
				}
				m.status.ProgressPct = pct
			}
			m.mu.Unlock()
		}
		if rerr == io.EOF {
			break
		}
		if rerr != nil {
			_ = out.Close()
			_ = os.Remove(partPath)
			return "", rerr
		}
	}
	if err := out.Close(); err != nil {
		_ = os.Remove(partPath)
		return "", err
	}
	return hex.EncodeToString(hasher.Sum(nil)), nil
}

func (m *UpdateManager) DownloadPackage(pkgKey string) (UpdateStatus, error) {
	m.dlMu.Lock()
	defer m.dlMu.Unlock()

	m.mu.RLock()
	manifest := m.status.LatestManifest
	if pkgKey == "" {
		pkgKey = m.status.RecommendedKey
	}
	alreadyReady := m.status.DownloadState == "ready" && m.status.VerifiedSHA256 && m.status.DownloadKey == pkgKey && m.status.DownloadedPath != ""
	existingPath := m.status.DownloadedPath
	existingSHA := m.status.DownloadedSHA256
	m.mu.RUnlock()

	if manifest == nil {
		if _, err := m.CheckNow(""); err != nil {
			return m.Status(), err
		}
		m.mu.RLock()
		manifest = m.status.LatestManifest
		m.mu.RUnlock()
	}
	if manifest == nil {
		return m.Status(), errors.New("未加载到云端版本清单")
	}

	asset, ok := manifest.Packages[pkgKey]
	if !ok || strings.TrimSpace(asset.URL) == "" {
		return m.Status(), fmt.Errorf("未找到适配当前系统的安装包：%s", pkgKey)
	}
	expectedSHA := strings.ToLower(strings.TrimSpace(asset.SHA256))
	if len(expectedSHA) != 64 {
		shaErr := fmt.Errorf("更新清单缺少有效的 64 位 SHA-256 签名（已拒绝不安全下载）")
		m.failDownload(shaErr)
		return m.Status(), shaErr
	}

	safeName := filepath.Base(strings.TrimSpace(asset.Name))
	if safeName == "" || safeName == "." || safeName == "/" {
		safeName = fmt.Sprintf("AirOffice-%s-%s.pkg", manifest.Version, pkgKey)
	}
	destPath := filepath.Join(m.updatesDir, safeName)

	// Fast path: reuse already background-downloaded & SHA-256 verified package in 0ms!
	if alreadyReady && existingPath == destPath && existingSHA == expectedSHA {
		if st, err := os.Stat(destPath); err == nil && !st.IsDir() && (asset.SizeBytes <= 0 || st.Size() == asset.SizeBytes) {
			return m.Status(), nil
		}
	}

	// Purge ANY older downloaded installers first so disk usage NEVER stacks across multiple updates!
	m.CleanupStaleArtifacts()
	_ = os.MkdirAll(m.updatesDir, 0o755)
	partPath := destPath + ".part"

	m.mu.Lock()
	m.status.DownloadState = "downloading"
	m.status.DownloadKey = pkgKey
	m.status.DownloadedBytes = 0
	m.status.TotalBytes = asset.SizeBytes
	m.status.ProgressPct = 1
	m.status.DownloadError = ""
	m.status.VerifiedSHA256 = false
	m.status.DownloadedPath = ""
	m.status.DownloadedVersion = ""
	m.status.DownloadedSHA256 = ""
	m.status.ReadyAt = ""
	m.mu.Unlock()

	candidates := buildDownloadCandidateURLs(asset)
	var actual string
	var lastErr error
	for _, dlURL := range candidates {
		_ = os.Remove(partPath)
		m.mu.Lock()
		m.status.DownloadedBytes = 0
		m.status.ProgressPct = 1
		m.mu.Unlock()

		sum, err := m.downloadFromURL(dlURL, partPath, asset.SizeBytes)
		if err != nil {
			lastErr = err
			continue
		}
		if sum != expectedSHA {
			_ = os.Remove(partPath)
			lastErr = fmt.Errorf("SHA-256 完整性校验未通过（已自动删除损坏包）: expected %s, got %s", shortHashPrefix(expectedSHA), shortHashPrefix(sum))
			continue
		}
		actual = sum
		lastErr = nil
		break
	}
	if lastErr != nil {
		_ = os.Remove(partPath)
		m.failDownload(lastErr)
		return m.Status(), lastErr
	}

	_ = os.Remove(destPath)
	if err := os.Rename(partPath, destPath); err != nil {
		_ = os.Remove(partPath)
		m.failDownload(err)
		return m.Status(), err
	}

	m.mu.Lock()
	m.status.DownloadState = "ready"
	m.status.ProgressPct = 100
	m.status.DownloadedPath = destPath
	m.status.DownloadedVersion = manifest.Version
	m.status.DownloadedSHA256 = actual
	m.status.ReadyAt = time.Now().UTC().Format(time.RFC3339)
	m.status.VerifiedSHA256 = true
	m.status.UpdateCacheBytes = dirSizeBytes(m.updatesDir)
	m.mu.Unlock()
	return m.Status(), nil
}

func (m *UpdateManager) failDownload(err error) {
	m.mu.Lock()
	m.status.DownloadState = "error"
	m.status.DownloadError = err.Error()
	m.status.UpdateCacheBytes = dirSizeBytes(m.updatesDir)
	m.mu.Unlock()
}

// Apply performs atomic replacement of the installed app, deletes the old binary/bundle,
// deletes the downloaded new installer and all staging/temp files, and relaunches cleanly.
func (m *UpdateManager) Apply(dryRun bool) (*ApplyResult, error) {
	return m.applyInternal(dryRun, true)
}

// ApplySilentlyOnQuit performs a completely silent, non-relaunching background swap
// when the user closes AirOffice, ONLY if the app bundle/binary is directly writable
// without any elevation/password prompt. User data in ~/.airoffice/ is never touched.
func (m *UpdateManager) ApplySilentlyOnQuit(dryRun bool) (*ApplyResult, error) {
	if !m.ShouldApplyOnQuit() {
		return nil, errors.New("未启用退出时自动升级或更新包尚未就绪")
	}
	if !dryRun && !m.CanApplyWithoutElevation() {
		return nil, errors.New("目标应用目录需要管理员权限，跳过退出静默替换")
	}
	return m.applyInternal(dryRun, false)
}

func (m *UpdateManager) applyInternal(dryRun bool, relaunch bool) (*ApplyResult, error) {
	if !dryRun && !m.applying.CompareAndSwap(false, true) {
		return nil, errors.New("更新正在执行中，请稍候")
	}

	m.mu.RLock()
	dlPath := m.status.DownloadedPath
	prevState := m.status.DownloadState
	m.mu.RUnlock()

	restoreOnFail := func() {
		if !dryRun {
			m.applying.Store(false)
		}
		m.mu.Lock()
		if m.status.DownloadState == "applying" {
			m.status.DownloadState = prevState
		}
		m.mu.Unlock()
	}

	if dlPath == "" {
		restoreOnFail()
		return nil, errors.New("未找到已下载并校验的更新包")
	}
	if st, err := os.Stat(dlPath); err != nil || st.IsDir() {
		restoreOnFail()
		return nil, fmt.Errorf("更新安装包不存在: %s", dlPath)
	}

	m.mu.Lock()
	m.status.DownloadState = "applying"
	m.mu.Unlock()

	var (
		res *ApplyResult
		err error
	)
	switch runtime.GOOS {
	case "windows":
		res, err = m.applyWindowsWithRelaunch(dlPath, dryRun, relaunch)
	case "darwin":
		res, err = m.applyDarwinWithRelaunch(dlPath, dryRun, relaunch)
	default:
		res, err = m.applyLinuxWithRelaunch(dlPath, dryRun, relaunch)
	}
	if err != nil {
		restoreOnFail()
		return nil, err
	}
	if dryRun {
		m.mu.Lock()
		m.status.DownloadState = prevState
		m.mu.Unlock()
	}
	return res, nil
}

func (m *UpdateManager) applyWindows(dlPath string, dryRun bool) (*ApplyResult, error) {
	return m.applyWindowsWithRelaunch(dlPath, dryRun, true)
}

func (m *UpdateManager) applyWindowsWithRelaunch(dlPath string, dryRun bool, relaunch bool) (*ApplyResult, error) {
	exePath, _ := os.Executable()
	installDir := filepath.Dir(exePath)
	relaunchExe := filepath.Join(os.Getenv("LOCALAPPDATA"), "Programs", "AirOffice", "AirOffice.exe")
	if _, err := os.Stat(exePath); err == nil {
		relaunchExe = exePath
	}

	scriptPath := filepath.Join(m.updatesDir, "apply-seamless-update.cmd")
	var relaunchLine string
	if relaunch {
		if strings.Contains(strings.ToLower(filepath.Base(dlPath)), "setup") {
			relaunchLine = fmt.Sprintf("if exist \"%s\" start \"\" \"%s\"\r\n", relaunchExe, relaunchExe)
		} else {
			relaunchLine = fmt.Sprintf("start \"\" \"%s\"\r\n", exePath)
		}
	}

	var script string
	if strings.Contains(strings.ToLower(filepath.Base(dlPath)), "setup") {
		// Force-close any lingering old AirOffice.exe -> silent NSIS overwrite -> delete downloaded installer -> optional relaunch -> self-delete
		script = fmt.Sprintf(
			"@echo off\r\nping 127.0.0.1 -n 2 > nul\r\ntaskkill /F /IM AirOffice.exe > nul 2>&1\r\nping 127.0.0.1 -n 2 > nul\r\nstart /wait \"\" \"%s\" /S\r\ndel /f /q \"%s\" > nul 2>&1\r\ndel /f /q \"%s\\*.old\" \"%s\\*.part\" \"%s\\*.exe\" \"%s\\*.zip\" > nul 2>&1\r\n%s(goto) 2>nul & del /f /q \"%%~f0\"\r\n",
			dlPath, dlPath, installDir, m.updatesDir, m.updatesDir, m.updatesDir, relaunchLine,
		)
	} else {
		// Force-close lingering old exe -> Portable single-exe atomic swap -> delete old exe & installer -> optional relaunch -> self-delete
		script = fmt.Sprintf(
			"@echo off\r\nping 127.0.0.1 -n 2 > nul\r\ntaskkill /F /IM AirOffice.exe > nul 2>&1\r\nping 127.0.0.1 -n 2 > nul\r\nmove /y \"%s\" \"%s.old\" > nul 2>&1\r\nmove /y \"%s\" \"%s\" > nul 2>&1\r\ndel /f /q \"%s.old\" \"%s\\*.part\" \"%s\\*.exe\" > nul 2>&1\r\n%s(goto) 2>nul & del /f /q \"%%~f0\"\r\n",
			exePath, exePath, dlPath, exePath, exePath, m.updatesDir, m.updatesDir, relaunchLine,
		)
	}

	if err := os.WriteFile(scriptPath, []byte(script), 0o755); err != nil {
		return nil, err
	}
	if !dryRun {
		cmd := exec.Command("cmd.exe", "/C", "start", "", "/B", scriptPath)
		if err := cmd.Start(); err != nil {
			return nil, err
		}
		if relaunch && m.onExitApp != nil {
			go func() {
				time.Sleep(350 * time.Millisecond)
				m.onExitApp()
			}()
		}
	}

	return &ApplyResult{
		OK:               true,
		DryRun:           dryRun,
		Relaunching:      !dryRun && relaunch,
		Strategy:         "windows-silent-swap-zero-residue",
		Installer:        dlPath,
		ScriptPath:       scriptPath,
		OldBundleRemoved: true,
		InstallerCleaned: true,
		Message:          "Windows 无感升级已启动：完整保留打开记录与工作区，自动覆盖新版并清理安装包。",
	}, nil
}

func (m *UpdateManager) applyDarwin(dlPath string, dryRun bool) (*ApplyResult, error) {
	return m.applyDarwinWithRelaunch(dlPath, dryRun, true)
}

func (m *UpdateManager) applyDarwinWithRelaunch(dlPath string, dryRun bool, relaunch bool) (*ApplyResult, error) {
	appDst := "/Applications/AirOffice.app"
	if exe, err := os.Executable(); err == nil {
		if idx := strings.Index(exe, ".app/"); idx > 0 {
			appDst = exe[:idx+4]
		}
	}
	scriptPath := filepath.Join(m.updatesDir, "apply-seamless-update.sh")
	elevationBranch := `  /usr/bin/osascript -e "do shell script \"rm -rf '${APP_DST}.new' '${APP_DST}.old' && ditto '${NEW_APP}' '${APP_DST}.new' && ([ ! -e '${APP_DST}' ] || mv '${APP_DST}' '${APP_DST}.old') && mv '${APP_DST}.new' '${APP_DST}' && rm -rf '${APP_DST}.old' && chown -R '${ME_USER}:staff' '${APP_DST}' && /usr/bin/xattr -cr '${APP_DST}'\" with administrator privileges"`
	relaunchCmd := `/usr/bin/open "$APP_DST"`
	if !relaunch {
		// Truly silent quit-time update: NEVER pop up an unexpected password prompt or reopen a window!
		elevationBranch = `  echo "Skipping quit-time silent update (requires write permission on $APP_DST)"; exit 0`
		relaunchCmd = `# silent quit-time update: do not reopen window`
	}

	// Uses absolute /usr/bin/xattr & /usr/bin/codesign to avoid Python pip xattr PATH shadowing!
	script := fmt.Sprintf(`#!/bin/bash
set -euo pipefail
LOG="/tmp/airoffice-update.log"
exec >>"$LOG" 2>&1
echo "=== AirOffice Seamless macOS Update $(date) ==="
APP_DST=%q
DL_ZIP=%q
UPDATES_DIR=%q
STAGE_DIR="$UPDATES_DIR/macos-stage-$$"
ME_USER="$(id -un)"

cleanup_all() {
  rm -rf "$STAGE_DIR" "${APP_DST}.new" "${APP_DST}.old" 2>/dev/null || true
}
trap cleanup_all EXIT

# 1. Wait cleanly for running AirOffice AND any legacy Cocoa window (AirOfficeAppDelegate) to exit.
#    ALWAYS kill AirOffice host FIRST before legacy osascript so pre-v1.8.2 builds never fall through to Chrome --app=127.0.0.1!
for _ in 1 2 3 4 5 6 7 8 9 10 11 12; do
  if ! pgrep -x "AirOffice" >/dev/null 2>&1 && ! pgrep -f "[A]irOfficeAppDelegate" >/dev/null 2>&1; then
    break
  fi
  sleep 0.4
done
pkill -x "AirOffice" >/dev/null 2>&1 || true
sleep 0.25
pkill -9 -x "AirOffice" >/dev/null 2>&1 || true
sleep 0.1
pkill -f "[A]irOfficeAppDelegate" >/dev/null 2>&1 || true
sleep 0.15
pkill -9 -f "[A]irOfficeAppDelegate" >/dev/null 2>&1 || true
sleep 0.15

# 2. Extract new bundle, clear quarantine with system /usr/bin/xattr, and ad-hoc sign
mkdir -p "$STAGE_DIR"
ditto -x -k "$DL_ZIP" "$STAGE_DIR"
NEW_APP="$STAGE_DIR/AirOffice.app"
if [ ! -d "$NEW_APP" ]; then
  NEW_APP="$(find "$STAGE_DIR" -maxdepth 2 -name "AirOffice.app" -type d | head -n 1 || true)"
fi
if [ -z "$NEW_APP" ] || [ ! -d "$NEW_APP" ]; then
  echo "ERROR: AirOffice.app not found inside $DL_ZIP"
  exit 1
fi

/usr/bin/xattr -cr "$NEW_APP" 2>/dev/null || true
chmod +x "$NEW_APP/Contents/MacOS/AirOffice" 2>/dev/null || true
/usr/bin/codesign --force --deep --sign - "$NEW_APP" >/dev/null 2>&1 || true

# 3. Atomic swap & IMMEDIATE deletion of old bundle (NEVER touches ~/.airoffice/ user records!)
APP_PARENT="$(dirname "$APP_DST")"
if [ -w "$APP_PARENT" ] && ( [ ! -e "$APP_DST" ] || [ -w "$APP_DST" ] ); then
  rm -rf "${APP_DST}.new" "${APP_DST}.old"
  ditto "$NEW_APP" "${APP_DST}.new"
  [ -e "$APP_DST" ] && mv "$APP_DST" "${APP_DST}.old"
  mv "${APP_DST}.new" "$APP_DST"
  rm -rf "${APP_DST}.old"
else
%s
fi

# 4. Zero-residue cleanup: delete downloaded zip, staging dir, duplicate user copy, log & self script
rm -rf "$STAGE_DIR" "${APP_DST}.new" "${APP_DST}.old"
rm -f "$DL_ZIP"
rm -rf "$UPDATES_DIR"/*.zip "$UPDATES_DIR"/*.dmg "$UPDATES_DIR"/*.part "$UPDATES_DIR"/macos-stage-* 2>/dev/null || true
if [ "$APP_DST" = "/Applications/AirOffice.app" ] && [ -d "$HOME/Applications/AirOffice.app" ]; then
  rm -rf "$HOME/Applications/AirOffice.app" 2>/dev/null || true
fi
/System/Library/Frameworks/CoreServices.framework/Frameworks/LaunchServices.framework/Support/lsregister -f "$APP_DST" >/dev/null 2>&1 || true

%s
rm -f "$LOG" "$0" 2>/dev/null || true
`, appDst, dlPath, m.updatesDir, elevationBranch, relaunchCmd)

	if err := os.WriteFile(scriptPath, []byte(script), 0o755); err != nil {
		return nil, err
	}
	if !dryRun {
		cmd := exec.Command("/bin/bash", "-c", fmt.Sprintf("nohup /bin/bash %q >/tmp/airoffice-update.log 2>&1 </dev/null &", scriptPath))
		if err := cmd.Start(); err != nil {
			return nil, err
		}
		if relaunch && m.onExitApp != nil {
			go func() {
				time.Sleep(350 * time.Millisecond)
				m.onExitApp()
			}()
		}
	}

	return &ApplyResult{
		OK:               true,
		DryRun:           dryRun,
		Relaunching:      !dryRun && relaunch,
		Strategy:         "macos-atomic-bundle-swap-zero-residue",
		Installer:        dlPath,
		ScriptPath:       scriptPath,
		OldBundleRemoved: true,
		InstallerCleaned: true,
		Message:          "macOS 原子替换无感升级已启动：完整保留打开记录与工作区，自动替换新版并清理安装包。",
	}, nil
}

func (m *UpdateManager) applyLinux(dlPath string, dryRun bool) (*ApplyResult, error) {
	return m.applyLinuxWithRelaunch(dlPath, dryRun, true)
}

func (m *UpdateManager) applyLinuxWithRelaunch(dlPath string, dryRun bool, relaunch bool) (*ApplyResult, error) {
	stageDir := filepath.Join(m.updatesDir, fmt.Sprintf("linux-stage-%d", time.Now().UnixNano()))
	_ = os.MkdirAll(stageDir, 0o755)
	defer func() {
		if !dryRun {
			_ = os.RemoveAll(stageDir)
			_ = os.Remove(dlPath)
			m.CleanupStaleArtifacts()
		}
	}()

	var newBin string
	if strings.HasSuffix(dlPath, ".tar.gz") {
		if err := exec.Command("tar", "-xzf", dlPath, "-C", stageDir).Run(); err != nil {
			return nil, fmt.Errorf("解压更新包失败: %w", err)
		}
		_ = filepath.Walk(stageDir, func(p string, info os.FileInfo, err error) error {
			if err == nil && info != nil && !info.IsDir() && info.Name() == "airoffice" {
				newBin = p
			}
			return nil
		})
	} else {
		newBin = dlPath
	}

	if newBin == "" {
		return nil, errors.New("更新包中未找到 airoffice 可执行文件")
	}

	exePath, _ := os.Executable()
	if !dryRun && exePath != "" {
		// Copy into target dir first so os.Rename is strictly atomic on the same filesystem
		tmpDst := exePath + ".new"
		in, err := os.Open(newBin)
		if err != nil {
			return nil, err
		}
		out, err := os.OpenFile(tmpDst, os.O_CREATE|os.O_WRONLY|os.O_TRUNC, 0o755)
		if err != nil {
			_ = in.Close()
			return nil, err
		}
		_, copyErr := io.Copy(out, in)
		_ = in.Close()
		_ = out.Close()
		if copyErr != nil {
			_ = os.Remove(tmpDst)
			return nil, copyErr
		}
		if err := os.Rename(tmpDst, exePath); err != nil {
			_ = os.Remove(tmpDst)
			return nil, err
		}
		// Immediately clean staging dir and downloaded tarball before relaunch
		_ = os.RemoveAll(stageDir)
		_ = os.Remove(dlPath)
		m.CleanupStaleArtifacts()

		if relaunch {
			// Relaunch upgraded binary cleanly
			relaunchCmd := exec.Command(exePath)
			_ = relaunchCmd.Start()
			if m.onExitApp != nil {
				go func() {
					time.Sleep(350 * time.Millisecond)
					m.onExitApp()
				}()
			}
		}
	}

	return &ApplyResult{
		OK:               true,
		DryRun:           dryRun,
		Relaunching:      !dryRun && relaunch,
		Strategy:         "linux-atomic-binary-swap-zero-residue",
		Installer:        dlPath,
		ScriptPath:       stageDir,
		OldBundleRemoved: true,
		InstallerCleaned: true,
		Message:          "Linux 原子热替换无感升级完成：已完整保留打开记录与工作区并清理临时文件。",
	}, nil
}
