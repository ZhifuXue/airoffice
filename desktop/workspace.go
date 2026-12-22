package main

import (
	"encoding/json"
	"errors"
	"fmt"
	"net"
	"os"
	"path/filepath"
	"strings"
	"sync"
	"time"
)

const (
	maxWorkspaceStateBytes = 16 * 1024 * 1024 // 16 MB hard cap for workspace_state.json
)

// Deterministic local loopback ports so WebView origin (http://127.0.0.1:47318)
// stays stable across restarts and updates, preserving localStorage & IndexedDB!
var preferredLocalPorts = []int{
	47318, 47319, 47320, 47321, 47322,
	47323, 47324, 47325, 47326, 47327,
}

func listenPreferredLocalPort(headless bool) (net.Listener, error) {
	if !headless {
		for _, port := range preferredLocalPorts {
			ln, err := net.Listen("tcp", fmt.Sprintf("127.0.0.1:%d", port))
			if err == nil {
				return ln, nil
			}
		}
	}
	return net.Listen("tcp", "127.0.0.1:0")
}

// WorkspaceStore persists the user's open tabs, unsaved drafts, active page,
// theme, and full recent-file history directly to ~/.airoffice/workspace_state.json.
// Because it lives on disk outside the app bundle and outside updates/, updates
// and restarts NEVER lose opened records or active documents.
type WorkspaceStore struct {
	mu   sync.RWMutex
	path string
	raw  json.RawMessage
}

func NewWorkspaceStore(appDataDir string) *WorkspaceStore {
	return &WorkspaceStore{
		path: filepath.Join(appDataDir, "workspace_state.json"),
	}
}

func (s *WorkspaceStore) Path() string {
	return s.path
}

// Load reads workspace_state.json from disk and returns all still-existing local
// file paths referenced by openTabs or recentFiles so they can be auto-authorized.
func (s *WorkspaceStore) Load() []string {
	data, err := os.ReadFile(s.path)
	if err != nil || len(data) == 0 || len(data) > maxWorkspaceStateBytes {
		return nil
	}
	if !json.Valid(data) {
		return nil
	}
	s.mu.Lock()
	s.raw = append(json.RawMessage(nil), data...)
	s.mu.Unlock()
	return extractExistingWorkspacePaths(data)
}

func (s *WorkspaceStore) GetRaw() json.RawMessage {
	s.mu.RLock()
	defer s.mu.RUnlock()
	if len(s.raw) == 0 {
		return nil
	}
	cp := make(json.RawMessage, len(s.raw))
	copy(cp, s.raw)
	return cp
}

func (s *WorkspaceStore) Save(data []byte) ([]string, error) {
	if len(data) == 0 {
		return nil, errors.New("empty workspace state payload")
	}
	if len(data) > maxWorkspaceStateBytes {
		return nil, fmt.Errorf("workspace state exceeds limit (%d bytes)", maxWorkspaceStateBytes)
	}
	// Ensure valid JSON object
	var obj map[string]json.RawMessage
	if err := json.Unmarshal(data, &obj); err != nil {
		return nil, fmt.Errorf("invalid workspace JSON: %w", err)
	}

	s.mu.Lock()
	defer s.mu.Unlock()
	// Never let a pagehide/beforeunload Save beacon overwrite a stamped postUpdateNotice;
	// only ClearPostUpdateNotice() after the new version starts may clear it.
	if _, hasNotice := obj["postUpdateNotice"]; !hasNotice && len(s.raw) > 0 {
		var prev map[string]json.RawMessage
		if err := json.Unmarshal(s.raw, &prev); err == nil {
			if noticeRaw, ok := prev["postUpdateNotice"]; ok && len(noticeRaw) > 0 && string(noticeRaw) != "null" {
				obj["postUpdateNotice"] = noticeRaw
				if merged, err := json.Marshal(obj); err == nil {
					data = merged
				}
			}
		}
	}
	if err := s.writeAtomicLocked(data); err != nil {
		return nil, err
	}
	s.raw = append(json.RawMessage(nil), data...)
	return extractExistingWorkspacePaths(data), nil
}

func (s *WorkspaceStore) StampPostUpdateNotice(fromVer, toVer string) error {
	s.mu.Lock()
	defer s.mu.Unlock()

	obj := make(map[string]any)
	if len(s.raw) > 0 {
		_ = json.Unmarshal(s.raw, &obj)
	}
	if obj["schemaVersion"] == nil {
		obj["schemaVersion"] = 1
	}
	obj["postUpdateNotice"] = map[string]any{
		"fromVersion": strings.TrimSpace(fromVer),
		"toVersion":   strings.TrimSpace(toVer),
		"updatedAt":   time.Now().UnixMilli(),
	}
	encoded, err := json.Marshal(obj)
	if err != nil {
		return err
	}
	if err := s.writeAtomicLocked(encoded); err != nil {
		return err
	}
	s.raw = encoded
	return nil
}

func (s *WorkspaceStore) ClearPostUpdateNotice() error {
	s.mu.Lock()
	defer s.mu.Unlock()
	if len(s.raw) == 0 {
		return nil
	}
	obj := make(map[string]any)
	if err := json.Unmarshal(s.raw, &obj); err != nil {
		return nil
	}
	if _, exists := obj["postUpdateNotice"]; !exists {
		return nil
	}
	delete(obj, "postUpdateNotice")
	encoded, err := json.Marshal(obj)
	if err != nil {
		return err
	}
	if err := s.writeAtomicLocked(encoded); err != nil {
		return err
	}
	s.raw = encoded
	return nil
}

func (s *WorkspaceStore) writeAtomicLocked(data []byte) error {
	if err := os.MkdirAll(filepath.Dir(s.path), 0o755); err != nil {
		return err
	}
	tmp := s.path + ".tmp"
	if err := os.WriteFile(tmp, data, 0o600); err != nil {
		return err
	}
	return os.Rename(tmp, s.path)
}

func extractExistingWorkspacePaths(data []byte) []string {
	var parsed struct {
		RecentFiles []struct {
			Path string `json:"path"`
		} `json:"recentFiles"`
		OpenTabs []struct {
			Bound struct {
				Path string `json:"path"`
			} `json:"bound"`
		} `json:"openTabs"`
	}
	if err := json.Unmarshal(data, &parsed); err != nil {
		return nil
	}
	seen := make(map[string]bool)
	var out []string
	add := func(raw string) {
		clean := filepath.Clean(strings.TrimSpace(raw))
		if clean == "" || clean == "." || seen[clean] {
			return
		}
		if st, err := os.Stat(clean); err == nil && !st.IsDir() {
			seen[clean] = true
			out = append(out, clean)
		}
	}
	for _, t := range parsed.OpenTabs {
		add(t.Bound.Path)
	}
	for _, r := range parsed.RecentFiles {
		add(r.Path)
	}
	return out
}
