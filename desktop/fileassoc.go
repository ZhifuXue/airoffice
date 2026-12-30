package main

import (
	"encoding/json"
	"fmt"
	"os"
	"path/filepath"
	"runtime"
	"strings"
	"time"
)

const defaultFileAssocSchemaVersion = 1

// defaultAssociatedExtensions lists the Office, PDF, Markdown, and structured-data
// formats that AirOffice takes over as default opener upon installation.
// Generic formats like .txt / .html / .log remain Open-With (Alternate) so AirOffice
// never hijacks web browsers or system text/code editors unexpectedly.
var defaultAssociatedExtensions = []string{
	".docx", ".doc", ".docm",
	".xlsx", ".xls", ".xlsm", ".csv", ".tsv",
	".pptx", ".ppt", ".pptm",
	".pdf",
	".md", ".markdown",
	".json", ".jsonc", ".jsonl",
	".yaml", ".yml", ".xml", ".sql", ".toml",
	".rtf",
	".odt", ".ods", ".odp",
}

type fileAssocStateRecord struct {
	SchemaVersion   int    `json:"schemaVersion"`
	ExecPath        string `json:"execPath"`
	Version         string `json:"version"`
	RegisteredCount int    `json:"registeredCount"`
	RegisteredAt    int64  `json:"registeredAt"`
}

func currentNormalizedExecPath() string {
	exe, err := os.Executable()
	if err != nil {
		return ""
	}
	if resolved, rerr := filepath.EvalSymlinks(exe); rerr == nil && resolved != "" {
		exe = resolved
	}
	return filepath.Clean(exe)
}

func loadFileAssocState(appDataDir string) *fileAssocStateRecord {
	if strings.TrimSpace(appDataDir) == "" {
		return nil
	}
	raw, err := os.ReadFile(filepath.Join(appDataDir, "file_assoc_state.json"))
	if err != nil {
		return nil
	}
	var rec fileAssocStateRecord
	if json.Unmarshal(raw, &rec) != nil {
		return nil
	}
	return &rec
}

func saveFileAssocState(appDataDir string, rec fileAssocStateRecord) {
	if strings.TrimSpace(appDataDir) == "" {
		return
	}
	_ = os.MkdirAll(appDataDir, 0o755)
	if data, err := json.MarshalIndent(rec, "", "  "); err == nil {
		_ = writeFileAtomic(filepath.Join(appDataDir, "file_assoc_state.json"), data)
	}
}

func shouldAutoRegisterFileAssociations(appDataDir string) bool {
	if runtime.GOOS != "windows" && os.Geteuid() == 0 {
		// Avoid polluting root's LaunchServices / xdg-mime config if accidentally invoked under sudo.
		return false
	}
	rec := loadFileAssocState(appDataDir)
	if rec == nil || rec.SchemaVersion < defaultFileAssocSchemaVersion || rec.RegisteredCount <= 0 {
		return true
	}
	curExe := currentNormalizedExecPath()
	if curExe != "" && rec.ExecPath != "" && !strings.EqualFold(rec.ExecPath, curExe) {
		return true
	}
	return false
}

// ensureDefaultFileAssociationsOnFirstRun silently claims default file associations
// once per installation / executable move so double-clicking Office, PDF, Markdown,
// CSV, JSON, YAML, XML, SQL, RTF, or ODF documents opens AirOffice immediately.
func ensureDefaultFileAssociationsOnFirstRun(appDataDir string) {
	if !shouldAutoRegisterFileAssociations(appDataDir) {
		return
	}
	_, _, _ = applyDefaultFileAssociationsNow(appDataDir)
}

// applyDefaultFileAssociationsNow registers AirOffice as the default handler for all
// supported Office/Markdown/PDF/data document formats on the current operating system.
func applyDefaultFileAssociationsNow(appDataDir string) (int, string, error) {
	count, msg, err := registerPlatformDefaultFileAssociations()
	if err != nil {
		return count, msg, err
	}
	saveFileAssocState(appDataDir, fileAssocStateRecord{
		SchemaVersion:   defaultFileAssocSchemaVersion,
		ExecPath:        currentNormalizedExecPath(),
		Version:         AppVersion,
		RegisteredCount: count,
		RegisteredAt:    time.Now().Unix(),
	})
	if strings.TrimSpace(msg) == "" {
		msg = fmt.Sprintf("已成功接管 %d 类办公与文档格式的默认打开方式", count)
	}
	return count, msg, nil
}
