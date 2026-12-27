package main

import (
	"archive/zip"
	"bufio"
	"bytes"
	"crypto/rand"
	"encoding/hex"
	"encoding/xml"
	"fmt"
	"io"
	"math"
	"os"
	"path/filepath"
	"sort"
	"strconv"
	"strings"
	"sync"
	"sync/atomic"
	"time"
)

const (
	bigExcelThresholdBytes = 4 * 1024 * 1024 // >4 MB XLSX/CSV/TSV routes to disk-backed streaming engine
	bigSheetColSep         = "\x1f"
	maxBigExcelSessions    = 10
	maxBigStreamCols       = 4096
	maxBigSparseRowGap     = 50000
)

type bigMergeRange struct {
	R1 int `json:"r1"`
	C1 int `json:"c1"`
	R2 int `json:"r2"`
	C2 int `json:"c2"`
}

type bigFreezeSpec struct {
	Rows int `json:"rows"`
	Cols int `json:"cols"`
}

type bigSheetMeta struct {
	Idx                int             `json:"idx"`
	Name               string          `json:"name"`
	TotalRows          int             `json:"totalRows"`
	TotalCols          int             `json:"totalCols"`
	Header             []string        `json:"header"`
	Merges             []bigMergeRange `json:"merges,omitempty"`
	ColWidths          map[int]int     `json:"colWidths,omitempty"`
	RowHeights         map[int]int     `json:"rowHeights,omitempty"`
	HiddenCols         map[int]bool    `json:"hiddenCols,omitempty"`
	HiddenRows         map[int]bool    `json:"hiddenRows,omitempty"`
	DefaultColWidthPx  int             `json:"defaultColWidthPx,omitempty"`
	DefaultRowHeightPx int             `json:"defaultRowHeightPx,omitempty"`
	Freeze             *bigFreezeSpec  `json:"freeze,omitempty"`
}

type bigWorkbookMeta struct {
	SessionID string         `json:"sessionId"`
	Filename  string         `json:"filename"`
	FileSize  int64          `json:"fileSize"`
	Kind      string         `json:"kind"`
	StylesXML string         `json:"stylesXml,omitempty"`
	ThemeXML  string         `json:"themeXml,omitempty"`
	Date1904  bool           `json:"date1904,omitempty"`
	Sheets    []bigSheetMeta `json:"sheets"`
}

type bigRowDTO struct {
	R      int      `json:"r"`
	Values []string `json:"values"`
	Styles []int    `json:"styles,omitempty"`
}

type bigPageResp struct {
	OK           bool        `json:"ok"`
	SessionID    string      `json:"sessionId"`
	SheetIdx     int         `json:"sheetIdx"`
	StartRow     int         `json:"startRow"`
	TotalRows    int         `json:"totalRows"`
	TotalCols    int         `json:"totalCols"`
	MatchedTotal int         `json:"matchedTotal"`
	Truncated    bool        `json:"truncated"`
	Header       []string    `json:"header"`
	Rows         []bigRowDTO `json:"rows"`
}

type bigSheetData struct {
	name               string
	packPath           string // either temp .pack file (for xlsx) or original source path (for csv/tsv)
	stylePackPath      string // optional parallel per-row style index pack file for xlsx
	isTemp             bool
	isCsv              bool
	isTsv              bool
	offsets            []int64
	styleOffsets       []int64
	fileSize           int64
	styleFileSize      int64
	totalCols          int
	header             []string
	merges             []bigMergeRange
	colWidths          map[int]int
	rowHeights         map[int]int
	hiddenCols         map[int]bool
	hiddenRows         map[int]bool
	defaultColWidthPx  int
	defaultRowHeightPx int
	freeze             *bigFreezeSpec
	edits              map[int]map[int]string
}

type bigSession struct {
	id            string
	filename      string
	fileSize      int64
	kind          string
	dirPath       string
	stylesXML     string
	themeXML      string
	date1904      bool
	sheets        []*bigSheetData
	lastUsed      atomic.Int64
	activeReaders atomic.Int32
}

// BigExcelEngine streams multi-million-row XLSX/CSV/TSV files straight from disk
// using ~8 bytes/row of RAM (only int64 byte offsets in memory) and cleans up
// temporary pack files automatically so zero disk space is leaked.
type BigExcelEngine struct {
	mu       sync.RWMutex
	cacheDir string
	sessions map[string]*bigSession
}

func NewBigExcelEngine(appDataDir string) *BigExcelEngine {
	dir := filepath.Join(appDataDir, "bigsheet-cache")
	_ = os.RemoveAll(dir) // Clean any leftovers from previous runs
	_ = os.MkdirAll(dir, 0o755)
	return &BigExcelEngine{
		cacheDir: dir,
		sessions: make(map[string]*bigSession),
	}
}

func (e *BigExcelEngine) CloseAll() {
	e.mu.Lock()
	defer e.mu.Unlock()
	for id, s := range e.sessions {
		if s.dirPath != "" {
			_ = os.RemoveAll(s.dirPath)
		}
		delete(e.sessions, id)
	}
	_ = os.RemoveAll(e.cacheDir)
}

func (e *BigExcelEngine) newSessionID() string {
	b := make([]byte, 8)
	_, _ = rand.Read(b)
	return hex.EncodeToString(b)
}

func isBigSpreadsheetPath(path string) (string, bool) {
	ext := strings.ToLower(filepath.Ext(path))
	switch ext {
	case ".xlsx":
		return "xlsx", true
	case ".csv":
		return "csv", true
	case ".tsv":
		return "tsv", true
	default:
		return "", false
	}
}

func (e *BigExcelEngine) OpenFile(filePath string) (*bigWorkbookMeta, error) {
	info, err := os.Stat(filePath)
	if err != nil {
		return nil, err
	}
	kind, ok := isBigSpreadsheetPath(filePath)
	if !ok {
		return nil, fmt.Errorf("unsupported big sheet format: %s", filepath.Ext(filePath))
	}

	sid := e.newSessionID()
	sessDir := filepath.Join(e.cacheDir, sid)
	if err := os.MkdirAll(sessDir, 0o755); err != nil {
		return nil, err
	}

	var sheets []*bigSheetData
	var stylesXML, themeXML string
	var date1904 bool
	if kind == "xlsx" {
		sheets, stylesXML, themeXML, date1904, err = indexXlsxStreaming(filePath, sessDir)
	} else {
		var sh *bigSheetData
		sh, err = indexDelimitedStreaming(filePath, kind == "tsv")
		if err == nil {
			sheets = []*bigSheetData{sh}
		}
	}
	if err != nil {
		_ = os.RemoveAll(sessDir)
		return nil, err
	}

	sess := &bigSession{
		id:        sid,
		filename:  filepath.Base(filePath),
		fileSize:  info.Size(),
		kind:      kind,
		dirPath:   sessDir,
		stylesXML: stylesXML,
		themeXML:  themeXML,
		date1904:  date1904,
		sheets:    sheets,
	}
	sess.lastUsed.Store(time.Now().UnixNano())

	// Keep up to maxBigExcelSessions concurrent sessions via true LRU eviction (skipping active readers)
	e.mu.Lock()
	for len(e.sessions) >= maxBigExcelSessions {
		var victimID string
		var victim *bigSession
		var oldest int64 = math.MaxInt64
		for oldID, oldSess := range e.sessions {
			if oldSess.activeReaders.Load() > 0 {
				continue
			}
			ts := oldSess.lastUsed.Load()
			if victim == nil || ts < oldest {
				oldest = ts
				victimID = oldID
				victim = oldSess
			}
		}
		if victim == nil {
			break
		}
		if victim.dirPath != "" {
			_ = os.RemoveAll(victim.dirPath)
		}
		delete(e.sessions, victimID)
	}
	e.sessions[sid] = sess
	e.mu.Unlock()

	meta := &bigWorkbookMeta{
		SessionID: sid,
		Filename:  sess.filename,
		FileSize:  sess.fileSize,
		Kind:      kind,
		StylesXML: stylesXML,
		ThemeXML:  themeXML,
		Date1904:  date1904,
		Sheets:    make([]bigSheetMeta, len(sheets)),
	}
	for i, s := range sheets {
		meta.Sheets[i] = bigSheetMeta{
			Idx:                i,
			Name:               s.name,
			TotalRows:          len(s.offsets),
			TotalCols:          s.totalCols,
			Header:             append([]string(nil), s.header...),
			Merges:             s.merges,
			ColWidths:          s.colWidths,
			RowHeights:         s.rowHeights,
			HiddenCols:         s.hiddenCols,
			HiddenRows:         s.hiddenRows,
			DefaultColWidthPx:  s.defaultColWidthPx,
			DefaultRowHeightPx: s.defaultRowHeightPx,
			Freeze:             s.freeze,
		}
	}
	return meta, nil
}

func decodeStyleRow(raw []byte) []int {
	line := strings.TrimRight(string(raw), "\r\n")
	if line == "" {
		return nil
	}
	parts := strings.Split(line, ",")
	out := make([]int, len(parts))
	for i, p := range parts {
		if p != "" {
			if n, err := strconv.Atoi(p); err == nil {
				out[i] = n
			}
		}
	}
	return out
}

func readRowStylesAt(sf *os.File, sh *bigSheetData, r int) []int {
	if sf == nil || r < 0 || r >= len(sh.styleOffsets) {
		return nil
	}
	startB := sh.styleOffsets[r]
	endB := sh.styleFileSize
	if r+1 < len(sh.styleOffsets) {
		endB = sh.styleOffsets[r+1]
	}
	n := endB - startB
	if n <= 0 || n > 1024*1024 {
		return nil
	}
	buf := make([]byte, n)
	got, err := sf.ReadAt(buf, startB)
	if err != nil && err != io.EOF {
		return nil
	}
	return decodeStyleRow(buf[:got])
}

func (e *BigExcelEngine) ReadPage(sessionID string, sheetIdx, startRow, limit int, query string) (*bigPageResp, error) {
	if limit <= 0 || limit > 500 {
		limit = 200
	}
	if startRow < 0 {
		startRow = 0
	}

	e.mu.RLock()
	sess, ok := e.sessions[sessionID]
	if !ok || sheetIdx < 0 || sheetIdx >= len(sess.sheets) {
		e.mu.RUnlock()
		return nil, fmt.Errorf("bigsheet session or sheet not found")
	}
	sess.activeReaders.Add(1)
	sess.lastUsed.Store(time.Now().UnixNano())
	sh := sess.sheets[sheetIdx]
	packPath := sh.packPath
	stylePackPath := sh.stylePackPath
	e.mu.RUnlock()
	defer sess.activeReaders.Add(-1)

	q := strings.ToLower(strings.TrimSpace(query))

	f, err := os.Open(packPath)
	if err != nil {
		return nil, err
	}
	defer f.Close()

	var sf *os.File
	if stylePackPath != "" {
		if f2, err2 := os.Open(stylePackPath); err2 == nil {
			sf = f2
			defer sf.Close()
		}
	}

	e.mu.RLock()
	defer e.mu.RUnlock()

	totalRows := len(sh.offsets)
	resp := &bigPageResp{
		OK:           true,
		SessionID:    sessionID,
		SheetIdx:     sheetIdx,
		StartRow:     startRow,
		TotalRows:    totalRows,
		TotalCols:    sh.totalCols,
		MatchedTotal: totalRows,
		Header:       append([]string(nil), sh.header...),
		Rows:         make([]bigRowDTO, 0, limit),
	}

	if totalRows == 0 {
		return resp, nil
	}

	if q == "" {
		if startRow >= totalRows {
			return resp, nil
		}
		endRow := startRow + limit
		if endRow > totalRows {
			endRow = totalRows
		}
		startByte := sh.offsets[startRow]
		endByte := sh.fileSize
		if endRow < totalRows {
			endByte = sh.offsets[endRow]
		}
		chunkLen := endByte - startByte
		if chunkLen <= 0 {
			return resp, nil
		}
		raw := make([]byte, chunkLen)
		n, readErr := f.ReadAt(raw, startByte)
		if readErr != nil && readErr != io.EOF {
			return nil, readErr
		}
		raw = raw[:n]
		for r := startRow; r < endRow; r++ {
			relStart := sh.offsets[r] - startByte
			relEnd := int64(len(raw))
			if r+1 < endRow {
				relEnd = sh.offsets[r+1] - startByte
			}
			if relStart < 0 || relStart > int64(len(raw)) {
				continue
			}
			if relEnd > int64(len(raw)) {
				relEnd = int64(len(raw))
			}
			vals := decodeSheetRow(raw[relStart:relEnd], sh.isCsv, sh.isTsv)
			vals = applyRowEdits(vals, sh.edits[r])
			styles := readRowStylesAt(sf, sh, r)
			resp.Rows = append(resp.Rows, bigRowDTO{R: r, Values: vals, Styles: styles})
		}
		return resp, nil
	}

	// Streaming search across millions of rows (constant memory, capped at 50k matches for speed)
	const maxMatchScan = 50000
	qBytes := []byte(q)
	matched := 0
	buf := make([]byte, 0, 4096)

	// Read sequentially in 256KB chunks using known row offsets
	reader := bufio.NewReaderSize(f, 256*1024)
	if sh.offsets[0] > 0 {
		_, _ = io.CopyN(io.Discard, reader, sh.offsets[0])
	}
	for r := 0; r < totalRows; r++ {
		var rowLen int64
		if r+1 < totalRows {
			rowLen = sh.offsets[r+1] - sh.offsets[r]
		} else {
			rowLen = sh.fileSize - sh.offsets[r]
		}
		if rowLen <= 0 {
			continue
		}
		if cap(buf) < int(rowLen) {
			buf = make([]byte, rowLen)
		} else {
			buf = buf[:rowLen]
		}
		if _, err := io.ReadFull(reader, buf); err != nil && err != io.EOF && err != io.ErrUnexpectedEOF {
			break
		}

		rowMatches := r == 0
		if !rowMatches {
			if bytes.Contains(bytes.ToLower(buf), qBytes) {
				rowMatches = true
			} else if ed, hasEd := sh.edits[r]; hasEd {
				for _, v := range ed {
					if strings.Contains(strings.ToLower(v), q) {
						rowMatches = true
						break
					}
				}
			}
		}

		if rowMatches {
			if matched >= startRow && len(resp.Rows) < limit {
				vals := decodeSheetRow(buf, sh.isCsv, sh.isTsv)
				vals = applyRowEdits(vals, sh.edits[r])
				styles := readRowStylesAt(sf, sh, r)
				resp.Rows = append(resp.Rows, bigRowDTO{R: r, Values: vals, Styles: styles})
			}
			matched++
			if matched >= maxMatchScan {
				resp.Truncated = true
				break
			}
		}
	}
	resp.MatchedTotal = matched
	return resp, nil
}

func (e *BigExcelEngine) SetCellEdit(sessionID string, sheetIdx, row, col int, value string) error {
	e.mu.Lock()
	defer e.mu.Unlock()
	sess, ok := e.sessions[sessionID]
	if !ok || sheetIdx < 0 || sheetIdx >= len(sess.sheets) {
		return fmt.Errorf("bigsheet session not found")
	}
	sess.lastUsed.Store(time.Now().UnixNano())
	sh := sess.sheets[sheetIdx]
	if row < 0 || col < 0 {
		return fmt.Errorf("invalid cell coordinate")
	}
	if sh.edits == nil {
		sh.edits = make(map[int]map[int]string)
	}
	if sh.edits[row] == nil {
		sh.edits[row] = make(map[int]string)
	}
	sh.edits[row][col] = value
	if col+1 > sh.totalCols {
		sh.totalCols = col + 1
	}
	if row == 0 {
		for len(sh.header) <= col {
			sh.header = append(sh.header, "")
		}
		sh.header[col] = value
	}
	return nil
}

func (e *BigExcelEngine) ExportCSVToFile(sessionID string, sheetIdx int, outPath string) (int, error) {
	e.mu.RLock()
	sess, ok := e.sessions[sessionID]
	if !ok || sheetIdx < 0 || sheetIdx >= len(sess.sheets) {
		e.mu.RUnlock()
		return 0, fmt.Errorf("bigsheet session not found")
	}
	sess.activeReaders.Add(1)
	sess.lastUsed.Store(time.Now().UnixNano())
	sh := sess.sheets[sheetIdx]
	packPath := sh.packPath
	isDirectDelimited := !sh.isTemp && (sh.isCsv || sh.isTsv)
	e.mu.RUnlock()
	defer sess.activeReaders.Add(-1)

	cleanOut := filepath.Clean(outPath)
	outDir := filepath.Dir(cleanOut)
	if err := os.MkdirAll(outDir, 0o755); err != nil {
		return 0, err
	}

	src, err := os.Open(packPath)
	if err != nil {
		return 0, err
	}

	tmpDst, err := os.CreateTemp(outDir, ".airoffice-csv-*")
	if err != nil {
		_ = src.Close()
		return 0, err
	}
	tmpName := tmpDst.Name()
	cleanupTmp := func() {
		_ = tmpDst.Close()
		_ = os.Remove(tmpName)
		_ = src.Close()
	}

	bw := bufio.NewWriterSize(tmpDst, 256*1024)
	// UTF-8 BOM for clean Windows Excel Chinese support
	_, _ = bw.Write([]byte{0xEF, 0xBB, 0xBF})

	e.mu.RLock()
	br := bufio.NewReaderSize(src, 256*1024)
	if len(sh.offsets) > 0 && sh.offsets[0] > 0 {
		_, _ = io.CopyN(io.Discard, br, sh.offsets[0])
	}
	buf := make([]byte, 0, 4096)
	totalRows := len(sh.offsets)
	var streamErr error
	streamedRows := 0
	for r := 0; r < totalRows; r++ {
		var rowLen int64
		if r+1 < totalRows {
			rowLen = sh.offsets[r+1] - sh.offsets[r]
		} else {
			rowLen = sh.fileSize - sh.offsets[r]
		}
		if rowLen <= 0 {
			_, _ = bw.WriteString("\r\n")
			streamedRows = r + 1
			continue
		}
		if cap(buf) < int(rowLen) {
			buf = make([]byte, rowLen)
		} else {
			buf = buf[:rowLen]
		}
		if _, err := io.ReadFull(br, buf); err != nil && err != io.EOF && err != io.ErrUnexpectedEOF {
			streamErr = err
			streamedRows = r
			break
		}
		vals := decodeSheetRow(buf, sh.isCsv, sh.isTsv)
		vals = applyRowEdits(vals, sh.edits[r])
		for c, v := range vals {
			if c > 0 {
				_ = bw.WriteByte(',')
			}
			if strings.ContainsAny(v, ",\"\r\n") {
				_ = bw.WriteByte('"')
				_, _ = bw.WriteString(strings.ReplaceAll(v, "\"", "\"\""))
				_ = bw.WriteByte('"')
			} else {
				_, _ = bw.WriteString(v)
			}
		}
		_, _ = bw.WriteString("\r\n")
		streamedRows = r + 1
	}
	e.mu.RUnlock()

	if streamErr != nil {
		cleanupTmp()
		return streamedRows, streamErr
	}
	if err := bw.Flush(); err != nil {
		cleanupTmp()
		return totalRows, err
	}
	_ = tmpDst.Chmod(0o644)
	if err := tmpDst.Close(); err != nil {
		_ = os.Remove(tmpName)
		_ = src.Close()
		return totalRows, err
	}
	_ = src.Close()

	if err := os.Rename(tmpName, cleanOut); err != nil {
		_ = os.Remove(tmpName)
		return totalRows, err
	}

	// If the user exported directly over the live source CSV/TSV file, refresh byte offsets so the open session stays valid!
	if isDirectDelimited && filepath.Clean(packPath) == cleanOut {
		if reindexed, rErr := indexDelimitedStreaming(cleanOut, false); rErr == nil && reindexed != nil {
			e.mu.Lock()
			sh.offsets = reindexed.offsets
			sh.fileSize = reindexed.fileSize
			sh.header = reindexed.header
			sh.totalCols = reindexed.totalCols
			sh.isCsv = true
			sh.isTsv = false
			sh.edits = make(map[int]map[int]string)
			e.mu.Unlock()
		}
	}
	return totalRows, nil
}

func applyRowEdits(vals []string, rowEdits map[int]string) []string {
	if len(rowEdits) == 0 {
		return vals
	}
	out := make([]string, len(vals))
	copy(out, vals)
	for c, v := range rowEdits {
		for len(out) <= c {
			out = append(out, "")
		}
		out[c] = v
	}
	return out
}

func decodeSheetRow(raw []byte, isCsv, isTsv bool) []string {
	line := strings.TrimRight(string(raw), "\r\n")
	if isTsv {
		return strings.Split(line, "\t")
	}
	if isCsv {
		return parseSingleCSVRow(line)
	}
	if line == "" {
		return []string{}
	}
	cols := strings.Split(line, bigSheetColSep)
	for i := range cols {
		if strings.ContainsRune(cols[i], '\x1e') {
			cols[i] = strings.ReplaceAll(cols[i], "\x1e", "\n")
		}
	}
	return cols
}

func parseSingleCSVRow(line string) []string {
	var fields []string
	var cur strings.Builder
	inQuotes := false
	for i := 0; i < len(line); i++ {
		ch := line[i]
		if inQuotes {
			if ch == '"' {
				if i+1 < len(line) && line[i+1] == '"' {
					cur.WriteByte('"')
					i++
				} else {
					inQuotes = false
				}
			} else {
				cur.WriteByte(ch)
			}
		} else {
			if ch == '"' {
				inQuotes = true
			} else if ch == ',' {
				fields = append(fields, cur.String())
				cur.Reset()
			} else {
				cur.WriteByte(ch)
			}
		}
	}
	fields = append(fields, cur.String())
	return fields
}

func indexDelimitedStreaming(filePath string, isTsv bool) (*bigSheetData, error) {
	info, err := os.Stat(filePath)
	if err != nil {
		return nil, err
	}
	f, err := os.Open(filePath)
	if err != nil {
		return nil, err
	}
	defer f.Close()

	offsets := make([]int64, 0, 65536)
	reader := bufio.NewReaderSize(f, 256*1024)
	chunk := make([]byte, 256*1024)

	var pos int64
	inQuotes := false
	first := true
	for {
		n, readErr := reader.Read(chunk)
		if n > 0 {
			startIdx := 0
			if first {
				first = false
				if n >= 3 && chunk[0] == 0xEF && chunk[1] == 0xBB && chunk[2] == 0xBF {
					startIdx = 3
					pos = 3
				}
				if n > startIdx {
					offsets = append(offsets, pos)
				}
			}
			for i := startIdx; i < n; i++ {
				b := chunk[i]
				if !isTsv && b == '"' {
					inQuotes = !inQuotes
				} else if b == '\n' && !inQuotes {
					if pos+1 < info.Size() {
						offsets = append(offsets, pos+1)
					}
				}
				pos++
			}
		}
		if readErr == io.EOF {
			break
		}
		if readErr != nil {
			return nil, readErr
		}
	}

	sh := &bigSheetData{
		name:     filepath.Base(filePath),
		packPath: filePath,
		isTemp:   false,
		isCsv:    !isTsv,
		isTsv:    isTsv,
		offsets:  offsets,
		fileSize: info.Size(),
		edits:    make(map[int]map[int]string),
	}

	// Sample first 20 rows for column count and header
	sampleLimit := 20
	if len(offsets) < sampleLimit {
		sampleLimit = len(offsets)
	}
	maxCols := 1
	for r := 0; r < sampleLimit; r++ {
		endB := info.Size()
		if r+1 < len(offsets) {
			endB = offsets[r+1]
		}
		rowLen := endB - offsets[r]
		if rowLen <= 0 || rowLen > 4*1024*1024 {
			continue
		}
		rb := make([]byte, rowLen)
		_, _ = f.ReadAt(rb, offsets[r])
		vals := decodeSheetRow(rb, sh.isCsv, sh.isTsv)
		if r == 0 {
			sh.header = vals
		}
		if len(vals) > maxCols {
			maxCols = len(vals)
		}
	}
	sh.totalCols = maxCols
	return sh, nil
}

type wbSheetSpec struct {
	name string
	path string
}

func readZipEntryStringLimited(fileMap map[string]*zip.File, name string, maxBytes int64) string {
	zf, ok := fileMap[name]
	if !ok {
		return ""
	}
	rc, err := zf.Open()
	if err != nil {
		return ""
	}
	defer rc.Close()
	data, err := io.ReadAll(io.LimitReader(rc, maxBytes+1))
	if err != nil || int64(len(data)) > maxBytes {
		return ""
	}
	return string(data)
}

func indexXlsxStreaming(filePath, sessDir string) ([]*bigSheetData, string, string, bool, error) {
	zr, err := zip.OpenReader(filePath)
	if err != nil {
		return nil, "", "", false, fmt.Errorf("failed to open xlsx zip: %w", err)
	}
	defer zr.Close()

	fileMap := make(map[string]*zip.File, len(zr.File))
	for _, zf := range zr.File {
		fileMap[zf.Name] = zf
	}

	// 1. Stream xl/sharedStrings.xml if present
	var sharedStrings []string
	if ssFile, ok := fileMap["xl/sharedStrings.xml"]; ok {
		rc, err := ssFile.Open()
		if err == nil {
			sharedStrings = parseSharedStringsStreaming(rc)
			_ = rc.Close()
		}
	}

	// 2. Extract xl/styles.xml & xl/theme/theme1.xml for 100% visual formatting parity!
	stylesXML := readZipEntryStringLimited(fileMap, "xl/styles.xml", 2*1024*1024)
	themeXML := readZipEntryStringLimited(fileMap, "xl/theme/theme1.xml", 512*1024)

	// 3. Parse xl/styles.xml date number formats & date1904 flag
	dateStyleKinds := parseXlsxDateStyles(fileMap)
	date1904 := detectWorkbookDate1904(fileMap)

	// 4. Resolve exact sheet list via workbook.xml + workbook.xml.rels
	specs := resolveWorkbookSheets(fileMap)
	if len(specs) == 0 {
		return nil, "", "", false, fmt.Errorf("no worksheets found in xlsx")
	}

	result := make([]*bigSheetData, 0, len(specs))
	for i, sp := range specs {
		zf, ok := fileMap[sp.path]
		if !ok {
			continue
		}
		packPath := filepath.Join(sessDir, fmt.Sprintf("sheet_%d.pack", i))
		stylePackPath := filepath.Join(sessDir, fmt.Sprintf("sheet_%d.styles", i))
		sh, err := streamWorksheetToPack(zf, sp.name, packPath, stylePackPath, sharedStrings, dateStyleKinds, date1904)
		if err != nil {
			return nil, "", "", false, err
		}
		result = append(result, sh)
	}
	return result, stylesXML, themeXML, date1904, nil
}

func detectWorkbookDate1904(fileMap map[string]*zip.File) bool {
	wf, ok := fileMap["xl/workbook.xml"]
	if !ok {
		return false
	}
	rc, err := wf.Open()
	if err != nil {
		return false
	}
	defer rc.Close()
	dec := xml.NewDecoder(rc)
	for {
		tok, err := dec.Token()
		if err != nil {
			break
		}
		if se, ok := tok.(xml.StartElement); ok && se.Name.Local == "workbookPr" {
			for _, a := range se.Attr {
				if a.Name.Local == "date1904" {
					v := strings.ToLower(strings.TrimSpace(a.Value))
					return v == "1" || v == "true"
				}
			}
		}
	}
	return false
}

func classifyExcelDateNumFmt(numFmtID int, customCodes map[int]string) string {
	switch {
	case numFmtID >= 14 && numFmtID <= 17:
		return "date"
	case numFmtID >= 18 && numFmtID <= 21:
		return "time"
	case numFmtID == 22:
		return "datetime"
	case numFmtID >= 27 && numFmtID <= 31:
		return "date"
	case numFmtID >= 32 && numFmtID <= 33:
		return "time"
	case numFmtID >= 34 && numFmtID <= 36:
		return "date"
	case numFmtID >= 45 && numFmtID <= 47:
		return "time"
	case numFmtID >= 50 && numFmtID <= 58:
		return "date"
	}
	code, ok := customCodes[numFmtID]
	if !ok || code == "" {
		return ""
	}
	// Inspect first format section, stripping quoted literals, bracket tags [Red]/[$...], and escaped chars
	sec := strings.Split(code, ";")[0]
	var cleaned strings.Builder
	inQuotes := false
	inBrackets := false
	for i := 0; i < len(sec); i++ {
		ch := sec[i]
		if ch == '\\' && i+1 < len(sec) {
			i++
			continue
		}
		if ch == '"' {
			inQuotes = !inQuotes
			continue
		}
		if inQuotes {
			continue
		}
		if ch == '[' {
			inBrackets = true
			continue
		}
		if ch == ']' {
			inBrackets = false
			continue
		}
		if !inBrackets {
			cleaned.WriteByte(ch)
		}
	}
	low := strings.ToLower(cleaned.String())
	hasDate := strings.ContainsAny(low, "yd") || strings.Contains(sec, "年") || strings.Contains(sec, "日")
	hasTime := strings.ContainsAny(low, "hs") || strings.Contains(sec, "时") || strings.Contains(sec, "分") || strings.Contains(sec, "秒")
	hasMonth := strings.Contains(low, "m") || strings.Contains(sec, "月")
	if hasDate && hasTime {
		return "datetime"
	}
	if hasDate || (hasMonth && !strings.ContainsAny(low, "#0")) {
		return "date"
	}
	if hasTime {
		return "time"
	}
	return ""
}

func parseXlsxDateStyles(fileMap map[string]*zip.File) map[int]string {
	sf, ok := fileMap["xl/styles.xml"]
	if !ok {
		return nil
	}
	rc, err := sf.Open()
	if err != nil {
		return nil
	}
	defer rc.Close()

	customCodes := make(map[int]string)
	var xfNumFmts []int
	inCellXfs := false
	dec := xml.NewDecoder(bufio.NewReaderSize(rc, 64*1024))
	for {
		tok, err := dec.Token()
		if err != nil {
			break
		}
		switch t := tok.(type) {
		case xml.StartElement:
			switch t.Name.Local {
			case "numFmt":
				var id int
				var code string
				for _, a := range t.Attr {
					if a.Name.Local == "numFmtId" {
						id, _ = strconv.Atoi(a.Value)
					} else if a.Name.Local == "formatCode" {
						code = a.Value
					}
				}
				if id > 0 && code != "" {
					customCodes[id] = code
				}
			case "cellXfs":
				inCellXfs = true
			case "xf":
				if inCellXfs {
					nfID := 0
					for _, a := range t.Attr {
						if a.Name.Local == "numFmtId" {
							nfID, _ = strconv.Atoi(a.Value)
							break
						}
					}
					xfNumFmts = append(xfNumFmts, nfID)
				}
			}
		case xml.EndElement:
			if t.Name.Local == "cellXfs" {
				inCellXfs = false
			}
		}
	}

	if len(xfNumFmts) == 0 {
		return nil
	}
	out := make(map[int]string)
	for idx, nfID := range xfNumFmts {
		if kind := classifyExcelDateNumFmt(nfID, customCodes); kind != "" {
			out[idx] = kind
		}
	}
	return out
}

func formatExcelSerialDate(serial float64, kind string, date1904 bool) string {
	if math.IsNaN(serial) || math.IsInf(serial, 0) || serial < 0 || serial > 2958465 {
		return strconv.FormatFloat(serial, 'f', -1, 64)
	}
	days := int(math.Floor(serial))
	frac := serial - float64(days)
	totalSec := int(math.Round(frac * 86400))
	if totalSec >= 86400 {
		days++
		totalSec -= 86400
	}
	hh := totalSec / 3600
	mm := (totalSec % 3600) / 60
	ss := totalSec % 60

	if kind == "time" && days == 0 {
		return fmt.Sprintf("%02d:%02d:%02d", hh, mm, ss)
	}

	var base time.Time
	if date1904 {
		base = time.Date(1904, 1, 1, 0, 0, 0, 0, time.UTC)
	} else if days >= 60 {
		base = time.Date(1899, 12, 30, 0, 0, 0, 0, time.UTC)
	} else {
		base = time.Date(1899, 12, 31, 0, 0, 0, 0, time.UTC)
	}
	dt := base.AddDate(0, 0, days)
	if kind == "datetime" || totalSec > 0 {
		return fmt.Sprintf("%04d-%02d-%02d %02d:%02d:%02d", dt.Year(), int(dt.Month()), dt.Day(), hh, mm, ss)
	}
	return fmt.Sprintf("%04d-%02d-%02d", dt.Year(), int(dt.Month()), dt.Day())
}

func parseSharedStringsStreaming(r io.Reader) []string {
	dec := xml.NewDecoder(bufio.NewReaderSize(r, 256*1024))
	var out []string
	var cur strings.Builder
	inSI := false
	inRPh := false
	inT := false

	for {
		tok, err := dec.Token()
		if err != nil {
			break
		}
		switch t := tok.(type) {
		case xml.StartElement:
			switch t.Name.Local {
			case "si":
				inSI = true
				cur.Reset()
			case "rPh":
				inRPh = true
			case "t":
				if inSI && !inRPh {
					inT = true
				}
			}
		case xml.EndElement:
			switch t.Name.Local {
			case "si":
				out = append(out, cur.String())
				inSI = false
			case "rPh":
				inRPh = false
			case "t":
				inT = false
			}
		case xml.CharData:
			if inT {
				cur.Write(t)
			}
		}
	}
	return out
}

func resolveWorkbookSheets(fileMap map[string]*zip.File) []wbSheetSpec {
	relTargets := make(map[string]string)
	if rf, ok := fileMap["xl/_rels/workbook.xml.rels"]; ok {
		if rc, err := rf.Open(); err == nil {
			dec := xml.NewDecoder(rc)
			for {
				tok, err := dec.Token()
				if err != nil {
					break
				}
				if se, ok := tok.(xml.StartElement); ok && se.Name.Local == "Relationship" {
					var id, target string
					for _, a := range se.Attr {
						if a.Name.Local == "Id" {
							id = a.Value
						} else if a.Name.Local == "Target" {
							target = a.Value
						}
					}
					if id != "" && target != "" {
						clean := strings.TrimPrefix(strings.TrimPrefix(target, "/"), "../")
						if !strings.HasPrefix(clean, "xl/") {
							clean = "xl/" + clean
						}
						relTargets[id] = clean
					}
				}
			}
			_ = rc.Close()
		}
	}

	var specs []wbSheetSpec
	if wf, ok := fileMap["xl/workbook.xml"]; ok {
		if rc, err := wf.Open(); err == nil {
			dec := xml.NewDecoder(rc)
			for {
				tok, err := dec.Token()
				if err != nil {
					break
				}
				if se, ok := tok.(xml.StartElement); ok && se.Name.Local == "sheet" {
					var name, rid string
					for _, a := range se.Attr {
						if a.Name.Local == "name" {
							name = a.Value
						} else if a.Name.Local == "id" {
							rid = a.Value
						}
					}
					if name == "" {
						name = fmt.Sprintf("Sheet%d", len(specs)+1)
					}
					specs = append(specs, wbSheetSpec{name: name, path: relTargets[rid]})
				}
			}
			_ = rc.Close()
		}
	}

	// Collect numeric-sorted fallback sheet paths
	var fallback []string
	for name := range fileMap {
		low := strings.ToLower(name)
		if strings.HasPrefix(low, "xl/worksheets/sheet") && strings.HasSuffix(low, ".xml") {
			fallback = append(fallback, name)
		}
	}
	sort.Slice(fallback, func(i, j int) bool {
		return extractTrailingNum(fallback[i]) < extractTrailingNum(fallback[j])
	})

	if len(specs) == 0 {
		for idx, p := range fallback {
			specs = append(specs, wbSheetSpec{name: fmt.Sprintf("Sheet%d", idx+1), path: p})
		}
	} else {
		for i := range specs {
			if specs[i].path == "" && i < len(fallback) {
				specs[i].path = fallback[i]
			}
		}
	}
	return specs
}

func extractTrailingNum(path string) int {
	base := strings.TrimSuffix(filepath.Base(path), filepath.Ext(path))
	digits := strings.TrimLeft(base, "sheetSHEET")
	n, _ := strconv.Atoi(digits)
	return n
}

func parseXlsxColIndex(ref string) int {
	col := 0
	for i := 0; i < len(ref); i++ {
		ch := ref[i]
		if ch >= 'A' && ch <= 'Z' {
			col = col*26 + int(ch-'A'+1)
		} else if ch >= 'a' && ch <= 'z' {
			col = col*26 + int(ch-'a'+1)
		} else {
			break
		}
	}
	return col - 1
}

func parseXlsxCellCoord(ref string) (int, int) {
	col := 0
	i := 0
	for i < len(ref) {
		ch := ref[i]
		if ch >= 'A' && ch <= 'Z' {
			col = col*26 + int(ch-'A'+1)
			i++
		} else if ch >= 'a' && ch <= 'z' {
			col = col*26 + int(ch-'a'+1)
			i++
		} else {
			break
		}
	}
	if i == 0 || i >= len(ref) {
		return -1, -1
	}
	row, err := strconv.Atoi(ref[i:])
	if err != nil || row <= 0 {
		return -1, -1
	}
	return row - 1, col - 1
}

func streamWorksheetToPack(zf *zip.File, sheetName, packPath, stylePackPath string, sharedStrings []string, dateStyleKinds map[int]string, date1904 bool) (*bigSheetData, error) {
	rc, err := zf.Open()
	if err != nil {
		return nil, err
	}
	defer rc.Close()

	pf, err := os.Create(packPath)
	if err != nil {
		return nil, err
	}
	defer pf.Close()

	sf, err := os.Create(stylePackPath)
	if err != nil {
		return nil, err
	}
	defer sf.Close()

	bw := bufio.NewWriterSize(pf, 256*1024)
	sbw := bufio.NewWriterSize(sf, 128*1024)
	dec := xml.NewDecoder(bufio.NewReaderSize(rc, 256*1024))

	offsets := make([]int64, 0, 65536)
	styleOffsets := make([]int64, 0, 65536)
	var writtenBytes int64
	var styleWrittenBytes int64
	var header []string
	maxCols := 1

	colWidths := make(map[int]int)
	colStyles := make(map[int]int)
	rowHeights := make(map[int]int)
	hiddenCols := make(map[int]bool)
	hiddenRows := make(map[int]bool)
	defaultColWidthPx := 0
	defaultRowHeightPx := 0
	var merges []bigMergeRange
	var freeze *bigFreezeSpec

	var rowVals []string
	var rowStyles []int
	lastRowIdx := -1
	curRowIdx := -1
	curRowStyle := 0
	lastColIdx := -1
	curColIdx := -1
	cellType := ""
	cellStyleIdx := -1
	inCell := false
	inV := false
	inInlineT := false
	var valBuf strings.Builder
	sparseRowBias := 0

	emitRow := func(rawTargetIdx int, vals []string, styles []int) error {
		targetRowIdx := rawTargetIdx - sparseRowBias
		if targetRowIdx < len(offsets) {
			targetRowIdx = len(offsets)
		}
		if gap := targetRowIdx - len(offsets); gap > maxBigSparseRowGap {
			sparseRowBias += gap - maxBigSparseRowGap
			targetRowIdx = len(offsets) + maxBigSparseRowGap
		}
		// Pad any skipped sparse empty rows cleanly
		for len(offsets) < targetRowIdx {
			offsets = append(offsets, writtenBytes)
			if err := bw.WriteByte('\n'); err != nil {
				return err
			}
			writtenBytes++
			styleOffsets = append(styleOffsets, styleWrittenBytes)
			if err := sbw.WriteByte('\n'); err != nil {
				return err
			}
			styleWrittenBytes++
		}
		offsets = append(offsets, writtenBytes)
		if targetRowIdx == 0 {
			header = make([]string, len(vals))
			copy(header, vals)
		}
		if len(vals) > maxCols {
			maxCols = len(vals)
		}
		if len(styles) > maxCols {
			maxCols = len(styles)
		}
		for c, v := range vals {
			if c > 0 {
				if err := bw.WriteByte(0x1f); err != nil {
					return err
				}
				writtenBytes++
			}
			// Preserve embedded cell newlines safely via \x1e so multiline headers stay intact!
			clean := strings.ReplaceAll(v, "\r\n", "\n")
			clean = strings.ReplaceAll(clean, "\r", "\n")
			clean = strings.ReplaceAll(clean, "\x1f", " ")
			clean = strings.ReplaceAll(clean, "\n", "\x1e")
			n, err := bw.WriteString(clean)
			if err != nil {
				return err
			}
			writtenBytes += int64(n)
		}
		if err := bw.WriteByte('\n'); err != nil {
			return err
		}
		writtenBytes++

		// Emit compact style index line (empty line if all zeros)
		styleOffsets = append(styleOffsets, styleWrittenBytes)
		lastNonZero := -1
		for i := len(styles) - 1; i >= 0; i-- {
			if styles[i] > 0 {
				lastNonZero = i
				break
			}
		}
		if lastNonZero >= 0 {
			for i := 0; i <= lastNonZero; i++ {
				if i > 0 {
					if err := sbw.WriteByte(','); err != nil {
						return err
					}
					styleWrittenBytes++
				}
				if styles[i] > 0 {
					sStr := strconv.Itoa(styles[i])
					n, err := sbw.WriteString(sStr)
					if err != nil {
						return err
					}
					styleWrittenBytes += int64(n)
				}
			}
		}
		if err := sbw.WriteByte('\n'); err != nil {
			return err
		}
		styleWrittenBytes++
		return nil
	}

	for {
		tok, err := dec.Token()
		if err == io.EOF {
			break
		}
		if err != nil {
			return nil, fmt.Errorf("xml stream error in %s: %w", sheetName, err)
		}
		switch t := tok.(type) {
		case xml.StartElement:
			switch t.Name.Local {
			case "sheetFormatPr":
				for _, a := range t.Attr {
					switch a.Name.Local {
					case "defaultColWidth":
						if f, e := strconv.ParseFloat(a.Value, 64); e == nil && f > 0 {
							px := int(math.Round(f*8.0 + 10))
							if px < 40 {
								px = 40
							} else if px > 360 {
								px = 360
							}
							defaultColWidthPx = px
						}
					case "defaultRowHeight":
						if f, e := strconv.ParseFloat(a.Value, 64); e == nil && f > 0 {
							px := int(math.Round(f * 1.28))
							if px < 18 {
								px = 18
							} else if px > 180 {
								px = 180
							}
							defaultRowHeightPx = px
						}
					}
				}
			case "pane":
				var xSplit, ySplit int
				state := ""
				for _, a := range t.Attr {
					switch a.Name.Local {
					case "xSplit":
						if f, e := strconv.ParseFloat(a.Value, 64); e == nil {
							xSplit = int(math.Round(f))
						}
					case "ySplit":
						if f, e := strconv.ParseFloat(a.Value, 64); e == nil {
							ySplit = int(math.Round(f))
						}
					case "state":
						state = strings.ToLower(a.Value)
					}
				}
				if (state == "" || strings.HasPrefix(state, "frozen")) && (xSplit > 0 || ySplit > 0) {
					freeze = &bigFreezeSpec{Rows: ySplit, Cols: xSplit}
				}
			case "col":
				var minC, maxC, colStyle int
				var width float64
				hasWidth := false
				customW := false
				colHidden := false
				for _, a := range t.Attr {
					switch a.Name.Local {
					case "min":
						minC, _ = strconv.Atoi(a.Value)
					case "max":
						maxC, _ = strconv.Atoi(a.Value)
					case "width":
						if f, e := strconv.ParseFloat(a.Value, 64); e == nil {
							width = f
							hasWidth = true
						}
					case "customWidth":
						v := strings.ToLower(strings.TrimSpace(a.Value))
						customW = v == "1" || v == "true"
					case "hidden":
						v := strings.ToLower(strings.TrimSpace(a.Value))
						colHidden = v == "1" || v == "true"
					case "style":
						colStyle, _ = strconv.Atoi(a.Value)
					}
				}
				if customW && hasWidth && width == 0 {
					colHidden = true
				}
				if minC > 0 && maxC >= minC {
					cappedMax := maxC
					if cappedMax > 512 {
						cappedMax = 512
					}
					if colHidden {
						for c := minC - 1; c < cappedMax; c++ {
							hiddenCols[c] = true
						}
					}
					if width > 0 {
						px := int(math.Round(width*8.0 + 10))
						if px < 36 {
							px = 36
						} else if px > 560 {
							px = 560
						}
						for c := minC - 1; c < cappedMax; c++ {
							colWidths[c] = px
						}
					}
					if colStyle > 0 {
						for c := minC - 1; c < cappedMax; c++ {
							colStyles[c] = colStyle
						}
					}
				}
			case "mergeCell":
				for _, a := range t.Attr {
					if a.Name.Local == "ref" && a.Value != "" {
						parts := strings.Split(a.Value, ":")
						if len(parts) == 2 {
							r1, c1 := parseXlsxCellCoord(parts[0])
							r2, c2 := parseXlsxCellCoord(parts[1])
							if r1 >= 0 && c1 >= 0 && r2 >= 0 && c2 >= 0 && len(merges) < 20000 {
								if r1 > r2 {
									r1, r2 = r2, r1
								}
								if c1 > c2 {
									c1, c2 = c2, c1
								}
								merges = append(merges, bigMergeRange{R1: r1, C1: c1, R2: r2, C2: c2})
								if c2+1 > maxCols {
									maxCols = c2 + 1
								}
							}
						}
					}
				}
			case "row":
				rAttr := ""
				htAttr := ""
				sAttr := ""
				rowHidden := false
				for _, a := range t.Attr {
					switch a.Name.Local {
					case "r":
						rAttr = a.Value
					case "ht":
						htAttr = a.Value
					case "s":
						sAttr = a.Value
					case "hidden":
						v := strings.ToLower(strings.TrimSpace(a.Value))
						rowHidden = v == "1" || v == "true"
					}
				}
				if rAttr != "" {
					if n, convErr := strconv.Atoi(rAttr); convErr == nil && n > 0 {
						curRowIdx = n - 1
					} else {
						curRowIdx = lastRowIdx + 1
					}
				} else {
					curRowIdx = lastRowIdx + 1
				}
				if rowHidden && len(hiddenRows) < 50000 {
					hiddenRows[curRowIdx] = true
				}
				if htAttr != "" && len(rowHeights) < 10000 {
					if htPt, convErr := strconv.ParseFloat(htAttr, 64); convErr == nil && htPt > 0 {
						px := int(math.Round(htPt * 1.28))
						if px < 18 {
							px = 18
						} else if px > 360 {
							px = 360
						}
						rowHeights[curRowIdx] = px
					}
				}
				curRowStyle = 0
				if sAttr != "" {
					if si, convErr := strconv.Atoi(sAttr); convErr == nil && si > 0 {
						curRowStyle = si
					}
				}
				lastRowIdx = curRowIdx
				lastColIdx = -1
				rowVals = rowVals[:0]
				rowStyles = rowStyles[:0]
			case "c":
				inCell = true
				cellType = ""
				cellStyleIdx = -1
				curColIdx = lastColIdx + 1
				for _, a := range t.Attr {
					if a.Name.Local == "r" && a.Value != "" {
						if ci := parseXlsxColIndex(a.Value); ci >= 0 {
							curColIdx = ci
						}
					} else if a.Name.Local == "t" {
						cellType = a.Value
					} else if a.Name.Local == "s" {
						if idx, convErr := strconv.Atoi(a.Value); convErr == nil {
							cellStyleIdx = idx
						}
					}
				}
				lastColIdx = curColIdx
				valBuf.Reset()
			case "v":
				if inCell {
					inV = true
				}
			case "t":
				if inCell && cellType == "inlineStr" {
					inInlineT = true
				}
			}
		case xml.CharData:
			if inV || inInlineT {
				valBuf.Write(t)
			}
		case xml.EndElement:
			switch t.Name.Local {
			case "v":
				inV = false
			case "t":
				inInlineT = false
			case "c":
				if inCell && curColIdx >= 0 && curColIdx < maxBigStreamCols {
					raw := valBuf.String()
					resolved := ""
					effStyle := cellStyleIdx
					if effStyle <= 0 {
						if curRowStyle > 0 {
							effStyle = curRowStyle
						} else if cs, ok := colStyles[curColIdx]; ok && cs > 0 {
							effStyle = cs
						}
					}
					switch cellType {
					case "s":
						if idx, convErr := strconv.Atoi(strings.TrimSpace(raw)); convErr == nil && idx >= 0 && idx < len(sharedStrings) {
							resolved = sharedStrings[idx]
						}
					case "b":
						if strings.TrimSpace(raw) == "1" {
							resolved = "TRUE"
						} else if raw != "" {
							resolved = "FALSE"
						}
					default:
						resolved = raw
						if (cellType == "" || cellType == "n") && effStyle >= 0 && len(dateStyleKinds) > 0 {
							if kind, isDate := dateStyleKinds[effStyle]; isDate && strings.TrimSpace(raw) != "" {
								if num, parseErr := strconv.ParseFloat(strings.TrimSpace(raw), 64); parseErr == nil {
									resolved = formatExcelSerialDate(num, kind, date1904)
								}
							}
						}
					}
					if resolved != "" {
						for len(rowVals) <= curColIdx {
							rowVals = append(rowVals, "")
						}
						rowVals[curColIdx] = resolved
					}
					if effStyle > 0 {
						for len(rowStyles) <= curColIdx {
							rowStyles = append(rowStyles, 0)
						}
						rowStyles[curColIdx] = effStyle
					}
				}
				inCell = false
			case "row":
				if curRowIdx >= 0 {
					if err := emitRow(curRowIdx, rowVals, rowStyles); err != nil {
						return nil, err
					}
				}
				curRowIdx = -1
			}
		}
	}

	if err := bw.Flush(); err != nil {
		return nil, err
	}
	if err := sbw.Flush(); err != nil {
		return nil, err
	}

	return &bigSheetData{
		name:               sheetName,
		packPath:           packPath,
		stylePackPath:      stylePackPath,
		isTemp:             true,
		isCsv:              false,
		isTsv:              false,
		offsets:            offsets,
		styleOffsets:       styleOffsets,
		fileSize:           writtenBytes,
		styleFileSize:      styleWrittenBytes,
		totalCols:          maxCols,
		header:             header,
		merges:             merges,
		colWidths:          colWidths,
		rowHeights:         rowHeights,
		hiddenCols:         hiddenCols,
		hiddenRows:         hiddenRows,
		defaultColWidthPx:  defaultColWidthPx,
		defaultRowHeightPx: defaultRowHeightPx,
		freeze:             freeze,
		edits:              make(map[int]map[int]string),
	}, nil
}
