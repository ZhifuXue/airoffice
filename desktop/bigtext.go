package main

import (
	"bytes"
	"crypto/rand"
	"encoding/binary"
	"encoding/hex"
	"fmt"
	"io"
	"os"
	"path/filepath"
	"strings"
	"sync"
	"sync/atomic"
	"time"
	"unicode/utf16"
	"unicode/utf8"
)

const (
	bigTextThresholdBytes = 4 * 1024 * 1024 // >4 MB .sql/.log/.txt/.jsonl/.md/.json/.xml/.yaml/.conf streams from disk
	maxBigTextSessions    = 12
)

type bigTextMeta struct {
	SessionID  string `json:"sessionId"`
	Filename   string `json:"filename"`
	FilePath   string `json:"filePath"`
	FileSize   int64  `json:"fileSize"`
	Kind       string `json:"kind"`
	Encoding   string `json:"encoding,omitempty"`
	TotalLines int    `json:"totalLines"`
	SampleText string `json:"sampleText"`
}

type bigTextLineDTO struct {
	L    int    `json:"l"`
	Text string `json:"text"`
}

type bigTextPageResp struct {
	OK           bool             `json:"ok"`
	SessionID    string           `json:"sessionId"`
	StartLine    int              `json:"startLine"`
	TotalLines   int              `json:"totalLines"`
	MatchedTotal int              `json:"matchedTotal"`
	Truncated    bool             `json:"truncated"`
	Lines        []bigTextLineDTO `json:"lines"`
}

type bigTextSession struct {
	id            string
	filePath      string
	filename      string
	fileSize      int64
	kind          string
	encoding      string // "utf-8" | "utf-16le" | "utf-16be"
	offsets       []int64
	lastUsed      atomic.Int64
	activeReaders atomic.Int32
}

// BigTextEngine streams multi-million-line .sql/.log/.txt/.jsonl/.md/.conf files directly from disk
// using ~8 bytes/line of RAM (only int64 byte offsets in memory).
type BigTextEngine struct {
	mu       sync.RWMutex
	sessions map[string]*bigTextSession
}

func NewBigTextEngine() *BigTextEngine {
	return &BigTextEngine{
		sessions: make(map[string]*bigTextSession),
	}
}

func (e *BigTextEngine) CloseAll() {
	e.mu.Lock()
	defer e.mu.Unlock()
	for id := range e.sessions {
		delete(e.sessions, id)
	}
}

func isBigTextPath(path string) (string, bool) {
	ext := strings.ToLower(filepath.Ext(path))
	switch ext {
	case ".sql", ".ddl", ".dml", ".psql", ".mysql":
		return "sql", true
	case ".log", ".txt":
		return "txt", true
	case ".md", ".markdown":
		return "md", true
	case ".json", ".jsonc", ".jsonl", ".ndjson", ".geojson":
		return "json", true
	case ".yaml", ".yml":
		return "yaml", true
	case ".xml", ".svg", ".plist":
		return "xml", true
	case ".conf", ".cfg", ".ini", ".toml", ".env", ".properties", ".cnf":
		return "conf", true
	default:
		return "", false
	}
}

func detectBigTextEncoding(head []byte) (encoding string, bomLen int) {
	if len(head) >= 3 && head[0] == 0xef && head[1] == 0xbb && head[2] == 0xbf {
		return "utf-8", 3
	}
	if len(head) >= 2 && head[0] == 0xff && head[1] == 0xfe {
		return "utf-16le", 2
	}
	if len(head) >= 2 && head[0] == 0xfe && head[1] == 0xff {
		return "utf-16be", 2
	}
	// Heuristic check for BOM-less UTF-16 ASCII/CJK text
	checkLen := len(head)
	if checkLen > 512 {
		checkLen = 512
	}
	if checkLen >= 8 {
		evenZero, oddZero := 0, 0
		pairs := checkLen / 2
		for i := 0; i+1 < checkLen; i += 2 {
			if head[i] == 0 {
				evenZero++
			}
			if head[i+1] == 0 {
				oddZero++
			}
		}
		if oddZero > pairs/2 && evenZero < pairs/10 {
			return "utf-16le", 0
		}
		if evenZero > pairs/2 && oddZero < pairs/10 {
			return "utf-16be", 0
		}
	}
	return "utf-8", 0
}

func decodeBigTextLineBytes(raw []byte, encoding string) string {
	switch encoding {
	case "utf-16le", "utf-16be":
		le := encoding == "utf-16le"
		n := len(raw) &^ 1
		if n == 0 {
			return ""
		}
		u16 := make([]uint16, 0, n/2)
		for i := 0; i < n; i += 2 {
			var v uint16
			if le {
				v = binary.LittleEndian.Uint16(raw[i : i+2])
			} else {
				v = binary.BigEndian.Uint16(raw[i : i+2])
			}
			if v == '\r' || v == '\n' {
				continue
			}
			u16 = append(u16, v)
		}
		return string(utf16.Decode(u16))
	default:
		trimmed := bytes.TrimRight(raw, "\r\n")
		if utf8.Valid(trimmed) {
			return string(trimmed)
		}
		// Clean fallback for single-byte / legacy bytes without producing corrupt multi-byte sequences
		runes := make([]rune, 0, len(trimmed))
		for len(trimmed) > 0 {
			r, size := utf8.DecodeRune(trimmed)
			if r == utf8.RuneError && size == 1 {
				runes = append(runes, rune(trimmed[0]))
				trimmed = trimmed[1:]
			} else {
				runes = append(runes, r)
				trimmed = trimmed[size:]
			}
		}
		return string(runes)
	}
}

func (e *BigTextEngine) OpenFile(filePath string) (*bigTextMeta, error) {
	info, err := os.Stat(filePath)
	if err != nil {
		return nil, err
	}
	kind, ok := isBigTextPath(filePath)
	if !ok {
		kind = "txt"
	}

	f, err := os.Open(filePath)
	if err != nil {
		return nil, err
	}
	defer f.Close()

	// Fast 1 MB chunked scanner (~8 bytes/line RAM), supporting UTF-8 & 2-byte aligned UTF-16LE/BE
	offsets := make([]int64, 0, 65536)
	buf := make([]byte, 1024*1024)
	var pos int64
	var sampleBuf bytes.Buffer
	firstChunk := true
	encoding := "utf-8"
	var carryByte []byte

	for {
		n, readErr := f.Read(buf)
		if n > 0 {
			chunk := buf[:n]
			startIdx := 0
			if firstChunk {
				firstChunk = false
				encoding, startIdx = detectBigTextEncoding(chunk)
				if int64(startIdx) < info.Size() {
					offsets = append(offsets, int64(startIdx))
				}
				if sampleBuf.Len() < 8192 {
					take := n - startIdx
					if take > 8192-sampleBuf.Len() {
						take = 8192 - sampleBuf.Len()
					}
					sampleBuf.Write(chunk[startIdx : startIdx+take])
				}
			}

			if encoding == "utf-16le" || encoding == "utf-16be" {
				isLE := encoding == "utf-16le"
				idx := startIdx
				if len(carryByte) == 1 && idx < n {
					var cu uint16
					if isLE {
						cu = uint16(carryByte[0]) | (uint16(chunk[idx]) << 8)
					} else {
						cu = (uint16(carryByte[0]) << 8) | uint16(chunk[idx])
					}
					carryByte = nil
					idx++
					if cu == '\n' {
						nextOff := pos + int64(idx)
						if nextOff < info.Size() {
							offsets = append(offsets, nextOff)
						}
					}
				}
				for idx+1 < n {
					var cu uint16
					if isLE {
						cu = binary.LittleEndian.Uint16(chunk[idx : idx+2])
					} else {
						cu = binary.BigEndian.Uint16(chunk[idx : idx+2])
					}
					idx += 2
					if cu == '\n' {
						nextOff := pos + int64(idx)
						if nextOff < info.Size() {
							offsets = append(offsets, nextOff)
						}
					}
				}
				if idx < n {
					carryByte = []byte{chunk[idx]}
				}
			} else {
				idx := startIdx
				for idx < n {
					rel := bytes.IndexByte(chunk[idx:], '\n')
					if rel < 0 {
						break
					}
					nextOff := pos + int64(idx+rel+1)
					if nextOff < info.Size() {
						offsets = append(offsets, nextOff)
					}
					idx += rel + 1
				}
			}
			pos += int64(n)
		}
		if readErr == io.EOF {
			break
		}
		if readErr != nil {
			return nil, readErr
		}
	}

	b := make([]byte, 8)
	_, _ = rand.Read(b)
	sid := hex.EncodeToString(b)

	sess := &bigTextSession{
		id:       sid,
		filePath: filePath,
		filename: filepath.Base(filePath),
		fileSize: info.Size(),
		kind:     kind,
		encoding: encoding,
		offsets:  offsets,
	}
	sess.lastUsed.Store(time.Now().UnixNano())

	e.mu.Lock()
	for len(e.sessions) >= maxBigTextSessions {
		var victimID string
		var oldestTS int64 = 1<<63 - 1
		for id, cand := range e.sessions {
			if cand.activeReaders.Load() > 0 {
				continue
			}
			if ts := cand.lastUsed.Load(); ts < oldestTS {
				oldestTS = ts
				victimID = id
			}
		}
		if victimID == "" {
			break
		}
		delete(e.sessions, victimID)
	}
	e.sessions[sid] = sess
	e.mu.Unlock()

	sampleStr := decodeBigTextLineBytes(sampleBuf.Bytes(), encoding)
	return &bigTextMeta{
		SessionID:  sid,
		Filename:   sess.filename,
		FilePath:   filePath,
		FileSize:   info.Size(),
		Kind:       kind,
		Encoding:   encoding,
		TotalLines: len(offsets),
		SampleText: sampleStr,
	}, nil
}

func (e *BigTextEngine) ReadPage(sessionID string, startLine, limit int, query string) (*bigTextPageResp, error) {
	if limit <= 0 || limit > 1000 {
		limit = 200
	}
	if startLine < 0 {
		startLine = 0
	}

	e.mu.RLock()
	sess, ok := e.sessions[sessionID]
	if ok {
		sess.activeReaders.Add(1)
		sess.lastUsed.Store(time.Now().UnixNano())
	}
	e.mu.RUnlock()
	if !ok {
		return nil, fmt.Errorf("bigtext session not found")
	}
	defer sess.activeReaders.Add(-1)

	total := len(sess.offsets)
	resp := &bigTextPageResp{
		OK:           true,
		SessionID:    sessionID,
		StartLine:    startLine,
		TotalLines:   total,
		MatchedTotal: total,
		Lines:        make([]bigTextLineDTO, 0, limit),
	}
	if total == 0 {
		return resp, nil
	}

	f, err := os.Open(sess.filePath)
	if err != nil {
		return nil, err
	}
	defer f.Close()

	readRange := func(lo, hi int) ([]bigTextLineDTO, error) {
		if lo >= total {
			return nil, nil
		}
		if hi > total {
			hi = total
		}
		startByte := sess.offsets[lo]
		endByte := sess.fileSize
		if hi < total {
			endByte = sess.offsets[hi]
		}
		span := endByte - startByte
		if span <= 0 {
			return nil, nil
		}
		if span > 16*1024*1024 {
			span = 16 * 1024 * 1024
		}
		raw := make([]byte, span)
		n, rErr := f.ReadAt(raw, startByte)
		if rErr != nil && rErr != io.EOF {
			return nil, rErr
		}
		raw = raw[:n]
		out := make([]bigTextLineDTO, 0, hi-lo)
		for idx := lo; idx < hi; idx++ {
			relStart := int(sess.offsets[idx] - startByte)
			relEnd := n
			if idx+1 < hi {
				relEnd = int(sess.offsets[idx+1] - startByte)
			}
			if relStart < 0 || relStart > n {
				break
			}
			if relEnd > n {
				relEnd = n
			}
			out = append(out, bigTextLineDTO{
				L:    idx,
				Text: decodeBigTextLineBytes(raw[relStart:relEnd], sess.encoding),
			})
		}
		return out, nil
	}

	q := strings.ToLower(strings.TrimSpace(query))
	if q == "" {
		lines, rErr := readRange(startLine, startLine+limit)
		if rErr != nil {
			return nil, rErr
		}
		resp.Lines = lines
		return resp, nil
	}

	// Streaming search across millions of lines in 4096-line blocks
	const maxMatches = 50000
	matched := 0
	const batch = 4096
	for blk := 0; blk < total && matched < maxMatches; blk += batch {
		hi := blk + batch
		if hi > total {
			hi = total
		}
		lines, rErr := readRange(blk, hi)
		if rErr != nil {
			return nil, rErr
		}
		for _, ln := range lines {
			if strings.Contains(strings.ToLower(ln.Text), q) {
				if matched >= startLine && len(resp.Lines) < limit {
					resp.Lines = append(resp.Lines, ln)
				}
				matched++
				if matched >= maxMatches {
					resp.Truncated = true
					break
				}
			}
		}
	}
	resp.MatchedTotal = matched
	return resp, nil
}
