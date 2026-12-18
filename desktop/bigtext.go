package main

import (
	"bytes"
	"crypto/rand"
	"encoding/hex"
	"fmt"
	"io"
	"os"
	"path/filepath"
	"strings"
	"sync"
)

const (
	bigTextThresholdBytes = 4 * 1024 * 1024 // >4 MB .sql/.log/.txt/.jsonl/.md/.json/.xml/.yaml/.conf streams from disk
)

type bigTextMeta struct {
	SessionID  string `json:"sessionId"`
	Filename   string `json:"filename"`
	FilePath   string `json:"filePath"`
	FileSize   int64  `json:"fileSize"`
	Kind       string `json:"kind"`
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
	id       string
	filePath string
	filename string
	fileSize int64
	kind     string
	offsets  []int64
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
	case ".json", ".jsonc", ".jsonl", ".ndjson":
		return "json", true
	case ".yaml", ".yml":
		return "yaml", true
	case ".xml", ".svg":
		return "xml", true
	case ".conf", ".cfg", ".ini", ".toml", ".env", ".properties":
		return "conf", true
	default:
		return "", false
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

	// Fast 1 MB chunked SIMD bytes.IndexByte scanner (~8 bytes/line RAM)
	offsets := make([]int64, 0, 65536)
	buf := make([]byte, 1024*1024)
	var pos int64
	var sampleBuf bytes.Buffer
	firstChunk := true

	for {
		n, readErr := f.Read(buf)
		if n > 0 {
			chunk := buf[:n]
			startIdx := 0
			if firstChunk {
				firstChunk = false
				if n >= 3 && chunk[0] == 0xef && chunk[1] == 0xbb && chunk[2] == 0xbf {
					startIdx = 3
				}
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
		offsets:  offsets,
	}

	e.mu.Lock()
	if len(e.sessions) >= 3 {
		for oldID := range e.sessions {
			delete(e.sessions, oldID)
			if len(e.sessions) < 3 {
				break
			}
		}
	}
	e.sessions[sid] = sess
	e.mu.Unlock()

	return &bigTextMeta{
		SessionID:  sid,
		Filename:   sess.filename,
		FilePath:   filePath,
		FileSize:   info.Size(),
		Kind:       kind,
		TotalLines: len(offsets),
		SampleText: sampleBuf.String(),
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
	e.mu.RUnlock()
	if !ok {
		return nil, fmt.Errorf("bigtext session not found")
	}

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
			lineBytes := bytes.TrimRight(raw[relStart:relEnd], "\r\n")
			out = append(out, bigTextLineDTO{L: idx, Text: string(lineBytes)})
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
