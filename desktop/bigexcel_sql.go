package main

import (
	"bufio"
	"fmt"
	"io"
	"math"
	"os"
	"regexp"
	"sort"
	"strconv"
	"strings"
	"time"
)

const maxSqlGroups = 100000

type bigSqlResp struct {
	OK          bool       `json:"ok"`
	Error       string     `json:"error,omitempty"`
	Columns     []string   `json:"columns"`
	Rows        [][]string `json:"rows"`
	ScannedRows int        `json:"scannedRows"`
	MatchedRows int        `json:"matchedRows"`
	Truncated   bool       `json:"truncated"`
	ElapsedMs   float64    `json:"elapsedMs"`
}

type sqlAggBucket struct {
	sample []string
	count  int
	sums   []float64
	cnts   []int
	mins   []float64
	maxs   []float64
}

type sqlSelectItem struct {
	isStar  bool
	isAgg   bool
	hidden  bool
	fn      string // COUNT, SUM, AVG, MIN, MAX
	colIdx  int
	label   string
	rawExpr string
}

var (
	reSqlSelect  = regexp.MustCompile(`(?is)^SELECT\s+(DISTINCT\s+)?(.+?)(?:\s+FROM\s+(?:\[[^\]]+\]|[` + "`" + `"\w\p{Han}.-]+))?(?:\s+WHERE\s+(.+?))?(?:\s+GROUP\s+BY\s+(.+?))?(?:\s+HAVING\s+(.+?))?(?:\s+ORDER\s+BY\s+(.+?))?(?:\s+LIMIT\s+(\d+)(?:\s*(?:OFFSET|,)\s*(\d+))?)?$`)
	reSqlAgg     = regexp.MustCompile(`(?i)^(COUNT|SUM|AVG|MIN|MAX)\s*\(\s*(.+?)\s*\)$`)
	reSqlAlias   = regexp.MustCompile(`(?is)^(.+?)\s+AS\s+(\[[^\]]+\]|[` + "`" + `"\w\p{Han}-]+)$`)
	reSqlBetween = regexp.MustCompile(`(?is)^(.+?)\s+(NOT\s+)?BETWEEN\s+(.+?)\s+AND\s+(.+)$`)
	reSqlIn      = regexp.MustCompile(`(?is)^(.+?)\s+(NOT\s+)?IN\s*\((.+)\)$`)
	reSqlCmp     = regexp.MustCompile(`(?is)^(.+?)\s*(>=|<=|<>|!=|=|>|<)\s*(.+)$`)
	reSqlLike    = regexp.MustCompile(`(?is)^(.+?)\s+(NOT\s+)?I?LIKE\s+(.+)$`)
	reSqlNull    = regexp.MustCompile(`(?is)^(.+?)\s+IS\s+(NOT\s+)?NULL$`)
)

func unquoteSqlIdent(s string) string {
	s = strings.TrimSpace(s)
	if len(s) >= 2 {
		switch {
		case s[0] == '`' && s[len(s)-1] == '`':
			return strings.ReplaceAll(s[1:len(s)-1], "``", "`")
		case s[0] == '"' && s[len(s)-1] == '"':
			return strings.ReplaceAll(s[1:len(s)-1], `""`, `"`)
		case s[0] == '\'' && s[len(s)-1] == '\'':
			return strings.ReplaceAll(s[1:len(s)-1], `''`, `'`)
		case s[0] == '[' && s[len(s)-1] == ']':
			return s[1 : len(s)-1]
		}
	}
	return s
}

func normalizeSqlExprKey(s string) string {
	var b strings.Builder
	for _, r := range strings.ToLower(strings.TrimSpace(s)) {
		if r != ' ' && r != '\t' && r != '`' && r != '"' && r != '[' && r != ']' {
			b.WriteRune(r)
		}
	}
	return b.String()
}

func resolveBigColWithMap(name string, headers []string, exprMap map[string]int) int {
	if len(exprMap) > 0 {
		if idx, ok := exprMap[normalizeSqlExprKey(name)]; ok {
			return idx
		}
	}
	return resolveBigCol(name, headers)
}

func resolveBigCol(name string, headers []string) int {
	clean := strings.TrimSpace(unquoteSqlIdent(name))
	low := strings.ToLower(clean)
	for i, h := range headers {
		if strings.ToLower(strings.TrimSpace(h)) == low {
			return i
		}
	}
	// Column letter fallback A..Z, AA..ZZ
	if len(clean) >= 1 && len(clean) <= 2 {
		allAlpha := true
		idx := 0
		for _, ch := range strings.ToUpper(clean) {
			if ch < 'A' || ch > 'Z' {
				allAlpha = false
				break
			}
			idx = idx*26 + int(ch-'A'+1)
		}
		if allAlpha && idx-1 >= 0 && idx-1 < len(headers) {
			return idx - 1
		}
	}
	return -1
}

func parseBigNum(s string) (float64, bool) {
	t := strings.TrimSpace(s)
	if t == "" {
		return 0, false
	}
	t = strings.TrimLeft(t, "¥$ ")
	t = strings.ReplaceAll(t, ",", "")
	if len(t) >= 12 && !strings.Contains(t, ".") {
		return 0, false
	}
	v, err := strconv.ParseFloat(t, 64)
	if err != nil || math.IsNaN(v) || math.IsInf(v, 0) {
		return 0, false
	}
	return v, true
}

func splitSqlCSVTopLevel(src string) []string {
	var parts []string
	var cur strings.Builder
	var quote byte
	inBracket := false
	parenDepth := 0

	for i := 0; i < len(src); i++ {
		ch := src[i]
		if quote != 0 {
			cur.WriteByte(ch)
			if ch == quote {
				if i+1 < len(src) && src[i+1] == quote {
					cur.WriteByte(src[i+1])
					i++
				} else {
					quote = 0
				}
			}
			continue
		}
		if inBracket {
			cur.WriteByte(ch)
			if ch == ']' {
				inBracket = false
			}
			continue
		}
		switch ch {
		case '\'', '"', '`':
			quote = ch
			cur.WriteByte(ch)
		case '[':
			inBracket = true
			cur.WriteByte(ch)
		case '(':
			parenDepth++
			cur.WriteByte(ch)
		case ')':
			if parenDepth > 0 {
				parenDepth--
			}
			cur.WriteByte(ch)
		case ',':
			if parenDepth == 0 {
				if trimmed := strings.TrimSpace(cur.String()); trimmed != "" {
					parts = append(parts, trimmed)
				}
				cur.Reset()
			} else {
				cur.WriteByte(ch)
			}
		default:
			cur.WriteByte(ch)
		}
	}
	if trimmed := strings.TrimSpace(cur.String()); trimmed != "" {
		parts = append(parts, trimmed)
	}
	return parts
}

func stripOuterSqlParens(s string) string {
	s = strings.TrimSpace(s)
	for len(s) >= 2 && s[0] == '(' && s[len(s)-1] == ')' {
		var quote byte
		inBracket := false
		depth := 0
		wrapsAll := true
		for i := 0; i < len(s); i++ {
			ch := s[i]
			if quote != 0 {
				if ch == quote {
					if i+1 < len(s) && s[i+1] == quote {
						i++
					} else {
						quote = 0
					}
				}
				continue
			}
			if inBracket {
				if ch == ']' {
					inBracket = false
				}
				continue
			}
			switch ch {
			case '\'', '"', '`':
				quote = ch
			case '[':
				inBracket = true
			case '(':
				depth++
			case ')':
				depth--
				if depth == 0 && i < len(s)-1 {
					wrapsAll = false
				}
			}
			if !wrapsAll {
				break
			}
		}
		if wrapsAll && depth == 0 {
			s = strings.TrimSpace(s[1 : len(s)-1])
		} else {
			break
		}
	}
	return s
}

func isSqlWordBoundary(b byte) bool {
	return b == ' ' || b == '\t' || b == '\r' || b == '\n' || b == '(' || b == ')'
}

// splitSqlBoolTopLevel splits WHERE/HAVING expressions on top-level OR / AND keywords
// while respecting string quotes, [brackets], parentheses, and BETWEEN ... AND ... ranges.
func splitSqlBoolTopLevel(src string, kw string) []string {
	var parts []string
	var quote byte
	inBracket := false
	parenDepth := 0
	pendingBetweenAnd := false
	lastSplit := 0
	kwLen := len(kw)

	for i := 0; i < len(src); i++ {
		ch := src[i]
		if quote != 0 {
			if ch == quote {
				if i+1 < len(src) && src[i+1] == quote {
					i++
				} else {
					quote = 0
				}
			}
			continue
		}
		if inBracket {
			if ch == ']' {
				inBracket = false
			}
			continue
		}
		switch ch {
		case '\'', '"', '`':
			quote = ch
			continue
		case '[':
			inBracket = true
			continue
		case '(':
			parenDepth++
			continue
		case ')':
			if parenDepth > 0 {
				parenDepth--
			}
			continue
		}
		if parenDepth != 0 {
			continue
		}
		if kw == "AND" && i+7 <= len(src) && strings.EqualFold(src[i:i+7], "BETWEEN") {
			prevOK := i == 0 || isSqlWordBoundary(src[i-1])
			nextOK := i+7 < len(src) && isSqlWordBoundary(src[i+7])
			if prevOK && nextOK {
				pendingBetweenAnd = true
				i += 6
				continue
			}
		}
		if i+kwLen <= len(src) && strings.EqualFold(src[i:i+kwLen], kw) {
			prevOK := i > 0 && isSqlWordBoundary(src[i-1])
			nextOK := i+kwLen < len(src) && isSqlWordBoundary(src[i+kwLen])
			if prevOK && nextOK {
				if kw == "AND" && pendingBetweenAnd {
					pendingBetweenAnd = false
					i += kwLen - 1
					continue
				}
				part := strings.TrimSpace(src[lastSplit:i])
				if part != "" {
					parts = append(parts, part)
				}
				lastSplit = i + kwLen
				i += kwLen - 1
			}
		}
	}
	if len(parts) == 0 {
		return nil
	}
	tail := strings.TrimSpace(src[lastSplit:])
	if tail != "" {
		parts = append(parts, tail)
	}
	return parts
}

func buildBigWhereFn(whereStr string, headers []string) (func([]string) bool, error) {
	return buildBigWhereFnWithMap(whereStr, headers, nil)
}

func buildBigWhereFnWithMap(whereStr string, headers []string, exprMap map[string]int) (func([]string) bool, error) {
	src := stripOuterSqlParens(whereStr)
	if src == "" {
		return func([]string) bool { return true }, nil
	}
	if orParts := splitSqlBoolTopLevel(src, "OR"); len(orParts) > 1 {
		var fns []func([]string) bool
		for _, p := range orParts {
			fn, err := buildBigWhereFnWithMap(p, headers, exprMap)
			if err != nil {
				return nil, err
			}
			fns = append(fns, fn)
		}
		return func(row []string) bool {
			for _, fn := range fns {
				if fn(row) {
					return true
				}
			}
			return false
		}, nil
	}
	if andParts := splitSqlBoolTopLevel(src, "AND"); len(andParts) > 1 {
		var fns []func([]string) bool
		for _, p := range andParts {
			fn, err := buildBigWhereFnWithMap(p, headers, exprMap)
			if err != nil {
				return nil, err
			}
			fns = append(fns, fn)
		}
		return func(row []string) bool {
			for _, fn := range fns {
				if !fn(row) {
					return false
				}
			}
			return true
		}, nil
	}

	e := stripOuterSqlParens(src)
	if m := reSqlNull.FindStringSubmatch(e); m != nil {
		col := resolveBigColWithMap(m[1], headers, exprMap)
		isNot := strings.TrimSpace(m[2]) != ""
		return func(row []string) bool {
			val := ""
			if col >= 0 && col < len(row) {
				val = strings.TrimSpace(row[col])
			}
			if isNot {
				return val != ""
			}
			return val == ""
		}, nil
	}
	if m := reSqlBetween.FindStringSubmatch(e); m != nil {
		col := resolveBigColWithMap(m[1], headers, exprMap)
		isNot := strings.TrimSpace(m[2]) != ""
		lowRaw := unquoteSqlIdent(m[3])
		highRaw := unquoteSqlIdent(m[4])
		lowNum, lowIsNum := parseBigNum(lowRaw)
		highNum, highIsNum := parseBigNum(highRaw)
		lowStr := strings.ToLower(strings.TrimSpace(lowRaw))
		highStr := strings.ToLower(strings.TrimSpace(highRaw))
		return func(row []string) bool {
			val := ""
			if col >= 0 && col < len(row) {
				val = row[col]
			}
			hit := false
			if lowIsNum && highIsNum {
				if vNum, ok := parseBigNum(val); ok {
					hit = vNum >= lowNum && vNum <= highNum
				}
			} else {
				vStr := strings.ToLower(strings.TrimSpace(val))
				hit = vStr >= lowStr && vStr <= highStr
			}
			if isNot {
				return !hit
			}
			return hit
		}, nil
	}
	if m := reSqlIn.FindStringSubmatch(e); m != nil {
		col := resolveBigColWithMap(m[1], headers, exprMap)
		isNot := strings.TrimSpace(m[2]) != ""
		items := splitSqlCSVTopLevel(m[3])
		strSet := make(map[string]struct{}, len(items))
		var numList []float64
		for _, it := range items {
			u := unquoteSqlIdent(it)
			strSet[strings.ToLower(strings.TrimSpace(u))] = struct{}{}
			if nv, ok := parseBigNum(u); ok {
				numList = append(numList, nv)
			}
		}
		return func(row []string) bool {
			val := ""
			if col >= 0 && col < len(row) {
				val = row[col]
			}
			_, hit := strSet[strings.ToLower(strings.TrimSpace(val))]
			if !hit && len(numList) > 0 {
				if vNum, ok := parseBigNum(val); ok {
					for _, nv := range numList {
						if vNum == nv {
							hit = true
							break
						}
					}
				}
			}
			if isNot {
				return !hit
			}
			return hit
		}, nil
	}
	if m := reSqlLike.FindStringSubmatch(e); m != nil {
		col := resolveBigColWithMap(m[1], headers, exprMap)
		isNot := strings.TrimSpace(m[2]) != ""
		pat := unquoteSqlIdent(m[3])
		rxStr := "(?i)^" + strings.ReplaceAll(strings.ReplaceAll(regexp.QuoteMeta(pat), "%", ".*"), "_", ".") + "$"
		rx, err := regexp.Compile(rxStr)
		if err != nil {
			return nil, err
		}
		return func(row []string) bool {
			val := ""
			if col >= 0 && col < len(row) {
				val = row[col]
			}
			hit := rx.MatchString(val)
			if isNot {
				return !hit
			}
			return hit
		}, nil
	}
	if m := reSqlCmp.FindStringSubmatch(e); m != nil {
		col := resolveBigColWithMap(m[1], headers, exprMap)
		op := m[2]
		rhsRaw := unquoteSqlIdent(m[3])
		rhsLow := strings.ToLower(strings.TrimSpace(rhsRaw))
		rhsNum, rhsIsNum := parseBigNum(rhsRaw)
		return func(row []string) bool {
			val := ""
			if col >= 0 && col < len(row) {
				val = row[col]
			}
			lvNum, lvIsNum := parseBigNum(val)
			if lvIsNum && rhsIsNum {
				switch op {
				case "=":
					return lvNum == rhsNum
				case "!=", "<>":
					return lvNum != rhsNum
				case ">":
					return lvNum > rhsNum
				case ">=":
					return lvNum >= rhsNum
				case "<":
					return lvNum < rhsNum
				case "<=":
					return lvNum <= rhsNum
				}
			}
			lvLow := strings.ToLower(strings.TrimSpace(val))
			switch op {
			case "=":
				return lvLow == rhsLow
			case "!=", "<>":
				return lvLow != rhsLow
			case ">":
				return lvLow > rhsLow
			case ">=":
				return lvLow >= rhsLow
			case "<":
				return lvLow < rhsLow
			case "<=":
				return lvLow <= rhsLow
			}
			return false
		}, nil
	}
	return nil, fmt.Errorf("无法解析 WHERE/HAVING 条件: %s", e)
}

// QuerySQL executes streaming SQL directly over multi-million-row disk-backed spreadsheets
// without ever loading the full file into memory.
func (e *BigExcelEngine) QuerySQL(sessionID string, sheetIdx int, rawSQL string) (*bigSqlResp, error) {
	t0 := time.Now()
	clean := strings.TrimSpace(strings.TrimRight(strings.TrimSpace(rawSQL), ";"))
	if clean == "" {
		return nil, fmt.Errorf("SQL 语句不能为空")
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
	headers := append([]string(nil), sh.header...)
	totalCols := sh.totalCols
	totalOffsets := len(sh.offsets)
	packPath := sh.packPath
	tableRows := make([][]string, len(sess.sheets))
	for i, s := range sess.sheets {
		tableRows[i] = []string{strconv.Itoa(i + 1), s.name, strconv.Itoa(len(s.offsets))}
	}
	e.mu.RUnlock()
	defer sess.activeReaders.Add(-1)

	if len(headers) == 0 {
		headers = make([]string, totalCols)
		for i := range headers {
			headers[i] = fmt.Sprintf("列%d", i+1)
		}
	}

	// DESCRIBE / SHOW TABLES fast-path
	lowClean := strings.ToLower(clean)
	if strings.HasPrefix(lowClean, "show tables") {
		return &bigSqlResp{
			OK: true, Columns: []string{"序号", "工作表名", "总行数"}, Rows: tableRows,
			ScannedRows: len(tableRows), MatchedRows: len(tableRows), ElapsedMs: float64(time.Since(t0).Microseconds()) / 1000.0,
		}, nil
	}
	if strings.HasPrefix(lowClean, "describe") || strings.HasPrefix(lowClean, "desc ") || lowClean == "desc" {
		rows := make([][]string, len(headers))
		for i, h := range headers {
			rows[i] = []string{strconv.Itoa(i + 1), h, "TEXT/NUM"}
		}
		return &bigSqlResp{
			OK: true, Columns: []string{"列号", "字段名", "类型"}, Rows: rows,
			ScannedRows: totalOffsets, MatchedRows: len(rows), ElapsedMs: float64(time.Since(t0).Microseconds()) / 1000.0,
		}, nil
	}

	m := reSqlSelect.FindStringSubmatch(clean)
	if m == nil {
		return nil, fmt.Errorf("仅支持 SELECT / WHERE / GROUP BY / HAVING / ORDER BY / LIMIT / DESCRIBE / SHOW TABLES 查询")
	}
	isDistinct := strings.TrimSpace(m[1]) != ""
	selectRaw := strings.TrimSpace(m[2])
	whereRaw := strings.TrimSpace(m[3])
	groupByRaw := strings.TrimSpace(m[4])
	havingRaw := strings.TrimSpace(m[5])
	orderByRaw := strings.TrimSpace(m[6])
	limit := 500
	if m[7] != "" {
		if v, err := strconv.Atoi(m[7]); err == nil && v > 0 {
			limit = v
			if limit > 5000 {
				limit = 5000
			}
		}
	}
	offset := 0
	if m[8] != "" {
		if v, err := strconv.Atoi(m[8]); err == nil && v >= 0 {
			offset = v
		}
	}

	whereFn, err := buildBigWhereFn(whereRaw, headers)
	if err != nil {
		return nil, err
	}

	// Parse select items
	rawItems := splitSqlCSVTopLevel(selectRaw)
	specs := make([]sqlSelectItem, 0, len(rawItems))
	hasAgg := groupByRaw != "" || havingRaw != ""
	for _, it := range rawItems {
		s := strings.TrimSpace(it)
		if s == "*" {
			specs = append(specs, sqlSelectItem{isStar: true})
			continue
		}
		alias := ""
		expr := s
		if am := reSqlAlias.FindStringSubmatch(s); am != nil {
			expr = strings.TrimSpace(am[1])
			alias = unquoteSqlIdent(am[2])
		}
		if ag := reSqlAgg.FindStringSubmatch(expr); ag != nil {
			hasAgg = true
			fn := strings.ToUpper(ag[1])
			arg := strings.TrimSpace(ag[2])
			ci := -1
			if arg != "*" {
				ci = resolveBigCol(arg, headers)
			}
			lbl := alias
			if lbl == "" {
				lbl = fmt.Sprintf("%s(%s)", fn, arg)
			}
			specs = append(specs, sqlSelectItem{isAgg: true, fn: fn, colIdx: ci, label: lbl, rawExpr: expr})
		} else {
			ci := resolveBigCol(expr, headers)
			lbl := alias
			if lbl == "" {
				if ci >= 0 && ci < len(headers) {
					lbl = headers[ci]
				} else {
					lbl = unquoteSqlIdent(expr)
				}
			}
			specs = append(specs, sqlSelectItem{colIdx: ci, label: lbl, rawExpr: expr})
		}
	}

	f, err := os.Open(packPath)
	if err != nil {
		return nil, err
	}
	defer f.Close()

	e.mu.RLock()
	defer e.mu.RUnlock()

	totalRows := len(sh.offsets)
	reader := bufio.NewReaderSize(f, 512*1024)
	if totalRows > 0 && sh.offsets[0] > 0 {
		_, _ = io.CopyN(io.Discard, reader, sh.offsets[0])
	}
	rowBuf := make([]byte, 0, 4096)
	scanned := 0

	// Aggregation mode
	if hasAgg {
		// Auto-register any aggregate expressions referenced in HAVING or ORDER BY that were not projected in SELECT
		reInlineAgg := regexp.MustCompile(`(?i)\b(COUNT|SUM|AVG|MIN|MAX)\s*\(\s*([^)]+?)\s*\)`)
		for _, clauseRaw := range []string{havingRaw, orderByRaw} {
			if clauseRaw == "" {
				continue
			}
			for _, sub := range reInlineAgg.FindAllStringSubmatch(clauseRaw, -1) {
				fullExpr := sub[0]
				normKey := normalizeSqlExprKey(fullExpr)
				already := false
				for _, sp := range specs {
					if normalizeSqlExprKey(sp.rawExpr) == normKey || normalizeSqlExprKey(sp.label) == normKey {
						already = true
						break
					}
				}
				if !already {
					fn := strings.ToUpper(sub[1])
					arg := strings.TrimSpace(sub[2])
					ci := -1
					if arg != "*" {
						ci = resolveBigCol(arg, headers)
					}
					specs = append(specs, sqlSelectItem{
						isAgg: true, hidden: true, fn: fn, colIdx: ci,
						label: fmt.Sprintf("%s(%s)", fn, arg), rawExpr: fullExpr,
					})
				}
			}
		}

		exprMap := make(map[string]int, len(specs)*2)
		allCols := make([]string, len(specs))
		visibleCount := 0
		for i, sp := range specs {
			allCols[i] = sp.label
			exprMap[normalizeSqlExprKey(sp.label)] = i
			if sp.rawExpr != "" {
				exprMap[normalizeSqlExprKey(sp.rawExpr)] = i
			}
			if !sp.hidden {
				visibleCount++
			}
		}

		var havingFn func([]string) bool
		if havingRaw != "" {
			havingFn, err = buildBigWhereFnWithMap(havingRaw, allCols, exprMap)
			if err != nil {
				return nil, err
			}
		}

		var groupCols []int
		if groupByRaw != "" {
			for _, g := range splitSqlCSVTopLevel(groupByRaw) {
				groupCols = append(groupCols, resolveBigCol(g, headers))
			}
		}
		buckets := make(map[string]*sqlAggBucket)
		bucketOrder := make([]string, 0, 64)
		aggTruncated := false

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
			if cap(rowBuf) < int(rowLen) {
				rowBuf = make([]byte, rowLen)
			} else {
				rowBuf = rowBuf[:rowLen]
			}
			if _, rErr := io.ReadFull(reader, rowBuf); rErr != nil && rErr != io.EOF && rErr != io.ErrUnexpectedEOF {
				break
			}
			if r == 0 {
				continue
			}
			vals := decodeSheetRow(rowBuf, sh.isCsv, sh.isTsv)
			vals = applyRowEdits(vals, sh.edits[r])
			scanned++
			if whereFn(vals) {
				gKey := "__ALL__"
				if len(groupCols) > 0 {
					parts := make([]string, len(groupCols))
					for i, ci := range groupCols {
						if ci >= 0 && ci < len(vals) {
							parts[i] = vals[ci]
						}
					}
					gKey = strings.Join(parts, "\x1f")
				}
				bk := buckets[gKey]
				if bk == nil {
					if len(buckets) >= maxSqlGroups {
						aggTruncated = true
						continue
					}
					bk = &sqlAggBucket{
						sample: vals,
						sums:   make([]float64, len(specs)),
						cnts:   make([]int, len(specs)),
						mins:   make([]float64, len(specs)),
						maxs:   make([]float64, len(specs)),
					}
					for i := range specs {
						bk.mins[i] = math.Inf(1)
						bk.maxs[i] = math.Inf(-1)
					}
					buckets[gKey] = bk
					bucketOrder = append(bucketOrder, gKey)
				}
				bk.count++
				for i, sp := range specs {
					if !sp.isAgg {
						continue
					}
					if sp.fn == "COUNT" {
						if sp.colIdx < 0 || (sp.colIdx < len(vals) && vals[sp.colIdx] != "") {
							bk.cnts[i]++
						}
						continue
					}
					if sp.colIdx >= 0 && sp.colIdx < len(vals) {
						if num, ok := parseBigNum(vals[sp.colIdx]); ok {
							bk.sums[i] += num
							bk.cnts[i]++
							if num < bk.mins[i] {
								bk.mins[i] = num
							}
							if num > bk.maxs[i] {
								bk.maxs[i] = num
							}
						}
					}
				}
			}
		}

		if len(bucketOrder) == 0 && len(groupCols) == 0 {
			bk := &sqlAggBucket{sums: make([]float64, len(specs)), cnts: make([]int, len(specs)), mins: make([]float64, len(specs)), maxs: make([]float64, len(specs))}
			buckets["__ALL__"] = bk
			bucketOrder = append(bucketOrder, "__ALL__")
		}

		fullRows := make([][]string, 0, len(bucketOrder))
		for _, k := range bucketOrder {
			bk := buckets[k]
			rOut := make([]string, len(specs))
			for i, sp := range specs {
				if !sp.isAgg {
					if sp.colIdx >= 0 && sp.colIdx < len(bk.sample) {
						rOut[i] = bk.sample[sp.colIdx]
					}
				} else {
					switch sp.fn {
					case "COUNT":
						rOut[i] = strconv.Itoa(bk.cnts[i])
					case "SUM":
						rOut[i] = strconv.FormatFloat(math.Round(bk.sums[i]*10000)/10000, 'f', -1, 64)
					case "AVG":
						if bk.cnts[i] > 0 {
							rOut[i] = strconv.FormatFloat(math.Round((bk.sums[i]/float64(bk.cnts[i]))*10000)/10000, 'f', -1, 64)
						} else {
							rOut[i] = "0"
						}
					case "MIN":
						if bk.cnts[i] > 0 && !math.IsInf(bk.mins[i], 0) && !math.IsNaN(bk.mins[i]) {
							rOut[i] = strconv.FormatFloat(bk.mins[i], 'f', -1, 64)
						} else {
							rOut[i] = "0"
						}
					case "MAX":
						if bk.cnts[i] > 0 && !math.IsInf(bk.maxs[i], 0) && !math.IsNaN(bk.maxs[i]) {
							rOut[i] = strconv.FormatFloat(bk.maxs[i], 'f', -1, 64)
						} else {
							rOut[i] = "0"
						}
					}
				}
			}
			if havingFn != nil && !havingFn(rOut) {
				continue
			}
			fullRows = append(fullRows, rOut)
		}

		sortBigResultRowsWithMap(fullRows, allCols, headers, orderByRaw, exprMap)

		cols := make([]string, 0, visibleCount)
		for _, sp := range specs {
			if !sp.hidden {
				cols = append(cols, sp.label)
			}
		}
		outRows := fullRows
		if visibleCount < len(specs) {
			outRows = make([][]string, len(fullRows))
			for rIdx, fr := range fullRows {
				visRow := make([]string, 0, visibleCount)
				for i, sp := range specs {
					if !sp.hidden {
						visRow = append(visRow, fr[i])
					}
				}
				outRows[rIdx] = visRow
			}
		}

		matched := len(outRows)
		if offset > matched {
			offset = matched
		}
		end := offset + limit
		if end > matched {
			end = matched
		}
		return &bigSqlResp{
			OK: true, Columns: cols, Rows: outRows[offset:end],
			ScannedRows: scanned, MatchedRows: matched, Truncated: aggTruncated || matched > end,
			ElapsedMs: float64(time.Since(t0).Microseconds()) / 1000.0,
		}, nil
	}

	// Projection / Filter mode (bounded memory when no ORDER BY!)
	expanded := make([]sqlSelectItem, 0, len(headers))
	for _, sp := range specs {
		if sp.isStar {
			for i, h := range headers {
				expanded = append(expanded, sqlSelectItem{colIdx: i, label: h})
			}
		} else {
			expanded = append(expanded, sp)
		}
	}
	cols := make([]string, len(expanded))
	for i, sp := range expanded {
		cols[i] = sp.label
	}

	needAllForSort := orderByRaw != ""
	maxCollect := 50000
	if !needAllForSort {
		maxCollect = offset + limit
	}
	seenDistinct := make(map[string]struct{})
	outRows := make([][]string, 0, minInt(limit, 512))
	matched := 0
	truncated := false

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
		if cap(rowBuf) < int(rowLen) {
			rowBuf = make([]byte, rowLen)
		} else {
			rowBuf = rowBuf[:rowLen]
		}
		if _, rErr := io.ReadFull(reader, rowBuf); rErr != nil && rErr != io.EOF && rErr != io.ErrUnexpectedEOF {
			break
		}
		if r == 0 {
			continue
		}
		vals := decodeSheetRow(rowBuf, sh.isCsv, sh.isTsv)
		vals = applyRowEdits(vals, sh.edits[r])
		scanned++
		if whereFn(vals) {
			proj := make([]string, len(expanded))
			for i, sp := range expanded {
				if sp.colIdx >= 0 && sp.colIdx < len(vals) {
					proj[i] = vals[sp.colIdx]
				}
			}
			if isDistinct {
				dk := strings.Join(proj, "\x1f")
				if _, exists := seenDistinct[dk]; exists {
					continue
				}
				seenDistinct[dk] = struct{}{}
			}
			matched++
			if len(outRows) < maxCollect {
				outRows = append(outRows, proj)
			} else if !needAllForSort {
				truncated = true
				break
			} else {
				truncated = true
			}
		}
	}

	if needAllForSort {
		sortBigResultRows(outRows, cols, headers, orderByRaw)
	}
	if offset > len(outRows) {
		offset = len(outRows)
	}
	end := offset + limit
	if end > len(outRows) {
		end = len(outRows)
	}
	if len(outRows) > end {
		truncated = true
	}

	return &bigSqlResp{
		OK: true, Columns: cols, Rows: outRows[offset:end],
		ScannedRows: scanned, MatchedRows: matched, Truncated: truncated,
		ElapsedMs: float64(time.Since(t0).Microseconds()) / 1000.0,
	}, nil
}

func sortBigResultRows(rows [][]string, outCols, headers []string, orderByRaw string) {
	sortBigResultRowsWithMap(rows, outCols, headers, orderByRaw, nil)
}

func sortBigResultRowsWithMap(rows [][]string, outCols, headers []string, orderByRaw string, exprMap map[string]int) {
	if orderByRaw == "" || len(rows) <= 1 {
		return
	}
	type ordSpec struct {
		idx  int
		desc bool
	}
	var orders []ordSpec
	for _, p := range splitSqlCSVTopLevel(orderByRaw) {
		trimmed := strings.TrimSpace(p)
		if trimmed == "" {
			continue
		}
		desc := false
		colTok := trimmed
		upper := strings.ToUpper(trimmed)
		if strings.HasSuffix(upper, " DESC") {
			desc = true
			colTok = strings.TrimSpace(trimmed[:len(trimmed)-5])
		} else if strings.HasSuffix(upper, " ASC") {
			colTok = strings.TrimSpace(trimmed[:len(trimmed)-4])
		}
		idx := resolveBigColWithMap(colTok, outCols, exprMap)
		if idx < 0 {
			idx = resolveBigCol(colTok, headers)
		}
		if idx >= 0 {
			orders = append(orders, ordSpec{idx: idx, desc: desc})
		}
	}
	if len(orders) == 0 {
		return
	}
	sort.SliceStable(rows, func(i, j int) bool {
		for _, o := range orders {
			if o.idx >= len(rows[i]) || o.idx >= len(rows[j]) {
				continue
			}
			av, bv := rows[i][o.idx], rows[j][o.idx]
			an, aok := parseBigNum(av)
			bn, bok := parseBigNum(bv)
			cmp := 0
			if aok && bok {
				if an < bn {
					cmp = -1
				} else if an > bn {
					cmp = 1
				}
			} else {
				cmp = strings.Compare(av, bv)
			}
			if cmp != 0 {
				if o.desc {
					return cmp > 0
				}
				return cmp < 0
			}
		}
		return false
	})
}

func minInt(a, b int) int {
	if a < b {
		return a
	}
	return b
}
