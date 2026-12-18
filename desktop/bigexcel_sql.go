package main

import (
	"bufio"
	"fmt"
	"math"
	"os"
	"regexp"
	"sort"
	"strconv"
	"strings"
	"time"
)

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
	isStar bool
	isAgg  bool
	fn     string // COUNT, SUM, AVG, MIN, MAX
	colIdx int
	label  string
}

var (
	reSqlSelect = regexp.MustCompile(`(?is)^SELECT\s+(DISTINCT\s+)?(.+?)(?:\s+FROM\s+[` + "`" + `"\w\p{Han}.-]+)?(?:\s+WHERE\s+(.+?))?(?:\s+GROUP\s+BY\s+(.+?))?(?:\s+ORDER\s+BY\s+(.+?))?(?:\s+LIMIT\s+(\d+)(?:\s*(?:OFFSET|,)\s*(\d+))?)?$`)
	reSqlAgg    = regexp.MustCompile(`(?i)^(COUNT|SUM|AVG|MIN|MAX)\s*\(\s*(.+?)\s*\)$`)
	reSqlAlias  = regexp.MustCompile(`(?is)^(.+?)\s+AS\s+([` + "`" + `"\w\p{Han}-]+)$`)
	reSqlCmp    = regexp.MustCompile(`(?is)^(.+?)\s*(>=|<=|<>|!=|=|>|<)\s*(.+)$`)
	reSqlLike   = regexp.MustCompile(`(?is)^(.+?)\s+(NOT\s+)?I?LIKE\s+(.+)$`)
	reSqlNull   = regexp.MustCompile(`(?is)^(.+?)\s+IS\s+(NOT\s+)?NULL$`)
)

func unquoteSqlIdent(s string) string {
	s = strings.TrimSpace(s)
	if len(s) >= 2 && ((s[0] == '`' && s[len(s)-1] == '`') || (s[0] == '"' && s[len(s)-1] == '"') || (s[0] == '\'' && s[len(s)-1] == '\'')) {
		return s[1 : len(s)-1]
	}
	return s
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

func buildBigWhereFn(whereStr string, headers []string) (func([]string) bool, error) {
	src := strings.TrimSpace(whereStr)
	if src == "" {
		return func([]string) bool { return true }, nil
	}
	// Split OR clauses at top level
	orRe := regexp.MustCompile(`(?i)\s+OR\s+`)
	andRe := regexp.MustCompile(`(?i)\s+AND\s+`)
	orParts := orRe.Split(src, -1)
	if len(orParts) > 1 {
		var fns []func([]string) bool
		for _, p := range orParts {
			fn, err := buildBigWhereFn(p, headers)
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
	andParts := andRe.Split(src, -1)
	if len(andParts) > 1 {
		var fns []func([]string) bool
		for _, p := range andParts {
			fn, err := buildBigWhereFn(p, headers)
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

	e := strings.Trim(src, "() ")
	if m := reSqlNull.FindStringSubmatch(e); m != nil {
		col := resolveBigCol(m[1], headers)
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
	if m := reSqlLike.FindStringSubmatch(e); m != nil {
		col := resolveBigCol(m[1], headers)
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
		col := resolveBigCol(m[1], headers)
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
	return nil, fmt.Errorf("无法解析 WHERE 条件: %s", e)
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
	sh := sess.sheets[sheetIdx]
	e.mu.RUnlock()

	headers := sh.header
	if len(headers) == 0 {
		headers = make([]string, sh.totalCols)
		for i := range headers {
			headers[i] = fmt.Sprintf("列%d", i+1)
		}
	}

	// DESCRIBE / SHOW TABLES fast-path
	lowClean := strings.ToLower(clean)
	if strings.HasPrefix(lowClean, "show tables") {
		rows := make([][]string, len(sess.sheets))
		for i, s := range sess.sheets {
			rows[i] = []string{strconv.Itoa(i + 1), s.name, strconv.Itoa(len(s.offsets))}
		}
		return &bigSqlResp{
			OK: true, Columns: []string{"序号", "工作表名", "总行数"}, Rows: rows,
			ScannedRows: len(rows), MatchedRows: len(rows), ElapsedMs: float64(time.Since(t0).Microseconds()) / 1000.0,
		}, nil
	}
	if strings.HasPrefix(lowClean, "describe") || strings.HasPrefix(lowClean, "desc ") || lowClean == "desc" {
		rows := make([][]string, len(headers))
		for i, h := range headers {
			rows[i] = []string{strconv.Itoa(i + 1), h, "TEXT/NUM"}
		}
		return &bigSqlResp{
			OK: true, Columns: []string{"列号", "字段名", "类型"}, Rows: rows,
			ScannedRows: len(sh.offsets), MatchedRows: len(rows), ElapsedMs: float64(time.Since(t0).Microseconds()) / 1000.0,
		}, nil
	}

	m := reSqlSelect.FindStringSubmatch(clean)
	if m == nil {
		return nil, fmt.Errorf("仅支持 SELECT / WHERE / GROUP BY / ORDER BY / LIMIT / DESCRIBE / SHOW TABLES 查询")
	}
	isDistinct := strings.TrimSpace(m[1]) != ""
	selectRaw := strings.TrimSpace(m[2])
	whereRaw := strings.TrimSpace(m[3])
	groupByRaw := strings.TrimSpace(m[4])
	orderByRaw := strings.TrimSpace(m[5])
	limit := 500
	if m[6] != "" {
		if v, err := strconv.Atoi(m[6]); err == nil && v > 0 {
			limit = v
			if limit > 5000 {
				limit = 5000
			}
		}
	}
	offset := 0
	if m[7] != "" {
		if v, err := strconv.Atoi(m[7]); err == nil && v >= 0 {
			offset = v
		}
	}

	whereFn, err := buildBigWhereFn(whereRaw, headers)
	if err != nil {
		return nil, err
	}

	// Parse select items
	rawItems := strings.Split(selectRaw, ",")
	specs := make([]sqlSelectItem, 0, len(rawItems))
	hasAgg := groupByRaw != ""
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
			specs = append(specs, sqlSelectItem{isAgg: true, fn: fn, colIdx: ci, label: lbl})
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
			specs = append(specs, sqlSelectItem{colIdx: ci, label: lbl})
		}
	}

	f, err := os.Open(sh.packPath)
	if err != nil {
		return nil, err
	}
	defer f.Close()

	e.mu.RLock()
	defer e.mu.RUnlock()

	reader := bufio.NewReaderSize(f, 512*1024)
	if len(sh.offsets) > 0 && sh.offsets[0] > 0 {
		_, _ = reader.Discard(int(sh.offsets[0]))
	}
	rowIdx := 0
	scanned := 0

	// Aggregation mode
	if hasAgg {
		var groupCols []int
		if groupByRaw != "" {
			for _, g := range strings.Split(groupByRaw, ",") {
				groupCols = append(groupCols, resolveBigCol(g, headers))
			}
		}
		buckets := make(map[string]*sqlAggBucket)
		bucketOrder := make([]string, 0, 64)

		for {
			line, rErr := reader.ReadBytes('\n')
			if len(line) > 0 {
				if rowIdx == 0 {
					rowIdx++
					continue
				}
				vals := decodeSheetRow(line, sh.isCsv, sh.isTsv)
				vals = applyRowEdits(vals, sh.edits[rowIdx])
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
				rowIdx++
			}
			if rErr != nil {
				break
			}
		}

		if len(bucketOrder) == 0 && len(groupCols) == 0 {
			bk := &sqlAggBucket{sums: make([]float64, len(specs)), cnts: make([]int, len(specs)), mins: make([]float64, len(specs)), maxs: make([]float64, len(specs))}
			buckets["__ALL__"] = bk
			bucketOrder = append(bucketOrder, "__ALL__")
		}

		cols := make([]string, len(specs))
		for i, sp := range specs {
			cols[i] = sp.label
		}
		outRows := make([][]string, 0, len(bucketOrder))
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
						if bk.cnts[i] > 0 {
							rOut[i] = strconv.FormatFloat(bk.mins[i], 'f', -1, 64)
						} else {
							rOut[i] = "0"
						}
					case "MAX":
						if bk.cnts[i] > 0 {
							rOut[i] = strconv.FormatFloat(bk.maxs[i], 'f', -1, 64)
						} else {
							rOut[i] = "0"
						}
					}
				}
			}
			outRows = append(outRows, rOut)
		}

		sortBigResultRows(outRows, cols, headers, orderByRaw)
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
			ScannedRows: scanned, MatchedRows: matched, Truncated: matched > end,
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

	for {
		line, rErr := reader.ReadBytes('\n')
		if len(line) > 0 {
			if rowIdx == 0 {
				rowIdx++
				continue
			}
			vals := decodeSheetRow(line, sh.isCsv, sh.isTsv)
			vals = applyRowEdits(vals, sh.edits[rowIdx])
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
						rowIdx++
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
			rowIdx++
		}
		if rErr != nil {
			break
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
	if orderByRaw == "" || len(rows) <= 1 {
		return
	}
	type ordSpec struct {
		idx  int
		desc bool
	}
	var orders []ordSpec
	for _, p := range strings.Split(orderByRaw, ",") {
		flds := strings.Fields(strings.TrimSpace(p))
		if len(flds) == 0 {
			continue
		}
		desc := len(flds) > 1 && strings.EqualFold(flds[len(flds)-1], "DESC")
		colTok := flds[0]
		idx := resolveBigCol(colTok, outCols)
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
