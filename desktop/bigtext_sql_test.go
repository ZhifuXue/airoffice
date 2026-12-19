package main

import (
	"archive/zip"
	"bufio"
	"fmt"
	"os"
	"path/filepath"
	"testing"
	"time"
)

func TestBigTextEngineMillionLinesAndSearch(t *testing.T) {
	tmp := t.TempDir()
	sqlPath := filepath.Join(tmp, "million_lines.sql")

	f, err := os.Create(sqlPath)
	if err != nil {
		t.Fatalf("create sql file: %v", err)
	}
	bw := bufio.NewWriterSize(f, 512*1024)
	const totalLines = 1_000_000
	for i := 1; i <= totalLines; i++ {
		if i == 777_777 {
			_, _ = fmt.Fprintf(bw, "SELECT order_id, region FROM orders WHERE tag = 'NEEDLE_MILLION_SQL' AND id = %d;\n", i)
		} else {
			_, _ = fmt.Fprintf(bw, "INSERT INTO logs VALUES (%d, 'region_%d', %d);\n", i, i%5, i*10)
		}
	}
	_ = bw.Flush()
	_ = f.Close()

	eng := NewBigTextEngine()
	defer eng.CloseAll()

	t0 := time.Now()
	meta, err := eng.OpenFile(sqlPath)
	if err != nil {
		t.Fatalf("BigText OpenFile failed: %v", err)
	}
	idxDur := time.Since(t0)
	if meta.TotalLines != totalLines || meta.Kind != "sql" {
		t.Fatalf("unexpected bigtext meta: %+v", meta)
	}
	t.Logf("1,000,000-line SQL file (%.1f MB) indexed in %v", float64(meta.FileSize)/(1024*1024), idxDur)

	// Random jump to line 999,900
	tJump := time.Now()
	pg, err := eng.ReadPage(meta.SessionID, 999_900, 200, "")
	if err != nil {
		t.Fatalf("ReadPage tail failed: %v", err)
	}
	jumpDur := time.Since(tJump)
	if len(pg.Lines) != 100 || pg.Lines[0].L != 999_900 || pg.Lines[99].L != 999_999 {
		t.Fatalf("unexpected tail page: len=%d first=%+v", len(pg.Lines), pg.Lines[0])
	}
	t.Logf("1M-line random jump to line 999,900 took %v", jumpDur)

	// Streaming search across all 1,000,000 lines
	tSearch := time.Now()
	searchPg, err := eng.ReadPage(meta.SessionID, 0, 50, "NEEDLE_MILLION_SQL")
	if err != nil {
		t.Fatalf("BigText search failed: %v", err)
	}
	if searchPg.MatchedTotal != 1 || len(searchPg.Lines) != 1 || searchPg.Lines[0].L != 777_776 {
		t.Fatalf("unexpected search result: matched=%d lines=%+v", searchPg.MatchedTotal, searchPg.Lines)
	}
	t.Logf("1M-line streaming search took %v", time.Since(tSearch))
}

func TestBigExcelStreamingSQLMillionRows(t *testing.T) {
	tmp := t.TempDir()
	csvPath := filepath.Join(tmp, "million_sales.csv")

	f, err := os.Create(csvPath)
	if err != nil {
		t.Fatalf("create csv: %v", err)
	}
	bw := bufio.NewWriterSize(f, 512*1024)
	_, _ = bw.WriteString("id,region,amount,status\n")
	regions := []string{"华东", "华北", "华南", "西南"}
	const nRows = 1_000_000
	for i := 1; i <= nRows; i++ {
		reg := regions[i%4]
		amt := (i%10 + 1) * 100 // 100..1000
		status := "STD"
		if i%1000 == 0 {
			status = "VIP"
		}
		_, _ = fmt.Fprintf(bw, "%d,%s,%d,%s\n", i, reg, amt, status)
	}
	_ = bw.Flush()
	_ = f.Close()

	eng := NewBigExcelEngine(tmp)
	defer eng.CloseAll()

	meta, err := eng.OpenFile(csvPath)
	if err != nil {
		t.Fatalf("OpenFile failed: %v", err)
	}

	// 1. SHOW TABLES & DESCRIBE
	stResp, err := eng.QuerySQL(meta.SessionID, 0, "SHOW TABLES;")
	if err != nil || len(stResp.Rows) != 1 {
		t.Fatalf("SHOW TABLES failed: err=%v resp=%+v", err, stResp)
	}
	descResp, err := eng.QuerySQL(meta.SessionID, 0, "DESCRIBE sheet;")
	if err != nil || len(descResp.Rows) != 4 {
		t.Fatalf("DESCRIBE failed: err=%v resp=%+v", err, descResp)
	}

	// 2. Streaming GROUP BY aggregation across 1,000,000 rows!
	// For amounts 100..1000, values >= 500 are {500,600,700,800,900,1000} -> 6/10 = 600,000 rows total,
	// evenly split across 4 regions (150,000 rows each), avg = 750, sum per region = 150,000 * 750 = 112,500,000!
	aggResp, err := eng.QuerySQL(
		meta.SessionID,
		0,
		"SELECT region, COUNT(*) AS cnt, SUM(amount) AS total, AVG(amount) AS avg_amt FROM sheet WHERE amount >= 500 GROUP BY region ORDER BY total DESC LIMIT 10;",
	)
	if err != nil {
		t.Fatalf("1M-row GROUP BY SQL failed: %v", err)
	}
	if aggResp.ScannedRows != nRows || len(aggResp.Rows) != 4 {
		t.Fatalf("expected scanned=%d groups=4, got scanned=%d rows=%+v", nRows, aggResp.ScannedRows, aggResp.Rows)
	}
	// Odd i (华北/西南) have amounts {200,400,600,800,1000} -> >=500 is {600,800,1000}: cnt=150,000, sum=120,000,000, avg=800
	// Even i (华东/华南) have amounts {100,300,500,700,900} -> >=500 is {500,700,900}: cnt=150,000, sum=105,000,000, avg=700
	expectedSum := map[string][2]string{
		"华北": {"120000000", "800"},
		"西南": {"120000000", "800"},
		"华东": {"105000000", "700"},
		"华南": {"105000000", "700"},
	}
	for _, r := range aggResp.Rows {
		exp, ok := expectedSum[r[0]]
		if !ok || r[1] != "150000" || r[2] != exp[0] || r[3] != exp[1] {
			t.Fatalf("unexpected group aggregate row across 1M rows: %+v", r)
		}
	}
	t.Logf("1,000,000-row streaming SQL GROUP BY + WHERE + SUM/AVG completed in %.1f ms", aggResp.ElapsedMs)

	// 3. Streaming WHERE + ORDER BY + LIMIT
	vipResp, err := eng.QuerySQL(
		meta.SessionID,
		0,
		"SELECT id, region, amount FROM sheet WHERE status = 'VIP' ORDER BY id DESC LIMIT 5;",
	)
	if err != nil {
		t.Fatalf("VIP filter SQL failed: %v", err)
	}
	if vipResp.MatchedRows != 1000 || len(vipResp.Rows) != 5 || vipResp.Rows[0][0] != "1000000" {
		t.Fatalf("unexpected VIP filter result: matched=%d rows=%+v", vipResp.MatchedRows, vipResp.Rows)
	}
	t.Logf("1,000,000-row streaming SQL WHERE + ORDER BY + LIMIT completed in %.1f ms", vipResp.ElapsedMs)
}

func TestBigExcelStreamingXlsxDateFormats(t *testing.T) {
	tmp := t.TempDir()
	xlsxPath := filepath.Join(tmp, "dates.xlsx")

	zf, err := os.Create(xlsxPath)
	if err != nil {
		t.Fatalf("create xlsx: %v", err)
	}
	zw := zip.NewWriter(zf)
	writeEntry := func(name, content string) {
		w, err := zw.Create(name)
		if err != nil {
			t.Fatalf("zip create %s: %v", name, err)
		}
		if _, err := w.Write([]byte(content)); err != nil {
			t.Fatalf("zip write %s: %v", name, err)
		}
	}
	writeEntry("xl/workbook.xml", `<?xml version="1.0" encoding="UTF-8"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="订单" sheetId="1" r:id="rId1"/></sheets></workbook>`)
	writeEntry("xl/_rels/workbook.xml.rels", `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`)
	writeEntry("xl/styles.xml", `<?xml version="1.0" encoding="UTF-8"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="1"><numFmt numFmtId="164" formatCode="yyyy&quot;年&quot;mm&quot;月&quot;dd&quot;日&quot;"/></numFmts><cellXfs count="4"><xf numFmtId="0"/><xf numFmtId="14"/><xf numFmtId="22"/><xf numFmtId="164"/></cellXfs></styleSheet>`)
	writeEntry("xl/worksheets/sheet1.xml", `<?xml version="1.0" encoding="UTF-8"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>标准日期</t></is></c><c r="B1" t="inlineStr"><is><t>日期时间</t></is></c><c r="C1" t="inlineStr"><is><t>中文日期</t></is></c><c r="D1" t="inlineStr"><is><t>金额</t></is></c></row><row r="2"><c r="A2" s="1"><v>45658</v></c><c r="B2" s="2"><v>45658.5</v></c><c r="C2" s="3"><v>46375</v></c><c r="D2" s="0"><v>1280.5</v></c></row></sheetData></worksheet>`)
	if err := zw.Close(); err != nil {
		t.Fatalf("close zip: %v", err)
	}
	_ = zf.Close()

	eng := NewBigExcelEngine(tmp)
	defer eng.CloseAll()

	meta, err := eng.OpenFile(xlsxPath)
	if err != nil {
		t.Fatalf("OpenFile xlsx failed: %v", err)
	}
	if len(meta.Sheets) != 1 || meta.Sheets[0].Name != "订单" {
		t.Fatalf("unexpected sheet meta: %+v", meta.Sheets)
	}
	pg, err := eng.ReadPage(meta.SessionID, 0, 0, 10, "")
	if err != nil {
		t.Fatalf("ReadPage failed: %v", err)
	}
	if len(pg.Rows) != 2 {
		t.Fatalf("expected 2 rows, got %d", len(pg.Rows))
	}
	row2 := pg.Rows[1].Values
	if len(row2) < 4 || row2[0] != "2025-01-01" || row2[1] != "2025-01-01 12:00:00" || row2[2] != "2026-12-19" || row2[3] != "1280.5" {
		t.Fatalf("unexpected formatted XLSX date row: %+v", row2)
	}
}

