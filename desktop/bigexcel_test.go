package main

import (
	"archive/zip"
	"bufio"
	"fmt"
	"os"
	"path/filepath"
	"strings"
	"testing"
	"time"
)

func buildTestXlsxFile(t *testing.T, path string, rows int) {
	t.Helper()
	f, err := os.Create(path)
	if err != nil {
		t.Fatalf("create xlsx: %v", err)
	}
	defer f.Close()

	zw := zip.NewWriter(f)
	writeEntry := func(name, body string) {
		w, err := zw.Create(name)
		if err != nil {
			t.Fatalf("zip create %s: %v", name, err)
		}
		if _, err := w.Write([]byte(body)); err != nil {
			t.Fatalf("zip write %s: %v", name, err)
		}
	}

	writeEntry("[Content_Types].xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>`)

	writeEntry("xl/workbook.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="主明细表" sheetId="1" r:id="rId1"/>
    <sheet name="汇总页" sheetId="2" r:id="rId2"/>
  </sheets>
</workbook>`)

	writeEntry("xl/_rels/workbook.xml.rels", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
</Relationships>`)

	writeEntry("xl/sharedStrings.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="4" uniqueCount="4">
  <si><t>订单号</t></si>
  <si><t>SKU编码</t></si>
  <si><t>金额</t></si>
  <si><t>华东仓</t><rPh sb="0" eb="2"><t>huadong</t></rPh></si>
</sst>`)

	// Stream-write giant sheet1.xml
	w1, err := zw.Create("xl/worksheets/sheet1.xml")
	if err != nil {
		t.Fatalf("create sheet1: %v", err)
	}
	bw := bufio.NewWriterSize(w1, 256*1024)
	_, _ = bw.WriteString(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>`)
	_, _ = bw.WriteString(`<row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c><c r="C1" t="s"><v>2</v></c><c r="D1" t="s"><v>3</v></c></row>`)
	for i := 1; i <= rows; i++ {
		_, _ = fmt.Fprintf(bw, `<row r="%d"><c r="A%d" t="inlineStr"><is><t>ORD-%07d</t></is></c><c r="B%d" t="inlineStr"><is><t>123E%02d</t></is></c><c r="C%d"><v>%d</v></c><c r="D%d" t="s"><v>3</v></c></row>`,
			i+1, i+1, i, i+1, i%99, i+1, i*10, i+1)
	}
	_, _ = bw.WriteString(`</sheetData></worksheet>`)
	if err := bw.Flush(); err != nil {
		t.Fatalf("flush sheet1: %v", err)
	}

	writeEntry("xl/worksheets/sheet2.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>
  <row r="1"><c r="A1" t="inlineStr"><is><t>总计行</t></is></c><c r="B1"><v>100000</v></c></row>
</sheetData></worksheet>`)

	if err := zw.Close(); err != nil {
		t.Fatalf("close xlsx zip: %v", err)
	}
}

func TestBigExcelEngineMillionRowCSVAndLargeXLSX(t *testing.T) {
	tmp := t.TempDir()
	engine := NewBigExcelEngine(filepath.Join(tmp, "appdata"))
	defer engine.CloseAll()

	// 1. Generate a 1,000,000-row CSV (~36 MB) and verify streaming indexing + random page + search + edit + export!
	csvPath := filepath.Join(tmp, "million_rows.csv")
	cf, err := os.Create(csvPath)
	if err != nil {
		t.Fatalf("create csv: %v", err)
	}
	bw := bufio.NewWriterSize(cf, 512*1024)
	_, _ = bw.Write([]byte{0xEF, 0xBB, 0xBF})
	_, _ = bw.WriteString("ID,SKU,Amount,Note\r\n")
	for i := 1; i <= 1_000_000; i++ {
		if i == 888_888 {
			_, _ = fmt.Fprintf(bw, "%d,123E45,%d,NEEDLE_TARGET_ROW\r\n", i, i*2)
		} else {
			_, _ = fmt.Fprintf(bw, "%d,SKU%06d,%d,ok\r\n", i, i, i*2)
		}
	}
	_ = bw.Flush()
	_ = cf.Close()

	t0 := time.Now()
	csvMeta, err := engine.OpenFile(csvPath)
	if err != nil {
		t.Fatalf("OpenFile million CSV failed: %v", err)
	}
	csvOpenDur := time.Since(t0)
	if len(csvMeta.Sheets) != 1 || csvMeta.Sheets[0].TotalRows != 1_000_001 {
		t.Fatalf("expected 1,000,001 rows, got %+v", csvMeta.Sheets)
	}
	t.Logf("1,000,000-row CSV indexed in %v", csvOpenDur)

	// Random page jump to row 999,900
	tJump := time.Now()
	page, err := engine.ReadPage(csvMeta.SessionID, 0, 999_900, 200, "")
	if err != nil {
		t.Fatalf("ReadPage row 999,900 failed: %v", err)
	}
	if len(page.Rows) != 101 || page.Rows[0].R != 999_900 || page.Rows[0].Values[0] != "999900" {
		t.Fatalf("unexpected row 999,900 data: len=%d first=%+v", len(page.Rows), page.Rows[0])
	}
	if last := page.Rows[len(page.Rows)-1]; last.R != 1_000_000 || last.Values[0] != "1000000" {
		t.Fatalf("unexpected last row: %+v", last)
	}
	t.Logf("1M-row random jump to row 999,900 took %v", time.Since(tJump))

	// Search across all 1,000,000 rows for row 888,888
	searchResp, err := engine.ReadPage(csvMeta.SessionID, 0, 0, 50, "needle_target_row")
	if err != nil {
		t.Fatalf("ReadPage search failed: %v", err)
	}
	if searchResp.MatchedTotal != 2 || len(searchResp.Rows) != 2 || searchResp.Rows[1].R != 888_888 {
		t.Fatalf("expected header + row 888888, got matched=%d rows=%+v", searchResp.MatchedTotal, searchResp.Rows)
	}

	// Cell edit overlay + verification
	if err := engine.SetCellEdit(csvMeta.SessionID, 0, 999_900, 3, "EDITED_MILLION_CELL"); err != nil {
		t.Fatalf("SetCellEdit failed: %v", err)
	}
	pageAfterEdit, err := engine.ReadPage(csvMeta.SessionID, 0, 999_900, 10, "")
	if err != nil || pageAfterEdit.Rows[0].Values[3] != "EDITED_MILLION_CELL" {
		t.Fatalf("edit overlay not applied: err=%v row=%+v", err, pageAfterEdit.Rows[0])
	}

	// 2. Generate a 100,000-row 2-sheet XLSX and verify streaming indexing + shared strings (with rPh stripped!) + export!
	xlsxPath := filepath.Join(tmp, "large_100k.xlsx")
	buildTestXlsxFile(t, xlsxPath, 100_000)

	tX := time.Now()
	xlsxMeta, err := engine.OpenFile(xlsxPath)
	if err != nil {
		t.Fatalf("OpenFile 100k XLSX failed: %v", err)
	}
	t.Logf("100,000-row 2-sheet XLSX indexed in %v", time.Since(tX))

	if len(xlsxMeta.Sheets) != 2 {
		t.Fatalf("expected 2 sheets, got %d", len(xlsxMeta.Sheets))
	}
	if xlsxMeta.Sheets[0].Name != "主明细表" || xlsxMeta.Sheets[0].TotalRows != 100_001 {
		t.Fatalf("unexpected sheet0 meta: %+v", xlsxMeta.Sheets[0])
	}
	if xlsxMeta.Sheets[1].Name != "汇总页" || xlsxMeta.Sheets[1].TotalRows != 1 {
		t.Fatalf("unexpected sheet1 meta: %+v", xlsxMeta.Sheets[1])
	}

	xPage, err := engine.ReadPage(xlsxMeta.SessionID, 0, 99_950, 100, "")
	if err != nil {
		t.Fatalf("ReadPage XLSX row 99,950 failed: %v", err)
	}
	if len(xPage.Rows) != 51 || xPage.Rows[0].Values[0] != "ORD-0099950" || xPage.Rows[0].Values[3] != "华东仓" {
		t.Fatalf("unexpected XLSX row 99,950 (check rPh stripping!): %+v", xPage.Rows[0])
	}

	// Export edited XLSX sheet to CSV on disk
	exportOut := filepath.Join(tmp, "exported.csv")
	if err := engine.SetCellEdit(xlsxMeta.SessionID, 0, 1, 0, "ORD-CUSTOM-1"); err != nil {
		t.Fatalf("SetCellEdit xlsx failed: %v", err)
	}
	expRows, err := engine.ExportCSVToFile(xlsxMeta.SessionID, 0, exportOut)
	if err != nil || expRows != 100_001 {
		t.Fatalf("ExportCSVToFile failed: rows=%d err=%v", expRows, err)
	}
	expHeadBytes, _ := os.ReadFile(exportOut)
	if !strings.Contains(string(expHeadBytes[:512]), "ORD-CUSTOM-1") {
		t.Fatalf("exported CSV missing edited cell value")
	}

	// Verify CloseAll cleans up 100% of temporary pack cache files!
	engine.CloseAll()
	if _, statErr := os.Stat(engine.cacheDir); !os.IsNotExist(statErr) {
		t.Fatalf("expected cacheDir %s to be completely removed on CloseAll", engine.cacheDir)
	}
}
