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

func TestBigExcelPreservesStylesMergesFreezeAndMultiline(t *testing.T) {
	tmp := t.TempDir()
	xlsxPath := filepath.Join(tmp, "styled_header_report.xlsx")

	f, err := os.Create(xlsxPath)
	if err != nil {
		t.Fatalf("create xlsx: %v", err)
	}
	zw := zip.NewWriter(f)
	addEntry := func(name, content string) {
		w, werr := zw.Create(name)
		if werr != nil {
			t.Fatalf("zip create %s: %v", name, werr)
		}
		if _, werr = w.Write([]byte(content)); werr != nil {
			t.Fatalf("zip write %s: %v", name, werr)
		}
	}

	addEntry("xl/workbook.xml", `<?xml version="1.0" encoding="UTF-8"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="仓库预测" sheetId="1" r:id="rId1"/></sheets></workbook>`)
	addEntry("xl/_rels/workbook.xml.rels", `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`)
	addEntry("xl/theme/theme1.xml", `<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:themeElements><a:clrScheme name="Office"><a:accent1><a:srgbClr val="4472C4"/></a:accent1></a:clrScheme></a:themeElements></a:theme>`)
	addEntry("xl/styles.xml", `<?xml version="1.0" encoding="UTF-8"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
		<fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts>
		<fills count="4">
			<fill><patternFill patternType="none"/></fill>
			<fill><patternFill patternType="gray125"/></fill>
			<fill><patternFill patternType="solid"><fgColor rgb="FFD9D2E9"/><bgColor indexed="64"/></patternFill></fill>
			<fill><patternFill patternType="solid"><fgColor rgb="FFE2EFDA"/><bgColor indexed="64"/></patternFill></fill>
		</fills>
		<borders count="2"><border><left/><right/><top/><bottom/></border><border><left style="thin"/><right style="thin"/><top style="thin"/><bottom style="thin"/></border></borders>
		<cellXfs count="3">
			<xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
			<xf numFmtId="0" fontId="1" fillId="3" borderId="1" applyFont="1" applyFill="1" applyBorder="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
			<xf numFmtId="0" fontId="1" fillId="2" borderId="1" applyFont="1" applyFill="1" applyBorder="1"/>
		</cellXfs>
	</styleSheet>`)
	addEntry("xl/sharedStrings.xml", `<?xml version="1.0" encoding="UTF-8"?><sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="4" uniqueCount="4">
		<si><t>Warehouse</t></si>
		<si><t>Month Value</t></si>
		<si><t>W49&#10;12/01-12/06</t></si>
		<si><t>CN-SH</t></si>
	</sst>`)
	addEntry("xl/worksheets/sheet1.xml", `<?xml version="1.0" encoding="UTF-8"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
		<sheetViews><sheetView tabSelected="1" workbookViewId="0"><pane xSplit="1" ySplit="2" state="frozen"/></sheetView></sheetViews>
		<sheetFormatPr defaultColWidth="12" defaultRowHeight="15"/>
		<cols><col min="1" max="2" width="18" customWidth="1"/><col min="7" max="9" width="14" customWidth="1"/><col min="8" max="9" width="10" hidden="1"/></cols>
		<sheetData>
			<row r="1" ht="24" customHeight="1">
				<c r="A1" s="1" t="s"><v>0</v></c>
				<c r="G1" s="1" t="s"><v>1</v></c>
				<c r="I1" s="1"/>
				<c r="J1" s="2"/>
				<c r="N1" s="2"/>
			</row>
			<row r="2" ht="32" customHeight="1">
				<c r="A2" s="1"/>
				<c r="G2" s="1" t="s"><v>2</v></c>
			</row>
			<row r="3" hidden="1">
				<c r="A3" t="s"><v>3</v></c>
				<c r="G3"><v>128</v></c>
			</row>
		</sheetData>
		<mergeCells count="3">
			<mergeCell ref="A1:A2"/>
			<mergeCell ref="G1:I1"/>
			<mergeCell ref="J1:N1"/>
		</mergeCells>
	</worksheet>`)
	if err := zw.Close(); err != nil {
		t.Fatalf("close zip: %v", err)
	}
	_ = f.Close()

	engine := NewBigExcelEngine(tmp)
	defer engine.CloseAll()

	meta, err := engine.OpenFile(xlsxPath)
	if err != nil {
		t.Fatalf("OpenFile styled xlsx failed: %v", err)
	}
	if !strings.Contains(meta.StylesXML, "FFD9D2E9") {
		t.Fatalf("expected StylesXML to be preserved, got len=%d", len(meta.StylesXML))
	}
	if !strings.Contains(meta.ThemeXML, "4472C4") {
		t.Fatalf("expected ThemeXML to be preserved, got len=%d", len(meta.ThemeXML))
	}
	if len(meta.Sheets) != 1 {
		t.Fatalf("expected 1 sheet, got %d", len(meta.Sheets))
	}
	sh := meta.Sheets[0]
	if len(sh.Merges) != 3 || sh.Merges[0] != (bigMergeRange{R1: 0, C1: 0, R2: 1, C2: 0}) || sh.Merges[2] != (bigMergeRange{R1: 0, C1: 9, R2: 0, C2: 13}) {
		t.Fatalf("unexpected merges: %+v", sh.Merges)
	}
	if sh.ColWidths[0] <= 0 || sh.ColWidths[6] <= 0 {
		t.Fatalf("expected colWidths preserved, got %+v", sh.ColWidths)
	}
	if sh.RowHeights[0] <= 0 || sh.RowHeights[1] <= 0 {
		t.Fatalf("expected rowHeights preserved, got %+v", sh.RowHeights)
	}
	if !sh.HiddenCols[7] || !sh.HiddenCols[8] || sh.HiddenCols[6] {
		t.Fatalf("expected HiddenCols {7:true, 8:true}, got %+v", sh.HiddenCols)
	}
	if !sh.HiddenRows[2] || sh.HiddenRows[0] {
		t.Fatalf("expected HiddenRows {2:true}, got %+v", sh.HiddenRows)
	}
	if sh.DefaultColWidthPx <= 0 || sh.DefaultRowHeightPx <= 0 {
		t.Fatalf("expected sheetFormatPr defaults, got w=%d h=%d", sh.DefaultColWidthPx, sh.DefaultRowHeightPx)
	}
	if sh.Freeze == nil || sh.Freeze.Rows != 2 || sh.Freeze.Cols != 1 {
		t.Fatalf("expected freeze {Rows:2, Cols:1}, got %+v", sh.Freeze)
	}

	page, err := engine.ReadPage(meta.SessionID, 0, 0, 10, "")
	if err != nil {
		t.Fatalf("ReadPage failed: %v", err)
	}
	if len(page.Rows) != 3 {
		t.Fatalf("expected 3 rows, got %d", len(page.Rows))
	}
	// Row 1 (idx 0): styled empty cell J1 (col 9) must keep style index 2!
	if len(page.Rows[0].Styles) <= 9 || page.Rows[0].Styles[0] != 1 || page.Rows[0].Styles[9] != 2 {
		t.Fatalf("expected row 0 styles[0]=1 and styles[9]=2, got %+v", page.Rows[0].Styles)
	}
	// Row 2 (idx 1): multiline header cell G2 (col 6) must preserve embedded newline!
	if len(page.Rows[1].Values) <= 6 || page.Rows[1].Values[6] != "W49\n12/01-12/06" {
		t.Fatalf("expected multiline W49\\n12/01-12/06, got %q", page.Rows[1].Values)
	}
	if len(page.Rows[1].Styles) == 0 || page.Rows[1].Styles[0] != 1 {
		t.Fatalf("expected row 1 style[0]=1 for merged A2 bottom border, got %+v", page.Rows[1].Styles)
	}
}

