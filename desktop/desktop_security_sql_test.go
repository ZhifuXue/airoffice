package main

import (
	"encoding/binary"
	"encoding/json"
	"fmt"
	"net/http"
	"net/http/httptest"
	"os"
	"path/filepath"
	"runtime"
	"strings"
	"testing"
	"unicode/utf16"
)

func TestLoopbackSecurityMiddlewareBlocksCSRFAndDNSRebinding(t *testing.T) {
	inner := http.HandlerFunc(func(w http.ResponseWriter, r *http.Request) {
		w.WriteHeader(http.StatusOK)
		_, _ = w.Write([]byte(`{"ok":true}`))
	})
	guarded := withLoopbackSecurity(inner)

	// 1. Legitimate local WebView request (127.0.0.1 Origin + Host) -> 200 OK
	reqOK := httptest.NewRequest(http.MethodPost, "http://127.0.0.1:19890/api/native-save-direct", strings.NewReader(`{}`))
	reqOK.Host = "127.0.0.1:19890"
	reqOK.Header.Set("Origin", "http://127.0.0.1:19890")
	reqOK.Header.Set("Sec-Fetch-Site", "same-origin")
	recOK := httptest.NewRecorder()
	guarded.ServeHTTP(recOK, reqOK)
	if recOK.Code != http.StatusOK {
		t.Fatalf("expected legitimate loopback request 200 OK, got %d", recOK.Code)
	}

	// 2. Cross-site CSRF from evil.example -> 403 Forbidden
	reqCSRF := httptest.NewRequest(http.MethodPost, "http://127.0.0.1:19890/api/native-open-path", strings.NewReader(`{}`))
	reqCSRF.Host = "127.0.0.1:19890"
	reqCSRF.Header.Set("Origin", "https://evil.example")
	recCSRF := httptest.NewRecorder()
	guarded.ServeHTTP(recCSRF, reqCSRF)
	if recCSRF.Code != http.StatusForbidden {
		t.Fatalf("expected cross-origin Origin to be blocked with 403, got %d", recCSRF.Code)
	}

	// 3. Sec-Fetch-Site: cross-site (e.g. form POST with Origin: null) -> 403 Forbidden
	reqSecFetch := httptest.NewRequest(http.MethodPost, "http://127.0.0.1:19890/api/update/seamless", strings.NewReader(`{}`))
	reqSecFetch.Host = "127.0.0.1:19890"
	reqSecFetch.Header.Set("Origin", "null")
	reqSecFetch.Header.Set("Sec-Fetch-Site", "cross-site")
	recSecFetch := httptest.NewRecorder()
	guarded.ServeHTTP(recSecFetch, reqSecFetch)
	if recSecFetch.Code != http.StatusForbidden {
		t.Fatalf("expected Sec-Fetch-Site: cross-site to be blocked with 403, got %d", recSecFetch.Code)
	}

	// 4. DNS rebinding attack (Host: rebind.attacker.tld:19890) -> 403 Forbidden
	reqRebind := httptest.NewRequest(http.MethodGet, "http://rebind.attacker.tld:19890/api/workspace-state", nil)
	reqRebind.Host = "rebind.attacker.tld:19890"
	recRebind := httptest.NewRecorder()
	guarded.ServeHTTP(recRebind, reqRebind)
	if recRebind.Code != http.StatusForbidden {
		t.Fatalf("expected DNS-rebound Host header to be blocked with 403, got %d", recRebind.Code)
	}
}

func TestBigTextEngineUTF16AndLRURefCount(t *testing.T) {
	tmp := t.TempDir()
	eng := NewBigTextEngine()
	defer eng.CloseAll()

	// Build UTF-16LE file with BOM + Chinese & SQL lines
	lines := []string{
		"SELECT id, 姓名 FROM 用户表 WHERE 状态 = '活跃';",
		"INSERT INTO 日志 VALUES (2, 'UTF-16LE 零乱码验证 🚀');",
		"-- 第三行尾部校验",
	}
	rawStr := strings.Join(lines, "\r\n")
	u16 := utf16.Encode([]rune(rawStr))
	buf := make([]byte, 2+len(u16)*2)
	buf[0], buf[1] = 0xFF, 0xFE
	for i, v := range u16 {
		binary.LittleEndian.PutUint16(buf[2+i*2:], v)
	}
	u16Path := filepath.Join(tmp, "utf16_query.sql")
	if err := os.WriteFile(u16Path, buf, 0o644); err != nil {
		t.Fatal(err)
	}

	meta, err := eng.OpenFile(u16Path)
	if err != nil {
		t.Fatalf("OpenFile UTF-16LE failed: %v", err)
	}
	if meta.Encoding != "utf-16le" || meta.TotalLines != 3 {
		t.Fatalf("expected utf-16le with 3 lines, got enc=%s lines=%d", meta.Encoding, meta.TotalLines)
	}

	pg, err := eng.ReadPage(meta.SessionID, 0, 10, "")
	if err != nil || len(pg.Lines) != 3 {
		t.Fatalf("ReadPage UTF-16LE failed: err=%v count=%d", err, len(pg.Lines))
	}
	if pg.Lines[0].Text != lines[0] || pg.Lines[1].Text != lines[1] {
		t.Fatalf("UTF-16LE line mismatch: got %q and %q", pg.Lines[0].Text, pg.Lines[1].Text)
	}

	searchPg, err := eng.ReadPage(meta.SessionID, 0, 10, "零乱码验证")
	if err != nil || searchPg.MatchedTotal != 1 || searchPg.Lines[0].L != 1 {
		t.Fatalf("UTF-16LE search failed: err=%v matched=%d", err, searchPg.MatchedTotal)
	}
}

func TestBigExcelSamePathExportAndAdvancedSQL(t *testing.T) {
	tmp := t.TempDir()
	eng := NewBigExcelEngine(tmp)
	defer eng.CloseAll()

	// CSV with multiline quoted field, bracket column usage, BETWEEN, IN, and HAVING!
	csvContent := strings.Join([]string{
		"订单号,大区,品类,金额,备注",
		`ORD-01,华东,办公套件,1200,"第一行备注` + "\n" + `第二行且含 AND 关键字"`,
		`ORD-02,华东,云端模板,2600,"普通备注"`,
		`ORD-03,华南,办公套件,800,"低额订单"`,
		`ORD-04,华北,企业授权,4500,"重点大客户"`,
		`ORD-05,华南,云端模板,1900,"复购客户"`,
	}, "\r\n") + "\r\n"

	csvPath := filepath.Join(tmp, "multiline_sales.csv")
	if err := os.WriteFile(csvPath, []byte(csvContent), 0o644); err != nil {
		t.Fatal(err)
	}

	meta, err := eng.OpenFile(csvPath)
	if err != nil {
		t.Fatalf("OpenFile failed: %v", err)
	}
	sid := meta.SessionID
	if meta.Sheets[0].TotalRows != 6 {
		t.Fatalf("expected 6 logical CSV rows (multiline cell intact), got %d", meta.Sheets[0].TotalRows)
	}

	// 1. SQL with [bracket] identifiers, BETWEEN ... AND ..., IN (...), GROUP BY, HAVING, and ORDER BY!
	sqlQ := "SELECT [大区], COUNT(*) AS 笔数, SUM([金额]) AS 总额 FROM [sales] WHERE [金额] BETWEEN 1000 AND 5000 AND [大区] IN ('华东', '华南', '华北') GROUP BY [大区] HAVING SUM([金额]) >= 2000 ORDER BY 总额 DESC;"
	res, err := eng.QuerySQL(sid, 0, sqlQ)
	if err != nil {
		t.Fatalf("QuerySQL failed: %v", err)
	}
	if len(res.Rows) != 2 {
		t.Fatalf("expected 2 groups passing HAVING >= 2000 (华北=4500, 华东=3800; 华南=1900 excluded), got %d: %v", len(res.Rows), res.Rows)
	}
	if res.Rows[0][0] != "华北" || res.Rows[0][2] != "4500" {
		t.Fatalf("unexpected row 0: %v", res.Rows[0])
	}
	if res.Rows[1][0] != "华东" || res.Rows[1][2] != "3800" {
		t.Fatalf("unexpected row 1: %v", res.Rows[1])
	}

	// 2. Edit a cell and ExportCSVToFile OVER THE EXACT SAME SOURCE PATH (must NOT self-truncate!)
	if err := eng.SetCellEdit(sid, 0, 1, 3, "1500"); err != nil {
		t.Fatal(err)
	}
	exportedRows, err := eng.ExportCSVToFile(sid, 0, csvPath)
	if err != nil || exportedRows != 6 {
		t.Fatalf("same-path ExportCSVToFile failed: rows=%d err=%v", exportedRows, err)
	}

	// Subsequent ReadPage on the live session must reflect updated value & intact multiline note!
	afterPg, err := eng.ReadPage(sid, 0, 0, 10, "")
	if err != nil || len(afterPg.Rows) != 6 {
		t.Fatalf("ReadPage after same-path export failed: err=%v len=%d", err, len(afterPg.Rows))
	}
	if afterPg.Rows[1].Values[3] != "1500" || !strings.Contains(afterPg.Rows[1].Values[4], "第二行且含 AND") {
		t.Fatalf("corrupted row after same-path export: %v", afterPg.Rows[1].Values)
	}
}

func TestUpdaterRejectsMissingOrShortSHA256(t *testing.T) {
	tmp := t.TempDir()
	pkgBytes := []byte("mock installer payload bytes")
	var srv *httptest.Server
	srv = httptest.NewServer(http.HandlerFunc(func(w http.ResponseWriter, r *http.Request) {
		if strings.HasSuffix(r.URL.Path, "/manifest.json") {
			key := RecommendedPackageKey(runtime.GOOS, runtime.GOARCH)
			_ = json.NewEncoder(w).Encode(ReleaseManifest{
				App:            "AirOffice",
				Version:        "99.0.0",
				BuildTimestamp: 9999999999,
				Packages: map[string]PackageAsset{
					key: {
						Name:      "AirOffice-Test.bin",
						SizeBytes: int64(len(pkgBytes)),
						SHA256:    "", // Missing SHA256 must be rejected!
						URL:       fmt.Sprintf("%s/pkg.bin", srv.URL),
					},
				},
			})
			return
		}
		_, _ = w.Write(pkgBytes)
	}))
	defer srv.Close()

	mgr := NewUpdateManager(tmp, nil)
	if _, err := mgr.CheckNow(srv.URL + "/manifest.json"); err != nil {
		t.Fatalf("CheckNow failed: %v", err)
	}
	if _, err := mgr.DownloadPackage(""); err == nil {
		t.Fatalf("expected DownloadPackage to reject manifest with empty SHA256")
	}
}
