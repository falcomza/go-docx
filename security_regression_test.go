package godocx

import (
	"archive/zip"
	"bytes"
	"encoding/xml"
	"io"
	"os"
	"path/filepath"
	"strings"
	"testing"
)

// newDocWithBody returns a blank document whose body starts with bodyXML.
func newDocWithBody(t *testing.T, bodyXML string) *Updater {
	t.Helper()
	u, err := NewBlank()
	if err != nil {
		t.Fatal(err)
	}
	t.Cleanup(func() { u.Cleanup() })
	doc := strings.Replace(readPart(t, u, "word/document.xml"), "<w:body>", "<w:body>"+bodyXML, 1)
	if err := os.WriteFile(filepath.Join(u.tempDir, "word", "document.xml"), []byte(doc), 0o644); err != nil {
		t.Fatal(err)
	}
	return u
}

func readPart(t *testing.T, u *Updater, name string) string {
	t.Helper()
	b, err := os.ReadFile(filepath.Join(u.tempDir, filepath.FromSlash(name)))
	if err != nil {
		t.Fatal(err)
	}
	return string(b)
}

func assertWellFormed(t *testing.T, content string) {
	t.Helper()
	d := xml.NewDecoder(strings.NewReader(content))
	for {
		if _, err := d.Token(); err == io.EOF {
			return
		} else if err != nil {
			t.Fatalf("malformed XML: %v", err)
		}
	}
}

func textPara(s string) string { return "<w:p><w:r><w:t>" + s + "</w:t></w:r></w:p>" }

// craft saves u, lets edit change the content of each part, and reopens the
// resulting archive the way an untrusted upload would be.
func craft(t *testing.T, u *Updater, edit func(name, content string) string) *Updater {
	t.Helper()
	var saved, crafted bytes.Buffer
	if err := u.SaveToWriter(&saved); err != nil {
		t.Fatal(err)
	}
	zr, err := zip.NewReader(bytes.NewReader(saved.Bytes()), int64(saved.Len()))
	if err != nil {
		t.Fatal(err)
	}
	zw := zip.NewWriter(&crafted)
	for _, f := range zr.File {
		rc, err := f.Open()
		if err != nil {
			t.Fatal(err)
		}
		content, err := io.ReadAll(rc)
		rc.Close()
		if err != nil {
			t.Fatal(err)
		}
		if err := addZipFile(zw, f.Name, []byte(edit(f.Name, string(content)))); err != nil {
			t.Fatal(err)
		}
	}
	if err := zw.Close(); err != nil {
		t.Fatal(err)
	}
	opened, err := NewFromBytes(crafted.Bytes())
	if err != nil {
		t.Fatal(err)
	}
	t.Cleanup(func() { opened.Cleanup() })
	return opened
}

func newChartDoc(t *testing.T) *Updater {
	t.Helper()
	u := newDocWithBody(t, "")
	if err := u.InsertChart(ChartOptions{
		Position:   PositionEnd,
		Categories: []string{"a"},
		Series:     []SeriesOptions{{Name: "s", Values: []float64{1}}},
	}); err != nil {
		t.Fatal(err)
	}
	return u
}

// writeVictim creates a file beside the extracted package directories.
func writeVictim(t *testing.T, content []byte) string {
	t.Helper()
	f, err := os.CreateTemp("", "docx-victim-*")
	if err != nil {
		t.Fatal(err)
	}
	defer f.Close()
	t.Cleanup(func() { os.Remove(f.Name()) })
	if _, err := f.Write(content); err != nil {
		t.Fatal(err)
	}
	return f.Name()
}

func assertUnchanged(t *testing.T, path string, want []byte) {
	t.Helper()
	got, err := os.ReadFile(path)
	if err != nil {
		t.Fatal(err)
	}
	if !bytes.Equal(got, want) {
		t.Fatal("file outside the package was modified")
	}
}

func TestSecurityChartWorkbookTargetCannotEscape(t *testing.T) {
	u := newChartDoc(t)
	workbook := []byte(readPart(t, u, "word/embeddings/Microsoft_Excel_Worksheet1.xlsx"))
	victim := writeVictim(t, workbook)
	evil := craft(t, u, func(name, content string) string {
		if name == "word/charts/_rels/chart1.xml.rels" {
			return strings.Replace(content, "../embeddings/Microsoft_Excel_Worksheet1.xlsx", "../../../"+filepath.Base(victim), 1)
		}
		return content
	})
	err := evil.UpdateChart(1, ChartData{Categories: []string{"x"}, Series: []SeriesData{{Name: "y", Values: []float64{2}}}})
	if err == nil || !strings.Contains(err.Error(), "outside the document package") {
		t.Errorf("got error %v", err)
	}
	assertUnchanged(t, victim, workbook)
}

func TestSecurityWatermarkHeaderTargetCannotEscape(t *testing.T) {
	u := newDocWithBody(t, "")
	if err := u.SetHeader(HeaderFooterContent{LeftText: "x"}, DefaultHeaderOptions()); err != nil {
		t.Fatal(err)
	}
	header := []byte(`<w:hdr xmlns:w="x"></w:hdr>`)
	victim := writeVictim(t, header)
	evil := craft(t, u, func(name, content string) string {
		if name == "word/_rels/document.xml.rels" {
			return strings.Replace(content, "header3.xml", "../../"+filepath.Base(victim), 1)
		}
		return content
	})
	err := evil.SetTextWatermark(DefaultWatermarkOptions())
	if err == nil || !strings.Contains(err.Error(), "outside the document package") {
		t.Errorf("got error %v", err)
	}
	assertUnchanged(t, victim, header)
}

func TestResolvePartTarget(t *testing.T) {
	root := t.TempDir()
	src := filepath.Join(root, "word", "charts")
	for target, want := range map[string]string{
		"../embeddings/a.xlsx":       "word/embeddings/a.xlsx",
		"/word/embeddings/a.xlsx":    "word/embeddings/a.xlsx",
		"../../../a.xlsx":            "",
		"/../a.xlsx":                 "",
		"../../word/../../../a.xlsx": "",
	} {
		got, err := resolvePartTarget(root, src, target)
		if want == "" {
			if err == nil {
				t.Errorf("%q: resolved to %q, want error", target, got)
			}
		} else if err != nil || got != filepath.Join(root, filepath.FromSlash(want)) {
			t.Errorf("%q: got %q, %v", target, got, err)
		}
	}
}

func setLimits(t *testing.T, file, total int64, entries int) {
	t.Helper()
	f, tot, e := maxExtractedFileSize, maxTotalExtractedSize, maxZipEntries
	maxExtractedFileSize, maxTotalExtractedSize, maxZipEntries = file, total, entries
	t.Cleanup(func() { maxExtractedFileSize, maxTotalExtractedSize, maxZipEntries = f, tot, e })
}

func TestSecurityExtractionLimits(t *testing.T) {
	path := filepath.Join(t.TempDir(), "a.zip")
	var buf bytes.Buffer
	zw := zip.NewWriter(&buf)
	for _, name := range []string{"a", "b", "c"} {
		if err := addZipFile(zw, name, make([]byte, 100)); err != nil {
			t.Fatal(err)
		}
	}
	zw.Close()
	if err := os.WriteFile(path, buf.Bytes(), 0o644); err != nil {
		t.Fatal(err)
	}
	for _, tc := range []struct {
		name        string
		file, total int64
		entries     int
		wantErr     string
	}{
		{"within limits", 100, 300, 3, ""},
		{"entry too large", 99, 300, 3, "maximum allowed size"},
		{"total too large", 100, 299, 3, "maximum total size"},
		{"too many entries", 100, 300, 2, "3 entries"},
	} {
		t.Run(tc.name, func(t *testing.T) {
			setLimits(t, tc.file, tc.total, tc.entries)
			err := extractZip(path, t.TempDir())
			if tc.wantErr == "" && err != nil || tc.wantErr != "" && (err == nil || !strings.Contains(err.Error(), tc.wantErr)) {
				t.Errorf("got %v, want %q", err, tc.wantErr)
			}
		})
	}
}

func TestSecurityWorkbookBombRejected(t *testing.T) {
	u := newChartDoc(t)
	setLimits(t, 500, 1<<20, 100)
	_, _, err := updateWorkbookContent(filepath.Join(u.tempDir, "word", "embeddings", "Microsoft_Excel_Worksheet1.xlsx"),
		ChartData{Categories: []string{"a"}, Series: []SeriesData{{Name: "s", Values: []float64{1}}}}, false)
	if err == nil || !strings.Contains(err.Error(), "maximum allowed size") {
		t.Errorf("got %v", err)
	}
}

func TestSecurityOptionsCannotInjectMarkup(t *testing.T) {
	const inj = `x"/><evil a="`
	table := func(o TableOptions) func(*Updater) error {
		o.Columns, o.Rows = []ColumnDefinition{{Title: "a"}}, [][]string{{"b"}}
		return func(u *Updater) error { return u.InsertTable(o) }
	}
	chart := func(o ChartOptions) func(*Updater) error {
		o.Categories, o.Series = []string{"a"}, []SeriesOptions{{Name: "s", Values: []float64{1}}}
		return func(u *Updater) error { return u.InsertChart(o) }
	}
	for name, insert := range map[string]func(*Updater) error{
		"table background": table(TableOptions{HeaderBackground: inj}),
		"table border":     table(TableOptions{BorderColor: inj, BorderStyle: inj}),
		"table style":      table(TableOptions{TableStyle: inj, TableAlignment: inj, VerticalAlign: inj, RowAlignment: inj}),
		"table font":       table(TableOptions{RowStyle: CellStyle{FontColor: inj}, RowHeightRule: inj, HeaderHeightRule: inj}),
		"chart axis":       chart(ChartOptions{ValueAxis: &AxisOptions{NumberFormat: inj, Position: inj, MajorTickMark: inj}}),
		"chart legend":     chart(ChartOptions{Legend: &LegendOptions{Show: true, Position: inj}, Properties: &ChartProperties{Language: inj}}),
		"hyperlink": func(u *Updater) error {
			return u.InsertHyperlink("a", "https://example.com", HyperlinkOptions{Color: inj, Style: inj})
		},
		"bookmark": func(u *Updater) error {
			return u.CreateBookmarkWithText("b", "x", BookmarkOptions{Style: inj})
		},
		"page number": func(u *Updater) error { return u.SetPageNumber(PageNumberOptions{Start: 1, Format: inj}) },
		"date format": func(u *Updater) error {
			return u.SetHeader(HeaderFooterContent{Date: true, DateFormat: "</w:instrText><evil/>"}, DefaultHeaderOptions())
		},
		"watermark": func(u *Updater) error { return u.SetTextWatermark(WatermarkOptions{Text: "x", Color: inj}) },
		"custom property": func(u *Updater) error {
			return u.SetCustomProperties([]CustomProperty{{Name: "n", Type: "i4", Value: "1</vt:i4><evil/>"}})
		},
	} {
		t.Run(name, func(t *testing.T) {
			u := newDocWithBody(t, "")
			if err := insert(u); err != nil {
				t.Fatal(err)
			}
			err := filepath.WalkDir(u.tempDir, func(p string, d os.DirEntry, err error) error {
				if err != nil || d.IsDir() || filepath.Ext(p) != ".xml" {
					return err
				}
				b, err := os.ReadFile(p)
				if err != nil {
					return err
				}
				if strings.Contains(string(b), "<evil") {
					t.Errorf("markup injected into %s", filepath.Base(p))
				}
				assertWellFormed(t, string(b))
				return nil
			})
			if err != nil {
				t.Fatal(err)
			}
		})
	}
}

func TestChartCurrencyNumberFormat(t *testing.T) {
	u := newDocWithBody(t, "")
	if err := u.InsertChart(ChartOptions{
		Categories: []string{"a"},
		Series:     []SeriesOptions{{Name: "s", Values: []float64{1}}},
		ValueAxis:  &AxisOptions{NumberFormat: `"$"#,##0`},
	}); err != nil {
		t.Fatal(err)
	}
	assertWellFormed(t, readPart(t, u, "word/charts/chart1.xml"))
}

func TestReplacementValuesAreLiteral(t *testing.T) {
	u := newDocWithBody(t, "")
	const title = "Cost $100 ${1} up"
	for range 2 { // the second call replaces the existing element
		if err := u.SetCoreProperties(CoreProperties{Title: title}); err != nil {
			t.Fatal(err)
		}
	}
	if p, err := u.GetCoreProperties(); err != nil || p.Title != title {
		t.Errorf("title = %q, %v", p.Title, err)
	}
	sheet, err := updateWorksheetXML([]byte("<sheetData></sheetData>"),
		ChartData{Categories: []string{"$100"}, Series: []SeriesData{{Name: "$1", Values: []float64{1}}}}, false, false, nil)
	if err != nil || !strings.Contains(string(sheet), "<t>$100</t>") || !strings.Contains(string(sheet), "<t>$1</t>") {
		t.Errorf("sheet = %s, %v", sheet, err)
	}
}

func TestReplaceTextPreservesOtherRunContent(t *testing.T) {
	const special = `<w:r><w:br/></w:r><w:r><w:drawing>IMG</w:drawing></w:r><w:r><w:instrText> PAGE </w:instrText></w:r><w:r><w:t>a</w:t><w:tab/></w:r>`
	u := newDocWithBody(t, `<w:p><w:r><w:t>Hi NA</w:t></w:r><w:r><w:t>ME</w:t></w:r>`+special+`</w:p>`)
	n, err := u.ReplaceText("NAME", "Bob", DefaultReplaceOptions())
	if err != nil || n != 1 {
		t.Fatalf("n=%d err=%v", n, err)
	}
	if doc := readPart(t, u, "word/document.xml"); !strings.Contains(doc, "Hi Bob") || !strings.Contains(doc, special) {
		t.Errorf("content lost: %s", doc)
	}
}

func TestReplaceTextEdgeCases(t *testing.T) {
	for _, tc := range []struct {
		name, text, old, new string
		max                  int
		want                 string
	}{
		{"text equal to tag characters", "t", "t", "new", 0, "<w:t>new</w:t>"},
		{"limit with MatchCase", "a a a", "a", "b", 1, "<w:t>b a a</w:t>"},
		{"new leading space is preserved", "aXb", "a", " ", 0, `<w:t xml:space="preserve"> Xb</w:t>`},
	} {
		t.Run(tc.name, func(t *testing.T) {
			u := newDocWithBody(t, textPara(tc.text))
			opts := DefaultReplaceOptions()
			opts.MatchCase, opts.MaxReplacements = true, tc.max
			if _, err := u.ReplaceText(tc.old, tc.new, opts); err != nil {
				t.Fatal(err)
			}
			doc := readPart(t, u, "word/document.xml")
			assertWellFormed(t, doc)
			if !strings.Contains(doc, tc.want) {
				t.Errorf("want %s in %s", tc.want, doc)
			}
		})
	}
}

func TestDeleteDrawingKeepsOtherParagraphs(t *testing.T) {
	image := `<w:p><w:r><w:drawing><wp:inline><a:blip r:embed="rId9"/></wp:inline></w:drawing></w:r></w:p>`
	chart := `<w:p><w:r><w:drawing><wp:inline><c:chart r:id="rId8"/></wp:inline></w:drawing></w:r></w:p>`
	doc := textPara("one") + "<w:p/>" + image + textPara("two") + chart + textPara("three")
	got, err := deleteNthImage([]byte(doc), 1)
	if want := strings.Replace(doc, image, "", 1); err != nil || string(got) != want {
		t.Errorf("image: got %s, %v", got, err)
	}
	got, err = deleteNthChart([]byte(doc), 1)
	if want := strings.Replace(doc, chart, "", 1); err != nil || string(got) != want {
		t.Errorf("chart: got %s, %v", got, err)
	}
	if _, err := deleteNthImage([]byte(doc), 2); err == nil {
		t.Error("expected error for missing image")
	}
}

func TestDeleteParagraphsKeepsTableCells(t *testing.T) {
	doc := `<w:tbl><w:tr><w:tc><w:p/></w:tc><w:tc><w:tcPr/>` + textPara("kill") + `</w:tc></w:tr></w:tbl>`
	got, n, err := deleteParagraphsContaining([]byte(doc), "kill", DefaultDeleteOptions())
	want := `<w:tbl><w:tr><w:tc><w:p/></w:tc><w:tc><w:tcPr/><w:p/></w:tc></w:tr></w:tbl>`
	if err != nil || n != 1 || string(got) != want {
		t.Errorf("n=%d err=%v got %s", n, err, got)
	}
}

func TestAppendTableRowClonesLastRow(t *testing.T) {
	row := func(prop string) string {
		return `<w:tr><w:trPr><w:` + prop + `/></w:trPr><w:tc>` + textPara("x") + `</w:tc></w:tr>`
	}
	for _, rows := range []string{row("tblHeader") + row("last"), row("tblHeader") + row("mid") + row("last")} {
		got, err := appendTableRowContent([]byte("<w:tbl>"+rows+"</w:tbl>"), 1, []string{"n"})
		if err != nil || strings.Count(string(got), "<w:last/>") != 2 {
			t.Errorf("got %s, %v", got, err)
		}
	}
}

func TestCommentInitialsNonASCII(t *testing.T) {
	u := newDocWithBody(t, textPara("anchor"))
	if err := u.InsertComment(CommentOptions{Text: "a", Author: "Šimon", Anchor: "anchor"}); err != nil {
		t.Fatal(err)
	}
	if c, err := u.GetComments(); err != nil || len(c) != 1 || c[0].Initials != "Š" {
		t.Errorf("comments = %+v, %v", c, err)
	}
}

func TestReplaceTextAcrossRenderedPageBreak(t *testing.T) {
	u := newDocWithBody(t, `<w:p><w:r><w:t>{{NA</w:t></w:r><w:r><w:lastRenderedPageBreak/><w:t>ME}}</w:t></w:r></w:p>`)
	if n, err := u.ReplaceText("{{NAME}}", "Bob", DefaultReplaceOptions()); err != nil || n != 1 {
		t.Errorf("n=%d err=%v", n, err)
	}
}

func TestSecurityZipEntryNames(t *testing.T) {
	windows := filepath.Separator == '\\'
	for _, tc := range []struct {
		name     string
		rejected bool
	}{
		{"word/ok.xml", false},
		{"/word/ok.xml", false},
		{"../evil", true},
		{"a/../../evil", true},
		{"/../evil", true},
		{`..\evil`, windows},
		{`C:\evil`, windows},
		{"ok.xml:stream", windows},
		{"NUL", windows},
	} {
		t.Run(tc.name, func(t *testing.T) {
			parent := t.TempDir()
			dest := filepath.Join(parent, "dest")
			var buf bytes.Buffer
			zw := zip.NewWriter(&buf)
			if err := addZipFile(zw, tc.name, []byte("x")); err != nil {
				t.Fatal(err)
			}
			zw.Close()
			path := filepath.Join(t.TempDir(), "a.zip")
			if err := os.WriteFile(path, buf.Bytes(), 0o644); err != nil {
				t.Fatal(err)
			}
			err := extractZip(path, dest)
			if (err != nil) != tc.rejected {
				t.Errorf("err = %v, want rejected = %v", err, tc.rejected)
			}
			if _, err := os.Stat(filepath.Join(parent, "evil")); err == nil {
				t.Error("entry written outside the destination")
			}
			if strings.HasSuffix(tc.name, "word/ok.xml") {
				if _, err := os.Stat(filepath.Join(dest, "word", "ok.xml")); err != nil {
					t.Error(err)
				}
			}
		})
	}
}
