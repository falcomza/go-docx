package godocx

import (
	"errors"
	"os"
	"path/filepath"
	"regexp"
	"slices"
	"strings"
	"testing"
)

var serBlockPattern = regexp.MustCompile(`(?s)<c:ser>.*</c:ser>`)

const updatedChartPath = "word/charts/chart1.xml"

func twoSeriesUpdate() ChartData {
	return ChartData{
		Categories: []string{"1", "2", "3"},
		Series:     []SeriesData{{Name: "N1", Values: []float64{1, 2.5, 3}}, {Name: "N2", Values: []float64{4, 5, 6}}},
	}
}

// setChart replaces the XML of chart 1.
func setChart(t *testing.T, u *Updater, content string) {
	t.Helper()
	if err := os.WriteFile(filepath.Join(u.tempDir, filepath.FromSlash(updatedChartPath)), []byte(content), 0o644); err != nil {
		t.Fatal(err)
	}
}

// Everything outside the series must survive an update byte for byte.
func TestUpdateChartKeepsChartLayout(t *testing.T) {
	for _, tc := range []struct {
		name string
		opts ChartOptions
	}{
		{"horizontal stacked bar", ChartOptions{ChartKind: ChartKindBar, BarChartOptions: &BarChartOptions{Direction: BarDirectionBar, Grouping: BarGroupingStacked, GapWidth: 70, Overlap: 100}}},
		{"column", ChartOptions{ChartKind: ChartKindColumn}},
		{"line", ChartOptions{ChartKind: ChartKindLine}},
		{"pie", ChartOptions{ChartKind: ChartKindPie}},
		{"area", ChartOptions{ChartKind: ChartKindArea}},
		{"scatter", ChartOptions{ChartKind: ChartKindScatter}},
	} {
		t.Run(tc.name, func(t *testing.T) {
			u := newDocWithBody(t, "")
			tc.opts.Position = PositionEnd
			tc.opts.Categories = []string{"1", "2"}
			tc.opts.Series = []SeriesOptions{{Name: "a", Values: []float64{1, 2}, Color: "112233"}, {Name: "b", Values: []float64{3, 4}}}
			if err := u.InsertChart(tc.opts); err != nil {
				t.Fatal(err)
			}
			before := readPart(t, u, updatedChartPath)
			want := twoSeriesUpdate()
			if err := u.UpdateChart(1, want); err != nil {
				t.Fatal(err)
			}
			after := readPart(t, u, updatedChartPath)
			assertWellFormed(t, after)
			if serBlockPattern.ReplaceAllString(before, "") != serBlockPattern.ReplaceAllString(after, "") {
				t.Errorf("layout changed:\n%s\n%s", before, after)
			}
			if !strings.Contains(after, "112233") {
				t.Error("existing series colour lost")
			}
			for _, f := range []string{"Sheet1!$C$1", "Sheet1!$A$2:$A$4", "Sheet1!$C$2:$C$4"} {
				if !strings.Contains(after, "<c:f>"+f+"</c:f>") {
					t.Errorf("missing formula %s", f)
				}
			}
			got, err := u.GetChartData(1)
			if err != nil || !slices.Equal(got.Categories, want.Categories) || len(got.Series) != 2 ||
				got.Series[1].Name != "N2" || !slices.Equal(got.Series[0].Values, want.Series[0].Values) {
				t.Errorf("round trip: %+v, %v", got, err)
			}
		})
	}
}

// A chart as Word writes it: theme colours, nested spPr/dLbls, unique IDs.
const wordBarSeries = `<c:ser><c:idx val="4"/><c:order val="2"/><c:tx><c:strRef><c:f>Data!$B$1</c:f></c:strRef></c:tx>` +
	`<c:spPr><a:solidFill><a:schemeClr val="accent5"/></a:solidFill><a:ln><a:noFill/></a:ln></c:spPr><c:invertIfNegative val="0"/>` +
	`<c:dPt><c:idx val="0"/><c:spPr><a:solidFill><a:srgbClr val="ABCDEF"/></a:solidFill></c:spPr></c:dPt>` +
	`<c:dLbls><c:dLbl><c:idx val="0"/><c:delete val="1"/></c:dLbl><c:showVal val="1"/></c:dLbls>` +
	`<c:cat><c:strRef/></c:cat><c:val><c:numRef><c:numCache><c:formatCode>0.0%</c:formatCode></c:numCache></c:numRef></c:val>` +
	`<c:extLst><c:ext uri="x"><c16:uniqueId val="{1}"/></c:ext></c:extLst></c:ser>`

func updateWordChart(t *testing.T, chartType, series string, data ChartData) string {
	t.Helper()
	out, err := updateChartXMLContent([]byte(`<c:chartSpace xmlns:a="x"><c:chart><c:plotArea><c:`+chartType+`>`+series+`<c:axId val="1"/></c:`+chartType+
		`></c:plotArea></c:chart></c:chartSpace>`), data, "My 'Data'")
	if err != nil {
		t.Fatal(err)
	}
	return strings.Join(regexp.MustCompile(`(?s)<c:ser>.*?</c:ser>`).FindAllString(string(out), -1), "\n")
}

func TestUpdateChartSeriesFormatting(t *testing.T) {
	got := strings.Split(updateWordChart(t, "barChart", wordBarSeries, twoSeriesUpdate()), "\n")
	if len(got) != 2 {
		t.Fatalf("got %d series", len(got))
	}
	for _, want := range []string{
		`<c:idx val="4"/><c:order val="2"/><c:tx>`, `accent5`, `ABCDEF`, `<c:delete val="1"/>`, `{1}`,
		`<c:formatCode>0.0%</c:formatCode>`, xmlEscape(`'My ''Data'''!$B$2:$B$4`),
	} {
		if !strings.Contains(got[0], want) {
			t.Errorf("existing series lost %s:\n%s", want, got[0])
		}
	}
	// The added series must not copy colours or IDs.
	for _, bad := range []string{"accent5", "ABCDEF", "{1}", "<c:dPt>", "<c:dLbl>"} {
		if strings.Contains(got[1], bad) {
			t.Errorf("added series copied %s:\n%s", bad, got[1])
		}
	}
	for _, want := range []string{`<c:idx val="5"/><c:order val="5"/>`, `<c:showVal val="1"/>`, "$C$2:$C$4"} {
		if !strings.Contains(got[1], want) {
			t.Errorf("added series lacks %s:\n%s", want, got[1])
		}
	}
}

func TestUpdateChartSeriesColor(t *testing.T) {
	const fill = `<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill>`
	data := twoSeriesUpdate()
	data.Series = data.Series[:1]
	data.Series[0].Color = "#ff0000"
	for _, tc := range []struct{ name, chartType, spPr, want string }{
		{"bar", "barChart", `<c:spPr><a:solidFill><a:schemeClr val="accent1"/></a:solidFill><a:ln w="1"/></c:spPr>`, `<c:spPr>` + fill + `<a:ln w="1"/></c:spPr>`},
		{"bar without formatting", "barChart", ``, `<c:spPr>` + fill + `</c:spPr>`},
		{"line", "lineChart", `<c:spPr><a:ln w="9"><a:solidFill/><a:round/></a:ln></c:spPr>`, `<c:spPr><a:ln w="9">` + fill + `<a:round/></a:ln></c:spPr><c:marker><c:spPr>` + fill},
		{"line without formatting", "lineChart", ``, `<c:spPr><a:ln w="28575" cap="rnd">` + fill},
		{"markers only", "scatterChart", `<c:spPr><a:ln><a:noFill/></a:ln></c:spPr>`, `<c:spPr><a:ln><a:noFill/></a:ln></c:spPr><c:marker><c:spPr>` + fill},
	} {
		t.Run(tc.name, func(t *testing.T) {
			got := updateWordChart(t, tc.chartType, `<c:ser>`+tc.spPr+`</c:ser>`, data)
			if !strings.Contains(got, tc.want) {
				t.Errorf("want %s\nin %s", tc.want, got)
			}
		})
	}
	data.Series[0].Color = "red"
	if got := updateWordChart(t, "barChart", wordBarSeries, data); !strings.Contains(got, "accent5") {
		t.Error("invalid colour must keep the existing one")
	}
}

func TestUpdateChartTitleLeavesAxisTitle(t *testing.T) {
	const doc = `<c:chart><c:plotArea><c:catAx><c:title><a:t>Axis</a:t></c:title></c:catAx></c:plotArea></c:chart>`
	if got := updateChartTitle(doc, "New", "c:"); got != doc {
		t.Errorf("got %s", got)
	}
}

func TestUpdateChartFailureChangesNothing(t *testing.T) {
	u := newChartDoc(t)
	broken := strings.Replace(readPart(t, u, updatedChartPath), "<c:ser>", "<c:other>", 1)
	setChart(t, u, broken)
	const workbook = "word/embeddings/Microsoft_Excel_Worksheet1.xlsx"
	before := readPart(t, u, workbook)
	if err := u.UpdateChart(1, twoSeriesUpdate()); err == nil {
		t.Fatal("expected error")
	}
	if readPart(t, u, workbook) != before || readPart(t, u, updatedChartPath) != broken {
		t.Error("failed update modified the document")
	}
}

func TestScatterWorkbookStoresNumericX(t *testing.T) {
	sheet := buildSheetDataXML(twoSeriesUpdate(), true, false, nil)
	if !strings.Contains(sheet, `<c r="A2"><v>1</v></c>`) {
		t.Errorf("X value is not numeric: %s", sheet)
	}
}

func assertOnlyFile(t *testing.T, path string) {
	t.Helper()
	entries, err := os.ReadDir(filepath.Dir(path))
	if err != nil || len(entries) != 1 || entries[0].Name() != filepath.Base(path) {
		t.Errorf("unexpected files: %v, %v", entries, err)
	}
}

func TestSaveFailureKeepsExistingFile(t *testing.T) {
	u := newDocWithBody(t, "")
	path := filepath.Join(t.TempDir(), "out.docx")
	if err := os.WriteFile(path, []byte("previous"), 0o644); err != nil {
		t.Fatal(err)
	}
	if err := os.RemoveAll(u.tempDir); err != nil {
		t.Fatal(err)
	}
	if err := u.Save(path); err == nil {
		t.Fatal("expected error")
	}
	if got, err := os.ReadFile(path); err != nil || string(got) != "previous" {
		t.Errorf("existing file lost: %q, %v", got, err)
	}
	assertOnlyFile(t, path)
}

func TestSaveNewAndOverInput(t *testing.T) {
	path := filepath.Join(t.TempDir(), "doc.docx")
	if err := newDocWithBody(t, textPara("first")).Save(path); err != nil {
		t.Fatal(err)
	}
	u, err := New(path)
	if err != nil {
		t.Fatal(err)
	}
	defer u.Cleanup()
	if err := u.AddText("second", PositionEnd); err != nil {
		t.Fatal(err)
	}
	if err := os.Chmod(path, 0o600); err != nil {
		t.Fatal(err)
	}
	want, _ := os.Stat(path)
	if err := u.Save(path); err != nil {
		t.Fatal(err)
	}
	if got, err := os.Stat(path); err != nil || got.Mode() != want.Mode() {
		t.Errorf("mode changed from %v to %v (%v)", want.Mode(), got.Mode(), err)
	}
	assertOnlyFile(t, path)
	reopened, err := New(path)
	if err != nil {
		t.Fatal(err)
	}
	defer reopened.Cleanup()
	if text, err := reopened.GetText(); err != nil || !strings.Contains(text, "second") {
		t.Errorf("text = %q, %v", text, err)
	}
}

func TestSaveRefusesReadOnlyFile(t *testing.T) {
	path := filepath.Join(t.TempDir(), "ro.docx")
	if err := os.WriteFile(path, []byte("keep"), 0o444); err != nil {
		t.Fatal(err)
	}
	t.Cleanup(func() { os.Chmod(path, 0o644) })
	if f, err := os.OpenFile(path, os.O_WRONLY, 0); err == nil {
		f.Close()
		t.Skip("running with privileges that ignore file permissions")
	}
	if err := newDocWithBody(t, "").Save(path); err == nil {
		t.Error("expected error")
	}
	assertOnlyFile(t, path)
}

func TestSaveThroughSymlink(t *testing.T) {
	target := filepath.Join(t.TempDir(), "target.docx")
	link := filepath.Join(t.TempDir(), "link.docx")
	if err := os.WriteFile(target, []byte("old"), 0o644); err != nil {
		t.Fatal(err)
	}
	if err := os.Symlink(target, link); err != nil {
		t.Skip("symlinks not available: ", err)
	}
	if err := newDocWithBody(t, "").Save(link); err != nil {
		t.Fatal(err)
	}
	if fi, err := os.Lstat(link); err != nil || fi.Mode()&os.ModeSymlink == 0 {
		t.Error("link was replaced")
	}
	if fi, err := os.Stat(target); err != nil || fi.Size() < 100 {
		t.Error("target was not updated")
	}
}

func TestHyperlinkSchemes(t *testing.T) {
	for _, tc := range []struct {
		link           string
		hyperlink, run bool // accepted by InsertHyperlink and by RunOptions.URL
	}{
		{"https://example.com/a?b=c:d", true, true},
		{"HTTP://example.com", true, true},
		{"mailto:a@example.com", true, true},
		{"tel:+421123", true, true},
		{"file:///C:/My%20Docs/a.docx", true, true},
		{"file:///C:/My Docs/a.docx", true, true},
		{"file://server/share/a.docx", true, true},
		{`C:\Docs\a.docx`, true, true},
		{`\\server\share\a.docx`, false, true},
		{"docs/a.docx", false, true},
		{"#top", false, true},
		{"ftp://example.com", false, false},
		{"javascript:alert(1)", false, false},
		{"JavaScript:alert(1)", false, false},
		{" javascript:alert(1)", false, false},
		{"java\nscript:alert(1)", false, false},
		{"\x01javascript:alert(1)", false, false},
		{"vbscript:x", false, false},
		{"data:text/html,x", false, false},
		{"ms-word:ofe|u|https://example.com", false, false},
		{"java script:x", false, false},
	} {
		t.Run(tc.link, func(t *testing.T) {
			u := newDocWithBody(t, "")
			para := ParagraphOptions{Runs: []RunOptions{{Text: "x", URL: tc.link}}, Position: PositionEnd, ListType: ListTypeBullet}
			for name, got := range map[string]struct {
				err  error
				want bool
			}{
				"InsertHyperlink":  {u.InsertHyperlink("x", tc.link, DefaultHyperlinkOptions()), tc.hyperlink},
				"InsertParagraph":  {u.InsertParagraph(para), tc.run},
				"InsertParagraphs": {u.InsertParagraphs([]ParagraphOptions{para}), tc.run},
			} {
				var de *DocxError
				if (got.err == nil) != got.want {
					t.Errorf("%s: err = %v, want accepted = %v", name, got.err, got.want)
				} else if got.err != nil && (!errors.As(got.err, &de) || de.Code != ErrCodeInvalidURL) {
					t.Errorf("%s: unexpected error type %v", name, got.err)
				}
			}
			if !tc.run && strings.Contains(readPart(t, u, "word/_rels/document.xml.rels"), "hyperlink") {
				t.Error("rejected link left a relationship behind")
			}
		})
	}
}

func TestAllowURLSchemes(t *testing.T) {
	u := newDocWithBody(t, "")
	u.AllowURLSchemes("FTP:", "sftp")
	for _, link := range []string{"ftp://example.com", "sftp://example.com"} {
		if err := u.InsertHyperlink("x", link, DefaultHyperlinkOptions()); err != nil {
			t.Error(err)
		}
	}
	if err := u.InsertHyperlink("x", "javascript:x", DefaultHyperlinkOptions()); err == nil {
		t.Error("javascript must stay blocked")
	}
}

func TestUpdateChartAddedSeriesIDsAreUnique(t *testing.T) {
	data := twoSeriesUpdate()
	data.Series = append(data.Series, SeriesData{Name: "N3", Values: []float64{7, 8, 9}})
	got := updateWordChart(t, "barChart", `<c:ser></c:ser><c:ser></c:ser>`, data)
	for _, id := range []string{"0", "1", "2"} {
		if strings.Count(got, `<c:idx val="`+id+`"/><c:order val="`+id+`"/>`) != 1 {
			t.Errorf("idx %s is not used exactly once:\n%s", id, got)
		}
	}
}
