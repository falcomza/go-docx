package godocx

import (
	"encoding/xml"
	"fmt"
	"io"
	"regexp"
	"sort"
	"strconv"
	"strings"
)

const drawingMLNS = "http://schemas.openxmlformats.org/drawingml/2006/main"

// seriesChildOrder ranks the children of c:ser in schema order. The order is
// shared by every supported chart type; each type uses a subset of it.
var seriesChildOrder = map[string]int{
	"idx": 0, "order": 1, "tx": 2, "spPr": 3, "invertIfNegative": 4, "marker": 5, "explosion": 6,
	"pictureOptions": 7, "dPt": 8, "dLbls": 9, "trendline": 10, "errBars": 11, "cat": 12, "xVal": 13,
	"val": 14, "yVal": 15, "smooth": 16, "shape": 17, "extLst": 19,
}

const seriesChildOrderUnknown = 18 // before extLst, which must be last

var fillElements = map[string]bool{
	"a:noFill": true, "a:solidFill": true, "a:gradFill": true,
	"a:blipFill": true, "a:pattFill": true, "a:grpFill": true,
}

// xmlElement is one element of an XML fragment, kept as raw text.
type xmlElement struct {
	name       string // as written, including any prefix
	start, end int    // byte range within the fragment
	raw        string
}

// childElements returns the outermost elements of an XML fragment. The fragment
// may use namespace prefixes that it does not declare.
func childElements(fragment string) ([]xmlElement, error) {
	dec := xml.NewDecoder(strings.NewReader(fragment))
	var elems []xmlElement
	depth := 0
	for {
		start := int(dec.InputOffset())
		tok, err := dec.RawToken()
		if err == io.EOF {
			break
		}
		if err != nil {
			return nil, fmt.Errorf("parse chart xml: %w", err)
		}
		switch t := tok.(type) {
		case xml.StartElement:
			if depth == 0 {
				name := t.Name.Local
				if t.Name.Space != "" {
					name = t.Name.Space + ":" + name
				}
				elems = append(elems, xmlElement{name: name, start: start})
			}
			depth++
		case xml.EndElement:
			depth--
			if depth < 0 {
				return nil, fmt.Errorf("parse chart xml: unexpected </%s>", t.Name.Local)
			}
			if depth == 0 {
				e := &elems[len(elems)-1]
				e.end = int(dec.InputOffset())
				e.raw = fragment[e.start:e.end]
			}
		}
	}
	if depth != 0 {
		return nil, fmt.Errorf("parse chart xml: unclosed element")
	}
	return elems, nil
}

// parts splits the element into its start tag and content. The start tag is
// never self-closing, so start + content + "</name>" is always valid.
func (e xmlElement) parts() (startTag, content string) {
	dec := xml.NewDecoder(strings.NewReader(e.raw))
	if _, err := dec.RawToken(); err != nil {
		return "<" + e.name + ">", ""
	}
	startTag = e.raw[:dec.InputOffset()]
	if strings.HasSuffix(startTag, "/>") {
		return strings.TrimSuffix(startTag, "/>") + ">", ""
	}
	return startTag, strings.TrimSuffix(e.raw[len(startTag):], "</"+e.name+">")
}

// editChildren replaces the children of an element with the result of edit.
func (e xmlElement) editChildren(edit func([]xmlElement) []xmlElement) (xmlElement, error) {
	startTag, content := e.parts()
	children, err := childElements(content)
	if err != nil {
		return e, err
	}
	var b strings.Builder
	b.WriteString(startTag)
	for _, c := range edit(children) {
		b.WriteString(c.raw)
	}
	b.WriteString("</" + e.name + ">")
	e.raw = b.String()
	return e, nil
}

func withoutElements(elems []xmlElement, names ...string) []xmlElement {
	var kept []xmlElement
	for _, e := range elems {
		drop := false
		for _, n := range names {
			drop = drop || e.name == n
		}
		if !drop {
			kept = append(kept, e)
		}
	}
	return kept
}

func findElement(elems []xmlElement, name string) (xmlElement, bool) {
	for _, e := range elems {
		if e.name == name {
			return e, true
		}
	}
	return xmlElement{}, false
}

// seriesWriter rewrites the data of c:ser elements and keeps their formatting.
type seriesWriter struct {
	ns           string // chart namespace prefix: "c:" or ""
	chartType    string
	sheet        string // worksheet holding the data, as written in formulas
	categories   []string
	xValues      []float64 // scatter charts only
	declareAlias bool      // the chart does not declare the "a" prefix
}

// updateSeriesSection replaces the series of a chart type element. Everything
// around them (barDir, grouping, dLbls, gapWidth, axId, …) is left untouched.
// chartSection starts with the chart type's start tag and excludes its end tag.
// nextID is an idx/order value not used by any series in the chart.
func (w seriesWriter) updateSeriesSection(chartSection string, series []SeriesData, nextID int) (string, error) {
	startTag := "<" + w.ns + w.chartType + ">"
	body := strings.TrimPrefix(chartSection, startTag)
	children, err := childElements(body)
	if err != nil {
		return "", err
	}
	var existing []xmlElement
	for _, c := range children {
		if c.name == w.ns+"ser" {
			existing = append(existing, c)
		}
	}
	if len(existing) == 0 {
		return "", fmt.Errorf("no series found in chart")
	}

	// Existing series without an idx are numbered by position.
	nextID = max(nextID, len(existing))

	var b strings.Builder
	b.WriteString(startTag)
	b.WriteString(body[:existing[0].start])
	for i, s := range series {
		var ser string
		if i < len(existing) {
			ser, err = w.updateSeries(existing[i], s, i, i)
		} else {
			var tmpl xmlElement
			if tmpl, err = w.newSeriesTemplate(existing[len(existing)-1]); err == nil {
				ser, err = w.updateSeries(tmpl, s, i, nextID)
				nextID++
			}
		}
		if err != nil {
			return "", err
		}
		b.WriteString(ser)
	}
	b.WriteString(body[existing[len(existing)-1].end:])
	return b.String(), nil
}

// newSeriesTemplate derives the starting point for an added series from an
// existing one. Colours, per-point formatting and unique IDs are dropped so that
// Word assigns the next automatic colour.
func (w seriesWriter) newSeriesTemplate(ser xmlElement) (xmlElement, error) {
	var innerErr error
	edit := func(e xmlElement, f func([]xmlElement) []xmlElement) xmlElement {
		out, err := e.editChildren(f)
		if err != nil {
			innerErr = err
		}
		return out
	}
	tmpl, err := ser.editChildren(func(children []xmlElement) []xmlElement {
		var kept []xmlElement
		for _, c := range children {
			switch strings.TrimPrefix(c.name, w.ns) {
			case "invertIfNegative", "smooth", "shape":
				kept = append(kept, c)
			case "marker":
				kept = append(kept, edit(c, func(m []xmlElement) []xmlElement {
					return withoutElements(m, w.ns+"spPr", w.ns+"extLst")
				}))
			case "dLbls":
				kept = append(kept, edit(c, func(l []xmlElement) []xmlElement {
					return withoutElements(l, w.ns+"dLbl", w.ns+"extLst")
				}))
			case "spPr":
				// Marker-only scatter series hide their line this way.
				_, content := c.parts()
				props, err := childElements(content)
				if err != nil {
					innerErr = err
				}
				if ln, ok := findElement(props, "a:ln"); ok && lineIsHidden(ln) {
					c.raw = "<" + c.name + "><a:ln><a:noFill/></a:ln></" + c.name + ">"
					kept = append(kept, c)
				}
			}
		}
		return kept
	})
	if err == nil {
		err = innerErr
	}
	return tmpl, err
}

func lineIsHidden(ln xmlElement) bool {
	_, content := ln.parts()
	children, err := childElements(content)
	if err != nil {
		return false
	}
	_, hidden := findElement(children, "a:noFill")
	return hidden
}

// updateSeries returns ser with the name, categories and values of series, which
// is the pos-th (0-based) data column. id is used for idx and order when absent.
func (w seriesWriter) updateSeries(ser xmlElement, series SeriesData, pos, id int) (string, error) {
	catTag, valTag := w.ns+"cat", w.ns+"val"
	if w.chartType == "scatterChart" {
		catTag, valTag = w.ns+"xVal", w.ns+"yVal"
	}
	var colorErr error
	out, err := ser.editChildren(func(children []xmlElement) []xmlElement {
		oldCat, _ := findElement(children, catTag)
		oldVal, _ := findElement(children, valTag)
		kept := withoutElements(children, w.ns+"tx", catTag, valTag)

		add := func(name, raw string) {
			kept = append(kept, xmlElement{name: name, raw: raw})
		}
		for _, tag := range []string{"idx", "order"} {
			if _, ok := findElement(kept, w.ns+tag); !ok {
				add(w.ns+tag, fmt.Sprintf(`<%s%s val="%d"/>`, w.ns, tag, id))
			}
		}

		col := columnLetters(pos + 2)
		lastRow := len(w.categories) + 1
		add(w.ns+"tx", w.element("tx", w.strRef(fmt.Sprintf("$%s$1", col), []string{series.Name})))
		catRange := fmt.Sprintf("$A$2:$A$%d", lastRow)
		if w.chartType == "scatterChart" {
			add(catTag, w.element("xVal", w.numRef(catRange, w.xValues, oldCat.raw)))
		} else {
			add(catTag, w.element("cat", w.strRef(catRange, w.categories)))
		}
		valRange := fmt.Sprintf("$%s$2:$%s$%d", col, col, lastRow)
		add(valTag, w.element(strings.TrimPrefix(valTag, w.ns), w.numRef(valRange, series.Values, oldVal.raw)))

		if color := normalizeHexColor(series.Color); color != "" {
			kept, colorErr = w.applyColor(kept, color)
		}

		rank := func(e xmlElement) int {
			if r, ok := seriesChildOrder[strings.TrimPrefix(e.name, w.ns)]; ok {
				return r
			}
			return seriesChildOrderUnknown
		}
		sort.SliceStable(kept, func(i, j int) bool { return rank(kept[i]) < rank(kept[j]) })
		return kept
	})
	if err == nil {
		err = colorErr
	}
	return out.raw, err
}

func (w seriesWriter) element(tag, content string) string {
	return "<" + w.ns + tag + ">" + content + "</" + w.ns + tag + ">"
}

func (w seriesWriter) strRef(cells string, values []string) string {
	return w.element("strRef", w.element("f", xmlEscape(w.sheet+"!"+cells))+
		w.element("strCache", w.points(values)))
}

// numRef builds a numeric reference, keeping the number format of the old one.
func (w seriesWriter) numRef(cells string, values []float64, old string) string {
	format := "General"
	re := regexp.MustCompile(`<` + w.ns + `formatCode>([^<]*)</`)
	if m := re.FindStringSubmatch(old); m != nil {
		format = xmlUnescape(m[1])
	}
	text := make([]string, len(values))
	for i, v := range values {
		text[i] = formatFloat(v)
	}
	return w.element("numRef", w.element("f", xmlEscape(w.sheet+"!"+cells))+
		w.element("numCache", w.element("formatCode", xmlEscape(format))+w.points(text)))
}

func (w seriesWriter) points(values []string) string {
	var b strings.Builder
	fmt.Fprintf(&b, `<%sptCount val="%d"/>`, w.ns, len(values))
	for i, v := range values {
		fmt.Fprintf(&b, `<%spt idx="%d">%s</%spt>`, w.ns, i, w.element("v", xmlEscape(v)), w.ns)
	}
	return b.String()
}

// applyColor sets the colour of a series: its fill, or for line and scatter
// charts its line and markers. Other shape properties are kept.
func (w seriesWriter) applyColor(children []xmlElement, color string) ([]xmlElement, error) {
	decl := ""
	if w.declareAlias {
		decl = ` xmlns:a="` + drawingMLNS + `"`
	}
	fill := fmt.Sprintf(`<a:solidFill%s><a:srgbClr val="%s"/></a:solidFill>`, decl, color)

	if w.chartType != "lineChart" && w.chartType != "scatterChart" {
		return w.editOrAdd(children, w.ns+"spPr", func(props []xmlElement) ([]xmlElement, error) {
			return setFill(props, fill), nil
		})
	}

	children, err := w.editOrAdd(children, w.ns+"spPr", func(props []xmlElement) ([]xmlElement, error) {
		ln, ok := findElement(props, "a:ln")
		if !ok {
			line := xmlElement{name: "a:ln", raw: `<a:ln` + decl + ` w="28575" cap="rnd">` + fill + `<a:round/></a:ln>`}
			return insertAfter(props, line, func(name string) bool { return isGeometry(name) || fillElements[name] }), nil
		}
		if lineIsHidden(ln) {
			return props, nil // markers only: do not make the line visible
		}
		updated, err := ln.editChildren(func(c []xmlElement) []xmlElement { return setFill(c, fill) })
		if err != nil {
			return nil, err
		}
		for i := range props {
			if props[i].name == "a:ln" {
				props[i] = updated
			}
		}
		return props, nil
	})
	if err != nil {
		return nil, err
	}
	return w.editOrAdd(children, w.ns+"marker", func(m []xmlElement) ([]xmlElement, error) {
		ext, hasExt := findElement(m, w.ns+"extLst")
		m, err := w.editOrAdd(withoutElements(m, w.ns+"extLst"), w.ns+"spPr",
			func(props []xmlElement) ([]xmlElement, error) { return setFill(props, fill), nil })
		if hasExt {
			m = append(m, ext)
		}
		return m, err
	})
}

// editOrAdd edits the children of the named element, appending it if missing.
func (w seriesWriter) editOrAdd(elems []xmlElement, name string, edit func([]xmlElement) ([]xmlElement, error)) ([]xmlElement, error) {
	idx := -1
	for i, e := range elems {
		if e.name == name {
			idx = i
			break
		}
	}
	if idx < 0 {
		elems = append(elems, xmlElement{name: name, raw: "<" + name + "/>"})
		idx = len(elems) - 1
	}
	var editErr error
	updated, err := elems[idx].editChildren(func(c []xmlElement) []xmlElement {
		var out []xmlElement
		out, editErr = edit(c)
		return out
	})
	if err != nil {
		return nil, err
	}
	if editErr != nil {
		return nil, editErr
	}
	elems[idx] = updated
	return elems, nil
}

func isGeometry(name string) bool {
	return name == "a:xfrm" || name == "a:custGeom" || name == "a:prstGeom"
}

// setFill replaces the fill among shape or line properties.
func setFill(props []xmlElement, fill string) []xmlElement {
	var kept []xmlElement
	for _, p := range props {
		if !fillElements[p.name] {
			kept = append(kept, p)
		}
	}
	return insertAfter(kept, xmlElement{name: "a:solidFill", raw: fill}, isGeometry)
}

// insertAfter inserts e after the leading elements for which skip is true.
func insertAfter(elems []xmlElement, e xmlElement, skip func(string) bool) []xmlElement {
	i := 0
	for i < len(elems) && skip(elems[i].name) {
		i++
	}
	out := append([]xmlElement{}, elems[:i]...)
	out = append(out, e)
	return append(out, elems[i:]...)
}

var plainSheetName = regexp.MustCompile(`^Sheet\d+$`)

// formulaSheetName quotes a worksheet name for use in a formula when needed.
func formulaSheetName(name string) string {
	if name == "" {
		return "Sheet1"
	}
	if plainSheetName.MatchString(name) {
		return name
	}
	return "'" + strings.ReplaceAll(name, "'", "''") + "'"
}

// nextSeriesID returns one more than the highest series idx or order in content.
func nextSeriesID(content, ns string) int {
	next := 0
	re := regexp.MustCompile(`<` + ns + `(?:idx|order)\s+val="(\d+)"`)
	for _, m := range re.FindAllStringSubmatch(content, -1) {
		if n, err := strconv.Atoi(m[1]); err == nil && n >= next {
			next = n + 1
		}
	}
	return next
}
