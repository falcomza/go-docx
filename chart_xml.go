package godocx

import (
	"encoding/xml"
	"fmt"
	"strconv"
	"strings"
)

// ChartSpace represents the root element of a chart XML document.
type ChartSpace struct {
	XMLName      xml.Name `xml:"chartSpace"`
	Chart        Chart    `xml:"chart"`
	ExternalData struct {
		RID string `xml:"http://schemas.openxmlformats.org/officeDocument/2006/relationships id,attr"`
	} `xml:"externalData"`
}

func parseScatterXValues(categories []string) ([]float64, error) {
	values := make([]float64, len(categories))
	for i, cat := range categories {
		clean := strings.TrimSpace(cat)
		if clean == "" {
			return nil, fmt.Errorf("scatter chart categories must be numeric")
		}
		val, err := strconv.ParseFloat(clean, 64)
		if err != nil {
			return nil, fmt.Errorf("scatter chart categories must be numeric: %w", err)
		}
		values[i] = val
	}
	return values, nil
}

// Chart represents the chart element containing plot area.
type Chart struct {
	Title    *ChartTitle `xml:"title,omitempty"`
	PlotArea PlotArea    `xml:"plotArea"`
}

// ChartTitle represents the chart title element.
type ChartTitle struct {
	Tx struct {
		Rich *struct {
			P struct {
				R struct {
					T string `xml:"t"`
				} `xml:"r"`
			} `xml:"p"`
		} `xml:"rich,omitempty"`
		StrRef *struct {
			F string `xml:"f"`
		} `xml:"strRef,omitempty"`
	} `xml:"tx"`
}

// PlotArea contains the chart type and series.
type PlotArea struct {
	BarChart     *ChartType `xml:"barChart,omitempty"`
	LineChart    *ChartType `xml:"lineChart,omitempty"`
	ScatterChart *ChartType `xml:"scatterChart,omitempty"`
	PieChart     *ChartType `xml:"pieChart,omitempty"`
	CatAx        []Axis     `xml:"catAx,omitempty"`
	ValAx        []Axis     `xml:"valAx,omitempty"`
}

// ChartType represents a chart with series data.
type ChartType struct {
	Series []Series `xml:"ser"`
}

// Series represents a data series in a chart.
type Series struct {
	Tx  SeriesText `xml:"tx"`
	Cat *SeriesRef `xml:"cat,omitempty"`
	Val *SeriesRef `xml:"val,omitempty"`
	// For scatter charts
	XVal *SeriesRef `xml:"xVal,omitempty"`
	YVal *SeriesRef `xml:"yVal,omitempty"`
}

// SeriesText contains the series name.
type SeriesText struct {
	V   string     `xml:"v,omitempty"`
	Ref *SeriesRef `xml:"strRef,omitempty"`
}

// SeriesRef represents a reference to chart data.
type SeriesRef struct {
	F        string    `xml:"f,omitempty"`
	StrCache *StrCache `xml:"strCache,omitempty"`
	NumCache *NumCache `xml:"numCache,omitempty"`
}

// StrCache contains cached string values.
type StrCache struct {
	PtCount int     `xml:"ptCount>val,attr"`
	Pts     []StrPt `xml:"pt"`
}

// StrPt represents a string point in the cache.
type StrPt struct {
	Idx int    `xml:"idx,attr"`
	V   string `xml:"v"`
}

// NumCache contains cached numeric values.
type NumCache struct {
	PtCount int     `xml:"ptCount>val,attr"`
	Pts     []NumPt `xml:"pt"`
}

// NumPt represents a numeric point in the cache.
type NumPt struct {
	Idx int     `xml:"idx,attr"`
	V   float64 `xml:"v"`
}

// Axis represents a chart axis.
type Axis struct {
	Title *AxisTitle `xml:"title,omitempty"`
}

// AxisTitle represents an axis title.
type AxisTitle struct {
	Tx struct {
		Rich *struct {
			P struct {
				R struct {
					T string `xml:"t"`
				} `xml:"r"`
			} `xml:"p"`
		} `xml:"rich,omitempty"`
	} `xml:"tx"`
}

// ensureXMLDeclarationNewline ensures there's a newline after the XML declaration
// Word requires this for strict XML parsing
func ensureXMLDeclarationNewline(xmlContent []byte) []byte {
	content := string(xmlContent)

	// Find the XML declaration
	declEnd := "?>"
	idx := strings.Index(content, declEnd)
	if idx == -1 {
		return xmlContent // No XML declaration found
	}

	idx += len(declEnd)

	// Check if there's already a newline
	if idx < len(content) && content[idx] == '\n' {
		return xmlContent // Already has newline
	}

	// Insert newline after XML declaration
	result := content[:idx] + "\n" + content[idx:]
	return []byte(result)
}

// updateChartXMLContent updates chart XML content handling multiple namespaces and chart types.
// sheetName is the worksheet that holds the chart data in the embedded workbook.
func updateChartXMLContent(rawXML []byte, data ChartData, sheetName string) ([]byte, error) {
	content := string(rawXML)

	// Detect namespace prefix (c: or no prefix)
	nsPrefix := detectNamespacePrefix(content)

	// Update title if provided
	if data.ChartTitle != "" {
		content = updateChartTitle(content, data.ChartTitle, nsPrefix)
	}

	// Update axis titles if provided
	if data.CategoryAxisTitle != "" || data.ValueAxisTitle != "" {
		content = updateAxisTitles(content, data.CategoryAxisTitle, data.ValueAxisTitle, nsPrefix)
	}

	// Find chart type and update series
	var err error
	content, err = updateChartSeries(content, data, nsPrefix, sheetName)
	if err != nil {
		return nil, err
	}

	return ensureXMLDeclarationNewline([]byte(content)), nil
}

// detectNamespacePrefix detects the namespace prefix used in the chart XML.
func detectNamespacePrefix(content string) string {
	if strings.Contains(content, "<c:chart") {
		return "c:"
	}
	return ""
}

// updateChartTitle updates the chart title in the XML.
func updateChartTitle(content, title, nsPrefix string) string {
	// Simple approach: find title section and update text
	titleStart := strings.Index(content, "<"+nsPrefix+"title>")
	if titleStart == -1 {
		return content // No title element to update
	}
	if plotArea := strings.Index(content, "<"+nsPrefix+"plotArea"); plotArea != -1 && titleStart > plotArea {
		return content // The chart has no title; this one belongs to an axis
	}

	titleEnd := strings.Index(content[titleStart:], "</"+nsPrefix+"title>")
	if titleEnd == -1 {
		return content
	}

	titleSection := content[titleStart : titleStart+titleEnd]
	if updated, ok := replaceFirstTextElement(content, titleStart, titleSection, []string{"a:t", nsPrefix + "t", "t"}, title); ok {
		return updated
	}

	return content
}

// updateAxisTitles updates the axis titles in the chart XML.
func updateAxisTitles(content, catTitle, valTitle, nsPrefix string) string {
	// This is a simplified implementation
	// In production, you'd want more robust XML parsing

	// Update category axis title (usually first axis)
	if catTitle != "" {
		content = updateFirstAxisTitle(content, catTitle, nsPrefix, "catAx")
	}

	// Update value axis title (usually second axis)
	if valTitle != "" {
		content = updateFirstAxisTitle(content, valTitle, nsPrefix, "valAx")
	}

	return content
}

// updateFirstAxisTitle updates the first occurrence of an axis title.
func updateFirstAxisTitle(content, title, nsPrefix, axisType string) string {
	axisStart := strings.Index(content, "<"+nsPrefix+axisType+">")
	if axisStart == -1 {
		return content
	}

	axisEnd := strings.Index(content[axisStart:], "</"+nsPrefix+axisType+">")
	if axisEnd == -1 {
		return content
	}

	axisSection := content[axisStart : axisStart+axisEnd]

	// Find title within this axis
	titleStart := strings.Index(axisSection, "<"+nsPrefix+"title>")
	if titleStart == -1 {
		return content
	}

	titleSection := axisSection[titleStart:]
	if updated, ok := replaceFirstTextElement(content, axisStart+titleStart, titleSection, []string{"a:t", nsPrefix + "t", "t"}, title); ok {
		return updated
	}

	return content
}

func replaceFirstTextElement(content string, sectionStart int, section string, tagCandidates []string, value string) (string, bool) {
	for _, tag := range tagCandidates {
		if tag == "" {
			continue
		}
		openTag := "<" + tag + ">"
		closeTag := "</" + tag + ">"

		openIdx := strings.Index(section, openTag)
		if openIdx == -1 {
			continue
		}

		innerStartRel := openIdx + len(openTag)
		closeRel := strings.Index(section[innerStartRel:], closeTag)
		if closeRel == -1 {
			continue
		}

		innerStartAbs := sectionStart + innerStartRel
		innerEndAbs := innerStartAbs + closeRel

		before := content[:innerStartAbs]
		after := content[innerEndAbs:]
		return before + xmlEscape(value) + after, true
	}

	return content, false
}

// updateChartSeries updates the series data in the chart XML.
func updateChartSeries(content string, data ChartData, nsPrefix, sheetName string) (string, error) {
	// Find the chart type (barChart, lineChart, scatterChart, pieChart)
	chartTypes := []string{"barChart", "lineChart", "scatterChart", "pieChart", "areaChart"}

	var chartType string
	var chartStart, chartEnd int

	for _, ct := range chartTypes {
		chartStart = strings.Index(content, "<"+nsPrefix+ct+">")
		if chartStart != -1 {
			chartType = ct
			chartEnd = strings.Index(content[chartStart:], "</"+nsPrefix+ct+">")
			if chartEnd == -1 {
				return "", fmt.Errorf("malformed chart XML: no closing tag for %s", ct)
			}
			chartEnd += chartStart
			break
		}
	}

	if chartType == "" {
		return "", fmt.Errorf("unsupported or missing chart type")
	}

	chartSection := content[chartStart:chartEnd]

	writer := seriesWriter{
		ns:           nsPrefix,
		chartType:    chartType,
		sheet:        formulaSheetName(sheetName),
		categories:   data.Categories,
		declareAlias: !strings.Contains(content[:chartStart], "xmlns:a="),
	}
	if chartType == "scatterChart" {
		xValues, err := parseScatterXValues(data.Categories)
		if err != nil {
			return "", err
		}
		writer.xValues = xValues
	}

	updatedSeries, err := writer.updateSeriesSection(chartSection, data.Series, nextSeriesID(content, nsPrefix))
	if err != nil {
		return "", err
	}

	// Reconstruct content
	return content[:chartStart] + updatedSeries + content[chartEnd:], nil
}
