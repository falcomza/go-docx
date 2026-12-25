package godocx

import (
	"bytes"
	"fmt"
	"os"
	"path/filepath"
	"regexp"
)

// DeleteOptions defines options for content deletion
type DeleteOptions struct {
	// MatchCase determines if search is case-sensitive
	MatchCase bool

	// WholeWord only matches whole words
	WholeWord bool
}

// DefaultDeleteOptions returns delete options with sensible defaults
func DefaultDeleteOptions() DeleteOptions {
	return DeleteOptions{
		MatchCase: false,
		WholeWord: false,
	}
}

// DeleteParagraphs removes paragraphs matching the specified text.
// Returns the number of paragraphs deleted.
func (u *Updater) DeleteParagraphs(text string, opts DeleteOptions) (int, error) {
	if u == nil {
		return 0, fmt.Errorf("updater is nil")
	}
	if text == "" {
		return 0, fmt.Errorf("text cannot be empty")
	}

	docPath := filepath.Join(u.tempDir, "word", "document.xml")
	raw, err := os.ReadFile(docPath)
	if err != nil {
		return 0, fmt.Errorf("read document.xml: %w", err)
	}

	updated, count, err := deleteParagraphsContaining(raw, text, opts)
	if err != nil {
		return count, fmt.Errorf("delete paragraphs: %w", err)
	}

	if err := atomicWriteFile(docPath, updated, 0o644); err != nil {
		return count, fmt.Errorf("write document.xml: %w", err)
	}

	return count, nil
}

// DeleteTable removes a table by index (1-based).
func (u *Updater) DeleteTable(tableIndex int) error {
	if u == nil {
		return fmt.Errorf("updater is nil")
	}
	if tableIndex < 1 {
		return fmt.Errorf("table index must be >= 1")
	}

	docPath := filepath.Join(u.tempDir, "word", "document.xml")
	raw, err := os.ReadFile(docPath)
	if err != nil {
		return fmt.Errorf("read document.xml: %w", err)
	}

	updated, err := deleteNthTable(raw, tableIndex)
	if err != nil {
		return fmt.Errorf("delete table %d: %w", tableIndex, err)
	}

	if err := atomicWriteFile(docPath, updated, 0o644); err != nil {
		return fmt.Errorf("write document.xml: %w", err)
	}

	return nil
}

// DeleteImage removes an image by index (1-based).
// Note: This removes the image from the document but does not delete the media file.
func (u *Updater) DeleteImage(imageIndex int) error {
	if u == nil {
		return fmt.Errorf("updater is nil")
	}
	if imageIndex < 1 {
		return fmt.Errorf("image index must be >= 1")
	}

	docPath := filepath.Join(u.tempDir, "word", "document.xml")
	raw, err := os.ReadFile(docPath)
	if err != nil {
		return fmt.Errorf("read document.xml: %w", err)
	}

	updated, err := deleteNthImage(raw, imageIndex)
	if err != nil {
		return fmt.Errorf("delete image %d: %w", imageIndex, err)
	}

	if err := atomicWriteFile(docPath, updated, 0o644); err != nil {
		return fmt.Errorf("write document.xml: %w", err)
	}

	return nil
}

// DeleteChart removes a chart by index (1-based).
func (u *Updater) DeleteChart(chartIndex int) error {
	if u == nil {
		return fmt.Errorf("updater is nil")
	}
	if chartIndex < 1 {
		return fmt.Errorf("chart index must be >= 1")
	}

	docPath := filepath.Join(u.tempDir, "word", "document.xml")
	raw, err := os.ReadFile(docPath)
	if err != nil {
		return fmt.Errorf("read document.xml: %w", err)
	}

	updated, err := deleteNthChart(raw, chartIndex)
	if err != nil {
		return fmt.Errorf("delete chart %d: %w", chartIndex, err)
	}

	if err := atomicWriteFile(docPath, updated, 0o644); err != nil {
		return fmt.Errorf("write document.xml: %w", err)
	}

	return nil
}

// deleteParagraphsContaining removes paragraphs that contain the specified text
func deleteParagraphsContaining(raw []byte, text string, opts DeleteOptions) ([]byte, int, error) {
	// Build search pattern
	var pattern *regexp.Regexp
	if opts.WholeWord {
		wordBoundary := `\b` + regexp.QuoteMeta(text) + `\b`
		if !opts.MatchCase {
			pattern = regexp.MustCompile("(?i)" + wordBoundary)
		} else {
			pattern = regexp.MustCompile(wordBoundary)
		}
	} else {
		if !opts.MatchCase {
			pattern = regexp.MustCompile("(?i)" + regexp.QuoteMeta(text))
		} else {
			pattern = regexp.MustCompile(regexp.QuoteMeta(text))
		}
	}

	paras := topLevelParagraphs(raw)
	var doomed [][2]int
	for _, para := range paras {
		if pattern.MatchString(extractParagraphPlainText(raw[para[0]:para[1]])) {
			doomed = append(doomed, para)
		}
	}

	return removeParagraphs(raw, doomed), len(doomed), nil
}

// topLevelParagraphs returns the byte ranges of all outermost <w:p> elements.
// Paragraphs nested in another one (text boxes) belong to the outer range, and
// self-closing <w:p/> elements are ranges of their own.
func topLevelParagraphs(raw []byte) [][2]int {
	var ranges [][2]int
	depth, start := 0, 0
	for _, loc := range paraTagPattern.FindAllIndex(raw, -1) {
		tag := raw[loc[0]:loc[1]]
		switch {
		case bytes.HasPrefix(tag, []byte("</")):
			if depth == 0 {
				continue // stray closing tag
			}
			depth--
			if depth == 0 {
				ranges = append(ranges, [2]int{start, loc[1]})
			}
		case bytes.HasSuffix(tag, []byte("/>")):
			if depth == 0 {
				ranges = append(ranges, [2]int{loc[0], loc[1]})
			}
		default:
			if depth == 0 {
				start = loc[0]
			}
			depth++
		}
	}
	return ranges
}

// removeParagraphs removes the given ascending, non-overlapping ranges. A table
// cell must end with a paragraph, so an empty one is left behind when needed.
func removeParagraphs(raw []byte, ranges [][2]int) []byte {
	var out bytes.Buffer
	pos := 0
	for _, r := range ranges {
		out.Write(raw[pos:r[0]])
		pos = r[1]
		endsCell := bytes.HasPrefix(bytes.TrimSpace(raw[pos:]), []byte("</w:tc>"))
		if endsCell && !bytes.HasSuffix(bytes.TrimSpace(out.Bytes()), []byte("</w:p>")) {
			out.WriteString("<w:p/>")
		}
	}
	out.Write(raw[pos:])
	return out.Bytes()
}

// deleteNthParagraphWith removes the Nth (1-based) paragraph that matches content.
func deleteNthParagraphWith(raw []byte, n int, content *regexp.Regexp, kind string) ([]byte, error) {
	found := 0
	for _, para := range topLevelParagraphs(raw) {
		if !content.Match(raw[para[0]:para[1]]) {
			continue
		}
		found++
		if found == n {
			return removeParagraphs(raw, [][2]int{para}), nil
		}
	}
	return nil, fmt.Errorf("%s %d not found (document has %d %ss)", kind, n, found, kind)
}

// deleteNthTable removes the Nth table from the document
func deleteNthTable(raw []byte, n int) ([]byte, error) {
	// Find all tables
	tables := extractTablePattern.FindAllIndex(raw, -1)

	if n > len(tables) {
		return nil, fmt.Errorf("table %d not found (document has %d tables)", n, len(tables))
	}

	tableIdx := tables[n-1]

	// Build result without this table
	var result bytes.Buffer
	result.Write(raw[:tableIdx[0]])
	result.Write(raw[tableIdx[1]:])

	return result.Bytes(), nil
}

// deleteNthImage removes the paragraph holding the Nth image from the document
func deleteNthImage(raw []byte, n int) ([]byte, error) {
	return deleteNthParagraphWith(raw, n, inlineImagePattern, "image")
}

// deleteNthChart removes the paragraph holding the Nth chart from the document
func deleteNthChart(raw []byte, n int) ([]byte, error) {
	return deleteNthParagraphWith(raw, n, inlineChartPattern, "chart")
}

// GetTableCount returns the number of tables in the document
func (u *Updater) GetTableCount() (int, error) {
	if u == nil {
		return 0, fmt.Errorf("updater is nil")
	}

	docPath := filepath.Join(u.tempDir, "word", "document.xml")
	raw, err := os.ReadFile(docPath)
	if err != nil {
		return 0, fmt.Errorf("read document.xml: %w", err)
	}

	tablePattern := regexp.MustCompile(`(?s)<w:tbl>`)
	tables := tablePattern.FindAllIndex(raw, -1)

	return len(tables), nil
}

// GetParagraphCount returns the number of paragraphs in the document
func (u *Updater) GetParagraphCount() (int, error) {
	if u == nil {
		return 0, fmt.Errorf("updater is nil")
	}

	docPath := filepath.Join(u.tempDir, "word", "document.xml")
	raw, err := os.ReadFile(docPath)
	if err != nil {
		return 0, fmt.Errorf("read document.xml: %w", err)
	}

	paraPattern := regexp.MustCompile(`(?s)<w:p[^>]*>`)
	paras := paraPattern.FindAllIndex(raw, -1)

	return len(paras), nil
}

// GetImageCount returns the number of images in the document
func (u *Updater) GetImageCount() (int, error) {
	if u == nil {
		return 0, fmt.Errorf("updater is nil")
	}

	docPath := filepath.Join(u.tempDir, "word", "document.xml")
	raw, err := os.ReadFile(docPath)
	if err != nil {
		return 0, fmt.Errorf("read document.xml: %w", err)
	}

	// Count images by counting blip elements
	blipPattern := regexp.MustCompile(`<a:blip[^>]*r:embed="[^"]*"[^>]*>`)
	blips := blipPattern.FindAllIndex(raw, -1)

	return len(blips), nil
}

