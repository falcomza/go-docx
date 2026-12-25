package godocx

import (
	"fmt"
	"net/url"
	"os"
	"path/filepath"
	"regexp"
	"strings"
	"unicode"
)

// HyperlinkOptions defines options for hyperlink insertion
type HyperlinkOptions struct {
	// Position where to insert the hyperlink
	Position InsertPosition

	// Anchor text for position-based insertion (for PositionAfterText/PositionBeforeText)
	Anchor string

	// Tooltip text shown on hover
	Tooltip string

	// Style to apply to the hyperlink paragraph (if creating new paragraph)
	Style ParagraphStyle

	// Color for hyperlink text (hex color, e.g., "0563C1")
	Color string

	// Underline the hyperlink text
	Underline bool

	// ScreenTip for accessibility
	ScreenTip string
}

// DefaultHyperlinkOptions returns hyperlink options with sensible defaults
func DefaultHyperlinkOptions() HyperlinkOptions {
	return HyperlinkOptions{
		Position:  PositionEnd,
		Color:     "0563C1", // Standard Word hyperlink blue
		Underline: true,
		Style:     StyleNormal,
	}
}

// InsertHyperlink inserts a hyperlink into the document.
// Only http, https, mailto, tel and file links are accepted; use AllowURLSchemes
// to enable others.
func (u *Updater) InsertHyperlink(text, urlStr string, opts HyperlinkOptions) error {
	if u == nil {
		return fmt.Errorf("updater is nil")
	}
	if text == "" {
		return NewValidationError("text", "hyperlink text cannot be empty")
	}
	if urlStr == "" {
		return NewValidationError("url", "hyperlink URL cannot be empty")
	}

	// Validate URL scheme and format
	if err := u.checkURLScheme(urlStr); err != nil {
		return err
	}
	if err := validateURL(urlStr); err != nil {
		return err
	}

	// Apply defaults
	if opts.Color == "" {
		opts.Color = "0563C1"
	}
	if opts.Style == "" {
		opts.Style = StyleNormal
	}

	// Add hyperlink relationship
	relID, err := u.addHyperlinkRelationship(urlStr)
	if err != nil {
		return NewHyperlinkError("failed to add relationship", err)
	}

	// Generate hyperlink XML
	hyperlinkXML := u.generateHyperlinkXML(text, relID, opts)

	// Read document.xml
	docPath := filepath.Join(u.tempDir, "word", "document.xml")
	raw, err := os.ReadFile(docPath)
	if err != nil {
		return NewXMLParseError("document.xml", err)
	}

	// Insert hyperlink at specified position
	updated, err := u.insertHyperlinkAtPosition(raw, hyperlinkXML, opts)
	if err != nil {
		return fmt.Errorf("insert hyperlink: %w", err)
	}

	// Write updated document
	if err := atomicWriteFile(docPath, updated, 0o644); err != nil {
		return NewXMLWriteError("document.xml", err)
	}

	return nil
}

// InsertInternalLink inserts a link to a bookmark within the document
func (u *Updater) InsertInternalLink(text, bookmarkName string, opts HyperlinkOptions) error {
	if u == nil {
		return fmt.Errorf("updater is nil")
	}
	if text == "" {
		return NewValidationError("text", "link text cannot be empty")
	}
	if bookmarkName == "" {
		return NewValidationError("bookmarkName", "bookmark name cannot be empty")
	}

	// Apply defaults
	if opts.Color == "" {
		opts.Color = "0563C1"
	}
	if opts.Style == "" {
		opts.Style = StyleNormal
	}

	// Generate internal hyperlink XML (uses anchor instead of rId)
	hyperlinkXML := u.generateInternalHyperlinkXML(text, bookmarkName, opts)

	// Read document.xml
	docPath := filepath.Join(u.tempDir, "word", "document.xml")
	raw, err := os.ReadFile(docPath)
	if err != nil {
		return NewXMLParseError("document.xml", err)
	}

	// Insert hyperlink at specified position
	updated, err := u.insertHyperlinkAtPosition(raw, hyperlinkXML, opts)
	if err != nil {
		return fmt.Errorf("insert internal link: %w", err)
	}

	// Write updated document
	if err := atomicWriteFile(docPath, updated, 0o644); err != nil {
		return NewXMLWriteError("document.xml", err)
	}

	return nil
}

// addHyperlinkRelationship adds a hyperlink relationship to document.xml.rels
func (u *Updater) addHyperlinkRelationship(urlStr string) (string, error) {
	relsPath := filepath.Join(u.tempDir, "word", "_rels", "document.xml.rels")

	raw, err := os.ReadFile(relsPath)
	if err != nil {
		return "", fmt.Errorf("read relationships: %w", err)
	}

	content := string(raw)

	// Find next available relationship ID
	relID, err := getNextRelIDFromFile(relsPath)
	if err != nil {
		return "", fmt.Errorf("find next relationship id: %w", err)
	}

	// Create hyperlink relationship
	newRel := fmt.Sprintf(
		`<Relationship Id="%s" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="%s" TargetMode="External"/>`,
		relID,
		xmlEscape(urlStr),
	)

	// Insert before closing </Relationships>
	content = strings.Replace(content, "</Relationships>", newRel+"</Relationships>", 1)

	// Write updated relationships
	if err := atomicWriteFile(relsPath, []byte(content), 0o644); err != nil {
		return "", fmt.Errorf("write relationships: %w", err)
	}

	return relID, nil
}

// generateHyperlinkXML creates the XML for a hyperlink
func (u *Updater) generateHyperlinkXML(text, relID string, opts HyperlinkOptions) []byte {
	var buf strings.Builder

	buf.WriteString("<w:p>")

	// Add paragraph properties
	if opts.Style != "" {
		buf.WriteString("<w:pPr>")
		buf.WriteString(fmt.Sprintf(`<w:pStyle w:val="%s"/>`, xmlEscape(string(opts.Style))))
		buf.WriteString("</w:pPr>")
	}

	// Start hyperlink
	buf.WriteString(fmt.Sprintf(`<w:hyperlink r:id="%s"`, relID))
	if opts.Tooltip != "" || opts.ScreenTip != "" {
		tooltip := opts.Tooltip
		if tooltip == "" {
			tooltip = opts.ScreenTip
		}
		buf.WriteString(fmt.Sprintf(` w:tooltip="%s"`, xmlEscape(tooltip)))
	}
	buf.WriteString(">")

	// Add run with text
	buf.WriteString("<w:r>")
	buf.WriteString("<w:rPr>")

	// Add hyperlink style
	buf.WriteString(`<w:rStyle w:val="Hyperlink"/>`)

	// Add color
	if opts.Color != "" {
		buf.WriteString(fmt.Sprintf(`<w:color w:val="%s"/>`, xmlEscape(opts.Color)))
	}

	// Add underline
	if opts.Underline {
		buf.WriteString(`<w:u w:val="single"/>`)
	}

	buf.WriteString("</w:rPr>")
	buf.WriteString(fmt.Sprintf("<w:t>%s</w:t>", xmlEscape(text)))
	buf.WriteString("</w:r>")

	buf.WriteString("</w:hyperlink>")
	buf.WriteString("</w:p>")

	return []byte(buf.String())
}

// generateInternalHyperlinkXML creates XML for internal document links
func (u *Updater) generateInternalHyperlinkXML(text, bookmarkName string, opts HyperlinkOptions) []byte {
	var buf strings.Builder

	buf.WriteString("<w:p>")

	// Add paragraph properties
	if opts.Style != "" {
		buf.WriteString("<w:pPr>")
		buf.WriteString(fmt.Sprintf(`<w:pStyle w:val="%s"/>`, xmlEscape(string(opts.Style))))
		buf.WriteString("</w:pPr>")
	}

	// Start hyperlink with anchor (internal link)
	buf.WriteString(fmt.Sprintf(`<w:hyperlink w:anchor="%s"`, xmlEscape(bookmarkName)))
	if opts.Tooltip != "" || opts.ScreenTip != "" {
		tooltip := opts.Tooltip
		if tooltip == "" {
			tooltip = opts.ScreenTip
		}
		buf.WriteString(fmt.Sprintf(` w:tooltip="%s"`, xmlEscape(tooltip)))
	}
	buf.WriteString(">")

	// Add run with text
	buf.WriteString("<w:r>")
	buf.WriteString("<w:rPr>")

	// Add hyperlink style
	buf.WriteString(`<w:rStyle w:val="Hyperlink"/>`)

	// Add color
	if opts.Color != "" {
		buf.WriteString(fmt.Sprintf(`<w:color w:val="%s"/>`, xmlEscape(opts.Color)))
	}

	// Add underline
	if opts.Underline {
		buf.WriteString(`<w:u w:val="single"/>`)
	}

	buf.WriteString("</w:rPr>")
	buf.WriteString(fmt.Sprintf("<w:t>%s</w:t>", xmlEscape(text)))
	buf.WriteString("</w:r>")

	buf.WriteString("</w:hyperlink>")
	buf.WriteString("</w:p>")

	return []byte(buf.String())
}

// insertHyperlinkAtPosition inserts hyperlink at the specified position
func (u *Updater) insertHyperlinkAtPosition(docXML, hyperlinkXML []byte, opts HyperlinkOptions) ([]byte, error) {
	switch opts.Position {
	case PositionBeginning:
		return insertAtBodyStart(docXML, hyperlinkXML)
	case PositionEnd:
		return insertAtBodyEnd(docXML, hyperlinkXML)
	case PositionAfterText:
		if opts.Anchor == "" {
			return nil, NewValidationError("anchor", "anchor text required for PositionAfterText")
		}
		return insertAfterText(docXML, hyperlinkXML, opts.Anchor)
	case PositionBeforeText:
		if opts.Anchor == "" {
			return nil, NewValidationError("anchor", "anchor text required for PositionBeforeText")
		}
		return insertBeforeText(docXML, hyperlinkXML, opts.Anchor)
	default:
		return insertAtBodyEnd(docXML, hyperlinkXML)
	}
}

// defaultURLSchemes are the hyperlink schemes accepted without opt-in.
var defaultURLSchemes = map[string]bool{
	"http": true, "https": true, "mailto": true, "tel": true, "file": true,
}

// urlSchemePattern matches a URI scheme as defined by RFC 3986, with its colon.
var urlSchemePattern = regexp.MustCompile(`^([A-Za-z][A-Za-z0-9+.\-]*):`)

// AllowURLSchemes enables additional hyperlink schemes, such as "ftp", for this
// document. By default only http, https, mailto, tel and file are accepted.
// Never enable a scheme such as "javascript" for links from untrusted input.
func (u *Updater) AllowURLSchemes(schemes ...string) {
	if u == nil {
		return
	}
	if u.extraURLSchemes == nil {
		u.extraURLSchemes = make(map[string]bool)
	}
	for _, s := range schemes {
		u.extraURLSchemes[strings.ToLower(strings.TrimSuffix(s, ":"))] = true
	}
}

// checkURLScheme rejects links whose scheme is not allowed. Links without a
// scheme (relative and UNC paths) and Windows drive paths are files, so they pass.
func (u *Updater) checkURLScheme(link string) error {
	// Word ignores surrounding whitespace, and control characters could hide a scheme.
	trimmed := strings.TrimSpace(link)
	if strings.ContainsFunc(trimmed, unicode.IsControl) {
		return NewInvalidURLError(link)
	}

	m := urlSchemePattern.FindStringSubmatch(trimmed)
	if m == nil {
		// A colon in the first path segment would be read as a malformed scheme.
		if i := strings.IndexAny(trimmed, `:/\?#`); i >= 0 && trimmed[i] == ':' {
			return NewInvalidURLError(link)
		}
		return nil
	}

	scheme := strings.ToLower(m[1])
	if len(scheme) == 1 || defaultURLSchemes[scheme] || u.extraURLSchemes[scheme] {
		return nil
	}
	return NewURLSchemeError(link, scheme)
}

// checkRunURLs validates the links of inline runs.
func (u *Updater) checkRunURLs(runs []RunOptions) error {
	for _, run := range runs {
		if err := u.checkURLScheme(run.URL); err != nil {
			return err
		}
	}
	return nil
}

// validateURL checks that a link is a well-formed URL with a scheme.
func validateURL(urlStr string) error {
	parsedURL, err := url.Parse(urlStr)
	if err != nil || parsedURL.Scheme == "" {
		return NewInvalidURLError(urlStr)
	}
	return nil
}
