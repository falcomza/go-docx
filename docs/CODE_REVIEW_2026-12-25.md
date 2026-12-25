# Code review: go-docx (2026-12-25)

Scope: all non-test library code, plus `tools/extract_docx.go`. Baseline commit `a6ab12c`.
Line numbers were taken during the review and may have shifted slightly with the fixes.
"Reproduced" means a test demonstrated the defect on the original code.

## Summary

- Two ways for a crafted DOCX to make the library modify files outside its temporary
  directory, missing decompression limits, and a zip-slip in a developer tool: **fixed**.
- Several common calls silently destroyed document content (`ReplaceText`, `DeleteImage`,
  `DeleteChart`, `DeleteParagraphs`): **fixed**.
- `UpdateChart` lost chart layout, a failed `Save` destroyed the existing file, and links accepted any scheme: **fixed**.
- Five further reproduced defects are **open** because fixing them changes behaviour or needs checking in Word.
- There is no CI, and a fresh clone fails its own test suite. Fix this first.

## Toolchain and dependencies

- `go.mod`: 1.26.5 → **1.27.5**, the latest stable release. README and API docs updated.
- The module has **no third-party dependencies**, so there was nothing else to update.
- `govulncheck`: no vulnerabilities found.
- An exact patch version in `go.mod` forces every consumer to that toolchain or newer.
  Since this is a library, consider `go 1.26.0` plus a `toolchain go1.27.5` line.

## Fixed in the working tree

### Triggered by an untrusted document

| Severity | Finding | Location |
|---|---|---|
| High | **Path traversal through the chart workbook target.** `UpdateChart` followed `../../..` in `chartN.xml.rels` and rewrote the file it reached. The victim must exist and be a zip containing a worksheet, such as another user's `.xlsx`. The attacker picks the file; the content is the caller's chart data. Reproduced. | `chart_updater.go` |
| High | **Path traversal through the header target.** Same flaw in `SetTextWatermark`. The victim must exist and contain `<w:hdr`. Reproduced. | `watermark.go` |
| High | **Zip bomb limits were incomplete.** Each entry was capped at 256 MiB, but not the entry count or total size. Now 10,000 entries and 1 GiB. | `utils.go` |
| High | **Nested workbook read into memory without a limit**, bypassing the cap above. Now 256 MiB in total. | `excel_handler.go` |
| Medium | **Zip-slip in `tools/extract_docx.go`**: writes to any path. Developer tool only, but it is meant for inspecting suspicious files. | `tools/extract_docx.go` |
| Low | Extraction accepted Windows-special names (`file:stream`, `NUL`). Now checked with `filepath.IsLocal`. | `utils.go` |

### Triggered by caller arguments

| Severity | Finding |
|---|---|
| Medium | **XML injection** through unescaped options: table colours, borders and styles; chart axis, legend and language; hyperlink and bookmark style; date format; custom properties; and others. This also broke valid input: the number format `"$"#,##0` produced a malformed chart. Reproduced. |
| Medium | **`$` in values was expanded as a regex group.** The title `Cost $100 up` became `Cost  up`; chart categories were affected too. Reproduced. |

### Silent content loss or corruption

| Severity | Finding |
|---|---|
| Critical | `ReplaceText` and `ReplaceTextRegex` **deleted images, line breaks and other non-text runs** in paragraphs where runs were merged. Reproduced. |
| Critical | `DeleteImage` and `DeleteChart` **deleted everything from the first paragraph up to the target**. Reproduced. |
| High | `ReplaceText` could rewrite the tag instead of the text (replacing `t` produced `<w:new>`), giving an unreadable file. Reproduced. |
| High | `DeleteParagraphs` could remove table cells next to an empty paragraph. |
| Medium | `MaxReplacements` was ignored when `MatchCase` was set. Reproduced. |
| Medium | `AppendTableRow` often cloned the header row instead of the last row. Reproduced. |
| Low | Comment initials were garbled for names such as "Šimon". A new leading or trailing space was lost on replace. |

### Fixed in the second round

| Severity | Finding |
|---|---|
| High | **`UpdateChart` dropped `barDir` and `grouping`**, series colours and other formatting, and ignored `SeriesData.Color`. It now changes only the data and keeps everything else. It also restores the links to the workbook cells, and writes neither file if the update fails. Reproduced. |
| High | **A failed `Save` destroyed the existing file.** It now writes a temporary file next to the output and replaces the original only when complete. Reproduced. |
| Medium | **Links accepted any scheme, including `javascript:`.** Only `http`, `https`, `mailto`, `tel` and `file` are accepted by default, in `InsertHyperlink` and `RunOptions.URL`. Others need `AllowURLSchemes`. Reproduced. |
| Low | `UpdateChart` with a new chart title overwrote an axis title when the chart had no title. |

Regression tests: `security_regression_test.go`, `update_save_url_test.go`.

### Behaviour changes to be aware of

- Documents over 10,000 entries or 1 GiB unpacked, and chart workbooks over 256 MiB unpacked, are now rejected. These limits are not configurable yet.
- Option values are now escaped by the library. A caller that already escaped them will see double escaping.
- `MaxReplacements` now takes effect together with `MatchCase`.
- A placeholder split across a run that also holds a tab, break, image or field is no longer matched, because matching it required deleting that content.
- `ftp:` and other link schemes are now rejected unless enabled. `RunOptions.URL` was not checked at all before; relative, UNC and drive paths still work there.
- `file:` links stay allowed because they are in use. Links to a network share can leak Windows credentials, so do not build them from untrusted input.
- Updated charts keep the template's colours and formatting instead of being reset to defaults.
- `Save` needs permission to create files in the output folder, not only to write the file itself.
- On Windows, `Save` now fails if another program has the output file open, even only for reading. The old file stays intact.
- Deleting the only paragraph in a table cell leaves an empty paragraph, which Word requires.

## Open defects (reproduced, not changed)

| Priority | Finding | Location |
|---|---|---|
| 1 | **`SetHeader`/`SetFooter` add a second `sectPr`** when the existing one spans several lines. | `headerfooter.go:432` |
| 2 | **Opening a document can alter its text** if it uses an unusual namespace prefix: with prefix `p`, "step: go" became "stew: go". | `chart_updater.go:435` |
| 3 | `GetText` decodes entities wrongly: `&amp;lt;` becomes `<`, and `&#160;` is left as is. `xmlUnescape` already does this correctly. | `read.go:327` |
| 4 | `GetParagraphCount` also counts `pPr`, `pStyle`, `pgSz` and similar tags (5 instead of 1 in the test). | `delete.go:290` |
| 5 | `GetComments` hides comment 0, normally Word's first, and returns text undecoded. | `comment.go:297` |

Also measured: **anchor search is quadratic in paragraph length** (`extractParagraphPlainText`, `paragraph.go:769`).
One paragraph took 0.17 s with 8,000 runs and 0.65 s with 16,000, so a crafted document can use up CPU. A single forward scan fixes it.

Found by reading only, not reproduced:

- `SetPageLayout` replaces the whole section, dropping header and footer references (`breaks.go:248`).
- `evenAndOddHeaders` is written to `sectPr`, but belongs in `settings.xml` (`headerfooter.go:488`, `:521`).
- `SetHeader` always writes `header1`–`header3.xml`, overwriting a template's unrelated part with that name.
- Scatter charts use a category axis where two value axes are required (`chart.go:355`).
- Data label elements are out of schema order (`chart.go:1065`).
- `UpdateChart` updates only the first chart type in a combined chart, such as bars plus a line.
- `UpdateChart` changes only the first text run of a title, so a title with mixed formatting keeps leftover text.
- `UpdateChart` does not update Excel table definitions in the workbook, so Excel may offer a repair when you edit the data of a chart created in Word.
- Updating a chart flattens rich text in the workbook's shared strings (`excel_handler.go:253`).
- Nested tables are misread by every table index (`table_update.go:85`).
- `NewFromReader` buffers input to disk without a limit (`chart_updater.go:251`). Until there is an option, callers should wrap uploads in `http.MaxBytesReader`.

## Recommended improvements

1. **Add CI**: Linux and Windows, running `go test -race`, `go vet`, `staticcheck` and `govulncheck`.
2. **Repair the test suite.** `templates/docx_template.docx` was never committed: `.gitignore` excludes
   `templates/`, so its `!templates/docx_template.docx` exception has no effect. As a result 17 tests
   and subtests fail and 34 skip. Commit a template (use `templates/*` in `.gitignore`) or generate one.
3. **Add fuzz tests** for `NewFromBytes`, `ReplaceText` and `UpdateChart`, asserting that output stays well-formed.
4. **Move from regex and string search to an XML token scanner.** This is the root cause of most defects
   above. Start with one shared element finder that handles nesting and self-closing tags.
5. **Make operations atomic.** Failures such as a missing anchor leave orphaned media and relationships behind.
6. **Reduce file I/O.** Each call re-reads and rewrites `document.xml`. An in-memory package saved once
   would be faster and would remove the path traversal risk entirely.
7. **Tidy up**: `cover.out` is committed; `generateSectionPropertiesXML` is unused; the `ptCount` struct tags are
   invalid (`chart_xml.go:99`, `:111`); `resolveIconBytes` hides errors; BMP and TIFF are listed but cannot be decoded;
   `examples/example_lists.go` and `examples/test_minimal_props.go` fail `go vet`; `delete.go` is not gofmt-clean.
8. **Add `SECURITY.md`** covering untrusted input, limits and how to report issues.

## Suggested new features

| Feature | Value | Effort |
|---|---|---|
| Open options: `WithMaxSize`, `WithMaxEntries` | Lets services set their own limits | Small |
| `InsertImage` from bytes or `io.Reader` | No temporary files; matches `EmbeddedObjectOptions` | Small |
| `Sanitize()`: remove macros, external links, OLE objects and metadata | Safe handling of uploads | Medium |
| Template engine: `{{field}}`, repeating table rows, conditional blocks | The most common DOCX automation need | Medium |
| Accept or reject tracked changes; reply to and resolve comments | Completes the review features | Medium |
| `Validate()`: check relationships, content types and XML before saving | Catches corrupt output before Word does | Medium |
| Content controls (`w:sdt`): read and fill | Robust alternative to text placeholders | Medium |
| Merge or append documents | Frequently needed for reports | Large |
| Export to Markdown or HTML | Search, previews and LLM pipelines | Medium |

## Verification

- Repository tests: 537 pass / 17 fail / 34 skip before; 623 / 17 / 35 after. The same 17 fail, all for the missing template.
- With a synthetic template in a scratch copy, nothing fails: 601 pass before, 687 after.
- `TestSaveThroughSymlink` is skipped on this machine because creating symlinks needs extra Windows rights. Run it on Linux.
- Two tests of removed internal chart helpers were deleted.
- `go vet` on the library is clean. `staticcheck` reports only the three existing items under "Tidy up".
- Not done: opening generated files in Microsoft Word, and the race detector.
