# Changelog

Notable changes to this project. Versions follow [Semantic Versioning](https://semver.org/).
For versions before 1.9.0, see the [release list](https://github.com/falcomza/go-docx/releases).

## [1.9.0] - 2026-12-25

### Security

- A crafted document can no longer make `UpdateChart` or `SetTextWatermark` modify files outside its temporary directory.
- Documents with more than 10,000 entries or 1 GiB of unpacked data, and chart workbooks over 256 MiB unpacked, are rejected.
- Links accept only `http`, `https`, `mailto`, `tel` and `file` by default, in both `InsertHyperlink` and `RunOptions.URL`.
- Option values such as colours, styles, number formats and custom properties are escaped when written to XML.
- `tools/extract_docx.go` no longer writes outside its output directory.

### Added

- `Updater.AllowURLSchemes` permits additional link schemes, for example `u.AllowURLSchemes("ftp")`.

### Changed

- **Go 1.27.5 or newer is required.**
- `ftp:` and other link schemes not listed above are rejected unless enabled.
- `UpdateChart` keeps the template's layout, colours and formatting instead of resetting them.
- `Save` needs permission to create files in the output folder. On Windows it fails if another program has the output file open.
- Callers that escaped option values themselves should stop, or the values will be escaped twice.
- `ReplaceText` no longer matches text split across a run that also holds a tab, break, image or field.

### Fixed

- `UpdateChart` lost bar direction, grouping, formatting and workbook cell links, and ignored `SeriesData.Color`.
- `UpdateChart` could overwrite an axis title when the chart had no title.
- A failed `Save` destroyed the existing file.
- `ReplaceText` and `ReplaceTextRegex` could delete images and line breaks, or damage XML tags.
- `DeleteImage` and `DeleteChart` deleted everything from the first paragraph up to the target.
- `DeleteParagraphs` could remove table cells next to an empty paragraph.
- `MaxReplacements` was ignored when `MatchCase` was set.
- `AppendTableRow` often cloned the header row instead of the last row.
- `$` in chart titles and categories was dropped or garbled.
- Comment initials were garbled for names with non-ASCII letters.

### Known issues

- In combined charts, `UpdateChart` updates only the first chart type.
- `UpdateChart` does not update Excel table definitions, so Excel may offer a repair when editing the data of a chart created in Word.
- Other open defects are listed in the [code review](docs/CODE_REVIEW_2026-12-25.md).

[1.9.0]: https://github.com/falcomza/go-docx/compare/v1.8.9...v1.9.0
