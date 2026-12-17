# Changelog

## Unreleased

- Write `_rels/.rels` and a new `docProps/app.xml` before the worksheets, so that Marcel (and Active Storage) detect large workbooks as XLSX instead of ZIP, and `file` keeps detecting them as XLSX (#81)

## 3.3.0 (2026-12-14)

- New `:date_format` and `:datetime_format` workbook options. Pass `:locale` to use Excel's built-in, locale-dependent date formats, or a custom number format code. The default is still ISO-8601 (#65)
- New `:freeze_rows` and `:freeze_columns` worksheet and workbook options, to freeze panes
- New `:auto_filter` worksheet and workbook option, to add filter buttons to the columns of the written rows
- New `:include_blanks` worksheet and workbook option, to write empty cells for `nil` values and empty strings (#63)
- New `:number_format` column option, to format numbers, dates and times in a column using an Excel format code (#41)
- New `:number_format` worksheet and workbook option, to format all numbers using an Excel format code (#48)
- New `Xlsxtream::Cell` to style individual cells with a font, fill or number format (#53)

## 3.2.0 (2025-01-08)

- New `:has_header_row` worksheet and workbook option, causing first row of spreadsheet to use bold, centred text
- Allow writing workbooks from a non-main Ractor (needs zip\_kit 6.3.6 or newer; before Ruby 3.4, write one in the main Ractor first, since zip\_kit autoloads its classes)

## 3.1.0 (2024-12-28)

- Escape strings that look like Excel escape sequences (#56)

## 3.0.0 (2024-12-28)

- Change dependency from zip\_tricks to zip\_kit (#57)
- Switch from Travis-CI to Github Actions (#58)
- Allow ZipKit streamer to be passed in as output destination (#59)
- Remove IO wrappers and leave just the ZIP output wrapper (#59)
- Ensure the gem can use the ZipKit Rails streaming helper for output (#59)
- Drop support for Ruby < 2.6.0 (required for zip\_kit gem)

## 2.4.0 (2020-06-27)

- Allow writing worksheets without a block using add\_worksheet (#42, #45)
- Deprecate calling add\_worksheet with a block, use write\_worksheet instead (#45)
- Relax rubyzip development dependency to allow current version (#46)

## 2.3.0 (2019-11-27)

- Speed up date / time conversion to OA format (#39)

## 2.2.0 (2019-11-27)

- Allow usage with zip\_tricks 5.x gem (#38)

## 2.1.0 (2018-07-21)

- New `:columns` option, allowing column widths to be specified (#25)
- Fix compatibility with `ruby --enable-frozen-string-literal` (#27)
- Support giving the worksheet name as an option to write\_worksheet (#28)

## 2.0.1 (2018-03-11)

- Rescue gracefully from invalid dates with auto-format (#22)
- Remove unused ZipTricksFibers IO wrapper (#24)

## 2.0.0 (2017-10-31)

- Replace RubyZip with ZipTricks as default compressor (#16)
- Drop support for Ruby < 2.1.0 (required for zip\_tricks gem)
- Deprecate :io\_wrapper option, you can now pass wrapper instances (#20)

## 1.3.2 (2017-10-30)

- Fix circular require in workbook
- Fix wrong escaping of extended Unicode characters

## 1.3.1 (2017-10-30)

- Restore stringio require in workbook

## 1.3.0 (2017-10-30)

- Drop rubyzip buffering workarounds, require rubyzip >= 1.2.0 (#17)
- Drop Ruby 1.9.1 compatibility (rubyzip 1.2 requires ruby >= 1.9.2)
- Refactor IO wrappers (#18)

## 1.2.0 (2017-10-30)

- Add support for customizing default font (#17)

## 1.1.0 (2017-10-23)

- Add support for boolean values (#13)

## 1.0.1 (2017-10-22)

- Fix writing unnamed worksheets with options

## 1.0.0 (2017-10-22)

- Don't close IO objects passed to Workbook constructor (#12)

## 0.3.1 (2017-10-22)

- Escape invalid XML 1.0 characters (#11)

## 0.3.0 (2017-07-12)

- Add support for auto-formatting (#8)

## 0.2.0 (2017-02-20)

- Ruby 2.4 compatibility
- Misc bug fixes

## 0.1.0 (2015-10-17)

- Initial release
