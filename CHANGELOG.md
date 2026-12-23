## [Unreleased]

### Fixed

- `conditional_format type: :cell` with an empty string or a single `"` as the value writes a valid rule. The formula was empty or an unclosed quote.
- `conditional_format type: :cell` and `data_validation type: :decimal` raise `ArgumentError` for NaN and infinity, which were written as the formulas `NaN` and `inf`.

## [1.3.0] - 2026-12-23

### Added

- `data_validation` types `:date` and `:time`, which take a `Date`, `DateTime` or `Time` with the usual `criteria:` (`:time` uses only the time of day), and `:custom`, which takes a formula: `type: :custom, value: "=ISNUMBER(A1)"`.

### Changed

- `default_row_height` raises `ArgumentError` for a height below 0.375 points. It is rounded to 0 pixels, and saving a sheet with such a height and an image, chart or comment never finished.

### Fixed

- A full temp directory in `memory: :constant` and `:low` mode raises `FastXlsx::Error` instead of ending the Ruby process, which `rescue` could not prevent. The same goes for any other panic in rust_xlsxwriter while it writes or saves. The workbook can't be used after that: writing to it or saving it raises `FastXlsx::Error` too.
- `page_breaks([0])` and `vertical_page_breaks([0])` do nothing instead of ending the process.
- Rows appended with `<<`, `append` or `concat` from several threads, or by a value's `to_s`, no longer replace each other. In `memory: :constant` and `:low` mode, `write` and `merge_range` raise if the row went to disk while their value was converted; the value was dropped.
- Ruby's garbage collector now takes the memory and temp files of a workbook into account. A process that made many exports could keep finished workbooks until it ran out of memory or disk space.
- A string with emoji (or other characters that count twice toward Excel's limit of 32,767) that is too long no longer leaves its row half written.

## [1.2.1] - 2026-12-17

### Fixed

Updated rust_xlsxwriter from 0.102 to 0.106. The fixes that affect fast_xlsx:

- Cell text that looks like rich string XML, such as `<r>abc</r>`, is escaped. It was written as is, and Excel could not open the file.
- `memory: :constant` and `:low`: rows with formats, heights or hidden flags are no longer duplicated or left out, and `group_rows` outline levels are written.
- A `save` that fails no longer leaves an empty file or truncates an existing one.
- A table, merged range or autofilter that is rejected for overlapping no longer leaves reserved cells that could cause a panic later.
- `:icon_set` conditional formats: `reverse: true`, `icons_only: true` and the rule types are now written correctly for the 3 stars, 3 triangles and 5 boxes icon sets.
- Literal `_xHHHH_` text in worksheet names, table headers, font names, formulas, rich strings, comments and headers is kept as is, and tabs and carriage returns in table headers are escaped.
- A formula that ends in an array constant, like `={1,2,3}`, keeps its closing brace.
- Escaped codes like `&&[Page]` in headers and footers stay literal text.
- `group_rows` and `group_columns` set the outline level correctly, also on rows and columns with no other settings.
- `autofit` is faster on sparse worksheets.

## [1.2.0] - 2026-11-19

Upgrading is recommended: 1.1.0 and earlier are affected by the issues under Security. A chart `title:`, `x_axis:`, `y_axis:` or series `name:` written as a cell reference String (`"Sheet1!$A$1"`) now raises; pass `FastXlsx::Formula.new("Sheet1!$A$1")` instead.

### Security

- `insert_image` raises `FastXlsx::Error` for an image that would be larger than a worksheet. The size comes from the image's own header, so a file of a few bytes could keep `save` and `to_xlsx` busy for minutes, and a `Timeout` could not interrupt it.
- Control characters (below U+0020 other than tab, newline and carriage return) now raise `ArgumentError` in worksheet names, table headers and `total_label:`, data validation titles and messages, `insert_image`'s `alt_text:`, `:text` conditional format values, `num_format:`, `font_name:`, URLs and `unprotect_range`'s `name:`. They were written into the file as is, and Excel could not open it. Cell text is not affected.
- A chart's `title:`, `x_axis:`, `y_axis:` and series `name:` are always text. A String such as `"Sheet1!A1"` or `"=(Sheet1!$A$1)"` was read as a cell reference or written as a formula; it now raises `ArgumentError`. To show a cell's content, pass a `FastXlsx::Formula`.
- A `:cell` conditional format value that starts and ends with a double quote and has another one inside (`'"x"&A2&"y"'`) is compared as that text, instead of continuing as formula text.

### Fixed

- `write` with a Hash format, and `conditional_format` called natively, keep their own copy of the format while the value is converted. The value's `to_s` (or another thread) could push the format out of the cache of Hash formats and let it be freed before it was used. No crash was reproduced.
- Updated rust_xlsxwriter to 0.102, which doubles a double quote in a `:text` conditional format value instead of ending the rule's formula there.

## [1.1.0] - 2026-11-03

### Added

- `Worksheet#embed_image` places an image in a cell, where it fits the cell and moves and sizes with it (Excel 365's "Place in Cell"; older Excel shows `#VALUE!`). It takes a path or an IO like `insert_image`, plus `alt_text:` and `format:`. It raises `FastXlsx::Error` in `memory: :constant` and `:low` mode, which rust_xlsxwriter does not support for embedded images.
- `conditional_format` types `:top` and `:bottom` (`value:` count, or a percentage with `percent: true`), `:average` (`criteria: :above`, `:below`, `:above_or_equal`, `:below_or_equal`, and `std_dev: 1..3`), `:duplicate`, `:unique`, `:blank`, `:not_blank`, `:error`, `:not_error`, and `:date` (`criteria: :yesterday`, `:today`, `:tomorrow`, `:last_7_days`, `:last_week`, `:this_week`, `:next_week`, `:last_month`, `:this_month`, `:next_month`).
- `conditional_format` type `:icon_set`, with `icons:` (e.g. `:three_arrows`, `:five_boxes`; default `:three_traffic_lights`), `reverse: true` and `icons_only: true`.
- Custom colors for data bars and color scales: `type: :data_bar, color: "#63BE7B"`, and `type: :color_scale, colors: [min, max]` or `[min, mid, max]`. `colors: 2` and `3` work as before. A data bar's `color:` sets both its fill and its border.

### Deprecated

- `colors:` on `conditional_format` `type: :data_bar` was always ignored; it now prints a warning and will raise `ArgumentError` in 2.0. Use `color:` for the bar color.

## [1.0.0] - 2026-10-18

The first stable release, with the same API as 0.8.1. From now on fast_xlsx follows Semantic Versioning: no breaking change before 2.0, and anything to be removed first prints a deprecation warning for at least one minor release.

### Fixed

- Updated rust_xlsxwriter to 0.100, which brings zip 9.0 (RUSTSEC-2026-0367, -0368 and -0369; those affect extracting archives, which fast_xlsx never does).
- In `memory: :constant` and `:low` mode, a temporary file that can't be created (e.g. an unwritable temp directory) raises `FastXlsx::Error` instead of crashing the process. The file is also created only when the first row is flushed, not by `add_worksheet`.

## [0.8.1] - 2026-10-03

### Fixed

- Rails' `ActiveSupport::TimeWithZone` (e.g. `created_at`) and other objects that act like a `Time` without being one were written as text; they are dates now.

### Changed

- Writing `Time` values is about 25% faster (read through Ruby's C API instead of method calls), and `Date` values a little faster.

## [0.8.0] - 2026-10-02

### Changed

- The API is frozen for 1.0: 0.8.x releases only fix bugs. The README states the deprecation policy.

### Added

- `write` and `merge_range` also take the format as `format:`, like `append` (positional still works).

## [0.7.0] - 2026-10-02

### Added

- A Hash of options works wherever a format goes (`write(0, 0, "x", { bold: true })`, `append(row, format: { bold: true })`, table columns, conditional formats, rich strings); equal Hashes share one format.
- `ws["B2"] = value` and `ws[row, col] = value` write a cell.
- `Format#to_h` (its options) and `Format#merge` (a new format with more options, from keywords, a Hash or another Format).
- Formats with the same options are `==`; `eql?` and `hash` follow `Hash#eql?` (so `10` and `10.0` differ there), letting formats serve as Hash keys. Options may have String keys (e.g. parsed from JSON or YAML); the same option as a String and a Symbol raises `ArgumentError`.
- `Workbook.new` and `Workbook#add_worksheet` yield the new object to a block.

### Changed

- A `Format` is frozen, and keeps frozen copies of its option values: one is shared wherever the same options are used.

### Fixed

- `Workbook.new { |wb| ... }` ignored its block.

## [0.6.0] - 2026-10-02

### Added

- `Worksheet#selection`, `#top_left_cell` (what is selected and scrolled to when the file opens), `#ignore_error` (turns off Excel's green-triangle warnings in a range) and `#unprotect_range` (a range users can edit on a protected sheet).
- `Worksheet#hide_rows`, `#hide_columns`, `#row_format` (default format for a row's cells) and `#default_row_height` (call it before `row_format`, `hide_rows` and `group_rows`, which copy the default into their rows; it raises otherwise).

### Fixed

- `nil` written with a format (e.g. a border, or a row format in `append`) writes a blank cell with that format; the format was dropped.

## [0.5.0] - 2026-10-01

### Added

- API documentation: every public method has YARD docs (shown on rubydoc.info).

### Changed

- Errors follow one rule (see the README): a row or column outside the sheet raises `RangeError` (row 1,048,576, column 16,384 or a row of more than 16,384 cells raised `FastXlsx::Error` or `ArgumentError`); a reversed range or single-cell merge raises `ArgumentError` (was `FastXlsx::Error`); a header or footer over 255 characters raises `FastXlsx::Error` like other text over Excel's limits (was `ArgumentError`); a negative or NaN image size, font size or margin raises `ArgumentError` (was written into the file or ignored); `zoom` converts numbers with `to_int` like other arguments (`zoom(150.9)` raised `TypeError`); `column_width` outside 0..255 and `row_height` outside 0..409 raise `ArgumentError` (a negative one hid the column or row).
- Date and time cells written with a format that has no `num_format` (e.g. `append(row, format: bold)`) get the default date format added, instead of showing as serial numbers. This applies to a cell's own format, a table column's and `column_format`'s; a format with a `num_format` is used as is.

## [0.4.0] - 2026-10-01

### Changed

- Dates and times written without a format now get `yyyy-mm-dd` (`Date`) or `yyyy-mm-dd hh:mm:ss` (`Time`, `DateTime`) instead of showing as serial numbers. A cell's own format, its table column's and `column_format` still win. Applying the format makes writing date-heavy data about 15% slower, the same as passing a date format yourself.

## [0.3.0] - 2026-10-01

### Changed

- `to_xlsx` and `save` release Ruby's global lock while building and compressing the file, so other threads (e.g. in Puma or Sidekiq) keep running. An interrupt (Ctrl-C, `Timeout`, `Thread#raise`) takes effect once the save finishes.
- Saving is 20-30% faster: files are compressed with zlib-rs instead of C zlib (which also drops the `libz-sys` dependency). Adding rows is about 15% faster from building with link-time optimisation.

### Added

- `write`, `write_comment`, `insert_image`, `insert_chart` and `freeze_panes` also take a cell reference such as `"B2"`. `write` is now native, which makes it about 15% faster.
- `Worksheet#zoom`, `#tab_color`, `#hide_gridlines`, `#activate`, `#hide`, and `#page_setup` (orientation, paper size, fit to pages, rows/columns repeated on every page, print area, printed gridlines).

### Fixed

- A `merge_range` that overlaps an earlier merge raises before writing anything; before, it also blanked the earlier merge's value.

## [0.2.0] - 2026-10-01

### Added

- Range methods (`autofilter`, `merge_range`, `conditional_format`, `data_validation`, `add_table`) also take an Excel reference (`"A1:D10"`) or rows and columns as Integers or Ranges (`0..9, 0..3`).
- `Workbook#define_name` for workbook-wide and sheet-scoped defined names.
- `Worksheet#group_rows` and `#group_columns` (outline groups, optionally collapsed); `group_rows` raises in `:constant` / `:low` mode.
- `Worksheet#protect(password:, allow:)` locks a sheet; `Format` options `locked: false` and `hidden: true` keep cells editable or hide formulas.

### Changed

- `column_width`, `column_format` and the other methods that take a Range raise `ArgumentError` for an empty, reversed or endless Range, or one that isn't Integers, instead of a `TypeError` or `RangeError`.

## [0.1.2] - 2026-09-30

### Fixed

- Values Excel cannot hold (a string over 32,767 characters, invalid UTF-8, a bad or over-long URL, more than 16,384 columns) raise before anything is written, instead of leaving the row half written.
- `merge_range` with such a value no longer leaves the range merged; its value also takes its table column's format.
- An unnamed worksheet takes the first free `SheetN` instead of a name that clashes with one given earlier (which failed only when saving).
- Cell values and formats are copied out of Ruby objects when a row is converted, so Ruby code run while converting (a `to_s`) cannot change or free them before they are written.
- Ruby code run while converting a value (a `to_s`, `jd`, ...) that touches the same workbook, or another thread writing to it, no longer deadlocks. A value that fails to convert leaves its row unwritten.
- In `:constant` / `:low` mode, `merge_range` and `add_table` on rows already written to disk raise `FastXlsx::Error` instead of being dropped; cells beside a tall merge can still be written.
- Table column formats apply to rows written after `add_table`.
- Invalid worksheet names raise without leaving an extra sheet behind; names that differ only in case raise at `add_worksheet`, not at save.
- Strings in other encodings (e.g. Windows-1252) are converted to UTF-8.
- `data_validation` lists accept numbers and other values (listed by `to_s`).
- Dates match Excel's 1900 date system (serials before 1900-03-01 were one too high); dates before 1900 raise `ArgumentError`.
- `Workbook#save` accepts a `Pathname`.

## [0.1.1] - 2026-09-30

### Fixed

- Precompiled (platform) gems failed to `require`: the extension was only looked up where a source install puts it, not in the per-Ruby-version directory that platform gems use. 0.1.0's platform gems cannot be loaded; upgrade to 0.1.1 (`bundle update fast_xlsx` if your lockfile has 0.1.0).

### Changed

- Releases now install and load the built platform gems on Linux, macOS and Windows with Ruby 3.3, 3.4 and 4.0 before publishing.

## [0.1.0] - 2026-09-30

First release: a fast `.xlsx` writer built on rust_xlsxwriter. Early API; it may still change before 1.0.

### Workbooks and worksheets

- `FastXlsx::Workbook.new(memory: :standard | :constant | :low)`: keep every cell in memory, or write finished rows to disk with strings inline (`:constant`) or in the shared string table (`:low`)
- `Workbook#add_worksheet`, `#worksheet(name)`, `#worksheets`, `#properties` (document properties), `#to_xlsx`, `#save`
- `Worksheet#<<`, `#append`, `#concat`, `#write` (all return the worksheet); writes to rows already on disk raise `FastXlsx::Error`
- Rows and columns are 0-based

### Cell values

- Numeric, String, Time, Date/DateTime, boolean and nil
- `FastXlsx::Formula`, `FastXlsx::URL` (optionally showing other text), `FastXlsx::RichString` (a format per text segment)

### Formatting

- `FastXlsx::Format`: fonts, colors, number formats, alignment, wrapping, rotation, indent, borders and underline styles; unknown options and invalid values raise `ArgumentError`
- One format per row or per cell in `append`; `Worksheet#column_format` for column defaults

### Layout and features

- `column_width`, `autofit` (keeps widths set explicitly), `row_height`, `freeze_panes`, `merge_range`, `autofilter`
- `conditional_format` (cell, text, formula, data bar, color scale), `data_validation` (lists, numbers, text length, messages)
- `add_table` (styles, total row, column totals), `insert_chart`, `insert_image` (path or IO, scale or pixel size), `write_comment`
- Printing: `page_header`, `page_footer`, `margins`, `page_breaks`, `vertical_page_breaks`
- Unknown options to the option-hash methods raise `ArgumentError`

### Packaging

- Precompiled gems for Linux (glibc and musl, x86_64 and aarch64, arm), macOS (arm64 and x86_64) and Windows (x64); requires CRuby 3.3+
