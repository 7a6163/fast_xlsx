# frozen_string_literal: true

require "test_helper"
require "date"
require "fileutils"
require "pathname"
require "tmpdir"

class TestFastXlsx < Minitest::Test
  include XlsxHelpers

  def test_that_it_has_a_version_number
    refute_nil ::FastXlsx::VERSION
  end

  def test_numbers_are_written_as_numbers
    wb = FastXlsx::Workbook.new
    wb.add_worksheet << [1, 2.5, 10**12]

    assert_equal [[1, 2.5, 10**12]], rows(wb)
  end

  def test_strings_and_other_objects_are_written_as_text
    wb = FastXlsx::Workbook.new
    wb.add_worksheet << ["hi", :sym]

    assert_equal [%w[hi sym]], rows(wb)
  end

  # Data read from legacy CSVs is often in a non-UTF-8 encoding.
  def test_strings_in_other_encodings_are_converted_to_utf8
    wb = FastXlsx::Workbook.new
    wb.add_worksheet << ["caf\xE9".dup.force_encoding("ISO-8859-1"), "中文".encode("Big5"),
                         "日本".encode("Shift_JIS"), "plain".b]

    assert_equal [%w[café 中文 日本 plain]], rows(wb)
  end

  def test_binary_strings_with_non_ascii_bytes_raise
    ws = FastXlsx::Workbook.new.add_worksheet
    assert_raises(EncodingError) { ws << ["\xFF\xFE".b] }
  end

  def test_booleans_are_written_as_booleans
    wb = FastXlsx::Workbook.new
    wb.add_worksheet << [true, false]

    assert_equal [[true, false]], rows(wb)
  end

  def test_nil_leaves_the_cell_empty
    wb = FastXlsx::Workbook.new
    wb.add_worksheet << ["a", nil, "c"]

    assert_equal [["a", nil, "c"]], rows(wb)
  end

  # The numbers stored in row 1 of sheet 1, whatever their format.
  def serials(workbook)
    sheet_doc(workbook).css("sheetData row[r='1'] c v").map { |v| Float(v.text) }
  end

  # Without a number format, Excel would show a date as its serial number.
  def test_dates_and_times_get_a_default_format
    %i[standard constant].each do |memory|
      wb = FastXlsx::Workbook.new(memory: memory)
      wb.add_worksheet << [Date.new(2024, 2, 29), Time.utc(2024, 2, 29, 13, 30), DateTime.new(2024, 2, 29, 13, 30)]

      xlsx = open_xlsx(wb)
      assert_equal ["yyyy-mm-dd", "yyyy-mm-dd hh:mm:ss", "yyyy-mm-dd hh:mm:ss"],
                   (1..3).map { |col| xlsx.excelx_format(1, col) }, "memory: #{memory}"
      assert_equal Date.new(2024, 2, 29), xlsx.cell(1, 1)
    end
  end

  # The cell's own format, its table column's and its column's all win.
  def test_default_date_format_gives_way_to_other_formats
    hhmm = FastXlsx::Format.new(num_format: "hh:mm")
    dmy = FastXlsx::Format.new(num_format: "dd/mm/yyyy")
    wb = FastXlsx::Workbook.new
    ws = wb.add_worksheet
    ws.column_format(1, dmy)
    ws << [Time.utc(2024, 2, 29, 13, 30), Date.new(2024, 2, 29)]
    ws.write(1, 0, Time.utc(2024, 2, 29, 13, 30), hhmm)
    ws.add_table(3, 2, 5, 2, columns: [{ header: "When", format: hhmm }])
    ws.write(4, 2, Time.utc(2024, 2, 29, 13, 30))
    ws.merge_range("E1:F1", Date.new(2024, 2, 29))

    xlsx = open_xlsx(wb)
    assert_equal ["yyyy-mm-dd hh:mm:ss", "dd/mm/yyyy", "hh:mm", "hh:mm", "yyyy-mm-dd"],
                 [[1, 1], [1, 2], [2, 1], [5, 3], [1, 5]].map { |r, c| xlsx.excelx_format(r, c) }
  end

  # A format without a num_format keeps its look and gets the date format
  # added, wherever it comes from; one with a num_format is used as is.
  def test_date_cells_merge_the_date_format_into_formats_without_one
    bold = FastXlsx::Format.new(bold: true)
    wb = FastXlsx::Workbook.new
    ws = wb.add_worksheet
    ws.append(["Total", Date.new(2024, 2, 29), Time.utc(2024, 2, 29, 13, 30)], format: bold)
    ws.write(1, 0, Date.new(2024, 2, 29), FastXlsx::Format.new(bold: true, num_format: "dd/mm/yyyy"))
    ws.column_format(4, bold)
    ws.write(0, 4, Date.new(2024, 2, 29))
    ws.add_table(3, 6, 5, 6, columns: [{ header: "When", format: bold }])
    ws.write(4, 6, Time.utc(2024, 2, 29, 13, 30))

    xlsx = open_xlsx(wb)
    cells = [[1, 1], [1, 2], [1, 3], [2, 1], [1, 5], [5, 7]]
    assert_equal ["General", "yyyy-mm-dd", "yyyy-mm-dd hh:mm:ss", "dd/mm/yyyy", "yyyy-mm-dd", "yyyy-mm-dd hh:mm:ss"],
                 cells.map { |r, c| xlsx.excelx_format(r, c) }
    assert(cells.all? { |r, c| xlsx.font(r, c).bold? }, "every cell stays bold")
  end

  # A format on an empty cell (e.g. a border around a table) is kept; nil
  # without a format still writes nothing.
  def test_nil_with_a_format_writes_a_formatted_blank
    border = FastXlsx::Format.new(border: :thin)
    %i[standard constant].each do |memory|
      wb = FastXlsx::Workbook.new(memory: memory)
      ws = wb.add_worksheet
      ws.write(0, 0, nil, border)
      ws.append(["a", nil, "c"], format: border)
      ws.append([nil, "x", nil], format: [border, nil, nil])

      cells = sheet_doc(wb).css("sheetData c").map { |c| [c["r"], !c["s"].nil?] }
      assert_equal [["A1", true], ["A2", true], ["B2", true], ["C2", true], ["A3", true], ["B3", false]], cells,
                   "memory: #{memory}"
    end
  end

  # Rails' ActiveSupport::TimeWithZone isn't a Time subclass at the C level; it
  # delegates to one, as a SimpleDelegator does.
  def test_time_like_objects_are_written_as_dates
    require "delegate"
    wb = FastXlsx::Workbook.new
    wb.add_worksheet << [SimpleDelegator.new(Time.new(2000, 1, 1, 18, 0, 0, "+08:00"))]

    assert_equal [36_526.75], serials(wb) # 18:00 in its own offset
    assert_equal "yyyy-mm-dd hh:mm:ss", open_xlsx(wb).excelx_format(1, 1)
  end

  # Reading a Time can raise in Ruby (out of range, uninitialized, a zone
  # object's Ruby code); that must surface as an exception, row unwritten.
  def test_times_ruby_cannot_read_raise_cleanly
    wb = FastXlsx::Workbook.new
    ws = wb.add_worksheet
    assert_raises(ArgumentError, RangeError) { ws << ["a", Time.at(2**64)] }
    assert_raises(TypeError) { ws << ["b", Time.allocate] }
    zone = Object.new
    def zone.utc_to_local(_) = raise(IOError, "zone lookup failed")
    def zone.local_to_utc(time) = time
    assert_raises(IOError) { ws << ["c", Time.at(0, in: zone) + 1] }
    ws << ["z"]

    assert_equal [["z"]], rows(wb)
  end

  def test_time_keeps_its_fraction_of_a_second
    wb = FastXlsx::Workbook.new
    wb.add_worksheet << [Time.utc(2000, 1, 1, 12, 0, Rational(3, 4))]

    assert_in_delta 36_526.5 + (0.75 / 86_400), serials(wb).first, 1e-9
  end

  # Only something with both utc_offset and to_f is taken for a time.
  def test_an_object_with_to_f_alone_is_written_as_text
    measure = Object.new
    def measure.to_f = 2.5
    def measure.to_s = "2.5 kg"
    wb = FastXlsx::Workbook.new
    wb.add_worksheet << [measure]

    assert_equal [["2.5 kg"]], rows(wb)
  end

  def test_time_is_written_as_excel_serial_number
    wb = FastXlsx::Workbook.new
    wb.add_worksheet << [Time.utc(2000, 1, 1, 12)]

    # 2000-01-01 is serial 36526 in the 1900 date system; noon adds 0.5.
    assert_equal [36_526.5], serials(wb)
  end

  def test_time_uses_its_own_wall_clock_time
    wb = FastXlsx::Workbook.new
    wb.add_worksheet << [Time.new(2000, 1, 1, 18, 0, 0, "+08:00"), Time.new(2000, 1, 1, 6, 0, 0, "-05:00")]

    # 18:00 and 06:00 local, whatever their offsets from UTC.
    assert_equal [36_526.75, 36_526.25], serials(wb)
  end

  def test_date_is_written_as_excel_serial_number
    wb = FastXlsx::Workbook.new
    wb.add_worksheet << [Date.new(2000, 1, 1)]

    assert_equal [36_526], serials(wb)
  end

  # Excel's 1900 date system includes a non-existent 1900-02-29 (serial 60),
  # so real dates before 1900-03-01 are one serial lower.
  def test_dates_before_1900_03_01_match_excel_serials
    wb = FastXlsx::Workbook.new
    wb.add_worksheet << [Date.new(1900, 1, 1), Date.new(1900, 2, 28), Date.new(1900, 3, 1),
                         Time.utc(1900, 1, 1, 12), Time.utc(1900, 3, 1, 12)]

    assert_equal [1, 59, 61, 1.5, 61.5], serials(wb)
  end

  def test_dates_before_1900_raise
    ws = FastXlsx::Workbook.new.add_worksheet
    error = assert_raises(ArgumentError) { ws << [Date.new(1899, 12, 31)] }
    assert_includes error.message, "1900"
    assert_raises(ArgumentError) { ws << [Time.utc(1850, 6, 1)] }
  end

  def test_datetime_uses_its_own_wall_clock_time
    wb = FastXlsx::Workbook.new
    wb.add_worksheet << [DateTime.new(2000, 1, 1, 18, 0, 0, "+08:00")]

    # 18:00 local = 0.75 of a day, regardless of the +08:00 offset.
    assert_equal [36_526.75], serials(wb)
  end

  def test_formula_is_written_as_formula
    wb = FastXlsx::Workbook.new
    wb.add_worksheet << [1, 2, FastXlsx::Formula.new("SUM(A1:B1)")]

    assert_equal "SUM(A1:B1)", open_xlsx(wb).formula(1, 3)
  end

  def test_url_is_written_as_hyperlink
    wb = FastXlsx::Workbook.new
    wb.add_worksheet << [FastXlsx::URL.new("https://example.com/a")]

    xlsx = open_xlsx(wb)
    assert_equal "https://example.com/a", xlsx.hyperlink(1, 1)
    assert_equal "https://example.com/a", xlsx.cell(1, 1)
  end

  def test_url_can_display_other_text
    wb = FastXlsx::Workbook.new
    wb.add_worksheet << [FastXlsx::URL.new("https://example.com/report/42", text: "Q3 report")]

    xlsx = open_xlsx(wb)
    assert_equal "https://example.com/report/42", xlsx.hyperlink(1, 1)
    assert_equal "Q3 report", xlsx.cell(1, 1)
  end

  def test_write_applies_bold_format
    wb = FastXlsx::Workbook.new
    ws = wb.add_worksheet
    ws.write(0, 0, "bold", FastXlsx::Format.new(bold: true))
    ws.write(0, 1, "plain")

    xlsx = open_xlsx(wb)
    assert_predicate xlsx.font(1, 1), :bold?
    refute_predicate xlsx.font(1, 2), :bold?
  end

  def test_write_applies_italic_format
    wb = FastXlsx::Workbook.new
    wb.add_worksheet.write(0, 0, "x", FastXlsx::Format.new(italic: true))

    assert_predicate open_xlsx(wb).font(1, 1), :italic?
  end

  def test_write_applies_underline_format
    wb = FastXlsx::Workbook.new
    wb.add_worksheet.write(0, 0, "x", FastXlsx::Format.new(underline: true))

    assert_predicate open_xlsx(wb).font(1, 1), :underline?
  end

  def test_num_format_turns_serial_number_into_a_date
    wb = FastXlsx::Workbook.new
    wb.add_worksheet.write(0, 0, Date.new(2024, 2, 29), FastXlsx::Format.new(num_format: "yyyy-mm-dd"))

    xlsx = open_xlsx(wb)
    assert_equal "yyyy-mm-dd", xlsx.excelx_format(1, 1)
    assert_equal Date.new(2024, 2, 29), xlsx.cell(1, 1)
  end

  def test_append_applies_format_to_every_cell_and_advances
    wb = FastXlsx::Workbook.new
    ws = wb.add_worksheet
    ws.append(%w[id name], format: FastXlsx::Format.new(bold: true))
    ws << [1, "a"]

    xlsx = open_xlsx(wb)
    assert_equal [%w[id name], [1, "a"]], rows(wb)
    assert(xlsx.font(1, 1).bold? && xlsx.font(1, 2).bold?)
    refute_predicate xlsx.font(2, 1), :bold?
  end

  def test_column_width_for_single_column_and_range
    wb = FastXlsx::Workbook.new
    ws = wb.add_worksheet
    ws.column_width(0, 20)
    ws.column_width(2..3, 5)
    ws << %w[a b c d]

    widths = column_widths(wb)
    assert_in_delta 20, widths[1], 1
    assert_nil widths[2]
    assert_in_delta 5, widths[3], 1
    assert_in_delta 5, widths[4], 1
  end

  def test_autofit_widens_columns_to_their_content
    wb = FastXlsx::Workbook.new
    ws = wb.add_worksheet
    ws << ["a much longer piece of text than the default width", "x"]
    ws.autofit

    widths = column_widths(wb)
    assert_operator widths[1], :>, 30
    assert_operator widths[2], :<, widths[1]
  end

  def test_autofit_keeps_widths_set_explicitly
    wb = FastXlsx::Workbook.new
    ws = wb.add_worksheet
    ws << ["x" * 80, "y" * 80, "z" * 80]
    ws.column_width(0, 12)
    ws.column_width(2..2, 20)
    ws.autofit

    widths = column_widths(wb)
    assert_in_delta 12, widths[1], 1
    assert_operator widths[2], :>, 60
    assert_in_delta 20, widths[3], 1
  end

  def test_autofilter_covers_the_given_range
    wb = FastXlsx::Workbook.new
    ws = wb.add_worksheet
    ws.concat([%w[id name score], [1, "a", 9], [2, "b", 7]])
    ws.autofilter(0, 0, 2, 2)

    assert_match(/<autoFilter ref="A1:C3"/, sheet_xml(wb))
  end

  def test_font_size_and_name
    wb = FastXlsx::Workbook.new
    wb.add_worksheet.write(0, 0, "x", FastXlsx::Format.new(font_size: 14, font_name: "Arial"))

    style = cell_style(wb, "A1")
    assert_equal 14.0, style[:font_size]
    assert_equal "Arial", style[:font_name]
  end

  def test_font_and_background_colors_from_hex_string_or_integer
    wb = FastXlsx::Workbook.new
    wb.add_worksheet.write(0, 0, "x", FastXlsx::Format.new(font_color: "#FF0000", bg_color: 0x00FF00))

    style = cell_style(wb, "A1")
    assert_equal "FFFF0000", style[:font_color]
    assert_equal "FF00FF00", style[:bg_color]
  end

  def test_invalid_color_raises
    error = assert_raises(ArgumentError) { FastXlsx::Format.new(font_color: "red") }
    assert_includes error.message, "red"
    error = assert_raises(ArgumentError) { FastXlsx::Format.new(bg_color: "#12345") }
    assert_includes error.message, "#12345"
  end

  def test_horizontal_and_vertical_alignment
    wb = FastXlsx::Workbook.new
    ws = wb.add_worksheet
    ws.write(0, 0, "x", FastXlsx::Format.new(align: :center, valign: :top))
    ws.write(0, 1, "y", FastXlsx::Format.new(align: :right, valign: :center))

    assert_equal %w[center top], cell_style(wb, "A1").values_at(:align, :valign)
    assert_equal %w[right center], cell_style(wb, "B1").values_at(:align, :valign)
  end

  def test_invalid_alignment_raises
    error = assert_raises(ArgumentError) { FastXlsx::Format.new(align: :middle) }
    assert_includes error.message, "middle"
  end

  def test_text_wrap
    wb = FastXlsx::Workbook.new
    wb.add_worksheet.write(0, 0, "a\nb", FastXlsx::Format.new(text_wrap: true))

    assert cell_style(wb, "A1")[:text_wrap]
  end

  def test_border_on_all_sides
    wb = FastXlsx::Workbook.new
    wb.add_worksheet.write(0, 0, "x", FastXlsx::Format.new(border: :thin))

    assert_equal({ left: "thin", right: "thin", top: "thin", bottom: "thin" }, cell_style(wb, "A1")[:border])
  end

  def test_border_per_side
    wb = FastXlsx::Workbook.new
    wb.add_worksheet.write(0, 0, "x", FastXlsx::Format.new(border_bottom: :double, border_left: :dashed))

    assert_equal({ left: "dashed", right: nil, top: nil, bottom: "double" }, cell_style(wb, "A1")[:border])
  end

  def test_border_side_wins_over_border_regardless_of_order
    wb = FastXlsx::Workbook.new
    wb.add_worksheet.write(0, 0, "x", FastXlsx::Format.new(border_left: :thick, border: :thin))

    assert_equal({ left: "thick", right: "thin", top: "thin", bottom: "thin" }, cell_style(wb, "A1")[:border])
  end

  def test_invalid_border_raises
    error = assert_raises(ArgumentError) { FastXlsx::Format.new(border: :bold) }
    assert_includes error.message, "bold"
  end

  def test_append_accepts_one_format_per_cell
    wb = FastXlsx::Workbook.new
    bold = FastXlsx::Format.new(bold: true)
    wb.add_worksheet.append(["a", 1, "c"], format: [bold, nil])

    xlsx = open_xlsx(wb)
    assert_equal([true, false, false], (1..3).map { |c| xlsx.font(1, c).bold? })
    assert_equal [["a", 1, "c"]], rows(wb)
  end

  def test_column_format_applies_to_cells_written_without_a_format
    wb = FastXlsx::Workbook.new
    ws = wb.add_worksheet
    ws.column_format(1..2, FastXlsx::Format.new(num_format: "#,##0.00"))
    ws << ["a", 1234.5, 2]

    xlsx = open_xlsx(wb)
    assert_equal "General", xlsx.excelx_format(1, 1)
    assert_equal "#,##0.00", xlsx.excelx_format(1, 2)
    assert_equal "#,##0.00", xlsx.excelx_format(1, 3)
  end

  def sheet_protection(workbook)
    Nokogiri::XML(sheet_xml(workbook)).remove_namespaces!.at("sheetProtection")&.to_h
  end

  def test_protect_locks_the_sheet
    wb = FastXlsx::Workbook.new
    ws = wb.add_worksheet

    assert_same ws, ws.protect
    protection = sheet_protection(wb)
    assert_equal "1", protection["sheet"]
    assert_nil protection["password"]
    assert_nil protection["sort"] # not allowed
  end

  # In sheetProtection, "0" means the action is allowed.
  def test_protect_with_a_password_and_allowed_actions
    wb = FastXlsx::Workbook.new
    wb.add_worksheet.protect(password: "password", allow: %i[sort format_cells])

    protection = sheet_protection(wb)
    assert_equal "83AF", protection["password"] # Excel's hash of "password"
    assert_equal %w[0 0], protection.values_at("sort", "formatCells")
    assert_nil protection["insertRows"]
  end

  def test_protect_again_replaces_the_password_and_actions
    wb = FastXlsx::Workbook.new
    ws = wb.add_worksheet
    ws.protect(password: "password", allow: %i[sort])
    ws.protect

    protection = sheet_protection(wb)
    assert_nil protection["password"]
    assert_nil protection["sort"]
  end

  def test_empty_or_reversed_ranges_raise_argument_error
    ws = FastXlsx::Workbook.new.add_worksheet
    [5..2, 2...2].each do |range|
      error = assert_raises(ArgumentError) { ws.group_rows(range) }
      assert_match(/empty range/, error.message)
      assert_raises(ArgumentError) { ws.column_width(range, 10) }
    end
  end

  def test_protect_rejects_unknown_actions
    ws = FastXlsx::Workbook.new.add_worksheet
    error = assert_raises(ArgumentError) { ws.protect(allow: %i[sort fly]) }
    assert_match(/:fly/, error.message)
  end

  def test_format_locked_false_and_hidden_for_protected_sheets
    wb = FastXlsx::Workbook.new
    ws = wb.add_worksheet
    ws.write(0, 0, 1, FastXlsx::Format.new(locked: false))
    ws.write(0, 1, FastXlsx::Formula.new("1+1"), FastXlsx::Format.new(hidden: true))
    ws.write(0, 2, 2, FastXlsx::Format.new(locked: true, hidden: false))

    assert_equal [false, false], cell_style(wb, "A1").values_at(:locked, :hidden)
    assert_equal [true, true], cell_style(wb, "B1").values_at(:locked, :hidden)
    assert_equal [true, false], cell_style(wb, "C1").values_at(:locked, :hidden)
  end

  # Row number => [outlineLevel, hidden] for rows in sheet 1.
  def row_outlines(workbook)
    Nokogiri::XML(sheet_xml(workbook)).remove_namespaces!.css("sheetData row")
            .to_h { |row| [row["r"].to_i, [row["outlineLevel"], row["hidden"]]] }
  end

  def test_group_rows_nests_and_collapses
    wb = FastXlsx::Workbook.new
    ws = wb.add_worksheet
    ws.concat([[1], [2], [3], [4]])

    assert_same ws, ws.group_rows(1..2)
    ws.group_rows(2, collapsed: true)

    assert_equal({ 1 => [nil, nil], 2 => ["1", nil], 3 => %w[2 1], 4 => [nil, nil] }, row_outlines(wb))
  end

  def test_group_columns_collapses
    wb = FastXlsx::Workbook.new
    ws = wb.add_worksheet
    ws << [1, 2, 3, 4]

    assert_same ws, ws.group_columns(1..2, collapsed: true)
    cols = Nokogiri::XML(sheet_xml(wb)).remove_namespaces!.css("cols col")
    assert_includes cols.map { |c| c.to_h.values_at("min", "max", "outlineLevel", "hidden") }, %w[2 3 1 1]
  end

  # rust_xlsxwriter writes no outline levels for rows in these modes.
  def test_group_rows_raises_in_constant_and_low_memory_mode
    %i[constant low].each do |memory|
      ws = FastXlsx::Workbook.new(memory: memory).add_worksheet
      error = assert_raises(FastXlsx::Error) { ws.group_rows(1..2) }
      assert_match(/:standard/, error.message)
    end
  end

  def test_group_columns_works_in_constant_memory_mode
    wb = FastXlsx::Workbook.new(memory: :constant)
    ws = wb.add_worksheet
    ws.group_columns(1)
    ws << [0, 1]

    assert_equal "1", Nokogiri::XML(sheet_xml(wb)).remove_namespaces!.at("cols col[min='2']")["outlineLevel"]
  end

  def autofilter_ref(*range)
    wb = FastXlsx::Workbook.new
    assert_kind_of FastXlsx::Worksheet, wb.add_worksheet.autofilter(*range)
    Nokogiri::XML(sheet_xml(wb)).remove_namespaces!.at("autoFilter")["ref"]
  end

  # Four 0-based numbers, an Excel reference, or rows and columns as Integers or Ranges.
  def test_ranges_in_excel_or_ruby_style
    assert_equal "A1:D101", autofilter_ref(0, 0, 100, 3)
    assert_equal "A1:D101", autofilter_ref("A1:D101")
    assert_equal "A1:D101", autofilter_ref("$a$1:$d$101")
    assert_equal "A1:D101", autofilter_ref("D101:A1")
    assert_equal "A1:D101", autofilter_ref(0..100, 0..3)
    assert_equal "AA2", autofilter_ref("AA2")
    assert_equal "B3", autofilter_ref(2, 1)
  end

  def test_range_methods_take_every_range_style
    red = FastXlsx::Format.new(font_color: "#9C0006")
    wb = FastXlsx::Workbook.new
    ws = wb.add_worksheet
    ws.merge_range(0, 0..3, "Q3 report")
    ws.merge_range("A3:B3", 5, red)
    ws.conditional_format("B5:B100", type: :cell, criteria: :<, value: 0, format: red)
    ws.data_validation(4..99, 2, type: :whole_number, criteria: :>, value: 0)
    ws.add_table("E5:F7", columns: %w[A B])

    assert_equal %w[A1:D1 A3:B3], Nokogiri::XML(sheet_xml(wb)).remove_namespaces!.css("mergeCell").map { |m| m["ref"] }
    assert_equal [["Q3 report"], [], [5]], rows(wb).first(3).map(&:compact)
    assert_equal "B5:B100", conditional_formats(wb).first[:sqref]
    assert_equal "C5:C100", data_validations(wb).first[:sqref]
    assert_equal "E5:F7", table(wb)[:ref]
  end

  # As in 0.1.x, the four-number form truncates Floats.
  def test_ranges_accept_float_coordinates
    assert_equal "A1:B2", autofilter_ref(0.0, 0, 1.9, 1)
  end

  def test_range_errors_name_the_problem
    ws = FastXlsx::Workbook.new.add_worksheet
    error = assert_raises(ArgumentError) { ws.autofilter("K1") } # Kelvin sign, not K
    assert_match(/invalid cell range/, error.message)

    error = assert_raises(ArgumentError) { ws.autofilter(0, 0, 1) } # one number missing
    assert_match(/expected 0\b.*first_row, first_col, last_row, last_col/m, error.message)

    [[0.., 0..1], [0..2, "A".."C"]].each do |range|
      error = assert_raises(ArgumentError, range.inspect) { ws.autofilter(*range) }
      assert_match(/Range of Integers/, error.message)
    end
  end

  def test_single_cell_methods_take_an_excel_reference
    bold = FastXlsx::Format.new(bold: true)
    wb = FastXlsx::Workbook.new
    ws = wb.add_worksheet
    assert_same ws, ws.write("B2", 42)
    ws.write("$c$3", "x", bold)
    ws.write_comment("B2", "note", author: "Zac")
    ws.insert_image("D4", StringIO.new(PNG_1X1))
    ws.insert_chart("F2", type: :line, series: [{ values: "Sheet1!$B$2:$B$3" }])
    ws.freeze_panes("B2")

    assert_equal [nil, 42, nil], rows(wb)[1]
    assert_equal "x", rows(wb)[2][2]
    refute_nil sheet_doc(wb).at("c[r='C3']")["s"] # written with the format
    assert_equal({ "B2" => %w[Zac note] }, comments(wb))
    pane = sheet_doc(wb).at("pane")
    assert_equal %w[1 1], pane.to_h.values_at("xSplit", "ySplit")
    drawing = Zip::File.open_buffer(StringIO.new(wb.to_xlsx)).read("xl/drawings/drawing1.xml")
    anchors = Nokogiri::XML(drawing).remove_namespaces!.css("from").map { |f| [f.at("col").text, f.at("row").text] }
    assert_equal [%w[3 3], %w[5 1]], anchors.sort
  end

  def test_single_cell_reference_must_be_one_cell
    ws = FastXlsx::Workbook.new.add_worksheet
    error = assert_raises(ArgumentError) { ws.write("A1:B2", 1) }
    assert_match(/single cell/, error.message)
    assert_raises(ArgumentError) { ws.write("B2") } # value missing
    assert_raises(ArgumentError) { ws.write(0, 0) }
  end

  def test_invalid_range_references_raise
    ws = FastXlsx::Workbook.new.add_worksheet
    ["A0", "1A", "A1:", "", "A1:B2:C3", "A:A"].each do |ref|
      error = assert_raises(ArgumentError, ref) { ws.autofilter(ref) }
      assert_match(/cell range/, error.message, ref)
    end
    error = assert_raises(ArgumentError) { ws.autofilter(0..1) } # columns missing
    assert_match(/cell range/, error.message)
  end

  def test_hide_rows_and_columns
    %i[standard constant].each do |memory|
      wb = FastXlsx::Workbook.new(memory: memory)
      ws = wb.add_worksheet
      assert_same ws, ws.hide_rows(1..2)
      assert_same ws, ws.hide_columns(3)
      ws.concat([[0], [1], [2], [3]])
      assert_raises(FastXlsx::Error) { ws.hide_rows(0) } if memory == :constant # row 0 is on disk

      doc = sheet_doc(wb)
      hidden = doc.css("sheetData row").select { |r| r["hidden"] == "1" }.map { |r| r["r"] }
      assert_equal %w[2 3], hidden, "memory: #{memory}"
      assert_equal "1", doc.at("cols col[min='4']")["hidden"]
    end
  end

  # Cells written without a format take the row's; dates get its date variant.
  def test_row_format_applies_to_cells_written_without_one
    bold = FastXlsx::Format.new(bold: true)
    %i[standard constant].each do |memory|
      wb = FastXlsx::Workbook.new(memory: memory)
      ws = wb.add_worksheet
      assert_same ws, ws.row_format(1..2, bold)
      ws.concat([["head"], ["a", Date.new(2024, 2, 29)], ["b"]])

      xlsx = open_xlsx(wb)
      assert_equal [false, true, true, true], [[1, 1], [2, 1], [2, 2], [3, 1]].map { |r, c| xlsx.font(r, c).bold? },
                   "memory: #{memory}"
      assert_equal "yyyy-mm-dd", xlsx.excelx_format(2, 2)
    end
  end

  # A range running past the last row changes nothing.
  def test_row_ranges_past_the_sheet_change_nothing
    bold = FastXlsx::Format.new(bold: true)
    wb = FastXlsx::Workbook.new
    ws = wb.add_worksheet
    assert_raises(RangeError) { ws.hide_rows(1_048_574..1_048_577) }
    assert_raises(RangeError) { ws.hide_rows(1_048_574..1_048_576) } # just one row past
    assert_raises(RangeError) { ws.row_format(1_048_574..1_048_577, bold) }

    assert_empty sheet_doc(wb).css("sheetData row")
  end

  # rust_xlsxwriter copies the default height into a row when it first gets
  # options, so a later default would skip those rows.
  def test_default_row_height_must_come_before_other_row_settings
    bold = FastXlsx::Format.new(bold: true)
    assert_raises(ArgumentError) { FastXlsx::Workbook.new.add_worksheet.default_row_height(0) } # Excel ignores it
    [->(ws) { ws.hide_rows(2) }, ->(ws) { ws.row_format(2, bold) }, ->(ws) { ws.group_rows(2..3) },
     ->(ws) { ws.row_height(2, 0) }].each_with_index do |setting, i|
      ws = FastXlsx::Workbook.new.add_worksheet
      setting.call(ws)
      error = assert_raises(FastXlsx::Error, "case #{i}") { ws.default_row_height(20) }
      assert_match(/before/, error.message)
    end
  end

  # An explicit height is kept as is, so it can come first.
  def test_row_height_then_default_row_height
    wb = FastXlsx::Workbook.new
    ws = wb.add_worksheet
    ws.row_height(0, 30)
    ws.default_row_height(18)
    ws.concat([["a"], ["b"]])

    doc = sheet_doc(wb)
    # Row 1 keeps its 30; row 2 gets the default (heights are rounded to pixels).
    heights = doc.css("sheetData row").map { |r| Float(r["ht"]).round }
    assert_equal [30, 18], heights
    assert_in_delta 18, Float(doc.at("sheetFormatPr")["defaultRowHeight"]), 0.75
  end

  def test_default_row_height
    wb = FastXlsx::Workbook.new
    ws = wb.add_worksheet
    assert_same ws, ws.default_row_height(20)

    # Excel stores heights in whole pixels (0.75 points), so 20 becomes 20.25.
    assert_in_delta 20, Float(sheet_doc(wb).at("sheetFormatPr")["defaultRowHeight"]), 0.75
    assert_raises(ArgumentError) { ws.default_row_height(-1) }
  end

  # A height that rounds to 0 pixels made saving a sheet with a comment, image
  # or chart loop forever.
  def test_default_row_height_is_at_least_half_a_pixel
    wb = FastXlsx::Workbook.new
    ws = wb.add_worksheet
    assert_raises(ArgumentError) { ws.default_row_height(0.374) }
    ws.default_row_height(0.375)
    ws.write_comment(0, 0, "note")

    assert_in_delta 0.75, Float(sheet_doc(wb).at("sheetFormatPr")["defaultRowHeight"])
  end

  def test_selection_and_top_left_cell
    wb = FastXlsx::Workbook.new
    ws = wb.add_worksheet
    assert_same ws, ws.selection("B2:C3")
    assert_same ws, ws.top_left_cell(49, 0)

    doc = sheet_doc(wb)
    assert_equal "A50", doc.at("sheetView")["topLeftCell"]
    assert_equal %w[B2 B2:C3], doc.at("selection").to_h.values_at("activeCell", "sqref")
  end

  # Turns off Excel's green triangles, e.g. for codes stored as text.
  def test_ignore_error
    wb = FastXlsx::Workbook.new
    ws = wb.add_worksheet
    assert_same ws, ws.ignore_error("A1:A100", :number_stored_as_text)
    ws.ignore_error(0, 1, 99, 1, :formula_error)

    ignored = sheet_doc(wb).css("ignoredErrors ignoredError").map(&:to_h)
    assert_includes ignored, { "sqref" => "A1:A100", "numberStoredAsText" => "1" }
    assert_includes ignored, { "sqref" => "B1:B100", "evalError" => "1" }
    error = assert_raises(ArgumentError) { ws.ignore_error("C1", :typo) }
    assert_match(/:number_stored_as_text/, error.message)
    assert_raises(ArgumentError) { ws.ignore_error("C1") } # which error?
    assert_raises(FastXlsx::Error) { ws.ignore_error("A1:A100", :formula_error) } # one rule per range
  end

  def test_unprotect_range
    wb = FastXlsx::Workbook.new
    ws = wb.add_worksheet
    ws.protect
    assert_same ws, ws.unprotect_range("B2:D10", name: "Inputs", password: "password")

    range = sheet_doc(wb).at("protectedRanges protectedRange")
    assert_equal %w[B2:D10 Inputs 83AF], range.to_h.values_at("sqref", "name", "password")
  end

  def test_freeze_panes_freezes_rows_above_and_columns_left
    wb = FastXlsx::Workbook.new
    wb.add_worksheet.freeze_panes(1, 2)

    pane = sheet_xml(wb)[/<pane [^>]*>/]
    assert_match(/xSplit="2"/, pane)
    assert_match(/ySplit="1"/, pane)
    assert_match(/state="frozen"/, pane)
  end

  def test_merge_range_merges_cells_and_writes_the_value
    wb = FastXlsx::Workbook.new
    wb.add_worksheet.merge_range(0, 0, 0, 2, 1234, FastXlsx::Format.new(bold: true))

    assert_match(/<mergeCell ref="A1:C1"/, sheet_xml(wb))
    assert_equal 1234, open_xlsx(wb).cell(1, 1)
    assert_predicate open_xlsx(wb).font(1, 1), :bold?
  end

  def test_row_height
    wb = FastXlsx::Workbook.new
    ws = wb.add_worksheet
    ws.row_height(0, 30)
    ws << ["tall"]

    assert_match(/<row r="1"[^>]* ht="30" customHeight="1"/, sheet_xml(wb))
  end

  def test_header_and_footer_with_margin
    wb = FastXlsx::Workbook.new
    ws = wb.add_worksheet
    ws.page_header("&CPage &P of &N")
    ws.page_footer("&L&A", margin: 0.2)

    xml = Nokogiri::XML(sheet_xml(wb)).remove_namespaces!
    assert_equal ["&CPage &P of &N", "&L&A"], [xml.at("oddHeader").text, xml.at("oddFooter").text]
    assert_equal "0.2", xml.at("pageMargins")["footer"]
  end

  def test_margins_keeps_defaults_for_the_rest
    wb = FastXlsx::Workbook.new
    wb.add_worksheet.margins(left: 0.5, top: 1)

    margins = Nokogiri::XML(sheet_xml(wb)).remove_namespaces!.at("pageMargins")
    assert_equal %w[0.5 0.7 1 0.75], %w[left right top bottom].map { |side| margins[side] }
  end

  def test_page_breaks
    wb = FastXlsx::Workbook.new
    ws = wb.add_worksheet
    ws.page_breaks([20, 40])
    ws.vertical_page_breaks([5])

    xml = Nokogiri::XML(sheet_xml(wb)).remove_namespaces!
    assert_equal %w[20 40], xml.css("rowBreaks brk").map { |b| b["id"] }
    assert_equal %w[5], xml.css("colBreaks brk").map { |b| b["id"] }
  end

  # rust_xlsxwriter panicked on a list with nothing but 0, which ended the process.
  def test_a_page_break_before_the_first_row_or_column_does_nothing
    wb = FastXlsx::Workbook.new
    wb.add_worksheet.page_breaks([0]).vertical_page_breaks([0, 0])
    wb.add_worksheet.page_breaks([0, 5])

    first, second = [1, 2].map { |n| sheet_doc(wb, n) }
    assert_empty first.css("brk")
    assert_equal %w[5], second.css("brk").map { |b| b["id"] }
  end

  def test_worksheet_by_name_returns_the_same_worksheet
    wb = FastXlsx::Workbook.new
    data = wb.add_worksheet("Data")
    data << ["a"]
    wb.worksheet("Data") << ["b"]

    assert_same data, wb.worksheet("Data")
    assert_nil wb.worksheet("missing")
    assert_equal [["a"], ["b"]], rows(wb)
  end

  def test_worksheets_lists_sheets_with_their_names
    wb = FastXlsx::Workbook.new
    wb.add_worksheet
    wb.add_worksheet("Summary")

    assert_equal %w[Sheet1 Summary], wb.worksheets.map(&:name)
  end

  def test_strikeout_and_font_script
    wb = FastXlsx::Workbook.new
    ws = wb.add_worksheet
    ws.write(0, 0, "x", FastXlsx::Format.new(strikeout: true, font_script: :superscript))
    ws.write(0, 1, "y", FastXlsx::Format.new(font_script: :subscript))

    assert_equal [true, "superscript"], cell_style(wb, "A1").values_at(:strikeout, :script)
    assert_equal [false, "subscript"], cell_style(wb, "B1").values_at(:strikeout, :script)
  end

  def test_underline_styles
    wb = FastXlsx::Workbook.new
    ws = wb.add_worksheet
    ws.write(0, 0, "a", FastXlsx::Format.new(underline: :double))
    ws.write(0, 1, "b", FastXlsx::Format.new(underline: :single_accounting))
    ws.write(0, 2, "c", FastXlsx::Format.new(underline: true))

    assert_equal(%w[double singleAccounting single], %w[A1 B1 C1].map { |ref| cell_style(wb, ref)[:underline] })
  end

  def test_rotation_indent_and_shrink
    wb = FastXlsx::Workbook.new
    wb.add_worksheet.write(0, 0, "x", FastXlsx::Format.new(rotation: 45, indent: 2, shrink: true))

    assert_equal [45, 2, true], cell_style(wb, "A1").values_at(:rotation, :indent, :shrink)
  end

  def test_rotation_out_of_range_raises
    error = assert_raises(ArgumentError) { FastXlsx::Format.new(rotation: 120) }
    assert_includes error.message, "120"
  end

  def test_border_color
    wb = FastXlsx::Workbook.new
    wb.add_worksheet.write(0, 0, "x", FastXlsx::Format.new(border: :thin, border_color: "#FF0000"))

    assert_equal %w[FFFF0000] * 4, cell_style(wb, "A1")[:border_color].values
  end

  def test_conditional_format_cell_rule_with_format
    wb = FastXlsx::Workbook.new
    red = FastXlsx::Format.new(font_color: "#FF0000")
    wb.add_worksheet.conditional_format(0, 1, 9, 1, type: :cell, criteria: :<, value: 0, format: red)

    rule = conditional_formats(wb).first
    assert_equal ["B1:B10", "cellIs", "lessThan", ["0"], "FFFF0000"],
                 rule.values_at(:sqref, :type, :operator, :formulas, :font_color)
  end

  def test_conditional_format_cell_between_takes_two_values
    wb = FastXlsx::Workbook.new
    wb.add_worksheet.conditional_format(0, 0, 0, 0, type: :cell, criteria: :between, value: [1, 10],
                                                    format: FastXlsx::Format.new(bold: true))

    assert_equal ["between", %w[1 10]], conditional_formats(wb).first.values_at(:operator, :formulas)
  end

  def test_conditional_format_text_contains
    wb = FastXlsx::Workbook.new
    wb.add_worksheet.conditional_format(0, 0, 9, 0, type: :text, criteria: :contains, value: "error",
                                                    format: FastXlsx::Format.new(bold: true))

    assert_equal %w[containsText containsText error],
                 conditional_formats(wb).first.values_at(:type, :operator, :text)
  end

  def test_conditional_format_other_text_criteria
    {
      not_contains: %w[notContainsText notContains],
      begins_with: %w[beginsWith beginsWith],
      ends_with: %w[endsWith endsWith]
    }.each do |criteria, (type, operator)|
      wb = FastXlsx::Workbook.new
      wb.add_worksheet.conditional_format(0, 0, 9, 0, type: :text, criteria: criteria, value: "x",
                                                      format: FastXlsx::Format.new(bold: true))

      assert_equal [type, operator, "x"], conditional_formats(wb).first.values_at(:type, :operator, :text), criteria
    end
  end

  def test_conditional_format_formula
    wb = FastXlsx::Workbook.new
    wb.add_worksheet.conditional_format(0, 0, 9, 3, type: :formula, value: "=$D1>100",
                                                    format: FastXlsx::Format.new(bold: true))

    assert_equal ["A1:D10", "expression", ["$D1>100"]],
                 conditional_formats(wb).first.values_at(:sqref, :type, :formulas)
    assert_raises(TypeError) { wb.worksheets.first.conditional_format("A1", type: :formula, value: 1) }
  end

  def test_conditional_format_data_bar_and_color_scales
    wb = FastXlsx::Workbook.new
    ws = wb.add_worksheet
    ws.conditional_format(0, 0, 9, 0, type: :data_bar)
    ws.conditional_format(0, 1, 9, 1, type: :color_scale)
    ws.conditional_format(0, 2, 9, 2, type: :color_scale, colors: 2)

    rules = conditional_formats(wb)
    assert_equal(%w[dataBar colorScale colorScale], rules.map { |r| r[:type] })
    assert_equal([3, 2], rules.drop(1).map { |r| r[:stops] })
  end

  def test_conditional_format_icon_sets
    wb = FastXlsx::Workbook.new
    ws = wb.add_worksheet
    ws.conditional_format(0, 0, 9, 0, type: :icon_set)
    ws.conditional_format(0, 1, 9, 1, type: :icon_set, icons: :five_arrows, reverse: true, icons_only: true)
    ws.conditional_format(0, 2, 9, 2, type: :icon_set, icons: :four_red_to_black)

    rules = conditional_formats(wb)
    assert_equal(%w[iconSet iconSet iconSet], rules.map { |r| r[:type] })
    assert_equal [3, 5, 4], rules.map { |r| r[:stops] }
    assert_equal({}, rules[0][:icon_set]) # Excel's default, 3 traffic lights
    assert_equal({ "iconSet" => "5Arrows", "reverse" => "1", "showValue" => "0" }, rules[1][:icon_set])
    assert_equal({ "iconSet" => "4RedToBlack" }, rules[2][:icon_set])
  end

  def test_conditional_format_icon_set_options
    ws = FastXlsx::Workbook.new.add_worksheet
    error = assert_raises(ArgumentError) { ws.conditional_format("A1:A9", type: :icon_set, icons: :smileys) }
    assert_includes error.message, ":three_arrows"
    error = assert_raises(ArgumentError) { ws.conditional_format("A1:A9", type: :icon_set, format: { bold: true }) }
    assert_includes error.message, "format"
  end

  def test_conditional_format_custom_colors
    wb = FastXlsx::Workbook.new
    ws = wb.add_worksheet
    ws.conditional_format(0, 0, 9, 0, type: :data_bar, color: "#009933")
    ws.conditional_format(0, 1, 9, 1, type: :color_scale, colors: ["#F8696B", 0x63BE7B])
    ws.conditional_format(0, 2, 9, 2, type: :color_scale, colors: %w[#F8696B #FFEB84 #63BE7B])

    rules = conditional_formats(wb)
    assert_equal %w[FF009933], rules[0][:colors]
    assert_equal [2, %w[FFF8696B FF63BE7B]], rules[1].values_at(:stops, :colors)
    assert_equal [3, %w[FFF8696B FFFFEB84 FF63BE7B]], rules[2].values_at(:stops, :colors)
  end

  def test_conditional_format_custom_colors_are_checked
    ws = FastXlsx::Workbook.new.add_worksheet
    error = assert_raises(ArgumentError) { ws.conditional_format("A1:A9", type: :color_scale, colors: ["#FF0000"]) }
    assert_includes error.message, "2 or 3"
    assert_raises(ArgumentError) { ws.conditional_format("A1:A9", type: :color_scale, colors: []) }
    assert_raises(ArgumentError) { ws.conditional_format("A1:A9", type: :color_scale, colors: 4) }
    error = assert_raises(ArgumentError) { ws.conditional_format("A1:A9", type: :color_scale, colors: %w[red #00FF00]) }
    assert_includes error.message, "red"
    assert_raises(ArgumentError) { ws.conditional_format("A1:A9", type: :data_bar, color: "#12345") }
    assert_raises(ArgumentError) { ws.conditional_format("A1:A9", type: :color_scale, color: "#123456") }
    assert_raises(ArgumentError) { ws.conditional_format("A1:A9", type: :data_bar, color: 0x1000000) }
    assert_raises(TypeError) { ws.conditional_format("A1:A9", type: :data_bar, color: :red) }
    assert_raises(TypeError) { ws.conditional_format("A1:A9", type: :color_scale, colors: [nil, "#00FF00"]) }
    assert_raises(TypeError) { ws.conditional_format("A1:A9", type: :color_scale, colors: [1.5, 2.5, 3.5]) }
  end

  def test_conditional_format_icon_set_types
    {
      three_arrows: "3Arrows", three_arrows_gray: "3ArrowsGray", three_flags: "3Flags",
      three_traffic_lights: nil, three_traffic_lights_with_rim: "3TrafficLights2", three_signs: "3Signs",
      three_symbols_circled: "3Symbols", three_symbols: "3Symbols2", three_stars: "3Stars",
      three_triangles: "3Triangles", four_arrows: "4Arrows", four_arrows_gray: "4ArrowsGray",
      four_red_to_black: "4RedToBlack", four_histograms: "4Rating", four_traffic_lights: "4TrafficLights",
      five_arrows: "5Arrows", five_arrows_gray: "5ArrowsGray", five_histograms: "5Rating",
      five_quadrants: "5Quarters", five_boxes: "5Boxes"
    }.each do |icons, xml|
      wb = FastXlsx::Workbook.new
      wb.add_worksheet.conditional_format("A1:A9", type: :icon_set, icons: icons)
      icon_set = Nokogiri::XML(sheet_xml(wb)).remove_namespaces!.at("iconSet") # 3Stars etc. are only in the x14 extLst
      assert_equal xml ? { "iconSet" => xml } : {}, icon_set.attributes.transform_values(&:value), icons
    end
  end

  def test_conditional_format_icon_set_flags_must_be_booleans
    wb = FastXlsx::Workbook.new
    ws = wb.add_worksheet
    ws.conditional_format("A1:A9", type: :icon_set, reverse: false, icons_only: false)
    assert_equal({}, conditional_formats(wb).first[:icon_set])
    assert_raises(TypeError) { ws.conditional_format("A1:A9", type: :icon_set, reverse: 1) }
    assert_raises(TypeError) { ws.conditional_format("A1:A9", type: :icon_set, icons_only: "yes") }
  end

  def test_data_bar_colors_is_deprecated
    wb = FastXlsx::Workbook.new
    ws = wb.add_worksheet
    assert_output(nil, /colors: is ignored on :data_bar.*color:/) do
      ws.conditional_format("A1:A9", type: :data_bar, colors: ["#FF0000"])
    end
    assert_output(nil, "") { ws.conditional_format("A1:A9", type: :data_bar, color: "#FF0000") }
    assert_equal %w[dataBar dataBar], conditional_formats(wb).map { |r| r[:type] }
  end

  def test_conditional_format_top_and_bottom
    wb = FastXlsx::Workbook.new
    ws = wb.add_worksheet
    red = FastXlsx::Format.new(font_color: "#FF0000")
    ws.conditional_format(0, 0, 9, 0, type: :top, value: 3, format: red)
    ws.conditional_format(0, 1, 9, 1, type: :bottom, value: 20, percent: true, format: red)
    ws.conditional_format(0, 2, 9, 2, type: :top)

    rules = conditional_formats(wb)
    assert_equal(%w[top10] * 3, rules.map { |r| r[:type] })
    assert_equal "FFFF0000", rules[0][:font_color]
    assert_equal(
      [["3", nil, nil], %w[20 1 1], ["10", nil, nil]],
      rules.map { |r| r[:attrs].values_at("rank", "percent", "bottom") }
    )
  end

  def test_conditional_format_top_percent_and_bottom_rank
    wb = FastXlsx::Workbook.new
    ws = wb.add_worksheet
    ws.conditional_format("A1:A9", type: :top, value: 5, percent: true)
    ws.conditional_format("A1:A9", type: :bottom, value: 2)

    assert_equal([["5", "1", nil], ["2", nil, "1"]],
                 conditional_formats(wb).map { |r| r[:attrs].values_at("rank", "percent", "bottom") })
  end

  def test_conditional_format_top_rejects_rank_outside_excel_limits
    ws = FastXlsx::Workbook.new.add_worksheet
    [[0, false], [1001, false], [101, true]].each do |value, percent|
      assert_raises(ArgumentError, value.to_s) do
        ws.conditional_format("A1:A9", type: :top, value: value, percent: percent)
      end
    end
  end

  def test_conditional_format_average
    wb = FastXlsx::Workbook.new
    ws = wb.add_worksheet
    ws.conditional_format("A1:A9", type: :average)
    ws.conditional_format("A1:A9", type: :average, criteria: :below_or_equal)
    ws.conditional_format("A1:A9", type: :average, criteria: :below, std_dev: 2)

    rules = conditional_formats(wb)
    assert_equal(%w[aboveAverage] * 3, rules.map { |r| r[:type] })
    assert_equal(
      [[nil, nil, nil], ["0", "1", nil], ["0", nil, "2"]],
      rules.map { |r| r[:attrs].values_at("aboveAverage", "equalAverage", "stdDev") }
    )
  end

  def test_conditional_format_average_std_dev_one_and_three
    wb = FastXlsx::Workbook.new
    ws = wb.add_worksheet
    ws.conditional_format("A1:A9", type: :average, std_dev: 1)
    ws.conditional_format("A1:A9", type: :average, criteria: :below, std_dev: 3)

    attrs = conditional_formats(wb).map { |r| r[:attrs].values_at("aboveAverage", "stdDev") }
    assert_equal [[nil, "1"], %w[0 3]], attrs
    assert_raises(ArgumentError) { ws.conditional_format("A1:A9", type: :average, criteria: :sideways) }
  end

  def test_conditional_format_average_std_dev_needs_above_or_below
    ws = FastXlsx::Workbook.new.add_worksheet
    assert_raises(ArgumentError) { ws.conditional_format("A1:A9", type: :average, std_dev: 4) }
    assert_raises(ArgumentError) do
      ws.conditional_format("A1:A9", type: :average, criteria: :above_or_equal, std_dev: 1)
    end
  end

  def test_conditional_format_duplicates_blanks_and_errors
    wb = FastXlsx::Workbook.new
    ws = wb.add_worksheet
    red = FastXlsx::Format.new(font_color: "#FF0000")
    types = %i[duplicate unique blank not_blank error not_error]
    types.each { |type| ws.conditional_format("A1:A9", type: type, format: red) }

    rules = conditional_formats(wb)
    assert_equal %w[duplicateValues uniqueValues containsBlanks notContainsBlanks containsErrors notContainsErrors],
                 rules.map { |r| r[:type] }
    assert_equal(["FFFF0000"] * 6, rules.map { |r| r[:font_color] })
  end

  def test_conditional_format_date_periods
    periods = {
      yesterday: "yesterday", today: "today", tomorrow: "tomorrow", last_7_days: "last7Days",
      last_week: "lastWeek", this_week: "thisWeek", next_week: "nextWeek",
      last_month: "lastMonth", this_month: "thisMonth", next_month: "nextMonth"
    }
    wb = FastXlsx::Workbook.new
    ws = wb.add_worksheet
    periods.each_key do |period|
      ws.conditional_format("A1:A9", type: :date, criteria: period, format: FastXlsx::Format.new(bold: true))
    end

    rules = conditional_formats(wb)
    assert_equal(%w[timePeriod] * 10, rules.map { |r| r[:type] })
    assert_equal(periods.values, rules.map { |r| r[:attrs]["timePeriod"] })
    assert_raises(ArgumentError) { ws.conditional_format("A1:A9", type: :date, criteria: :someday) }
  end

  def test_conditional_format_new_types_reject_options_they_do_not_use
    ws = FastXlsx::Workbook.new.add_worksheet
    {
      top: { criteria: :above }, bottom: { std_dev: 1 }, average: { value: 3 }, duplicate: { value: 1 },
      unique: { criteria: :above }, blank: { colors: 2 }, not_blank: { percent: true },
      error: { value: 1 }, not_error: { criteria: :today }, date: { criteria: :today, value: 1 }
    }.each do |type, options|
      error = assert_raises(ArgumentError, type.to_s) { ws.conditional_format("A1:A9", type: type, **options) }
      assert_includes error.message, options.keys.last.to_s, type
    end
  end

  def test_conditional_format_percent_and_std_dev_only_where_used
    ws = FastXlsx::Workbook.new.add_worksheet
    assert_raises(ArgumentError) { ws.conditional_format("A1:A9", type: :cell, criteria: :<, value: 0, percent: true) }
    assert_raises(ArgumentError) { ws.conditional_format("A1:A9", type: :data_bar, std_dev: 1) }
    # released types keep accepting options they ignore
    ws.conditional_format("A1:A9", type: :data_bar, value: 1, criteria: :<)
  end

  def test_conditional_format_top_value_must_be_a_whole_rank
    ws = FastXlsx::Workbook.new.add_worksheet
    [70_000, -1, 10.9].each do |value|
      error = assert_raises(ArgumentError, value.to_s) { ws.conditional_format("A1:A9", type: :top, value: value) }
      assert_includes error.message, "1..1000"
    end
    error = assert_raises(ArgumentError) { ws.conditional_format("A1:A9", type: :top, value: 1.5, percent: true) }
    assert_includes error.message, "1..100"
    assert_raises(TypeError) { ws.conditional_format("A1:A9", type: :top, value: "3") }
  end

  def test_conditional_format_std_dev_must_be_one_two_or_three
    ws = FastXlsx::Workbook.new.add_worksheet
    [300, -1, 1.5].each do |std_dev|
      error = assert_raises(ArgumentError, std_dev.to_s) do
        ws.conditional_format("A1:A9", type: :average, std_dev: std_dev)
      end
      assert_includes error.message, "use 1, 2 or 3"
    end
  end

  def test_conditional_format_rejects_unknown_type_and_criteria
    ws = FastXlsx::Workbook.new.add_worksheet
    error = assert_raises(ArgumentError) { ws.conditional_format(0, 0, 0, 0, type: :sparkle) }
    assert_includes error.message, "sparkle"
    error = assert_raises(ArgumentError) { ws.conditional_format(0, 0, 0, 0, type: :cell, criteria: :~, value: 1) }
    assert_includes error.message, "~"
  end

  def test_data_validation_list_of_strings
    wb = FastXlsx::Workbook.new
    wb.add_worksheet.data_validation(1, 2, 9, 2, type: :list, value: %w[Open Closed])

    assert_equal ["C2:C10", "list", '"Open,Closed"'], data_validations(wb).first.values_at(:sqref, :type, :formula1)
  end

  def test_data_validation_list_from_a_range
    wb = FastXlsx::Workbook.new
    wb.add_worksheet.data_validation(0, 0, 0, 0, type: :list, value: "=$Z$1:$Z$3")

    assert_equal %w[list $Z$1:$Z$3], data_validations(wb).first.values_at(:type, :formula1)
  end

  def test_data_validation_list_of_numbers_and_mixed_values
    wb = FastXlsx::Workbook.new
    ws = wb.add_worksheet
    ws.data_validation(0, 0, 0, 0, type: :list, value: [1, 2, 3])
    ws.data_validation(0, 1, 0, 1, type: :list, value: [1.5, "N/A", :other])

    assert_equal ['"1,2,3"', '"1.5,N/A,other"'], data_validations(wb).map { |dv| dv[:formula1] }
  end

  def test_data_validation_number_rules
    wb = FastXlsx::Workbook.new
    ws = wb.add_worksheet
    ws.data_validation(0, 0, 0, 0, type: :whole_number, criteria: :between, value: [1, 10])
    ws.data_validation(0, 1, 0, 1, type: :decimal, criteria: :>=, value: 0.5)
    ws.data_validation(0, 2, 0, 2, type: :text_length, criteria: :<=, value: 50)

    assert_equal([
                   ["whole", nil, "1", "10"],
                   ["decimal", "greaterThanOrEqual", "0.5", nil],
                   ["textLength", "lessThanOrEqual", "50", nil]
                 ], data_validations(wb).map { |dv| dv.values_at(:type, :operator, :formula1, :formula2) })
  end

  def test_data_validation_date_rule
    wb = FastXlsx::Workbook.new
    wb.add_worksheet.data_validation(0, 0, 0, 0, type: :date, criteria: :between,
                                                 value: [Date.new(2026, 1, 1), Date.new(2026, 12, 31)])

    assert_equal [%w[date 46023 46387]], data_validations(wb).map { |dv| dv.values_at(:type, :formula1, :formula2) }
  end

  def test_data_validation_time_rule_uses_the_time_of_day
    wb = FastXlsx::Workbook.new
    wb.add_worksheet.data_validation(0, 0, 0, 0, type: :time, criteria: :between,
                                                 value: [Time.new(2026, 5, 1, 9, 0, 0), Time.new(2030, 1, 1, 18, 0, 0)])

    assert_equal [%w[time 0.375 0.75]], data_validations(wb).map { |dv| dv.values_at(:type, :formula1, :formula2) }
  end

  def test_data_validation_date_rejects_a_non_date
    ws = FastXlsx::Workbook.new.add_worksheet
    error = assert_raises(TypeError) { ws.data_validation(0, 0, 0, 0, type: :date, criteria: :>, value: "2026-01-01") }
    assert_includes error.message, "2026-01-01"
  end

  def test_data_validation_custom_formula
    wb = FastXlsx::Workbook.new
    wb.add_worksheet.data_validation(0, 0, 9, 0, type: :custom, value: "=ISNUMBER(A1)")

    assert_equal [["A1:A10", "custom", "ISNUMBER(A1)"]],
                 data_validations(wb).map { |dv| dv.values_at(:sqref, :type, :formula1) }
  end

  def test_data_validation_messages
    wb = FastXlsx::Workbook.new
    wb.add_worksheet.data_validation(0, 0, 0, 0, type: :list, value: %w[Y N],
                                                 input_title: "Pick", input_message: "Y or N",
                                                 error_title: "Oops", error_message: "Only Y or N")

    assert_equal ["Pick", "Y or N", "Oops", "Only Y or N"],
                 data_validations(wb).first.values_at(:input_title, :input_message, :error_title, :error_message)
  end

  def test_data_validation_rejects_unknown_type
    ws = FastXlsx::Workbook.new.add_worksheet
    error = assert_raises(ArgumentError) { ws.data_validation(0, 0, 0, 0, type: :email) }
    assert_includes error.message, "email"
  end

  def test_write_comment_with_and_without_author
    wb = FastXlsx::Workbook.new
    ws = wb.add_worksheet
    ws.write_comment(0, 0, "Checked by finance", author: "Zac")
    ws.write_comment(2, 1, "Estimate")

    notes = comments(wb)
    assert_equal ["Zac", "Checked by finance"], notes["A1"]
    assert_equal "Estimate", notes["B3"].last
  end

  def test_insert_image_from_path
    Dir.mktmpdir do |dir|
      path = File.join(dir, "logo.png")
      File.binwrite(path, PNG_1X1)
      wb = FastXlsx::Workbook.new
      wb.add_worksheet.insert_image(2, 1, path)

      anchors, media = images(wb)
      assert_equal 1, media
      assert_equal [1, 2, 9525, 9525], anchors.first.values_at(:col, :row, :cx, :cy)
    end
  end

  def test_insert_image_from_io_with_scale_offset_and_alt_text
    wb = FastXlsx::Workbook.new
    wb.add_worksheet.insert_image(0, 0, StringIO.new(PNG_1X1), scale: 2, x_offset: 10, y_offset: 5,
                                                               alt_text: "Company logo")

    anchor = images(wb).first.first
    # 1 px = 9525 EMU at 96 DPI.
    assert_equal [19_050, 19_050, 95_250, 47_625, "Company logo"],
                 anchor.values_at(:cx, :cy, :col_off, :row_off, :alt_text)
  end

  def test_insert_image_with_pixel_width_and_height
    wb = FastXlsx::Workbook.new
    ws = wb.add_worksheet
    ws.insert_image(0, 0, StringIO.new(PNG_4X2), width: 40, height: 30)
    ws.insert_image(5, 0, StringIO.new(PNG_4X2), width: 20) # keeps the 2:1 aspect ratio
    ws.insert_image(10, 0, StringIO.new(PNG_4X2), height: 6)

    sizes = images(wb).first.map { |a| [a[:cx] / 9525, a[:cy] / 9525] }
    assert_equal [[40, 30], [20, 10], [12, 6]], sizes
  end

  def test_insert_image_rejects_scale_with_width_or_height
    ws = FastXlsx::Workbook.new.add_worksheet
    assert_raises(ArgumentError) { ws.insert_image(0, 0, StringIO.new(PNG_1X1), scale: 2, width: 40) }
  end

  def test_insert_image_rejects_non_image_data
    ws = FastXlsx::Workbook.new.add_worksheet
    assert_raises(FastXlsx::Error) { ws.insert_image(0, 0, StringIO.new("not an image")) }
  end

  def test_embed_image_from_path_and_io
    Dir.mktmpdir do |dir|
      path = File.join(dir, "logo.png")
      File.binwrite(path, PNG_1X1)
      wb = FastXlsx::Workbook.new
      ws = wb.add_worksheet
      assert_same ws, ws.embed_image(2, 1, path)
      ws.embed_image("D5", StringIO.new(PNG_4X2))

      embedded = embedded_images(wb)
      assert_equal %w[B3 D5], embedded[:cells].keys
      assert_equal 2, embedded[:media]
      assert_empty images(wb).first # in the cell, not in a drawing
    end
  end

  def test_embed_image_with_alt_text_and_format
    wb = FastXlsx::Workbook.new
    ws = wb.add_worksheet
    ws.embed_image(0, 0, StringIO.new(PNG_1X1), alt_text: "Company logo", format: { align: :center })
    ws.embed_image(1, 0, StringIO.new(PNG_4X2), format: FastXlsx::Format.new(bg_color: "#00FF00"))

    cells = embedded_images(wb)[:cells]
    assert_equal ["Company logo", nil], cells.values.map(&:last)
    assert_equal "center", cell_style(wb, "A1")[:align]
    assert_equal "FF00FF00", cell_style(wb, "A2")[:bg_color]
  end

  def test_embed_image_takes_its_table_column_format
    wb = FastXlsx::Workbook.new
    ws = wb.add_worksheet
    ws.add_table(0, 0, 3, 0, columns: [{ header: "Logo", format: { bg_color: "#00FF00" } }])
    ws.embed_image(1, 0, StringIO.new(PNG_1X1))

    assert_equal "FF00FF00", cell_style(wb, "A2")[:bg_color]
  end

  def test_embed_image_rejects_non_image_data_and_unknown_options
    ws = FastXlsx::Workbook.new.add_worksheet
    assert_raises(FastXlsx::Error) { ws.embed_image(0, 0, StringIO.new("not an image")) }
    error = assert_raises(ArgumentError) { ws.embed_image(0, 0, StringIO.new(PNG_1X1), scale: 2) }
    assert_includes error.message, "scale"
  end

  def test_append_goes_below_an_embedded_image
    wb = FastXlsx::Workbook.new
    ws = wb.add_worksheet
    ws.embed_image(0, 1, StringIO.new(PNG_1X1)) << %w[next]

    assert_equal %w[next], rows(wb).last.compact
  end

  # rust_xlsxwriter only numbers embedded images when saving, and panics when
  # it writes such a cell to disk earlier.
  def test_embed_image_is_refused_in_constant_and_low_memory
    %i[constant low].each do |memory|
      ws = FastXlsx::Workbook.new(memory: memory).add_worksheet
      error = assert_raises(FastXlsx::Error, memory.to_s) { ws.embed_image(0, 0, StringIO.new(PNG_1X1)) }
      assert_includes error.message, "memory"
    end
  end

  SALES = [%w[Month Sales], ["Jan", 10], ["Feb", 25], ["Mar", 18]].freeze
  SALES_SERIES = { name: "Sales", categories: "Sheet1!$A$2:$A$4", values: "Sheet1!$B$2:$B$4" }.freeze

  def test_insert_chart_places_a_column_chart_with_its_series
    wb = FastXlsx::Workbook.new
    ws = wb.add_worksheet.concat(SALES)
    ws.insert_chart(1, 3, type: :column, series: [SALES_SERIES], width: 600, height: 360)

    c = chart(wb)
    assert_equal %w[barChart col], c.values_at(:plot, :bar_dir)
    assert_equal [["Sales", "Sheet1!$A$2:$A$4", "Sheet1!$B$2:$B$4"]], c[:series]
    assert_equal [3, 1], c[:anchor]
    assert_equal [600, 360], c[:size]
  end

  def test_insert_chart_titles
    wb = FastXlsx::Workbook.new
    wb.add_worksheet.concat(SALES).insert_chart(0, 3, type: :line, series: [SALES_SERIES],
                                                      title: "Monthly sales", x_axis: "Month", y_axis: "Amount")

    c = chart(wb)
    assert_equal ["lineChart", "Monthly sales", %w[Month Amount]], c.values_at(:plot, :title, :axis_titles)
  end

  def test_insert_chart_types
    {
      bar: %w[barChart bar clustered], column_stacked: %w[barChart col stacked],
      pie: ["pieChart", nil, nil], area: ["areaChart", nil, "standard"]
    }.each do |type, expected|
      wb = FastXlsx::Workbook.new
      wb.add_worksheet.concat(SALES).insert_chart(0, 3, type: type, series: [SALES_SERIES])

      assert_equal expected, chart(wb).values_at(:plot, :bar_dir, :grouping), type
    end
  end

  def test_insert_chart_rejects_unknown_type_and_missing_series
    ws = FastXlsx::Workbook.new.add_worksheet
    error = assert_raises(ArgumentError) { ws.insert_chart(0, 0, type: :bubble_tea, series: [SALES_SERIES]) }
    assert_includes error.message, "bubble_tea"
    assert_raises(ArgumentError) { ws.insert_chart(0, 0, type: :column, series: []) }
  end

  def test_autofit_restores_widths_in_the_order_they_were_set
    wb = FastXlsx::Workbook.new
    ws = wb.add_worksheet
    ws << (["x" * 80] * 4)
    ws.column_width(0..3, 10)
    ws.column_width(1, 30)
    ws.column_width(0..3, 12) # the last call wins for column B too
    ws.autofit

    assert_in_delta 12, column_widths(wb)[2], 1
  end

  def test_url_constructor_forms
    assert_equal FastXlsx::URL.new("https://a"), FastXlsx::URL.new(url: "https://a")
    assert_equal FastXlsx::URL.new("https://a"), FastXlsx::URL["https://a"]
    assert_equal "5", FastXlsx::URL.new("https://a").with(text: 5).text
    assert_raises(ArgumentError) { FastXlsx::URL.new("https://a", "text", "extra") }
  end

  def test_properties_adds_to_earlier_calls
    wb = FastXlsx::Workbook.new
    wb.properties(title: "Q3")
    wb.properties(author: "Zac")
    wb.add_worksheet

    core = Nokogiri::XML(Zip::File.open_buffer(StringIO.new(wb.to_xlsx)).read("docProps/core.xml")).remove_namespaces!
    assert_equal %w[Q3 Zac], [core.at("title")&.text, core.at("creator")&.text]
  end

  def test_header_and_footer_over_255_characters_raise
    ws = FastXlsx::Workbook.new.add_worksheet
    assert_raises(FastXlsx::Error) { ws.page_header("x" * 256) } # text over Excel's limit, like cell text
    assert_raises(FastXlsx::Error) { ws.page_footer("x" * 256) }
    ws.page_header("&[Page]#{"x" * 253}") # &[Page] counts as &P, so this is 255
  end

  def test_rich_string_mixes_formats_in_one_cell
    wb = FastXlsx::Workbook.new
    bold = FastXlsx::Format.new(bold: true)
    italic = FastXlsx::Format.new(italic: true)
    wb.add_worksheet << ["plain", FastXlsx::RichString.new(["Total: ", bold], "1,234 ", ["(est.)", italic])]

    assert_equal "plain", rows(wb).first.first # roo renders the rich cell as HTML, so check the runs below
    assert_equal [["Total: ", true, false], ["1,234 ", false, false], ["(est.)", false, true]], rich_runs(wb)
  end

  def test_rich_string_takes_a_cell_format
    wb = FastXlsx::Workbook.new
    wb.add_worksheet.write(0, 0, FastXlsx::RichString.new(["a", FastXlsx::Format.new(bold: true)], "b"),
                           FastXlsx::Format.new(align: :center))

    assert_equal "center", cell_style(wb, "A1")[:align]
  end

  def test_rich_string_rejects_a_non_format_segment
    ws = FastXlsx::Workbook.new.add_worksheet
    assert_raises(TypeError) { ws << [FastXlsx::RichString.new(%w[text bold])] }
    assert_raises(ArgumentError) { FastXlsx::RichString.new }
  end

  def test_add_table_with_headers_and_style
    wb = FastXlsx::Workbook.new
    ws = wb.add_worksheet
    ws.write(1, 0, "North")
    ws.add_table(0, 0, 3, 1, columns: %w[Region Sales], style: :medium2)

    t = table(wb)
    assert_equal ["A1:B4", "TableStyleMedium2", true], t.values_at(:ref, :style, :autofilter)
    assert_equal [["Region", nil, nil], ["Sales", nil, nil]], t[:columns]
    assert_equal [%w[Region Sales], ["North", nil]], rows(wb).first(2)
  end

  def test_add_table_total_row
    wb = FastXlsx::Workbook.new
    ws = wb.add_worksheet
    ws.add_table(0, 0, 4, 1, total_row: true,
                             columns: [{ header: "Region", total_label: "Total" }, { header: "Sales", total: :sum }])

    t = table(wb)
    assert_equal ["A1:B5", 1], t.values_at(:ref, :totals)
    assert_equal [["Region", nil, "Total"], %w[Sales sum] + [nil]], t[:columns]
  end

  def test_add_table_name_and_options
    wb = FastXlsx::Workbook.new
    wb.add_worksheet.add_table(0, 0, 2, 0, columns: %w[A], name: "Sales", banded_rows: false, autofilter: false)

    assert_equal ["Sales", "0", false], table(wb).values_at(:name, :banded_rows, :autofilter)
  end

  def test_add_table_then_append_fills_the_table
    %i[standard constant low].each do |memory|
      wb = FastXlsx::Workbook.new(memory: memory)
      ws = wb.add_worksheet
      ws.add_table(0, 0, 2, 1, columns: %w[Region Sales])
      ws << ["North", 10] << ["South", 20]

      assert_equal [%w[Region Sales], ["North", 10], ["South", 20]], rows(wb), "memory: #{memory}"
    end
  end

  def test_table_column_format_applies_to_a_merged_value
    money = FastXlsx::Format.new(num_format: "#,##0.00")
    wb = FastXlsx::Workbook.new
    ws = wb.add_worksheet
    ws.add_table(0, 0, 5, 1, columns: ["Region", { header: "Sales", format: money }])
    ws.merge_range(1, 1, 2, 1, 1234.5)

    assert_equal "#,##0.00", open_xlsx(wb).excelx_format(2, 2)
  end

  def test_table_column_format_applies_to_rows_appended_later
    money = FastXlsx::Format.new(num_format: "#,##0.00")
    bold = FastXlsx::Format.new(bold: true)
    %i[standard constant].each do |memory|
      wb = FastXlsx::Workbook.new(memory: memory)
      ws = wb.add_worksheet
      ws.add_table(0, 0, 3, 1, columns: ["Region", { header: "Sales", format: money }])
      ws.concat([["North", 1.5], ["South", 2.5]])
      ws.append(["East", 3.5], format: bold) # an explicit format wins
      ws << ["outside", 4.5]                 # row 5 is below the table

      xlsx = open_xlsx(wb)
      assert_equal ["#,##0.00", "#,##0.00"], [xlsx.excelx_format(2, 2), xlsx.excelx_format(3, 2)], "memory: #{memory}"
      assert_equal "General", xlsx.excelx_format(4, 2), "memory: #{memory}"
      assert_equal "General", xlsx.excelx_format(5, 2), "memory: #{memory}"
    end
  end

  def test_table_column_format_skips_the_header_row
    money = FastXlsx::Format.new(num_format: "#,##0.00")
    wb = FastXlsx::Workbook.new
    ws = wb.add_worksheet
    ws.add_table(0, 0, 3, 1, columns: ["Region", { header: "Sales", format: money }])
    ws.write(0, 1, "Sales (USD)")

    assert_equal "General", open_xlsx(wb).excelx_format(1, 2)
  end

  def test_add_table_after_its_header_row_was_flushed_raises
    wb = FastXlsx::Workbook.new(memory: :constant)
    ws = wb.add_worksheet
    ws << ["x"] << ["y"] << ["z"]
    assert_raises(FastXlsx::Error) { ws.add_table(0, 0, 2, 0, columns: %w[A]) }
  end

  def test_add_table_validates_columns_style_and_options
    ws = FastXlsx::Workbook.new.add_worksheet
    error = assert_raises(ArgumentError) { ws.add_table(0, 0, 3, 2, columns: %w[A B]) }
    assert_includes error.message, "3"
    error = assert_raises(ArgumentError) { ws.add_table(0, 0, 3, 0, columns: %w[A], style: :medium99) }
    assert_includes error.message, "medium99"
    error = assert_raises(ArgumentError) { ws.add_table(0, 0, 3, 0, columns: [{ header: "A", totl: :sum }]) }
    assert_includes error.message, "totl"
  end

  def test_option_typos_raise_instead_of_being_ignored
    ws = FastXlsx::Workbook.new.add_worksheet
    png = -> { StringIO.new(PNG_1X1) }
    {
      "formt" => -> { ws.conditional_format(0, 0, 0, 0, type: :data_bar, formt: nil) },
      "error_msg" => -> { ws.data_validation(0, 0, 0, 0, type: :list, value: %w[a], error_msg: "x") },
      "scael" => -> { ws.insert_image(0, 0, png.call, scael: 2) },
      "titel" => -> { ws.insert_chart(0, 0, type: :line, series: [SALES_SERIES], titel: "x") },
      "valeus" => -> { ws.insert_chart(0, 0, type: :line, series: [{ values: "Sheet1!$B$2:$B$4", valeus: "x" }]) }
    }.each do |typo, call|
      error = assert_raises(ArgumentError, typo, &call)
      assert_includes error.message, typo
    end
  end

  def test_unknown_format_option_raises
    error = assert_raises(ArgumentError) { FastXlsx::Format.new(bolt: true) }
    assert_includes error.message, "bolt"
  end

  def test_append_continues_after_last_written_row
    wb = FastXlsx::Workbook.new
    ws = wb.add_worksheet
    ws.write(1, 0, "x")
    ws << ["a"] << ["b"]
    more = [["c"]]
    ws.concat(more)

    assert_equal [[nil], ["x"], ["a"], ["b"], ["c"]], rows(wb)
    assert_equal 5, ws.next_row
  end

  def test_write_places_value_at_row_and_column
    wb = FastXlsx::Workbook.new
    wb.add_worksheet.write(0, 2, "here")

    assert_equal "here", open_xlsx(wb).cell(1, 3)
  end

  def test_multiple_worksheets_keep_their_own_rows
    wb = FastXlsx::Workbook.new
    wb.add_worksheet("one") << [1]
    wb.add_worksheet("two") << [2]

    assert_equal %w[one two], open_xlsx(wb).sheets
    assert_equal [[1]], rows(wb, "one")
    assert_equal [[2]], rows(wb, "two")
  end

  # Cell values are converted with Ruby calls (to_s, jd, ...). If the workbook
  # lock were held during those calls, Ruby code touching the same workbook
  # would deadlock the process, so this runs in a child process with a timeout.
  def test_ruby_called_during_a_write_can_use_the_same_workbook
    script = <<~'RUBY'
      require "fast_xlsx"
      ws = FastXlsx::Workbook.new.add_worksheet
      label = Object.new
      label.define_singleton_method(:to_s) { "sheet #{ws.name}" }
      ws << [label]
      ws.write(1, 0, label)
      ws.merge_range(2, 0, 2, 1, label)
      print "ok"
    RUBY
    assert_script_prints_ok(script, "writing a value whose to_s reads the worksheet")
  end

  # While one thread saves (without Ruby's global lock), another writing to the
  # same workbook waits on its mutex holding that lock. Saving must release the
  # mutex before taking the lock back, or both wait forever.
  def test_writing_from_another_thread_while_saving_does_not_deadlock
    script = <<~'RUBY'
      require "fast_xlsx"
      wb = FastXlsx::Workbook.new
      ws = wb.add_worksheet
      ws.concat(Array.new(30_000) { |n| [n, "row #{n}"] })
      writer = Thread.new { 2_000.times { |n| ws.write(40_000 + n, 0, n) } }
      5.times { wb.to_xlsx }
      writer.join
      print "ok"
    RUBY
    assert_script_prints_ok(script, "writing from another thread while saving")
  end

  # Converting a value can run Ruby code that writes to the same sheet, directly
  # or by letting another thread run. The row to write to was chosen before
  # that, so one row replaced the other.
  def test_rows_appended_while_a_value_is_converted_are_kept
    %i[standard constant low].each do |memory|
      wb = FastXlsx::Workbook.new(memory: memory)
      ws = wb.add_worksheet
      ws << [value_that { ws << ["a"] }]
      ws.append([value_that { ws << ["b"] }])
      ws.concat([[value_that { ws << ["c"] }]])

      assert_equal [["a"], ["outer"], ["b"], ["outer"], ["c"], ["outer"]], rows(wb), memory
    end
  end

  def test_constant_memory_rejects_a_write_to_a_row_flushed_while_its_value_is_converted
    wb = FastXlsx::Workbook.new(memory: :constant)
    ws = wb.add_worksheet
    late = value_that { ws << ["a"] << ["b"] }

    assert_raises(FastXlsx::Error) { ws.write(0, 0, late) }
    assert_raises(FastXlsx::Error) { ws.merge_range(1, 0, 1, 1, value_that { ws << ["c"] << ["d"] }) }
    assert_equal [["a"], ["b"], ["c"], ["d"]], rows(wb)
  end

  def value_that(&block)
    Object.new.tap do |value|
      value.define_singleton_method(:to_s) do
        block.call
        "outer"
      end
    end
  end

  # rust_xlsxwriter panics when it can't write to its temp file, and a panic
  # ends the process. A file size limit stands in for a full disk.
  def test_a_full_temp_directory_raises_and_the_workbook_cannot_be_used_after
    skip "no file size limit on Windows" if Gem.win_platform?
    script = <<~'RUBY'
      require "fast_xlsx"
      trap("XFSZ", "IGNORE")
      Process.setrlimit(:FSIZE, 50_000)
      $stderr.reopen(File::NULL) # Rust reports the panic there
      expect = lambda do |message, &block|
        block.call
        abort "nothing raised, expected #{message}"
      rescue FastXlsx::Error => e
        abort "#{e.message}, expected #{message}" unless e.message.match?(message)
      end
      %i[constant low].each do |memory|
        wb = FastXlsx::Workbook.new(memory: memory)
        ws = wb.add_worksheet
        expect.(/File too large/) { 10_000.times { |n| ws << [n, n, n, n] } }
        [-> { ws << [1] }, -> { ws.write(20_000, 0, 1) }, -> { ws.name }, -> { ws.activate }, -> { wb.add_worksheet },
         -> { wb.define_name("A", "=1") }, -> { wb.properties(title: "t") }, -> { wb.to_xlsx }].each do |call|
          expect.(/can't be used/, &call)
        end
      end
      # The last rows are only written to the temp file when saving.
      ws = (wb = FastXlsx::Workbook.new(memory: :constant)).add_worksheet
      ws << ["x"]
      Process.setrlimit(:FSIZE, 0)
      expect.(/File too large/) { wb.to_xlsx }
      print "ok"
    RUBY
    assert_script_prints_ok(script, "writing to a full temp directory")
  end

  # Ruby doesn't see the memory (or temp files) of a workbook. Unless told, it
  # has no reason to collect the ones a process is done with.
  def test_cells_and_images_count_toward_the_next_gc
    ws = FastXlsx::Workbook.new.add_worksheet
    constant = FastXlsx::Workbook.new(memory: :constant).add_worksheet
    row = Array.new(100, 1)
    text = ["x" * 10_000]
    image = Tempfile.new(["logo", ".png"], binmode: true)
    image.write(XlsxHelpers::PNG_4X2, "\0" * 1_000_000)
    image.close

    assert_operator reported_bytes { 50.times { ws << row } }, :>=, 50 * 100 * 100
    assert_operator reported_bytes { 50.times { constant << row } }, :>=, 50 * 100 * 40
    assert_operator reported_bytes { 50.times { ws << text } }, :>=, 50 * 9_000
    assert_operator reported_bytes { 500.times { |n| ws.write(200, n, 1) } }, :>=, 500 * 100
    # Ruby counts the String the file is read into: the other half is the copy.
    assert_operator reported_bytes { ws.insert_image(0, 0, image.path) }, :>=, 1_500_000
    assert_operator reported_bytes { ws.embed_image(0, 0, image.path) }, :>=, 1_500_000
  end

  # A minor GC keeps this counter, so it shows what freeing the sheets took back.
  def test_a_freed_worksheet_no_longer_counts_toward_the_next_gc
    row = Array.new(100, 1)
    GC.start
    GC.disable
    20.times { FastXlsx::Workbook.new.add_worksheet.concat([row] * 50) } # 1 MB each
    before = GC.stat(:oldmalloc_increase_bytes)
    GC.start(full_mark: false)

    assert_operator before - GC.stat(:oldmalloc_increase_bytes), :>, 10_000_000
  ensure
    GC.enable
  end

  # Ruby frees a few KB of its own meanwhile, so compare with some room.
  def reported_bytes
    GC.start
    GC.disable
    before = GC.stat(:malloc_increase_bytes)
    yield
    GC.stat(:malloc_increase_bytes) - before
  ensure
    GC.enable
  end

  # Runs Ruby code that could deadlock in a child process, so a deadlock fails
  # the test instead of hanging the suite.
  def assert_script_prints_ok(script, what)
    reader, writer = IO.pipe
    pid = Process.spawn(RbConfig.ruby, "-I", File.expand_path("../lib", __dir__), "-e", script, out: writer)
    writer.close
    deadline = Time.now + 15
    sleep 0.1 until (done = Process.wait2(pid, Process::WNOHANG)) || Time.now > deadline
    unless done
      Process.kill(:KILL, pid)
      Process.wait(pid)
      flunk "deadlocked: #{what} did not finish in 15s"
    end
    assert_equal "ok", reader.read
  end

  def test_a_row_that_fails_midway_writes_nothing
    wb = FastXlsx::Workbook.new
    ws = wb.add_worksheet
    bad = Object.new
    def bad.to_s = raise(ArgumentError, "boom")
    assert_raises(ArgumentError) { ws << [4, 5, bad] }
    ws << [9]

    assert_equal [[9]], rows(wb)
  end

  # Values only rust_xlsxwriter rejects, or that fail late: the row must still
  # come out empty, not half written.
  def test_a_row_that_fails_to_write_leaves_no_cells
    {
      "string over 32,767 chars" => "x" * 40_000,
      "emoji, which count twice" => "\u{1F600}" * 20_000,
      "invalid UTF-8" => "caf\xE9".dup.force_encoding("UTF-8"),
      "URL over 2,083 chars" => FastXlsx::URL.new("https://example.com/#{"a" * 3000}")
    }.each do |label, bad|
      wb = FastXlsx::Workbook.new
      ws = wb.add_worksheet
      assert_raises(StandardError, label) { ws << ["a", "b", bad] }
      ws << ["z"]

      assert_equal [["z"]], rows(wb), label
    end
  end

  # The limit counts UTF-16 units, not bytes: "é" is 1 (2 bytes), an emoji 2.
  def test_strings_up_to_excels_limit_are_written
    longest = "é#{"x" * 32_766}" # 32,767 characters, 32,768 bytes
    multibyte = "é" * 20_000
    emoji = "\u{1F600}" * 16_383
    wb = FastXlsx::Workbook.new
    wb.add_worksheet << [longest, multibyte, emoji]

    assert_equal [[longest, multibyte, emoji]], rows(wb)
  end

  def test_a_row_with_more_columns_than_excel_allows_leaves_no_cells
    wb = FastXlsx::Workbook.new
    ws = wb.add_worksheet
    assert_raises(RangeError) { ws << Array.new(16_385, 1) } # a column outside the sheet
    ws << ["z"]

    assert_equal [["z"]], rows(wb)
  end

  def test_a_row_that_fails_to_write_leaves_no_hyperlink
    wb = FastXlsx::Workbook.new
    ws = wb.add_worksheet
    assert_raises(FastXlsx::Error) { ws << [FastXlsx::URL.new("https://example.com"), "x" * 40_000] }

    refute_match(/hyperlink/, sheet_xml(wb))
  end

  def test_an_invalid_merge_range_keeps_the_cell_already_there
    wb = FastXlsx::Workbook.new
    ws = wb.add_worksheet
    ws.write(0, 0, "keep")
    assert_raises(ArgumentError) { ws.merge_range(0, 0, 0, 0, "x") }

    assert_equal [["keep"]], rows(wb)
  end

  # A merge that fails must not push earlier rows to disk behind the
  # flushed-row check, or later writes to them would be dropped silently.
  def test_an_invalid_merge_range_does_not_flush_earlier_rows
    wb = FastXlsx::Workbook.new(memory: :constant)
    ws = wb.add_worksheet
    ws.write(0, 0, "a")
    assert_raises(ArgumentError) { ws.merge_range(5, 0, 4, 0, "x") } # reversed
    ws.write(0, 1, "b")

    assert_equal [%w[a b]], rows(wb)
  end

  # rust_xlsxwriter blanks the range before it notices the overlap, which
  # wiped the earlier merge's value.
  def test_overlapping_merge_raises_and_keeps_the_first_merge
    wb = FastXlsx::Workbook.new
    ws = wb.add_worksheet
    ws.merge_range("A1:B2", "first")
    ws.merge_range("C1:D1", "beside") # touching is fine

    error = assert_raises(FastXlsx::Error) { ws.merge_range("A1:D1", "second") }
    assert_match(/overlaps.*A1:B2/, error.message)
    assert_equal %w[A1:B2 C1:D1], sheet_doc(wb).css("mergeCell").map { |m| m["ref"] }
    assert_equal ["first", nil, "beside"], rows(wb)[0].first(3)
  end

  def test_merge_range_with_a_bad_value_leaves_no_merge
    %i[standard constant].each do |memory|
      wb = FastXlsx::Workbook.new(memory: memory)
      ws = wb.add_worksheet
      assert_raises(StandardError) { ws.merge_range(0, 0, 0, 2, "x" * 40_000) }
      ws.write(0, 0, "ok")

      refute_match(/mergeCell/, sheet_xml(wb), "memory: #{memory}")
      assert_equal [["ok"]], rows(wb), "memory: #{memory}"
    end
  end

  # Iterating a row must not dup it: dup'ing an Array longer than 3 elements
  # turns the caller's array into a shared root, one extra live object per row.
  def test_writing_rows_does_not_retain_ruby_objects
    rows = Array.new(10_000) { |i| [i, "s", i * 2, i * 3, i * 4] }
    {
      "<<" => ->(ws) { rows.each { |r| ws << r } },
      "concat" => ->(ws) { ws.concat(rows) }
    }.each do |name, write|
      ws = FastXlsx::Workbook.new(memory: :constant).add_worksheet
      GC.start
      before = GC.stat(:heap_live_slots)
      write.call(ws)
      GC.start

      assert_operator GC.stat(:heap_live_slots) - before, :<, 1_000, name
    end
  end

  def test_low_memory_uses_the_shared_string_table
    wb = FastXlsx::Workbook.new(memory: :low)
    wb.add_worksheet.concat(Array.new(1000) { |i| [i, %w[North South][i % 2]] })

    xml = sheet_xml(wb)
    assert_match(/<c r="B1" t="s">/, xml)
    refute_match(/inlineStr/, xml)
    assert_equal [999, "South"], rows(wb).last
  end

  def test_constant_memory_stores_strings_inline
    wb = FastXlsx::Workbook.new(memory: :constant)
    wb.add_worksheet << ["North"]

    assert_match(/<c r="A1" t="inlineStr">/, sheet_xml(wb))
  end

  def test_low_memory_rejects_writes_to_flushed_rows
    ws = FastXlsx::Workbook.new(memory: :low).add_worksheet
    ws << ["a"] << ["b"]
    assert_raises(FastXlsx::Error) { ws.write(0, 0, "late") }
  end

  def test_unknown_memory_mode_raises
    error = assert_raises(ArgumentError) { FastXlsx::Workbook.new(memory: :tiny) }
    assert_includes error.message, "tiny"
  end

  def test_old_memory_options_are_gone
    assert_raises(ArgumentError) { FastXlsx::Workbook.new(constant_memory: true) }
  end

  def test_write_returns_the_worksheet_for_chaining
    ws = FastXlsx::Workbook.new.add_worksheet
    assert_same ws, ws.write(0, 0, "a")
  end

  def test_set_prefixed_names_are_gone
    ws = FastXlsx::Workbook.new.add_worksheet
    %i[set_column_width set_column_format set_row_height set_page_breaks set_vertical_page_breaks
       set_header set_footer set_margins].each { |m| refute_respond_to ws, m }
    refute_respond_to FastXlsx::Workbook.new, :set_properties
  end

  def test_saving_twice_and_writing_after_save
    %i[standard constant low].each do |memory|
      wb = FastXlsx::Workbook.new(memory: memory)
      ws = wb.add_worksheet
      ws << ["a", 1]
      assert_equal rows(wb), rows(wb), "save twice, memory: #{memory}"
      ws << ["b", 2]
      assert_equal [["a", 1], ["b", 2]], rows(wb), "write after save, memory: #{memory}"
    end
  end

  def test_constant_memory_writes_all_rows
    wb = FastXlsx::Workbook.new(memory: :constant)
    wb.add_worksheet.concat(Array.new(1000) { |i| [i, "row #{i}"] })

    written = rows(wb)
    assert_equal 1000, written.size
    assert_equal [999, "row 999"], written.last
  end

  # The rows a tall merge spans are held back by rust_xlsxwriter, not yet on
  # disk, so cells beside the merge can still be written.
  def test_cells_beside_a_tall_merge_can_be_written
    %i[constant low].each do |memory|
      wb = FastXlsx::Workbook.new(memory: memory)
      ws = wb.add_worksheet
      ws.merge_range(0, 0, 2, 0, "Tall")
      ws.write(1, 1, "x").write(2, 1, "y")
      ws << ["after"]

      assert_equal [["Tall", nil], [nil, "x"], [nil, "y"], ["after", nil]], rows(wb), "memory: #{memory}"
      assert_match(/<mergeCell ref="A1:A3"/, sheet_xml(wb))
    end
  end

  def test_merge_range_over_flushed_rows_raises
    %i[constant low].each do |memory|
      ws = FastXlsx::Workbook.new(memory: memory).add_worksheet
      ws << ["a"] << ["b"] << ["c"]
      assert_raises(FastXlsx::Error, "memory: #{memory}") { ws.merge_range(0, 0, 0, 2, "Title") }
    end
  end

  def test_constant_memory_rejects_writes_to_flushed_rows
    wb = FastXlsx::Workbook.new(memory: :constant)
    ws = wb.add_worksheet
    ws << ["a"] << ["b"]

    assert_raises(FastXlsx::Error) { ws.write(0, 0, "late") }
  end

  def test_constant_memory_allows_writes_to_the_current_row
    wb = FastXlsx::Workbook.new(memory: :constant)
    ws = wb.add_worksheet
    ws << ["a"]
    ws.write(0, 1, "b")

    assert_equal [%w[a b]], rows(wb)
  end

  def test_invalid_sheet_name_raises
    wb = FastXlsx::Workbook.new
    assert_raises(FastXlsx::Error) { wb.add_worksheet("bad[name]") }
  end

  def test_invalid_sheet_name_leaves_no_sheet_behind
    %i[standard constant].each do |memory|
      wb = FastXlsx::Workbook.new(memory: memory)
      assert_raises(FastXlsx::Error) { wb.add_worksheet("x" * 40) }
      wb.add_worksheet("Good") << ["ok"]

      assert_equal %w[Good], open_xlsx(wb).sheets, "memory: #{memory}"
      assert_equal %w[Good], wb.worksheets.map(&:name)
    end
  end

  # An unnamed sheet takes the next free "SheetN", like Excel, instead of a
  # default name that clashes and fails only when saving.
  def test_unnamed_sheet_skips_names_already_taken
    wb = FastXlsx::Workbook.new
    wb.add_worksheet("Sheet2")
    first = wb.add_worksheet
    second = wb.add_worksheet

    assert_equal %w[Sheet2 Sheet1 Sheet3], [wb.worksheet("Sheet2").name, first.name, second.name]
    assert_equal %w[Sheet2 Sheet1 Sheet3], open_xlsx(wb).sheets
  end

  # Excel sheet names are case-insensitive; the clash should surface at
  # add_worksheet, not at save.
  def test_duplicate_sheet_name_raises_when_added
    wb = FastXlsx::Workbook.new
    wb.add_worksheet("Data")
    error = assert_raises(FastXlsx::Error) { wb.add_worksheet("data") }
    assert_includes error.message, "data"

    assert_equal %w[Data], open_xlsx(wb).sheets
  end

  def defined_names(workbook)
    zip = Zip::File.open_buffer(StringIO.new(workbook.to_xlsx))
    Nokogiri::XML(zip.read("xl/workbook.xml")).remove_namespaces!.css("definedName")
            .map { |n| [n["name"], n["localSheetId"], n.text] }
  end

  def test_define_name_for_the_workbook_and_for_one_sheet
    wb = FastXlsx::Workbook.new
    wb.add_worksheet("Data")

    assert_same wb, wb.define_name("Rate", "=0.96")
    wb.define_name("Data!Sales", "=Data!$A$1:$A$9")

    assert_equal [["Sales", "0", "Data!$A$1:$A$9"], ["Rate", nil, "0.96"]].sort, defined_names(wb).sort
  end

  def test_define_name_rejects_invalid_names
    wb = FastXlsx::Workbook.new
    ["has space", "A1", "!x"].each do |name|
      assert_raises(FastXlsx::Error, name) { wb.define_name(name, "=1") }
    end
  end

  # Both depend on what else the workbook holds by the time it is saved.
  def test_duplicate_or_unknown_sheet_names_raise_when_saving
    wb = FastXlsx::Workbook.new
    wb.add_worksheet
    wb.define_name("Rate", "=1").define_name("rate", "=2")
    assert_raises(FastXlsx::Error) { wb.to_xlsx }

    wb = FastXlsx::Workbook.new
    wb.add_worksheet
    wb.define_name("Nope!Rate", "=1")
    assert_raises(FastXlsx::Error) { wb.to_xlsx }
  end

  def workbook_xml(workbook)
    zip = Zip::File.open_buffer(StringIO.new(workbook.to_xlsx))
    Nokogiri::XML(zip.read("xl/workbook.xml")).remove_namespaces!
  end

  def sheet_doc(workbook, index = 1)
    Nokogiri::XML(sheet_xml(workbook, index)).remove_namespaces!
  end

  def test_sheet_view_settings
    wb = FastXlsx::Workbook.new
    ws = wb.add_worksheet

    assert_same ws, ws.zoom(150).tab_color("#C00000").hide_gridlines
    view = sheet_doc(wb).at("sheetView")
    assert_equal %w[150 0], [view["zoomScale"], view["showGridLines"]]
    assert_equal "FFC00000", sheet_doc(wb).at("sheetPr tabColor")["rgb"]
    assert_raises(ArgumentError) { ws.zoom(500) }
    assert_raises(ArgumentError) { ws.tab_color("red") }
  end

  def test_activate_opens_on_that_sheet_only
    wb = FastXlsx::Workbook.new
    first = wb.add_worksheet
    second = wb.add_worksheet
    third = wb.add_worksheet
    second.activate
    assert_same third, third.activate

    assert_equal "2", workbook_xml(wb).at("workbookView")["activeTab"]
    selected = (1..3).map { |i| sheet_doc(wb, i).at("sheetView")["tabSelected"] }
    assert_equal [nil, nil, "1"], selected # only one tab selected, so sheets aren't grouped
    assert_equal first, wb.worksheets.first
  end

  def test_hide_a_sheet
    wb = FastXlsx::Workbook.new
    wb.add_worksheet("Report")
    lookup = wb.add_worksheet("Lookup")

    assert_same lookup, lookup.hide
    states = workbook_xml(wb).css("sheets sheet").to_h { |s| [s["name"], s["state"]] }
    assert_equal({ "Report" => nil, "Lookup" => "hidden" }, states)
  end

  # Excel opens on the active sheet (the first one unless another is
  # activated), so it can't be hidden.
  def test_hiding_the_active_sheet_raises
    wb = FastXlsx::Workbook.new
    first = wb.add_worksheet
    second = wb.add_worksheet
    error = assert_raises(FastXlsx::Error) { first.hide }
    assert_match(/activate another/, error.message)

    second.activate
    first.hide
    assert_raises(FastXlsx::Error) { second.hide }
  end

  def test_page_setup
    wb = FastXlsx::Workbook.new
    ws = wb.add_worksheet("Report")

    assert_same ws, ws.page_setup(landscape: true, paper: :a4, fit_width: 1, repeat_rows: 0,
                                  repeat_columns: 0..1, print_area: "A1:D100", gridlines: true)
    doc = sheet_doc(wb)
    setup = doc.at("pageSetup")
    # fitToWidth is left out when it is Excel's default, 1.
    assert_equal ["landscape", "9", nil, "0"],
                 setup.to_h.values_at("orientation", "paperSize", "fitToWidth", "fitToHeight")
    assert_equal "1", doc.at("sheetPr pageSetUpPr")["fitToPage"]
    assert_equal "1", doc.at("printOptions")["gridLines"]
    names = defined_names(wb).to_h { |name, _, formula| [name, formula] }
    assert_equal "Report!$A:$B,Report!$1:$1", names["_xlnm.Print_Titles"]
    assert_equal "Report!$A$1:$D$100", names["_xlnm.Print_Area"]
  end

  def test_view_and_page_setup_reject_bad_numbers
    wb = FastXlsx::Workbook.new
    ws = wb.add_worksheet
    error = assert_raises(ArgumentError) { ws.page_setup(paper: 300) }
    assert_match(/paper/, error.message)

    ws.page_setup(fit_width: 0, fit_height: 0) # nothing to fit to
    assert_nil sheet_doc(wb).at("sheetPr pageSetUpPr")
  end

  # A merge rust_xlsxwriter rejects for its own reasons reports those, not an overlap.
  def test_invalid_merge_reports_its_own_error_before_overlap
    ws = FastXlsx::Workbook.new.add_worksheet
    ws.merge_range("A1:B1", "first")
    error = assert_raises(RangeError) { ws.merge_range(0, 0, 2_000_000, 1, "x") }
    refute_match(/overlaps/, error.message)
  end

  # Just past the last row or column is out of the sheet, not an overlap.
  def test_merge_just_outside_the_sheet_is_a_range_error
    ws = FastXlsx::Workbook.new.add_worksheet
    ws.merge_range("A1:B1", "first")
    [[0, 0, 1_048_576, 1], [0, 0, 0, 16_384]].each do |range|
      error = assert_raises(RangeError) { ws.merge_range(*range, "x") }
      refute_match(/overlaps/, error.message)
    end
  end

  def test_page_setup_fit_height_alone
    wb = FastXlsx::Workbook.new
    wb.add_worksheet.page_setup(fit_height: 2)

    doc = sheet_doc(wb)
    assert_equal "1", doc.at("sheetPr pageSetUpPr")["fitToPage"]
    assert_equal %w[0 2], doc.at("pageSetup").to_h.values_at("fitToWidth", "fitToHeight")
  end

  def test_page_setup_takes_excels_paper_number
    wb = FastXlsx::Workbook.new
    wb.add_worksheet.page_setup(paper: 11) # A5

    assert_equal "11", sheet_doc(wb).at("pageSetup")["paperSize"]
  end

  def test_page_setup_rejects_unknown_options_and_paper
    ws = FastXlsx::Workbook.new.add_worksheet
    assert_raises(ArgumentError) { ws.page_setup(landscpe: true) }
    error = assert_raises(ArgumentError) { ws.page_setup(paper: :napkin) }
    assert_match(/:a4/, error.message)
  end

  # Saving compresses without holding Ruby's global lock, so other threads
  # (e.g. in Puma or Sidekiq) keep running. A thread counting in Ruby can't
  # advance while the lock is held.
  def test_saving_lets_other_threads_run
    wb = FastXlsx::Workbook.new
    wb.add_worksheet.concat(Array.new(30_000) { |n| [n, "row #{n}", n * 1.5] })
    count = 0
    counter = Thread.new { loop { count += 1 } }
    sleep 0.05 # let it start

    # The path is made beforehand: creating a file releases the lock by itself.
    path = File.join(Dir.mktmpdir, "gvl.xlsx")
    [-> { wb.to_xlsx }, -> { wb.save(path) }].each do |save|
      before = count
      save.call
      assert_operator count - before, :>, 1000
    end
  ensure
    counter&.kill
    FileUtils.rm_rf(File.dirname(path)) if path
  end

  # TypeError: the wrong type. RangeError: a row or column outside the sheet
  # (or a negative count). ArgumentError: the right type, but not allowed.
  def test_error_classes_follow_one_rule
    ws = FastXlsx::Workbook.new.add_worksheet
    [-> { ws.write(-1, 0, 1) }, -> { ws.write(1_048_576, 0, 1) }, -> { ws.write(0, 16_384, 1) },
     -> { ws.write(0, 70_000, 1) }, -> { ws.autofilter(0, 0, 2_000_000, 1) }, -> { ws.column_width(20_000, 5) },
     -> { ws.merge_range(0, 0, 1_048_576, 1, "x") }].each_with_index do |call, i|
      assert_raises(RangeError, "case #{i}", &call)
    end
    assert_raises(TypeError) { ws.write(nil, 0, 1) }
    assert_raises(TypeError) { ws.zoom("100") }
    [-> { ws.column_width(0, -5) }, -> { ws.column_width(0, 300) }, -> { ws.row_height(0, -5) },
     -> { ws.row_height(0, 500) }, -> { ws.zoom(500) }].each_with_index do |call, i|
      assert_raises(ArgumentError, "case #{i}", &call)
    end
  end

  # Reversed ranges, whatever their form, and sizes Excel can't use are values
  # that aren't allowed.
  def test_reversed_ranges_and_bad_sizes_raise_argument_error
    png = -> { StringIO.new(PNG_1X1) } # a fresh one per call: reading empties it
    ws = FastXlsx::Workbook.new.add_worksheet
    [-> { ws.autofilter(5, 0, 0, 2) }, -> { ws.add_table(3, 0, 0, 2) },
     -> { ws.data_validation(5, 0, 1, 0, type: :list, value: %w[a]) }, -> { ws.merge_range(3, 0, 0, 1, "x") },
     -> { ws.conditional_format(5, 0, 1, 0, type: :data_bar) },
     -> { ws.insert_image(0, 0, png.call, width: Float::NAN) }, -> { ws.insert_image(0, 0, png.call, scale: -1) },
     -> { ws.insert_image(0, 0, png.call, height: -10) }, -> { FastXlsx::Format.new(font_size: Float::NAN) },
     -> { FastXlsx::Format.new(font_size: -1) }, -> { FastXlsx::Format.new(font_size: 0) },
     -> { ws.margins(left: -5) }, -> { ws.margins(top: Float::NAN) }]
      .each_with_index { |call, i| assert_raises(ArgumentError, "case #{i}", &call) }
  end

  # Like Ruby's own methods, numbers are converted with to_int.
  def test_float_arguments_are_truncated
    wb = FastXlsx::Workbook.new
    ws = wb.add_worksheet
    ws.zoom(150.9)
    ws.write(0.9, 1.9, "x")

    assert_equal "150", sheet_doc(wb).at("sheetView")["zoomScale"]
    assert_equal [[nil, "x"]], rows(wb)
  end

  # Like Ruby's own constructors, a block gets the new object, which is returned.
  def test_workbook_and_worksheet_yield_to_a_block
    yielded = nil
    wb = FastXlsx::Workbook.new(memory: :constant) do |w|
      yielded = w
      w.add_worksheet("Report") { |ws| ws << ["inside"] }
    end

    assert_same wb, yielded
    assert_equal "Report", wb.worksheets.first.name
    assert_equal [["inside"]], rows(wb)
    ws = wb.add_worksheet { |s| s << [1] }
    assert_kind_of FastXlsx::Worksheet, ws
  end

  def test_format_to_h_and_merge
    bold = FastXlsx::Format.new(bold: true, font_color: "#FF0000")
    assert_equal({ bold: true, font_color: "#FF0000" }, bold.to_h)
    assert_predicate bold.to_h, :frozen?

    title = bold.merge(font_size: 16, bold: false)
    assert_equal({ bold: false, font_color: "#FF0000", font_size: 16 }, title.to_h)
    assert_equal({ bold: true, font_color: "#FF0000" }, bold.to_h) # unchanged

    wb = FastXlsx::Workbook.new
    wb.add_worksheet.write(0, 0, "x", title)
    assert_equal [16.0, false], [cell_style(wb, "A1")[:font_size], open_xlsx(wb).font(1, 1).bold?]
  end

  # Anywhere a Format goes, a Hash of its options works too.
  def test_hash_formats_wherever_a_format_goes
    wb = FastXlsx::Workbook.new
    ws = wb.add_worksheet
    ws.write(0, 0, "w", { bold: true })
    ws.write("B1", "r", { bold: true })
    ws.append(%w[a b], format: { italic: true })
    ws.append(%w[c d], format: [{ bold: true }, nil])
    ws.merge_range("A4:B4", "m", { bold: true })
    ws.column_format(5, { num_format: "0.0" })
    ws.write(0, 5, 1.25)
    ws.add_table("H1:H3", columns: [{ header: "H", format: { num_format: "0.00" } }])
    ws.write(1, 7, 2)
    ws.conditional_format("A1:A9", type: :cell, criteria: :>, value: 0, format: { font_color: "#FF0000" })
    ws.write(4, 0, FastXlsx::RichString.new(["x", { bold: true }], "y"))

    xlsx = open_xlsx(wb)
    assert_equal [true, true, false, true, false, true],
                 [[1, 1], [1, 2], [2, 1], [3, 1], [3, 2], [4, 1]].map { |r, c| xlsx.font(r, c).bold? }
    assert_predicate xlsx.font(2, 1), :italic?
    assert_equal %w[0.0 0.00], [xlsx.excelx_format(1, 6), xlsx.excelx_format(2, 8)]
    assert_equal "FFFF0000", conditional_formats(wb).first[:font_color]
    assert_equal [["x", true, false], ["y", false, false]], rich_runs(wb)
  end

  def test_index_assignment_writes_a_cell
    wb = FastXlsx::Workbook.new
    ws = wb.add_worksheet
    ws["B1"] = 42
    ws[1, 0] = "x"

    assert_equal [[nil, 42], ["x", nil]], rows(wb) # rows are as wide as the sheet
    assert_raises(ArgumentError) { ws["A1:B2"] = 1 }
  end

  # A Format is an immutable value: equal options make equal formats.
  def test_format_is_a_frozen_value
    name = +"Arial"
    a = FastXlsx::Format.new(bold: true, font_name: name)
    name << "Z"

    assert_predicate a, :frozen?
    assert_equal "Arial", a.to_h[:font_name] # its own copy
    assert_equal a, FastXlsx::Format.new(font_name: "Arial", bold: true)
    assert_operator a, :eql?, FastXlsx::Format.new(bold: true, font_name: "Arial")
    assert_equal a.hash, FastXlsx::Format.new(bold: true, font_name: "Arial").hash
    refute_equal a, FastXlsx::Format.new(bold: true)
  end

  # Options parsed from JSON or YAML have String keys.
  def test_format_options_may_have_string_keys
    wb = FastXlsx::Workbook.new
    ws = wb.add_worksheet
    ws.write(0, 0, "x", FastXlsx::Format.new("bold" => true))
    ws.write(0, 1, "y", { "italic" => true })

    xlsx = open_xlsx(wb)
    assert_predicate xlsx.font(1, 1), :bold?
    assert_predicate xlsx.font(1, 2), :italic?
    assert_raises(ArgumentError) { ws.write(0, 2, "z", { "bolt" => true }) }
  end

  def test_format_merge_takes_a_hash_or_a_format
    bold = FastXlsx::Format.new(bold: true)
    expected = { bold: true, italic: true }
    assert_equal expected, bold.merge(italic: true).to_h
    assert_equal expected, bold.merge({ italic: true }).to_h
    assert_equal expected, bold.merge(FastXlsx::Format.new(italic: true)).to_h
  end

  # Equal Hashes share one Format; past CACHE_SIZE the oldest is dropped.
  def test_hash_formats_are_cached_but_not_without_limit
    ws = FastXlsx::Workbook.new.add_worksheet
    first = FastXlsx::Format._coerce({ bold: true, font_name: "First" })
    assert_same first, FastXlsx::Format._coerce({ bold: true, font_name: "First" })
    (FastXlsx::Format::CACHE_SIZE * 2).times { |i| ws.write(i, 0, i, { font_size: 8 + (i / 100.0) }) }
    cache = FastXlsx::Format.instance_variable_get(:@cache)

    assert_operator cache.size, :<=, FastXlsx::Format::CACHE_SIZE
    refute cache.key?({ font_size: 8.0 }), "the oldest went first"
    assert_equal first, FastXlsx::Format._coerce({ bold: true, font_name: "First" }) # rebuilt, equal
    assert_raises(ArgumentError) { ws.write(0, 1, 1, { bold: true, colour: "#FF0000" }) }
    refute cache.key?({ bold: true, colour: "#FF0000" }), "an invalid Hash isn't cached"
  end

  # eql? and hash agree, so Formats work as Hash keys: 10 and 10.0 differ there.
  def test_format_eql_matches_hash
    ten = FastXlsx::Format.new(font_size: 10)
    ten_point_oh = FastXlsx::Format.new(font_size: 10.0)

    assert_equal ten, ten_point_oh # == compares values, like Hash#==
    refute ten.eql?(ten_point_oh)
    assert_equal 2, [ten, ten_point_oh].uniq.size
  end

  def test_format_option_clashes_and_bad_merges_raise
    error = assert_raises(ArgumentError) { FastXlsx::Format.new("bold" => true, bold: false) }
    assert_match(/bold/, error.message)
    assert_raises(TypeError) { FastXlsx::Format.new(bold: true).merge("italic") }
  end

  def test_index_assignment_returns_the_value
    ws = FastXlsx::Workbook.new.add_worksheet
    assert_equal 42, ws.send(:[]=, "B2", 42)
  end

  # format: as a keyword, as append takes it; positional still works.
  def test_write_and_merge_range_take_format_as_a_keyword
    bold = FastXlsx::Format.new(bold: true)
    wb = FastXlsx::Workbook.new
    ws = wb.add_worksheet
    ws.write(0, 0, "a", format: bold)
    ws.write("B1", "b", format: { bold: true })
    ws.write(0, 2, "c", bold)
    ws.merge_range("A2:B2", "m", format: bold)
    ws.merge_range("A3:B3", "n", bold)

    xlsx = open_xlsx(wb)
    assert_equal [true] * 5, [[1, 1], [1, 2], [1, 3], [2, 1], [3, 1]].map { |r, c| xlsx.font(r, c).bold? }
    assert_raises(ArgumentError) { ws.write(0, 3, "d", bold, format: bold) } # not both
  end

  # Only a real keyword is the format; a Hash given as an argument is a value.
  def test_format_keyword_is_told_apart_from_a_hash_argument
    bold = FastXlsx::Format.new(bold: true)
    wb = FastXlsx::Workbook.new
    ws = wb.add_worksheet
    ws.merge_range(0, 0, 0, 1, "four numbers", format: bold)
    ws.merge_range(0..0, 2..3, "rows and cols", format: bold)
    ws.write(1, 0, { format: 7 }) # the value, written with to_s
    ws.write("B2", { format: 7 })

    xlsx = open_xlsx(wb)
    assert [xlsx.font(1, 1).bold?, xlsx.font(1, 3).bold?].all?
    assert_equal [{ format: 7 }.to_s] * 2, [xlsx.cell(2, 1), xlsx.cell(2, 2)]
    error = assert_raises(ArgumentError) { ws.write(2, 0, "x", format: bold, fmt: 1) }
    assert_match(/unknown keyword.*fmt/, error.message)
    assert_raises(ArgumentError) { ws.merge_range("A4:B4", "x", bold, format: bold) } # not both
  end

  def test_properties
    wb = FastXlsx::Workbook.new
    wb.properties(title: "Q3 report", author: "Zac", keywords: "Confidential", company: "Acme")
    wb.add_worksheet

    zip = Zip::File.open_buffer(StringIO.new(wb.to_xlsx))
    core = Nokogiri::XML(zip.read("docProps/core.xml")).remove_namespaces!
    app = Nokogiri::XML(zip.read("docProps/app.xml")).remove_namespaces!
    assert_equal ["Q3 report", "Zac", "Confidential"], %w[title creator keywords].map { |t| core.at(t).text }
    assert_equal "Acme", app.at("Company").text
  end

  def test_properties_rejects_unknown_fields
    error = assert_raises(ArgumentError) { FastXlsx::Workbook.new.properties(titel: "typo") }
    assert_includes error.message, "titel"
  end

  # The README's tutorial is examples/getting_started.rb, so it is run here.
  def test_getting_started_example_runs_and_matches_the_readme
    example = File.expand_path("../examples/getting_started.rb", __dir__)
    readme = File.read(File.expand_path("../README.md", __dir__))
    assert_includes readme, "```ruby\n#{File.read(example)}```", "README's Getting started differs from the example"

    Dir.mktmpdir do |dir|
      assert system(RbConfig.ruby, "-I", File.expand_path("../lib", __dir__), example, chdir: dir, out: File::NULL),
             "getting_started.rb failed"
      xlsx = Roo::Excelx.new(File.join(dir, "sales.xlsx"))
      assert_equal "Total", xlsx.cell(6, 1)
      assert_equal ["Region", "Product", "Units", "Price", "Sold on", "Revenue"], xlsx.row(1)
      assert_equal %w[SUM(C2:C5) SUM(F2:F5)], [xlsx.formula(6, 3), xlsx.formula(6, 6)]
      assert_equal "yyyy-mm-dd", xlsx.excelx_format(2, 5)
    end
  end

  def test_showcase_example_builds_one_sheet_per_feature
    Dir.mktmpdir do |dir|
      path = File.join(dir, "showcase.xlsx")
      example = File.expand_path("../examples/showcase.rb", __dir__)
      assert system(RbConfig.ruby, "-I", File.expand_path("../lib", __dir__), example, path, out: File::NULL),
             "showcase.rb failed"

      assert_equal %w[Values Formats Layout Conditional Validation Table Chart Media Printing],
                   Roo::Excelx.new(path).sheets
    end
  end

  # Precompiled (platform) gems ship one binary per Ruby version under
  # lib/fast_xlsx/<major.minor>/, not lib/fast_xlsx/fast_xlsx.bundle.
  def test_loads_the_extension_from_a_precompiled_gem_layout
    lib = File.expand_path("../lib", __dir__)
    binary = Dir[File.join(lib, "fast_xlsx", "fast_xlsx.{bundle,so,dll}")].first
    skip "compile the extension first" unless binary

    Dir.mktmpdir do |dir|
      FileUtils.cp_r(Dir[File.join(lib, "*")], dir)
      ruby_dir = File.join(dir, "fast_xlsx", RUBY_VERSION[/\d+\.\d+/])
      FileUtils.mkdir_p(ruby_dir)
      FileUtils.mv(File.join(dir, "fast_xlsx", File.basename(binary)), ruby_dir)

      script = 'require "fast_xlsx"; print FastXlsx::Workbook.new.tap { |w| w.add_worksheet << [1] }.to_xlsx[0, 2]'
      # Only `dir` may be visible: no Bundler/RubyGems paths back to the repo's lib.
      env = { "RUBYOPT" => nil, "RUBYLIB" => nil }
      output = IO.popen([env, RbConfig.ruby, "--disable-gems", "-I", dir, "-e", script], err: File::NULL, &:read)
      assert_equal "PK", output
    end
  end

  def test_save_writes_a_readable_file
    Dir.mktmpdir do |dir|
      path = File.join(dir, "out.xlsx")
      wb = FastXlsx::Workbook.new
      wb.add_worksheet << ["saved"]
      wb.save(path)

      assert_equal "saved", Roo::Excelx.new(path).cell(1, 1)
    end
  end

  def test_save_accepts_a_pathname
    Dir.mktmpdir do |dir|
      path = Pathname.new(dir).join("out.xlsx")
      wb = FastXlsx::Workbook.new
      wb.add_worksheet << ["saved"]
      wb.save(path)

      assert_equal "saved", Roo::Excelx.new(path.to_s).cell(1, 1)
    end
  end

  # Control characters are illegal in XML; rust_xlsxwriter only escapes them in cell text.
  def test_control_characters_are_rejected_where_they_would_break_the_file
    bad = "a\u0001b"
    wb = FastXlsx::Workbook.new
    ws = wb.add_worksheet.concat([%w[h i], [1, 2]])
    bold = FastXlsx::Format.new(bold: true)
    validate = ->(**text) { ws.data_validation(0, 0, 0, 0, type: :whole_number, criteria: :>, value: 1, **text) }
    highlight = lambda do |text|
      ws.conditional_format(0, 0, 1, 0, type: :text, criteria: :contains, value: text, format: bold)
    end
    {
      "worksheet name" => -> { wb.add_worksheet(bad) },
      "table header" => -> { ws.add_table(0, 0, 1, 1, columns: [bad, "i"]) },
      "total_label" => -> { ws.add_table(0, 0, 2, 0, total_row: true, columns: [{ header: "h", total_label: bad }]) },
      "input_title" => -> { validate.call(input_title: bad) },
      "error_message" => -> { validate.call(error_message: bad) },
      "alt_text" => -> { ws.insert_image(3, 3, StringIO.new(PNG_1X1), alt_text: bad) },
      "conditional format text" => -> { highlight.call(bad) },
      "num_format" => -> { ws.write(3, 0, 1, { num_format: bad }) },
      "font_name" => -> { ws.write(3, 0, 1, { font_name: bad }) },
      "URL" => -> { ws.write(3, 0, FastXlsx::URL.new("https://example.com/#{bad}")) },
      "range name" => -> { ws.unprotect_range(0, 0, 1, 1, name: bad) }
    }.each do |what, call|
      error = assert_raises(ArgumentError, what, &call)
      assert_includes error.message, what
    end

    ws.write(4, 0, bad) # cell text is escaped, so it stays allowed
    assert_equal 1, Roo::Excelx.new(StringIO.new(wb.to_xlsx)).sheets.size
  end

  # Saving walks every row and column an image covers, and the size comes from the image's header.
  def test_insert_image_rejects_an_image_larger_than_a_sheet
    ws = FastXlsx::Workbook.new.add_worksheet
    tall = PNG_1X1.dup
    tall[20, 4] = [0xFFFFFFFF].pack("N") # the height in the IHDR chunk

    assert_raises(FastXlsx::Error) { ws.insert_image(0, 0, StringIO.new(tall)) }
    assert_raises(FastXlsx::Error) { ws.insert_image(0, 0, StringIO.new(PNG_1X1), scale: 1e12) }
    assert_raises(FastXlsx::Error) { ws.insert_image(0, 0, StringIO.new(tall), width: 10) }
    ws.insert_image(0, 0, StringIO.new(tall), width: 10, height: 10) # a fixed size is fine
  end

  def test_insert_chart_text_is_never_read_as_a_reference
    ws = FastXlsx::Workbook.new.add_worksheet.concat(SALES)
    ["Sheet1!A1", "Nope!$A$1:$A$2", "=(Sheet1!$A$1)", "=Table1[Sales]"].each do |text|
      assert_raises(ArgumentError, text) { ws.insert_chart(0, 3, type: :line, series: [SALES_SERIES], title: text) }
      assert_raises(ArgumentError, text) { ws.insert_chart(0, 3, type: :line, series: [SALES_SERIES], x_axis: text) }
      assert_raises(ArgumentError, text) do
        ws.insert_chart(0, 3, type: :line, series: [SALES_SERIES.merge(name: text)])
      end
    end

    wb = FastXlsx::Workbook.new
    wb.add_worksheet.concat(SALES).insert_chart(0, 3, type: :line, series: [SALES_SERIES], title: "=Q1! 50% up")
    assert_equal "=Q1! 50% up", chart(wb)[:title]
  end

  def test_insert_chart_takes_a_formula_to_reference_a_cell
    wb = FastXlsx::Workbook.new
    name = FastXlsx::Formula.new("=Sheet1!$B$1")
    wb.add_worksheet.concat(SALES).insert_chart(0, 3, type: :line, series: [SALES_SERIES.merge(name: name)])

    assert_equal "Sheet1!$B$1", chart(wb)[:series].first.first
  end

  def test_insert_chart_takes_a_formula_with_a_non_contiguous_range
    ["=(Sheet1!$A$1,Sheet1!$A$2)", "(Sheet1!$A$1,Sheet1!$A$2)"].each do |expression|
      wb = FastXlsx::Workbook.new
      name = FastXlsx::Formula.new(expression)
      wb.add_worksheet.concat(SALES).insert_chart(0, 3, type: :line, series: [SALES_SERIES.merge(name: name)])

      zip = Zip::File.open_buffer(StringIO.new(wb.to_xlsx))
      xml = Nokogiri::XML(zip.read("xl/charts/chart1.xml")).remove_namespaces!
      assert_equal "(Sheet1!$A$1,Sheet1!$A$2)", xml.at("ser > tx > strRef > f")&.text, expression
    end
  end

  def test_conditional_format_strings_stay_inside_their_quotes
    rule = lambda do |**options|
      wb = FastXlsx::Workbook.new
      wb.add_worksheet.conditional_format(0, 0, 9, 0, **options, format: FastXlsx::Format.new(bold: true))
      conditional_formats(wb).first[:formulas]
    end

    assert_equal ['NOT(ISERROR(SEARCH("a"",A1)))+(1=1)+NOT(ISERROR(SEARCH(""b",A1)))'],
                 rule.call(type: :text, criteria: :contains, value: 'a",A1)))+(1=1)+NOT(ISERROR(SEARCH("b')
    assert_equal ['"""x""&A2&""y"""'], rule.call(type: :cell, criteria: :==, value: '"x"&A2&"y"')
    assert_equal ['"x""y"'], rule.call(type: :cell, criteria: :==, value: 'x"y')
    assert_equal ['"x"'], rule.call(type: :cell, criteria: :==, value: '"x"') # already quoted, as before
    assert_equal ['""""'], rule.call(type: :cell, criteria: :==, value: '"')
    assert_equal ['""'], rule.call(type: :cell, criteria: :==, value: "")
  end

  # They were written as the formulas NaN and inf.
  def test_rules_reject_numbers_that_are_not_finite
    ws = FastXlsx::Workbook.new.add_worksheet
    [Float::NAN, Float::INFINITY, -Float::INFINITY].each do |number|
      assert_raises(ArgumentError) { ws.conditional_format("A1", type: :cell, criteria: :>, value: number) }
      assert_raises(ArgumentError) { ws.data_validation("A1", type: :decimal, criteria: :between, value: [0, number]) }
    end
  end

  # The Format made from a Hash lives only in Format._coerce's cache, and
  # converting the value runs Ruby code that can push it out of there.
  def test_write_keeps_a_hash_format_while_the_value_is_converted
    evicting = Class.new do
      def to_s
        2000.times { |i| FastXlsx::Format._coerce({ font_size: i + 1 }) }
        GC.start
        "x"
      end
    end
    wb = FastXlsx::Workbook.new
    wb.add_worksheet.write(0, 0, evicting.new, { font_size: 3000, font_name: "Probe" })

    assert_equal [3000.0, "Probe"], cell_style(wb, "A1").values_at(:font_size, :font_name)
  end
end
