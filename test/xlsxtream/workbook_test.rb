# frozen_string_literal: true
require 'test_helper'
require 'stringio'
require 'tempfile'
require 'xlsxtream/workbook'
require 'marcel'

module Xlsxtream
  class WorksheetTest < Minitest::Test

    class SpyWriter < Xlsxtream::ZipKitWriter
      def initialize
        @paths_to_file_contents = {}
        @current = nil
      end

      def <<(data)
        @paths_to_file_contents[@current] << data
      end

      def add_file(path)
        @current = path
        @paths_to_file_contents[@current] = String.new
      end

      def [](key)
        @paths_to_file_contents.fetch(key)
      end

      def close
      end
    end

    def test_workbook_from_path
      tempfile = Tempfile.new('xlsxtream')
      Workbook.open(tempfile.path) {}
      refute_equal 0, tempfile.size
    ensure
      tempfile.close! if tempfile
    end

    def test_workbook_from_io
      tempfile = Tempfile.new('xlsxtream')
      Workbook.open(tempfile) {}
      refute_equal 0, tempfile.size
    ensure
      tempfile.close! if tempfile
    end

    def test_empty_workbook
      iow_spy = io_wrapper_spy
      Workbook.open(iow_spy) {}
      expected = {
        'xl/workbook.xml' =>
          '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'"\r\n" \
          '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '\
                    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' \
            '<workbookPr date1904="false"/>' \
            '<sheets></sheets>' \
          '</workbook>',
        'xl/_rels/workbook.xml.rels' =>
          '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'"\r\n" \
          '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' \
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' \
          '</Relationships>'
      }
      actual = iow_spy
      expected.keys.each do |path|
        assert_equal expected[path], actual[path]
      end
    end

    def test_workbook_with_sheet
      iow_spy = io_wrapper_spy
      Workbook.open(iow_spy) do |wb|
        wb.write_worksheet
      end
      expected = {
        'xl/worksheets/sheet1.xml' =>
          '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'"\r\n" \
          '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' \
            '<sheetData></sheetData>' \
          '</worksheet>',
        'xl/workbook.xml' =>
          '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'"\r\n" \
          '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '\
                    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' \
            '<workbookPr date1904="false"/>' \
            '<sheets>' \
              '<sheet name="Sheet1" sheetId="1" r:id="rId1"/>' \
            '</sheets>' \
          '</workbook>',
        'xl/_rels/workbook.xml.rels' =>
          '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'"\r\n" \
          '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' \
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' \
            '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' \
          '</Relationships>'
      }
      actual = iow_spy
      expected.keys.each do |path|
        assert_equal expected[path], actual[path]
      end
    end

    def test_deprecated_add_workbook_with_block
      iow_spy = io_wrapper_spy
      Workbook.open(iow_spy) do |wb|
        silence_warnings do
          wb.add_worksheet {}
        end
      end
      expected = {
        'xl/worksheets/sheet1.xml' =>
          '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'"\r\n" \
          '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' \
            '<sheetData></sheetData>' \
          '</worksheet>',
        'xl/workbook.xml' =>
          '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'"\r\n" \
          '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '\
                    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' \
            '<workbookPr date1904="false"/>' \
            '<sheets>' \
              '<sheet name="Sheet1" sheetId="1" r:id="rId1"/>' \
            '</sheets>' \
          '</workbook>',
        'xl/_rels/workbook.xml.rels' =>
          '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'"\r\n" \
          '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' \
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' \
            '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' \
          '</Relationships>'
      }
      actual = iow_spy
      expected.keys.each do |path|
        assert_equal expected[path], actual[path]
      end
    end

    def test_workbook_with_sheet_without_block
      iow_spy = io_wrapper_spy
      Workbook.open(iow_spy) do |wb|
        ws = wb.add_worksheet
        ws << ['foo']
        ws.close
      end
      expected = {
        'xl/worksheets/sheet1.xml' =>
          '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'"\r\n" \
          '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' \
            '<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>foo</t></is></c></row></sheetData>' \
          '</worksheet>',
        'xl/workbook.xml' =>
          '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'"\r\n" \
          '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '\
                    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' \
            '<workbookPr date1904="false"/>' \
            '<sheets>' \
              '<sheet name="Sheet1" sheetId="1" r:id="rId1"/>' \
            '</sheets>' \
          '</workbook>',
        'xl/_rels/workbook.xml.rels' =>
          '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'"\r\n" \
          '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' \
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' \
            '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' \
          '</Relationships>'
      }
      actual = iow_spy
      expected.keys.each do |path|
        assert_equal expected[path], actual[path]
      end
    end

    def test_workbook_with_sst
      iow_spy = io_wrapper_spy
      Workbook.open(iow_spy) do |wb|
        wb.write_worksheet(nil, use_shared_strings: true) do |ws|
          ws << ['foo']
        end
      end
      expected = {
        'xl/worksheets/sheet1.xml' =>
          '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'"\r\n" \
          '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' \
            '<sheetData>' \
              '<row r="1"><c r="A1" t="s"><v>0</v></c></row>' \
            '</sheetData>' \
          '</worksheet>',
        'xl/workbook.xml' =>
          '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'"\r\n" \
          '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '\
                    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' \
            '<workbookPr date1904="false"/>' \
            '<sheets>' \
              '<sheet name="Sheet1" sheetId="1" r:id="rId1"/>' \
            '</sheets>' \
          '</workbook>',
        'xl/sharedStrings.xml' =>
          '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'"\r\n" \
          '<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="1" uniqueCount="1">' \
            '<si><t>foo</t></si>' \
          '</sst>',
        'xl/_rels/workbook.xml.rels' =>
          '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'"\r\n" \
          '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' \
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' \
            '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' \
            '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>' \
          '</Relationships>'
      }
      actual = iow_spy
      expected.keys.each do |path|
        assert_equal expected[path], actual[path]
      end
    end

    def test_workbook_with_auto_filter_defines_filter_database
      iow_spy = io_wrapper_spy
      Workbook.open(iow_spy) do |wb|
        wb.write_worksheet('Plain') { |ws| ws << ['a'] }
        wb.write_worksheet("Bob's <data>", auto_filter: true) do |ws|
          ws << ['a', 'b']
          ws << ['c', 'd']
        end
      end

      expected =
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'"\r\n" \
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '\
                  'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' \
          '<workbookPr date1904="false"/>' \
          '<sheets>' \
            '<sheet name="Plain" sheetId="1" r:id="rId1"/>' \
            '<sheet name="Bob\'s &lt;data&gt;" sheetId="2" r:id="rId2"/>' \
          '</sheets>' \
          '<definedNames>' \
            '<definedName name="_xlnm._FilterDatabase" localSheetId="1" hidden="1">' \
              '\'Bob\'\'s &lt;data&gt;\'!$A$1:$B$2' \
            '</definedName>' \
          '</definedNames>' \
        '</workbook>'
      assert_equal expected, iow_spy['xl/workbook.xml']
    end

    def test_workbook_auto_filter_option_applies_to_all_worksheets
      iow_spy = io_wrapper_spy
      Workbook.open(iow_spy, auto_filter: true) do |wb|
        wb.write_worksheet { |ws| ws << ['a'] }
      end
      assert_includes iow_spy['xl/worksheets/sheet1.xml'], '<autoFilter ref="A1:A1"/>'
      assert_includes iow_spy['xl/workbook.xml'], '>\'Sheet1\'!$A$1:$A$1</definedName>'
    end

    def test_root_relations
      iow_spy = io_wrapper_spy
      Workbook.new(iow_spy).close
      expected = \
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'"\r\n" \
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' \
          '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>' \
          '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>' \
        '</Relationships>'
      actual = iow_spy['_rels/.rels']
      assert_equal expected, actual
    end

    def test_app_properties
      iow_spy = io_wrapper_spy
      Workbook.new(iow_spy).close
      expected = \
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'"\r\n" \
        '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">' \
          '<Application>xlsxtream</Application>' \
        '</Properties>'
      assert_equal expected, iow_spy['docProps/app.xml']
    end

    def test_large_workbook_is_detected_as_xlsx_by_marcel
      bytes = large_workbook_bytes
      xlsx = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'

      assert_equal xlsx, Marcel::MimeType.for(StringIO.new(bytes)).to_s
      # Active Storage Blob#identify only downloads the first 4 KiB
      assert_equal xlsx, Marcel::MimeType.for(StringIO.new(bytes.byteslice(0, 4096))).to_s
    end

    def test_large_workbook_has_ooxml_parts_ahead_of_worksheets
      bytes = large_workbook_bytes
      entry_names = []
      offset = 0
      while entry_names.length < 3 && (offset = bytes.index("PK\x03\x04".b, offset))
        name_length = bytes.byteslice(offset + 26, 2).unpack1('v')
        entry_names << bytes.byteslice(offset + 30, name_length)
        offset += 30 + name_length
      end

      # file(1) before 5.46 wants rels or content types first and "xl/" in the third entry,
      # with the second one small enough for it to find the third
      assert_equal ['_rels/.rels', 'docProps/app.xml', 'xl/worksheets/sheet1.xml'], entry_names
    end

    def test_content_types
      iow_spy = io_wrapper_spy
      Workbook.new(iow_spy).close
      expected = \
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'"\r\n" \
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' \
          '<Default Extension="xml" ContentType="application/xml"/>' \
          '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' \
          '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' \
          '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' \
          '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>' \
        '</Types>'
      actual = iow_spy['[Content_Types].xml']
      assert_equal expected, actual
    end

    def test_write_multiple_worksheets
      iow_spy = io_wrapper_spy
      Workbook.open(iow_spy) do |wb|
        wb.write_worksheet
        wb.write_worksheet
      end

      expected = {
        'xl/workbook.xml' =>
          '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'"\r\n" \
          '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '\
                    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' \
            '<workbookPr date1904="false"/>' \
            '<sheets>' \
              '<sheet name="Sheet1" sheetId="1" r:id="rId1"/>' \
              '<sheet name="Sheet2" sheetId="2" r:id="rId2"/>' \
            '</sheets>' \
          '</workbook>',
        'xl/_rels/workbook.xml.rels' =>
          '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'"\r\n" \
          '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' \
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' \
            '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>' \
            '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' \
          '</Relationships>',
        'xl/worksheets/sheet1.xml' =>
          '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'"\r\n" \
          '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData></sheetData></worksheet>',
        'xl/worksheets/sheet2.xml' =>
          '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'"\r\n" \
          '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData></sheetData></worksheet>'
      }
      actual = iow_spy
      expected.keys.each do |path|
        assert_equal expected[path], actual[path]
      end
    end

    def test_must_write_sequentially
      iow_spy1 = io_wrapper_spy

      Workbook.open(iow_spy1) do |wb|
        wb.add_worksheet.tap { |ws| ws.close }
        wb.add_worksheet.tap { |ws| ws.close }
      end

      iow_spy2 = io_wrapper_spy
      assert_raises(Xlsxtream::Error) do
        Workbook.open(iow_spy2) do |wb|
          wb.add_worksheet
          wb.add_worksheet # adding a second worksheet without closing
        end
      end
    end

    def test_write_named_worksheet
      iow_spy = io_wrapper_spy
      Workbook.open(iow_spy) do |wb|
        wb.write_worksheet('foo')
      end

      expected = \
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'"\r\n" \
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '\
                  'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' \
          '<workbookPr date1904="false"/>' \
          '<sheets>' \
            '<sheet name="foo" sheetId="1" r:id="rId1"/>' \
          '</sheets>' \
        '</workbook>'
      actual = iow_spy['xl/workbook.xml']
      assert_equal expected, actual
    end

    def test_write_unnamed_worksheet_with_options
      iow_spy = io_wrapper_spy
      Workbook.open(iow_spy) do |wb|
        wb.write_worksheet(:use_shared_strings => true)
      end

      expected = \
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'"\r\n" \
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '\
                  'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' \
          '<workbookPr date1904="false"/>' \
          '<sheets>' \
            '<sheet name="Sheet1" sheetId="1" r:id="rId1"/>' \
          '</sheets>' \
        '</workbook>'
      actual = iow_spy['xl/workbook.xml']
      assert_equal expected, actual
    end

    def test_worksheet_name_as_option
      iow_spy = io_wrapper_spy
      Workbook.open(iow_spy) do |workbook|
        workbook.write_worksheet(name: "foo")
      end
      expected = '<sheet name="foo" sheetId="1" r:id="rId1"/>'
      actual = iow_spy['xl/workbook.xml'][/<sheet [^>]+>/]
      assert_equal expected, actual
    end

    def test_add_columns_via_workbook_options
      iow_spy = io_wrapper_spy
      Workbook.open(iow_spy, { :columns => [ {}, {}, { :width_pixels => 42 } ] } ) do |wb|
        wb.write_worksheet {}
      end

      expected = \
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'"\r\n" \
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><cols>' \
          '<col min="1" max="1"/>' \
          '<col min="2" max="2"/>' \
          '<col min="3" max="3" width="42" customWidth="1"/>' \
        '</cols>' \
        '<sheetData></sheetData></worksheet>'

      actual = iow_spy['xl/worksheets/sheet1.xml']
      assert_equal expected, actual
    end

    def test_add_columns_via_workbook_options_and_add_rows
      iow_spy = io_wrapper_spy
      Workbook.open(iow_spy, { :columns => [ {}, {}, { :width_pixels => 42 } ] } ) do |wb|
        wb.write_worksheet do |ws|
          ws << ['foo']
          ws.add_row ['bar']
        end
      end

      expected = \
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'"\r\n" \
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><cols>' \
          '<col min="1" max="1"/>' \
          '<col min="2" max="2"/>' \
          '<col min="3" max="3" width="42" customWidth="1"/>' \
        '</cols>' \
        '<sheetData>' \
          '<row r="1"><c r="A1" t="inlineStr"><is><t>foo</t></is></c></row>' \
          '<row r="2"><c r="A2" t="inlineStr"><is><t>bar</t></is></c></row>' \
        '</sheetData></worksheet>'

      actual = iow_spy['xl/worksheets/sheet1.xml']
      assert_equal expected, actual
    end

    def test_number_format_column_option
      iow_spy = io_wrapper_spy
      columns = [{}, { :number_format => '"$"#,##0.00' }, { :number_format => 'dd/mm/yyyy' }]
      Workbook.open(iow_spy, :columns => columns) do |wb|
        wb.write_worksheet do |ws|
          ws << ['a', 1.5, Date.new(1900, 1, 1)]
        end
        wb.write_worksheet(:columns => [{ :number_format => 'dd/mm/yyyy' }]) do |ws|
          ws << [Date.new(1900, 1, 1)]
        end
      end

      assert_includes iow_spy['xl/worksheets/sheet1.xml'],
        '<row r="1"><c r="A1" t="inlineStr"><is><t>a</t></is></c><c r="B1" s="6" t="n"><v>1.5</v></c><c r="C1" s="7"><v>2.0</v></c></row>'
      # The same format on another sheet reuses its style
      assert_includes iow_spy['xl/worksheets/sheet2.xml'], '<row r="1"><c r="A1" s="7"><v>2.0</v></c></row>'

      styles = iow_spy['xl/styles.xml']
      assert_includes styles,
        '<numFmts count="4">' \
          '<numFmt numFmtId="164" formatCode="yyyy\\-mm\\-dd"/>' \
          '<numFmt numFmtId="165" formatCode="yyyy\\-mm\\-dd hh:mm:ss"/>' \
          '<numFmt numFmtId="166" formatCode="&quot;$&quot;#,##0.00"/>' \
          '<numFmt numFmtId="167" formatCode="dd/mm/yyyy"/>' \
        '</numFmts>'
      assert_includes styles, '<cellXfs count="8">'
      assert_includes styles,
        '<xf numFmtId="166" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>' \
        '<xf numFmtId="167" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>' \
        '</cellXfs>'
    end

    def test_number_format_workbook_and_worksheet_option
      iow_spy = io_wrapper_spy
      Workbook.open(iow_spy, :number_format => '#,##0', :has_header_row => true) do |wb|
        wb.write_worksheet(:columns => [{}, { :number_format => '0.0%' }]) do |ws|
          ws << [1, 2]
          ws << [1234, 0.5, Date.new(1900, 1, 1), 'a', Cell.new(5, font: { bold: true })]
        end
        wb.write_worksheet(:number_format => '0.00') do |ws|
          ws << ['Header']
          ws << [1.5]
        end
      end

      # Header numbers, dates and strings are left alone, a column format wins over the sheet one
      assert_includes iow_spy['xl/worksheets/sheet1.xml'],
        '<row r="1"><c r="A1" s="3" t="n"><v>1</v></c><c r="B1" s="3" t="n"><v>2</v></c></row>' \
        '<row r="2"><c r="A2" s="7" t="n"><v>1234</v></c><c r="B2" s="6" t="n"><v>0.5</v></c>' \
        '<c r="C2" s="1"><v>2.0</v></c><c r="D2" t="inlineStr"><is><t>a</t></is></c><c r="E2" s="8" t="n"><v>5</v></c></row>'
      assert_includes iow_spy['xl/worksheets/sheet2.xml'], '<row r="2"><c r="A2" s="9" t="n"><v>1.5</v></c></row>'

      styles = iow_spy['xl/styles.xml']
      assert_includes styles, '<numFmt numFmtId="167" formatCode="#,##0"/><numFmt numFmtId="168" formatCode="0.00"/></numFmts>'
      assert_includes styles,
        '<xf numFmtId="167" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>' \
        '<xf numFmtId="167" fontId="1" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>' \
        '<xf numFmtId="168" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>' \
        '</cellXfs>'
    end

    def test_number_format_with_locale_date_formats_starts_at_first_custom_id
      iow_spy = io_wrapper_spy
      options = { :date_format => :locale, :datetime_format => :locale, :columns => [{ :number_format => '0.0%' }] }
      Workbook.open(iow_spy, options) do |wb|
        wb.write_worksheet { |ws| ws << [0.5] }
      end

      assert_includes iow_spy['xl/worksheets/sheet1.xml'], '<c r="A1" s="6" t="n"><v>0.5</v></c>'
      styles = iow_spy['xl/styles.xml']
      assert_includes styles, '<numFmts count="1"><numFmt numFmtId="164" formatCode="0.0%"/></numFmts>'
      assert_includes styles, '<xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs>'
    end

    def test_number_format_shares_num_fmt_with_identical_date_format
      iow_spy = io_wrapper_spy
      options = { :date_format => 'dd/mm/yyyy', :columns => [{ :number_format => 'dd/mm/yyyy' }] }
      Workbook.open(iow_spy, options) do |wb|
        wb.write_worksheet { |ws| ws << [Date.new(1900, 1, 1)] }
      end

      styles = iow_spy['xl/styles.xml']
      assert_includes styles,
        '<numFmts count="2">' \
          '<numFmt numFmtId="164" formatCode="dd/mm/yyyy"/>' \
          '<numFmt numFmtId="165" formatCode="yyyy\-mm\-dd hh:mm:ss"/>' \
        '</numFmts>'
      # The column's cell format is the same as the date one, so that gets reused too
      assert_includes styles, '<cellXfs count="6">'
      assert_includes iow_spy['xl/worksheets/sheet1.xml'], '<c r="A1" s="1"><v>2.0</v></c>'
    end

    def test_styled_cells
      iow_spy = io_wrapper_spy
      Workbook.open(iow_spy, :has_header_row => true) do |wb|
        wb.write_worksheet do |ws|
          ws << [Cell.new('Name', fill: { color: 'DDDDDD' }), 'Amount']
          ws << ['Total', Cell.new(12.5, font: { bold: true }, number_format: '0.00')]
        end
        wb.write_worksheet do |ws|
          ws << ['Header']
          ws << ['x', Cell.new(1, font: { bold: true }, number_format: '0.00')]
        end
      end

      assert_includes iow_spy['xl/worksheets/sheet1.xml'],
        '<row r="1"><c r="A1" s="6" t="inlineStr"><is><t>Name</t></is></c><c r="B1" s="3" t="inlineStr"><is><t>Amount</t></is></c></row>' \
        '<row r="2"><c r="A2" t="inlineStr"><is><t>Total</t></is></c><c r="B2" s="7" t="n"><v>12.5</v></c></row>'
      # The same style on another sheet reuses its cell format
      assert_includes iow_spy['xl/worksheets/sheet2.xml'], '<c r="B2" s="7" t="n"><v>1</v></c>'

      styles = iow_spy['xl/styles.xml']
      assert_includes styles, '<numFmt numFmtId="166" formatCode="0.00"/>'
      assert_includes styles, '<fill><patternFill patternType="solid"><fgColor rgb="FFDDDDDD"/></patternFill></fill></fills>'
      assert_includes styles,
        '<cellXfs count="8">'
      assert_includes styles,
        '<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyAlignment="1" applyFill="1"><alignment horizontal="center" vertical="center"/></xf>' \
        '<xf numFmtId="166" fontId="1" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>' \
        '</cellXfs>'
    end

    def test_number_format_keeps_spaces_in_format_code
      iow_spy = io_wrapper_spy
      Workbook.open(iow_spy, :columns => [{ :number_format => '0.00 "AUD" ' }]) { |wb| wb.write_worksheet }
      assert_includes iow_spy['xl/styles.xml'], '<numFmt numFmtId="166" formatCode="0.00 &quot;AUD&quot; "/>'
    end

    def test_styles_content
      iow_spy = io_wrapper_spy
      Workbook.open(iow_spy) {}
      expected = \
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'"\r\n" \
        '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' \
          '<numFmts count="2">' \
            '<numFmt numFmtId="164" formatCode="yyyy\\-mm\\-dd"/>' \
            '<numFmt numFmtId="165" formatCode="yyyy\\-mm\\-dd hh:mm:ss"/>' \
          '</numFmts>' \
          '<fonts count="2">' \
            '<font>' \
              '<sz val="12"/>' \
              '<name val="Calibri"/>' \
              '<family val="2"/>' \
            '</font>' \
            '<font>' \
              '<b val="1"/>' \
              '<sz val="12"/>' \
              '<name val="Calibri"/>' \
              '<family val="2"/>' \
            '</font>' \
          '</fonts>' \
          '<fills count="2">' \
            '<fill>' \
              '<patternFill patternType="none"/>' \
            '</fill>' \
            '<fill>' \
              '<patternFill patternType="gray125"/>' \
            '</fill>' \
          '</fills>' \
          '<borders count="1">' \
            '<border/>' \
          '</borders>' \
          '<cellStyleXfs count="1">' \
            '<xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>' \
          '</cellStyleXfs>' \
          '<cellXfs count="6">' \
            '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' \
            '<xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>' \
            '<xf numFmtId="165" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>' \
            '<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyAlignment="1">' \
              '<alignment horizontal="center" vertical="center"/>' \
            '</xf>' \
            '<xf numFmtId="164" fontId="1" fillId="0" borderId="0" xfId="0" applyAlignment="1" applyNumberFormat="1">' \
              '<alignment horizontal="center" vertical="center"/>' \
            '</xf>' \
            '<xf numFmtId="165" fontId="1" fillId="0" borderId="0" xfId="0" applyAlignment="1" applyNumberFormat="1">' \
              '<alignment horizontal="center" vertical="center"/>' \
            '</xf>' \
          '</cellXfs>' \
          '<cellStyles count="1">' \
            '<cellStyle name="Normal" xfId="0" builtinId="0"/>' \
          '</cellStyles>' \
          '<dxfs count="0"/>' \
          '<tableStyles count="0" defaultTableStyle="TableStyleMedium9" defaultPivotStyle="PivotStyleLight16"/>' \
        '</styleSheet>'
      actual = iow_spy['xl/styles.xml']
      assert_equal expected, actual
    end

    def test_locale_date_formats
      iow_spy = io_wrapper_spy
      Workbook.open(iow_spy, :date_format => :locale, :datetime_format => :locale) {}
      styles = iow_spy['xl/styles.xml']
      refute_includes styles, '<numFmts'
      assert_equal %w[0 14 22 0 14 22], styles.scan(/<xf numFmtId="(\d+)"[^>]* xfId="0"/).flatten
    end

    def test_custom_date_formats
      iow_spy = io_wrapper_spy
      Workbook.open(iow_spy, :date_format => 'dd.mm.yyyy', :datetime_format => 'dd.mm.yyyy "at" hh:mm') {}
      styles = iow_spy['xl/styles.xml']
      expected = \
        '<numFmts count="2">' \
          '<numFmt numFmtId="164" formatCode="dd.mm.yyyy"/>' \
          '<numFmt numFmtId="165" formatCode="dd.mm.yyyy &quot;at&quot; hh:mm"/>' \
        '</numFmts>'
      assert_includes styles, expected
      assert_equal %w[0 164 165 0 164 165], styles.scan(/<xf numFmtId="(\d+)"[^>]* xfId="0"/).flatten
    end

    def test_custom_date_format_with_locale_tag
      iow_spy = io_wrapper_spy
      Workbook.open(iow_spy, :date_format => '[$-407]d. mmmm yyyy') {}
      assert_includes iow_spy['xl/styles.xml'], '<numFmt numFmtId="164" formatCode="[$-407]d. mmmm yyyy"/>'
    end

    def test_mixed_locale_and_custom_date_formats
      iow_spy = io_wrapper_spy
      Workbook.open(iow_spy, :date_format => :locale, :datetime_format => 'dd.mm.yyyy hh:mm') {}
      styles = iow_spy['xl/styles.xml']
      assert_includes styles, '<numFmts count="1"><numFmt numFmtId="164" formatCode="dd.mm.yyyy hh:mm"/></numFmts>'
      assert_equal %w[0 14 164 0 14 164], styles.scan(/<xf numFmtId="(\d+)"[^>]* xfId="0"/).flatten
    end

    def test_invalid_date_format
      assert_raises Xlsxtream::Error do
        Workbook.open(io_wrapper_spy, :date_format => :klingon) {}
      end
    end

    def test_custom_font_size
      iow_spy = io_wrapper_spy
      font_options = { :size => 23 }
      Workbook.open(iow_spy, :font => font_options) {}
      expected = '<sz val="23"/>'
      actual = iow_spy['xl/styles.xml'][/<sz [^>]+>/]
      assert_equal expected, actual
    end

    def test_custom_font_name
      iow_spy = io_wrapper_spy
      font_options = { :name => 'Comic Sans' }
      Workbook.open(iow_spy, :font => font_options) {}
      expected = '<name val="Comic Sans"/>'
      actual = iow_spy['xl/styles.xml'][/<name [^>]+>/]
      assert_equal expected, actual
    end

    def test_custom_font_family
      iow_spy = io_wrapper_spy
      font_options = { :family => 'Script' }
      Workbook.open(iow_spy, :font => font_options) {}
      expected = '<family val="4"/>'
      actual = iow_spy['xl/styles.xml'][/<family [^>]+>/]
      assert_equal expected, actual
    end

    def test_font_family_mapping
      tests = {
        nil => 0,
        ''  => 0,
        'ROMAN' => 1,
        :roman => 1,
        'Roman' => 1,
        :swiss => 2,
        :modern => 3,
        :script => 4,
        :decorative => 5
      }
      tests.each do |value, id|
        iow_spy = io_wrapper_spy
        font_options = { :family => value }
        Workbook.open(iow_spy, :font => font_options) {}
        expected = "<family val=\"#{id}\"/>"
        actual = iow_spy['xl/styles.xml'][/<family [^>]+>/]
        assert_equal expected, actual
      end
    end

    def test_invalid_font_family
      iow_spy = io_wrapper_spy
      font_options = { :family => 'Foo' }
      assert_raises Xlsxtream::Error do
        Workbook.open(iow_spy, :font => font_options) {}
      end
    end

    def test_tempfile_is_not_closed
      tempfile = Tempfile.new('workbook')
      Workbook.open(tempfile) {}
      assert_equal false, tempfile.closed?
    ensure
      tempfile && tempfile.close!
    end

    private

    def io_wrapper_spy
      SpyWriter.new
    end

    def large_workbook_bytes
      output = StringIO.new(String.new)
      random = Random.new(42)
      Workbook.open(output) do |wb|
        wb.write_worksheet('Invoices') do |ws|
          4_000.times { ws << Array.new(3) { random.rand(100_000_000..999_999_999) } }
        end
      end
      assert_operator output.size, :>, 64 * 1024, 'the worksheet must push the trailing parts past 64 KiB'
      output.string
    end

    def silence_warnings
      old_verbose, $VERBOSE = $VERBOSE, nil
      yield
    ensure
      $VERBOSE = old_verbose
    end

  end
end
