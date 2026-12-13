# frozen_string_literal: true
require 'test_helper'
require 'xlsxtream/row'
require 'xlsxtream/styles/stylesheet'

module Xlsxtream
  class RowTest < Minitest::Test

    # =========================================================================
    # Normal rows
    # =========================================================================

    def test_empty_column
      row = Row.new([nil, ''], 1)
      expected = '<row r="1"></row>'
      actual = row.to_xml
      assert_equal expected, actual
    end

    def test_empty_column_with_include_blanks
      row = Row.new([nil, ''], 1, :include_blanks => true)
      expected = '<row r="1"><c r="A1"/><c r="B1"/></row>'
      actual = row.to_xml
      assert_equal expected, actual
    end

    def test_string_column
      row = Row.new(['hello'], 1)
      expected = '<row r="1"><c r="A1" t="inlineStr"><is><t>hello</t></is></c></row>'
      actual = row.to_xml
      assert_equal expected, actual
    end

    def test_symbol_column
      row = Row.new([:hello], 1)
      expected = '<row r="1"><c r="A1" t="inlineStr"><is><t>hello</t></is></c></row>'
      actual = row.to_xml
      assert_equal expected, actual
    end

    def test_boolean_column
      row = Row.new([true], 1)
      actual = row.to_xml
      expected = '<row r="1"><c r="A1" t="b"><v>1</v></c></row>'
      assert_equal expected, actual
      row = Row.new([false], 1)
      actual = row.to_xml
      expected = '<row r="1"><c r="A1" t="b"><v>0</v></c></row>'
      assert_equal expected, actual
    end

    def test_text_boolean_column
      row = Row.new(['true'], 1, :auto_format => true)
      actual = row.to_xml
      expected = '<row r="1"><c r="A1" t="b"><v>1</v></c></row>'
      assert_equal expected, actual
      row = Row.new(['false'], 1, :auto_format => true)
      actual = row.to_xml
      expected = '<row r="1"><c r="A1" t="b"><v>0</v></c></row>'
      assert_equal expected, actual
    end

    def test_integer_column
      row = Row.new([1], 1)
      actual = row.to_xml
      expected = '<row r="1"><c r="A1" t="n"><v>1</v></c></row>'
      assert_equal expected, actual
    end

    def test_text_integer_column
      row = Row.new(['1'], 1, :auto_format => true)
      actual = row.to_xml
      expected = '<row r="1"><c r="A1" t="n"><v>1</v></c></row>'
      assert_equal expected, actual
    end

    def test_float_column
      row = Row.new([1.5], 1)
      actual = row.to_xml
      expected = '<row r="1"><c r="A1" t="n"><v>1.5</v></c></row>'
      assert_equal expected, actual
    end

    def test_text_float_column
      row = Row.new(['1.5'], 1, :auto_format => true)
      actual = row.to_xml
      expected = '<row r="1"><c r="A1" t="n"><v>1.5</v></c></row>'
      assert_equal expected, actual
    end

    def test_date_column
      row = Row.new([Date.new(1900, 1, 1)], 1)
      actual = row.to_xml
      expected = '<row r="1"><c r="A1" s="1"><v>2.0</v></c></row>'
      assert_equal expected, actual
    end

    def test_text_date_column
      row = Row.new(['1900-01-01'], 1, :auto_format => true)
      actual = row.to_xml
      expected = '<row r="1"><c r="A1" s="1"><v>2.0</v></c></row>'
      assert_equal expected, actual
    end

    def test_invalid_text_date_column
      row = Row.new(['1900-02-29'], 1, :auto_format => true)
      actual = row.to_xml
      expected = '<row r="1"><c r="A1" t="inlineStr"><is><t>1900-02-29</t></is></c></row>'
      assert_equal expected, actual
    end

    def test_date_time_column
      row = Row.new([DateTime.new(1900, 1, 1, 12, 0, 0, '+00:00')], 1)
      actual = row.to_xml
      expected = '<row r="1"><c r="A1" s="2"><v>2.5</v></c></row>'
      assert_equal expected, actual
    end

    def test_text_date_time_column
      candidates = [
        '1900-01-01T12:00',
        '1900-01-01T12:00Z',
        '1900-01-01T12:00+00:00',
        '1900-01-01T12:00:00+00:00',
        '1900-01-01T12:00:00.000+00:00',
        '1900-01-01T12:00:00.000000000Z'
      ]
      candidates.each do |timestamp|
        row = Row.new([timestamp], 1, :auto_format => true)
        actual = row.to_xml
        expected = '<row r="1"><c r="A1" s="2"><v>2.5</v></c></row>'
        assert_equal expected, actual
      end
      row = Row.new(['1900-01-01T12'], 1, :auto_format => true)
      actual = row.to_xml
      expected = '<row r="1"><c r="A1" s="2"><v>2.5</v></c></row>'
      refute_equal expected, actual
    end

    def test_invalid_text_date_time_column
      row = Row.new(['1900-02-29T12:00'], 1, :auto_format => true)
      actual = row.to_xml
      expected = '<row r="1"><c r="A1" t="inlineStr"><is><t>1900-02-29T12:00</t></is></c></row>'
      assert_equal expected, actual
    end

    def test_time_column
      row = Row.new([Time.new(1900, 1, 1, 12, 0, 0, '+00:00')], 1)
      actual = row.to_xml
      expected = '<row r="1"><c r="A1" s="2"><v>2.5</v></c></row>'
      assert_equal expected, actual
    end

    def test_string_column_with_shared_string_table
      mock_sst = { 'hello' => 0 }
      row = Row.new(['hello'], 1, :sst => mock_sst)
      expected = '<row r="1"><c r="A1" t="s"><v>0</v></c></row>'
      actual = row.to_xml
      assert_equal expected, actual
    end

    def test_multiple_columns
      row = Row.new(['foo', '', nil, 23], 1)
      expected = '<row r="1"><c r="A1" t="inlineStr"><is><t>foo</t></is></c><c r="D1" t="n"><v>23</v></c></row>'
      actual = row.to_xml
      assert_equal expected, actual
    end

    # =========================================================================
    # Column styles (custom number formats)
    # =========================================================================

    def test_column_style_on_numbers
      row = Row.new([1, 2.5, 3], 1, :column_styles => [nil, ' s="6"', ' s="7"'])
      expected = '<row r="1"><c r="A1" t="n"><v>1</v></c><c r="B1" s="6" t="n"><v>2.5</v></c><c r="C1" s="7" t="n"><v>3</v></c></row>'
      actual = row.to_xml
      assert_equal expected, actual
    end

    def test_column_style_replaces_date_and_time_styles
      row = Row.new([Date.new(1900, 1, 1), Time.utc(1900, 1, 1, 12)], 1, :column_styles => [' s="6"', ' s="6"'])
      expected = '<row r="1"><c r="A1" s="6"><v>2.0</v></c><c r="B1" s="6"><v>2.5</v></c></row>'
      actual = row.to_xml
      assert_equal expected, actual
    end

    def test_column_style_on_auto_formatted_text
      row = Row.new(['1.5'], 1, :auto_format => true, :column_styles => [' s="6"'])
      expected = '<row r="1"><c r="A1" s="6" t="n"><v>1.5</v></c></row>'
      actual = row.to_xml
      assert_equal expected, actual
    end

    def test_column_style_ignored_for_strings_and_booleans
      row = Row.new(['foo', true], 1, :column_styles => [' s="6"', ' s="6"'])
      expected = '<row r="1"><c r="A1" t="inlineStr"><is><t>foo</t></is></c><c r="B1" t="b"><v>1</v></c></row>'
      actual = row.to_xml
      assert_equal expected, actual
    end

    def test_column_style_beyond_styled_columns
      row = Row.new([1, 2], 1, :column_styles => [' s="6"'])
      expected = '<row r="1"><c r="A1" s="6" t="n"><v>1</v></c><c r="B1" t="n"><v>2</v></c></row>'
      actual = row.to_xml
      assert_equal expected, actual
    end

    def test_column_style_ignored_for_header_row
      row = Row.new([1], 1, :column_styles => [' s="6"'], is_header: true)
      expected = '<row r="1"><c r="A1" s="3" t="n"><v>1</v></c></row>'
      actual = row.to_xml
      assert_equal expected, actual
    end

    # =========================================================================
    # Header rows
    # =========================================================================

    def test_header_string_column
      row = Row.new(['hello'], 1, is_header: true)
      expected = '<row r="1"><c r="A1" s="3" t="inlineStr"><is><t>hello</t></is></c></row>'
      actual = row.to_xml
      assert_equal expected, actual
    end

    def test_header_symbol_column
      row = Row.new([:hello], 1, is_header: true)
      expected = '<row r="1"><c r="A1" s="3" t="inlineStr"><is><t>hello</t></is></c></row>'
      actual = row.to_xml
      assert_equal expected, actual
    end

    def test_header_boolean_column
      row = Row.new([true], 1, is_header: true)
      actual = row.to_xml
      expected = '<row r="1"><c r="A1" s="3" t="b"><v>1</v></c></row>'
      assert_equal expected, actual
      row = Row.new([false], 1, is_header: true)
      actual = row.to_xml
      expected = '<row r="1"><c r="A1" s="3" t="b"><v>0</v></c></row>'
      assert_equal expected, actual
    end

    def test_header_text_boolean_column
      row = Row.new(['true'], 1, :auto_format => true, is_header: true)
      actual = row.to_xml
      expected = '<row r="1"><c r="A1" s="3" t="b"><v>1</v></c></row>'
      assert_equal expected, actual
      row = Row.new(['false'], 1, :auto_format => true, is_header: true)
      actual = row.to_xml
      expected = '<row r="1"><c r="A1" s="3" t="b"><v>0</v></c></row>'
      assert_equal expected, actual
    end

    def test_header_integer_column
      row = Row.new([1], 1, is_header: true)
      actual = row.to_xml
      expected = '<row r="1"><c r="A1" s="3" t="n"><v>1</v></c></row>'
      assert_equal expected, actual
    end

    def test_header_text_integer_column
      row = Row.new(['1'], 1, :auto_format => true, is_header: true)
      actual = row.to_xml
      expected = '<row r="1"><c r="A1" s="3" t="n"><v>1</v></c></row>'
      assert_equal expected, actual
    end

    def test_header_float_column
      row = Row.new([1.5], 1, is_header: true)
      actual = row.to_xml
      expected = '<row r="1"><c r="A1" s="3" t="n"><v>1.5</v></c></row>'
      assert_equal expected, actual
    end

    def test_header_text_float_column
      row = Row.new(['1.5'], 1, :auto_format => true, is_header: true)
      actual = row.to_xml
      expected = '<row r="1"><c r="A1" s="3" t="n"><v>1.5</v></c></row>'
      assert_equal expected, actual
    end

    def test_header_date_column
      row = Row.new([Date.new(1900, 1, 1)], 1, is_header: true)
      actual = row.to_xml
      expected = '<row r="1"><c r="A1" s="4"><v>2.0</v></c></row>'
      assert_equal expected, actual
    end

    def test_header_text_date_column
      row = Row.new(['1900-01-01'], 1, :auto_format => true, is_header: true)
      actual = row.to_xml
      expected = '<row r="1"><c r="A1" s="4"><v>2.0</v></c></row>'
      assert_equal expected, actual
    end

    def test_header_invalid_text_date_column
      row = Row.new(['1900-02-29'], 1, :auto_format => true, is_header: true)
      actual = row.to_xml
      expected = '<row r="1"><c r="A1" s="3" t="inlineStr"><is><t>1900-02-29</t></is></c></row>'
      assert_equal expected, actual
    end

    def test_header_date_time_column
      row = Row.new([DateTime.new(1900, 1, 1, 12, 0, 0, '+00:00')], 1, is_header: true)
      actual = row.to_xml
      expected = '<row r="1"><c r="A1" s="5"><v>2.5</v></c></row>'
      assert_equal expected, actual
    end

    def test_header_text_date_time_column
      candidates = [
        '1900-01-01T12:00',
        '1900-01-01T12:00Z',
        '1900-01-01T12:00+00:00',
        '1900-01-01T12:00:00+00:00',
        '1900-01-01T12:00:00.000+00:00',
        '1900-01-01T12:00:00.000000000Z'
      ]
      candidates.each do |timestamp|
        row = Row.new([timestamp], 1, :auto_format => true, is_header: true)
        actual = row.to_xml
        expected = '<row r="1"><c r="A1" s="5"><v>2.5</v></c></row>'
        assert_equal expected, actual
      end
      row = Row.new(['1900-01-01T12'], 1, :auto_format => true, is_header: true)
      actual = row.to_xml
      expected = '<row r="1"><c r="A1" s="5"><v>2.5</v></c></row>'
      refute_equal expected, actual
    end

    def test_header_invalid_text_date_time_column
      row = Row.new(['1900-02-29T12:00'], 1, :auto_format => true, is_header: true)
      actual = row.to_xml
      expected = '<row r="1"><c r="A1" s="3" t="inlineStr"><is><t>1900-02-29T12:00</t></is></c></row>'
      assert_equal expected, actual
    end

    def test_header_time_column
      row = Row.new([Time.new(1900, 1, 1, 12, 0, 0, '+00:00')], 1, is_header: true)
      actual = row.to_xml
      expected = '<row r="1"><c r="A1" s="5"><v>2.5</v></c></row>'
      assert_equal expected, actual
    end

    def test_header_string_column_with_shared_string_table
      mock_sst = { 'hello' => 0 }
      row = Row.new(['hello'], 1, :sst => mock_sst, is_header: true)
      expected = '<row r="1"><c r="A1" s="3" t="s"><v>0</v></c></row>'
      actual = row.to_xml
      assert_equal expected, actual
    end

    def test_header_multiple_columns
      row = Row.new(['foo', nil, 23], 1, is_header: true)
      expected = '<row r="1"><c r="A1" s="3" t="inlineStr"><is><t>foo</t></is></c><c r="C1" s="3" t="n"><v>23</v></c></row>'
      actual = row.to_xml
      assert_equal expected, actual
    end


    # =========================================================================
    # Styled cells
    # =========================================================================

    def test_styled_cells
      stylesheet = Styles::Stylesheet.new
      cells = [
        Cell.new('Red fill', fill: { color: 'FF0000' }),
        nil,
        Cell.new(23, font: { bold: true, italic: true }),
        Cell.new(Date.new(1900, 1, 1), fill: { color: 'FF0000' }),
        'plain'
      ]
      expected = XML.strip(<<-XML)
        <row r="1">
          <c r="A1" s="6" t="inlineStr"><is><t>Red fill</t></is></c>
          <c r="C1" s="7" t="n"><v>23</v></c>
          <c r="D1" s="8"><v>2.0</v></c>
          <c r="E1" t="inlineStr"><is><t>plain</t></is></c>
        </row>
      XML
      assert_equal expected, Row.new(cells, 1, :stylesheet => stylesheet).to_xml
    end

    def test_styled_cell_types
      stylesheet = Styles::Stylesheet.new
      style = { fill: { color: 'FF0000' } }
      cells = [true, Time.utc(1900, 1, 1, 12), DateTime.new(1900, 1, 1, 12), :sym, 1.5].map { |v| Cell.new(v, style) }
      expected = XML.strip(<<-XML)
        <row r="1">
          <c r="A1" s="6" t="b"><v>1</v></c>
          <c r="B1" s="7"><v>2.5</v></c>
          <c r="C1" s="7"><v>2.5</v></c>
          <c r="D1" s="6" t="inlineStr"><is><t>sym</t></is></c>
          <c r="E1" s="6" t="n"><v>1.5</v></c>
        </row>
      XML
      assert_equal expected, Row.new(cells, 1, :stylesheet => stylesheet).to_xml
    end

    def test_empty_styled_cell_is_written
      stylesheet = Styles::Stylesheet.new
      cells = [Cell.new(nil, fill: { color: 'FF0000' }), Cell.new('', fill: { color: 'FF0000' })]
      expected = '<row r="1"><c r="A1" s="6"/><c r="B1" s="6"/></row>'
      assert_equal expected, Row.new(cells, 1, :stylesheet => stylesheet).to_xml
    end

    def test_styled_cell_with_sst_and_auto_format
      stylesheet = Styles::Stylesheet.new
      cells = [Cell.new('hello', font: { italic: true }), Cell.new('1.5', font: { italic: true })]
      mock_sst = { 'hello' => 0 }
      expected = '<row r="1"><c r="A1" s="6" t="s"><v>0</v></c><c r="B1" s="6" t="n"><v>1.5</v></c></row>'
      assert_equal expected, Row.new(cells, 1, :stylesheet => stylesheet, :sst => mock_sst, :auto_format => true).to_xml
    end

    def test_styled_cell_in_a_number_format_column_keeps_the_column_format
      stylesheet = Styles::Stylesheet.new
      num_fmt_id, column_style = stylesheet.column_style('0.0%')
      options = { :stylesheet => stylesheet, :column_styles => [column_style], :column_num_fmt_ids => [num_fmt_id] }
      row = Row.new([Cell.new(0.5, fill: { color: 'FF0000' })], 1, options)
      assert_equal '<row r="1"><c r="A1" s="7" t="n"><v>0.5</v></c></row>', row.to_xml
      assert_includes stylesheet.to_xml,
        '<xf numFmtId="166" fontId="0" fillId="2" borderId="0" xfId="0" applyFill="1" applyNumberFormat="1"/></cellXfs>'
    end

    def test_styled_cell_in_header_row
      stylesheet = Styles::Stylesheet.new
      row = Row.new([Cell.new('Title', fill: { color: 'FFFF00' })], 1, :stylesheet => stylesheet, :is_header => true)
      assert_equal '<row r="1"><c r="A1" s="6" t="inlineStr"><is><t>Title</t></is></c></row>', row.to_xml
    end

    def test_styled_cell_without_stylesheet
      assert_raises(Error) { Row.new([Cell.new('x', font: { bold: true })], 1).to_xml }
    end

  end
end
