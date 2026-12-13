# frozen_string_literal: true
require 'test_helper'
require 'xlsxtream/styles/stylesheet'

module Xlsxtream
  module Styles
    class StylesheetTest < Minitest::Test
      def test_same_style_gets_the_same_index
        stylesheet = Stylesheet.new
        first = stylesheet.cell_style({ fill: { color: 'FF0000' } }, 0, false)
        again = stylesheet.cell_style({ fill: { color: 'FF0000' } }, 0, false)
        assert_equal ' s="6"', first
        assert_equal first, again
        assert_equal ' s="7"', stylesheet.cell_style({ fill: { color: '00FF00' } }, 0, false)
      end

      def test_changing_the_style_hash_after_use_does_not_change_the_cached_style
        stylesheet = Stylesheet.new
        style = { font: { bold: true } }
        assert_equal ' s="6"', stylesheet.cell_style(style, 0, false)
        style[:font][:italic] = true
        assert_equal ' s="7"', stylesheet.cell_style(style, 0, false)
        assert_equal ' s="6"', stylesheet.cell_style({ font: { bold: true } }, 0, false)
      end

      def test_empty_style_reuses_the_plain_cell_formats
        stylesheet = Stylesheet.new
        assert_equal ' s="0"', stylesheet.cell_style({}, 0, false)
        assert_equal ' s="1"', stylesheet.cell_style({}, stylesheet.date_format_id, false)
        assert_equal ' s="3"', stylesheet.cell_style({}, 0, true)
      end

      def test_bold_font_in_a_plain_cell_reuses_the_header_font
        stylesheet = Stylesheet.new
        stylesheet.cell_style({ font: { bold: true } }, 0, false)
        assert_includes stylesheet.to_xml,
          '<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0"/></cellXfs>'
      end

      def test_cell_font_inherits_the_workbook_font
        stylesheet = Stylesheet.new(font: { name: 'Comic Sans', size: 9, family: 'Script' })
        stylesheet.cell_style({ font: { italic: true, color: '#0000ff' } }, 0, false)
        assert_includes stylesheet.to_xml,
          '<font><i val="1"/><sz val="9"/><color rgb="FF0000FF"/><name val="Comic Sans"/><family val="4"/></font></fonts>'
      end

      def test_font_xml
        stylesheet = Stylesheet.new
        font = { bold: true, italic: true, strike: true, underline: 'double', size: 14, name: 'A & B' }
        stylesheet.cell_style({ font: font }, 0, false)
        assert_includes stylesheet.to_xml,
          '<font><b val="1"/><i val="1"/><strike val="1"/><u val="double"/><sz val="14"/>' \
          '<name val="A &amp; B"/><family val="2"/></font></fonts>'
      end

      # Fills 0 and 1 are reserved by Excel, the first custom fill must come after them
      def test_custom_fills_start_after_the_reserved_ones
        stylesheet = Stylesheet.new
        stylesheet.cell_style({ fill: { color: 'FF0000' } }, 0, false)
        stylesheet.cell_style({ fill: { pattern: 'lightGrid', color: '80112233' } }, 0, false)
        assert_includes stylesheet.to_xml,
          '<fills count="4">' \
            '<fill><patternFill patternType="none"/></fill>' \
            '<fill><patternFill patternType="gray125"/></fill>' \
            '<fill><patternFill patternType="solid"><fgColor rgb="FFFF0000"/></patternFill></fill>' \
            '<fill><patternFill patternType="lightGrid"><fgColor rgb="80112233"/></patternFill></fill>' \
          '</fills>'
        assert_includes stylesheet.to_xml,
          '<xf numFmtId="0" fontId="0" fillId="2" borderId="0" xfId="0" applyFill="1"/>'
      end

      def test_header_cell_style_stays_bold_and_centered
        stylesheet = Stylesheet.new
        assert_equal ' s="6"', stylesheet.cell_style({ fill: { color: 'FFFF00' } }, 0, true)
        assert_includes stylesheet.to_xml,
          '<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyAlignment="1" applyFill="1">' \
            '<alignment horizontal="center" vertical="center"/>' \
          '</xf></cellXfs>'
      end

      def test_style_number_format_wins_over_the_value_format
        stylesheet = Stylesheet.new
        stylesheet.cell_style({ number_format: 'dd/mm/yyyy' }, stylesheet.date_format_id, false)
        xml = stylesheet.to_xml
        assert_includes xml, '<numFmt numFmtId="166" formatCode="dd/mm/yyyy"/>'
        assert_includes xml, '<xf numFmtId="166" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs>'
      end

      def test_number_formats_are_shared_with_columns_and_date_options
        stylesheet = Stylesheet.new(date_format: 'dd/mm/yyyy')
        num_fmt_id, column_style = stylesheet.column_style('dd/mm/yyyy')
        assert_equal stylesheet.date_format_id, num_fmt_id
        assert_equal ' s="1"', column_style
        assert_equal ' s="1"', stylesheet.cell_style({ number_format: 'dd/mm/yyyy' }, 0, false)
      end

      def test_identical_date_and_datetime_formats_keep_the_fixed_indexes
        stylesheet = Stylesheet.new(date_format: 'yyyy', datetime_format: 'yyyy')
        assert_includes stylesheet.to_xml, '<cellXfs count="6">'
      end

      def test_invalid_styles_are_refused
        stylesheet = Stylesheet.new
        assert_raises(Error) { stylesheet.cell_style({ border: {} }, 0, false) }
        assert_raises(Error) { stylesheet.cell_style({ fill: { color: 'red' } }, 0, false) }
        assert_raises(Error) { stylesheet.cell_style({ fill: { pattern: 'polkaDots' } }, 0, false) }
        assert_raises(Error) { stylesheet.cell_style({ font: { underline: 'wavy' } }, 0, false) }
        assert_raises(Error) { stylesheet.cell_style({ font: { family: 'Foo' } }, 0, false) }
        assert_raises(ArgumentError) { stylesheet.cell_style({ font: { weight: 700 } }, 0, false) }
      end
    end
  end
end
