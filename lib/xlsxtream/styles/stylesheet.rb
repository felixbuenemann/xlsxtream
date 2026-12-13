# frozen_string_literal: true
require "xlsxtream/errors"
require "xlsxtream/xml"
require "xlsxtream/styles/font"
require "xlsxtream/styles/fill"
require "xlsxtream/styles/xf"

module Xlsxtream
  module Styles
    # Collects the number formats, fonts, fills and cell formats (xfs) used in a workbook
    # and writes them as styles.xml. Every distinct one is written once, in order of first use.
    class Stylesheet
      DEFAULT_DATE_FORMAT = 'yyyy\\-mm\\-dd'
      DEFAULT_DATETIME_FORMAT = 'yyyy\\-mm\\-dd hh:mm:ss'

      # Built-in formats which Excel renders using the locale of the viewing machine
      LOCALE_DATE_FORMAT_ID = 14
      LOCALE_DATETIME_FORMAT_ID = 22

      FIRST_CUSTOM_FORMAT_ID = 164

      BASE_FONT_OPTIONS = [:size, :name, :family].freeze
      CELL_STYLE_KEYS = [:font, :fill, :number_format].freeze

      attr_reader :date_format_id, :datetime_format_id

      def initialize(options = {})
        @num_fmts = {}
        @fonts = {}
        @fills = {}
        @xfs = []
        @xf_ids = {}
        # Rows pass the same style Hash for every cell of a column, so look it up without
        # allocating a key - per header-ness, then per numFmtId the value would otherwise get
        @cell_styles = { false => {}, true => {} }

        @date_format_id = resolve_num_fmt(options, :date_format, DEFAULT_DATE_FORMAT, LOCALE_DATE_FORMAT_ID)
        @datetime_format_id = resolve_num_fmt(options, :datetime_format, DEFAULT_DATETIME_FORMAT, LOCALE_DATETIME_FORMAT_ID)

        @base_font_options = (options[:font] || {}).slice(*BASE_FONT_OPTIONS)
        font_id(Font.new(**@base_font_options))
        font_id(Font.new(**@base_font_options, bold: true))
        fill_id(Fill.new)
        fill_id(Fill.new(pattern: 'gray125'))

        # Rows write these indexes as s="1" to s="5" without asking, so they are added
        # unconditionally - with equal date and datetime formats xf 1 and 2 are identical
        [[0, false], [1, true]].each do |font_id, centered|
          [0, @date_format_id, @datetime_format_id].each do |num_fmt_id|
            add_xf(Xf.new(num_fmt_id, font_id, 0, centered))
          end
        end
      end

      def num_fmt_id(format_code)
        @num_fmts[format_code] ||= FIRST_CUSTOM_FORMAT_ID + @num_fmts.size
      end

      # Returns the numFmtId and the s="N" attribute for a column with a number format
      def column_style(format_code)
        num_fmt_id = num_fmt_id(format_code.to_s)
        [num_fmt_id, %Q{ s="#{xf_id(Xf.new(num_fmt_id, 0, 0, false))}"}]
      end

      # Returns the s="N" attribute for a Cell style. +num_fmt_id+ is what the cell value would
      # get unstyled (date, time, column format or 0), the style's own :number_format wins over it.
      def cell_style(style, num_fmt_id, header)
        by_format = @cell_styles[header][num_fmt_id] ||= {}
        by_format[style] || (by_format[copy_style(style)] = build_cell_style(style, num_fmt_id, header))
      end

      def to_xml
        xml = String.new('<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">')
        unless @num_fmts.empty?
          xml << %'<numFmts count="#{@num_fmts.size}">'
          @num_fmts.each do |format_code, id|
            xml << %'<numFmt numFmtId="#{id}" formatCode="#{XML.escape_attr format_code}"/>'
          end
          xml << '</numFmts>'
        end
        xml << %'<fonts count="#{@fonts.size}">'
        @fonts.each_key { |font| xml << font.to_xml }
        xml << %'</fonts><fills count="#{@fills.size}">'
        @fills.each_key { |fill| xml << fill.to_xml }
        xml << '</fills><borders count="1"><border/></borders>'
        xml << '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
        xml << %'<cellXfs count="#{@xfs.size}">'
        @xfs.each { |xf| xml << xf.to_xml }
        xml << '</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>'
        xml << '<dxfs count="0"/><tableStyles count="0" defaultTableStyle="TableStyleMedium9" defaultPivotStyle="PivotStyleLight16"/>'
        xml << '</styleSheet>'
      end

      private

      def resolve_num_fmt(options, option_name, default_format_code, locale_format_id)
        format = options.fetch(option_name, nil) || default_format_code
        case format
        when :locale
          locale_format_id
        when String
          num_fmt_id(format)
        else
          fail Error, "Invalid #{option_name} #{format.inspect}, must be :locale or a format code String"
        end
      end

      def build_cell_style(style, num_fmt_id, header)
        unknown_keys = style.keys - CELL_STYLE_KEYS
        unless unknown_keys.empty?
          fail Error, "Invalid cell style #{unknown_keys.map(&:inspect).join(', ')}, must be one of #{CELL_STYLE_KEYS.map(&:inspect).join(', ')}"
        end

        font_options = @base_font_options
        font_options = font_options.merge(bold: true) if header
        font_options = font_options.merge(style[:font]) if style[:font]
        font_id = font_id(Font.new(**font_options))
        fill_id = style[:fill] ? fill_id(Fill.new(**style[:fill])) : 0
        num_fmt_id = num_fmt_id(style[:number_format].to_s) if style[:number_format]

        %Q{ s="#{xf_id(Xf.new(num_fmt_id, font_id, fill_id, header))}"}
      end

      # The caller may change its Hash later, which must not change what is cached for it
      def copy_style(style)
        style.to_h { |key, value| [key, value.is_a?(Hash) ? value.dup.freeze : value] }.freeze
      end

      def font_id(font)
        @fonts[font] ||= @fonts.size
      end

      def fill_id(fill)
        @fills[fill] ||= @fills.size
      end

      def xf_id(xf)
        @xf_ids[xf] ||= add_xf(xf)
      end

      def add_xf(xf)
        @xf_ids[xf] ||= @xfs.size
        @xfs << xf
        @xfs.size - 1
      end
    end
  end
end
