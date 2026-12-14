# frozen_string_literal: true
require "date"
require "xlsxtream/xml"
require "xlsxtream/cell"
require "xlsxtream/errors"

module Xlsxtream
  class Row

    ENCODING = Encoding.find('UTF-8')

    NUMBER_PATTERN = /\A-?[0-9]+(\.[0-9]+)?\z/.freeze
    # ISO 8601 yyyy-mm-dd
    DATE_PATTERN = /\A[0-9]{4}-[0-9]{2}-[0-9]{2}\z/.freeze
    # ISO 8601 yyyy-mm-ddThh:mm:ss(.s)(Z|+hh:mm|-hh:mm)
    TIME_PATTERN = /\A[0-9]{4}-[0-9]{2}-[0-9]{2}T[0-9]{2}:[0-9]{2}(?::[0-9]{2}(?:\.[0-9]{1,9})?)?(?:Z|[+-][0-9]{2}:[0-9]{2})?\z/.freeze

    TRUE_STRING = 'true'.freeze
    FALSE_STRING = 'false'.freeze

    def initialize(row, rownum, options = {})
      @row = row
      @rownum = rownum
      @sst = options[:sst]
      @auto_format = options[:auto_format]
      @is_header = options[:is_header]
      @include_blanks = options[:include_blanks]
      # Per-column ' s="N"' for custom number formats, the header row keeps its own styles
      @column_styles = options[:column_styles] unless @is_header
      @column_num_fmt_ids = options[:column_num_fmt_ids] unless @is_header
      @number_style = options[:number_style] unless @is_header
      @number_num_fmt_id = options[:number_num_fmt_id] unless @is_header
      @stylesheet = options[:stylesheet]
    end

    def to_xml
      column = String.new('A')
      xml = String.new(%Q{<row r="#{@rownum}">})

      if @is_header
        normal_style = ' s="3"'
        date_style   = ' s="4"'
        time_style   = ' s="5"'
      else
        normal_style = ''
        date_style   = ' s="1"'
        time_style   = ' s="2"'
      end
      number_style = @number_style || normal_style

      index = -1
      @row.each do |value|
        index += 1

        if @auto_format && value.is_a?(String)
          value = auto_format(value)
        end

        # nil and String go first since they are the most common, and every `when`
        # is a `===` call - which gets slower with ActiveSupport loaded.
        # The cell reference is interpolated in place rather than built up front,
        # so skipped cells (nil, empty strings) allocate nothing.
        case value
        when nil
          xml << %Q{<c r="#{column}#{@rownum}"/>} if @include_blanks
        when String
          append_string(xml, column, value, normal_style)
        when Numeric
          xml << %Q{<c r="#{column}#{@rownum}"#{@column_styles&.[](index) || number_style} t="n"><v>#{value}</v></c>}
        when true, false
          xml << %Q{<c r="#{column}#{@rownum}"#{normal_style} t="b"><v>#{value ? 1 : 0}</v></c>}
        when Time
          xml << %Q{<c r="#{column}#{@rownum}"#{@column_styles&.[](index) || time_style}><v>#{time_to_oa_date(value)}</v></c>}
        when DateTime
          xml << %Q{<c r="#{column}#{@rownum}"#{@column_styles&.[](index) || time_style}><v>#{datetime_to_oa_date(value)}</v></c>}
        when Date
          xml << %Q{<c r="#{column}#{@rownum}"#{@column_styles&.[](index) || date_style}><v>#{date_to_oa_date(value)}</v></c>}
        when Cell
          append_cell(xml, column, value, index)
        else
          append_string(xml, column, value.to_s, normal_style)
        end

        column.next!
      end

      xml << '</row>'
    end

    private

    def append_string(xml, column, value, style)
      if value.empty?
        xml << %Q{<c r="#{column}#{@rownum}"/>} if @include_blanks
        return
      end

      value = value.encode(ENCODING) if value.encoding != ENCODING
      if @sst
        xml << %Q{<c r="#{column}#{@rownum}"#{style} t="s"><v>#{@sst[value]}</v></c>}
      else
        xml << %Q{<c r="#{column}#{@rownum}"#{style} t="inlineStr"><is><t>#{XML.escape_value(value)}</t></is></c>}
      end
    end

    # Kept apart from the loop in to_xml so unstyled values never pay for styling
    def append_cell(xml, column, cell, index)
      @stylesheet or fail Error, "Cannot write a styled Cell without a workbook stylesheet"

      value = cell.value
      value = auto_format(value) if @auto_format && value.is_a?(String)
      column_num_fmt_id = @column_num_fmt_ids&.[](index)

      case value
      when Numeric
        xml << %Q{<c r="#{column}#{@rownum}"#{cell_style(cell, column_num_fmt_id || @number_num_fmt_id || 0)} t="n"><v>#{value}</v></c>}
      when true, false
        xml << %Q{<c r="#{column}#{@rownum}"#{cell_style(cell, 0)} t="b"><v>#{value ? 1 : 0}</v></c>}
      when Time
        xml << %Q{<c r="#{column}#{@rownum}"#{cell_style(cell, column_num_fmt_id || @stylesheet.datetime_format_id)}><v>#{time_to_oa_date(value)}</v></c>}
      when DateTime
        xml << %Q{<c r="#{column}#{@rownum}"#{cell_style(cell, column_num_fmt_id || @stylesheet.datetime_format_id)}><v>#{datetime_to_oa_date(value)}</v></c>}
      when Date
        xml << %Q{<c r="#{column}#{@rownum}"#{cell_style(cell, column_num_fmt_id || @stylesheet.date_format_id)}><v>#{date_to_oa_date(value)}</v></c>}
      else
        value = value.to_s
        # A styled cell is written even when empty, a fill on a blank cell is still visible
        if value.empty?
          xml << %Q{<c r="#{column}#{@rownum}"#{cell_style(cell, 0)}/>}
        else
          append_string(xml, column, value, cell_style(cell, 0))
        end
      end
    end

    def cell_style(cell, num_fmt_id)
      @stylesheet.cell_style(cell.style, num_fmt_id, @is_header ? true : false)
    end

    # Detects and casts numbers, date, time in text
    def auto_format(value)
      case value
      when TRUE_STRING
        true
      when FALSE_STRING
        false
      when NUMBER_PATTERN
        value.include?('.') ? value.to_f : value.to_i
      when DATE_PATTERN
        Date.parse(value) rescue value
      when TIME_PATTERN
        DateTime.parse(value) rescue value
      else
        value
      end
    end

    # Converts Time instance to OLE Automation Date
    def time_to_oa_date(time)
      # Local dates are stored as UTC by truncating the offset:
      # 1970-01-01 00:00:00 +0200 => 1970-01-01 00:00:00 UTC
      # This is done because SpreadsheetML is not timezone aware.
      (time.to_f + time.utc_offset) / 86400 + 25569
    end

    # Converts DateTime instance to OLE Automation Date
    if RUBY_ENGINE == 'ruby'
      def datetime_to_oa_date(date)
        _, jd, df, sf, of = date.marshal_dump
        jd - 2415019 + (df + of + sf / 1e9) / 86400
      end
    else
      def datetime_to_oa_date(date)
        date.jd - 2415019 + (date.hour * 3600 + date.sec + date.sec_fraction.to_f) / 86400
      end
    end

    # Converts Date instance to OLE Automation Date
    def date_to_oa_date(date)
      (date.jd - 2415019).to_f
    end
  end
end
