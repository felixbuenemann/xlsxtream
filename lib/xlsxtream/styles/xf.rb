# frozen_string_literal: true

module Xlsxtream
  module Styles
    # One <cellXfs> entry, the thing a cell's s="N" points at
    Xf = Struct.new(:num_fmt_id, :font_id, :fill_id, :centered)

    class Xf
      # The two fonts every workbook starts with (normal and bold header) get no applyFont,
      # to keep styles.xml unchanged for workbooks that style nothing
      FIRST_CUSTOM_FONT_ID = 2
      # Fills 0 and 1 are reserved by Excel (none and gray125)
      FIRST_CUSTOM_FILL_ID = 2

      def to_xml
        xml = String.new(%'<xf numFmtId="#{num_fmt_id}" fontId="#{font_id}" fillId="#{fill_id}" borderId="0" xfId="0"')
        xml << ' applyAlignment="1"' if centered
        xml << ' applyFill="1"' if fill_id >= FIRST_CUSTOM_FILL_ID
        xml << ' applyFont="1"' if font_id >= FIRST_CUSTOM_FONT_ID
        xml << ' applyNumberFormat="1"' unless num_fmt_id == 0
        if centered
          xml << '><alignment horizontal="center" vertical="center"/></xf>'
        else
          xml << '/>'
        end
      end
    end
  end
end
