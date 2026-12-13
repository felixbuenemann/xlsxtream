# frozen_string_literal: true
require "xlsxtream/errors"

module Xlsxtream
  module Styles
    module Color
      ARGB_PATTERN = /\A(?:\h{2})?\h{6}\z/

      # Excel wants ARGB, but people write RGB - "FF0000" and "#FF0000" become "FFFF0000"
      def self.argb(color)
        hex = color.to_s.delete_prefix('#').upcase
        fail Error, "Invalid color #{color.inspect}, must be RGB or ARGB hex like \"FF0000\"" unless hex.match?(ARGB_PATTERN)

        hex.length == 6 ? "FF#{hex}" : hex
      end
    end
  end
end
