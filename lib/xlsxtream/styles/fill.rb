# frozen_string_literal: true
require "xlsxtream/errors"
require "xlsxtream/styles/color"

module Xlsxtream
  module Styles
    class Fill
      # https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.spreadsheet.patternvalues
      PATTERNS = %w[
        none solid mediumGray darkGray lightGray darkHorizontal darkVertical darkDown darkUp
        darkGrid darkTrellis lightHorizontal lightVertical lightDown lightUp lightGrid
        lightTrellis gray125 gray0625
      ].freeze

      def initialize(color: nil, pattern: nil)
        @color = color && Color.argb(color)
        @pattern = (pattern || (@color ? 'solid' : 'none')).to_s
        PATTERNS.include?(@pattern) or fail Error,
          "Invalid fill pattern #{pattern.inspect}, must be one of #{PATTERNS.map(&:inspect).join(', ')}"
      end

      def to_xml
        if @color
          %'<fill><patternFill patternType="#{@pattern}"><fgColor rgb="#{@color}"/></patternFill></fill>'
        else
          %'<fill><patternFill patternType="#{@pattern}"/></fill>'
        end
      end

      def ==(other)
        other.is_a?(Fill) && state == other.state
      end
      alias eql? ==

      def hash
        state.hash
      end

      protected

      def state
        [@pattern, @color]
      end
    end
  end
end
