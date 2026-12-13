# frozen_string_literal: true
require "xlsxtream/errors"
require "xlsxtream/xml"
require "xlsxtream/styles/color"

module Xlsxtream
  module Styles
    class Font
      FAMILY_IDS = {
        ''           => 0,
        'roman'      => 1,
        'swiss'      => 2,
        'modern'     => 3,
        'script'     => 4,
        'decorative' => 5
      }.freeze

      UNDERLINES = %w[single double singleAccounting doubleAccounting].freeze

      def initialize(bold: false, italic: false, strike: false, underline: nil, color: nil,
                     size: 12, name: 'Calibri', family: 'Swiss')
        @bold = bold ? true : false
        @italic = italic ? true : false
        @strike = strike ? true : false
        @underline = resolve_underline(underline)
        @color = color && Color.argb(color)
        @size = size.to_s
        @name = name.to_s
        @family_id = resolve_family_id(family)
      end

      # Same element order as Excel writes, not every consumer accepts any order
      def to_xml
        xml = String.new('<font>')
        xml << '<b val="1"/>' if @bold
        xml << '<i val="1"/>' if @italic
        xml << '<strike val="1"/>' if @strike
        xml << %'<u val="#{@underline}"/>' if @underline
        xml << %'<sz val="#{XML.escape_attr @size}"/>'
        xml << %'<color rgb="#{@color}"/>' if @color
        xml << %'<name val="#{XML.escape_attr @name}"/>'
        xml << %'<family val="#{@family_id}"/>'
        xml << '</font>'
      end

      def ==(other)
        other.is_a?(Font) && state == other.state
      end
      alias eql? ==

      def hash
        state.hash
      end

      protected

      def state
        [@bold, @italic, @strike, @underline, @color, @size, @name, @family_id]
      end

      private

      def resolve_underline(value)
        case value
        when nil, false then nil
        when true then 'single'
        else
          UNDERLINES.include?(value.to_s) or fail Error,
            "Invalid underline #{value.inspect}, must be true or one of #{UNDERLINES.map(&:inspect).join(', ')}"
          value.to_s
        end
      end

      def resolve_family_id(value)
        FAMILY_IDS[value.to_s.downcase] or fail Error,
          "Invalid font family #{value}, must be one of "\
          + FAMILY_IDS.keys.map(&:inspect).join(', ')
      end
    end
  end
end
