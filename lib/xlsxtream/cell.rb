# frozen_string_literal: true

module Xlsxtream
  # Wraps a cell value to give it a style, for example:
  #
  #   Cell.new('Total', font: { bold: true }, fill: { color: 'FFFF00' })
  #   Cell.new(0.25, number_format: '0.0%')
  #
  # Supported style keys are :font, :fill and :number_format, see the README.
  class Cell
    attr_reader :value, :style

    def initialize(value, style = {})
      @value = value
      @style = style
    end
  end
end
