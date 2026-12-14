# Xlsxtream

[![Gem Version](https://badge.fury.io/rb/xlsxtream.svg)](https://rubygems.org/gems/xlsxtream)

Xlsxtream is a streaming writer for XLSX spreadsheets. It supports multiple worksheets and optional string
deduplication via a shared string table (SST). Its purpose is to replace CSV for large exports, because using
CSV in Excel is very buggy and error prone. It's very efficient and can quickly write millions of rows with
low memory usage.

Xlsxtream supports basic cell styling (fonts, fills and number formats), but not charts, comments and a myriad of
other [OOXML](https://en.wikipedia.org/wiki/Office_Open_XML) features. If you are looking for a
fully featured solution take a look at [caxslx](https://github.com/caxlsx/caxlsx).

Xlsxtream supports writing to files or IO-like objects, data is flushed as the ZIP compressor sees fit.

## Installation

Add this line to your application's Gemfile:

```ruby
gem 'xlsxtream'
```

And then execute:

    $ bundle

Or install it yourself as:

    $ gem install xlsxtream

## Usage

```ruby
# Creates a new workbook file, write and close it at the end of the block
Xlsxtream::Workbook.open('my_data.xlsx') do |xlsx|
  xlsx.write_worksheet 'Sheet1' do |sheet|
    # Boolean, Date, Time, DateTime and Numeric are properly mapped
    sheet << [true, Date.today, 'hello', 'world', 42, 3.14159265359, 42**13]
  end
end

io = StringIO.new
xlsx = Xlsxtream::Workbook.new(io)

# Number of columns doesn't have to match
xlsx.write_worksheet 'Sheet1' do |sheet|
  sheet << ['first', 'row']
  sheet << ['second', 'row', 'with', 'more colums']
end

# Write multiple worksheets with custom names
xlsx.write_worksheet 'AppendixSheet' do |sheet|
  sheet.add_row ['Timestamp', 'Comment']
  sheet.add_row [Time.now, 'Good times']
  sheet.add_row [Time.now, 'Time-machine']
end

# If you have highly repetitive data, you can enable Shared String Tables (SST)
# for the workbook or a single worksheet. The SST has to be kept in memory,
# so do not use it if you have a huge amount of rows or a little duplication
# of content across cells. A single SST is used for the whole workbook.
xlsx.write_worksheet(name: 'SheetWithSST', use_shared_strings: true) do |sheet|
  sheet << ['the', 'same', 'old', 'story']
  sheet << ['the', 'old', 'same', 'story']
  sheet << ['old', 'the', 'same', 'story']
end

# Strings in numeric or date/time format can be auto-detected and formatted
# appropriately. This is a convenient way to avoid an Excel-warning about
# "Number stored as text". Dates and times must be in the ISO-8601 format and
# numeric values must contain only numbers and an optional decimal separator.
# The strings true and false are detected as boolean values.
xlsx.write_worksheet(name: 'SheetWithAutoFormat', auto_format: true) do |sheet|
  # these two rows will be identical in the xlsx-output
  sheet << [true, 11.85, DateTime.parse('2050-01-01T12:00'), Date.parse('1984-01-01')]
  sheet << ['true', '11.85', '2050-01-01T12:00', '1984-01-01']
end

# You can also create worksheet without a block, using the `add_worksheet` method.
# It can be only used sequentially, so remember to manually close the worksheet
# when you are done (before opening a new one).
worksheet = xls.add_worksheet(name: 'SheetWithoutBlock')
worksheet << ['some', 'data']
worksheet.close

# Writes metadata and ZIP archive central directory
xlsx.close
# Close IO object
io.close

# Changing the default font from Calibri, 12pt, Swiss
Xlsxtream::Workbook.new(io, font: {
  name: 'Times New Roman',
  size: 10, # size in pt
  family: 'Roman' # Swiss, Modern, Script, Decorative
})

# Dates and times are written as ISO-8601 (yyyy-mm-dd and yyyy-mm-dd hh:mm:ss)
# by default, so the file looks the same on every machine. Pass :locale to use
# Excel's built-in formats 14 and 22 instead, which render according to the
# regional settings of whoever opens the file - or pass any Excel number format code.
Xlsxtream::Workbook.new(io, date_format: :locale, datetime_format: :locale)
Xlsxtream::Workbook.new(io, date_format: 'dd.mm.yyyy', datetime_format: 'dd.mm.yyyy hh:mm')
# A [$-xxx] locale tag pins the language of month and day names, regardless
# of the viewer's settings - this shows "25. März 2026" everywhere
Xlsxtream::Workbook.new(io, date_format: '[$-407]d. mmmm yyyy')

# Treat the first output row as a header, using bold and centred text
Xlsxtream::Workbook.new(io, has_header_row: true)

# Write empty cells for nil values and empty strings, instead of
# leaving them out of the XML. Also available as a worksheet option.
Xlsxtream::Workbook.new(io, include_blanks: true)

# Specifying column widths in pixels or characters; 3 column example;
# "pixel" widths appear to be *relative* to an assumed 11pt Calibri
# font, so if selecting a different font or size (see above), do not
# adjust widths to match. Calculate pixel widths for 11pt Calibri.
Xlsxtream::Workbook.new(io, columns: [
  { width_pixels: 33 },
  { width_chars: 7 },
  { width_chars: 24 }
])
# The :columns option can also be given to write_worksheet, so it's
# possible to have multiple worksheets with different column widths.

# Freezing the first row and/or first columns so they stay visible while
# scrolling. Also available as a workbook option.
Xlsxtream::Workbook.open(io) do |xlsx|
  xlsx.write_worksheet 'Sheet1', freeze_rows: 1, freeze_columns: 2 do |sheet|
    # ...
  end
end

# Adding filter buttons to the columns of the written rows (the first row
# is used as the filter header). Also available as a workbook option.
Xlsxtream::Workbook.open(io) do |xlsx|
  xlsx.write_worksheet 'Sheet1', auto_filter: true do |sheet|
    # ...
  end
end

# Number format for all numbers in a workbook or worksheet, using an Excel
# format code. Dates, times, strings and the header row are not affected,
# and a column's :number_format wins over it.
Xlsxtream::Workbook.new(io, number_format: '#,##0')

# Number formats for numbers, dates and times, per column, using Excel
# format codes. Strings, booleans and the header row are not affected.
# In a column with a number format it overrides :date_format and
# :datetime_format for that column.
Xlsxtream::Workbook.new(io, columns: [
  {},
  { number_format: '"$"#,##0.00' },
  { number_format: '0.0%' },
  { number_format: 'dd/mm/yyyy' }
])

# Individual cells can be styled by wrapping the value in a Cell. Supported
# are :font (bold, italic, strike, underline, color, size, name, family),
# :fill (color, pattern) and :number_format. Colors are RGB or ARGB hex.
# Fonts start from the workbook :font option, and each distinct style is
# written to styles.xml once. Plain values are written as before, but a
# styled cell takes roughly 3x as long as a plain one, so style what needs
# it rather than every cell. A styled cell in the header row stays bold and
# centered, and a styled number or date keeps its column's number format
# unless the style has its own.
Xlsxtream::Workbook.open(io) do |xlsx|
  xlsx.write_worksheet 'Styled' do |sheet|
    sheet << [Xlsxtream::Cell.new('Overdue', fill: { color: 'FF0000' }), 'no style here']
    sheet << [Xlsxtream::Cell.new('Total', font: { bold: true, italic: true })]
    sheet << [Xlsxtream::Cell.new(0.25, number_format: '0.0%', font: { color: '0000FF' })]
  end
end


# Output from Rails (will stream without buffering)
class ReportsController < ApplicationController
  include ZipKit::RailsStreaming
  EXCEL_CONTENT_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

  def download
    zip_kit_stream(filename: "report.xlsx", type: EXCEL_CONTENT_TYPE) do |zip_kit_streamer|
      Xlsxtream::Workbook.open(zip_kit_streamer) do |xlsx|
        xlsx.write_worksheet 'Sheet1' do |sheet|
          # Boolean, Date, Time, DateTime and Numeric are properly mapped
          sheet << [true, Date.today, 'hello', 'world', 42, 3.14159265359, 42**13]
        end
      end
    end
  end
end
```

## Compatibility

The current version of Xlsxtream requires at least Ruby 2.6

If you are using an older Ruby version you can use the following in your Gemfile:

```ruby
gem 'xlsxtream', '< 3'
```

## Development

After checking out the repo, run `bin/setup` to install dependencies. Then, run `rake test` to run the tests. You can also run `bin/console` for an interactive prompt that will allow you to experiment.

To install this gem onto your local machine, run `bundle exec rake install`. To release a new version, update the version number in `version.rb`, and then run `bundle exec rake release`, which will create a git tag for the version, push git commits and tags, and push the `.gem` file to [rubygems.org](https://rubygems.org).

### Benchmarks

`test/bench/` holds benchmarks which compare the working tree against a git ref, running
each version in fresh, alternating Ruby processes:

```sh
ruby test/bench/compare.rb test/bench/row_dispatch_bench.rb master
ACTIVE_SUPPORT=1 ruby test/bench/compare.rb test/bench/row_dispatch_bench.rb master
```

## Contributing

Bug reports and pull requests are welcome on GitHub at https://github.com/felixbuenemann/xlsxtream.


## License

The gem is available as open source under the terms of the [MIT License](http://opensource.org/licenses/MIT).
