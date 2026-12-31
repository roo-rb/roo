require "date"
require "psych"

module Roo
  module Formatters
    module YAML
      # returns a rectangular area (default: all cells) as yaml-output
      # you can add additional attributes with the prefix parameter like:
      # oo.to_yaml({"file"=>"flightdata_2007-06-26", "sheet" => "1"})
      def to_yaml(prefix = {}, from_row = nil, from_column = nil, to_row = nil, to_column = nil, sheet = default_sheet)
        # return an empty string if there is no first_row, i.e. the sheet is empty
        return "" unless first_row

        from_row ||= first_row(sheet)
        to_row ||= last_row(sheet)
        from_column ||= first_column(sheet)
        to_column ||= last_column(sheet)

        result = String.new("--- \n")
        from_row.upto(to_row) do |row|
          from_column.upto(to_column) do |col|
            next if empty?(row, col, sheet)

            result << "cell_#{row}_#{col}: \n"
            prefix.each do|k, v|
              result << "  #{yaml_scalar(k)}: #{yaml_scalar(v)} \n"
            end
            result << "  row: #{row} \n"
            result << "  col: #{col} \n"
            result << "  celltype: #{yaml_scalar(celltype(row, col, sheet))} \n"
            value = cell(row, col, sheet)
            if celltype(row, col, sheet) == :time
              value = integer_to_timestring(value)
            end
            result << "  value: #{yaml_scalar(value)} \n"
          end
        end

        result
      end

      private

      def yaml_scalar(value)
        text = value.to_s
        text = text.dup.force_encoding(::Encoding::UTF_8) if text.encoding == ::Encoding::BINARY
        text = text.scrub
        utf8_text = text.encode(::Encoding::UTF_8)
        return text if plain_yaml?(value, utf8_text)

        stream = ::Psych.parse_stream('""')
        stream.children.first.root.value = utf8_text
        stream.to_yaml(nil, line_width: -1).chomp.encode(text.encoding)
      end

      def plain_yaml?(value, text)
        return false if text.match?(/[\r\n\u0085\u2028\u2029]/)

        source = "value: #{text} \n"
        parsed = ::Psych.safe_load(source, permitted_classes: [::Date, ::Time, ::Symbol])["value"]
        return true if [value, text].include?(parsed)

        case parsed
        when ::Numeric, ::Date, ::Time
          ::Psych.parse(source).root.children.last.value == text
        else
          false
        end
      rescue ::Psych::Exception
        false
      end
    end
  end
end
