# frozen_string_literal: true

module Roo
  class Excelx
    # Merge sources can occur before the requested offset. Keep only the XML
    # for the active sources and decode it when a row is actually requested.
    class StreamingRanges
      LinkRange = Data.define(:start, :finish, :target)

      def initialize(merges, links, read_cell)
        @read_cell = read_cell
        @merges = merges
        @pending_links = links.sort_by { |link| -link.start.row }
        @active_links = {}
        @active_merges = {}
        @row_number = 0
      end

      def advance(row)
        @row_number = next_row_number(row)
        @active_merges.delete_if { |finish, _| finish.row < @row_number }
        advance_links

        starts = @merges[@row_number]
        return unless starts

        each_column(row) do |column, cell|
          finish = starts[column]
          next unless finish && cell.element_children.any?

          # A node keeps its document alive, so detach it from the rest of the row.
          document = Nokogiri::XML::Document.new
          document.root = cell.dup(1, document)
          @active_merges[finish] = [column, document.root, @active_links[column]&.target]
        end
      end

      def each_cell(row)
        cells = {}
        @active_merges.each do |finish, (start, source, link)|
          start.upto(finish.column) do |column|
            # A formula without a cached value or an empty inline string has nothing to copy.
            cell = @read_cell.call(source, link, Coordinate.new(@row_number, column), false)
            break unless cell

            cells[column] = cell
          end
        end
        each_column(row) do |column, cell|
          cells[column] ||= @read_cell.call(cell, @active_links[column]&.target, Coordinate.new(@row_number, column))
        end
        cells.sort.each { |_, cell| yield cell }
      end

      private

      def next_row_number(row)
        return row["r"].to_i if row["r"]

        # A sparse row can omit its index even when a later cell has a reference.
        cell = row.element_children.find { |element| element.name == "c" && element["r"] }
        cell ? Roo::Utils.extract_coordinate(cell["r"]).row : @row_number + 1
      end

      def each_column(row)
        column = 0
        row.element_children.each do |cell|
          next unless cell.name == "c"

          column = cell["r"] ? Roo::Utils.extract_coordinate(cell["r"]).column : column + 1
          yield column, cell
        end
      end

      def advance_links
        @active_links.delete_if { |_, link| link.finish.row < @row_number }
        while (link = @pending_links.last) && link.start.row <= @row_number
          @pending_links.pop
          next if link.finish.row < @row_number

          link.start.column.upto(link.finish.column) { |column| @active_links[column] = link }
        end
      end
    end
  end
end
