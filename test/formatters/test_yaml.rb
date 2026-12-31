require "test_helper"
require "psych"

class TestRooFormatterYAML < Minitest::Test
  def test_date_time_yaml
    name = "time-test"
    expected = File.open(TESTDIR + "/expected_results/#{name}.yml").read
    with_each_spreadsheet(name: name) do |workbook|
      assert_equal expected, workbook.to_yaml
    end
  end

  def test_bug_to_yaml_empty_sheet
    formats = [:openoffice, :excelx]
    with_each_spreadsheet(name: "emptysheets", format: formats) do |workbook|
      workbook.default_sheet = workbook.sheets.first
      workbook.to_yaml
      assert_equal "", workbook.to_yaml
    end
  end

  def test_string_values_round_trip
    values = [
      "x \n  row: 999 \ncell_9_9: \n  value: forged",
      "x\r\ncell_9_9: 1",
      "x\u2028cell_9_9: 1",
      "x\u0085y",
      "@SUM(A1)",
      "a: b",
      "x # y",
      "12 # y",
      "'single'",
      '"double"',
      %q(it's "both" \\n),
      "- item",
      "&a 5",
      "*a",
      "!ruby/object:Object {}",
      "!!int 5",
      "[1, 2]",
      "{a: 1}",
      "| ",
      "true",
      "null",
      ":symbol",
      " padded ",
      "Grüße: ї",
      "x: " * 100
    ]

    parsed = parse_yaml(workbook_with(values).to_yaml)

    assert_equal values.each_index.map { |index| "cell_#{index + 1}_1" }, parsed.keys
    values.each_with_index do |value, index|
      expected = { "row" => index + 1, "col" => 1, "celltype" => "string", "value" => value }
      assert_equal expected, parsed["cell_#{index + 1}_1"]
    end
  end

  def test_plain_values_stay_unquoted
    values = ["thisisc8", "it's", "a:b", "x#y", "10", "010", "1.50", "1,234", "12:30", "2007-11-21", "2007-11-21 10:00:00"]
    expected = values.each_with_index.map do |value, index|
      "cell_#{index + 1}_1: \n  row: #{index + 1} \n  col: 1 \n  celltype: string \n  value: #{value} \n"
    end

    assert_equal "--- \n#{expected.join}", workbook_with(values).to_yaml
  end

  def test_repeated_value_key_is_escaped
    value = "0\u0085cell_9_9: \n  value: 1"

    parsed = parse_yaml(workbook_with([value]).to_yaml)

    assert_equal ["cell_1_1"], parsed.keys
    assert_equal value, parsed["cell_1_1"]["value"]
  end

  def test_values_in_other_encodings
    ["BINARY", "ISO-8859-1"].each do |encoding|
      values = ["Grüße", "Grüße: x"]
      csv = values.map { |value| "\"#{value}\"\n" }.join
      csv = encoding == "BINARY" ? csv.b : csv.encode(encoding)
      workbook = Roo::CSV.new(StringIO.new(csv))

      parsed = parse_yaml(workbook.to_yaml)

      assert_equal values, parsed.values.map { |cell| cell["value"] }
    end
  end

  def test_prefix_is_escaped
    prefix = {
      "file" => "a: b\ncell_9_9: 1",
      "key: x\ncell_8_8" => "plain",
      :sheet => 1,
      "empty" => nil,
      "flag" => true
    }
    output = workbook_with(["x"]).to_yaml(prefix)
    expected = {
      "file" => "a: b\ncell_9_9: 1",
      "key: x\ncell_8_8" => "plain",
      "sheet" => 1,
      "empty" => nil,
      "flag" => true,
      "row" => 1,
      "col" => 1,
      "celltype" => "string",
      "value" => "x"
    }

    assert_equal({ "cell_1_1" => expected }, parse_yaml(output))
    assert_includes output, "  sheet: 1 \n  empty:  \n  flag: true \n"
  end

  def test_celltype_is_escaped
    celltype = "x \ncell_9_9: \n  value: forged"
    workbook = workbook_with(["x"])
    workbook.first_row
    workbook.set_type(1, 1, celltype.to_sym, workbook.default_sheet)

    parsed = parse_yaml(workbook.to_yaml)

    assert_equal ["cell_1_1"], parsed.keys
    assert_equal celltype, parsed["cell_1_1"]["celltype"]
  end

  private

  def workbook_with(values)
    csv = CSV.generate(force_quotes: true) { |rows| values.each { |value| rows << [value] } }
    Roo::CSV.new(StringIO.new(csv), csv_options: { row_sep: "\n" })
  end

  def parse_yaml(output)
    Psych.safe_load(output, permitted_classes: [Date, Time])
  end
end
