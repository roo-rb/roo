# frozen_string_literal: true

require "spec_helper"

# Cells of type t="d" hold an ISO 8601 value in <v> instead of a serial number
# (https://github.com/roo-rb/roo/issues/593).
RSpec.describe "Roo::Excelx cells of type t=\"d\"" do
  subject(:xlsx) { Roo::Excelx.new("test/files/iso_8601_dates.xlsx") }

  it "reads an ISO date with a date format as a Date" do
    expect(xlsx.cell(1, 1)).to eq Date.new(2026, 5, 18)
    expect(xlsx.cell(1, 1)).to be_a Date
  end

  it "drops the time of an ISO datetime under a date-only format" do
    expect(xlsx.cell(2, 1)).to eq Date.new(2026, 5, 18)
  end

  it "reads an ISO datetime with a datetime format as a DateTime" do
    expect(xlsx.cell(3, 1)).to eq DateTime.new(2026, 5, 18, 10, 30, 0)
  end

  it "reads an ISO date with a datetime format as a DateTime at midnight" do
    expect(xlsx.cell(4, 1)).to eq Date.new(2026, 5, 18)
  end

  it "still reads numeric serial dates and datetimes" do
    expect(xlsx.cell(5, 1)).to eq Date.new(2026, 5, 18)
    expect(xlsx.cell(6, 1)).to eq DateTime.new(2026, 5, 18, 10, 30, 0)
  end
end
