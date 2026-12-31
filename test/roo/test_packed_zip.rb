require "test_helper"

class TestRooPackedZip < Minitest::Test
  FORMATS = {
    Roo::Excelx => "xlsx",
    Roo::OpenOffice => "ods"
  }

  def test_parent_directory_entry_after_workbook
    assert_contained { |name| [name, "../", "../v.txt"] }
  end

  def test_parent_directory_entry_last
    assert_contained { |_name| ["v.txt", "../"] }
  end

  def test_parent_directory_entry_first
    assert_contained { |name| ["../", name] }
  end

  def test_parent_directory_file_entry
    assert_contained { |name| [name, "../v.txt"] }
  end

  def test_nested_parent_directory_entries
    assert_contained { |name| [name, "sub/", "sub/../", "sub/../../", "sub/../../v.txt"] }
  end

  def test_workbook_at_archive_root
    assert_opens { |name| [name] }
  end

  def test_workbook_in_subfolder
    assert_opens { |name| ["sub/", "sub/#{name}"] }
  end

  def test_workbook_in_nested_subfolder
    assert_opens { |name| ["sub/", "sub/deep/", "sub/deep/#{name}"] }
  end

  def test_workbook_in_subfolder_without_directory_entry
    assert_opens { |name| ["sub/#{name}"] }
  end

  def test_last_root_entry_wins
    assert_opens { |name| ["sub/", "other.txt", name, "sub/other.txt"] }
    assert_opens { |name| [name, "__MACOSX/._#{name}"] }
  end

  def test_archive_without_files
    each_format do |roo_class, extension|
      with_archive(["sub/"], extension) do |archive, _roo_tmp|
        assert_raises(ArgumentError) { roo_class.new(archive, packed: :zip) }
      end
    end
  end

  private

  def each_format
    FORMATS.each { |roo_class, extension| yield roo_class, extension }
  end

  def assert_contained
    each_format do |roo_class, extension|
      with_archive(yield("a.#{extension}"), extension) do |archive, roo_tmp|
        sentinel = File.join(roo_tmp, "v.txt")
        File.write(sentinel, "sentinel")
        root = File.dirname(roo_tmp)
        before = Dir.glob("**/*", File::FNM_DOTMATCH, base: root).sort

        begin
          roo_class.new(archive, packed: :zip).close
        rescue StandardError => e
          refute_nil e
        end

        assert_equal "sentinel", File.read(sentinel)
        assert_equal before, Dir.glob("**/*", File::FNM_DOTMATCH, base: root).sort
      end
    end
  end

  def assert_opens
    each_format do |roo_class, extension|
      with_archive(yield("numbers1.#{extension}"), extension) do |archive, _roo_tmp|
        workbook = roo_class.new(archive, packed: :zip)
        assert_equal 5, workbook.sheets.size
        assert_equal 1, workbook.cell("A", 1)
        workbook.close
      end
    end
  end

  def with_archive(names, extension)
    Dir.mktmpdir do |root|
      archive = File.join(root, "packed.#{extension}.zip")
      write_archive(archive, names, extension)
      roo_tmp = File.join(root, "roo_tmp")
      Dir.mkdir(roo_tmp)
      with_roo_tmp(roo_tmp) { yield archive, roo_tmp }
    end
  end

  def write_archive(archive, names, extension)
    workbook = File.binread(File.join(TESTDIR, "numbers1.#{extension}"))
    Zip::OutputStream.open(archive) do |zip|
      names.each do |name|
        zip.put_next_entry(name)
        next if name.end_with?("/")
        zip.write(File.extname(name) == ".#{extension}" && !name.include?("._") ? workbook : "overwritten")
      end
    end
  end

  def with_roo_tmp(path)
    previous = ENV["ROO_TMP"]
    ENV["ROO_TMP"] = path
    yield
  ensure
    ENV["ROO_TMP"] = previous
  end
end
