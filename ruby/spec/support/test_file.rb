# coding: UTF-8

require 'fileutils'
require 'tmpdir'

class TestFile
  DIRECTORY = File.expand_path('../../../TestData', __dir__)
  TABLE_WITHOUT_BLANK_NUMBERS = '空白数値なし/テーブル.xlsx'

  class CleanupError < StandardError
    attr_reader :failures, :retained_copies

    def initialize(failures, retained_copies)
      @failures = failures
      @retained_copies = retained_copies
      details = failures.map { |path, error| "#{path}: #{error.class}: #{error.message}" }
      super((details + retained_copies.map { |path| "Retained copy: #{path}" }).join("\n"))
    end
  end

  def initialize
    @open_files = {}
    @copy_paths = []
  end

  def path(file_name)
    File.expand_path(file_name, DIRECTORY)
  end

  def copy(file_name)
    copy_path = File.join(Dir.mktmpdir('spreadsheet-as-data-spec'), File.basename(file_name))
    @copy_paths << copy_path
    FileUtils.cp(path(file_name), copy_path)
    copy_path
  end

  def open_book(file_name, *options)
    open_file(WorkBook, file_name, *options)
  end

  def open_package(file_name)
    open_file(Package, file_name)
  end

  def with_book(file_name)
    book = open_book(file_name)
    yield book
  ensure
    close_file(book) if book
  end

  def close
    failures = close_open_files
    failures.concat(remove_unheld_copies)
    raise CleanupError.new(failures, @copy_paths.dup) unless failures.empty?
  end

  private

  def open_file(file_class, file_name, *options)
    file_path = path(file_name)
    file = file_class.open(file_path, *options)
    @open_files[file] = file_path
    file
  end

  def close_file(file)
    file.close
    @open_files.delete(file)
  end

  def close_open_files
    @open_files.each_with_object([]) do |(file, file_path), failures|
      close_file(file)
    rescue StandardError => error
      failures << [file_path, error]
    end
  end

  def remove_unheld_copies
    @copy_paths.dup.each_with_object([]) do |copy_path, failures|
      next if @open_files.value?(copy_path)

      FileUtils.remove_entry(File.dirname(copy_path))
      @copy_paths.delete(copy_path)
    rescue StandardError => error
      failures << [copy_path, error]
    end
  end
end
