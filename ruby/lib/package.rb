require 'fileutils'
require 'tmpdir'

require 'zip'
require 'rexml/document'

require_relative 'package_part'
require_relative 'close_after_block'

class Package
  extend CloseAfterBlock

  def self.open(file_path, &block)
    close_after_block(Package.new(file_path), &block)
  end

  # 開いたファイルのパスです。
  attr_reader :file_path, :initialized_parts

  # 新しいインスタンスの初期化を行います。
  def initialize(file_path)
    @file_path = file_path
    @initialized_parts = []
    @parts = {}
    @extraction_directory = Dir.mktmpdir('spreadsheet-as-data')
    begin
      unzip_file
      @file = File.open(slashed_file_path)
    ensure
      remove_extraction_directory unless @file
    end
  end

  # ファイルの操作を終了し、ファイルを開放します。
  def close
    return if @closed

    @closed = true
    begin
      save_changes
    ensure
      begin
        @file.close unless @file.closed?
      ensure
        remove_extraction_directory
      end
    end
  end

  def root
    part('')
  end

  def part(uri)
    @parts[uri] ||= PackagePart.new(self, uri)
  end

  # ブック情報を記述してあるWorkBook.xmlドキュメントを取得します。
  def xml_document(part)
    #workbook.xmlのパスは変更するとExcelでも起動できなくなるため、変更には対応しません。
    archive_as_document(part.part_uri)
    rescue REXML::ParseException
  end

  def relation_tags(part)
    archive_as_document(part.rels_uri).get_elements('/Relationships/Relationship')
  end

  private

  def save_changes
    changed_parts = @initialized_parts.select(&:changed?)
    return if changed_parts.empty?

    changed_parts.each do |part|
      File.write(part_file_path(part.part_uri), part.xml_document.to_s)
    end

    original = File.expand_path(slashed_file_path)
    Dir.mktmpdir('spreadsheet-as-data-save', File.dirname(original)) do |directory|
      staged_archive = File.join(directory, File.basename(original))
      zip_file(staged_archive)
      @file.close
      File.rename(staged_archive, original)
    end
  end

  def archive_as_document(path)
    File.open(part_file_path(path)) {|file| REXML::Document.new(file) }
  end
  # ファイルのzip圧縮を解凍し、編集可能とします。
  def unzip_file
    Zip::File.open(slashed_file_path) do |zip|
      zip.each do |file|
        entry_name = file.name.force_encoding(Encoding::UTF_8)
        directory_entry = entry_name.end_with?('/')
        extraction_root = File.expand_path(unziped_dir_path) + File::SEPARATOR
        ziped_file_name = File.expand_path(entry_name, extraction_root)
        unless ziped_file_name.start_with?(extraction_root)
          raise ArgumentError, "ZIP entry is outside the extraction directory: #{entry_name}"
        end
        dir_name = File.dirname(entry_name)
        FileUtils.makedirs(unziped_dir_path + dir_name)
        unless directory_entry
          File.open(ziped_file_name, "w+b") do |written|
            stream = file.get_input_stream
            written.write(stream.read)
            stream.close
          end
        end
      end
    end
  end

  def zip_file(destination)
    Zip::File.open(destination, Zip::File::CREATE) do |zip_file|
    	Dir::glob(unziped_dir_path + "**/*", File::FNM_DOTMATCH).each do |src_path|
        next if ['.', '..'].include?(File.basename(src_path))

        zip_path = src_path.delete_prefix(unziped_dir_path)
        if File.file?(src_path)
          zip_file.add(zip_path, src_path)
        else
          zip_file.mkdir(zip_path)
        end
      end
    end
  end

  # 編集用に解凍されたフォルダのパスを取得します。
  def unziped_dir_path
    File.join(@extraction_directory, '')
  end

  def remove_extraction_directory
    FileUtils.remove_entry(@extraction_directory)
  end

  # Ruby上でファイルパスとして認識される、スラッシュ区切りのファイルパスを取得します。
  def slashed_file_path
    file_path.gsub('\\', '/')
  end

  def part_path(uri)
    (unziped_dir_path + uri).gsub('//', '/')
  end
  def part_file_path(part_uri)
    part_path(part_uri)
  end
end
