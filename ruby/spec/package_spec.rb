# Coding: utf-8

require_relative 'spec_helper'
require 'package'
require 'tmpdir'

describe Package do
  let(:package_path) { test_files.path('Book1.xlsx') }
  let(:copy_path) { test_files.copy('Book1.xlsx') }
  subject { test_files.open_package(package_path) }

  describe '::open' do
    it 'は展開先の外を指すZIPエントリを拒否し、外部へ書き込みません。' do
      with_arranged_zip_entry('../outside.txt') do |archive_path, outside_path|
        expect { Package.open(archive_path) { } }.to raise_error(ArgumentError)
        expect(File.exist?(outside_path)).to be false
      end
    end

    def with_arranged_zip_entry(entry_name)
      Dir.mktmpdir('spreadsheet-as-data-zip') do |directory|
        archive_path = File.join(directory, 'input.xlsx')
        outside_path = File.join(directory, 'outside.txt')
        Zip::File.open(archive_path, Zip::File::CREATE) do |zip|
          zip.get_output_stream(entry_name) { |stream| stream.write('outside') }
        end

        yield archive_path, outside_path
      end
    end

    it 'はブロック引数をとります。' do
      Package.open(package_path) do |package|
        package.part('xl/workbook.xml').xml_document.should_not be_nil
      end
    end

    it 'は同じブックを二度開いて片方を閉じても残りのパッケージを読めます。' do
      first = test_files.open_package(package_path)
      second = test_files.open_package(package_path)

      second.close

      expect(first.part('xl/workbook.xml').xml_document.root.name).to eq('workbook')
    end

    it 'は従来の展開先にある既存ファイルを保持します。' do
      marker = arrange_existing_file_in_previous_extraction_directory

      Package.open(copy_path) { }

      expect(File.read(marker)).to eq('existing')
    end

    def arrange_existing_file_in_previous_extraction_directory
      old_directory = File.join(File.dirname(copy_path), "tmp_#{File.basename(copy_path)}")
      FileUtils.mkdir(old_directory)
      marker = File.join(old_directory, 'existing.txt')
      File.write(marker, 'existing')
      marker
    end

    it 'はファイルを束縛します。' do
      test_files.open_package(copy_path)
      expect { File.delete(copy_path) }.to raise_error Errno::EACCES
    end

    it 'はブロック内でファイルを束縛します。' do
      Package.open(copy_path) do |package|
        expect { File.delete(copy_path) }.to raise_error Errno::EACCES
      end
    end

    it 'はブロック終了時にファイルを開放します。' do
      Package.open(copy_path) { }

      expect { File.delete(copy_path) }.not_to raise_error
    end

    it 'はブロックの結果をそのまま返します。' do
      result = Object.new

      expect(Package.open(package_path) { result }).to equal(result)
    end

    it 'は例外発生時もブロック終了時にファイルを開放します。' do
      failure = StandardError.new('package block failed')

      expect { Package.open(copy_path) { raise failure } }.to raise_error { |error|
        expect(error).to equal(failure)
      }
      expect { File.delete(copy_path) }.not_to raise_error
    end
  end

  describe '#close' do
    let(:package_path) { copy_path }

    it 'はファイルを開放します。' do
      subject.close
      expect { File.delete(package_path) }.to_not raise_error
    end

    it 'はZIPの書き出しに失敗しても元のブックを保持します。' do
      original_bytes = File.binread(package_path)
      failure = IOError.new('archive write failed')

      expect do
        Package.open(package_path) do |package|
          package.part('xl/workbook.xml').change
          arrange_failed_archive_write(package, failure)
        end
      end.to raise_error { |error| expect(error).to equal(failure) }

      expect(File.binread(package_path)).to eq(original_bytes)
      expect(Dir.children(File.dirname(package_path))).to contain_exactly(File.basename(package_path))
      Package.open(package_path) do |reopened|
        expect(reopened.part('xl/workbook.xml').xml_document.root.name).to eq('workbook')
      end
    end

    def arrange_failed_archive_write(package, failure)
      allow(package).to receive(:zip_file) do |destination|
        File.write(destination, 'incomplete archive') if destination
        raise failure
      end
    end
  end

  describe '#root' do
    it 'はトップレベルのファイルを取得します。' do
      subject.root.part_uri.should == ''
      subject.root.relation('rId1').part_uri.should == ('xl/workbook.xml')
    end
  end

  describe '#part' do
    it 'によりPackagePartが取得できます。' do
      subject.part('xl/workbook.xml').part_uri.should == 'xl/workbook.xml'
    end

    it 'により取得されたPartは毎回同一になります。' do
      subject.part('xl/workbook.xml').should equal subject.part('xl/workbook.xml')
    end
  end

  describe '#xml_document' do
    it 'によりPackagePartから対応するXMLドキュメントがが取得できます。' do
      subject.xml_document(subject.part('xl/workbook.xml')).root.name.should == 'workbook'
    end
  end

  describe '#relation_tags' do
    it 'によりPackagePartから対応するリレーションが取得できます。' do
      subject.relation_tags(subject.part('xl/workbook.xml')).map{|tag| tag.attributes['Id']}.sort.should == ['rId1', 'rId2', 'rId3', 'rId4', 'rId5', 'rId6']
    end
  end
end
