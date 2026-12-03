# coding: UTF-8

require_relative 'spec_helper'

describe TestFile do
  subject(:files) { test_files }
  let(:book1_copy) { files.copy('Book1.xlsx') }
  let(:book2_copy) { files.copy('Book2.xlsx') }

  it 'は同名のテストデータを配置場所で区別します。' do
    shared = files.path('テーブル.xlsx')
    no_blank_numbers = files.path('空白数値なし/テーブル.xlsx')

    expect(File).to exist(shared)
    expect(File).to exist(no_blank_numbers)
    expect(File.binread(shared)).not_to eq File.binread(no_blank_numbers)
  end

  it 'は同名のデータのコピーを別々に作ります。' do
    shared_copy = files.copy('テーブル.xlsx')
    no_blank_numbers_copy = files.copy('空白数値なし/テーブル.xlsx')

    expect(File.binread(shared_copy)).to eq File.binread(files.path('テーブル.xlsx'))
    expect(File.binread(no_blank_numbers_copy)).to eq File.binread(files.path('空白数値なし/テーブル.xlsx'))
  end

  describe '#close' do
    it 'は取得したファイルを閉じてから一時コピーだけを削除します。' do
      original_path = files.path('Book1.xlsx')
      book = arrange_open_book(original_path)
      package = arrange_open_package(book1_copy) { expect(File).to exist(book1_copy) }

      files.close

      expect(book).to have_received(:close).once
      expect(package).to have_received(:close).once
      expect(File).not_to exist(File.dirname(book1_copy))
      expect(File).to exist(original_path)
    end

    it 'は先頭のファイルを閉じられなくても後続を閉じて片づけます。' do
      first_path = book1_copy
      second_path = book2_copy
      failure = IOError.new('close failed')
      first = arrange_open_package(first_path) { raise failure }
      second = arrange_open_package(second_path)

      expect { files.close }.to raise_error(TestFile::CleanupError) do |error|
        expect(error.failures).to eq [[first_path, failure]]
        expect(error.retained_copies).to eq [first_path]
      end
      expect(second).to have_received(:close).once
      expect(File).to exist(first_path)
      expect(File).not_to exist(File.dirname(second_path))
    ensure
      allow(first).to receive(:close) if first
    end

    it 'は複数の失敗原因と、それぞれが保持するコピーを残します。' do
      package_path = book1_copy
      book_path = book2_copy
      unopened_copy = files.copy('テーブル.xlsx')
      package_failure = IOError.new('package close failed')
      book_failure = ArgumentError.new('workbook close failed')
      package = arrange_open_package(package_path) { raise package_failure }
      book = arrange_open_book(book_path) { raise book_failure }

      expect { files.close }.to raise_error(TestFile::CleanupError) do |error|
        expect(error.failures).to eq [[package_path, package_failure], [book_path, book_failure]]
        expect(error.retained_copies).to eq [package_path, book_path]
        expect(error.message).to include(package_failure.message, book_failure.message, package_path, book_path)
      end
      expect(File).to exist(package_path)
      expect(File).to exist(book_path)
      expect(File).not_to exist(File.dirname(unopened_copy))
    ensure
      allow(package).to receive(:close) if package
      allow(book).to receive(:close) if book
    end

    it 'は削除に失敗したコピーを報告し、後続のコピーを削除します。' do
      retained = book1_copy
      removed = book2_copy
      failure = IOError.new('remove failed')
      arrange_copy_removal_failure(retained, failure)

      expect { files.close }.to raise_error(TestFile::CleanupError) do |error|
        expect(error.failures).to eq [[retained, failure]]
        expect(error.retained_copies).to eq [retained]
      end
      expect(File).to exist(retained)
      expect(File).not_to exist(File.dirname(removed))
    ensure
      allow(FileUtils).to receive(:remove_entry).with(File.dirname(retained)).and_call_original if retained
    end

    def arrange_copy_removal_failure(copy_path, failure)
      allow(FileUtils).to receive(:remove_entry).and_call_original
      allow(FileUtils).to receive(:remove_entry).with(File.dirname(copy_path)).and_raise(failure)
    end

    def arrange_open_book(path, &close)
      book = arrange_file(WorkBook, path, &close)
      files.open_book(path)
      book
    end

    def arrange_open_package(path, &close)
      package = arrange_file(Package, path, &close)
      files.open_package(path)
      package
    end
  end

  describe '#with_book' do
    it 'はブロックが失敗しても、取得済みのブックを閉じます。' do
      failure = ArgumentError.new('example failed')
      book = arrange_file(WorkBook, book1_copy)

      expect { files.with_book(book1_copy) { raise failure } }.to raise_error(failure)
      files.close

      expect(book).to have_received(:close).once
    end

    it 'はブックを取得できなかったときもコピーを片づけられます。' do
      failure = IOError.new('open failed')
      arrange_book_open_failure(book1_copy, failure)

      expect { |block| files.with_book(book1_copy, &block) }.to raise_error(failure)
      expect { files.close }.not_to raise_error
      expect(File).not_to exist(File.dirname(book1_copy))
    end

    def arrange_book_open_failure(path, failure)
      allow(WorkBook).to receive(:open).with(path).and_raise(failure)
    end
  end

  def arrange_file(file_class, path, &close)
    file = double(file_class.name)
    allow(file).to receive(:close, &close)
    allow(file_class).to receive(:open).with(path).and_return(file)
    file
  end
end
