# coding: UTF-8

require_relative 'spec_helper'

describe TestFile do
  subject(:files) { test_files }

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
      copy_path = files.copy('Book1.xlsx')
      book = double('workbook', close: nil)
      package = double('package')
      allow(WorkBook).to receive(:open).with(original_path).and_return(book)
      allow(Package).to receive(:open).with(copy_path).and_return(package)
      allow(package).to receive(:close) { expect(File).to exist(copy_path) }

      files.open_book(original_path)
      files.open_package(copy_path)
      files.close

      expect(book).to have_received(:close).once
      expect(package).to have_received(:close).once
      expect(File).not_to exist(File.dirname(copy_path))
      expect(File).to exist(original_path)
    end

    it 'は先頭のファイルを閉じられなくても後続を閉じて片づけます。' do
      first_path = files.copy('Book1.xlsx')
      second_path = files.copy('Book2.xlsx')
      failure = IOError.new('close failed')
      first = double('first package')
      second = double('second package', close: nil)
      allow(Package).to receive(:open).with(first_path).and_return(first)
      allow(Package).to receive(:open).with(second_path).and_return(second)
      allow(first).to receive(:close).and_raise(failure)
      files.open_package(first_path)
      files.open_package(second_path)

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
      package_path = files.copy('Book1.xlsx')
      book_path = files.copy('Book2.xlsx')
      unopened_copy = files.copy('テーブル.xlsx')
      package_failure = IOError.new('package close failed')
      book_failure = ArgumentError.new('workbook close failed')
      package = double('package')
      book = double('workbook')
      allow(Package).to receive(:open).with(package_path).and_return(package)
      allow(WorkBook).to receive(:open).with(book_path).and_return(book)
      allow(package).to receive(:close).and_raise(package_failure)
      allow(book).to receive(:close).and_raise(book_failure)
      files.open_package(package_path)
      files.open_book(book_path)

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
      retained = files.copy('Book1.xlsx')
      removed = files.copy('Book2.xlsx')
      failure = IOError.new('remove failed')
      allow(FileUtils).to receive(:remove_entry).and_call_original
      allow(FileUtils).to receive(:remove_entry).with(File.dirname(retained)).and_raise(failure)

      expect { files.close }.to raise_error(TestFile::CleanupError) do |error|
        expect(error.failures).to eq [[retained, failure]]
        expect(error.retained_copies).to eq [retained]
      end
      expect(File).to exist(retained)
      expect(File).not_to exist(File.dirname(removed))
    ensure
      allow(FileUtils).to receive(:remove_entry).with(File.dirname(retained)).and_call_original if retained
    end
  end

  describe '#with_book' do
    it 'はブロックが失敗しても、取得済みのブックを閉じます。' do
      copy_path = files.copy('Book1.xlsx')
      book = double('workbook', close: nil)
      failure = ArgumentError.new('example failed')
      allow(WorkBook).to receive(:open).with(copy_path).and_return(book)

      expect { files.with_book(copy_path) { raise failure } }.to raise_error(failure)
      files.close

      expect(book).to have_received(:close).once
    end

    it 'はブックを取得できなかったときもコピーを片づけられます。' do
      copy_path = files.copy('Book1.xlsx')
      failure = IOError.new('open failed')
      allow(WorkBook).to receive(:open).with(copy_path).and_raise(failure)

      expect { |block| files.with_book(copy_path, &block) }.to raise_error(failure)
      expect { files.close }.not_to raise_error
      expect(File).not_to exist(File.dirname(copy_path))
    end
  end
end
