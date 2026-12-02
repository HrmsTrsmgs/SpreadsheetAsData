# coding: UTF-8

require_relative 'spec_helper'
class Table
end
describe Table do
  let(:book) { test_files.open_book(TestFile::TABLE_WITHOUT_BLANK_NUMBERS) }
  let(:sheet) { book.Sheet2 }
  subject { sheet.sheet_tables[0] }
  let(:table2) { sheet.sheet_tables[1] }
  describe '#ref' do
    it 'でセルの名称が取得されています。' do
      #subject.
    end
  end
end
