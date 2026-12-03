# coding: UTF-8

require_relative 'spec_helper'

describe DataRow do
  let(:book) { test_files.open_book(TestFile::TABLE_WITHOUT_BLANK_NUMBERS) }
  subject { book.Sheet1.A1_C3.all.first }

  describe '#cell_value' do
    it 'でセルのデータが取得されています。' do
      subject.cell_value('float').should == 1.1
      subject.cell_value('string').should == 'あいうえお'
    end

    it 'でシンボル指定でもセルのデータが取得されています。' do
      subject.cell_value(:float).should == 1.1
      subject.cell_value(:string).should == 'あいうえお'
    end

    it '存在しない見出しには従来の型エラーを返す' do
      expect { subject.cell_value(:unknown) }.to raise_error(TypeError, "nil can't be coerced into Integer")
    end
  end

  describe '#カラム名' do
    let(:editable_sheet) do
      test_files.open_book(test_files.copy(TestFile::TABLE_WITHOUT_BLANK_NUMBERS)).Sheet1
    end

    [true, false].each do |value|
      it "で真偽値 #{value} を取得します。" do
        editable_sheet.A2 = value
        row = editable_sheet.A1_C3.all.first

        expect(row.float).to be(value)
      end
    end

    it '値がnilなら従来どおり未定義メソッドとして扱います。' do
      arrange_float_cell_value(nil)

      expect { subject.float }.to raise_error(NoMethodError) { |error| expect(error.name).to eq(:float) }
    end

    it '存在しない列名では従来の型エラーを返します。' do
      expect { subject.unknown }.to raise_error(TypeError, "nil can't be coerced into Integer")
    end

    it 'でセルのデータが取得されています。' do
      subject.float.should == 1.1
      subject.string.should == 'あいうえお'
    end

    def arrange_float_cell_value(value)
      allow(subject).to receive(:cell_value).with(:float).and_return(value)
    end
  end
end
