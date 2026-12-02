# coding: UTF-8

require_relative 'spec_helper'

describe SharedStrings do
  let(:book) { test_files.open_book('Book1.xlsx') }
  let(:written_book) { test_files.open_book(test_files.copy('Book1.xlsx')) }
  let(:written_strings) { written_book.shared_strings }
  subject { book.shared_strings }

  describe '#size' do
    it 'は共有文字列の数を返します。' do
      subject.size.should == 2
    end
  end

  describe '#[]' do
    it 'は共有文字列を取得できます。' do
      subject[0].should == 'あいうえお'
      subject[1].should == 'かきくけこ'
    end

    it 'は追加した共有文字列を取得できます。' do
      i = written_strings << 'さしすせそ'
      written_strings[i].should == 'さしすせそ'
    end
  end

  describe '#<<' do
    it 'は共有文字列の追加ができます。' do
      written_strings << 'さしすせそ'
      written_strings.size.should == 3
    end

    it 'は追加された位置が取得できます。' do
      (written_strings << 'さしすせそ').should == 2
      (written_strings << 'たちつてと').should == 3
    end

    it 'は追加しようとした文字列がすでにあった場合、既存の文字列を利用します。' do
      (written_strings << 'かきくけこ').should == 1
      (written_strings << 'あいうえお').should == 0
    end

    it 'は既存の文字列を利用したばあい、文字列を追加しません。' do
      written_strings << 'あいうえお'
      written_strings.size.should == 2
    end
  end
end
