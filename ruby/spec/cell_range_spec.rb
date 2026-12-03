# coding: UTF-8

require_relative 'spec_helper'

describe CellRange do
  let(:book) { test_files.open_book('Book1.xlsx') }
  let(:sheet) { book.Sheet1 }
  subject { sheet.range('A1', 'C3') }

  describe '#sheet' do
    it 'で所属するシートが取得できます。' do
      subject.sheet.should equal sheet
    end
  end

  describe '#book' do
    it 'で所属するシートが取得できます。' do
      subject.book.should equal book
    end
  end

  describe '#ref' do
    it 'がセル参照の名称を取得できます。' do
      subject.ref.should == 'A1:C3'
      sheet.range('B2', 'B2').ref.should == 'B2:B2'
    end
  end

  describe '#to_s' do
    it 'がセルの名称を取得できます。' do
      subject.to_s.should == 'A1:C3'
      sheet.range('B2', 'B2').to_s.should == 'B2:B2'
    end
  end

  describe '#upper_left_cell' do
    it 'が左上のセルを取得できます。' do
      subject.upper_left_cell.should equal sheet.cell(:A1)
      sheet.range('B2', 'B2').upper_left_cell.should equal sheet.cell(:B2)
    end
  end

  describe '#lower_right_cell' do
    it 'が右下のセルを取得できます。' do
      subject.lower_right_cell.should equal sheet.cell(:C3)
      sheet.range('B2', 'B2').lower_right_cell.should equal sheet.cell(:B2)
    end
  end

  context 'を表として扱う場合' do
    let(:book) { test_files.open_book(TestFile::TABLE_WITHOUT_BLANK_NUMBERS) }
    let(:sheet1) { book.Sheet1 }
    let(:sheet3) { book.Sheet3 }
    subject { sheet3.A1_C12 }
    let(:table2) { sheet1.A1_C3 }

    describe '#all' do
      it 'でデータの行が取得されています。' do
        subject.all.size.should == 11
        table2.all.size.should == 2
      end

      it 'で取得したデータ行からセルのデータが取得されています。' do
        subject.all.first.float.should == 4.4
        subject.all.first.string.should == 'か'
      end

      it 'で空行は取得されません。' do
        sheet1.A1_C5.all.size.should == 2
      end

       it 'で空行の次の有効行は取得されます。' do
        sheet1.A1_C6.all.size.should == 3
      end
      it 'は範囲内の実在行を行番号順に一度ずつ返します。' do
        arrange_real_row_numbers([4, 3, 1, 3, 2])

        sheet3.A1_C3.all.map { |row| row.int }.should == [4, 2]
      end

      def arrange_real_row_numbers(row_numbers)
        allow(sheet3).to receive(:real_row_nums).and_return(row_numbers)
      end

      it 'で列として指定したデータの行が取得されています。' do
        sheet3.A_C.all.size.should == 11
      end
    end

    describe '#where' do
      def row_values(rows)
        rows.map { |row| [row.int, row.float, row.string] }
      end

      it '整数が5の異なる2行だけを返す' do
        result = subject.where(int: 5)

        expect(row_values(result)).to match_array([[5, 5.5, 'う'], [5, 6.6, 'え']])
      end

      it '整数が2から4までの3行を返す' do
        result = subject.where(int: 2..4)

        expect(row_values(result)).to match_array([[4, 4.4, 'か'], [2, 2.2, 'き'], [3, 3.3, 'く']])
      end

      it '指定した整数のいずれかを持つ4行を返す' do
        result = subject.where(int: [1, 3, 5])

        expect(row_values(result)).to match_array([[3, 3.3, 'く'], [1, 1.1, 'こ'], [5, 5.5, 'う'], [5, 6.6, 'え']])
      end

      it '整数と実数の条件を両方満たす1行を返す' do
        result = subject.where(int: 5, float: 6.6)

        expect(row_values(result)).to match_array([[5, 6.6, 'え']])
      end

      it '実数が6.6の異なる2行だけを返す' do
        result = subject.where(float: 6.6)

        expect(row_values(result)).to match_array([[6, 6.6, 'あ'], [5, 6.6, 'え']])
      end

      it '実数が2から5までの3行を返す' do
        result = subject.where(float: 2..5)

        expect(row_values(result)).to match_array([[4, 4.4, 'か'], [2, 2.2, 'き'], [3, 3.3, 'く']])
      end

      it '指定した実数のいずれかを持つ4行を返す' do
        result = subject.where(float: [1.1, 3.3, 6.6])

        expect(row_values(result)).to match_array([[3, 3.3, 'く'], [1, 1.1, 'こ'], [6, 6.6, 'あ'], [5, 6.6, 'え']])
      end
    end

    describe '#order' do
      ['float', 'float asc', 'float ASC'].each do |order|
        it "#{order} の指定で実数列の値を昇順で返す" do
          expect(subject.order(order).map(&:float)).to eq(
            [1.1, 2.2, 3.3, 4.4, 5.5, 6.6, 6.6, 7.7, 8.8, 9.9, 11.0]
          )
        end
      end

      ['string', 'string asc', 'string ASC'].each do |order|
        it "#{order} の指定で文字列の値を昇順で返す" do
          expect(subject.order(order).map(&:string)).to eq(%w[あ い う え お か き く け こ さ])
        end
      end

      ['float desc', 'float DESC'].each do |order|
        it "#{order} の指定で実数列の値を降順で返す" do
          expect(subject.order(order).map(&:float)).to eq(
            [11.0, 9.9, 8.8, 7.7, 6.6, 6.6, 5.5, 4.4, 3.3, 2.2, 1.1]
          )
        end
      end

      ['string desc', 'string DESC'].each do |order|
        it "#{order} の指定で文字列の値を降順で返す" do
          expect(subject.order(order).map(&:string)).to eq(%w[さ こ け く き か お え う い あ])
        end
      end
    end

    describe '#column_names' do
      it 'で列名が取得されています' do
        subject.column_names.should == [:int, :float, :string]
      end
    end

    describe '#column_name_for' do
      let(:editable_sheet) do
        test_files.open_book(test_files.copy(TestFile::TABLE_WITHOUT_BLANK_NUMBERS)).Sheet3
      end

      it 'B列から始まる範囲で文字列とシンボルの見出しを列記号に対応付ける' do
        range = sheet3.B1_C3

        expect(range.column_name_for('float')).to eq('B')
        expect(range.column_name_for(:string)).to eq('C')
      end

      it '同じ見出しが複数ある場合は最初の列記号を返す' do
        editable_sheet.cell('C1').value = 'float'

        expect(editable_sheet.B1_C3.column_name_for(:float)).to eq('B')
      end

      it '取得済みの範囲でも変更された見出しを読み取る' do
        range = editable_sheet.B1_C3
        expect(range.column_name_for(:float)).to eq('B')

        editable_sheet.cell('B1').value = 'decimal'

        expect(range.column_name_for(:decimal)).to eq('B')
      end

      it '最初の見出しに一致しても後続の見出しを読み取る' do
        editable_sheet.cell('C1').value = 123

        expect { editable_sheet.B1_C3.column_name_for(:float) }.to raise_error(NoMethodError)
      end
    end
  end
end
