require_relative 'spec_helper'

describe WorkBook do

  subject { test_files.open_book(book1_path) }
  let(:book1_path) { test_files.path('Book1.xlsx') }
  let(:book2_path) { test_files.path('Book2.xlsx') }
  let(:copy_path) { test_files.copy('Book1.xlsx') }
  let(:book2) { test_files.open_book(book2_path) }

  def with_book_copy(&block)
    test_files.with_book(copy_path, &block)
  end

  describe '::open' do
    it 'の戻り値はWorkBookです。' do
      subject.class.should == WorkBook
    end

    it 'のブロック引数はWorkBookです。' do
      WorkBook.open(book1_path) do |book|
        book.class.should == WorkBook
      end
    end

    it 'はファイルを束縛します。' do
      test_files.open_book(copy_path)
      expect { File.delete(copy_path) }.to raise_error Errno::EACCES
    end

    it 'はブロック内でファイルを束縛します。' do
      WorkBook.open(copy_path) do |book|
        expect { File.delete(copy_path) }.to raise_error Errno::EACCES
      end
    end

    it 'はブロックの結果をそのまま返します。' do
      result = Object.new

      expect(WorkBook.open(book1_path) { result }).to equal(result)
    end

    it 'はブロック終了時にファイルを開放します。' do
      WorkBook.open(copy_path) do |book|
      end
      expect { File.delete(copy_path) }.to_not raise_error
    end

    it 'はブロックの例外をそのまま伝播させ、ファイルを開放します。' do
      block_error = Class.new(StandardError)
      failure = block_error.new('workbook block failed')

      expect do
        WorkBook.open(copy_path) { raise failure }
      end.to raise_error(block_error) do |error|
        expect(error).to equal(failure)
      end
      expect { File.delete(copy_path) }.to_not raise_error
    end

    context 'はファイル内のリレーション' do
      let(:anomaly) { test_files.open_book('変則リレーション.xlsx') }

      it 'が変則的な場合でも動作します。' do
        anomaly.Sheet1.C3.should == 4
      end
    end

    context 'にエンコードを指定した場合' do
      let(:utf_8) { test_files.open_book(book1_path, 'UTF-8') }
      let(:euc_jp) { test_files.open_book(book1_path, 'EUC-JP') }

      it 'はシート名を指定された文字コードで返します。' do
        utf_8.sheets[2].name.should == 'いろいろなデータ'.encode('UTF-8')
        euc_jp.sheets[2].name.should == 'いろいろなデータ'.encode('EUC-JP')
      end

      it 'はシートを選択する文字列のエンコードを制限しません。' do
        utf_8['いろいろなデータ'].should equal utf_8.sheets[2]
        euc_jp['いろいろなデータ'].should equal euc_jp.sheets[2]
      end

      it 'はメソッド呼び出しのエンコードを制限しません。' do
        utf_8.いろいろなデータ.should equal utf_8.sheets[2]
        euc_jp.いろいろなデータ.should equal euc_jp.sheets[2]
      end

      it 'は文字列データを指定された文字コードで返します。' do
        utf_8.いろいろなデータ.A3.should == 'あいうえお'.encode('UTF-8')
        euc_jp.いろいろなデータ.A3.should == 'あいうえお'.encode('EUC-JP')
      end
    end
  end

  describe '#close' do
    let(:copied_workbook) { test_files.open_book(copy_path) }

    it 'はファイルを開放します。' do
      copied_workbook.close

      expect { File.delete(copy_path) }.to_not raise_error
    end

    it 'の時に変更は保存されています。' do
      copied_workbook.Sheet1.cell(:A1).value = 999

      copied_workbook.close

      with_book_copy do |reopened_book|
        reopened_book.Sheet1.A1.should == 999
      end
    end
  end

  describe '#file_path' do
    it 'で指定したパス取得できます。' do
      subject.file_path.should == book1_path
      book2.file_path.should == book2_path
    end
    it 'が、open時にスラッシュ区切りでパスを指定した場合にも、指定した通りにパス取得できます。' do
      test_file_slash = book1_path.gsub('\\', '/')
      WorkBook.open(test_file_slash) do |book|
        book.file_path.should == test_file_slash
      end
    end
  end

  describe '#sheets' do
    it 'でシートが取得できます。' do
      book2.sheets.map(&:name).should == %w[Sheet1 Sheet2]
    end
  end

  describe '#[]' do
    context 'の引数として文字列を指定した時' do
      it 'にシートが取得できます。' do
        subject['Sheet1'].should equal subject.sheets[0]
        subject['Sheet2'].should equal subject.sheets[1]
      end

      it 'に存在しない名前を指定された時にはnilを返します。' do
        subject['Sheet999'].should be_nil
      end

      it 'に同一シートを同一オブジェクトとして扱います。' do
        subject['Sheet1'].should equal subject['Sheet1']
      end

      it 'に日本語名のシートが取得できます。' do
        subject['いろいろなデータ'].should equal subject.sheets[2]
      end
    end
    context 'の引数としてシンボルを指定した時' do
      it 'にシートが取得できます。' do
        subject[:Sheet1].should equal subject.sheets[0]
        subject[:Sheet2].should equal subject.sheets[1]
      end
    end
  end

  describe '#シート名' do
    it 'がシートを取得できます。' do
      subject.Sheet1.should equal subject.sheets[0]
      subject.Sheet2.should equal subject.sheets[1]
    end

    it 'は存在しないシート名を指定された時にはNoMethodErrorを返します。' do
      ->{subject.Sheet999}.should raise_error NoMethodError
    end

    it 'で日本語名のシートが取得できます。' do
      subject.いろいろなデータ.should equal subject.sheets[2]
    end
  end

  context 'に保存方法として' do
    before { skip }
    it 'cell.valueを使った書き込みは保存されています。' do
      with_book_copy do |book|
        book.Sheet1.cell(:A1).value = 999
      end

      with_book_copy do |reopened_book|
        reopened_book.Sheet1.A1.should == 999
      end
    end

    it 'セル名を使った書き込みは保存されています。' do
      with_book_copy do |book|
        book.Sheet1.A1 = 999
      end

      with_book_copy do |reopened_book|
        reopened_book.Sheet1.A1.should == 999
      end
    end
  end

  context 'に保存するデータとして' do
    it '整数値の書き込みは保存されています。' do
      with_book_copy do |book|
        book.Sheet1.A1 = 666
        book.Sheet1.C3 = 999
      end

      with_book_copy do |reopened_book|
        reopened_book.Sheet1.A1.should == 666
        reopened_book.Sheet1.C3.should == 999
      end
    end

    it 'trueの書き込みは保存されています。' do
      with_book_copy do |book|
        book.Sheet1.A1 = true
      end

      with_book_copy do |reopened_book|
        reopened_book.Sheet1.A1.should == true
      end
    end

    it 'falseの書き込みは保存されています。' do
      with_book_copy do |book|
        book.Sheet1.A1 = false
      end

      with_book_copy do |reopened_book|
        reopened_book.Sheet1.A1.should == false
      end
    end

    it '文字列の書き込みは保存されています。' do
      with_book_copy do |book|
        book.Sheet1.A1 = 'abcde'
        book.Sheet1.C3 = 'fghi'
      end

      with_book_copy do |reopened_book|
        reopened_book.Sheet1.A1.should == 'abcde'
        reopened_book.Sheet1.C3.should == 'fghi'
      end
    end
  end

  it 'の空白セルに書き込みがされています。' do
    with_book_copy do |book|
      book.Sheet1.B1 = 999
    end

    with_book_copy do |reopened_book|
      reopened_book.Sheet1.B1.should == 999
    end
  end

  it 'の空白行に書き込みがされています。' do
    with_book_copy do |book|
      book.Sheet1.B2 = 999
    end

    with_book_copy do |reopened_book|
      reopened_book.Sheet1.B2.should == 999
    end
  end

  it 'の空白セルに書き込みがされた時に、行の整合性が取れています。' do
    with_book_copy do |book|
      book.Sheet1.B1 = 999
    end

    with_book_copy do |reopened_book|
      reopened_book.Sheet1.B1.should == 999
      reopened_book.Sheet1.A1.should == 1
      reopened_book.Sheet1.real_row_nums.should == [1, 3]
    end
  end
end
