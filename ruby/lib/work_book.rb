# coding: UTF-8
require 'rexml/document'

require_relative 'work_sheet'
require_relative 'package'
require_relative 'shared_strings'
require_relative 'close_after_block'

# Excelブックを扱うクラスです。
class WorkBook
  extend CloseAfterBlock

  # 共有文字列をさすリレーションのIDです。
  SHARED_STRING_ID = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings'

  # ブックドキュメントをさすリレーションのIDです。
  DOCUMENT_ID = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument'

  # ブック内の文字列を出力するエンコードです。
  attr_reader :encoding

  # 新しいインスタンスの初期化を行います。

  def initialize(file_path, encoding)
    @package = Package.new(file_path)
    @encoding = encoding
    @part = @package.root.relation(DOCUMENT_ID)
  end

  # Excelファイルのパスを指定し、開きます。
  # =[PARAM]file_path
  # =開くファイルのパスを指定します。
  def self.open(file_path, encoding = file_path.encoding, &block)
    close_after_block(WorkBook.new(file_path, encoding), &block)
  end

  # ファイルの操作を終了し、ファイルを開放します。
  def close
    @package.close
  end

  # 開いたExcelファイルのパスです。
  def file_path
    @package.file_path
  end

  # このブックで利用する共有文字列を取得します。
  def shared_strings
    @shared_strings ||= SharedStrings.new(@part.relation(SHARED_STRING_ID))
  end

  # ブックが持つシートを取得します。
  def sheets
    @sheets ||=
      @part.xml_document.root.get_elements('./sheets/sheet').map do |tag|
        sheet_part = @part.relation(tag)
        WorkSheet.new(tag, sheet_part.xml_document, self, sheet_part)
      end
  end

  # 名前を指定し、ブックが持つシートを取得します。
  def [](name)
    sheets.find{|sheet| sheet.name == name.to_s.encode(encoding)}
  end

  # 指定したメソッド名が定義されていない場合に呼び出されます。
  def method_missing(method_name, *args)
    self[method_name] || super
  end
end
