namespace Marimo.SpreadsheetAsData.CodeGeneration.Test;

/// <summary>基本構造のExcelブックから生成されるC#ソースの独立した期待値です。</summary>
static class BasicStructureの期待ソース
{
    /// <summary>型とメンバーの順序、コメント、空白を含むC#ソース全体です。</summary>
    internal const string Content =
        """
        #nullable enable

        using System;
        using System.Collections.Generic;
        using System.IO;
        using System.Linq;
        using Marimo.SpreadsheetAsData;

        namespace Generated;

        /// <summary>
        /// Excelブック「BasicStructure」を型付きで表します。
        /// </summary>
        public partial class BasicStructureBook : Workbook
        {
            public BasicStructureBook() : this(Path.Combine(AppContext.BaseDirectory, "TestData\\コード生成\\BasicStructure.xlsx"))
            {
            }

            public BasicStructureBook(string filePath) : this(filePath, allowMissingTargets: false)
            {
            }

            BasicStructureBook(string filePath, bool allowMissingTargets) : base(filePath, allowMissingTargets)
            {
            }

            /// <summary>
            /// 指定したファイルのExcelブックを型付きで開きます。
            /// </summary>
            /// <param name="filePath">開くExcelファイルのパス。</param>
            /// <remarks>生成元との構造を照合します。</remarks>
            public static new BasicStructureBook Open(string filePath) =>
                Open(filePath, allowMissingTargets: false);

            /// <summary>
            /// 指定したファイルのExcelブックを型付きで開きます。
            /// </summary>
            /// <param name="filePath">開くExcelファイルのパス。</param>
            /// <param name="allowMissingTargets">欠落した書き込み先を許容する場合は <see langword="true"/>。</param>
            /// <exception cref="InvalidDataException">構造の照合時に、生成元のシート、テーブルとその列、両スコープの定義名のいずれかが存在しないか、単一セルの定義名が複数セルを参照しています。</exception>
            public static new BasicStructureBook Open(string filePath, bool allowMissingTargets) =>
                ValidateStructure(new(filePath, allowMissingTargets), allowMissingTargets);

            BasicStructureBook(Stream stream, bool allowMissingTargets) : base(stream, allowMissingTargets)
            {
            }

            /// <summary>
            /// 指定したストリーム上のExcelブックを型付きで開きます。
            /// </summary>
            /// <param name="stream">開くExcelブックのストリーム。ブックを閉じるまで開いておいてください。</param>
            /// <remarks>生成元との構造を照合します。</remarks>
            public static new BasicStructureBook Open(Stream stream) =>
                Open(stream, allowMissingTargets: false);

            /// <summary>
            /// 指定したストリーム上のExcelブックを型付きで開きます。
            /// </summary>
            /// <param name="stream">開くExcelブックのストリーム。ブックを閉じるまで開いておいてください。</param>
            /// <param name="allowMissingTargets">欠落した書き込み先を許容する場合は <see langword="true"/>。</param>
            /// <exception cref="InvalidDataException">構造の照合時に、生成元のシート、テーブルとその列、両スコープの定義名のいずれかが存在しないか、単一セルの定義名が複数セルを参照しています。</exception>
            public static BasicStructureBook Open(Stream stream, bool allowMissingTargets) =>
                ValidateStructure(new(stream, allowMissingTargets), allowMissingTargets);

            /// <summary>
            /// 指定された場合に生成元との構造を照合し、照合中に例外が発生した場合は開いたブックを破棄します。
            /// </summary>
            static BasicStructureBook ValidateStructure(BasicStructureBook book, bool allowMissingTargets)
            {
                bool HasExpectedDefinedName(string? sheetName, string name, bool requiresSingleCell)
                {
                    var namedRanges = book.DefinedNames.Where(definedName => definedName.Name == name
                        && definedName.Worksheet?.Name == sheetName);
                    return namedRanges.Any()
                        ? namedRanges.Any(definedName => !requiresSingleCell
                            || definedName.Range.TopLeftCell == definedName.Range.BottomRightCell)
                        : allowMissingTargets;
                }

                try
                {
                    if (new string[] { "SalesData", "ProductMaster" }
                        .Any(sheetName => !allowMissingTargets && !book.Sheets.ContainsKey(sheetName))
                        || new string[] { "sales_detail", "ProductList" }
                            .Any(tableName => !allowMissingTargets
                                && !book.Tables.Any(table => table.Name == tableName))
                        || new (string TableName, string ColumnName)[] { ("sales_detail", "customer_id"), ("sales_detail", "Amount"), ("sales_detail", "Description"), ("ProductList", "Id"), ("ProductList", "Name") }
                            .Any(column => !allowMissingTargets
                                && !book.Tables[column.TableName].Columns.Contains(column.ColumnName))
                        || new (string Name, bool RequiresSingleCell)[] {  }
                            .Any(name => !HasExpectedDefinedName(null, name.Name, name.RequiresSingleCell))
                        || new (string SheetName, string Name, bool RequiresSingleCell)[] {  }
                            .Any(name => !HasExpectedDefinedName(name.SheetName, name.Name, name.RequiresSingleCell)))
                    {
                        throw new InvalidDataException();
                    }

                    return book;
                }
                catch
                {
                    book.Dispose();
                    throw;
                }
            }

            /// <summary>
            /// Excelブック全体のデータを読み込みます。
            /// </summary>
            public BasicStructureData Read() =>
                base.Read<BasicStructureData>();

            /// <summary>
            /// Excelブック全体のデータを置換します。
            /// </summary>
            public void Replace(BasicStructureData data) =>
                base.Replace(data);

            /// <summary>
            /// ワークシート「SalesData」を取得します。
            /// </summary>
            public SalesDataSheet SalesData => new(this);

            /// <summary>
            /// ワークシート「ProductMaster」を取得します。
            /// </summary>
            public ProductMasterSheet ProductMaster => new(this);

            /// <summary>
            /// Excelテーブル「sales_detail」を取得します。
            /// </summary>
            public SalesDetailTable SalesDetail => new(Tables["sales_detail"]);

            /// <summary>
            /// Excelテーブル「ProductList」を取得します。
            /// </summary>
            public ProductListTable ProductList => new(Tables["ProductList"]);
        }

        /// <summary>
        /// Excelブック「BasicStructure」のデータを表します。
        /// </summary>
        public partial class BasicStructureData
        {

            /// <summary>
            /// Excelテーブル「sales_detail」の行データを取得または設定します。
            /// </summary>
            public IEnumerable<SalesDetail> SalesDetail { get; set; } = [];

            /// <summary>
            /// Excelテーブル「ProductList」の行データを取得または設定します。
            /// </summary>
            public IEnumerable<ProductList> ProductList { get; set; } = [];
        }

        /// <summary>
        /// ワークシート「SalesData」を型付きで表します。
        /// </summary>
        public partial class SalesDataSheet : Worksheet
        {
            public SalesDataSheet(Workbook book) : base(book, "SalesData")
            {
            }

            /// <summary>
            /// Excelテーブル「sales_detail」を取得します。
            /// </summary>
            public SalesDetailTable SalesDetail => new(Book.Tables["sales_detail"]);
        }

        /// <summary>
        /// ワークシート「ProductMaster」を型付きで表します。
        /// </summary>
        public partial class ProductMasterSheet : Worksheet
        {
            public ProductMasterSheet(Workbook book) : base(book, "ProductMaster")
            {
            }

            /// <summary>
            /// Excelテーブル「ProductList」を取得します。
            /// </summary>
            public ProductListTable ProductList => new(Book.Tables["ProductList"]);
        }

        /// <summary>
        /// Excelテーブル「sales_detail」を型付きで表します。
        /// </summary>
        public partial class SalesDetailTable : Table<SalesDetail>
        {
            public SalesDetailTable(Table source) : base(source)
            {
            }
        }

        /// <summary>
        /// Excelテーブル「ProductList」を型付きで表します。
        /// </summary>
        public partial class ProductListTable : Table<ProductList>
        {
            public ProductListTable(Table source) : base(source)
            {
            }
        }

        /// <summary>
        /// Excelテーブル「sales_detail」の1行を表します。
        /// </summary>
        public partial class SalesDetail
        {

            /// <summary>
            /// Excel列「customer_id」の値を取得または設定します。
            /// </summary>
            [SpreadsheetName("customer_id")]
            public int CustomerId { get; set; }

            /// <summary>
            /// Excel列「Amount」の値を取得または設定します。
            /// </summary>
            public double Amount { get; set; }

            /// <summary>
            /// Excel列「Description」の値を取得または設定します。
            /// </summary>
            public string Description { get; set; } = "";
        }

        /// <summary>
        /// Excelテーブル「ProductList」の1行を表します。
        /// </summary>
        public partial class ProductList
        {

            /// <summary>
            /// Excel列「Id」の値を取得または設定します。
            /// </summary>
            public int Id { get; set; }

            /// <summary>
            /// Excel列「Name」の値を取得または設定します。
            /// </summary>
            public string Name { get; set; } = "";
        }
        """;
}
