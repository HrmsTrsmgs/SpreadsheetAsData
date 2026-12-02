using AwesomeAssertions;
using DocumentFormat.OpenXml.Packaging;
using Marimo.SpreadsheetAsData;
using Marimo.SpreadsheetAsData.CodeGeneration.Test.テスト補助;
using Xunit;
using static Marimo.SpreadsheetAsData.CodeGeneration.PropertyTypeInference;
using static Marimo.SpreadsheetAsData.CodeGeneration.WorkbookWrapperComponents;

namespace Marimo.SpreadsheetAsData.CodeGeneration.Test;

/// <summary>ブック、シート、テーブル、定義名の各生成部品が出力するC#宣言とその組み合わせを検証します。</summary>
public sealed class WorkbookWrapperComponentsのテスト : IDisposable
{
    /// <summary>「BasicStructure」ブックを生成器の入力として使うためのパスです。</summary>
    const string BasicStructureExcelFilePath = @"TestData\コード生成\BasicStructure.xlsx";

    /// <summary>生成部品の出力比較に使うコード生成設定です。</summary>
    readonly CodeGenerationOptions options = new();
    /// <summary>シートとテーブルを含む基本構造の生成元ブックです。</summary>
    Workbook? basicBook;

    /// <summary>基本構造が必要なテストで最初に使うときに生成元を開きます。</summary>
    Workbook BasicBook => basicBook ??= Workbook.Open(BasicStructureExcelFilePath);

    /// <summary>SourceFileは同名の生成型に隠される参照を完全修飾します。</summary>
    /// <param name="generatedName">このケースで検証する生成後のC#名。</param>
    /// <param name="expected">この入力に対する期待結果。</param>
    [Theory]
    [InlineData("Workbook", "public partial class BasicStructureBook : global::Marimo.SpreadsheetAsData.Workbook")]
    [InlineData("Worksheet", "public partial class SalesDataSheet : global::Marimo.SpreadsheetAsData.Worksheet")]
    [InlineData("Table", "public TableTable(global::Marimo.SpreadsheetAsData.Table source)")]
    [InlineData("Stream", "Open(global::System.IO.Stream stream)")]
    [InlineData("Path", "global::System.IO.Path.Combine(AppContext.BaseDirectory,")]
    [InlineData("AppContext", "Path.Combine(global::System.AppContext.BaseDirectory,")]
    [InlineData("InvalidDataException", "throw new global::System.IO.InvalidDataException();")]
    public void SourceFileは同名の生成型に隠される参照を完全修飾します(string generatedName, string expected)
    {
        SourceFile(
            BasicStructureExcelFilePath,
            new() { NameMappings = new() { ["sales_detail"] = generatedName } },
            BasicBook)
            .Should().Contain(expected);
    }

    /// <summary>SourceFileは同名の生成型がない参照を短い表記にします。</summary>
    /// <param name="expected">この入力に対する期待結果。</param>
    [Theory]
    [InlineData("public partial class BasicStructureBook : Workbook")]
    [InlineData("public partial class SalesDataSheet : Worksheet")]
    [InlineData("public SalesDetailTable(Table source)")]
    [InlineData("Open(Stream stream)")]
    [InlineData("Path.Combine(AppContext.BaseDirectory,")]
    [InlineData("throw new InvalidDataException();")]
    public void SourceFileは同名の生成型がない参照を短い表記にします(string expected)
    {
        SourceFile(BasicStructureExcelFilePath, options, BasicBook)
            .Should().Contain(expected);
    }

    /// <summary>SourceFileはSystemと同名の生成型があってもStream型は短い表記にします。</summary>
    [Fact]
    public void SourceFileはSystemと同名の生成型があってもStream型は短い表記にします()
    {
        SourceFile(
            BasicStructureExcelFilePath,
            new() { NameMappings = new() { ["sales_detail"] = "System" } },
            BasicBook)
            .Should().Contain("Open(Stream stream)");
    }

    /// <summary>生成元ブックを閉じます。</summary>
    public void Dispose() => basicBook?.Dispose();

    /// <summary>SheetPropertyDeclarationはBook型のワークシートプロパティ宣言を生成します。</summary>
    [Fact]
    public void SheetPropertyDeclarationはBook型のワークシートプロパティ宣言を生成します()
    {
        SheetPropertyDeclaration(BasicBook.Sheets["SalesData"], options)
            .Should().Be(
                """

                    /// <summary>
                    /// ワークシート「SalesData」を取得します。
                    /// </summary>
                    public SalesDataSheet SalesData => new(this);
                """);
    }

    /// <summary>SourceFileは生成するCSharpソース全体を生成します。</summary>
    [Fact]
    public void SourceFileは生成するCSharpソース全体を生成します()
    {
        SourceFile(BasicStructureExcelFilePath, options, BasicBook)
            .Should().Be(BasicStructureの期待ソース.Content);
    }

    /// <summary>BookTablePropertyDeclarationはBook型のExcelテーブルプロパティ宣言を生成します。</summary>
    [Fact]
    public void BookTablePropertyDeclarationはBook型のExcelテーブルプロパティ宣言を生成します()
    {
        BookTablePropertyDeclaration(BasicBook.Tables["sales_detail"], options)
            .Should().Be(
                """

                    /// <summary>
                    /// Excelテーブル「sales_detail」を取得します。
                    /// </summary>
                    public SalesDetailTable SalesDetail => new(Tables["sales_detail"]);
                """);
    }

    /// <summary>SheetDeclarationはSheet型宣言を生成します。</summary>
    [Fact]
    public void SheetDeclarationはSheet型宣言を生成します()
    {
        SheetDeclaration(BasicBook.Sheets["SalesData"], options)
            .Should().Be(
                """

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
                """);
    }

    /// <summary>SheetTablePropertyDeclarationはXMLコメント付きでSheet型のExcelテーブルプロパティ宣言を生成します。</summary>
    [Fact]
    public void SheetTablePropertyDeclarationはXMLコメント付きでSheet型のExcelテーブルプロパティ宣言を生成します()
    {
        SheetTablePropertyDeclaration(BasicBook.Tables["sales_detail"], options)
            .Should().Be(
                """

                    /// <summary>
                    /// Excelテーブル「sales_detail」を取得します。
                    /// </summary>
                    public SalesDetailTable SalesDetail => new(Book.Tables["sales_detail"]);
                """);
    }

    /// <summary>TableDeclarationはTable型宣言を生成します。</summary>
    [Fact]
    public void TableDeclarationはTable型宣言を生成します()
    {
        TableDeclaration(BasicBook.Tables["sales_detail"], options)
            .Should().Be(
                """

                /// <summary>
                /// Excelテーブル「sales_detail」を型付きで表します。
                /// </summary>
                public partial class SalesDetailTable : Table<SalesDetail>
                {
                    public SalesDetailTable(Table source) : base(source)
                    {
                    }
                }
                """);
    }

    /// <summary>RowDeclarationは行データ型宣言を生成します。</summary>
    [Fact]
    public void RowDeclarationは行データ型宣言を生成します()
    {
        RowDeclaration(BasicBook.Tables["sales_detail"], options)
            .Should().Be(
                """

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
                """);
    }

    /// <summary>データ行を持たないテーブルでは、空の行データ型を生成します。</summary>
    [Fact]
    public void データ行を持たないテーブルでは空の行データ型を生成します()
    {
        using var book = Workbook.Open(@"TestData\コード生成\データ行なし.xlsx");

        RowDeclaration(book.Tables["sales_detail"], options).Should().Be(EmptySalesDetailRow);
    }

    /// <summary>列定義を持たないテーブルでも、空の行データ型を生成します。</summary>
    [Fact]
    public void 列定義を持たないテーブルでは空の行データ型を生成します()
    {
        using var temporaryFiles = new TemporaryExcelFiles();
        using var book = Workbook.Open(CopyWithoutSalesDetailColumnDefinitions(temporaryFiles));

        RowDeclaration(book.Tables["sales_detail"], options).Should().Be(EmptySalesDetailRow);
    }

    /// <summary>行プロパティを持たない売上明細型のソースです。</summary>
    const string EmptySalesDetailRow =
        """

        /// <summary>
        /// Excelテーブル「sales_detail」の1行を表します。
        /// </summary>
        public partial class SalesDetail
        {

        }
        """;

    /// <summary>データ行をそのままにして売上明細テーブルの列定義だけを取り除いたブックを保存します。</summary>
    static string CopyWithoutSalesDetailColumnDefinitions(TemporaryExcelFiles temporaryFiles)
    {
        var filePath = temporaryFiles.Copy(BasicStructureExcelFilePath);
        using var document = SpreadsheetDocument.Open(filePath, true);
        var workbookPart = document.WorkbookPart
            ?? throw new InvalidDataException("テストブックにワークブックパーツがありません。");
        var table =
            (
                from sheet in workbookPart.WorksheetParts
                from part in sheet.TableDefinitionParts
                let definition = part.Table ?? throw new InvalidDataException("テストブックにテーブル要素がありません。")
                where definition.Name?.Value == "sales_detail"
                select definition
            ).Single();
        var columns = table.TableColumns
            ?? throw new InvalidDataException("売上明細テーブルに列定義がありません。");
        columns.RemoveAllChildren();
        columns.Count = 0U;
        return filePath;
    }


    /// <summary>RowPropertyDeclarationは列プロパティ宣言を生成します。</summary>
    [Fact]
    public void RowPropertyDeclarationは列プロパティ宣言を生成します()
    {
        RowPropertyDeclaration(BasicBook.Tables["sales_detail"].Columns["customer_id"], options)
            .Should().Be(
                """

                    /// <summary>
                    /// Excel列「customer_id」の値を取得または設定します。
                    /// </summary>
                    [SpreadsheetName("customer_id")]
                    public int CustomerId { get; set; }
                """);
    }

    /// <summary>ColumnAttributeDeclarationは列名とプロパティ名が異なる場合にSpreadsheetName属性を生成します。</summary>
    [Fact]
    public void ColumnAttributeDeclarationは列名とプロパティ名が異なる場合にSpreadsheetName属性を生成します()
    {
        ColumnAttributeDeclaration(
                BasicBook.Tables["sales_detail"].Columns["customer_id"],
                "CustomerId",
                new())
            .Should().Be(
                """
                    [SpreadsheetName("customer_id")]

                """);
    }

    /// <summary>ColumnAttributeDeclarationは列名とプロパティ名が一致する場合に空文字列を返します。</summary>
    [Fact]
    public void ColumnAttributeDeclarationは列名とプロパティ名が一致する場合に空文字列を返します()
    {
        ColumnAttributeDeclaration(
                BasicBook.Tables["sales_detail"].Columns["Amount"],
                "Amount",
                new())
            .Should().Be("");
    }

    /// <summary>ColumnPropertyTypeNameは列値からプロパティ型名を生成します。</summary>
    /// <param name="columnName">型推論の対象となるExcelテーブルの列名。</param>
    /// <param name="typeName">列の値から推論されるC#の型名。</param>
    [Theory]
    [InlineData("customer_id", "int")]
    [InlineData("Amount", "double")]
    [InlineData("Description", "string")]
    public void ColumnPropertyTypeNameは列値からプロパティ型名を生成します(
        string columnName,
        string typeName)
    {
        ColumnPropertyTypeName(BasicBook.Tables["sales_detail"].Columns[columnName])
            .Should().Be(typeName);
    }
}

/// <summary>列の値と単一セルの値にそれぞれ適用する型推論を確認します。</summary>
public sealed class PropertyTypeInferenceのテスト
{
    /// <summary>列値の組み合わせからC#のプロパティ型名を推論します。</summary>
    /// <param name="first">1行目のセル値。</param>
    /// <param name="second">2行目のセル値。</param>
    /// <param name="typeName">既存の列型推論で選ぶ型名。</param>
    [Theory]
    [InlineData(null, null, "string")]
    [InlineData("text", null, "string")]
    [InlineData((double)int.MinValue, (double)int.MaxValue, "int")]
    [InlineData((double)int.MinValue - 1, 0.0, "double")]
    [InlineData(0.0, (double)int.MaxValue + 1, "double")]
    [InlineData(1.0, null, "int?")]
    [InlineData(1.5, null, "double?")]
    [InlineData(true, false, "bool")]
    [InlineData(true, null, "bool?")]
    [InlineData("text", 1.0, "dynamic")]
    public void 列の値を組み合わせてプロパティの型名を決めます(
        object? first,
        object? second,
        string typeName)
    {
        using var temporaryFiles = new TemporaryExcelFiles();
        using var book = Workbook.Open(temporaryFiles.Copy(@"TestData\コード生成\BasicStructure.xlsx"));
        var table = book.Tables["sales_detail"];
        var column = table.Columns["Amount"];
        table.Rows.First()[column].TypedValue = ToTypedValue(first);
        table.Rows.Last()[column].TypedValue = ToTypedValue(second);

        ColumnPropertyTypeName(column).Should().Be(typeName);
    }

    /// <summary>すべての行が日時の場合は、完全修飾した日時型を選びます。</summary>
    [Fact]
    public void 日時だけの列は完全修飾した日時型を選びます()
    {
        using var book = Workbook.Open(@"TestData\DateTimeTable.xlsx");
        var column =
            (
                from table in book.Tables
                from it in table.Columns
                where it.Name == "StartedAt"
                select it
            ).Single();

        ColumnPropertyTypeName(column).Should().Be("global::System.DateTime");
    }

    /// <summary>単一セルでは実行時の値に対応するC#プロパティ型名を選びます。</summary>
    /// <param name="value">セルに入る値。</param>
    /// <param name="typeName">既存の単一セル型推論で選ぶ型名。</param>
    [Theory]
    [InlineData("text", "string")]
    [InlineData(1.0, "double")]
    [InlineData(true, "bool")]
    [InlineData(null, "dynamic")]
    public void 単一セルの値からプロパティの型名を決めます(object? value, string typeName) =>
        CellValueTypeName(ToTypedValue(value)).Should().Be(typeName);

    /// <summary>セル値のテスト入力を、セルへの書き込みとセル型推論で使う値型へ変換します。</summary>
    static TypedValue ToTypedValue(object? value) =>
        value switch
        {
            string text => text,
            double number => number,
            bool boolean => boolean,
            null => new BlankValue(),
            _ => throw new ArgumentException("テスト入力に対応するセル値の型がありません。", nameof(value))
        };
}


/// <summary>定義名から生成するブックとシートのプロパティ宣言を確認します。</summary>
public sealed class 定義名の生成部品のテスト : IDisposable
{
    /// <summary>検証する定義名を含む生成元ブックです。</summary>
    readonly Workbook definedNamesBook = Workbook.Open(@"TestData\コード生成\衝突なし\定義名.xlsx");

    /// <summary>プロパティの宣言に適用する生成設定です。</summary>
    readonly CodeGenerationOptions options = new();

    /// <summary>生成元ブックを閉じます。</summary>
    public void Dispose() => definedNamesBook.Dispose();

    /// <summary>BookCellDefinedNamePropertyDeclarationはブックスコープ単一セル定義名プロパティ宣言を生成します。</summary>
    [Fact]
    public void BookCellDefinedNamePropertyDeclarationはブックスコープ単一セル定義名プロパティ宣言を生成します()
    {
        BookCellDefinedNamePropertyDeclaration(
                definedNamesBook.DefinedNames.Single(it => it.Name == "main_cell"),
                options)
            .Should().Be(
                """

                    /// <summary>
                    /// 定義名「main_cell」が表すセルの値を取得または設定します。
                    /// </summary>
                    public dynamic MainCell
                    {
                        get => Cell["main_cell"].Value;
                        set => Cell["main_cell"].Value = value;
                    }
                """);
    }

    /// <summary>BookCellRangeDefinedNamePropertyDeclarationはブックスコープ複数セル定義名プロパティ宣言を生成します。</summary>
    [Fact]
    public void BookCellRangeDefinedNamePropertyDeclarationはブックスコープ複数セル定義名プロパティ宣言を生成します()
    {
        BookCellRangeDefinedNamePropertyDeclaration(
                definedNamesBook.DefinedNames.Single(it => it.Name == "main_range"),
                options)
            .Should().Be(
                """

                    /// <summary>
                    /// 定義名「main_range」が表すセル範囲の値を取得または設定します。
                    /// </summary>
                    public IEnumerable<IEnumerable<dynamic?>> MainRange
                    {
                        get => Range["main_range"].Values;
                        set => Range["main_range"].Values = value;
                    }
                """);
    }

    /// <summary>SheetCellDefinedNamePropertyDeclarationはシートローカル単一セル定義名プロパティ宣言を生成します。</summary>
    [Fact]
    public void SheetCellDefinedNamePropertyDeclarationはシートローカル単一セル定義名プロパティ宣言を生成します()
    {
        SheetCellDefinedNamePropertyDeclaration(
                definedNamesBook.Sheets["sales_data"],
                definedNamesBook.DefinedNames.Single(it => it.Name == "local_cell"),
                options)
            .Should().Be(
                """

                    /// <summary>
                    /// ワークシート「sales_data」の定義名「local_cell」が表すセルの値を取得または設定します。
                    /// </summary>
                    public dynamic LocalCell
                    {
                        get => Cell["local_cell"].Value;
                        set => Cell["local_cell"].Value = value;
                    }
                """);
    }

    /// <summary>SheetCellRangeDefinedNamePropertyDeclarationはシートローカル複数セル定義名プロパティ宣言を生成します。</summary>
    [Fact]
    public void SheetCellRangeDefinedNamePropertyDeclarationはシートローカル複数セル定義名プロパティ宣言を生成します()
    {
        SheetCellRangeDefinedNamePropertyDeclaration(
                definedNamesBook.Sheets["sales_data"],
                definedNamesBook.DefinedNames.Single(it => it.Name == "local_range"),
                options)
            .Should().Be(
                """

                    /// <summary>
                    /// ワークシート「sales_data」の定義名「local_range」が表すセル範囲の値を取得または設定します。
                    /// </summary>
                    public IEnumerable<IEnumerable<dynamic?>> LocalRange
                    {
                        get => Range["local_range"].Values;
                        set => Range["local_range"].Values = value;
                    }
                """);
    }
}

/// <summary>文字列と型名からコードの断片を組み立てる操作を検証します。</summary>
public sealed class コード生成の文字列処理のテスト
{
    /// <summary>PropertyInitializerはプロパティ型名から初期化子を生成します。</summary>
    /// <param name="propertyTypeName">初期化子を選択する対象のC#型名。</param>
    /// <param name="initializer">生成されたプロパティに期待する初期化子。</param>
    [Theory]
    [InlineData("string", " = \"\";")]
    [InlineData("int", "")]
    public void PropertyInitializerはプロパティ型名から初期化子を生成します(
        string propertyTypeName,
        string initializer)
    {
        PropertyInitializer(propertyTypeName)
            .Should().Be(initializer);
    }

    /// <summary>JoinLinesは生成ブロックを改行で連結します。</summary>
    [Fact]
    public void JoinLinesは生成ブロックを改行で連結します()
    {
        JoinLines(["first", "second", "third"])
            .Should().Be(
                """
                first
                second
                third
                """);
    }

    /// <summary>生成する断片がない場合は空文字列を返します。</summary>
    [Fact]
    public void JoinLinesは断片がなければ空文字列を返します()
    {
        JoinLines([]).Should().BeEmpty();
    }

    /// <summary>一つの断片に含まれる改行を保ち、区切りを追加しません。</summary>
    [Fact]
    public void JoinLinesは断片が一つなら内部の改行をそのまま返します()
    {
        JoinLines(["first\ncontinued"]).Should().Be("first\ncontinued");
    }

    /// <summary>StringLiteralは生成コード内の文字列リテラルを生成します。</summary>
    [Fact]
    public void StringLiteralは生成コード内の文字列リテラルを生成します()
    {
        StringLiteral(@"C:\temp\""book.xlsx")
            .Should().Be(
                """""
                "C:\\temp\\\"book.xlsx"
                """"");
    }

    /// <summary>StringLiteralは改行をエスケープします。</summary>
    /// <param name="value">このケースで変換または判定する入力値。</param>
    /// <param name="expected">この入力に対する期待結果。</param>
    [Theory]
    [InlineData("first\nsecond", "\"first\\nsecond\"")]
    [InlineData("first\rsecond", "\"first\\rsecond\"")]
    [InlineData("first\r\nsecond", "\"first\\r\\nsecond\"")]
    public void StringLiteralは改行をエスケープします(string value, string expected)
    {
        StringLiteral(value).Should().Be(expected);
    }
}
