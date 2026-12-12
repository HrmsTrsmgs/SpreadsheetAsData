using System.Reflection;
using AwesomeAssertions;
using Marimo.SpreadsheetAsData;
using Marimo.SpreadsheetAsData.CodeGeneration.Test.テスト補助;
using Microsoft.CodeAnalysis;
using Xunit;

namespace Marimo.SpreadsheetAsData.CodeGeneration.Test;

public sealed partial class WorkbookWrapperGeneratorのテスト
{
    /// <summary>日時列と数値列の生成と実データの読み書きを確認するブックです。</summary>
    const string DateTimeExcelFilePath = @"TestData\DateTimeTable.xlsx";

    /// <summary>生成されたTableはPOCOをExcel上の順序で列挙します。</summary>
    [Fact]
    public void 生成されたTableはPOCOをExcel上の順序で列挙します()
    {
        using var book = ArrangeBasicStructureBook();

        dynamic bookAccessor = book;
        IEnumerable<object> salesDetail = bookAccessor.SalesDetail;
        var tested = salesDetail.ToArray();

        tested.Select(it => PropertyValue(it, "CustomerId"))
            .Should().Equal(1, 2);
        tested.Select(it => PropertyValue(it, "Amount"))
            .Should().Equal(10.5, 20.5);
        tested.Select(it => PropertyValue(it, "Description"))
            .Should().Equal("a", "b");
    }

    /// <summary>生成されたTableをTableとして扱うと非型付き行を利用できます。</summary>
    [Fact]
    public void 生成されたTableをTableとして扱うと非型付き行を利用できます()
    {
        using var book = ArrangeBasicStructureBook();

        dynamic bookAccessor = book;
        Table tested = bookAccessor.SalesDetail;

        tested.Rows.Should().NotBeEmpty();
    }

    /// <summary>日時書式と数値書式から、生成した行プロパティの型を区別します。</summary>
    /// <param name="propertyName">生成された行で型を調べるプロパティ名。</param>
    /// <param name="expectedType">対象プロパティに期待する型。</param>
    [Theory]
    [InlineData("StartedAt", typeof(DateTime))]
    [InlineData("Amount", typeof(double))]
    public void 生成された行型は同じシリアル値でも日時列と数値列を区別します(
        string propertyName, Type expectedType)
    {
        var rowType =
            GeneratedCodeInspection.CompileAssembly(DateTimeExcelFilePath)
                .GeneratedType("SalesDetail");

        (rowType.GetProperty(propertyName)?.PropertyType).Should().Be(expectedType);
    }

    /// <summary>生成したテーブルが、日時列の最初のシリアル値を期待する暦日時へ変換します。</summary>
    [Fact]
    public void 生成されたTableは日時列の値をDateTimeとして読み込みます()
    {
        using var book = ArrangeGeneratedDateTimeBook();
        dynamic bookAccessor = book;
        IEnumerable<object> rows = bookAccessor.SalesDetail;

        PropertyValue(rows.First(), "StartedAt").Should().Be(new DateTime(2026, 11, 30, 9, 15, 20));
    }

    /// <summary>生成したテーブルで置き換えた日時が保存後のExcelセルにも残ります。</summary>
    [Fact]
    public void 生成されたTableのReplaceで日時を書き込んで保存できます()
    {
        var startedAt = new DateTime(2026, 12, 1, 14, 30, 45);
        string filePath;
        using (var book = ArrangeFor生成されたTableのReplaceで日時を書き込んで保存できます(out filePath))
        {
            dynamic bookAccessor = book;
            dynamic tableAccessor = bookAccessor.SalesDetail;
            IEnumerable<object> rows = tableAccessor;
            dynamic replacement = CreateDateTimeReplacement(rows.First(), "StartedAt", startedAt);

            tableAccessor.Replace(replacement);
            book.Save();
        }

        using var savedBook = Workbook.Open(filePath);
        (savedBook.Tables["sales_detail"].Rows.First()["StartedAt"].Value as object).Should().Be(startedAt);
    }

    /// <summary>日時列を持つ生成Bookで、保存に使う一時コピーを開きます。</summary>
    Workbook ArrangeFor生成されたTableのReplaceで日時を書き込んで保存できます(out string filePath)
    {
        filePath = temporaryFiles.Copy(DateTimeExcelFilePath);
        return ArrangeGeneratedDateTimeBook(filePath);
    }

    /// <summary>日時と空欄がある列の型をDateTime?にし、nullable有効でも初期化の警告なくコンパイルします。</summary>
    [Fact]
    public void 生成された行型は日時と空欄が混在する列をDateTimeのnullable型にします()
    {
        var sourcePath = ArrangeDateTimeColumnWithBlank();
        var assembly =
            GeneratedSourceCompiler.Compile(
                GeneratedCodeInspection.GenerateSources(sourcePath),
                warningsAsErrors: ["CS8618"],
                nullableContextOptions: NullableContextOptions.Enable);

        RequiredProperty(assembly.GeneratedType("SalesDetail"), "EndedAt")
            .PropertyType.Should().Be(typeof(DateTime?));
    }

    /// <summary>型名の衝突がない日時列にはusing Systemを使う短い型名を生成します。</summary>
    [Fact]
    public void 日時型名の衝突がなければ短い型名を生成します()
    {
        var sourcePath = ArrangeDateTimeColumnWithBlank();
        var sources = GeneratedCodeInspection.GenerateSources(sourcePath);
        var row = GeneratedCodeInspection.SyntaxFrom(sources).GeneratedType("SalesDetail");

        sources.Should().Contain(it => it.Contains("using System;"));
        row.Property("StartedAt").Type.ToString().Should().Be("DateTime");
        row.Property("EndedAt").Type.ToString().Should().Be("DateTime?");
        RequiredProperty(GeneratedCodeInspection.AssemblyFrom(sources).GeneratedType("SalesDetail"), "EndedAt")
            .PropertyType.Should().Be(typeof(DateTime?));
    }

    /// <summary>生成型がDateTimeと衝突するときは日時列に完全修飾名を使います。</summary>
    [Fact]
    public void 日時型名が生成型と衝突するときは完全修飾名を生成します()
    {
        var sourcePath = ArrangeDateTimeColumnWithBlank();
        var sources =
            GeneratedCodeInspection.GenerateSources(
                sourcePath,
                options => options.NameMappings["sales_detail"] = "DateTime");
        var row = GeneratedCodeInspection.SyntaxFrom(sources).GeneratedType("DateTime");

        row.Property("StartedAt").Type.ToString().Should().Be("global::System.DateTime");
        row.Property("EndedAt").Type.ToString().Should().Be("global::System.DateTime?");
        RequiredProperty(GeneratedCodeInspection.AssemblyFrom(sources).GeneratedType("DateTime"), "EndedAt")
            .PropertyType.Should().Be(typeof(DateTime?));
    }

    /// <summary>生成された型付きTableで、終了日時が入った行と空欄の行を日時とnullとして読み取ります。</summary>
    [Fact]
    public void 生成されたTableは日時と空欄を日時とnullに読み分けます()
    {
        var (filePath, assembly) = ArrangeCompiledDateTimeColumnWithBlank();
        using var book = Workbook.Open(filePath);

        ArrangeGeneratedDateTimeTable(book, assembly)
            .Select(it => PropertyValue(it, "EndedAt"))
            .Should().Equal(new DateTime(2026, 11, 30, 10, 30, 0), null);
    }

    /// <summary>生成された型付きTableで終了日時を消し、別の行に設定して、両方を保存後に確認します。</summary>
    [Fact]
    public void 生成されたTableのReplaceで日時とnullを保存できます()
    {
        var endedAt = new DateTime(2026, 12, 1, 14, 30, 45);
        var (filePath, assembly) = ArrangeCompiledDateTimeColumnWithBlank();
        using (var book = Workbook.Open(filePath))
        {
            var table = ArrangeGeneratedDateTimeTable(book, assembly);
            var rows = table.ToArray();
            dynamic endedRow = rows.First();
            dynamic openRow = rows.Last();
            endedRow.EndedAt = null;
            openRow.EndedAt = endedAt;

            dynamic tableAccessor = table;
            dynamic replacement = CreateRows(assembly.GeneratedType("SalesDetail"), rows);
            tableAccessor.Replace(replacement);
            book.Save();
        }

        using var savedBook = Workbook.Open(filePath);
        savedBook.Tables["sales_detail"].Rows
            .Select(it => it["EndedAt"].TypedValue.Value)
            .Should().Equal(new BlankValue(), endedAt);
    }

    /// <summary>生成されたTableは混在列の値を元の型のまま読み込みます。</summary>
    [Fact]
    public void 生成されたTableは混在列の値を元の型のまま読み込みます()
    {
        var excelFilePath = ArrangeEditedSource(
            BasicStructureExcelFilePath,
            book => book.Tables["sales_detail"].Rows.First()["Description"].Value = 1d);

        using var sourceBook = Workbook.Open(excelFilePath);
        var tested = ArrangeGeneratedSalesDetailTable(sourceBook, excelFilePath);

        tested.Select(it => PropertyValue(it, "Description")).Should().Equal(1d, "b");
    }

    /// <summary>生成されたTableは改行を含む列名からも値を読み込みます。</summary>
    [Fact]
    public void 生成されたTableは改行を含む列名からも値を読み込みます()
    {
        const string excelFilePath = @"TestData\コード生成\改行列名.xlsx";
        using var sourceBook = Workbook.Open(excelFilePath, validate: true);
        var tested = ArrangeGeneratedSalesDetailTable(sourceBook, excelFilePath);

        tested.Select(it => PropertyValue(it, "Customer_id")).Should().Equal(1, 2);
    }

    /// <summary>生成されたTable型からTableの構造情報を使用できます。</summary>
    [Fact]
    public void 生成されたTable型からTableの構造情報を使用できます()
    {
        using var book = ArrangeBasicStructureBook();

        dynamic bookAccessor = book;
        Table tested = bookAccessor.SalesDetail;

        tested.Name.Should().Be("sales_detail");
        tested.Worksheet.Should().NotBeNull();
        tested.Range.Should().NotBeNull();
        tested.Columns.Should().NotBeEmpty();
    }

    /// <summary>生成されたTableはReadTableで取得した型付きTableと同じ行データを返します。</summary>
    [Fact]
    public void 生成されたTableはReadTableで取得した型付きTableと同じ行データを返します()
    {
        (object? CustomerId, object? Amount, object? Description)[] generatedRows;

        using (var generatedWorkbook = ArrangeBasicStructureBook())
        {
            dynamic bookAccessor = generatedWorkbook;
            IEnumerable<object> salesDetail = bookAccessor.SalesDetail;
            generatedRows = [.. salesDetail.Select(ReadGeneratedRow)];
        }

        using var book = Workbook.Open(BasicStructureExcelFilePath);

        generatedRows.Should().Equal(
                book.ReadTable<ReadTableComparison>("sales_detail")
                    .Select(ReadHandWrittenRow));
    }

    /// <summary>生成されたBookのReadは生成されたTableと同じ行データを返します。</summary>
    [Fact]
    public void 生成されたBookのReadは生成されたTableと同じ行データを返します()
    {
        using var book = ArrangeBasicStructureBook();
        dynamic bookAccessor = book;
        dynamic dataAccessor = bookAccessor.Read();
        IEnumerable<object> tested = dataAccessor.SalesDetail;
        IEnumerable<object> tableRows = bookAccessor.SalesDetail;

        tested.Select(ReadGeneratedRow)
            .Should().Equal(tableRows.Select(ReadGeneratedRow));
    }

    /// <summary>生成されたBookのReplaceは生成されたTableのReplaceと同じセル値を書き込みます。</summary>
    [Fact]
    public void 生成されたBookのReplaceは生成されたTableのReplaceと同じセル値を書き込みます()
    {
        var generatedAssembly =
            GeneratedCodeInspection.CompileAssembly(BasicStructureExcelFilePath);
        var rowType = generatedAssembly.GeneratedType("SalesDetail");
        using var tested = ArrangeEditableBasicStructureBook(generatedAssembly);
        using var tableBook = ArrangeEditableBasicStructureBook(generatedAssembly);
        dynamic bookAccessor = tested;
        dynamic tableBookAccessor = tableBook;
        dynamic dataAccessor = bookAccessor.Read();
        dynamic replacement =
            CreateSalesDetailRows(
                rowType,
                (10, 1.5, "first"),
                (20, 2.5, "second"));
        dataAccessor.SalesDetail = replacement;

        bookAccessor.Replace(dataAccessor);
        tableBookAccessor.SalesDetail.Replace(replacement);

        tested.Tables["sales_detail"].Range.Values.Should().BeEquivalentTo(
            tableBook.Tables["sales_detail"].Range.Values,
            options => options.WithStrictOrdering());
    }

    /// <summary>生成されたBook型のReplaceはOpenで欠落を許すと存在しないテーブルを飛ばします。</summary>
    [Fact]
    public void 生成されたBook型のReplaceはOpenで欠落を許すと存在しないテーブルを飛ばします()
    {
        const string filePath = @"TestData\コード生成\テーブル名変更.xlsx";
        var generatedAssembly = GeneratedCodeInspection.CompileAssembly(BasicStructureExcelFilePath);
        var bookType = generatedAssembly.GeneratedType("BasicStructureBook");
        const bool allowMissingTargets = true;
        using var tested = bookType.InvokeStaticMethod<Workbook>("Open", filePath, allowMissingTargets);

        dynamic data = CreateBookDataWithSalesDetail(generatedAssembly, (1, 99.5, "更新"));
        data.ProductList = (dynamic)CreateProductRows(generatedAssembly.GeneratedType("ProductList"), (9, "書き込まない値"));

        dynamic bookAccessor = tested;
        bookAccessor.Replace(data);

        tested.Tables["sales_detail"].Rows.Select(it => it["Amount"].Value).Should().Equal(99.5d, 20.5d);
        var untouched = tested.Tables["OtherProducts"].Rows.Single();
        untouched["Id"].TypedValue.Value.Should().Be(1d);
        untouched["Name"].TypedValue.Value.Should().Be("product-a");
    }

    /// <summary>書式文字が生成名から除かれても、生成Dataは読み取りと置換で同じ表を参照します。</summary>
    [Fact]
    public void 生成Bookは書式文字を含む表のデータを読み書きできます()
    {
        const string filePath = @"TestData\コード生成\書式文字付きテーブル\BasicStructure.xlsx";
        const string excelTableName = "sales\u200C_detail";
        var bookType = GeneratedCodeInspection.CompileBookType(filePath, "BasicStructureBook");
        using var book = bookType.InvokeStaticMethod<Workbook>("Open", filePath);
        dynamic bookAccessor = book;

        object tested = bookAccessor.Read();
        var rows = (IEnumerable<object>?)PropertyValue(tested, "Sales_detail");

        rows.Should().NotBeNull();
        rows.Select(it => PropertyValue(it, "Amount")).Should().Equal(10.5d, 20.5d);

        dynamic replacement = tested;
        replacement.Sales_detail = (dynamic)CreateSalesDetailRows(rows.First().GetType(), (1, 99.5, "更新"));
        bookAccessor.Replace(replacement);

        book.Tables[excelTableName].Rows.Select(it => it["Amount"].TypedValue.Value)
            .Should().Equal(99.5d, 20.5d);
    }

    /// <summary>生成されたBook型のReplaceはOpenで欠落を許すと存在する列に書き込みます。</summary>
    [Fact]
    public void 生成されたBook型のReplaceはOpenで欠落を許すと存在する列に書き込みます()
    {
        var generatedAssembly = GeneratedCodeInspection.CompileAssembly(BasicStructureExcelFilePath);
        var bookType = generatedAssembly.GeneratedType("BasicStructureBook");
        var filePath = temporaryFiles.Copy(@"TestData\コード生成\列不足.xlsx");
        const bool allowMissingTargets = true;
        using var tested = bookType.InvokeStaticMethod<Workbook>("Open", filePath, allowMissingTargets);

        dynamic data = CreateBookDataWithSalesDetail(generatedAssembly, (1, 99.5, "更新"));
        dynamic bookAccessor = tested;
        bookAccessor.Replace(data);

        tested.Tables["sales_detail"].Rows.Select(it => it["Amount"].Value).Should().Equal(99.5d, 20.5d);
    }

    /// <summary>生成されたTableのReplaceはOpenで列欠落を許すと存在する列を更新します。</summary>
    [Fact]
    public void 生成されたTableのReplaceはOpenで列欠落を許すと存在する列を更新します()
    {
        var (bookType, filePath, replacement) =
            ArrangeFor生成されたTableのReplaceはOpenで列欠落を許すと存在する列を更新します(
                @"TestData\コード生成\列不足.xlsx",
                (42, 99.5d, "更新"));
        const bool allowMissingTargets = true;
        using var tested = bookType.InvokeStaticMethod<Workbook>("Open", filePath, allowMissingTargets);

        dynamic book = tested;
        book.SalesDetail.Replace((dynamic)replacement);

        var rows = tested.Tables["sales_detail"].Rows;
        rows.Select(it => it["customer_id"].Value).Should().Equal(42d, 2d);
        rows.Select(it => it["Amount"].Value).Should().Equal(99.5d, 20.5d);
    }

    /// <summary>見本から生成したBook型と行型を使い、列が足りない書き込み先と置換行を用意します。</summary>
    (Type BookType, string FilePath, Array Replacement)
        ArrangeFor生成されたTableのReplaceはOpenで列欠落を許すと存在する列を更新します(
            string sourcePath,
            (int CustomerId, double Amount, string Description) salesDetail)
    {
        var generatedAssembly = GeneratedCodeInspection.CompileAssembly(BasicStructureExcelFilePath);
        return (
            generatedAssembly.GeneratedType("BasicStructureBook"),
            temporaryFiles.Copy(sourcePath),
            CreateSalesDetailRows(generatedAssembly.GeneratedType("SalesDetail"), salesDetail));
    }

    /// <summary>生成されたTableはOpenで列欠落を許しても型付き行の列挙で欠落列を報告します。</summary>
    [Fact]
    public void 生成されたTableはOpenで列欠落を許しても型付き行の列挙で欠落列を報告します()
    {
        var bookType =
            GeneratedCodeInspection.CompileAssembly(BasicStructureExcelFilePath).GeneratedType("BasicStructureBook");
        const bool allowMissingTargets = true;
        using var book =
            bookType.InvokeStaticMethod<Workbook>("Open", @"TestData\コード生成\列不足.xlsx", allowMissingTargets);
        IEnumerable<object> tested = ((dynamic)book).SalesDetail;

        Action enumerate = () => _ = tested.ToArray();

        enumerate.Should().Throw<TableMappingException>().Which.ColumnName.Should().Be("Description");
    }

    /// <summary>生成されたTableのReplaceは手書きPOCOのReplaceと同じセル値を保存します。</summary>
    [Fact]
    public void 生成されたTableのReplaceは手書きPOCOのReplaceと同じセル値を保存します()
    {
        var filePath = temporaryFiles.Copy(BasicStructureExcelFilePath);
        var generatedAssembly =
            GeneratedCodeInspection.CompileAssembly(BasicStructureExcelFilePath);
        var rowType = generatedAssembly.GeneratedType("SalesDetail");
        var replacement = ArrangeFor生成されたTableのReplaceは手書きPOCOのReplaceと同じセル値を保存します();

        using (var tested = generatedAssembly.GeneratedInstance<Workbook>("BasicStructureBook", filePath))
        {
            dynamic bookAccessor = tested;
            dynamic generatedRows =
                CreateSalesDetailRows(
                    rowType,
                    [.. replacement.Select(it => (it.CustomerId, it.Amount, it.Description))]);

            bookAccessor.SalesDetail.Replace(generatedRows);
            tested.Save();
        }

        using var savedBook = Workbook.Open(filePath);
        using var handWrittenBook = Workbook.Open(temporaryFiles.Copy(BasicStructureExcelFilePath));
        handWrittenBook.ReadTable<ReadTableComparison>("sales_detail").Replace(replacement);

        savedBook.Tables["sales_detail"].Range.Values.Should().BeEquivalentTo(
            handWrittenBook.Tables["sales_detail"].Range.Values,
            options => options.WithStrictOrdering());
    }

    /// <summary>両方のReplaceへ渡す、値の異なる明細行を用意します。</summary>
    static ReadTableComparison[] ArrangeFor生成されたTableのReplaceは手書きPOCOのReplaceと同じセル値を保存します() =>
        [
            new() { CustomerId = 10, Amount = 1.5, Description = "first" },
            new() { CustomerId = 20, Amount = 2.5, Description = "second" }
        ];

    /// <summary>生成された行から顧客ID、金額、説明を取り出し、手書きの行型と比較できる形にします。</summary>
    static (object? CustomerId, object? Amount, object? Description) ReadGeneratedRow(object row) =>
        (
            PropertyValue(row, "CustomerId"),
            PropertyValue(row, "Amount"),
            PropertyValue(row, "Description")
        );

    /// <summary>実行時に生成された型のプロパティ値を名前で取り出します。</summary>
    static object? PropertyValue(object source, string propertyName) =>
        RequiredProperty(source.GetType(), propertyName).GetValue(source);

    /// <summary>テストで使う生成プロパティを取得し、欠落時は型名とプロパティ名を示します。</summary>
    static PropertyInfo RequiredProperty(Type type, string propertyName) =>
        type.GetProperty(propertyName)
        ?? throw new InvalidOperationException($"生成型 {type.Name} にプロパティ {propertyName} がありません。");

    /// <summary>手書きの行型から、生成行と同じ並びで比較する値を取り出します。</summary>
    static (object? CustomerId, object? Amount, object? Description) ReadHandWrittenRow(ReadTableComparison row) =>
        (
            row.CustomerId,
            row.Amount,
            row.Description
        );

    /// <summary>指定した明細を持つ生成Data型を用意します。</summary>
    static object CreateBookDataWithSalesDetail(
        Assembly generatedAssembly,
        (int CustomerId, double Amount, string Description) salesDetail)
    {
        dynamic data = generatedAssembly.GeneratedInstance<object>("BasicStructureData");
        data.SalesDetail = (dynamic)CreateSalesDetailRows(generatedAssembly.GeneratedType("SalesDetail"), salesDetail);
        return data;
    }

    /// <summary>指定した商品を、生成された商品行型の配列にします。</summary>
    static Array CreateProductRows(Type rowType, (int Id, string Name) product)
    {
        dynamic row = Activator.CreateInstance(rowType) ?? throw new InvalidOperationException(rowType.Name);
        row.Id = product.Id;
        row.Name = product.Name;
        return CreateRows(rowType, (object)row);
    }

    /// <summary>明細を入力順に生成行型の配列へ変換します。</summary>
    static Array CreateSalesDetailRows(
        Type rowType,
        params (int CustomerId, double Amount, string Description)[] sourceRows) =>
        CreateRows(rowType, [.. sourceRows.Select(it => CreateSalesDetailRow(rowType, it))]);

    /// <summary>読み取った生成行の指定列の日時を上書きし、Replaceに渡せる配列にします。</summary>
    static Array CreateDateTimeReplacement(object row, string propertyName, DateTime value)
    {
        var rowType = row.GetType();
        RequiredProperty(rowType, propertyName).SetValue(row, value);
        return CreateRows(rowType, row);
    }

    /// <summary>Replaceに渡す行を、実行時に生成された行型の配列にします。</summary>
    static Array CreateRows(Type rowType, params object[] sourceRows)
    {
        var rows = Array.CreateInstance(rowType, sourceRows.Length);
        Array.Copy(sourceRows, rows, sourceRows.Length);
        return rows;
    }

    /// <summary>顧客ID、金額、説明を設定した生成行を作ります。</summary>
    static object CreateSalesDetailRow(
        Type rowType,
        (int CustomerId, double Amount, string Description) source)
    {
        var row =
            Activator.CreateInstance(rowType)
                ?? throw new InvalidOperationException(rowType.Name);

        RequiredProperty(rowType, "CustomerId").SetValue(row, source.CustomerId);
        RequiredProperty(rowType, "Amount").SetValue(row, source.Amount);
        RequiredProperty(rowType, "Description").SetValue(row, source.Description);

        return row;
    }

    /// <summary>生成された行と同じ明細を手書きの型で読み、結果を比較するための行型です。</summary>
    sealed class ReadTableComparison
    {
        /// <summary>Excel上の「customer_id」に対応付けるプロパティです。</summary>
        [SpreadsheetName("customer_id")]
        public int CustomerId { get; set; }

        /// <summary>読み取り結果を比較する明細の金額です。</summary>
        public double Amount { get; set; }

        /// <summary>明細の説明文です。</summary>
        public string Description { get; set; } = "";
    }

    /// <summary>元のExcelを編集しないよう、既に生成したBook型で一時コピーを開きます。</summary>
    Workbook ArrangeEditableBasicStructureBook(Assembly generatedAssembly) =>
        generatedAssembly.GeneratedInstance<Workbook>("BasicStructureBook", temporaryFiles.Copy(BasicStructureExcelFilePath));

    /// <summary>指定したブックから生成されたテーブル型を、同じブックのテーブルに結び付けます。</summary>
    static IEnumerable<object> ArrangeGeneratedSalesDetailTable(Workbook sourceBook, string excelFilePath) =>
        GeneratedCodeInspection.CompileAssembly(excelFilePath)
            .GeneratedInstance<IEnumerable<object>>("SalesDetailTable", sourceBook.Tables["sales_detail"]);

    /// <summary>日時列を持つExcelからBook型を生成し、既定の入力か指定されたファイルを開きます。</summary>
    static Workbook ArrangeGeneratedDateTimeBook(string? openedFilePath = null)
    {
        var assembly = GeneratedCodeInspection.CompileAssembly(DateTimeExcelFilePath);
        return openedFilePath is null
            ? assembly.GeneratedInstance<Workbook>("DateTimeTableBook")
            : assembly.GeneratedInstance<Workbook>("DateTimeTableBook", openedFilePath);
    }

    /// <summary>2行目の終了日時だけを空欄にし、既存行と日時書式を保った生成用ブックを作ります。</summary>
    string ArrangeDateTimeColumnWithBlank() =>
        ArrangeEditedSource(
            DateTimeExcelFilePath,
            book => book.Tables["sales_detail"].Rows.Last()["EndedAt"].Value = null);

    /// <summary>終了日時に空欄があるブックと、そこからコンパイルした生成型を用意します。</summary>
    (string FilePath, Assembly Assembly) ArrangeCompiledDateTimeColumnWithBlank()
    {
        var sourcePath = ArrangeDateTimeColumnWithBlank();
        return (sourcePath, GeneratedCodeInspection.CompileAssembly(sourcePath));
    }

    /// <summary>生成した売上明細Tableを指定されたブックのテーブルに結び付けます。</summary>
    static IEnumerable<object> ArrangeGeneratedDateTimeTable(Workbook book, Assembly assembly) =>
        assembly.GeneratedInstance<IEnumerable<object>>("SalesDetailTable", book.Tables["sales_detail"]);
}
