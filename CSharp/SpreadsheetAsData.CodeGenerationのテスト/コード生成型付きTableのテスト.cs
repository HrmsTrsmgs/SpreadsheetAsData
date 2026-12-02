using System.Reflection;
using AwesomeAssertions;
using Marimo.SpreadsheetAsData;
using Marimo.SpreadsheetAsData.CodeGeneration.Test.テスト補助;
using Xunit;

namespace Marimo.SpreadsheetAsData.CodeGeneration.Test;

/// <summary>生成したテーブル型を実際に開き、明細の列挙・置換と元テーブルの構造へのアクセスを検証します。</summary>
public sealed class コード生成型付きTableのテスト : IDisposable
{
    /// <summary>「BasicStructure」ブックを生成器の入力として使うためのパスです。</summary>
    const string BasicStructureExcelFilePath = @"TestData\コード生成\BasicStructure.xlsx";
    const string DateTimeExcelFilePath = @"TestData\DateTimeTable.xlsx";

    /// <summary>元のテストデータを変更せず、書き込みや保存を確認するための作業ファイルを管理します。</summary>
    readonly TemporaryExcelFiles temporaryFiles = new();

    /// <summary>このテストで確保した一時ファイルを片付けます。</summary>
    public void Dispose()
    {
        temporaryFiles.Dispose();
        GC.SuppressFinalize(this);
    }

    /// <summary>生成されたTableはPOCOをExcel上の順序で列挙します。</summary>
    [Fact]
    public void 生成されたTableはPOCOをExcel上の順序で列挙します()
    {
        using var book =
            GeneratedCodeInspection
                .AssemblyFrom(
                    GeneratedCodeInspection.GenerateSources(
                        BasicStructureExcelFilePath))
                .GeneratedInstance<Workbook>("BasicStructureBook");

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
        using var book =
            GeneratedCodeInspection
                .AssemblyFrom(
                    GeneratedCodeInspection.GenerateSources(
                        BasicStructureExcelFilePath))
                .GeneratedInstance<Workbook>("BasicStructureBook");

        dynamic bookAccessor = book;
        Table tested = bookAccessor.SalesDetail;

        tested.Rows.Should().NotBeEmpty();
    }

    [Theory]
    [InlineData("StartedAt", typeof(DateTime))]
    [InlineData("Amount", typeof(double))]
    public void 生成された行型は同じシリアル値でも日時列と数値列を区別します(
        string propertyName, Type expectedType)
    {
        var rowType =
            GeneratedCodeInspection.AssemblyFrom(GeneratedCodeInspection.GenerateSources(DateTimeExcelFilePath))
                .GeneratedType("SalesDetail");

        (rowType.GetProperty(propertyName)?.PropertyType).Should().Be(expectedType);
    }

    [Fact]
    public void 生成されたTableは日時列の値をDateTimeとして読み込みます()
    {
        using var book = GeneratedCodeInspection
            .AssemblyFrom(GeneratedCodeInspection.GenerateSources(DateTimeExcelFilePath))
            .GeneratedInstance<Workbook>("DateTimeTableBook");
        dynamic bookAccessor = book;
        IEnumerable<object> rows = bookAccessor.SalesDetail;

        PropertyValue(rows.First(), "StartedAt").Should().Be(new DateTime(2026, 11, 30, 9, 15, 20));
    }

    [Fact]
    public void 生成されたTableのReplaceで日時を書き込んで保存できます()
    {
        var filePath = temporaryFiles.Copy(DateTimeExcelFilePath);
        var assembly = GeneratedCodeInspection.AssemblyFrom(GeneratedCodeInspection.GenerateSources(DateTimeExcelFilePath));
        var startedAt = new DateTime(2026, 12, 1, 14, 30, 45);
        using (var book = assembly.GeneratedInstance<Workbook>("DateTimeTableBook", filePath))
        {
            dynamic bookAccessor = book;
            dynamic tableAccessor = bookAccessor.SalesDetail;
            IEnumerable<object> rows = tableAccessor;
            var firstRow = rows.First();
            RequiredProperty(firstRow.GetType(), "StartedAt").SetValue(firstRow, startedAt);
            var replacement = Array.CreateInstance(firstRow.GetType(), 1);
            replacement.SetValue(firstRow, 0);

            tableAccessor.Replace((dynamic)replacement);
            book.Save();
        }

        using var savedBook = Workbook.Open(filePath);
        (savedBook.Tables["sales_detail"].Rows.First()["StartedAt"].Value as object).Should().Be(startedAt);
    }

    /// <summary>生成されたTableは混在列の値を元の型のまま読み込みます。</summary>
    [Fact]
    public void 生成されたTableは混在列の値を元の型のまま読み込みます()
    {
        var excelFilePath = temporaryFiles.Copy(BasicStructureExcelFilePath);
        using (var book = Workbook.Open(excelFilePath))
        {
            book.Tables["sales_detail"].Rows.First()["Description"].Value = 1d;
            book.Save();
        }

        using var sourceBook = Workbook.Open(excelFilePath);
        var tested =
            GeneratedCodeInspection
                .AssemblyFrom(GeneratedCodeInspection.GenerateSources(excelFilePath))
                .GeneratedInstance<IEnumerable<object>>("SalesDetailTable", sourceBook.Tables["sales_detail"]);

        tested.Select(it => PropertyValue(it, "Description")).Should().Equal(1d, "b");
    }

    /// <summary>生成されたTableは改行を含む列名からも値を読み込みます。</summary>
    [Fact]
    public void 生成されたTableは改行を含む列名からも値を読み込みます()
    {
        const string excelFilePath = @"TestData\コード生成\改行列名.xlsx";
        using var sourceBook = Workbook.Open(excelFilePath, validate: true);
        var tested =
            GeneratedCodeInspection
                .AssemblyFrom(GeneratedCodeInspection.GenerateSources(excelFilePath))
                .GeneratedInstance<IEnumerable<object>>("SalesDetailTable", sourceBook.Tables["sales_detail"]);

        tested.Select(it => PropertyValue(it, "Customer_id")).Should().Equal(1, 2);
    }

    /// <summary>生成されたTable型からTableの構造情報を使用できます。</summary>
    [Fact]
    public void 生成されたTable型からTableの構造情報を使用できます()
    {
        using var book =
            GeneratedCodeInspection
                .AssemblyFrom(
                    GeneratedCodeInspection.GenerateSources(
                        BasicStructureExcelFilePath))
                .GeneratedInstance<Workbook>("BasicStructureBook");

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

        using (var generatedWorkbook =
            GeneratedCodeInspection
                       .AssemblyFrom(
                           GeneratedCodeInspection.GenerateSources(
                               BasicStructureExcelFilePath))
                       .GeneratedInstance<Workbook>("BasicStructureBook"))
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
        using var book =
            GeneratedCodeInspection
                .AssemblyFrom(
                    GeneratedCodeInspection.GenerateSources(
                        BasicStructureExcelFilePath))
                .GeneratedInstance<Workbook>("BasicStructureBook");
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
            GeneratedCodeInspection.AssemblyFrom(
                GeneratedCodeInspection.GenerateSources(BasicStructureExcelFilePath));
        var rowType = generatedAssembly.GeneratedType("SalesDetail");
        using var tested =
            generatedAssembly.GeneratedInstance<Workbook>(
                "BasicStructureBook",
                temporaryFiles.Copy(BasicStructureExcelFilePath));
        using var tableBook =
            generatedAssembly.GeneratedInstance<Workbook>(
                "BasicStructureBook",
                temporaryFiles.Copy(BasicStructureExcelFilePath));
        dynamic bookAccessor = tested;
        dynamic tableBookAccessor = tableBook;
        dynamic dataAccessor = bookAccessor.Read();
        dynamic replacement =
            CreateRows(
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

    /// <summary>生成されたBook型のReplaceは既定でテーブル欠落時にどの書き込み先も変更しません。</summary>
    [Fact]
    public void 生成されたBook型のReplaceは既定でテーブル欠落時にどの書き込み先も変更しません()
    {
        var generatedAssembly = GeneratedCodeInspection.AssemblyFrom(
            GeneratedCodeInspection.GenerateSources(BasicStructureExcelFilePath));
        var bookType = generatedAssembly.GeneratedType("BasicStructureBook");
        using var tested = bookType.InvokeStaticMethod<Workbook>(
            "Open", temporaryFiles.Copy(BasicStructureExcelFilePath));
        IEnumerable<ReadTableComparison> rows = [new() { CustomerId = 1, Amount = 99.5, Description = "更新" }];

        var replace = () => tested.Replace(new { SalesDetail = rows, 存在しないテーブル = rows });

        replace.Should().Throw<Exception>();
        tested.Tables["sales_detail"].Rows.Select(it => it["Amount"].Value).Should().Equal(10.5d, 20.5d);
    }

    /// <summary>生成されたBook型のReplaceは既定で列欠落時にどの書き込み先も変更しません。</summary>
    [Fact]
    public void 生成されたBook型のReplaceは既定で列欠落時にどの書き込み先も変更しません()
    {
        var generatedAssembly = GeneratedCodeInspection.AssemblyFrom(
            GeneratedCodeInspection.GenerateSources(BasicStructureExcelFilePath));
        var bookType = generatedAssembly.GeneratedType("BasicStructureBook");
        using var tested = bookType.InvokeStaticMethod<Workbook>(
            "Open", temporaryFiles.Copy(BasicStructureExcelFilePath));
        IEnumerable<ReadTableComparison> salesRows = [new() { CustomerId = 1, Amount = 99.5, Description = "更新" }];
        IEnumerable<MissingColumnRow> productRows = [new() { 存在しない列 = 5 }];

        var replace = () => tested.Replace(new { SalesDetail = salesRows, ProductList = productRows });

        var mappingFailure = replace.Should().ThrowExactly<TargetInvocationException>().Which
            .InnerException.Should().BeOfType<TableMappingException>().Which;
        mappingFailure.TableName.Should().Be("ProductList");
        mappingFailure.ColumnName.Should().Be("存在しない列");
        tested.Tables["sales_detail"].Rows.Select(it => it["Amount"].Value).Should().Equal(10.5d, 20.5d);
    }

    /// <summary>生成されたBook型のReplaceは既定で定義名欠落時にどの書き込み先も変更しません。</summary>
    [Fact]
    public void 生成されたBook型のReplaceは既定で定義名欠落時にどの書き込み先も変更しません()
    {
        var generatedAssembly = GeneratedCodeInspection.AssemblyFrom(
            GeneratedCodeInspection.GenerateSources(BasicStructureExcelFilePath));
        var bookType = generatedAssembly.GeneratedType("BasicStructureBook");
        using var tested = bookType.InvokeStaticMethod<Workbook>(
            "Open", temporaryFiles.Copy(BasicStructureExcelFilePath));
        IEnumerable<ReadTableComparison> rows = [new() { CustomerId = 1, Amount = 99.5, Description = "更新" }];

        var replace = () => tested.Replace(new { SalesDetail = rows, 存在しない定義名 = "新しい値" });

        replace.Should().Throw<Exception>();
        tested.Tables["sales_detail"].Rows.Select(it => it["Amount"].Value).Should().Equal(10.5d, 20.5d);
    }

    /// <summary>生成されたBook型のReplaceはOpenで欠落を許すと存在しないテーブルを飛ばします。</summary>
    [Fact]
    public void 生成されたBook型のReplaceはOpenで欠落を許すと存在しないテーブルを飛ばします()
    {
        var filePath = temporaryFiles.Copy(BasicStructureExcelFilePath);
        RenameProductListTable(filePath, "OtherProducts");
        var generatedAssembly = GeneratedCodeInspection.AssemblyFrom(
            GeneratedCodeInspection.GenerateSources(BasicStructureExcelFilePath));
        var bookType = generatedAssembly.GeneratedType("BasicStructureBook");
        const bool allowMissingTargets = true;
        using var tested = bookType.InvokeStaticMethod<Workbook>("Open", filePath, allowMissingTargets);

        dynamic data = CreateBookDataWithSalesDetail(generatedAssembly, (1, 99.5, "更新"));
        data.ProductList = (dynamic)CreateProductRows(generatedAssembly.GeneratedType("ProductList"), (1, "product-a"));

        dynamic bookAccessor = tested;
        bookAccessor.Replace(data);

        tested.Tables["sales_detail"].Rows.Select(it => it["Amount"].Value).Should().Equal(99.5d, 20.5d);
    }

    /// <summary>生成されたBook型のReplaceはOpenで欠落を許すと存在する列に書き込みます。</summary>
    [Fact]
    public void 生成されたBook型のReplaceはOpenで欠落を許すと存在する列に書き込みます()
    {
        var generatedAssembly = GeneratedCodeInspection.AssemblyFrom(
            GeneratedCodeInspection.GenerateSources(BasicStructureExcelFilePath));
        var bookType = generatedAssembly.GeneratedType("BasicStructureBook");
        var filePath = temporaryFiles.Copy(@"TestData\コード生成\列不足.xlsx");
        const bool allowMissingTargets = true;
        using var tested = bookType.InvokeStaticMethod<Workbook>("Open", filePath, allowMissingTargets);

        dynamic data = CreateBookDataWithSalesDetail(generatedAssembly, (1, 99.5, "更新"));
        dynamic bookAccessor = tested;
        bookAccessor.Replace(data);

        tested.Tables["sales_detail"].Rows.Select(it => it["Amount"].Value).Should().Equal(99.5d, 20.5d);
    }

    /// <summary>生成されたTableのReplaceは手書きPOCOのReplaceと同じセル値を保存します。</summary>
    [Fact]
    public void 生成されたTableのReplaceは手書きPOCOのReplaceと同じセル値を保存します()
    {
        var filePath = temporaryFiles.Copy(BasicStructureExcelFilePath);
        var generatedAssembly =
            GeneratedCodeInspection.AssemblyFrom(
                GeneratedCodeInspection.GenerateSources(BasicStructureExcelFilePath));
        var rowType = generatedAssembly.GeneratedType("SalesDetail");
        ReadTableComparison[] replacement =
            [
                new()
                {
                    CustomerId = 10,
                    Amount = 1.5,
                    Description = "first"
                },
                new()
                {
                    CustomerId = 20,
                    Amount = 2.5,
                    Description = "second"
                }
            ];

        using (var tested =
            generatedAssembly.GeneratedInstance<Workbook>(
                       "BasicStructureBook",
                       filePath))
        {
            dynamic bookAccessor = tested;
            dynamic generatedRows =
                CreateRows(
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
        data.SalesDetail = (dynamic)CreateRows(generatedAssembly.GeneratedType("SalesDetail"), salesDetail);
        return data;
    }

    /// <summary>指定した商品を、生成された商品行型の配列にします。</summary>
    static Array CreateProductRows(Type rowType, (int Id, string Name) product)
    {
        dynamic row = Activator.CreateInstance(rowType) ?? throw new InvalidOperationException(rowType.Name);
        row.Id = product.Id;
        row.Name = product.Name;
        var rows = Array.CreateInstance(rowType, 1);
        rows.SetValue((object)row, 0);
        return rows;
    }

    /// <summary>ブックのテーブル名を変更し、生成時と実行時で名前が異なる状態を用意します。</summary>
    static void RenameProductListTable(string filePath, string name)
    {
        using var document = DocumentFormat.OpenXml.Packaging.SpreadsheetDocument.Open(filePath, true);
        var table = (
            from sheet in document.WorkbookPart!.WorksheetParts
            from part in sheet.TableDefinitionParts
            let candidate = part.Table
            where candidate?.Name?.Value == "ProductList"
            select candidate
        ).Single() ?? throw new InvalidDataException();
        table.Name = name;
        table.DisplayName = name;
    }

    /// <summary>明細を入力順に生成行型の配列へ変換します。</summary>
    static Array CreateRows(
        Type rowType,
        params (int CustomerId, double Amount, string Description)[] sourceRows)
    {
        var rows = Array.CreateInstance(rowType, sourceRows.Length);

        for (var index = 0; index < sourceRows.Length; index++)
        {
            rows.SetValue(CreateRow(rowType, sourceRows[index]), index);
        }

        return rows;
    }

    /// <summary>顧客ID、金額、説明を設定した生成行を作ります。</summary>
    static object CreateRow(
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

    /// <summary>Excelに存在しない列を指定する行型です。</summary>
    sealed class MissingColumnRow
    {
        /// <summary>列が見つからないときの振る舞いを検証するための項目です。</summary>
        public int 存在しない列 { get; set; }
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
}
