using System.Reflection;
using FluentAssertions;
using Marimo.SpreadsheetAsData;
using Marimo.SpreadsheetAsData.CodeGeneration.Test.テスト補助;
using Xunit;

namespace Marimo.SpreadsheetAsData.CodeGeneration.Test;

public sealed class コード生成型付きTableのテスト : IDisposable
{
    const string BasicStructureExcelFilePath = @"TestData\コード生成\BasicStructure.xlsx";

    readonly TemporaryExcelFiles temporaryFiles = new();

    public void Dispose()
    {
        temporaryFiles.Dispose();
        GC.SuppressFinalize(this);
    }

    [Fact]
    public void 生成されたTableはPOCOをExcel上の順序で列挙します()
    {
        using var book = GeneratedCodeInspection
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

    [Fact]
    public void 生成されたTableをTableとして扱うと非型付き行を利用できます()
    {
        using var book = GeneratedCodeInspection
            .AssemblyFrom(
                GeneratedCodeInspection.GenerateSources(
                    BasicStructureExcelFilePath))
            .GeneratedInstance<Workbook>("BasicStructureBook");

        dynamic bookAccessor = book;
        Table tested = bookAccessor.SalesDetail;

        tested.Rows.Should().NotBeEmpty();
    }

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
        var tested = GeneratedCodeInspection
            .AssemblyFrom(GeneratedCodeInspection.GenerateSources(excelFilePath))
            .GeneratedInstance<IEnumerable<object>>("SalesDetailTable", sourceBook.Tables["sales_detail"]);

        tested.Select(it => PropertyValue(it, "Description")).Should().Equal(1d, "b");
    }

    [Fact]
    public void 生成されたTableは改行を含む列名からも値を読み込みます()
    {
        const string excelFilePath = @"TestData\コード生成\改行列名.xlsx";
        using var sourceBook = Workbook.Open(excelFilePath, validate: true);
        var tested = GeneratedCodeInspection
            .AssemblyFrom(GeneratedCodeInspection.GenerateSources(excelFilePath))
            .GeneratedInstance<IEnumerable<object>>("SalesDetailTable", sourceBook.Tables["sales_detail"]);

        tested.Select(it => PropertyValue(it, "Customer_id")).Should().Equal(1, 2);
    }

    [Fact]
    public void 生成されたTable型からTableの構造情報を使用できます()
    {
        using var book = GeneratedCodeInspection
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

    [Fact]
    public void 生成されたTableはReadTableで取得した型付きTableと同じ行データを返します()
    {
        (object? CustomerId, object? Amount, object? Description)[] generatedRows;

        using (var generatedWorkbook = GeneratedCodeInspection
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

    [Fact]
    public void 生成されたBookのReadは生成されたTableと同じ行データを返します()
    {
        using var book = GeneratedCodeInspection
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

    [Fact]
    public void 生成されたBookのReplaceは生成されたTableのReplaceと同じセル値を書き込みます()
    {
        var generatedAssembly = GeneratedCodeInspection.AssemblyFrom(
            GeneratedCodeInspection.GenerateSources(BasicStructureExcelFilePath));
        var rowType = generatedAssembly.GeneratedType("SalesDetail");
        using var tested = generatedAssembly.GeneratedInstance<Workbook>(
            "BasicStructureBook",
            temporaryFiles.Copy(BasicStructureExcelFilePath));
        using var tableBook = generatedAssembly.GeneratedInstance<Workbook>(
            "BasicStructureBook",
            temporaryFiles.Copy(BasicStructureExcelFilePath));
        dynamic bookAccessor = tested;
        dynamic tableBookAccessor = tableBook;
        dynamic dataAccessor = bookAccessor.Read();
        dynamic replacement = CreateRows(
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

    [Fact(Skip = "Replace欠落診断旧案 01: Openの照合省略とReplaceの欠落許容が独立する旧案。現行仕様に沿った確認項目を決めるまで保留。")]
    public void 生成されたBook型はOpenの照合を省いても既定のReplaceでは欠落を拒否します()
    {
        var generatedAssembly = GeneratedCodeInspection.AssemblyFrom(
            GeneratedCodeInspection.GenerateSources(BasicStructureExcelFilePath));
        var bookType = generatedAssembly.GeneratedType("BasicStructureBook");
        var filePath = temporaryFiles.Copy(@"TestData\コード生成\列不足.xlsx");
        const bool allowMissingTargets = true;
        using var tested = bookType.InvokeStaticMethod<Workbook>("Open", filePath, allowMissingTargets);
        var data = CreateBookDataWithSalesDetail(generatedAssembly, (1, 99.5, "更新"));
        var replaceMethod = bookType.GetMethod(nameof(Workbook.Replace), [data.GetType()])
            ?? throw new MissingMethodException(bookType.Name, nameof(Workbook.Replace));

        var replace = () => replaceMethod.Invoke(tested, [data]);

        replace.Should().Throw<TargetInvocationException>();
        (tested.Tables["sales_detail"].Rows.First()["Amount"].Value as object).Should().Be(10.5d);
    }

    [Fact]
    public void 生成されたTableのReplaceは手書きPOCOのReplaceと同じセル値を保存します()
    {
        var filePath = temporaryFiles.Copy(BasicStructureExcelFilePath);
        var generatedAssembly = GeneratedCodeInspection.AssemblyFrom(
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

        using (var tested = generatedAssembly.GeneratedInstance<Workbook>(
                   "BasicStructureBook",
                   filePath))
        {
            dynamic bookAccessor = tested;
            dynamic generatedRows = CreateRows(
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

    static (object? CustomerId, object? Amount, object? Description) ReadGeneratedRow(object row) =>
        (
            PropertyValue(row, "CustomerId"),
            PropertyValue(row, "Amount"),
            PropertyValue(row, "Description")
        );

    static object? PropertyValue(object source, string propertyName) =>
        source.GetType()
            .GetProperty(propertyName)
            ?.GetValue(source);

    static (object? CustomerId, object? Amount, object? Description) ReadHandWrittenRow(ReadTableComparison row) =>
        (
            row.CustomerId,
            row.Amount,
            row.Description
        );

    static object CreateBookDataWithSalesDetail(
        Assembly generatedAssembly,
        (int CustomerId, double Amount, string Description) salesDetail)
    {
        dynamic data = generatedAssembly.GeneratedInstance<object>("BasicStructureData");
        data.SalesDetail = (dynamic)CreateRows(generatedAssembly.GeneratedType("SalesDetail"), salesDetail);
        return data;
    }

    static Array CreateProductRows(Type rowType, (int Id, string Name) product)
    {
        dynamic row = Activator.CreateInstance(rowType) ?? throw new InvalidOperationException(rowType.Name);
        row.Id = product.Id;
        row.Name = product.Name;
        var rows = Array.CreateInstance(rowType, 1);
        rows.SetValue((object)row, 0);
        return rows;
    }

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

    static object CreateRow(
        Type rowType,
        (int CustomerId, double Amount, string Description) source)
    {
        var row = Activator.CreateInstance(rowType)
            ?? throw new InvalidOperationException(rowType.Name);

        rowType.GetProperty("CustomerId")?.SetValue(row, source.CustomerId);
        rowType.GetProperty("Amount")?.SetValue(row, source.Amount);
        rowType.GetProperty("Description")?.SetValue(row, source.Description);

        return row;
    }

    sealed class MissingColumnRow
    {
        public int 存在しない列 { get; set; }
    }

    sealed class ReadTableComparison
    {
        [SpreadsheetName("customer_id")]
        public int CustomerId { get; set; }

        public double Amount { get; set; }

        public string Description { get; set; } = "";
    }
}
