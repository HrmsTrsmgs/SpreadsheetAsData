using System.Reflection;
using System.Runtime.CompilerServices;
using AwesomeAssertions;
using DocumentFormat.OpenXml.Packaging;
using Marimo.SpreadsheetAsData;
using Marimo.SpreadsheetAsData.CodeGeneration.Test.テスト補助;
using Xunit;
using Spreadsheet = DocumentFormat.OpenXml.Spreadsheet;

namespace Marimo.SpreadsheetAsData.CodeGeneration.Test;

/// <summary>ブックとシートそれぞれの定義名が、生成型の値プロパティとブックデータにどう現れるかを検証します。</summary>
public sealed class コード生成定義名のテスト : IDisposable
{
    /// <summary>生成メンバー名が衝突しない定義名のブックです。</summary>
    const string DefinedNamesExcelFilePath = @"TestData\コード生成\衝突なし\定義名.xlsx";
    /// <summary>「定義名」ブックを生成器の入力として使うためのパスです。</summary>
    const string SameNameInDifferentScopesExcelFilePath = @"TestData\コード生成\定義名.xlsx";

    /// <summary>元のテストデータを変更せず、書き込みや保存を確認するための作業ファイルを管理します。</summary>
    readonly TemporaryExcelFiles temporaryFiles = new();

    /// <summary>このテストで確保した一時ファイルを片付けます。</summary>
    public void Dispose()
    {
        temporaryFiles.Dispose();
        GC.SuppressFinalize(this);
    }

    /// <summary>Dataの定義名はブックスコープの後に全シートの単一セルと範囲の順で生成します。</summary>
    [Fact]
    public void Dataの定義名はブックスコープの後に全シートの単一セルと範囲の順で生成します()
    {
        var filePath = temporaryFiles.Copy(DefinedNamesExcelFilePath);
        using (var document = SpreadsheetDocument.Open(filePath, true))
        {
            var definedNames =
                document.WorkbookPart?.Workbook?.DefinedNames
                    ?? throw new InvalidOperationException("テストブックに定義名がありません。");
            definedNames.AppendChild(new Spreadsheet.DefinedName
            {
                Name = "product_cell",
                LocalSheetId = 1U,
                Text = "product_master!$A$2"
            });
        }

        GeneratedCodeInspection.SyntaxFrom(GeneratedCodeInspection.GenerateSources(filePath))
            .GeneratedType($"{Path.GetFileNameWithoutExtension(filePath).ToCSharpIdentifier()}Data")
            .PropertyNames.Should().Equal(
                "MainCell", "Total", "MainRange",
                "SheetTotal", "LocalCell", "ProductCell", "LocalRange",
                "SalesDetail", "ProductList");
    }

    /// <summary>定義名に対応する生成プロパティの型と、セル値のdynamic指定を確認します。</summary>
    /// <param name="typeName">定義名を公開する生成型の名前。</param>
    /// <param name="propertyName">定義名に対応するプロパティの名前。</param>
    /// <param name="propertyType">リフレクションで取得するプロパティの型。</param>
    /// <param name="dynamicFlags">型の各位置でdynamicを使うかを示すフラグ。</param>
    [Theory]
    [InlineData("定義名Book", "MainCell", typeof(object), new[] { true })]
    [InlineData("定義名Book", "MainRange", typeof(IEnumerable<IEnumerable<object>>), new[] { false, false, true })]
    [InlineData("SalesDataSheet", "LocalCell", typeof(object), new[] { true })]
    [InlineData("SalesDataSheet", "LocalRange", typeof(IEnumerable<IEnumerable<object>>), new[] { false, false, true })]
    public void 生成されたBookとSheetの定義名の値はdynamicとして利用できます(
        string typeName,
        string propertyName,
        Type propertyType,
        bool[] dynamicFlags)
    {
        var tested =
            GeneratedCodeInspection.AssemblyFrom(
                    GeneratedCodeInspection.GenerateSources(DefinedNamesExcelFilePath))
                .GeneratedType(typeName)
                .GetProperty(propertyName);

        tested.Should().NotBeNull();
        tested.PropertyType.Should().Be(propertyType);

        var dynamicAttribute = tested.GetCustomAttribute<DynamicAttribute>();
        dynamicAttribute.Should().NotBeNull();
        dynamicAttribute.TransformFlags.Should().Equal(dynamicFlags);
    }

    /// <summary>ブックスコープとシートローカルで同じ定義名を区別して生成します。</summary>
    [Fact]
    public void ブックスコープとシートローカルで同じ定義名を区別して生成します()
    {
        var generatedSources =
            GeneratedCodeInspection.GenerateSources(
                SameNameInDifferentScopesExcelFilePath);

        generatedSources.TypeDeclaration("定義名Book")
            .PropertyNames.Should().ContainSingle(it => it == "Total");
        generatedSources.TypeDeclaration("SalesDataSheet")
            .PropertyNames.Should().ContainSingle(it => it == "Total");
    }

    /// <summary>生成されたBook型の単一セル定義名プロパティへ値を直接書き込めます。</summary>
    [Fact]
    public void 生成されたBook型の単一セル定義名プロパティへ値を直接書き込めます()
    {
        var filePath = temporaryFiles.Copy(DefinedNamesExcelFilePath);

        using (var tested =
            GeneratedCodeInspection
                       .AssemblyFrom(
                           GeneratedCodeInspection.GenerateSources(
                               DefinedNamesExcelFilePath))
                       .GeneratedInstance<Workbook>(
                           "定義名Book",
                           filePath))
        {
            dynamic bookAccessor = tested;

            bookAccessor.MainCell = "generated";
            tested.Save();
        }

        using var savedBook = Workbook.Open(filePath);

        (savedBook.Cell["main_cell"].Value as object)
            .Should().Be("generated");
    }

    /// <summary>生成されたBook型の単一セル定義名プロパティから値を直接読み取れます。</summary>
    [Fact]
    public void 生成されたBook型の単一セル定義名プロパティから値を直接読み取れます()
    {
        using var book =
            GeneratedCodeInspection
                .AssemblyFrom(
                    GeneratedCodeInspection.GenerateSources(
                        DefinedNamesExcelFilePath))
                .GeneratedInstance<Workbook>(
                    "定義名Book",
                    DefinedNamesExcelFilePath);
        dynamic bookAccessor = book;

        object? tested = bookAccessor.MainCell;

        tested.Should().Be("main");
    }

    /// <summary>生成されたBook型の複数セル定義名プロパティから値を直接読み取れます。</summary>
    [Fact]
    public void 生成されたBook型の複数セル定義名プロパティから値を直接読み取れます()
    {
        using var book =
            GeneratedCodeInspection
                .AssemblyFrom(
                    GeneratedCodeInspection.GenerateSources(
                        DefinedNamesExcelFilePath))
                .GeneratedInstance<Workbook>(
                    "定義名Book",
                    DefinedNamesExcelFilePath);
        dynamic bookAccessor = book;

        IEnumerable<IEnumerable<object?>> tested = bookAccessor.MainRange;
        var rows =
            tested
                .Select(it => it.ToArray())
                .ToArray();

        rows.Should().HaveCount(2);
        rows[0].Should().Equal("main", "range");
        rows[1].Should().Equal(100d, 200d);
    }

    /// <summary>生成されたBook型の複数セル定義名プロパティへ値を直接書き込めます。</summary>
    [Fact]
    public void 生成されたBook型の複数セル定義名プロパティへ値を直接書き込めます()
    {
        var filePath = temporaryFiles.Copy(DefinedNamesExcelFilePath);
        IEnumerable<IEnumerable<object?>> replacement =
            [
                ["changed", "values"],
                [300, 400]
            ];

        using (var tested =
            GeneratedCodeInspection
                       .AssemblyFrom(
                           GeneratedCodeInspection.GenerateSources(
                               DefinedNamesExcelFilePath))
                       .GeneratedInstance<Workbook>(
                           "定義名Book",
                           filePath))
        {
            dynamic bookAccessor = tested;

            bookAccessor.MainRange = replacement;
            tested.Save();
        }

        using var savedBook = Workbook.Open(filePath);
        var rows =
            savedBook.Range["main_range"].Values
                .Select(it => it.ToArray())
                .ToArray();

        rows.Should().HaveCount(2);
        rows[0].Should().Equal("changed", "values");
        rows[1].Should().Equal(300d, 400d);
    }

    /// <summary>生成されたSheet型の単一セル定義名プロパティへ値を直接書き込めます。</summary>
    [Fact]
    public void 生成されたSheet型の単一セル定義名プロパティへ値を直接書き込めます()
    {
        var filePath = temporaryFiles.Copy(DefinedNamesExcelFilePath);

        using (var tested =
            GeneratedCodeInspection
                       .AssemblyFrom(
                           GeneratedCodeInspection.GenerateSources(
                               DefinedNamesExcelFilePath))
                       .GeneratedInstance<Workbook>(
                           "定義名Book",
                           filePath))
        {
            dynamic bookAccessor = tested;

            bookAccessor.SalesData.LocalCell = "generated";
            tested.Save();
        }

        using var savedBook = Workbook.Open(filePath);

        (savedBook.Sheets["sales_data"].Cell["local_cell"].Value as object)
            .Should().Be("generated");
    }

    /// <summary>生成されたSheet型の単一セル定義名プロパティから値を直接読み取れます。</summary>
    [Fact]
    public void 生成されたSheet型の単一セル定義名プロパティから値を直接読み取れます()
    {
        using var book =
            GeneratedCodeInspection
                .AssemblyFrom(
                    GeneratedCodeInspection.GenerateSources(
                        DefinedNamesExcelFilePath))
                .GeneratedInstance<Workbook>(
                    "定義名Book",
                    DefinedNamesExcelFilePath);
        dynamic bookAccessor = book;

        object? tested = bookAccessor.SalesData.LocalCell;

        tested.Should().Be(1d);
    }

    /// <summary>生成されたSheet型の複数セル定義名プロパティから値を直接読み取れます。</summary>
    [Fact]
    public void 生成されたSheet型の複数セル定義名プロパティから値を直接読み取れます()
    {
        using var book =
            GeneratedCodeInspection
                .AssemblyFrom(
                    GeneratedCodeInspection.GenerateSources(
                        DefinedNamesExcelFilePath))
                .GeneratedInstance<Workbook>(
                    "定義名Book",
                    DefinedNamesExcelFilePath);
        dynamic bookAccessor = book;

        IEnumerable<IEnumerable<object?>> tested = bookAccessor.SalesData.LocalRange;
        var rows =
            tested
                .Select(it => it.ToArray())
                .ToArray();

        rows.Should().HaveCount(2);
        rows[0].Should().Equal(1d, 10.5d);
        rows[1].Should().Equal(2d, 20.5d);
    }

    /// <summary>生成されたSheet型の複数セル定義名プロパティへ値を直接書き込めます。</summary>
    [Fact]
    public void 生成されたSheet型の複数セル定義名プロパティへ値を直接書き込めます()
    {
        var filePath = temporaryFiles.Copy(DefinedNamesExcelFilePath);
        IEnumerable<IEnumerable<object?>> replacement =
            [
                [3, 30.5],
                [4, 40.5]
            ];

        using (var tested =
            GeneratedCodeInspection
                       .AssemblyFrom(
                           GeneratedCodeInspection.GenerateSources(
                               DefinedNamesExcelFilePath))
                       .GeneratedInstance<Workbook>(
                           "定義名Book",
                           filePath))
        {
            dynamic bookAccessor = tested;

            bookAccessor.SalesData.LocalRange = replacement;
            tested.Save();
        }

        using var savedBook = Workbook.Open(filePath);
        var rows =
            savedBook.Sheets["sales_data"].Range["local_range"].Values
                .Select(it => it.ToArray())
                .ToArray();

        rows.Should().HaveCount(2);
        rows[0].Should().Equal(3d, 30.5d);
        rows[1].Should().Equal(4d, 40.5d);
    }
}
