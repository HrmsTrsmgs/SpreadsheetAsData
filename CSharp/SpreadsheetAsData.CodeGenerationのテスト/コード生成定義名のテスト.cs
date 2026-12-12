using System.Reflection;
using System.Runtime.CompilerServices;
using AwesomeAssertions;
using Marimo.SpreadsheetAsData;
using Marimo.SpreadsheetAsData.CodeGeneration.Test.テスト補助;
using Xunit;

namespace Marimo.SpreadsheetAsData.CodeGeneration.Test;

public sealed partial class WorkbookWrapperGeneratorのテスト
{
    /// <summary>「定義名」ブックを生成器の入力として使うためのパスです。</summary>
    const string SameNameInDifferentScopesExcelFilePath = @"TestData\コード生成\定義名.xlsx";

    /// <summary>Dataの定義名はブックスコープの後に全シートの単一セルと範囲の順で生成します。</summary>
    [Fact]
    public void Dataの定義名はブックスコープの後に全シートの単一セルと範囲の順で生成します()
    {
        const string filePath = @"TestData\コード生成\複数シートのローカル定義名\定義名.xlsx";

        GeneratedCodeInspection.SyntaxFrom(GeneratedCodeInspection.GenerateSources(filePath))
            .GeneratedType("定義名Data")
            .PropertyNames.Should().Equal(
                "MainCell", "Total", "MainRange",
                "SheetTotal", "LocalCell", "ProductCell", "LocalRange",
                "SalesDetail", "ProductList");
    }

    /// <summary>ブック内のセル範囲を表さない定義名を含む場合は、ソースを生成できません。</summary>
    /// <param name="fileName">セル範囲を表さない定義名を含む入力ファイル。</param>
    [Theory]
    [InlineData("数値定数.xlsx")]
    [InlineData("数式.xlsx")]
    [InlineData("外部セル参照の形式不正.xlsx")]
    public void ブック内のセル範囲を表さない定義名があればソース生成は例外を返します(string fileName)
    {
        var filePath = Path.Combine(@"TestData\コード生成\セル範囲を表さない定義名", fileName);

        var action = () => GeneratedCodeInspection.GenerateSources(filePath);

        action.Should().ThrowExactly<NotSupportedException>();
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
            GeneratedCodeInspection.CompileAssembly(DefinedNamesExcelFilePath)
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
        string filePath;

        using (var tested = ArrangeEditableGeneratedBookWithDefinedNames(out filePath))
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
        using var book = ArrangeGeneratedBookWithDefinedNames();
        dynamic bookAccessor = book;

        object? tested = bookAccessor.MainCell;

        tested.Should().Be("main");
    }

    /// <summary>生成されたBook型の複数セル定義名プロパティから値を直接読み取れます。</summary>
    [Fact]
    public void 生成されたBook型の複数セル定義名プロパティから値を直接読み取れます()
    {
        using var book = ArrangeGeneratedBookWithDefinedNames();
        dynamic bookAccessor = book;

        IEnumerable<IEnumerable<object?>> tested = bookAccessor.MainRange;
        var rows =
            tested
                .Select(it => it.ToArray())
                .ToArray();

        rows.Should().HaveCount(2);
        rows.First().Should().Equal("main", "range");
        rows.Last().Should().Equal(100d, 200d);
    }

    /// <summary>生成されたBook型の複数セル定義名プロパティへ値を直接書き込めます。</summary>
    [Fact]
    public void 生成されたBook型の複数セル定義名プロパティへ値を直接書き込めます()
    {
        string filePath;
        IEnumerable<IEnumerable<object?>> replacement =
            [
                ["changed", "values"],
                [300, 400]
            ];

        using (var tested = ArrangeEditableGeneratedBookWithDefinedNames(out filePath))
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
        rows.First().Should().Equal("changed", "values");
        rows.Last().Should().Equal(300d, 400d);
    }

    /// <summary>生成されたSheet型の単一セル定義名プロパティへ値を直接書き込めます。</summary>
    [Fact]
    public void 生成されたSheet型の単一セル定義名プロパティへ値を直接書き込めます()
    {
        string filePath;

        using (var tested = ArrangeEditableGeneratedBookWithDefinedNames(out filePath))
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
        using var book = ArrangeGeneratedBookWithDefinedNames();
        dynamic bookAccessor = book;

        object? tested = bookAccessor.SalesData.LocalCell;

        tested.Should().Be(1d);
    }

    /// <summary>生成されたSheet型の複数セル定義名プロパティから値を直接読み取れます。</summary>
    [Fact]
    public void 生成されたSheet型の複数セル定義名プロパティから値を直接読み取れます()
    {
        using var book = ArrangeGeneratedBookWithDefinedNames();
        dynamic bookAccessor = book;

        IEnumerable<IEnumerable<object?>> tested = bookAccessor.SalesData.LocalRange;
        var rows =
            tested
                .Select(it => it.ToArray())
                .ToArray();

        rows.Should().HaveCount(2);
        rows.First().Should().Equal(1d, 10.5d);
        rows.Last().Should().Equal(2d, 20.5d);
    }

    /// <summary>生成されたSheet型の複数セル定義名プロパティへ値を直接書き込めます。</summary>
    [Fact]
    public void 生成されたSheet型の複数セル定義名プロパティへ値を直接書き込めます()
    {
        string filePath;
        IEnumerable<IEnumerable<object?>> replacement =
            [
                [3, 30.5],
                [4, 40.5]
            ];

        using (var tested = ArrangeEditableGeneratedBookWithDefinedNames(out filePath))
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
        rows.First().Should().Equal(3d, 30.5d);
        rows.Last().Should().Equal(4d, 40.5d);
    }

    /// <summary>ブックとシートの定義名が使える生成Bookを開きます。呼び出し元で閉じます。</summary>
    /// <param name="sourceFilePath">定義名を持つ生成元のブック。</param>
    /// <param name="workbookFilePath">生成Bookで開くブック。省略時は生成元を使います。</param>
    /// <returns>既定の定義名を持つ生成Book。</returns>
    static Workbook ArrangeGeneratedBookWithDefinedNames(
        string sourceFilePath = DefinedNamesExcelFilePath,
        string? workbookFilePath = null) =>
        GeneratedCodeInspection.CompileAssembly(sourceFilePath)
            .GeneratedInstance<Workbook>("定義名Book", workbookFilePath ?? sourceFilePath);

    /// <summary>生成元を残したまま保存を確認できるよう、生成Bookで一時コピーを開きます。</summary>
    /// <param name="filePath">保存結果を確認する一時コピーのパス。</param>
    /// <param name="sourceFilePath">定義名を持つ生成元のブック。</param>
    /// <returns>一時コピーを開いた生成Book。呼び出し元で閉じます。</returns>
    Workbook ArrangeEditableGeneratedBookWithDefinedNames(
        out string filePath,
        string sourceFilePath = DefinedNamesExcelFilePath)
    {
        filePath = temporaryFiles.Copy(sourceFilePath);
        return ArrangeGeneratedBookWithDefinedNames(sourceFilePath, filePath);
    }
}
