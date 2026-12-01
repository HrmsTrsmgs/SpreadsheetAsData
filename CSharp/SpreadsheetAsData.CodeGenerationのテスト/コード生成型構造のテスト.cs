using AwesomeAssertions;
using Marimo.SpreadsheetAsData.CodeGeneration.Test.テスト補助;
using Xunit;

namespace Marimo.SpreadsheetAsData.CodeGeneration.Test;

/// <summary>生成された型の名前、所属、継承関係と、利用側からコンパイルできることを検証します。</summary>
public sealed class コード生成型構造のテスト
{
    /// <summary>「BasicStructure」ブックを生成器の入力として使うためのパスです。</summary>
    const string BasicStructureExcelFilePath = @"TestData\コード生成\BasicStructure.xlsx";
    /// <summary>「統合」ブックを生成器の入力として使うためのパスです。</summary>
    const string IntegratedExcelFilePath = @"TestData\コード生成\統合.xlsx";
    /// <summary>生成メンバー名が衝突しない定義名のブックです。</summary>
    const string DefinedNamesExcelFilePath = @"TestData\コード生成\衝突なし\定義名.xlsx";

    /// <summary>エスケープ表記や書式文字を含む行データ型が既存の参照先と同名でもコンパイルできます。</summary>
    /// <param name="generatedName">このケースで検証する生成後のC#名。</param>
    /// <param name="identifier">エスケープや書式文字を除いた識別子名。</param>
    [Theory]
    [InlineData("@Workbook", "Workbook")]
    [InlineData("Sys\u200Ctem", "System")]
    public void エスケープ表記や書式文字を含む行データ型が既存の参照先と同名でもコンパイルできます(
        string generatedName,
        string identifier)
    {
        GeneratedCodeInspection
            .AssemblyFrom(
                GeneratedCodeInspection.GenerateSources(
                    BasicStructureExcelFilePath,
                    options => options.NameMappings = new() { ["sales_detail"] = generatedName }))
            .DefinedTypes.Select(it => it.Name)
            .Should().Contain(identifier);
    }

    /// <summary>属性クラスと同名の行データ型もコンパイルできます。</summary>
    [Fact]
    public void 属性クラスと同名の行データ型もコンパイルできます()
    {
        GeneratedCodeInspection
            .AssemblyFrom(
                GeneratedCodeInspection.GenerateSources(
                    BasicStructureExcelFilePath,
                    options => options.NameMappings = new() { ["sales_detail"] = "SpreadsheetNameAttribute" }))
            .DefinedTypes.Select(it => it.Name)
            .Should().Contain("SpreadsheetNameAttribute");
    }

    /// <summary>定義名の属性も属性クラスと同名の行データ型があってもコンパイルできます。</summary>
    [Fact]
    public void 定義名の属性も属性クラスと同名の行データ型があってもコンパイルできます()
    {
        GeneratedCodeInspection
            .AssemblyFrom(
                GeneratedCodeInspection.GenerateSources(
                    DefinedNamesExcelFilePath,
                    options => options.NameMappings =
                        new()
                        {
                            ["sales_detail"] = "SpreadsheetNameAttribute",
                            ["book.main_cell"] = "Title"
                        }))
            .DefinedTypes.Select(it => it.Name)
            .Should().Contain("SpreadsheetNameAttribute");
    }

    /// <summary>既存の型や名前空間と同名の行データ型もコンパイルできます。</summary>
    /// <param name="generatedName">このケースで検証する生成後のC#名。</param>
    [Theory]
    [InlineData("Workbook")]
    [InlineData("Worksheet")]
    [InlineData("Table")]
    [InlineData("System")]
    [InlineData("Stream")]
    [InlineData("Path")]
    [InlineData("AppContext")]
    [InlineData("InvalidDataException")]
    public void 既存の型や名前空間と同名の行データ型もコンパイルできます(string generatedName)
    {
        GeneratedCodeInspection
            .AssemblyFrom(
                GeneratedCodeInspection.GenerateSources(
                    BasicStructureExcelFilePath,
                    options => options.NameMappings = new() { ["sales_detail"] = generatedName }))
            .DefinedTypes.Select(it => it.Name)
            .Should().Contain(generatedName);
    }

    /// <summary>既存の型と同名のシートプロパティもコンパイルできます。</summary>
    /// <param name="generatedName">このケースで検証する生成後のC#名。</param>
    [Theory]
    [InlineData("Path")]
    [InlineData("AppContext")]
    public void 既存の型と同名のシートプロパティもコンパイルできます(string generatedName)
    {
        GeneratedCodeInspection
            .AssemblyFrom(
                GeneratedCodeInspection.GenerateSources(
                    BasicStructureExcelFilePath,
                    options => options.NameMappings = new() { ["SalesData"] = generatedName }))
            .GeneratedType("BasicStructureBook")
            .GetProperty(generatedName).Should().NotBeNull();
    }

    /// <summary>既存の型と同名の定義名プロパティもコンパイルできます。</summary>
    /// <param name="generatedName">このケースで検証する生成後のC#名。</param>
    [Theory]
    [InlineData("Path")]
    [InlineData("AppContext")]
    public void 既存の型と同名の定義名プロパティもコンパイルできます(string generatedName)
    {
        GeneratedCodeInspection
            .AssemblyFrom(
                GeneratedCodeInspection.GenerateSources(
                    DefinedNamesExcelFilePath,
                    options => options.NameMappings = new() { ["book.main_cell"] = generatedName }))
            .GeneratedType("定義名Book")
            .GetProperty(generatedName).Should().NotBeNull();
    }

    /// <summary>生成されたBook型はExcelファイル名に対応する型名で生成します。</summary>
    /// <param name="excelFilePath">このケースの入力となるExcelファイルのパス。</param>
    /// <param name="generatedTypeName">生成される型に期待する名前。</param>
    [Theory]
    [InlineData(BasicStructureExcelFilePath, "BasicStructureBook")]
    [InlineData(IntegratedExcelFilePath, "統合Book")]
    public void 生成されたBook型はExcelファイル名に対応する型名で生成します(
        string excelFilePath,
        string generatedTypeName)
    {
        GeneratedCodeInspection
            .AssemblyFrom(
                GeneratedCodeInspection.GenerateSources(excelFilePath))
            .DefinedTypes
            .Select(it => it.Name)
            .Should().Contain(generatedTypeName);
    }

    /// <summary>生成されたブックデータ型はExcelファイル名に対応する型名で生成します。</summary>
    /// <param name="excelFilePath">このケースの入力となるExcelファイルのパス。</param>
    /// <param name="generatedTypeName">生成される型に期待する名前。</param>
    [Theory]
    [InlineData(BasicStructureExcelFilePath, "BasicStructureData")]
    [InlineData(IntegratedExcelFilePath, "統合Data")]
    public void 生成されたブックデータ型はExcelファイル名に対応する型名で生成します(
        string excelFilePath,
        string generatedTypeName)
    {
        GeneratedCodeInspection
            .AssemblyFrom(
                GeneratedCodeInspection.GenerateSources(excelFilePath))
            .DefinedTypes
            .Select(it => it.Name)
            .Should().Contain(generatedTypeName);
    }

    /// <summary>生成されたBook型はWorkbookを継承します。</summary>
    [Fact]
    public void 生成されたBook型はWorkbookを継承します()
    {
        GeneratedCodeInspection
            .AssemblyFrom(
                GeneratedCodeInspection.GenerateSources(
                    BasicStructureExcelFilePath))
            .GeneratedType("BasicStructureBook")
            .Should().BeAssignableTo<Workbook>();
    }

    /// <summary>生成されたBook型は指定ファイルを開く静的Openメソッドを公開します。</summary>
    [Fact]
    public void 生成されたBook型は指定ファイルを開く静的Openメソッドを公開します()
    {
        var tested =
            GeneratedCodeInspection
                .AssemblyFrom(
                    GeneratedCodeInspection.GenerateSources(
                        BasicStructureExcelFilePath))
                .GeneratedType("BasicStructureBook")
                .GetMethod("Open", [typeof(string)]);

        tested.Should().NotBeNull();
        tested.IsStatic.Should().BeTrue();
        tested.ReturnType.Should().Be(
            tested.DeclaringType);
    }

    /// <summary>生成されたSheet型はワークシート名に対応する型名で生成します。</summary>
    /// <param name="generatedTypeName">生成される型に期待する名前。</param>
    [Theory]
    [InlineData("SalesDataSheet")]
    [InlineData("ProductMasterSheet")]
    public void 生成されたSheet型はワークシート名に対応する型名で生成します(
        string generatedTypeName)
    {
        GeneratedCodeInspection
            .AssemblyFrom(
                GeneratedCodeInspection.GenerateSources(
                    BasicStructureExcelFilePath))
            .DefinedTypes
            .Select(it => it.Name)
            .Should().Contain(generatedTypeName);
    }

    /// <summary>生成されたSheet型はWorksheetを継承します。</summary>
    [Fact]
    public void 生成されたSheet型はWorksheetを継承します()
    {
        GeneratedCodeInspection
            .AssemblyFrom(
                GeneratedCodeInspection.GenerateSources(
                    BasicStructureExcelFilePath))
            .GeneratedType("SalesDataSheet")
            .Should().BeAssignableTo<Worksheet>();
    }

    /// <summary>生成されたTable型をExcelテーブル名に対応する型名で生成します。</summary>
    /// <param name="excelTableName">行データ型の生成元となるExcelテーブル名。</param>
    /// <param name="generatedTypeName">生成される型に期待する名前。</param>
    [Theory]
    [InlineData("SalesDetail", "SalesDetailTable")]
    [InlineData("ProductList", "ProductListTable")]
    public void 生成されたTable型をExcelテーブル名に対応する型名で生成します(
        string excelTableName,
        string generatedTypeName)
    {
        GeneratedCodeInspection
            .AssemblyFrom(
                GeneratedCodeInspection.GenerateSources(
                    BasicStructureExcelFilePath))
            .DefinedTypes
            .Select(it => it.Name)
            .Should().Contain(
                generatedTypeName,
                "Excelテーブル {0} から生成される型名だから",
                excelTableName);
    }

    /// <summary>生成されたTable型は生成された行データ型を型引数とするTableを継承します。</summary>
    /// <param name="generatedTypeName">生成される型に期待する名前。</param>
    /// <param name="rowTypeName">テーブルに対応する行データ型の名前。</param>
    [Theory]
    [InlineData("SalesDetailTable", "SalesDetail")]
    [InlineData("ProductListTable", "ProductList")]
    public void 生成されたTable型は生成された行データ型を型引数とするTableを継承します(
        string generatedTypeName,
        string rowTypeName)
    {
        var generatedAssembly =
            GeneratedCodeInspection.AssemblyFrom(
                GeneratedCodeInspection.GenerateSources(BasicStructureExcelFilePath));

        var tested = generatedAssembly.GeneratedType(generatedTypeName).BaseType;

        tested.Should().NotBeNull();
        tested.GetGenericTypeDefinition().Should().Be(typeof(Table<>));
        tested.GenericTypeArguments.Should().Equal(
            generatedAssembly.GeneratedType(rowTypeName));
    }

    /// <summary>生成された行データ型はTableRowを継承しないPOCOです。</summary>
    [Fact]
    public void 生成された行データ型はTableRowを継承しないPOCOです()
    {
        var dataType =
            GeneratedCodeInspection
                .AssemblyFrom(
                    GeneratedCodeInspection.GenerateSources(
                        BasicStructureExcelFilePath))
                .GeneratedType("SalesDetail");

        dataType.BaseType.Should().Be<object>();
        dataType.Should().NotBeAssignableTo<TableRow>();
    }

    /// <summary>生成された行データ型の列プロパティはpublicなgetterとsetterを持ちます。</summary>
    [Fact]
    public void 生成された行データ型の列プロパティはpublicなgetterとsetterを持ちます()
    {
        var tested =
            GeneratedCodeInspection
                .AssemblyFrom(
                    GeneratedCodeInspection.GenerateSources(
                        BasicStructureExcelFilePath))
                .GeneratedType("SalesDetail")
                .GetProperty("CustomerId");

        tested.Should().NotBeNull();

        tested.GetMethod.Should().NotBeNull();
        tested.GetMethod.IsPublic.Should().BeTrue();

        tested.SetMethod.Should().NotBeNull();
        tested.SetMethod.IsPublic.Should().BeTrue();
    }

    /// <summary>生成されたBook型は別ファイルのpartial定義と共にコンパイルできます。</summary>
    [Fact]
    public void 生成されたBook型は別ファイルのpartial定義と共にコンパイルできます()
    {
        GeneratedSourceCompiler
            .Compile(
                [
                    .. GeneratedCodeInspection.GenerateSources(
                        BasicStructureExcelFilePath),
                    """
                    namespace Generated;

                    public partial class BasicStructureBook
                    {
                        public bool AddedByUser => true;
                    }
                    """
                ])
            .GeneratedType("BasicStructureBook")
            .GetProperty("AddedByUser")
            .Should().NotBeNull();
    }

    /// <summary>生成されたSheet型は別ファイルのpartial定義と共にコンパイルできます。</summary>
    [Fact]
    public void 生成されたSheet型は別ファイルのpartial定義と共にコンパイルできます()
    {
        GeneratedSourceCompiler
            .Compile(
                [
                    .. GeneratedCodeInspection.GenerateSources(
                        BasicStructureExcelFilePath),
                    """
                    namespace Generated;

                    public partial class SalesDataSheet
                    {
                        public bool AddedByUser => true;
                    }
                    """
                ])
            .GeneratedType("SalesDataSheet")
            .GetProperty("AddedByUser")
            .Should().NotBeNull();
    }

    /// <summary>生成されたTable型は別ファイルのpartial定義と共にコンパイルできます。</summary>
    [Fact]
    public void 生成されたTable型は別ファイルのpartial定義と共にコンパイルできます()
    {
        GeneratedSourceCompiler
            .Compile(
                [
                    .. GeneratedCodeInspection.GenerateSources(
                        BasicStructureExcelFilePath),
                    """
                    namespace Generated;

                    public partial class SalesDetailTable
                    {
                        public bool AddedByUser => true;
                    }
                    """
                ])
            .GeneratedType("SalesDetailTable")
            .GetProperty("AddedByUser")
            .Should().NotBeNull();
    }

    /// <summary>生成された行データ型は別ファイルのpartial定義と共にコンパイルできます。</summary>
    [Fact]
    public void 生成された行データ型は別ファイルのpartial定義と共にコンパイルできます()
    {
        GeneratedSourceCompiler
            .Compile(
                [
                    .. GeneratedCodeInspection.GenerateSources(
                        BasicStructureExcelFilePath),
                    """
                    namespace Generated;

                    public partial class SalesDetail
                    {
                        public bool AddedByUser => true;
                    }
                    """
                ])
            .GeneratedType("SalesDetail")
            .GetProperty("AddedByUser")
            .Should().NotBeNull();
    }
}
