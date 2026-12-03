using AwesomeAssertions;
using Marimo.SpreadsheetAsData.CodeGeneration.Test.テスト補助;
using Microsoft.CodeAnalysis;
using Microsoft.CodeAnalysis.CSharp;
using Xunit;

namespace Marimo.SpreadsheetAsData.CodeGeneration.Test;

public sealed partial class WorkbookWrapperGeneratorのテスト
{
    /// <summary>ファイル名にアンパサンドがあるときも、XMLコメントが有効で元の名前を表示します。</summary>
    [Fact]
    public void Excelファイル名にアンパサンドを含む生成コメントを正しく解釈できます()
    {
        using var input = ArrangeForExcelファイル名にアンパサンドを含む生成コメントを正しく解釈できます(
            "Workbook&Name.xlsx", out var excelFilePath);
        var sources = GeneratedCodeInspection.GenerateSources(excelFilePath);
        var cancellationToken = TestContext.Current.CancellationToken;
        var tested =
            CSharpSyntaxTree.ParseText(
                sources.Single(),
                new CSharpParseOptions(documentationMode: DocumentationMode.Diagnose),
                cancellationToken: cancellationToken);

        tested.GetDiagnostics(cancellationToken).Should().NotContain(it => it.Id == "CS1570");
        var summaries = sources.TypeDeclarations().Select(it => it.SummaryText()).ToArray();
        summaries.Should().Contain("Excelブック「Workbook&Name」を型付きで表します。");
        summaries.Should().Contain("Excelブック「Workbook&Name」のデータを表します。");
    }

    /// <summary>既定のExcelを指定された名前で一時プロジェクトに用意します。</summary>
    static MSBuild連携テストプロジェクト ArrangeForExcelファイル名にアンパサンドを含む生成コメントを正しく解釈できます(
        string fileName, out string excelFilePath)
    {
        var input = MSBuild連携テストプロジェクト.Create();
        try
        {
            excelFilePath = input.AddBasicStructureExcel(fileName);
            return input;
        }
        catch
        {
            input.Dispose();
            throw;
        }
    }

    /// <summary>生成型のXMLコメントが、型の対象を説明することを確認します。</summary>
    /// <param name="excelFilePath">生成元のExcelファイル。</param>
    /// <param name="typeName">説明を確認する生成型の名前。</param>
    /// <param name="expected">XMLコメントに含まれるsummaryの全文。</param>
    [Theory]
    [InlineData(BasicStructureExcelFilePath, "BasicStructureBook", "Excelブック「BasicStructure」を型付きで表します。")]
    [InlineData(BasicStructureExcelFilePath, "SalesDataSheet", "ワークシート「SalesData」を型付きで表します。")]
    [InlineData(BasicStructureExcelFilePath, "SalesDetailTable", "Excelテーブル「sales_detail」を型付きで表します。")]
    [InlineData(BasicStructureExcelFilePath, "SalesDetail", "Excelテーブル「sales_detail」の1行を表します。")]
    public void 生成型のコメントはExcel上の対象を説明します(
        string excelFilePath,
        string typeName,
        string expected)
    {
        GeneratedCodeInspection.GenerateSources(excelFilePath)
            .TypeDeclaration(typeName)
            .SummaryText().Should().Be(expected);
    }

    /// <summary>生成プロパティのXMLコメントが、対象と操作を説明することを確認します。</summary>
    /// <param name="excelFilePath">生成元のExcelファイル。</param>
    /// <param name="typeName">プロパティを宣言する生成型の名前。</param>
    /// <param name="propertyName">説明を確認するプロパティの名前。</param>
    /// <param name="expected">XMLコメントに含まれるsummaryの全文。</param>
    [Theory]
    [InlineData(
        BasicStructureExcelFilePath,
        "BasicStructureBook",
        "SalesData",
        "ワークシート「SalesData」を取得します。")]
    [InlineData(
        BasicStructureExcelFilePath,
        "BasicStructureBook",
        "SalesDetail",
        "Excelテーブル「sales_detail」を取得します。")]
    [InlineData(
        BasicStructureExcelFilePath,
        "SalesDataSheet",
        "SalesDetail",
        "Excelテーブル「sales_detail」を取得します。")]
    [InlineData(
        BasicStructureExcelFilePath,
        "SalesDetail",
        "CustomerId",
        "Excel列「customer_id」の値を取得または設定します。")]
    [InlineData(
        DefinedNamesExcelFilePath,
        "定義名Book",
        "MainCell",
        "定義名「main_cell」が表すセルの値を取得または設定します。")]
    [InlineData(
        DefinedNamesExcelFilePath,
        "定義名Book",
        "MainRange",
        "定義名「main_range」が表すセル範囲の値を取得または設定します。")]
    [InlineData(
        DefinedNamesExcelFilePath,
        "SalesDataSheet",
        "LocalCell",
        "ワークシート「sales_data」の定義名「local_cell」が表すセルの値を取得または設定します。")]
    [InlineData(
        DefinedNamesExcelFilePath,
        "SalesDataSheet",
        "LocalRange",
        "ワークシート「sales_data」の定義名「local_range」が表すセル範囲の値を取得または設定します。")]
    public void 生成プロパティのコメントはExcel上の対象と操作を説明します(
        string excelFilePath,
        string typeName,
        string propertyName,
        string expected)
    {
        GeneratedCodeInspection.GenerateSources(excelFilePath)
            .TypeDeclaration(typeName)
            .PropertyDeclaration(propertyName)
            .SummaryText().Should().Be(expected);
    }
}
