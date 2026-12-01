using AwesomeAssertions;
using Marimo.SpreadsheetAsData.CodeGeneration.Test.テスト補助;
using Xunit;

namespace Marimo.SpreadsheetAsData.CodeGeneration.Test;

/// <summary>生成型とそのプロパティのXMLコメントが、対応するExcel上の対象と利用できる操作を説明するかを検証します。</summary>
public sealed class コード生成コメントのテスト
{
    /// <summary>「BasicStructure」ブックを生成器の入力として使うためのパスです。</summary>
    const string BasicStructureExcelFilePath = @"TestData\コード生成\BasicStructure.xlsx";
    /// <summary>生成メンバー名が衝突しない定義名のブックです。</summary>
    const string DefinedNamesExcelFilePath = @"TestData\コード生成\衝突なし\定義名.xlsx";

    /// <summary>Book型の説明が「Excelブック「BasicStructure」を型付きで表します」となることを確認します。</summary>
    [Fact]
    public void Book型のコメントを生成します()
    {
        GeneratedCodeInspection
            .GenerateSources(BasicStructureExcelFilePath)
            .TypeDeclaration("BasicStructureBook")
            .SummaryText()
            .Should().Be("Excelブック「BasicStructure」を型付きで表します。");
    }

    /// <summary>Sheet型の説明が「ワークシート「SalesData」を型付きで表します」となることを確認します。</summary>
    [Fact]
    public void Sheet型のコメントを生成します()
    {
        GeneratedCodeInspection
            .GenerateSources(BasicStructureExcelFilePath)
            .TypeDeclaration("SalesDataSheet")
            .SummaryText()
            .Should().Be("ワークシート「SalesData」を型付きで表します。");
    }

    /// <summary>Table型の説明が「Excelテーブル「sales_detail」を型付きで表します」となることを確認します。</summary>
    [Fact]
    public void Table型のコメントを生成します()
    {
        GeneratedCodeInspection
            .GenerateSources(BasicStructureExcelFilePath)
            .TypeDeclaration("SalesDetailTable")
            .SummaryText()
            .Should().Be("Excelテーブル「sales_detail」を型付きで表します。");
    }

    /// <summary>行データ型の説明が「Excelテーブル「sales_detail」の1行を表します」となることを確認します。</summary>
    [Fact]
    public void 行データ型のコメントを生成します()
    {
        GeneratedCodeInspection
            .GenerateSources(BasicStructureExcelFilePath)
            .TypeDeclaration("SalesDetail")
            .SummaryText()
            .Should().Be("Excelテーブル「sales_detail」の1行を表します。");
    }

    /// <summary>Sheetプロパティの説明が「ワークシート「SalesData」を取得します」となることを確認します。</summary>
    [Fact]
    public void Sheetプロパティのコメントを生成します()
    {
        GeneratedCodeInspection
            .GenerateSources(BasicStructureExcelFilePath)
            .TypeDeclaration("BasicStructureBook")
            .PropertyDeclaration("SalesData")
            .SummaryText()
            .Should().Be("ワークシート「SalesData」を取得します。");
    }

    /// <summary>Tableプロパティの説明が「Excelテーブル「sales_detail」を取得します」となることを確認します。</summary>
    [Fact]
    public void Tableプロパティのコメントを生成します()
    {
        GeneratedCodeInspection
            .GenerateSources(BasicStructureExcelFilePath)
            .TypeDeclaration("BasicStructureBook")
            .PropertyDeclaration("SalesDetail")
            .SummaryText()
            .Should().Be("Excelテーブル「sales_detail」を取得します。");
    }

    /// <summary>SheetのTableプロパティの説明が「Excelテーブル「sales_detail」を取得します」となることを確認します。</summary>
    [Fact]
    public void SheetのTableプロパティのコメントを生成します()
    {
        GeneratedCodeInspection
            .GenerateSources(BasicStructureExcelFilePath)
            .TypeDeclaration("SalesDataSheet")
            .PropertyDeclaration("SalesDetail")
            .SummaryText()
            .Should().Be("Excelテーブル「sales_detail」を取得します。");
    }

    /// <summary>列プロパティの説明が「Excel列「customer_id」の値を取得または設定します」となることを確認します。</summary>
    [Fact]
    public void 列プロパティのコメントを生成します()
    {
        GeneratedCodeInspection
            .GenerateSources(BasicStructureExcelFilePath)
            .TypeDeclaration("SalesDetail")
            .PropertyDeclaration("CustomerId")
            .SummaryText()
            .Should().Be("Excel列「customer_id」の値を取得または設定します。");
    }

    /// <summary>ブックスコープの単一セル定義名プロパティの説明が「定義名「main_cell」が表すセルの値を取得または設定します」となることを確認します。</summary>
    [Fact]
    public void ブックスコープの単一セル定義名プロパティのコメントを生成します()
    {
        GeneratedCodeInspection
            .GenerateSources(DefinedNamesExcelFilePath)
            .TypeDeclaration("定義名Book")
            .PropertyDeclaration("MainCell")
            .SummaryText()
            .Should().Be("定義名「main_cell」が表すセルの値を取得または設定します。");
    }

    /// <summary>ブックスコープの複数セル定義名プロパティの説明が「定義名「main_range」が表すセル範囲の値を取得または設定します」となることを確認します。</summary>
    [Fact]
    public void ブックスコープの複数セル定義名プロパティのコメントを生成します()
    {
        GeneratedCodeInspection
            .GenerateSources(DefinedNamesExcelFilePath)
            .TypeDeclaration("定義名Book")
            .PropertyDeclaration("MainRange")
            .SummaryText()
            .Should().Be("定義名「main_range」が表すセル範囲の値を取得または設定します。");
    }

    /// <summary>シートローカルの単一セル定義名プロパティの説明が「ワークシート「sales_data」の定義名「local_cell」が表すセルの値を取得または設定します」となることを確認します。</summary>
    [Fact]
    public void シートローカルの単一セル定義名プロパティのコメントを生成します()
    {
        GeneratedCodeInspection
            .GenerateSources(DefinedNamesExcelFilePath)
            .TypeDeclaration("SalesDataSheet")
            .PropertyDeclaration("LocalCell")
            .SummaryText()
            .Should().Be("ワークシート「sales_data」の定義名「local_cell」が表すセルの値を取得または設定します。");
    }

    /// <summary>シートローカルの複数セル定義名プロパティの説明が「ワークシート「sales_data」の定義名「local_range」が表すセル範囲の値を取得または設定します」となることを確認します。</summary>
    [Fact]
    public void シートローカルの複数セル定義名プロパティのコメントを生成します()
    {
        GeneratedCodeInspection
            .GenerateSources(DefinedNamesExcelFilePath)
            .TypeDeclaration("SalesDataSheet")
            .PropertyDeclaration("LocalRange")
            .SummaryText()
            .Should().Be("ワークシート「sales_data」の定義名「local_range」が表すセル範囲の値を取得または設定します。");
    }
}
