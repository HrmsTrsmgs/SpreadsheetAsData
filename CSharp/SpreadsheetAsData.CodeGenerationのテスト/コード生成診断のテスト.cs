using AwesomeAssertions;
using Marimo.SpreadsheetAsData.CodeGeneration;
using Marimo.SpreadsheetAsData.CodeGeneration.Test.テスト補助;
using Xunit;

namespace Marimo.SpreadsheetAsData.CodeGeneration.Test;

/// <summary>無効な識別子や生成先での名前衝突について、診断がどの名前を報告するかを検証します。</summary>
public sealed class コード生成診断のテスト
{
    /// <summary>「BasicStructure」ブックを生成器の入力として使うためのパスです。</summary>
    const string BasicStructureExcelFilePath = @"TestData\コード生成\BasicStructure.xlsx";
    /// <summary>「列名衝突」ブックを生成器の入力として使うためのパスです。</summary>
    const string ColumnNameCollisionExcelFilePath = @"TestData\コード生成\列名衝突.xlsx";
    /// <summary>「Bookメンバー名衝突」ブックを生成器の入力として使うためのパスです。</summary>
    const string BookMemberNameCollisionExcelFilePath = @"TestData\コード生成\Bookメンバー名衝突.xlsx";
    /// <summary>「無効名」ブックを生成器の入力として使うためのパスです。</summary>
    const string InvalidNameExcelFilePath = @"TestData\コード生成\無効名.xlsx";
    /// <summary>「定義名」ブックを生成器の入力として使うためのパスです。</summary>
    const string DefinedNamesWithoutCollisionsExcelFilePath = @"TestData\コード生成\衝突なし\定義名.xlsx";

    /// <summary>シートやテーブルの生成プロパティ名がBookの既存メンバー名と衝突した場合に診断します。</summary>
    /// <param name="sourceName">診断で生成元として報告されるExcel上の名前。</param>
    /// <param name="generatedName">このケースで検証する生成後のC#名。</param>
    [Theory]
    [InlineData("SalesData", "Read")]
    [InlineData("sales_detail", "Read")]
    [InlineData("SalesData", "Open")]
    [InlineData("sales_detail", "Open")]
    [InlineData("SalesData", "Replace")]
    [InlineData("sales_detail", "Replace")]
    [InlineData("SalesData", "ValidateStructure")]
    [InlineData("sales_detail", "ValidateStructure")]
    [InlineData("SalesData", "Cell")]
    [InlineData("sales_detail", "Range")]
    public void シートやテーブルの生成プロパティ名がBookの既存メンバー名と衝突した場合に診断します(
        string sourceName,
        string generatedName)
    {
        GeneratedCodeInspection
            .GenerateDiagnostics(
                BasicStructureExcelFilePath,
                options => options.NameMappings = new() { [sourceName] = generatedName })
            .Should().ContainEquivalentOf(
                new CodeGenerationDiagnostic(true, generatedName, [sourceName]));
    }

    /// <summary>ブックスコープの定義名がBookの既存メンバー名と衝突した場合に診断します。</summary>
    /// <param name="sourceName">診断で生成元として報告されるExcel上の名前。</param>
    /// <param name="generatedName">このケースで検証する生成後のC#名。</param>
    [Theory]
    [InlineData("main_cell", "Read")]
    [InlineData("main_cell", "Open")]
    [InlineData("main_cell", "Replace")]
    [InlineData("main_cell", "ValidateStructure")]
    [InlineData("main_cell", "Cell")]
    [InlineData("main_range", "Range")]
    [InlineData("main_cell", "Tables")]
    [InlineData("main_cell", "DefinedNames")]
    [InlineData("main_cell", "Sheets")]
    [InlineData("main_cell", "Save")]
    [InlineData("main_cell", "SaveAs")]
    [InlineData("main_cell", "Close")]
    [InlineData("main_cell", "Dispose")]
    [InlineData("main_cell", "ReadTable")]
    public void ブックスコープの定義名がBookの既存メンバー名と衝突した場合に診断します(
        string sourceName,
        string generatedName)
    {
        GeneratedCodeInspection
            .GenerateDiagnostics(
                DefinedNamesWithoutCollisionsExcelFilePath,
                options => options.NameMappings = new() { [$"book.{sourceName}"] = generatedName })
            .Should().ContainEquivalentOf(
                new CodeGenerationDiagnostic(true, generatedName, [sourceName]));
    }

    /// <summary>シートローカルの定義名がWorksheetの既存メンバー名と衝突した場合に診断します。</summary>
    /// <param name="sourceName">診断で生成元として報告されるExcel上の名前。</param>
    /// <param name="generatedName">このケースで検証する生成後のC#名。</param>
    [Theory]
    [InlineData("local_cell", "Cell")]
    [InlineData("local_range", "Range")]
    [InlineData("local_cell", "Book")]
    [InlineData("local_cell", "Name")]
    [InlineData("local_cell", "Cells")]
    [InlineData("local_cell", "ToString")]
    public void シートローカルの定義名がWorksheetの既存メンバー名と衝突した場合に診断します(
        string sourceName,
        string generatedName)
    {
        GeneratedCodeInspection
            .GenerateDiagnostics(
                DefinedNamesWithoutCollisionsExcelFilePath,
                options => options.NameMappings = new() { [$"sales_data.{sourceName}"] = generatedName })
            .Should().ContainEquivalentOf(
                new CodeGenerationDiagnostic(true, generatedName, [sourceName]));
    }

    /// <summary>シートやテーブルのBookプロパティにも定義名と同じ既存メンバー名の衝突診断を適用します。</summary>
    /// <param name="sourceName">診断で生成元として報告されるExcel上の名前。</param>
    /// <param name="generatedName">このケースで検証する生成後のC#名。</param>
    [Theory]
    [InlineData("sales_detail", "Tables")]
    [InlineData("sales_detail", "DefinedNames")]
    [InlineData("sales_detail", "Sheets")]
    [InlineData("sales_detail", "Save")]
    [InlineData("sales_detail", "SaveAs")]
    [InlineData("sales_detail", "Close")]
    [InlineData("sales_detail", "Dispose")]
    [InlineData("sales_detail", "ReadTable")]
    [InlineData("SalesData", "Tables")]
    public void シートやテーブルのBookプロパティにも定義名と同じ既存メンバー名の衝突診断を適用します(
        string sourceName,
        string generatedName)
    {
        GeneratedCodeInspection
            .GenerateDiagnostics(
                BasicStructureExcelFilePath,
                options => options.NameMappings = new() { [sourceName] = generatedName })
            .Should().ContainEquivalentOf(
                new CodeGenerationDiagnostic(true, generatedName, [sourceName]));
    }

    /// <summary>テーブルのSheetプロパティにも定義名と同じ既存メンバー名の衝突診断を適用します。</summary>
    /// <param name="generatedName">このケースで検証する生成後のC#名。</param>
    [Theory]
    [InlineData("Name")]
    [InlineData("Cells")]
    [InlineData("ToString")]
    public void テーブルのSheetプロパティにも定義名と同じ既存メンバー名の衝突診断を適用します(string generatedName)
    {
        GeneratedCodeInspection
            .GenerateDiagnostics(
                BasicStructureExcelFilePath,
                options => options.NameMappings = new() { ["sales_detail"] = generatedName })
            .Should().ContainEquivalentOf(
                new CodeGenerationDiagnostic(true, generatedName, ["sales_detail"]));
    }

    /// <summary>定義名とテーブルの予約名診断はエスケープ表記が異なっても衝突を検出します。</summary>
    /// <param name="mappingKey">設定を適用するExcel項目を指定する名前辞書キー。</param>
    /// <param name="generatedName">このケースで検証する生成後のC#名。</param>
    /// <param name="identifier">エスケープや書式文字を除いた識別子名。</param>
    /// <param name="sourceName">診断で生成元として報告されるExcel上の名前。</param>
    [Theory]
    [InlineData("book.main_cell", "@Save", "Save", "main_cell")]
    [InlineData("sales_detail", "@Book", "Book", "sales_detail")]
    public void 定義名とテーブルの予約名診断はエスケープ表記が異なっても衝突を検出します(
        string mappingKey,
        string generatedName,
        string identifier,
        string sourceName)
    {
        GeneratedCodeInspection
            .GenerateDiagnostics(
                DefinedNamesWithoutCollisionsExcelFilePath,
                options => options.NameMappings = new() { [mappingKey] = generatedName })
            .Should().ContainEquivalentOf(
                new CodeGenerationDiagnostic(true, identifier, [sourceName]));
    }

    /// <summary>行データ型名にエスケープ表記があっても同じ識別子の列プロパティを診断します。</summary>
    [Fact]
    public void 行データ型名にエスケープ表記があっても同じ識別子の列プロパティを診断します()
    {
        GeneratedCodeInspection
            .GenerateDiagnostics(
                BasicStructureExcelFilePath,
                options => options.NameMappings =
                    new()
                    {
                        ["sales_detail"] = "@SalesDetail",
                        ["sales_detail.customer_id"] = "SalesDetail"
                    })
            .Should().ContainEquivalentOf(
                new CodeGenerationDiagnostic(true, "SalesDetail", ["customer_id"]));
    }

    /// <summary>テーブルの生成プロパティにもWorksheetのBookプロパティ名との衝突診断を適用します。</summary>
    [Fact]
    public void テーブルの生成プロパティにもWorksheetのBookプロパティ名との衝突診断を適用します()
    {
        GeneratedCodeInspection
            .GenerateDiagnostics(
                BasicStructureExcelFilePath,
                options => options.NameMappings = new() { ["sales_detail"] = "Book" })
            .Should().ContainEquivalentOf(
                new CodeGenerationDiagnostic(true, "Book", ["sales_detail"]));
    }

    /// <summary>シートやテーブルや列の生成プロパティ名が所属する型名と衝突した場合に診断します。</summary>
    /// <param name="mappingKey">設定を適用するExcel項目を指定する名前辞書キー。</param>
    /// <param name="generatedName">このケースで検証する生成後のC#名。</param>
    /// <param name="sourceName">診断で生成元として報告されるExcel上の名前。</param>
    [Theory]
    [InlineData("SalesData", "BasicStructureBook", "SalesData")]
    [InlineData("sales_detail", "BasicStructureBook", "sales_detail")]
    [InlineData("sales_detail", "SalesDataSheet", "sales_detail")]
    [InlineData("sales_detail.customer_id", "SalesDetail", "customer_id")]
    public void シートやテーブルや列の生成プロパティ名が所属する型名と衝突した場合に診断します(
        string mappingKey,
        string generatedName,
        string sourceName)
    {
        GeneratedCodeInspection
            .GenerateDiagnostics(
                BasicStructureExcelFilePath,
                options => options.NameMappings = new() { [mappingKey] = generatedName })
            .Should().ContainEquivalentOf(
                new CodeGenerationDiagnostic(true, generatedName, [sourceName]));
    }

    /// <summary>BookやSheetやDataの生成プロパティ名が所属する型名と衝突した場合に診断します。</summary>
    /// <param name="mappingKey">設定を適用するExcel項目を指定する名前辞書キー。</param>
    /// <param name="generatedName">このケースで検証する生成後のC#名。</param>
    /// <param name="sourceName">診断で生成元として報告されるExcel上の名前。</param>
    [Theory]
    [InlineData("book.main_cell", "定義名Book", "main_cell")]
    [InlineData("sales_data.local_cell", "SalesDataSheet", "local_cell")]
    [InlineData("book.main_cell", "定義名Data", "main_cell")]
    [InlineData("sales_data.local_cell", "定義名Data", "local_cell")]
    [InlineData("sales_detail", "定義名Data", "sales_detail")]
    public void BookやSheetやDataの生成プロパティ名が所属する型名と衝突した場合に診断します(
        string mappingKey,
        string generatedName,
        string sourceName)
    {
        GeneratedCodeInspection
            .GenerateDiagnostics(
                DefinedNamesWithoutCollisionsExcelFilePath,
                options => options.NameMappings = new() { [mappingKey] = generatedName })
            .Should().ContainEquivalentOf(
                new CodeGenerationDiagnostic(true, generatedName, [sourceName]));
    }

    /// <summary>自動変換後に同じ列プロパティ名となる場合にエラーを診断します。</summary>
    [Fact]
    public void 自動変換後に同じ列プロパティ名となる場合にエラーを診断します()
    {
        GeneratedCodeInspection
            .GenerateDiagnostics(ColumnNameCollisionExcelFilePath)
            .Should().ContainEquivalentOf(
                new CodeGenerationDiagnostic(
                    true,
                    "CustomerId",
                    ["customer_id", "customer-id"]));
    }

    /// <summary>同じ生成型内の異なる種類のメンバー名が衝突した場合にも診断します。</summary>
    [Fact]
    public void 同じ生成型内の異なる種類のメンバー名が衝突した場合にも診断します()
    {
        GeneratedCodeInspection
            .GenerateDiagnostics(BookMemberNameCollisionExcelFilePath)
            .Should().Contain(it => it.IsError
                && it.GeneratedName == "SalesData"
                && it.SourceNames.Contains("sales_data")
                && it.SourceNames.Contains("sales-data"));
    }

    /// <summary>同じBook型のシートとテーブルの生成プロパティ名が衝突した場合に診断します。</summary>
    [Fact]
    public void 同じBook型のシートとテーブルの生成プロパティ名が衝突した場合に診断します()
    {
        GeneratedCodeInspection
            .GenerateDiagnostics(
                BasicStructureExcelFilePath,
                options => options.NameMappings = new() { ["SalesData"] = "SalesDetail" })
            .Should().ContainEquivalentOf(
                new CodeGenerationDiagnostic(
                    true,
                    "SalesDetail",
                    ["SalesData", "sales_detail"]));
    }

    /// <summary>同じBook型の定義名と他の生成プロパティ名が衝突した場合に診断します。</summary>
    /// <param name="generatedName">このケースで検証する生成後のC#名。</param>
    /// <param name="otherSourceName">名前が衝突するもう一方の生成元のExcel名。</param>
    [Theory]
    [InlineData("SalesData", "sales_data")]
    [InlineData("SalesDetail", "sales_detail")]
    public void 同じBook型の定義名と他の生成プロパティ名が衝突した場合に診断します(
        string generatedName,
        string otherSourceName)
    {
        GeneratedCodeInspection
            .GenerateDiagnostics(
                DefinedNamesWithoutCollisionsExcelFilePath,
                options => options.NameMappings = new() { ["book.main_cell"] = generatedName })
            .Should().ContainEquivalentOf(
                new CodeGenerationDiagnostic(true, generatedName, ["main_cell", otherSourceName]));
    }

    /// <summary>同じSheet型の定義名とテーブルの生成プロパティ名が衝突した場合に診断します。</summary>
    [Fact]
    public void 同じSheet型の定義名とテーブルの生成プロパティ名が衝突した場合に診断します()
    {
        GeneratedCodeInspection
            .GenerateDiagnostics(
                DefinedNamesWithoutCollisionsExcelFilePath,
                options => options.NameMappings = new() { ["sales_data.local_cell"] = "SalesDetail" })
            .Should().ContainEquivalentOf(
                new CodeGenerationDiagnostic(
                    true,
                    "SalesDetail",
                    ["local_cell", "sales_detail"]));
    }

    /// <summary>同じ生成型の単一セルと範囲の定義名が同じプロパティ名になる場合に診断します。</summary>
    /// <param name="cellMappingKey">単一セルの定義名に適用する名前辞書のキー。</param>
    /// <param name="rangeMappingKey">範囲の定義名に適用する名前辞書のキー。</param>
    /// <param name="cellName">衝突診断で単一セル側の生成元として期待する名前。</param>
    /// <param name="rangeName">衝突診断で範囲側の生成元として期待する名前。</param>
    [Theory]
    [InlineData("book.main_cell", "book.main_range", "main_cell", "main_range")]
    [InlineData("sales_data.local_cell", "sales_data.local_range", "local_cell", "local_range")]
    public void 同じ生成型の単一セルと範囲の定義名が同じプロパティ名になる場合に診断します(
        string cellMappingKey,
        string rangeMappingKey,
        string cellName,
        string rangeName)
    {
        GeneratedCodeInspection
            .GenerateDiagnostics(
                DefinedNamesWithoutCollisionsExcelFilePath,
                options => options.NameMappings =
                    new()
                    {
                        [cellMappingKey] = "SharedValue",
                        [rangeMappingKey] = "SharedValue"
                    })
            .Should().ContainEquivalentOf(
                new CodeGenerationDiagnostic(true, "SharedValue", [cellName, rangeName]));
    }

    /// <summary>同じBook型で三つ以上の生成プロパティ名が衝突した場合にすべての生成元を診断に含めます。</summary>
    [Fact]
    public void 同じBook型で三つ以上の生成プロパティ名が衝突した場合にすべての生成元を診断に含めます()
    {
        GeneratedCodeInspection
            .GenerateDiagnostics(
                DefinedNamesWithoutCollisionsExcelFilePath,
                options => options.NameMappings =
                    new()
                    {
                        ["book.main_cell"] = "SalesDetail",
                        ["sales_data"] = "SalesDetail"
                    })
            .Should().ContainEquivalentOf(
                new CodeGenerationDiagnostic(true, "SalesDetail", ["main_cell", "sales_data", "sales_detail"]));
    }

    /// <summary>ブックとシートの定義名がDataへ平坦化されて同じプロパティ名になる場合に診断します。</summary>
    [Fact]
    public void ブックとシートの定義名がDataへ平坦化されて同じプロパティ名になる場合に診断します()
    {
        GeneratedCodeInspection
            .GenerateDiagnostics(
                DefinedNamesWithoutCollisionsExcelFilePath,
                options => options.NameMappings =
                    new()
                    {
                        ["book.main_cell"] = "SharedValue",
                        ["sales_data.local_cell"] = "SharedValue"
                    })
            .Should().ContainEquivalentOf(
                new CodeGenerationDiagnostic(true, "SharedValue", ["main_cell", "local_cell"]));
    }

    /// <summary>シートローカルの定義名が別シートのテーブルとData内で同じプロパティ名になる場合に診断します。</summary>
    [Fact]
    public void シートローカルの定義名が別シートのテーブルとData内で同じプロパティ名になる場合に診断します()
    {
        GeneratedCodeInspection
            .GenerateDiagnostics(
                DefinedNamesWithoutCollisionsExcelFilePath,
                options => options.NameMappings = new() { ["sales_data.local_cell"] = "ProductList" })
            .Should().ContainEquivalentOf(
                new CodeGenerationDiagnostic(true, "ProductList", ["local_cell", "product_list"]));
    }

    /// <summary>異なるシートから同じSheet型名を生成する場合に診断します。</summary>
    [Fact]
    public void 異なるシートから同じSheet型名を生成する場合に診断します()
    {
        GeneratedCodeInspection
            .GenerateDiagnostics(
                DefinedNamesWithoutCollisionsExcelFilePath,
                options => options.NameMappings = new() { ["product_master"] = "SalesData" })
            .Should().ContainEquivalentOf(
                new CodeGenerationDiagnostic(true, "SalesDataSheet", ["sales_data", "product_master"]));
    }

    /// <summary>異なるテーブルから同じTable型名と行データ型名を生成する場合に両方を診断します。</summary>
    [Fact]
    public void 異なるテーブルから同じTable型名と行データ型名を生成する場合に両方を診断します()
    {
        var tested =
            GeneratedCodeInspection.GenerateDiagnostics(
                DefinedNamesWithoutCollisionsExcelFilePath,
                options => options.NameMappings = new() { ["product_list"] = "SalesDetail" });

        tested.Should().ContainEquivalentOf(
            new CodeGenerationDiagnostic(true, "SalesDetailTable", ["sales_detail", "product_list"]));
        tested.Should().ContainEquivalentOf(
            new CodeGenerationDiagnostic(true, "SalesDetail", ["sales_detail", "product_list"]));
    }

    /// <summary>行データ型名が別の生成型名と衝突した場合に両方の生成元を診断します。</summary>
    /// <param name="generatedName">このケースで検証する生成後のC#名。</param>
    /// <param name="otherSourceName">名前が衝突するもう一方の生成元のExcel名。</param>
    [Theory]
    [InlineData("定義名Book", "定義名.xlsx")]
    [InlineData("定義名Data", "定義名.xlsx")]
    [InlineData("SalesDataSheet", "sales_data")]
    [InlineData("ProductListTable", "product_list")]
    public void 行データ型名が別の生成型名と衝突した場合に両方の生成元を診断します(
        string generatedName,
        string otherSourceName)
    {
        GeneratedCodeInspection
            .GenerateDiagnostics(
                DefinedNamesWithoutCollisionsExcelFilePath,
                options => options.NameMappings = new() { ["sales_detail"] = generatedName })
            .Should().ContainEquivalentOf(
                new CodeGenerationDiagnostic(true, generatedName, ["sales_detail", otherSourceName]));
    }

    /// <summary>書式文字やエスケープ表記だけが異なるプロパティ名も同じ識別子として診断します。</summary>
    /// <param name="equivalentName">表記は異なるが同じ識別子として扱われる名前。</param>
    [Theory]
    [InlineData("Shared\u200CValue")]
    [InlineData("@SharedValue")]
    public void 書式文字やエスケープ表記だけが異なるプロパティ名も同じ識別子として診断します(string equivalentName)
    {
        GeneratedCodeInspection
            .GenerateDiagnostics(
                DefinedNamesWithoutCollisionsExcelFilePath,
                options => options.NameMappings =
                    new()
                    {
                        ["book.main_cell"] = equivalentName,
                        ["book.main_range"] = "SharedValue"
                    })
            .Should().ContainEquivalentOf(
                new CodeGenerationDiagnostic(true, "SharedValue", ["main_cell", "main_range"]));
    }

    /// <summary>書式文字を除くと同じになる名前の診断を各生成先のプロパティに適用します。</summary>
    /// <param name="firstMappingKey">比較する二つの項目のうち、最初の名前辞書キー。</param>
    /// <param name="secondMappingKey">比較する二つの項目のうち、二番目の名前辞書キー。</param>
    /// <param name="firstSourceName">最初の項目のExcel上の名前。</param>
    /// <param name="secondSourceName">二番目の項目のExcel上の名前。</param>
    [Theory]
    [InlineData("sales_data.local_cell", "sales_data.local_range", "local_cell", "local_range")]
    [InlineData("sales_detail.customer_id", "sales_detail.amount", "customer_id", "amount")]
    [InlineData("book.main_cell", "sales_data.local_cell", "main_cell", "local_cell")]
    public void 書式文字を除くと同じになる名前の診断を各生成先のプロパティに適用します(
        string firstMappingKey,
        string secondMappingKey,
        string firstSourceName,
        string secondSourceName)
    {
        GeneratedCodeInspection
            .GenerateDiagnostics(
                DefinedNamesWithoutCollisionsExcelFilePath,
                options => options.NameMappings =
                    new()
                    {
                        [firstMappingKey] = "Shared\u200CValue",
                        [secondMappingKey] = "SharedValue"
                    })
            .Should().ContainEquivalentOf(
                new CodeGenerationDiagnostic(true, "SharedValue", [firstSourceName, secondSourceName]));
    }

    /// <summary>表記が異なっても既存メンバーと同じ識別子になる場合に診断します。</summary>
    /// <param name="generatedName">このケースで検証する生成後のC#名。</param>
    /// <param name="identifier">エスケープや書式文字を除いた識別子名。</param>
    [Theory]
    [InlineData("@Cell", "Cell")]
    [InlineData("Re\u200Cad", "Read")]
    public void 表記が異なっても既存メンバーと同じ識別子になる場合に診断します(
        string generatedName,
        string identifier)
    {
        GeneratedCodeInspection
            .GenerateDiagnostics(
                DefinedNamesWithoutCollisionsExcelFilePath,
                options => options.NameMappings = new() { ["book.main_cell"] = generatedName })
            .Should().ContainEquivalentOf(
                new CodeGenerationDiagnostic(true, identifier, ["main_cell"]));
    }

    /// <summary>書式文字を除くと同じになる生成型名も衝突として診断します。</summary>
    [Fact]
    public void 書式文字を除くと同じになる生成型名も衝突として診断します()
    {
        GeneratedCodeInspection
            .GenerateDiagnostics(
                DefinedNamesWithoutCollisionsExcelFilePath,
                options => options.NameMappings = new() { ["product_list"] = "Sales\u200CDetail" })
            .Should().ContainEquivalentOf(
                new CodeGenerationDiagnostic(true, "SalesDetail", ["sales_detail", "product_list"]));
    }

    /// <summary>大文字小文字だけが異なる生成プロパティ名は衝突にはなりません。</summary>
    [Fact]
    public void 大文字小文字だけが異なる生成プロパティ名は衝突にはなりません()
    {
        GeneratedCodeInspection
            .GenerateDiagnostics(
                DefinedNamesWithoutCollisionsExcelFilePath,
                options => options.NameMappings =
                    new()
                    {
                        ["book.main_cell"] = "SharedValue",
                        ["book.main_range"] = "sharedValue"
                    })
            .Should().BeEmpty();
    }

    /// <summary>別の行データ型の列プロパティ名が同じでも衝突にはなりません。</summary>
    [Fact]
    public void 別の行データ型の列プロパティ名が同じでも衝突にはなりません()
    {
        GeneratedCodeInspection
            .GenerateDiagnostics(
                DefinedNamesWithoutCollisionsExcelFilePath,
                options => options.NameMappings =
                    new()
                    {
                        ["sales_detail.customer_id"] = "SharedValue",
                        ["product_list.id"] = "SharedValue"
                    })
            .Should().BeEmpty();
    }

    /// <summary>NameMappingsで生成名を変更すると名前衝突を解消できます。</summary>
    [Fact]
    public void NameMappingsで生成名を変更すると名前衝突を解消できます()
    {
        GeneratedCodeInspection
            .GenerateDiagnostics(
                ColumnNameCollisionExcelFilePath,
                options => options.NameMappings["customer-id"] = "CustomerIdDash")
            .Should().BeEmpty();
    }

    /// <summary>文脈付きNameMappingsでDataへ平坦化する同名定義名の衝突を解消できます。</summary>
    [Fact]
    public void 文脈付きNameMappingsでDataへ平坦化する同名定義名の衝突を解消できます()
    {
        GeneratedCodeInspection
            .GenerateDiagnostics(
                @"TestData\コード生成\定義名.xlsx",
                options => options.NameMappings = new() { ["sales_data.total"] = "SheetTotal" })
            .Should().BeEmpty();
    }

    /// <summary>名前衝突を自動的な連番追加では解消しません。</summary>
    [Fact]
    public void 名前衝突を自動的な連番追加では解消しません()
    {
        GeneratedCodeInspection
            .GenerateSources(ColumnNameCollisionExcelFilePath)
            .TypeDeclarations()
            .Should().NotContain(it => it.Identifier.ValueText.Contains("CustomerId2"));
    }

    /// <summary>無効名はシートとテーブルと定義名の順に報告し列の無効名はBookの衝突の後に報告します。</summary>
    [Fact]
    public void 無効名はシートとテーブルと定義名の順に報告し列の無効名はBookの衝突の後に報告します()
    {
        GeneratedCodeInspection
            .GenerateDiagnostics(
                DefinedNamesWithoutCollisionsExcelFilePath,
                options => options.NameMappings =
                    new()
                    {
                        ["sales_data"] = "@@Read",
                        ["sales_detail"] = "bad-table",
                        ["book.main_cell"] = "bad.cell",
                        ["sales_detail.customer_id"] = "bad column"
                    })
            .Should().BeEquivalentTo<CodeGenerationDiagnostic>(
                [
                    new(true, "@@Read", ["sales_data"], "sales_data"),
                    new(true, "bad-table", ["sales_detail"], "sales_detail"),
                    new(true, "bad.cell", ["main_cell"], "main_cell"),
                    new(true, "Read", ["sales_data"]),
                    new(true, "bad column", ["customer_id"], "customer_id")
                ],
                options => options.WithStrictOrdering());
    }

    /// <summary>区切り文字だけのシート名はCSharp識別子を生成できないため診断します。</summary>
    [Fact]
    public void 区切り文字だけのシート名はCSharp識別子を生成できないため診断します()
    {
        GeneratedCodeInspection
            .GenerateDiagnostics(InvalidNameExcelFilePath)
            .Should().ContainEquivalentOf(
                new CodeGenerationDiagnostic(
                    true,
                    "",
                    ["---"],
                    "---"));
    }

    /// <summary>NameMappingsでシートの生成名の途中にSpacingCombiningMarkを指定しても診断を返しません。</summary>
    [Fact]
    public void NameMappingsでシートの生成名の途中にSpacingCombiningMarkを指定しても診断を返しません()
    {
        GeneratedCodeInspection
            .GenerateDiagnostics(
                BasicStructureExcelFilePath,
                options => options.NameMappings["SalesData"] = "Sales\u0903Data")
            .Should().BeEmpty();
    }

    /// <summary>NameMappingsでシートに無効なCSharp識別子を指定した場合は変換せずエラーを診断します。</summary>
    /// <param name="generatedName">このケースで検証する生成後のC#名。</param>
    [Theory]
    [InlineData("not-valid")]
    [InlineData("Sales Data")]
    [InlineData("Sales\tData")]
    [InlineData("class")]
    [InlineData("1SalesData")]
    [InlineData("Sales@Data")]
    [InlineData("Sales.Data")]
    [InlineData("Sales!Data")]
    [InlineData("Sales\u00D7Data")]
    [InlineData("Sales\u2605Data")]
    [InlineData("\u0301SalesData")]
    [InlineData("\u0903SalesData")]
    [InlineData("@\u0903SalesData")]
    [InlineData("Sales\U0001F600")]
    public void NameMappingsでシートに無効なCSharp識別子を指定した場合は変換せずエラーを診断します(string generatedName)
    {
        GeneratedCodeInspection
            .GenerateDiagnostics(
                BasicStructureExcelFilePath,
                options => options.NameMappings["SalesData"] = generatedName)
            .Should().ContainEquivalentOf(
                new CodeGenerationDiagnostic(
                    true,
                    generatedName,
                    ["SalesData"],
                    "SalesData"));
    }

    /// <summary>NameMappingsでシートにアットマークのみを指定した場合はエラーを診断します。</summary>
    [Fact]
    public void NameMappingsでシートにアットマークのみを指定した場合はエラーを診断します()
    {
        GeneratedCodeInspection
            .GenerateDiagnostics(
                BasicStructureExcelFilePath,
                options => options.NameMappings["SalesData"] = "@")
            .Should().ContainEquivalentOf(
                new CodeGenerationDiagnostic(
                    true,
                    "@",
                    ["SalesData"],
                    "SalesData"));
    }

    /// <summary>NameMappingsでシートにアットマークの後が数字で始まる名前を指定した場合はエラーを診断します。</summary>
    [Fact]
    public void NameMappingsでシートにアットマークの後が数字で始まる名前を指定した場合はエラーを診断します()
    {
        GeneratedCodeInspection
            .GenerateDiagnostics(
                BasicStructureExcelFilePath,
                options => options.NameMappings["SalesData"] = "@1SalesData")
            .Should().ContainEquivalentOf(
                new CodeGenerationDiagnostic(
                    true,
                    "@1SalesData",
                    ["SalesData"],
                    "SalesData"));
    }

    /// <summary>NameMappingsでテーブル名に無効なCSharp識別子を指定した場合は変換せずエラーを診断します。</summary>
    /// <param name="generatedName">このケースで検証する生成後のC#名。</param>
    [Theory]
    [InlineData("not-valid")]
    [InlineData("1SalesDetail")]
    [InlineData("class")]
    [InlineData("Sales@Detail")]
    [InlineData("Sales\u00D7Detail")]
    [InlineData("Sales\u2605Detail")]
    public void NameMappingsでテーブル名に無効なCSharp識別子を指定した場合は変換せずエラーを診断します(string generatedName)
    {
        GeneratedCodeInspection
            .GenerateDiagnostics(
                BasicStructureExcelFilePath,
                options => options.NameMappings["sales_detail"] = generatedName)
            .Should().ContainEquivalentOf(
                new CodeGenerationDiagnostic(
                    true,
                    generatedName,
                    ["sales_detail"],
                    "sales_detail"));
    }

    /// <summary>文脈付きNameMappingsで定義名に無効なCSharp識別子を指定した場合は変換せずエラーを診断します。</summary>
    /// <param name="mappingKey">設定を適用するExcel項目を指定する名前辞書キー。</param>
    /// <param name="sourceName">診断で生成元として報告されるExcel上の名前。</param>
    /// <param name="generatedName">このケースで検証する生成後のC#名。</param>
    [Theory]
    [InlineData("book.main_cell", "main_cell", "not-valid")]
    [InlineData("sales_data.local_cell", "local_cell", "not-valid")]
    [InlineData("book.main_cell", "main_cell", "Main\u00D7Cell")]
    [InlineData("book.main_cell", "main_cell", "Main\u2605Cell")]
    public void 文脈付きNameMappingsで定義名に無効なCSharp識別子を指定した場合は変換せずエラーを診断します(
        string mappingKey,
        string sourceName,
        string generatedName)
    {
        GeneratedCodeInspection
            .GenerateDiagnostics(
                DefinedNamesWithoutCollisionsExcelFilePath,
                options => options.NameMappings[mappingKey] = generatedName)
            .Should().ContainEquivalentOf(
                new CodeGenerationDiagnostic(
                    true,
                    generatedName,
                    [sourceName],
                    sourceName));
    }

    /// <summary>NameMappingsで列に無効なCSharp識別子を指定した場合は変換せずエラーを診断します。</summary>
    [Fact]
    public void NameMappingsで列に無効なCSharp識別子を指定した場合は変換せずエラーを診断します()
    {
        GeneratedCodeInspection
            .GenerateDiagnostics(
                DefinedNamesWithoutCollisionsExcelFilePath,
                options => options.NameMappings["sales_detail.customer_id"] = "not-valid")
            .Should().ContainEquivalentOf(
                new CodeGenerationDiagnostic(
                    true,
                    "not-valid",
                    ["customer_id"],
                    "customer_id"));
    }

    /// <summary>NameMappingsで列に数字から始まる名前を指定した場合は変換せずエラーを診断します。</summary>
    [Fact]
    public void NameMappingsで列に数字から始まる名前を指定した場合は変換せずエラーを診断します()
    {
        GeneratedCodeInspection
            .GenerateDiagnostics(
                DefinedNamesWithoutCollisionsExcelFilePath,
                options => options.NameMappings["sales_detail.customer_id"] = "1CustomerId")
            .Should().ContainEquivalentOf(
                new CodeGenerationDiagnostic(
                    true,
                    "1CustomerId",
                    ["customer_id"],
                    "customer_id"));
    }

    /// <summary>NameMappingsで列に不正な文字を含む名前を指定した場合は変換せずエラーを診断します。</summary>
    /// <param name="generatedName">このケースで検証する生成後のC#名。</param>
    [Theory]
    [InlineData("Customer Id")]
    [InlineData("Customer.Id")]
    [InlineData("Customer+Id")]
    [InlineData("\u0301Customer")]
    [InlineData("\u203FCustomer")]
    [InlineData("\u200CCustomer")]
    [InlineData("Customer\U0001F600")]
    public void NameMappingsで列に不正な文字を含む名前を指定した場合は変換せずエラーを診断します(string generatedName)
    {
        GeneratedCodeInspection
            .GenerateDiagnostics(
                DefinedNamesWithoutCollisionsExcelFilePath,
                options => options.NameMappings["sales_detail.customer_id"] = generatedName)
            .Should().ContainEquivalentOf(
                new CodeGenerationDiagnostic(
                    true,
                    generatedName,
                    ["customer_id"],
                    "customer_id"));
    }

    /// <summary>NameMappingsで列にアットマークの後が数字で始まる名前を指定した場合はエラーを診断します。</summary>
    [Fact]
    public void NameMappingsで列にアットマークの後が数字で始まる名前を指定した場合はエラーを診断します()
    {
        GeneratedCodeInspection
            .GenerateDiagnostics(
                DefinedNamesWithoutCollisionsExcelFilePath,
                options => options.NameMappings["sales_detail.customer_id"] = "@1CustomerId")
            .Should().ContainEquivalentOf(
                new CodeGenerationDiagnostic(
                    true,
                    "@1CustomerId",
                    ["customer_id"],
                    "customer_id"));
    }

    /// <summary>NameMappingsで列の名前途中にアットマークを指定した場合はエラーを診断します。</summary>
    [Fact]
    public void NameMappingsで列の名前途中にアットマークを指定した場合はエラーを診断します()
    {
        GeneratedCodeInspection
            .GenerateDiagnostics(
                DefinedNamesWithoutCollisionsExcelFilePath,
                options => options.NameMappings["sales_detail.customer_id"] = "Customer@Id")
            .Should().ContainEquivalentOf(
                new CodeGenerationDiagnostic(
                    true,
                    "Customer@Id",
                    ["customer_id"],
                    "customer_id"));
    }

    /// <summary>NameMappingsで列にCSharp予約語を指定した場合は変換せずエラーを診断します。</summary>
    /// <param name="keyword">列名の割り当てに指定するC#予約語。</param>
    [Theory]
    [InlineData("class")]
    [InlineData("struct")]
    [InlineData("enum")]
    [InlineData("interface")]
    [InlineData("namespace")]
    [InlineData("public")]
    [InlineData("int")]
    [InlineData("void")]
    [InlineData("if")]
    [InlineData("return")]
    [InlineData("new")]
    [InlineData("using")]
    [InlineData("null")]
    [InlineData("true")]
    [InlineData("abstract")]
    [InlineData("as")]
    [InlineData("base")]
    [InlineData("bool")]
    [InlineData("break")]
    [InlineData("byte")]
    [InlineData("case")]
    [InlineData("catch")]
    [InlineData("char")]
    [InlineData("checked")]
    [InlineData("const")]
    [InlineData("continue")]
    [InlineData("decimal")]
    [InlineData("default")]
    [InlineData("delegate")]
    [InlineData("do")]
    [InlineData("double")]
    [InlineData("else")]
    [InlineData("event")]
    [InlineData("explicit")]
    [InlineData("extern")]
    [InlineData("false")]
    [InlineData("finally")]
    [InlineData("fixed")]
    [InlineData("float")]
    [InlineData("for")]
    [InlineData("foreach")]
    [InlineData("goto")]
    [InlineData("implicit")]
    [InlineData("in")]
    [InlineData("internal")]
    [InlineData("is")]
    [InlineData("lock")]
    [InlineData("long")]
    [InlineData("object")]
    [InlineData("operator")]
    [InlineData("out")]
    [InlineData("override")]
    [InlineData("params")]
    [InlineData("private")]
    [InlineData("protected")]
    [InlineData("readonly")]
    [InlineData("ref")]
    [InlineData("sbyte")]
    [InlineData("sealed")]
    [InlineData("short")]
    [InlineData("sizeof")]
    [InlineData("stackalloc")]
    [InlineData("static")]
    [InlineData("string")]
    [InlineData("switch")]
    [InlineData("this")]
    [InlineData("throw")]
    [InlineData("try")]
    [InlineData("typeof")]
    [InlineData("uint")]
    [InlineData("ulong")]
    [InlineData("unchecked")]
    [InlineData("unsafe")]
    [InlineData("ushort")]
    [InlineData("virtual")]
    [InlineData("volatile")]
    [InlineData("while")]
    public void NameMappingsで列にCSharp予約語を指定した場合は変換せずエラーを診断します(string keyword)
    {
        GeneratedCodeInspection
            .GenerateDiagnostics(
                DefinedNamesWithoutCollisionsExcelFilePath,
                options => options.NameMappings["sales_detail.customer_id"] = keyword)
            .Should().ContainEquivalentOf(
                new CodeGenerationDiagnostic(
                    true,
                    keyword,
                    ["customer_id"],
                    "customer_id"));
    }
}
