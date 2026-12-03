using AwesomeAssertions;
using Marimo.SpreadsheetAsData.CodeGeneration.Test.テスト補助;
using Xunit;

namespace Marimo.SpreadsheetAsData.CodeGeneration.Test;

/// <summary>Excelブックから生成されるC#ソース、診断、および生成コードの公開契約を検証します。</summary>
public sealed partial class WorkbookWrapperGeneratorのテスト : IDisposable
{
    /// <summary>Book、Sheet、Tableの基本構造を確認する生成元です。</summary>
    const string BasicStructureExcelFilePath = @"TestData\コード生成\BasicStructure.xlsx";

    /// <summary>複数の型を含むコードを同じ設定で生成するケースの入力です。</summary>
    const string IntegratedExcelFilePath = @"TestData\コード生成\統合.xlsx";

    /// <summary>ブックとシートの定義名を持ち、生成メンバー名が衝突しない入力です。</summary>
    const string DefinedNamesExcelFilePath = @"TestData\コード生成\衝突なし\定義名.xlsx";

    /// <summary>生成元の変更や保存を検証する一時ファイルを管理します。</summary>
    readonly TemporaryExcelFiles temporaryFiles = new();

    /// <summary>テストで確保したファイルを片付けます。</summary>
    public void Dispose() => temporaryFiles.Dispose();

    /// <summary>指定した名前空間へすべての型を生成します。</summary>
    [Fact]
    public void 指定した名前空間へすべての型を生成します()
    {
        var generatedTypes =
            GeneratedCodeInspection.CompileAssembly(
                IntegratedExcelFilePath,
                options => options.Namespace = "Generated.Custom")
                .DefinedTypes
                .ToArray();

        generatedTypes
            .Should().NotBeEmpty();

        generatedTypes
            .Should().OnlyContain(it => it.Namespace == "Generated.Custom");
    }

    /// <summary>基本的なExcelファイルからコンパイルできるソースを生成します。</summary>
    [Fact]
    public void 基本的なExcelファイルからコンパイルできるソースを生成します()
    {
        GeneratedCodeInspection.CompileAssembly(IntegratedExcelFilePath)
            .Should().NotBeNull();
    }

    /// <summary>同じExcelファイルと設定から同じ生成結果を返します。</summary>
    [Fact]
    public void 同じExcelファイルと設定から同じ生成結果を返します()
    {
        GeneratedCodeInspection
            .GenerateSources(IntegratedExcelFilePath)
            .Should().Equal(GeneratedCodeInspection.GenerateSources(
                    IntegratedExcelFilePath));
    }

    /// <summary>正常なExcelファイルではエラー診断を返しません。</summary>
    [Fact]
    public void 正常なExcelファイルではエラー診断を返しません()
    {
        GeneratedCodeInspection
            .GenerateDiagnostics(IntegratedExcelFilePath)
            .Should().BeEmpty();
    }
}
