using Marimo.SpreadsheetAsData;
using static Marimo.SpreadsheetAsData.CodeGeneration.WorkbookWrapperComponents;

namespace Marimo.SpreadsheetAsData.CodeGeneration;

/// <summary>
/// Excelブックから、SpreadsheetAsDataの型付きラッパーコードを生成します。
/// </summary>
public static class WorkbookWrapperGenerator
{
    /// <summary>
    /// 指定したExcelブックからC#ソースコードを生成します。
    /// </summary>
    /// <param name="filePath">生成元のExcelブックのパス。</param>
    /// <param name="configure">コード生成設定を変更する処理。</param>
    /// <returns>生成されたC#ソースコード。</returns>
    public static string[] GenerateSources(
        string filePath,
        Action<CodeGenerationOptions>? configure = null)
    {
        var options = new CodeGenerationOptions();
        configure?.Invoke(options);

        using var book = Workbook.Open(filePath);
        return
        [
            SourceFile(filePath, options, book)
        ];
    }

    /// <summary>
    /// 指定したExcelブックを解析し、コード生成前に検出できる問題を診断します。
    /// </summary>
    /// <param name="filePath">診断対象のExcelブックのパス。</param>
    /// <param name="configure">コード生成設定を変更する処理。</param>
    /// <returns>検出された診断情報。</returns>
    public static CodeGenerationDiagnostic[] GenerateDiagnostics(
        string filePath,
        Action<CodeGenerationOptions>? configure = null)
    {
        var options = new CodeGenerationOptions();
        configure?.Invoke(options);

        using var book = Workbook.Open(filePath);
        return GeneratedNameDiagnostics.Diagnose(filePath, book, options);
    }

    /// <summary>同じブックと設定で診断し、呼び出し側が続行を許した場合だけソースを生成します。</summary>
    /// <param name="filePath">生成対象のExcelブックのパス。</param>
    /// <param name="options">診断と生成に共通の設定。</param>
    /// <param name="shouldGenerate">診断を受け取り、生成を続行する場合にtrueを返す処理。</param>
    /// <returns>生成したソース。呼び出し側が続行しない場合はnull。</returns>
    internal static string? GenerateSourceAfterDiagnostics(
        string filePath,
        CodeGenerationOptions options,
        Func<CodeGenerationDiagnostic[], bool> shouldGenerate)
    {
        using var book = Workbook.Open(filePath);
        var diagnostics = GeneratedNameDiagnostics.Diagnose(filePath, book, options);
        return shouldGenerate(diagnostics) ? SourceFile(filePath, options, book) : null;
    }
}
