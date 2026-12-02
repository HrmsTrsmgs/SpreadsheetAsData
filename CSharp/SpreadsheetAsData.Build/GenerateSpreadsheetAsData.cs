using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using Marimo.SpreadsheetAsData.CodeGeneration;
using Microsoft.Build.Framework;
using Microsoft.Build.Utilities;

namespace Marimo.SpreadsheetAsData.Build;

/// <summary>
/// MSBuildのSpreadsheetAsData項目から、ブックを型付きで読み書きするC#ソースを生成します。
/// </summary>
public sealed class GenerateSpreadsheetAsData : Microsoft.Build.Utilities.Task
{
    /// <summary>
    /// コード生成対象のExcelファイルを取得または設定します。
    /// 各項目のNamespaceメタデータで、RootNamespaceとは異なる生成先を指定できます。
    /// </summary>
    [Required]
    public ITaskItem[] ExcelFiles { get; set; } = [];

    /// <summary>
    /// 対象プロジェクトのディレクトリを取得または設定します。
    /// </summary>
    [Required]
    public string ProjectDirectory { get; set; } = "";

    /// <summary>
    /// 対象プロジェクトの既定名前空間を取得または設定します。
    /// </summary>
    public string RootNamespace { get; set; } = "";

    /// <summary>
    /// 生成ファイルの更新判定に使う中間出力ディレクトリを取得または設定します。
    /// </summary>
    [Required]
    public string IntermediateOutputPath { get; set; } = "";

    /// <summary>
    /// 生成したC#ソースファイルを取得します。
    /// </summary>
    [Output]
    public ITaskItem[] GeneratedFiles { get; set; } = [];

    /// <summary>
    /// 対象ExcelファイルからC#ソースを生成します。
    /// </summary>
    public override bool Execute()
    {
        var generatedFiles = new List<ITaskItem>();

        foreach (var excelFile in ExcelFiles)
        {
            Generate(excelFile, generatedFiles);
        }

        GeneratedFiles = [.. generatedFiles];

        return !Log.HasLoggedErrors;
    }

    /// <summary>Excel項目を一つ処理し、コンパイル対象に含める生成ファイルを結果に追加します。</summary>
    void Generate(
        ITaskItem excelFile,
        List<ITaskItem> generatedFiles)
    {
        var excelFilePath = FullPath(excelFile);
        var targetPath = excelFile.GetMetadata("TargetPath");
        var runtimeWorkbookPath = string.IsNullOrEmpty(targetPath)
            ? Path.GetRelativePath(ProjectDirectory, excelFilePath)
            : targetPath;
        var outputFilePath = OutputFilePath(excelFilePath);

        generatedFiles.Add(GeneratedFileItem(excelFilePath, outputFilePath));

        try
        {
            var dictionaryFilePath = DictionaryFilePath(excelFilePath);
            var generatedNamespace = GeneratedNamespace(excelFile);
            var fingerprint = Fingerprint(excelFilePath, dictionaryFilePath, generatedNamespace, runtimeWorkbookPath);

            var stampFilePath = StampFilePath(runtimeWorkbookPath, outputFilePath);

            if (IsUpToDate(outputFilePath, stampFilePath, fingerprint))
            {
                return;
            }

            var nameMappings = LoadNameMappings(dictionaryFilePath, excelFilePath);

            void ConfigureOptions(CodeGenerationOptions options)
            {
                options.Namespace = generatedNamespace;
                options.NameMappings = nameMappings;
                options.RuntimeWorkbookPath = runtimeWorkbookPath;
            }

            if (Log.HasLoggedErrors)
            {
                return;
            }

            foreach (var diagnostic in
                WorkbookWrapperGenerator.GenerateDiagnostics(
                    excelFilePath,
                    ConfigureOptions))
            {
                LogDiagnostic(excelFilePath, diagnostic);
            }

            if (Log.HasLoggedErrors)
            {
                return;
            }

            var sources =
                WorkbookWrapperGenerator.GenerateSources(
                    excelFilePath,
                    ConfigureOptions);

            // どちらも生成ファイル名を持つ絶対パスなので、親ディレクトリがあります。
            Directory.CreateDirectory(Path.GetDirectoryName(outputFilePath)!);
            Directory.CreateDirectory(Path.GetDirectoryName(stampFilePath)!);
            var source = sources.Single();
            WriteIfChanged(outputFilePath, source);
            WriteIfChanged(stampFilePath, StampContent(fingerprint, source));
        }
        catch (Exception exception)
        {
            LogError("SASD999", excelFilePath,
                $"SpreadsheetAsData のコード生成に失敗しました。{exception.Message}");
        }
    }

    /// <summary>
    /// 項目ごとの指定を優先し、未指定ならプロジェクトの既定名前空間を使用します。
    /// </summary>
    string GeneratedNamespace(ITaskItem excelFile)
    {
        var itemNamespace = excelFile.GetMetadata("Namespace");
        return !string.IsNullOrEmpty(itemNamespace)
            ? itemNamespace
        : !string.IsNullOrEmpty(RootNamespace)
            ? RootNamespace
        : "Generated";
    }

    /// <summary>辞書を読み込みます。辞書の指定がなければ空の対応表を使います。</summary>
    Dictionary<string, string> LoadNameMappings(
        string? dictionaryFilePath,
        string excelFilePath)
    {
        if (dictionaryFilePath is null)
        {
            return [];
        }

        try
        {
            return JsonSerializer.Deserialize<Dictionary<string, string>>(
                File.ReadAllText(dictionaryFilePath))
                ?? [];
        }
        catch (Exception exception) when (exception is JsonException or NotSupportedException)
        {
            LogError("SASDJSON", dictionaryFilePath,
                $"SpreadsheetAsData の識別子名変換辞書を読み込めません。対象Excel: {excelFilePath}。{exception.Message}");

            return [];
        }
    }

    /// <summary>生成器の診断を入力ブックに関連付けてMSBuildへ通知します。</summary>
    void LogDiagnostic(
        string excelFilePath,
        CodeGenerationDiagnostic diagnostic)
    {
        var message =
            $"SpreadsheetAsData のコード生成診断: 生成名 '{diagnostic.GeneratedName}'、元名 '{string.Join(", ", diagnostic.SourceNames)}'"
            + (diagnostic.InvalidSourceName is null
                ? ""
                : $"、無効な元名 '{diagnostic.InvalidSourceName}'");

        if (diagnostic.IsError)
        {
            LogError("SASD001", excelFilePath, message);
        }
        else
        {
            Log.LogWarning(
                subcategory: null,
                warningCode: "SASD001",
                helpKeyword: null,
                file: excelFilePath,
                lineNumber: 0,
                columnNumber: 0,
                endLineNumber: 0,
                endColumnNumber: 0,
                message: message);
        }
    }

    /// <summary>
    /// Excelまたは辞書ファイルに対応するエラーを、ソース上の行番号を持たない診断として報告します。
    /// </summary>
    void LogError(string code, string filePath, string message) =>
        Log.LogError(
            subcategory: null,
            errorCode: code,
            helpKeyword: null,
            file: filePath,
            lineNumber: 0,
            columnNumber: 0,
            endLineNumber: 0,
            endColumnNumber: 0,
            message: message);

    /// <summary>入力ブックに対応する名前辞書を探索します。</summary>
    string? DictionaryFilePath(string excelFilePath)
    {
        var sameDirectoryDictionaryPath = Path.ChangeExtension(excelFilePath, "spreadsheetasdata.json");

        if (File.Exists(sameDirectoryDictionaryPath))
        {
            return sameDirectoryDictionaryPath;
        }

        var projectDirectoryDictionaryPath =
            Path.Combine(
                ProjectDirectory,
                Path.GetFileName(sameDirectoryDictionaryPath));

        return File.Exists(projectDirectoryDictionaryPath)
            ? projectDirectoryDictionaryPath
            : null;
    }

    /// <summary>生成元と生成設定をまとめ、前回の出力を再利用できるか判断するための値を作ります。</summary>
    static string Fingerprint(
        string excelFilePath,
        string? dictionaryFilePath,
        string generatedNamespace,
        string runtimeWorkbookPath) =>
        string.Join(
            Environment.NewLine,
            [
                typeof(WorkbookWrapperGenerator).Assembly.GetName().Version?.ToString() ?? "",
                generatedNamespace,
                runtimeWorkbookPath,
                excelFilePath,
                FileFingerprint(excelFilePath),
                dictionaryFilePath ?? "",
                dictionaryFilePath is null
                    ? ""
                    : FileFingerprint(dictionaryFilePath)
            ]);

    /// <summary>更新日時ではなくファイル内容のSHA-256で入力の変更を識別します。</summary>
    static string FileFingerprint(string filePath)
    {
        using var stream = File.OpenRead(filePath);
        return Convert.ToHexString(SHA256.HashData(stream));
    }

    /// <summary>生成条件と、その条件で生成したソースの内容を対応付けるスタンプを作ります。</summary>
    static string StampContent(string fingerprint, string source) =>
        fingerprint + Environment.NewLine + Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(source)));

    /// <summary>生成ファイルの実際の内容と今回の入力が、同じスタンプに対応するかを判定します。</summary>
    static bool IsUpToDate(
        string outputFilePath,
        string stampFilePath,
        string fingerprint) =>
        File.Exists(outputFilePath)
            && File.Exists(stampFilePath)
            && File.ReadAllText(stampFilePath) == StampContent(fingerprint, File.ReadAllText(outputFilePath));

    /// <summary>MSBuild項目の絶対パスを取得します。メタデータがなければプロジェクトの位置を基準に解決します。</summary>
    string FullPath(ITaskItem item)
    {
        var fullPath = item.GetMetadata("FullPath");
        return Path.GetFullPath(
            string.IsNullOrEmpty(fullPath)
                ? Path.Combine(ProjectDirectory, item.ItemSpec)
                : fullPath);
    }

    /// <summary>入力ブックと同じディレクトリに置く生成ソースのパスを返します。</summary>
    static string OutputFilePath(string excelFilePath) =>
        // FullPathで解決したExcelファイルの隣に生成します。ファイルパスには親があります。
        Path.Combine(
            Path.GetDirectoryName(excelFilePath)!,
            $"{Path.GetFileNameWithoutExtension(excelFilePath)}.SpreadsheetAsData.g.cs");

    /// <summary>生成ソースをExcelファイルの子として表示するためのメタデータを設定します。</summary>
    static TaskItem GeneratedFileItem(
        string excelFilePath,
        string outputFilePath)
    {
        var item = new TaskItem(outputFilePath);
        item.SetMetadata("DependentUpon", Path.GetFileName(excelFilePath));
        item.SetMetadata("DesignTimeSharedInput", "true");
        return item;
    }

    /// <summary>
    /// プロジェクト相対のフォルダー構造を保ち、中間出力へ生成ファイルごとのスタンプを置きます。
    /// </summary>
    string StampFilePath(string runtimeWorkbookPath, string outputFilePath) =>
        Path.Combine(
            FullIntermediateOutputPath,
            "SpreadsheetAsData",
            Path.GetDirectoryName(runtimeWorkbookPath) ?? "",
            Path.GetFileName(outputFilePath) + ".stamp");

    /// <summary>プロジェクトの位置を基準に解決した中間生成物のディレクトリです。</summary>
    string FullIntermediateOutputPath =>
        Path.GetFullPath(
            Path.IsPathRooted(IntermediateOutputPath)
                ? IntermediateOutputPath
                : Path.Combine(ProjectDirectory, IntermediateOutputPath));

    /// <summary>内容が変わったときだけ書き込み、同一内容のファイルの更新日時を保ちます。</summary>
    static void WriteIfChanged(
        string path,
        string content)
    {
        if (File.Exists(path) && File.ReadAllText(path) == content)
        {
            return;
        }

        File.WriteAllText(path, content);
    }
}
