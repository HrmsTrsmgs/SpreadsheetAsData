using System.Text;
using AwesomeAssertions;
using AwesomeAssertions.Execution;
using Marimo.SpreadsheetAsData.CodeGeneration.Test.テスト補助;
using Xunit;

namespace Marimo.SpreadsheetAsData.CodeGeneration.Test;

/// <summary>Pages出力の再生成、危険な出力先の拒否、生成失敗時の既存ファイルの保全を検証します。</summary>
public sealed class GitHubPages生成スクリプトのテスト : IDisposable
{
    /// <summary>Pagesが参照する文書を持つ、テストごとに分離した入力です。</summary>
    readonly 一時スクリプトリポジトリ repository = ArrangePagesRepository();

    /// <summary>生成物を含む一時リポジトリを後片付けします。</summary>
    public void Dispose() => repository.Dispose();

    /// <summary>末尾の区切り文字の有無によらずリポジトリルートへの出力を指定を内容変更前に拒否します。</summary>
    /// <param name="withTrailingSeparator">出力先の末尾にディレクトリ区切りを付けるかどうか。</param>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task 末尾の区切り文字の有無によらずリポジトリルートへの出力を内容変更前に拒否します(bool withTrailingSeparator)
    {
        var markerPath = ArrangeExistingFile(repository.DirectoryPath, "keep.txt", "keep");

        var outputPath =
            withTrailingSeparator
                ? repository.DirectoryPath + Path.DirectorySeparatorChar
                : repository.DirectoryPath;
        var tested = await repository.RunPagesWithOutputPath(outputPath);

        using var scope = new AssertionScope();
        tested.ExitCode.Should().NotBe(0);
        tested.Output.Should().Contain("OutputPath");
        File.Exists(markerPath).Should().BeTrue();
        if (File.Exists(markerPath))
        {
            File.ReadAllText(markerPath).Should().Be("keep");
        }
    }

    /// <summary>出力先の上書きを拒否し、指定先の既存ファイルを保全します。</summary>
    [Fact]
    public async Task 出力先の上書きを拒否して指定先の既存ファイルを保全します()
    {
        var outputPath = Path.Combine(repository.DirectoryPath, "existing-content");
        var markerPath = ArrangeExistingFile(outputPath, "keep.txt", "keep");

        var tested = await repository.RunPagesWithOutputPath(outputPath);

        using var scope = new AssertionScope();
        tested.ExitCode.Should().NotBe(0, tested.Output);
        File.Exists(markerPath).Should().BeTrue();
        if (File.Exists(markerPath))
        {
            File.ReadAllText(markerPath).Should().Be("keep");
        }
    }

    /// <summary>ドキュメント生成でdotnetが失敗した場合は既存の出力を残して原因を報告します。</summary>
    [Fact]
    public async Task ドキュメント生成でdotnetが失敗した場合は既存の出力を残して原因を報告します()
    {
        var outputPath = PagesOutputPath(repository);
        var markerPath = ArrangeExistingFile(outputPath, "keep.txt", "keep");

        var tested = await repository.RunPages(dotnetExitCode: 17);

        tested.ExitCode.Should().NotBe(0);
        tested.Output.Should().Contain("dotnet tool restore failed with exit code 17");
        File.ReadAllText(markerPath).Should().Be("keep");
    }

    /// <summary>生成物用の出力先は既存内容を置き換えて再生成できます。</summary>
    [Fact]
    public async Task 生成物用の出力先は既存内容を置き換えて再生成できます()
    {
        var outputPath = PagesOutputPath(repository);
        var stalePath = ArrangeExistingFile(outputPath, "stale.txt", "old");

        var tested = await repository.RunPages();

        tested.ExitCode.Should().Be(0, tested.Output);
        File.ReadAllText(Path.Combine(outputPath, "api", "csharp", "index.html"))
            .Should().Be("api");
        File.Exists(stalePath).Should().BeFalse();
    }

    /// <summary>Pagesが参照する文書を用意した、テスト専用の一時リポジトリを作ります。</summary>
    /// <returns>呼び出し側で破棄するリポジトリ。</returns>
    static 一時スクリプトリポジトリ ArrangePagesRepository()
    {
        var repository = new 一時スクリプトリポジトリ();
        try
        {
            repository.AddPagesContent();
            return repository;
        }
        catch
        {
            repository.Dispose();
            throw;
        }
    }

    /// <summary>生成物を置き換えるケースで使う標準の出力先を返します。</summary>
    /// <param name="repository">対象の一時リポジトリ。</param>
    /// <returns>一時リポジトリ内のPages出力先。</returns>
    static string PagesOutputPath(一時スクリプトリポジトリ repository) =>
        Path.Combine(repository.DirectoryPath, "artifacts", "github-pages");

    /// <summary>スクリプト実行前から出力先にあるファイルを用意します。</summary>
    /// <param name="directory">ファイルを置くディレクトリ。</param>
    /// <param name="fileName">既存ファイルの名前。</param>
    /// <param name="content">既存ファイルの内容。</param>
    /// <returns>実行後の状態を確認するためのファイルパス。</returns>
    static string ArrangeExistingFile(string directory, string fileName, string content)
    {
        Directory.CreateDirectory(directory);
        var path = Path.Combine(directory, fileName);
        File.WriteAllText(path, content);
        return path;
    }
}

/// <summary>正規化の対象として指定したファイルだけが変更されることを検証します。</summary>
public sealed class 変更ファイル正規化スクリプトのテスト : IDisposable
{
    /// <summary>テストに使うファイルとスクリプトを分離した作業先です。</summary>
    readonly 一時スクリプトリポジトリ repository = new();

    /// <summary>一時リポジトリに作成したファイルを片付けます。</summary>
    public void Dispose() => repository.Dispose();

    /// <summary>指定したファイルだけを正規化します。</summary>
    [Fact]
    public async Task 指定したファイルだけを正規化します()
    {
        var selectedPath = ArrangeTextFile("Selected [notes].md", "selected \n");
        var unrelatedPath = ArrangeTextFile("Unrelated.md", "unrelated \n");

        var tested = await repository.RunNormalizer("Selected [notes].md");

        using var scope = new AssertionScope();
        tested.ExitCode.Should().Be(0, tested.Output);
        File.ReadAllText(selectedPath).Should().Be("selected\r\n");
        File.ReadAllText(unrelatedPath).Should().Be("unrelated \n");
    }


    /// <summary>対象を指定しなければファイルを変更しません。</summary>
    [Fact]
    public async Task 対象を指定しなければファイルを変更しません()
    {
        var filePath = ArrangeTextFile("Unrelated.md", "unrelated \n");

        var tested = await repository.RunNormalizer();

        using var scope = new AssertionScope();
        tested.ExitCode.Should().NotBe(0);
        tested.Output.Should().Contain("Use -Path");
        File.ReadAllText(filePath).Should().Be("unrelated \n");
    }

    /// <summary>BOMなしのCSharpファイルにUTF8のBOMを付加します。</summary>
    [Fact]
    public async Task BOMなしのCSharpファイルにUTF8のBOMを付加します()
    {
        var filePath = ArrangeTextFile("Sample.cs", "class Sample {}\n", withBom: false);

        (await repository.RunNormalizer("Sample.cs")).ExitCode.Should().Be(0);

        File.ReadAllBytes(filePath).Take(3).Should().Equal(0xEF, 0xBB, 0xBF);
    }

    /// <summary>MarkdownファイルからUTF8のBOMを除きます。</summary>
    [Fact]
    public async Task MarkdownファイルからUTF8のBOMを除きます()
    {
        var filePath = ArrangeTextFile("notes.md", "text\n", withBom: true);

        (await repository.RunNormalizer("notes.md")).ExitCode.Should().Be(0);

        File.ReadAllBytes(filePath).Take(3).Should().Equal("tex"u8.ToArray());
    }

    /// <summary>末尾の空白だけの行を最初の正規化で除きます。</summary>
    [Fact]
    public async Task 末尾の空白だけの行を一回で除きます()
    {
        var filePath = ArrangeTextFile("notes.md", "first\n \t\nlast\n \t\n");

        (await repository.RunNormalizer("notes.md")).ExitCode.Should().Be(0);

        File.ReadAllText(filePath).Should().Be("first\r\n\r\nlast\r\n");
    }

    /// <summary>Shift_JISで書かれたRubyテストのバイトを保持します。</summary>
    [Fact]
    public async Task Shift_JISのRubyテストを保存したままUTF8ファイルを正規化します()
    {
        const string shiftJisPath = "ruby/spec/work_book_Shift_JIS_spec.rb";
        byte[] shiftJisText = [.. "# coding:Shift_JIS\n# "u8, 0x82, 0xA0, 0x0A];
        var filePath = ArrangeForShift_JISのRubyテストを保存したままUTF8ファイルを正規化します(shiftJisPath, shiftJisText);
        var notesPath = ArrangeTextFile("notes.md", "日本語 \n");

        var tested = await repository.RunNormalizer(shiftJisPath, "notes.md");

        using var scope = new AssertionScope();
        tested.ExitCode.Should().Be(0, tested.Output);
        File.ReadAllBytes(filePath).Should().Equal(shiftJisText);
        File.ReadAllText(notesPath).Should().Be("日本語\r\n");
    }

    /// <summary>Ruby specの相対パスに、検証する既存バイト列を配置します。</summary>
    string ArrangeForShift_JISのRubyテストを保存したままUTF8ファイルを正規化します(string relativePath, byte[] content)
    {
        var filePath = Path.Combine(repository.DirectoryPath, relativePath);
        Directory.CreateDirectory(Path.GetDirectoryName(filePath.AsSpan()).ToString());
        File.WriteAllBytes(filePath, content);
        return filePath;
    }

    /// <summary>正規化済みのファイルは再実行しても変わりません。</summary>
    [Fact]
    public async Task 正規化済みのファイルは再実行しても変わりません()
    {
        var filePath = ArrangeTextFile("Sample.cs", "class Sample {}\n");
        (await repository.RunNormalizer("Sample.cs")).ExitCode.Should().Be(0);
        var normalized = File.ReadAllBytes(filePath);

        (await repository.RunNormalizer("Sample.cs")).ExitCode.Should().Be(0);

        normalized.Take(3).Should().Equal(0xEF, 0xBB, 0xBF);
        File.ReadAllBytes(filePath).Should().Equal(normalized);
    }

    /// <summary>指定したUTF-8の入力ファイルを一時リポジトリに配置します。</summary>
    string ArrangeTextFile(string fileName, string content, bool withBom = false)
    {
        var filePath = Path.Combine(repository.DirectoryPath, fileName);
        File.WriteAllText(filePath, content, new UTF8Encoding(withBom));
        return filePath;
    }
}

/// <summary>開発環境の前提検査と依存の復元順序を確認します。</summary>
public sealed class 開発環境初期化スクリプトのテスト : IDisposable
{
    /// <summary>テストに使うファイルとスクリプトを分離した作業先です。</summary>
    readonly 一時スクリプトリポジトリ repository = new();

    /// <summary>一時リポジトリに作成したファイルを片付けます。</summary>
    public void Dispose() => repository.Dispose();

    /// <summary>前提検査の終了コードを返し、依存の復元には進みません。</summary>
    [Fact]
    public async Task 前提検査が失敗した場合は復元せず同じ終了コードを返します()
    {

        var tested = await repository.RunEnvironmentInitialization(checkExitCode: 17);

        tested.ExitCode.Should().Be(17, tested.Output);
        tested.Output.Should().NotContain("dotnet ").And.NotContain("development environment is ready");
    }

    /// <summary>前提検査の成功後、ツールとソリューションをこの順序で復元します。</summary>
    [Fact]
    public async Task 前提検査に成功した場合はツールとソリューションを順に復元します()
    {
        var solution = Path.Combine(repository.DirectoryPath, "CSharp", "SpreadsheetAsData.slnx");

        var tested = await repository.RunEnvironmentInitialization(checkExitCode: 0);

        tested.ExitCode.Should().Be(0, tested.Output);
        tested.Output.Split(["\r\n", "\n"], StringSplitOptions.RemoveEmptyEntries)
            .Should().ContainInOrder(
                "dotnet tool restore",
                $"dotnet restore {solution}",
                "SpreadsheetAsData development environment is ready.");
    }
}

/// <summary>開発スクリプトを実リポジトリから隔離して実行する一時ディレクトリを用意します。</summary>
sealed class 一時スクリプトリポジトリ : IDisposable
{
    /// <summary>このテストのスクリプトと入出力を配置する一時ルートです。</summary>
    internal string DirectoryPath { get; } =
        Path.Combine(
            Path.GetTempPath(), "SpreadsheetAsData.Tests", Guid.NewGuid().ToString("N"));

    /// <summary>開発スクリプトを実リポジトリから隔離して実行する一時ディレクトリを用意します。</summary>
    internal 一時スクリプトリポジトリ() =>
        Directory.CreateDirectory(Path.Combine(DirectoryPath, "scripts"));

    /// <summary>Pages生成スクリプトが参照する文書とサイトの入力を準備します。</summary>
    internal void AddPagesContent()
    {
        var docsPath = Path.Combine(DirectoryPath, "docs", "api", "csharp");
        var sitePath = Path.Combine(docsPath, "_site");
        Directory.CreateDirectory(sitePath);
        File.WriteAllText(Path.Combine(docsPath, "docfx.json"), "{}");
        File.WriteAllText(Path.Combine(sitePath, "index.html"), "api");
    }

    /// <summary>固定出力先でPages生成スクリプトを実行します。</summary>
    /// <param name="dotnetExitCode">dotnetの代役が返す終了コード。</param>
    /// <returns>スクリプトの終了コードと出力。</returns>
    internal Task<PowerShell実行結果> RunPages(int dotnetExitCode = 0) =>
        RunPages(arguments: "", dotnetExitCode);

    /// <summary>出力先を上書きしようとした場合のPages生成スクリプトの結果を返します。</summary>
    /// <param name="outputPath">出力先として指定するパス。</param>
    /// <returns>スクリプトの終了コードと出力。</returns>
    internal Task<PowerShell実行結果> RunPagesWithOutputPath(string outputPath) =>
        RunPages($"-OutputPath '{PowerShellLiteral(outputPath)}'", dotnetExitCode: 0);

    /// <summary>DocFXの補助とdotnetの代役を用意してPages生成スクリプトを実行します。</summary>
    /// <param name="arguments">Pages生成スクリプトに渡す引数。</param>
    /// <param name="dotnetExitCode">dotnetの代役が返す終了コード。</param>
    /// <returns>スクリプトの終了コードと出力。</returns>
    Task<PowerShell実行結果> RunPages(string arguments, int dotnetExitCode)
    {
        CopyScript("Invoke-Dotnet.ps1");
        CopyScript("Invoke-CSharpApiDocs.ps1");
        return Run(
            "build-github-pages.ps1",
            arguments,
            $"function dotnet {{ $global:LASTEXITCODE = {dotnetExitCode} }}");
    }

    /// <summary>前提検査とdotnetを代役に切り替え、開発環境の初期化スクリプトを実行します。</summary>
    /// <param name="checkExitCode">前提検査の代役が返す終了コード。</param>
    /// <returns>初期化スクリプトの終了コードと実行した復元コマンド。</returns>
    internal Task<PowerShell実行結果> RunEnvironmentInitialization(int checkExitCode)
    {
        CopyScript("Invoke-Dotnet.ps1");
        File.WriteAllText(
            Path.Combine(DirectoryPath, "scripts", "Test-DevelopmentEnvironment.ps1"),
            $"exit {checkExitCode}");

        return Run(
            "Initialize-DevelopmentEnvironment.ps1",
            arguments: "",
            """
            function dotnet {
                Write-Output ("dotnet " + ($args -join " "))
                $global:LASTEXITCODE = 0
            }
            """);
    }

    /// <summary>指定ファイルを対象に正規化スクリプトを実行します。</summary>
    internal Task<PowerShell実行結果> RunNormalizer(params string[] paths)
    {
        var quotedPaths = paths.Select(path => $"'{PowerShellLiteral(path)}'");
        var arguments = paths.Length == 0 ? "" : $"-Path @({string.Join(", ", quotedPaths)})";
        return Run("Normalize-ChangedTextFiles.ps1", arguments);
    }

    /// <summary>テスト用ディレクトリと、そこに生成したファイルを削除します。</summary>
    public void Dispose()
    {
        if (Directory.Exists(DirectoryPath))
        {
            Directory.Delete(DirectoryPath, true);
        }
    }

    /// <summary>一時リポジトリでPowerShellを実行し、終了コードと出力を検証用に返します。</summary>
    async Task<PowerShell実行結果> Run(string fileName, string arguments, string setup = "")
    {
        var scriptPath = CopyScript(fileName);
        var runnerPath = Path.Combine(DirectoryPath, "Run.ps1");
        File.WriteAllText(
            runnerPath,
            $"$ErrorActionPreference = 'Stop'\n{setup}\n& '{PowerShellLiteral(scriptPath)}' {arguments}\nexit $LASTEXITCODE\n");
        return await PowerShell実行結果.RunAsync(runnerPath, DirectoryPath);
    }

    /// <summary>対象の開発スクリプトをテスト用リポジトリに配置します。</summary>
    string CopyScript(string fileName)
    {
        var scriptPath = Path.Combine(DirectoryPath, "scripts", fileName);
        File.Copy(
            Path.GetFullPath(Path.Combine(
                AppContext.BaseDirectory, "..", "..", "..", "..", "..", "scripts", fileName)),
            scriptPath,
            true);
        return scriptPath;
    }

    /// <summary>パスをPowerShellの単一引用符付き文字列に埋め込めるよう引用符をエスケープします。</summary>
    static string PowerShellLiteral(string path) => path.Replace("'", "''");
}
