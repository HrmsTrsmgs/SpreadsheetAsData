using AwesomeAssertions;
using Marimo.SpreadsheetAsData.CodeGeneration.Test.テスト補助;
using Xunit;

namespace Marimo.SpreadsheetAsData.CodeGeneration.Test;

/// <summary>PowerShellプロセスを開始し、出力を回収して終了できることを検証します。</summary>
public sealed class PowerShell実行結果のテスト : IDisposable
{
    /// <summary>テスト用スクリプトと子プロセスIDを置く一時プロジェクトです。</summary>
    readonly MSBuild連携テストプロジェクト project = MSBuild連携テストプロジェクト.Create();

    /// <summary>実行が終わったテストの一時プロジェクトを削除します。</summary>
    public void Dispose() => project.Dispose();

    /// <summary>PowerShell実行結果は大量の標準出力と標準エラーを回収して終了します。</summary>
    [Fact]
    public async Task PowerShell実行結果は大量の標準出力と標準エラーを回収して終了します()
    {
        var (scriptFilePath, processIdPath) = ArrangeForPowerShell実行結果は大量の標準出力と標準エラーを回収して終了します(
            errorOutputLength: 262144);

        var run = PowerShell実行結果.RunAsync(scriptFilePath, project.DirectoryPath);
        try
        {
            var tested = await run.WaitAsync(TimeSpan.FromSeconds(15), TestContext.Current.CancellationToken);

            tested.ExitCode.Should().Be(0);
            tested.Output.Should().Contain("completed");
            tested.Output.Should().Contain(new string('E', 262144));
        }
        finally
        {
            if (!run.IsCompleted)
            {
                StopScriptProcess(processIdPath);
            }
        }
    }

    /// <summary>標準出力と標準エラーへの書き込みを確認するスクリプトと、停止に使うプロセスIDのパスを用意します。</summary>
    /// <param name="errorOutputLength">標準エラーへ書き込む文字数。</param>
    (string ScriptFilePath, string ProcessIdPath) ArrangeForPowerShell実行結果は大量の標準出力と標準エラーを回収して終了します(
        int errorOutputLength)
    {
        Directory.CreateDirectory(project.DirectoryPath);
        var processIdPath = Path.Combine(project.DirectoryPath, "pwsh.pid");
        var scriptFilePath = Path.Combine(project.DirectoryPath, "LargeOutput.ps1");
        File.WriteAllText(
            scriptFilePath,
            $$"""
            Set-Content -LiteralPath '{{processIdPath.Replace("'", "''")}}' -Value $PID
            [Console]::Error.Write('E' * {{errorOutputLength}})
            [Console]::Out.WriteLine('completed')
            """);
        return (scriptFilePath, processIdPath);
    }

    /// <summary>スクリプトが終了していない場合、そのスクリプトが記録した子プロセスを停止します。</summary>
    static void StopScriptProcess(string processIdPath)
    {
        if (!File.Exists(processIdPath))
        {
            return;
        }

        try
        {
            using var process = System.Diagnostics.Process.GetProcessById(int.Parse(File.ReadAllText(processIdPath)));
            if (!process.HasExited)
            {
                process.Kill(entireProcessTree: true);
            }
        }
        catch (ArgumentException)
        {
            // タイムアウトから後始末までの間に終了しました。
        }
        catch (InvalidOperationException)
        {
            // 停止を試みる間に終了しました。
        }
    }
}

/// <summary>生成ソースから型名や型宣言を取り出すときの順序と構文解析の扱いを検証します。</summary>
public sealed class GeneratedCodeのテスト
{
    /// <summary>TypeNamesは複数の生成ソースに含まれる型名を宣言順に返します。</summary>
    [Fact]
    public void TypeNamesは複数の生成ソースに含まれる型名を宣言順に返します()
    {
        GeneratedCodeInspection
            .SyntaxFrom(
                """
                namespace Generated;

                public class BasicStructureBook
                {
                }

                public class SalesDataSheet
                {
                }
                """,
                "namespace Generated; public class SalesDetailTable { }")
            .TypeNames.Should().Equal("BasicStructureBook", "SalesDataSheet", "SalesDetailTable");
    }

    /// <summary>最初の構文検査で、その時点のソースを参照します。</summary>
    [Fact]
    public void 最初の構文検査でその時点のソースを参照します()
    {
        var sources = new List<string>();
        var tested = GeneratedCodeInspection.SyntaxFrom(sources);
        sources.Add("class SalesDetailTable { }");

        tested.TypeNames.Should().Equal("SalesDetailTable");
    }

    /// <summary>同じ生成結果への型宣言の問い合わせは、一つの構文木を再利用します。</summary>
    [Fact]
    public void 同じ生成結果への型宣言の問い合わせは構文木を再利用します()
    {
        var tested = GeneratedCodeInspection.SyntaxFrom(
            "class Customers { public int Id { get; } } class Products { public int Id { get; } }");
        var customersSyntaxTree = tested.GeneratedType("Customers").Property("Id").SyntaxTree;

        tested.GeneratedType("Products").Property("Id").SyntaxTree.Should().BeSameAs(customersSyntaxTree);
    }

    /// <summary>別の生成結果に同名の型があっても、それぞれの宣言を参照します。</summary>
    [Fact]
    public void 別の生成結果に同名の型があってもそれぞれの宣言を参照します()
    {
        var first = GeneratedCodeInspection.SyntaxFrom("namespace First; class SalesDetailTable { }");
        var second = GeneratedCodeInspection.SyntaxFrom("namespace Second; class SalesDetailTable { }");

        first.GeneratedType("SalesDetailTable").NamespaceName.Should().Be("First");
        second.GeneratedType("SalesDetailTable").NamespaceName.Should().Be("Second");
    }

    /// <summary>指定名の宣言が一意に決まらない場合は例外になります。</summary>
    [Theory]
    [InlineData("Missing")]
    [InlineData("SalesDetailTable")]
    public void 指定名の宣言が一意に決まらない場合は例外になります(string typeName)
    {
        var tested = GeneratedCodeInspection.SyntaxFrom(
            "namespace First; class SalesDetailTable { }",
            "namespace Second; class SalesDetailTable { }");

        var find = () => tested.GeneratedType(typeName);

        find.Should().Throw<InvalidOperationException>();
    }

    /// <summary>GeneratedTypeは指定した名前の生成型を返します。</summary>
    [Fact]
    public void GeneratedTypeは指定した名前の生成型を返します()
    {
        GeneratedCodeInspection
            .SyntaxFrom(
                """
                namespace Generated;

                public class BasicStructureBook
                {
                }

                public class SalesDetailTable
                {
                }
                """)
            .GeneratedType("SalesDetailTable")
            .Name
            .Should().Be("SalesDetailTable");
    }
}

/// <summary>生成型の宣言から取り出した名前とプロパティを検証します。</summary>
public sealed class GeneratedTypeのテスト
{
    /// <summary>Nameは生成型の名前を返します。</summary>
    [Fact]
    public void Nameは生成型の名前を返します()
    {
        GeneratedCodeInspection
            .SyntaxFrom(
                """
                namespace Generated;

                public class SalesDetailTable
                {
                }
                """)
            .GeneratedType("SalesDetailTable")
            .Name
            .Should().Be("SalesDetailTable");
    }

    /// <summary>NamespaceNameは指定した生成型の名前空間を返します。</summary>
    [Fact]
    public void NamespaceNameは指定した生成型の名前空間を返します()
    {
        GeneratedCodeInspection
            .SyntaxFrom(
                """
                namespace Generated.Custom;

                public class SalesDataSheet
                {
                }
                """)
            .GeneratedType("SalesDataSheet")
            .NamespaceName
            .Should().Be("Generated.Custom");
    }

    /// <summary>ToStringは生成型の名前空間付き表示名を返します。</summary>
    [Fact]
    public void ToStringは生成型の名前空間付き表示名を返します()
    {
        GeneratedCodeInspection
            .SyntaxFrom(
                """
                namespace Generated;

                public class SalesDataSheet
                {
                }
                """)
            .GeneratedType("SalesDataSheet")
            .ToString().Should().Be("SalesDataSheet: Generated");
    }

    /// <summary>PropertyNamesは指定した型に含まれるプロパティ名を返します。</summary>
    [Fact]
    public void PropertyNamesは指定した型に含まれるプロパティ名を返します()
    {
        GeneratedCodeInspection
            .SyntaxFrom(
                """
                namespace Generated;

                public class SalesDetail
                {
                    public int CustomerId { get; set; }
                    public double Amount { get; set; }
                }
                """)
            .GeneratedType("SalesDetail")
            .PropertyNames
            .Should().BeEquivalentTo("CustomerId", "Amount");
    }
}
