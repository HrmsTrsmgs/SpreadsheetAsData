using AwesomeAssertions;
using Marimo.SpreadsheetAsData.CodeGeneration.Test.テスト補助;
using Microsoft.CodeAnalysis;
using Xunit;

namespace Marimo.SpreadsheetAsData.CodeGeneration.Test;

/// <summary>GenerateSpreadsheetAsDataタスクに項目や設定を渡し、生成ソースと診断結果を検証します。</summary>
public sealed class GenerateSpreadsheetAsDataのテスト : IDisposable
{
    /// <summary>Excelと生成物をテストごとに分離する一時プロジェクトです。</summary>
    readonly MSBuild連携テストプロジェクト project = MSBuild連携テストプロジェクト.Create();

    /// <summary>テストで作ったExcelと生成物を片付けます。</summary>
    public void Dispose() => project.Dispose();

    /// <summary>生成されたファイルはnullable有効の利用側で指定の警告をエラーとしてコンパイルできます。</summary>
    /// <param name="diagnosticId">利用側のコンパイルでエラーとして扱う警告のID。</param>
    [Theory]
    [InlineData("CS8669")]
    [InlineData("CS8618")]
    public void 生成されたファイルはnullable有効の利用側で指定の警告をエラーとしてコンパイルできます(string diagnosticId)
    {
        var excelFilePath = project.AddExcel(@"TestData\コード生成\ブックスコープ\定義名.xlsx", "定義名.xlsx");
        var tested = project.Generate(excelFilePath);
        tested.Succeeded.Should().BeTrue();

        var action =
            () => GeneratedSourceCompiler.Compile(
                [tested.SingleGeneratedSource],
                warningsAsErrors: [diagnosticId],
                sourceFilePath: tested.SingleGeneratedFilePath,
                nullableContextOptions: NullableContextOptions.Enable);

        action.Should().NotThrow();
    }

    /// <summary>Excel項目ごとの名前空間で同名の生成型を併用できます。</summary>
    [Fact]
    public void Excel項目ごとの名前空間で同名の生成型を併用できます()
    {
        var orders = project.AddBasicStructureExcel(@"Orders\Master.xlsx");
        var archive = project.AddBasicStructureExcel(@"Archive\Master.xlsx");

        var tested = project.Generate([(orders, "OrdersModel"), (archive, "ArchiveModel")]);

        tested.Succeeded.Should().BeTrue();
        var generatedAssembly =
            GeneratedCodeInspection.AssemblyFrom(
                tested.GeneratedFilePaths.Select(File.ReadAllText));
        generatedAssembly.GetType("OrdersModel.MasterBook").Should().NotBeNull();
        generatedAssembly.GetType("ArchiveModel.MasterBook").Should().NotBeNull();
    }

    /// <summary>Excel項目の名前空間を変更または解除すると生成結果を更新します。</summary>
    [Fact]
    public void Excel項目の名前空間を変更または解除すると生成結果を更新します()
    {
        var excelFilePath = project.AddBasicStructureExcel("BasicStructure.xlsx");
        project.Generate(excelFilePath).Succeeded.Should().BeTrue();

        var tested = project.Generate([(excelFilePath, "UpdatedModel")]);

        tested.Succeeded.Should().BeTrue();
        tested.SingleGeneratedSource.Should().Contain("namespace UpdatedModel;");
        project.Generate(excelFilePath).SingleGeneratedSource.Should().Contain("namespace Generated;");
    }

    /// <summary>別プロジェクトが同じ生成ファイルを更新したときは、元のプロジェクトの設定で生成し直します。</summary>
    [Fact]
    public void 別プロジェクトの生成物を元のプロジェクトのスタンプで再利用しません()
    {
        var first = project;
        using var second = MSBuild連携テストプロジェクト.Create();
        var workbook = first.AddBasicStructureExcel("BasicStructure.xlsx");
        first.Generate([(workbook, "FirstProject")]).SingleGeneratedSource.Should().Contain("namespace FirstProject;");
        second.Generate([(workbook, "SecondProject")]).SingleGeneratedSource.Should().Contain("namespace SecondProject;");

        var tested = first.Generate([(workbook, "FirstProject")]);

        tested.Succeeded.Should().BeTrue();
        GeneratedCodeInspection.SyntaxFrom(tested.SingleGeneratedSource)
            .GeneratedType("BasicStructureBook").NamespaceName.Should().Be("FirstProject");
    }

    /// <summary>SpreadsheetAsData項目からExcelファイルの隣へ生成コードを出力します。</summary>
    [Fact]
    public void SpreadsheetAsData項目からExcelファイルの隣へ生成コードを出力します()
    {
        var excelFilePath = project.AddBasicStructureExcel(@"Schemas\BasicStructure.xlsx");

        var tested = project.Generate(excelFilePath);

        tested.Succeeded.Should().BeTrue();
        tested.Warnings.Should().BeEmpty();
        tested.GeneratedFilePaths.Should().ContainSingle();
        tested.SingleGeneratedFilePath
            .Should().Be(project.GeneratedFilePathFor(@"Schemas\BasicStructure.xlsx"));
        tested.SingleGeneratedSource
            .Should().Contain("public partial class BasicStructureBook : Workbook");
    }

    /// <summary>出力先ファイル名だけが変わっても、生成Bookが開くパスを更新します。</summary>
    [Fact]
    public void Excelの出力先ファイル名を変更すると既定パスを再生成します()
    {
        var excelFilePath = project.AddBasicStructureExcel("BasicStructure.xlsx");
        var initial = project.Generate([(excelFilePath, "")], targetPath: "Linked/Original.xlsx");
        initial.Succeeded.Should().BeTrue();
        initial.SingleGeneratedSource.Should().Contain("Linked/Original.xlsx");

        var tested = project.Generate([(excelFilePath, "")], targetPath: "Linked/Renamed.xlsx");

        tested.Succeeded.Should().BeTrue();
        tested.SingleGeneratedSource.Should().Contain("Linked/Renamed.xlsx").And.NotContain("Linked/Original.xlsx");
    }

    /// <summary>生成コードは元Excelファイルへ紐づくメタデータを返します。</summary>
    [Fact]
    public void 生成コードは元Excelファイルへ紐づくメタデータを返します()
    {
        var excelFilePath = project.AddBasicStructureExcel(@"Schemas\BasicStructure.xlsx");

        var tested = project.Generate(excelFilePath);

        tested.Succeeded.Should().BeTrue();
        tested.SingleGeneratedFile.GetMetadata("DependentUpon")
            .Should().Be("BasicStructure.xlsx");
        tested.SingleGeneratedFile.GetMetadata("DesignTimeSharedInput")
            .Should().Be("true");
    }

    /// <summary>プロジェクト直下の辞書を使用します。</summary>
    [Fact]
    public void プロジェクト直下の辞書を使用します()
    {
        var excelFilePath = project.AddBasicStructureExcel(@"Schemas\BasicStructure.xlsx");
        project.AddProjectDictionaryFor("BasicStructure.xlsx", ArrangeSheetNameDictionary("Sales"));

        var tested = project.Generate(excelFilePath);

        tested.Succeeded.Should().BeTrue();
        AssertGeneratedSheetProperty(tested.SingleGeneratedSource, "Sales", "SalesData");
    }

    /// <summary>Excelファイルと同じディレクトリの辞書をプロジェクト直下の辞書より優先します。</summary>
    [Fact]
    public void Excelファイルと同じディレクトリの辞書をプロジェクト直下の辞書より優先します()
    {
        var excelFilePath = project.AddBasicStructureExcel(@"Schemas\BasicStructure.xlsx");
        project.AddProjectDictionaryFor("BasicStructure.xlsx", ArrangeSheetNameDictionary("ProjectRootSales"));
        project.AddExcelDictionaryFor(@"Schemas\BasicStructure.xlsx", ArrangeSheetNameDictionary("SameDirectorySales"));

        var tested = project.Generate(excelFilePath);

        tested.Succeeded.Should().BeTrue();
        AssertGeneratedSheetProperty(tested.SingleGeneratedSource, "SameDirectorySales", "SalesData", "ProjectRootSales");
    }

    /// <summary>異なるディレクトリにある同名Excelファイルの生成ファイルは衝突しません。</summary>
    [Fact]
    public void 異なるディレクトリにある同名Excelファイルの生成ファイルは衝突しません()
    {
        var orderFilePath = project.AddBasicStructureExcel(@"Orders\Master.xlsx");
        var archiveFilePath = project.AddBasicStructureExcel(@"Archive\Master.xlsx");

        var tested = project.Generate(orderFilePath, archiveFilePath);

        tested.Succeeded.Should().BeTrue();
        tested.GeneratedFilePaths
            .Should().BeEquivalentTo(
                [
                    project.GeneratedFilePathFor(@"Orders\Master.xlsx"),
                    project.GeneratedFilePathFor(@"Archive\Master.xlsx")
                ]);
    }

    /// <summary>辞書を追加変更削除すると生成結果を更新します。</summary>
    [Fact]
    public void 辞書を追加変更削除すると生成結果を更新します()
    {
        var excelFilePath = project.AddBasicStructureExcel(@"Schemas\BasicStructure.xlsx");

        project.Generate(excelFilePath).Succeeded.Should().BeTrue();
        AssertGeneratedSheetProperty(project.GeneratedSourceFor(@"Schemas\BasicStructure.xlsx"), "SalesData");

        var dictionaryFilePath =
            project.AddProjectDictionaryFor("BasicStructure.xlsx", ArrangeSheetNameDictionary("Sales"));

        project.Generate(excelFilePath).Succeeded.Should().BeTrue();
        AssertGeneratedSheetProperty(project.GeneratedSourceFor(@"Schemas\BasicStructure.xlsx"), "Sales", "SalesData");

        File.WriteAllText(dictionaryFilePath, ArrangeSheetNameDictionary("Revenue"));

        project.Generate(excelFilePath).Succeeded.Should().BeTrue();
        AssertGeneratedSheetProperty(project.GeneratedSourceFor(@"Schemas\BasicStructure.xlsx"), "Revenue", "Sales", "SalesData");

        File.Delete(dictionaryFilePath);

        project.Generate(excelFilePath).Succeeded.Should().BeTrue();
        AssertGeneratedSheetProperty(project.GeneratedSourceFor(@"Schemas\BasicStructure.xlsx"), "SalesData", "Sales", "Revenue");
    }

    /// <summary>辞書の適用結果を生成Bookのプロパティ名と型で確かめ、以前の名前が残っていないことを確認します。</summary>
    static void AssertGeneratedSheetProperty(string source, string name, params string[] absentNames)
    {
        var book = GeneratedCodeInspection.SyntaxFrom(source).GeneratedType("BasicStructureBook");

        book.Property(name).Type.ToString().Should().Be($"{name}Sheet");
        book.PropertyNames.Should().NotContain(it => absentNames.Contains(it));
    }

    /// <summary>項目に名前空間の指定がなければ、プロジェクトまたは生成器の既定値を使用します。</summary>
    /// <param name="rootNamespace">プロジェクトの既定名前空間。未指定の場合は空文字列。</param>
    /// <param name="expectedNamespace">生成される名前空間。</param>
    [Theory]
    [InlineData("", "Generated")]
    [InlineData("ProjectModel", "ProjectModel")]
    public void 項目で名前空間を指定しない場合は既定値を使います(string rootNamespace, string expectedNamespace)
    {
        var excelFilePath = project.AddBasicStructureExcel("BasicStructure.xlsx");

        var tested = project.Generate([(excelFilePath, "")], rootNamespace);

        tested.Succeeded.Should().BeTrue();
        tested.SingleGeneratedSource.Should().Contain($"namespace {expectedNamespace};");
    }

    /// <summary>生成名の診断エラーでソースとスタンプの作成を止めます。</summary>
    [Fact]
    public void 生成名の衝突を報告した場合はソースとスタンプを作成しません()
    {
        var excelFilePath = project.AddBasicStructureExcel("BasicStructure.xlsx");
        project.AddProjectDictionaryFor("BasicStructure.xlsx", """{ "SalesData": "Read" }""");

        var tested = project.Generate(excelFilePath);

        tested.Succeeded.Should().BeFalse();
        tested.Errors.Should().ContainSingle().Which.Code.Should().Be("SASD001");
        File.Exists(project.GeneratedFilePathFor("BasicStructure.xlsx")).Should().BeFalse();
        Directory.Exists(Path.Combine(project.DirectoryPath, "obj")).Should().BeFalse();
    }

    /// <summary>不正な辞書JSONでは辞書ファイルを示して失敗します。</summary>
    [Fact]
    public void 不正な辞書JSONでは辞書ファイルを示して失敗します()
    {
        var excelFilePath = project.AddBasicStructureExcel(@"Schemas\BasicStructure.xlsx");
        var dictionaryFilePath =
            project.AddExcelDictionaryFor(
                @"Schemas\BasicStructure.xlsx",
                "{");

        var tested = project.Generate(excelFilePath);

        tested.Succeeded.Should().BeFalse();
        tested.Errors.Should().ContainSingle();
        tested.Errors.Single().File.Should().Be(dictionaryFilePath);
    }

    /// <summary>既定のSalesDataシートを指定した名前へ変換する辞書の内容です。</summary>
    static string ArrangeSheetNameDictionary(string generatedName) =>
        $$"""
        {
          "SalesData": "{{generatedName}}"
        }
        """;
}

/// <summary>利用側のプロジェクトで復元・ビルド・デザイン時ビルド・Cleanが生成ソースをどう扱うかを検証します。</summary>
public sealed class MSBuild連携のテスト : IDisposable
{
    /// <summary>検証する利用側プロジェクトに使う一時ディレクトリです。</summary>
    readonly MSBuild連携テストプロジェクト project = MSBuild連携テストプロジェクト.Create();

    /// <summary>リンクしたExcelを置くケースでだけ使う別プロジェクトです。</summary>
    MSBuild連携テストプロジェクト? externalProject;

    /// <summary>リンク元ファイルのために分離した一時ディレクトリです。</summary>
    MSBuild連携テストプロジェクト ExternalProject => externalProject ??= MSBuild連携テストプロジェクト.Create();

    /// <summary>利用側プロジェクトとリンク元のプロジェクトを片付けます。</summary>
    public void Dispose()
    {
        externalProject?.Dispose();
        project.Dispose();
    }

    /// <summary>パッケージ参照でブックごとに名前空間を分けてコンパイルし利用できます。</summary>
    [Fact]
    public async Task パッケージ参照でブックごとに名前空間を分けてコンパイルし利用できます()
    {
        var scriptFilePath = ArrangeForパッケージ参照でブックごとに名前空間を分けてコンパイルし利用できます(
            "Marimo.SpreadsheetAsData", "ConsumerModel.Current", "ConsumerModel.Archive");

        var tested = await PowerShell実行結果.RunAsync(scriptFilePath, project.DirectoryPath);

        tested.ExitCode.Should().Be(0, tested.Output);
        tested.Output.Should().Contain("current:SalesData").And.Contain("archive:SalesData");
    }

    /// <summary>同名の二つのブックを各名前空間へ生成し、利用側から開くプロジェクトを用意します。</summary>
    string ArrangeForパッケージ参照でブックごとに名前空間を分けてコンパイルし利用できます(
        string packageId, string currentNamespace, string archiveNamespace)
    {
        project.AddBasicStructureExcel("BasicStructure.xlsx");
        project.AddBasicStructureExcel(@"Archive\BasicStructure.xlsx");
        var scriptFilePath =
            project.AddPowerShellPackageReferenceSample(
                packageId,
                """
                Build-AndRunConsumer
                """,
                workbookItems: $$"""
                <SpreadsheetAsData Include="BasicStructure.xlsx" Namespace="{{currentNamespace}}" />
                <SpreadsheetAsData Include="Archive\BasicStructure.xlsx" Namespace="{{archiveNamespace}}" />
                """,
                programSource: $$"""
                using var current = {{currentNamespace}}.BasicStructureBook.Open("BasicStructure.xlsx");
                using var archive = {{archiveNamespace}}.BasicStructureBook.Open("Archive/BasicStructure.xlsx");
                System.Console.WriteLine($"current:{current.SalesData.Name}");
                System.Console.WriteLine($"archive:{archive.SalesData.Name}");
                """);
        return scriptFilePath;
    }

    /// <summary>引数なしの生成Bookは出力先のExcelを開きSaveもそのコピーだけを変更します。</summary>
    [Fact]
    public async Task 引数なしの生成Bookは出力先のExcelを開きSaveもそのコピーだけを変更します()
    {
        var (scriptFilePath, sourcePath, original) = ArrangeFor引数なしの生成Bookは出力先のExcelを開きSaveもそのコピーだけを変更します(
            "Marimo.SpreadsheetAsData", "A1", "Updated");

        var tested = await PowerShell実行結果.RunAsync(scriptFilePath, project.DirectoryPath);

        tested.ExitCode.Should().Be(0, tested.Output);
        tested.Output.Should().Contain("saved:Updated");
        File.ReadAllBytes(sourcePath).Should().Equal(original);
    }

    /// <summary>作業ディレクトリを切り替えて生成Bookを開き、セルを保存して出力先から読み戻す利用側プロジェクトを用意します。</summary>
    (string ScriptFilePath, string SourcePath, byte[] Original) ArrangeFor引数なしの生成Bookは出力先のExcelを開きSaveもそのコピーだけを変更します(
        string packageId, string cellAddress, string updatedValue)
    {
        var sourcePath = project.AddBasicStructureExcel(@"Schemas\BasicStructure.xlsx");
        var original = File.ReadAllBytes(sourcePath);
        var scriptFilePath =
            project.AddPowerShellPackageReferenceSample(
                packageId,
                """
                Build-AndRunConsumer
                """,
                workbookItems: """
                <SpreadsheetAsData Include="Schemas\BasicStructure.xlsx" />
                """,
                programSource: $$"""
                using System;
                using System.IO;
                using ConsumerModel;

                Environment.CurrentDirectory = Path.GetTempPath();
                using (var book = new BasicStructureBook())
                {
                    book.SalesData.Cells["{{cellAddress}}"].Value = "{{updatedValue}}";
                    book.Save();
                }

                using var saved =
                    BasicStructureBook.Open(
                        Path.Combine(AppContext.BaseDirectory, "Schemas", "BasicStructure.xlsx"));
                string value = saved.SalesData.Cells["{{cellAddress}}"].Value;
                Console.WriteLine($"saved:{value}");
                """);
        return (scriptFilePath, sourcePath, original);
    }

    /// <summary>引数なしの生成BookはリンクしたExcelの出力先を開きます。</summary>
    /// <param name="targetPath">Linkより優先するTargetPath。指定しない場合は空文字列。</param>
    /// <param name="copiedPath">出力ディレクトリ内で開けるべきExcelの相対パス。</param>
    [Theory]
    [InlineData("", @"Linked\BasicStructure.xlsx")]
    [InlineData(@"Runtime\Workbook.xlsx", @"Runtime\Workbook.xlsx")]
    public async Task 引数なしの生成BookはリンクしたExcelのコピーを開きます(
        string targetPath,
        string copiedPath)
    {
        var scriptFilePath = ArrangeFor引数なしの生成BookはリンクしたExcelのコピーを開きます(
            "Marimo.SpreadsheetAsData", @"Linked\BasicStructure.xlsx", targetPath, copiedPath);

        var tested = await PowerShell実行結果.RunAsync(scriptFilePath, project.DirectoryPath);

        tested.ExitCode.Should().Be(0, tested.Output);
        tested.Output.Should().Contain("copied:True;sheet:SalesData");
    }

    /// <summary>別プロジェクトのExcelをLinkとTargetPathで登録し、生成Bookと出力先のコピーを確認する利用側プロジェクトを用意します。</summary>
    string ArrangeFor引数なしの生成BookはリンクしたExcelのコピーを開きます(
        string packageId, string link, string targetPath, string copiedPath)
    {
        var sourcePath = ExternalProject.AddBasicStructureExcel("BasicStructure.xlsx");
        var relativePath = Path.GetRelativePath(project.DirectoryPath, sourcePath);
        var scriptFilePath =
            project.AddPowerShellPackageReferenceSample(
                packageId,
                "Build-AndRunConsumer",
                workbookItems: $"""
                <SpreadsheetAsData Include="{relativePath}" Link="{link}" TargetPath="{targetPath}" />
                """,
                programSource: $$"""
                using System;
                using System.IO;
                using ConsumerModel;

                var copied = Path.Combine(AppContext.BaseDirectory, @"{{copiedPath}}");
                using var book = new BasicStructureBook();
                Console.WriteLine($"copied:{File.Exists(copied)};sheet:{book.SalesData.Name}");
                """);
        return scriptFilePath;
    }

    /// <summary>パッケージ参照で生成した型をコンパイルしてExcelを読み書きできます。</summary>
    /// <param name="packageId">一時プロジェクトから参照するNuGetパッケージのID。</param>
    [Theory]
    [InlineData("Marimo.SpreadsheetAsData")]
    [InlineData("Marimo.SpreadsheetAsData.Build")]
    public async Task パッケージ参照で生成した型をコンパイルしてExcelを読み書きできます(string packageId)
    {
        var scriptFilePath = ArrangeForパッケージ参照で生成した型をコンパイルしてExcelを読み書きできます(packageId);

        var tested = await PowerShell実行結果.RunAsync(scriptFilePath, project.DirectoryPath);

        tested.ExitCode.Should().Be(0, tested.Output);
        tested.Output.Should().Contain("SalesData").And.Contain("saved:Updated");
        File.ReadAllLines(Path.Combine(project.DirectoryPath, "References.txt"))
            .Should().Contain("SpreadsheetAsData.dll").And.NotContain("SpreadsheetAsData.Build.dll");
    }

    /// <summary>既定のExcelを登録し、生成した型の読み書きと参照アセンブリを確認するスクリプトを用意します。</summary>
    string ArrangeForパッケージ参照で生成した型をコンパイルしてExcelを読み書きできます(string packageId)
    {
        project.AddBasicStructureExcel("BasicStructure.xlsx");
        var scriptFilePath =
            project.AddPowerShellPackageReferenceSample(packageId,
                """
                Build-AndRunConsumer
                Invoke-MSBuild /t:InspectProject
                """);
        return scriptFilePath;
    }

    /// <summary>OpenXml3を利用するパッケージと併用して生成型からExcelを読み書きできます。</summary>
    /// <param name="packageId">一時プロジェクトから参照するNuGetパッケージのID。</param>
    /// <param name="version">一時プロジェクトで参照するパッケージのバージョン。</param>
    [Theory]
    [InlineData("DocumentFormat.OpenXml", "3.5.1")]
    [InlineData("Marimo.DocumentAsData", "0.3.0")]
    public async Task OpenXml3を利用するパッケージと併用して生成型からExcelを読み書きできます(
        string packageId,
        string version)
    {
        var scriptFilePath = ArrangeForOpenXml3を利用するパッケージと併用して生成型からExcelを読み書きできます(
            "Marimo.SpreadsheetAsData", packageId, version);

        var tested = await PowerShell実行結果.RunAsync(scriptFilePath, project.DirectoryPath);

        tested.ExitCode.Should().Be(0, tested.Output);
        tested.Output.Should().Contain("SalesData").And.Contain("saved:Updated");
    }

    /// <summary>SpreadsheetAsDataと指定されたパッケージを参照する読み書き用プロジェクトを用意します。</summary>
    string ArrangeForOpenXml3を利用するパッケージと併用して生成型からExcelを読み書きできます(
        string spreadsheetPackageId, string otherPackageId, string version)
    {
        project.AddBasicStructureExcel("BasicStructure.xlsx");
        var scriptFilePath =
            project.AddPowerShellPackageReferenceSample(
                spreadsheetPackageId,
                """
                Build-AndRunConsumer
                """,
                packageReferences: $$"""
                <PackageReference Include="{{otherPackageId}}" Version="{{version}}" />
                """);
        return scriptFilePath;
    }

    /// <summary>パッケージ参照のデザイン時ビルドは再生成せずExcelと生成コードを紐づけます。</summary>
    /// <param name="packageId">一時プロジェクトから参照するNuGetパッケージのID。</param>
    [Theory]
    [InlineData("Marimo.SpreadsheetAsData")]
    [InlineData("Marimo.SpreadsheetAsData.Build")]
    public async Task パッケージ参照のデザイン時ビルドは再生成せずExcelと生成コードを紐づけます(string packageId)
    {
        var scriptFilePath = ArrangeForパッケージ参照のデザイン時ビルドは再生成せずExcelと生成コードを紐づけます(
            packageId, contentAfterBuild: "Not an Excel workbook");

        var tested = await PowerShell実行結果.RunAsync(scriptFilePath, project.DirectoryPath);

        tested.ExitCode.Should().Be(0, tested.Output);
        File.ReadAllLines(Path.Combine(project.DirectoryPath, "Compile.txt"))
            .Should().ContainSingle(it => it == "BasicStructure.SpreadsheetAsData.g.cs|BasicStructure.xlsx");
        File.ReadAllLines(Path.Combine(project.DirectoryPath, "Workbooks.txt"))
            .Should().Contain("BasicStructure.xlsx|BasicStructure.SpreadsheetAsData.g.cs");
        File.ReadAllLines(Path.Combine(project.DirectoryPath, "OtherItems.txt"))
            .Should().NotContain(it => it.EndsWith(".SpreadsheetAsData.g.cs"));
        File.ReadAllLines(Path.Combine(project.DirectoryPath, "AvailableItems.txt"))
            .Should().Contain("SpreadsheetAsData");
    }

    /// <summary>通常ビルド後にExcelの内容を置き換え、デザイン時のコンパイルと項目一覧の取得を実行するスクリプトを用意します。</summary>
    string ArrangeForパッケージ参照のデザイン時ビルドは再生成せずExcelと生成コードを紐づけます(
        string packageId, string contentAfterBuild)
    {
        project.AddBasicStructureExcel("BasicStructure.xlsx");
        var scriptFilePath =
            project.AddPowerShellPackageReferenceSample(packageId,
                $$"""
                Invoke-MSBuild /t:Build
                # デザイン時にExcelを再度開いた場合は失敗する入力に置き換えます。
                Set-Content ./BasicStructure.xlsx '{{contentAfterBuild}}'
                Invoke-MSBuild /t:Compile /p:DesignTimeBuild=true /p:SkipCompilerExecution=true
                Invoke-MSBuild /t:InspectProject /p:DesignTimeBuild=true
                """);
        return scriptFilePath;
    }

    /// <summary>パッケージ利用プロジェクトのCleanは元Excelと手書きコードを残して生成ソースを削除します。</summary>
    /// <param name="packageId">一時プロジェクトから参照するNuGetパッケージのID。</param>
    [Theory]
    [InlineData("Marimo.SpreadsheetAsData")]
    [InlineData("Marimo.SpreadsheetAsData.Build")]
    public async Task パッケージ利用プロジェクトのCleanは元Excelと手書きコードを残して生成ソースを削除します(string packageId)
    {
        var (scriptFilePath, excelFilePath, original) = ArrangeForパッケージ利用プロジェクトのCleanは元Excelと手書きコードを残して生成ソースを削除します(packageId);

        var tested = await PowerShell実行結果.RunAsync(scriptFilePath, project.DirectoryPath);

        tested.ExitCode.Should().Be(0, tested.Output);
        File.Exists(project.GeneratedFilePathFor("BasicStructure.xlsx")).Should().BeFalse();
        File.ReadAllBytes(excelFilePath).Should().Equal(original);
        File.Exists(Path.Combine(project.DirectoryPath, "Program.cs")).Should().BeTrue();
    }

    /// <summary>生成ソースを出力した後にCleanを実行するプロジェクトと、比較に使う元のExcelを用意します。</summary>
    (string ScriptFilePath, string ExcelFilePath, byte[] Original) ArrangeForパッケージ利用プロジェクトのCleanは元Excelと手書きコードを残して生成ソースを削除します(string packageId)
    {
        var excelFilePath = project.AddBasicStructureExcel("BasicStructure.xlsx");
        var original = File.ReadAllBytes(excelFilePath);
        var scriptFilePath =
            project.AddPowerShellPackageReferenceSample(packageId,
                """
                Invoke-MSBuild /t:Build
                if (-not (Test-Path ./BasicStructure.SpreadsheetAsData.g.cs)) { throw 'Generation did not run' }
                Invoke-MSBuild /t:Clean
                """);
        return (scriptFilePath, excelFilePath, original);
    }

    /// <summary>パッケージ参照で生成対象から外したExcelの生成コードはCompileに含めません。</summary>
    /// <param name="packageId">一時プロジェクトから参照するNuGetパッケージのID。</param>
    [Theory]
    [InlineData("Marimo.SpreadsheetAsData")]
    [InlineData("Marimo.SpreadsheetAsData.Build")]
    public async Task パッケージ参照で生成対象から外したExcelの生成コードはCompileに含めません(string packageId)
    {
        var scriptFilePath = ArrangeForパッケージ参照で生成対象から外したExcelの生成コードはCompileに含めません(
            packageId, includeWorkbookAfterBuild: false);

        var tested = await PowerShell実行結果.RunAsync(scriptFilePath, project.DirectoryPath);

        tested.ExitCode.Should().Be(0, tested.Output);
        File.Exists(project.GeneratedFilePathFor("BasicStructure.xlsx")).Should().BeTrue();
        File.ReadAllLines(Path.Combine(project.DirectoryPath, "Compile.txt"))
            .Should().NotContain(it => it.StartsWith("BasicStructure.SpreadsheetAsData.g.cs|"));
    }

    /// <summary>ビルド後にExcel項目の登録を切り替え、コンパイル項目を取得するスクリプトを用意します。</summary>
    string ArrangeForパッケージ参照で生成対象から外したExcelの生成コードはCompileに含めません(
        string packageId, bool includeWorkbookAfterBuild)
    {
        project.AddBasicStructureExcel("BasicStructure.xlsx");
        var scriptFilePath =
            project.AddPowerShellPackageReferenceSample(packageId,
                $$"""
                Invoke-MSBuild /t:Build
                Invoke-MSBuild /t:InspectProject /p:IncludeWorkbook={{includeWorkbookAfterBuild.ToString().ToLowerInvariant()}}
                """);
        return scriptFilePath;
    }

    /// <summary>PowerShellからdotnet msbuildでコード生成できます。</summary>
    [Fact]
    public async Task PowerShellからdotnet_msbuildでコード生成できます()
    {
        var scriptFilePath = ArrangeForPowerShellからdotnet_msbuildでコード生成できます();

        var tested =
            await PowerShell実行結果.RunAsync(
                scriptFilePath,
                project.DirectoryPath);

        tested.ExitCode.Should().Be(0, tested.Output);
        project.GeneratedSourceFor("BasicStructure.xlsx")
            .Should().Contain("public partial class BasicStructureBook : Workbook");
    }

    /// <summary>既定のExcelを登録して、PowerShellからコード生成するプロジェクトを用意します。</summary>
    string ArrangeForPowerShellからdotnet_msbuildでコード生成できます()
    {
        project.AddBasicStructureExcel("BasicStructure.xlsx");
        return project.AddPowerShellGenerationSample();
    }

    /// <summary>既存の生成ソースがあっても、MSBuildの失敗はスクリプトの終了コードに反映されます。</summary>
    [Fact]
    public async Task PowerShellのコード生成は既存の出力があってもMSBuildの失敗を通知します()
    {
        var excelFilePath = project.AddBasicStructureExcel("BasicStructure.xlsx");
        project.Generate(excelFilePath).Succeeded.Should().BeTrue();
        var scriptFilePath = ArrangeForPowerShellのコード生成は既存の出力があってもMSBuildの失敗を通知します(
            buildError: "Intentional build failure.");

        var tested = await PowerShell実行結果.RunAsync(scriptFilePath, project.DirectoryPath);

        tested.ExitCode.Should().NotBe(0);
        tested.Output.Should().Contain("Intentional build failure.");
    }

    /// <summary>生成スクリプトが呼び出すビルドを、既存の生成ソースを保持したまま失敗させます。</summary>
    string ArrangeForPowerShellのコード生成は既存の出力があってもMSBuildの失敗を通知します(string buildError)
    {
        var scriptFilePath = project.AddPowerShellGenerationSample();
        File.WriteAllText(
            Path.Combine(project.DirectoryPath, "SpreadsheetAsData.Generate.proj"),
            $$"""
            <Project>
              <Target Name="Build">
                <Error Text="{{buildError}}" />
              </Target>
            </Project>
            """);
        return scriptFilePath;
    }

    /// <summary>PowerShellからdotnet msbuildのDesignTimeBuildで生成コードを参照できます。</summary>
    [Fact]
    public async Task PowerShellからdotnet_msbuildのDesignTimeBuildで生成コードを参照できます()
    {
        var excelFilePath = project.AddBasicStructureExcel("BasicStructure.xlsx");
        project.Generate(excelFilePath).Succeeded.Should().BeTrue();
        var scriptFilePath = project.AddPowerShellDesignTimeBuildSample();

        var tested =
            await PowerShell実行結果.RunAsync(
                scriptFilePath,
                project.DirectoryPath);

        tested.ExitCode.Should().Be(0, tested.Output);
    }

    /// <summary>SDK形式プロジェクトでは生成コードを既定Compileと重複させず元Excelファイルへ紐づけます。</summary>
    [Fact]
    public async Task SDK形式プロジェクトでは生成コードを既定Compileと重複させず元Excelファイルへ紐づけます()
    {
        var scriptFilePath = ArrangeForSDK形式プロジェクトでは生成コードを既定Compileと重複させず元Excelファイルへ紐づけます();

        var tested =
            await PowerShell実行結果.RunAsync(
                scriptFilePath,
                project.DirectoryPath);

        tested.ExitCode.Should().Be(0, tested.Output);
    }

    /// <summary>SDK形式のプロジェクトに既定のExcelを登録し、コンパイル項目を調べるスクリプトを用意します。</summary>
    string ArrangeForSDK形式プロジェクトでは生成コードを既定Compileと重複させず元Excelファイルへ紐づけます()
    {
        project.AddBasicStructureExcel("BasicStructure.xlsx");
        return project.AddPowerShellSdkProjectNestingSample();
    }

    /// <summary>DesignTimeBuild用targetsはVisual Studioが拒否する項目メタデータ条件を使いません。</summary>
    [Fact]
    public void DesignTimeBuild用targetsはVisual_Studioが拒否する項目メタデータ条件を使いません()
    {
        MSBuild連携テストプロジェクト.BuildTargetsSource
            .Should().NotContain("%(_SpreadsheetAsDataDesignTimeGeneratedCompile.Identity)");
    }
}
