using System.Collections;
using System.Diagnostics;
using System.Reflection;
using System.Text.Json;
using System.Xml.Linq;
using AwesomeAssertions;
using Marimo.SpreadsheetAsData.Build;
using Microsoft.Build.Framework;
using Microsoft.Build.Utilities;

namespace Marimo.SpreadsheetAsData.CodeGeneration.Test.テスト補助;

/// <summary>
/// MSBuild連携のテストで、利用者プロジェクトに近い一時ディレクトリを扱います。
/// </summary>
sealed class MSBuild連携テストプロジェクト : IDisposable
{
    /// <summary>「BasicStructure」ブックを生成器の入力として使うためのパスです。</summary>
    const string BasicStructureExcelFilePath = @"TestData\コード生成\BasicStructure.xlsx";
    /// <summary>テスト用プロジェクトと参照するビルド出力をそろえる構成名です。</summary>
    const string Configuration = "Debug";
    /// <summary>テスト用プロジェクトをビルドする対象フレームワークです。</summary>
    const string TargetFramework = "net11.0";

    /// <summary>各テストが独立してプロジェクトを作成できる一時ディレクトリを用意します。</summary>
    MSBuild連携テストプロジェクト()
    {
        DirectoryPath =
            Path.Combine(
                Path.GetTempPath(),
                "SpreadsheetAsData.Tests",
                Guid.NewGuid().ToString("N"));
    }

    /// <summary>
    /// テスト対象プロジェクトのルートディレクトリです。
    /// </summary>
    internal string DirectoryPath { get; }

    /// <summary>
    /// 新しい一時プロジェクトを作成します。
    /// </summary>
    internal static MSBuild連携テストプロジェクト Create() =>
        new();

    /// <summary>
    /// パッケージへ含めるMSBuild targetsの内容です。
    /// </summary>
    internal static string BuildTargetsSource =>
        File.ReadAllText(RepositoryFilePath(
            @"SpreadsheetAsData.Build\buildTransitive\Marimo.SpreadsheetAsData.Build.targets"));

    /// <summary>テスト用ディレクトリと、そこに生成したファイルを削除します。</summary>
    public void Dispose()
    {
        if (Directory.Exists(DirectoryPath))
        {
            Directory.Delete(DirectoryPath, true);
        }
    }

    /// <summary>
    /// 既存の基本構造テストブックを、指定した相対パスへ追加します。
    /// </summary>
    /// <param name="relativePath">一時プロジェクト内のExcelファイル相対パス。</param>
    /// <returns>追加したExcelファイルの絶対パス。</returns>
    internal string AddBasicStructureExcel(string relativePath) =>
        AddExcel(BasicStructureExcelFilePath, relativePath);

    /// <summary>Excelを一時プロジェクト内の指定位置へコピーします。</summary>
    /// <param name="sourcePath">コピーするExcelファイル。</param>
    /// <param name="relativePath">一時プロジェクト内のExcelファイル相対パス。</param>
    /// <returns>コピーしたExcelファイルの絶対パス。</returns>
    internal string AddExcel(string sourcePath, string relativePath)
    {
        Directory.CreateDirectory(ExcelDirectoryFor(relativePath));
        var destinationPath = Path.Combine(DirectoryPath, relativePath);
        File.Copy(sourcePath, destinationPath);
        return destinationPath;
    }

    /// <summary>
    /// プロジェクト直下へ、指定したExcelファイル用の識別子名変換辞書を置きます。
    /// </summary>
    /// <param name="excelFileName">対応するExcelファイル名。</param>
    /// <param name="json">辞書JSON。</param>
    /// <returns>作成した辞書ファイルの絶対パス。</returns>
    internal string AddProjectDictionaryFor(
        string excelFileName,
        string json) =>
        WriteDictionary(DirectoryPath, excelFileName, json);

    /// <summary>
    /// Excelファイルと同じディレクトリへ、識別子名変換辞書を置きます。
    /// </summary>
    /// <param name="excelRelativePath">対応するExcelファイルの一時プロジェクト内相対パス。</param>
    /// <param name="json">辞書JSON。</param>
    /// <returns>作成した辞書ファイルの絶対パス。</returns>
    internal string AddExcelDictionaryFor(
        string excelRelativePath,
        string json) =>
        WriteDictionary(ExcelDirectoryFor(excelRelativePath), excelRelativePath, json);

    /// <summary>
    /// MSBuildタスクを直接実行します。
    /// </summary>
    /// <param name="excelFilePaths">生成対象Excelファイルの絶対パス。</param>
    /// <returns>タスクの実行結果。</returns>
    internal MSBuild連携タスク実行結果 Generate(params string[] excelFilePaths) =>
        Generate(excelFilePaths.Select(it => (it, "")));

    /// <summary>
    /// Excel項目ごとのNamespaceメタデータを指定してMSBuildタスクを実行します。
    /// </summary>
    /// <param name="excelFiles">Excelファイルの絶対パスと項目ごとの名前空間。</param>
    /// <param name="rootNamespace">プロジェクトの既定名前空間。</param>
    /// <param name="targetPath">MSBuildで解決済みのExcelの出力先。指定しない場合は空文字列。</param>
    /// <returns>タスクの実行結果。</returns>
    internal MSBuild連携タスク実行結果 Generate(
        IEnumerable<(string FilePath, string Namespace)> excelFiles,
        string rootNamespace = "Generated",
        string targetPath = "")
    {
        var buildEngine = new RecordingBuildEngine();
        var task =
            new GenerateSpreadsheetAsData
            {
                BuildEngine = buildEngine,
                ExcelFiles =
                    [
                        .. from file in excelFiles
                           select new TaskItem(file.FilePath, new Dictionary<string, string>
                           {
                               ["Namespace"] = file.Namespace,
                               ["TargetPath"] = targetPath
                           })
                    ],
                ProjectDirectory = DirectoryPath,
                RootNamespace = rootNamespace,
                IntermediateOutputPath = Path.Combine("obj", Configuration, TargetFramework)
            };

        return new(
            task.Execute(),
            task.GeneratedFiles,
            buildEngine.Errors,
            buildEngine.Warnings);
    }

    /// <summary>
    /// 指定したExcelファイルに対応する生成ファイルの絶対パスを取得します。
    /// </summary>
    /// <param name="excelRelativePath">一時プロジェクト内のExcelファイル相対パス。</param>
    /// <returns>生成ファイルの絶対パス。</returns>
    internal string GeneratedFilePathFor(string excelRelativePath) =>
        Path.Combine(
            ExcelDirectoryFor(excelRelativePath),
            $"{Path.GetFileNameWithoutExtension(excelRelativePath)}.SpreadsheetAsData.g.cs");

    /// <summary>
    /// 指定したExcelファイルに対応する生成ソースを読み込みます。
    /// </summary>
    /// <param name="excelRelativePath">一時プロジェクト内のExcelファイル相対パス。</param>
    /// <returns>生成されたC#ソースコード。</returns>
    internal string GeneratedSourceFor(string excelRelativePath) =>
        File.ReadAllText(GeneratedFilePathFor(excelRelativePath));

    /// <summary>
    /// 親ディレクトリの指定がない場合は、一時プロジェクトの直下を使います。
    /// </summary>
    /// <param name="excelRelativePath">一時プロジェクト内のExcelファイル相対パス。</param>
    /// <returns>Excelファイルを置くディレクトリの絶対パス。</returns>
    string ExcelDirectoryFor(string excelRelativePath) =>
        Path.Combine(DirectoryPath, Path.GetDirectoryName(excelRelativePath) ?? "");

    /// <summary>
    /// PowerShellからdotnet msbuildを起動するサンプルを作成します。
    /// </summary>
    /// <returns>実行するPowerShellスクリプトの絶対パス。</returns>
    internal string AddPowerShellGenerationSample()
    {
        AddPackageLayout();
        File.WriteAllText(
            Path.Combine(DirectoryPath, "SpreadsheetAsData.Generate.proj"),
            """
            <Project>
              <Import Project="Package\buildTransitive\Marimo.SpreadsheetAsData.Build.props" />

              <PropertyGroup>
                <RootNamespace>Generated</RootNamespace>
                <IntermediateOutputPath>obj\Debug\net11.0\</IntermediateOutputPath>
                <DesignTimeBuild>false</DesignTimeBuild>
              </PropertyGroup>

              <ItemGroup>
                <SpreadsheetAsData Include="BasicStructure.xlsx" />
              </ItemGroup>

              <Import Project="Package\buildTransitive\Marimo.SpreadsheetAsData.Build.targets" />

              <Target Name="Build" DependsOnTargets="GenerateSpreadsheetAsDataSources" />
            </Project>
            """);

        var scriptFilePath = Path.Combine(DirectoryPath, "Generate.ps1");
        File.WriteAllText(
            scriptFilePath,
            """
            $ErrorActionPreference = 'Stop'

            dotnet msbuild .\SpreadsheetAsData.Generate.proj /t:Build /nologo /v:minimal
            if ($LASTEXITCODE -ne 0) {
                exit $LASTEXITCODE
            }

            $generatedFile = '.\BasicStructure.SpreadsheetAsData.g.cs'

            if (-not (Test-Path $generatedFile)) {
                throw "Generated file was not created: $generatedFile"
            }

            if (-not (Select-String -Path $generatedFile -SimpleMatch 'public partial class BasicStructureBook : Workbook')) {
                throw "Generated source does not contain BasicStructureBook."
            }
            """);

        return scriptFilePath;
    }

    /// <summary>
    /// PowerShellからdotnet msbuildのDesignTimeBuildを起動するサンプルを作成します。
    /// </summary>
    /// <returns>実行するPowerShellスクリプトの絶対パス。</returns>
    internal string AddPowerShellDesignTimeBuildSample()
    {
        AddPackageLayout();
        File.WriteAllText(
            Path.Combine(DirectoryPath, "SpreadsheetAsData.DesignTimeBuild.proj"),
            """
            <Project>
              <Import Project="Package\buildTransitive\Marimo.SpreadsheetAsData.Build.props" />

              <PropertyGroup>
                <RootNamespace>Generated</RootNamespace>
                <IntermediateOutputPath>obj\Debug\net11.0\</IntermediateOutputPath>
                <DesignTimeBuild>true</DesignTimeBuild>
                <ExpectedGeneratedSource>$([System.IO.Path]::Combine('$(MSBuildProjectDirectory)', 'BasicStructure.SpreadsheetAsData.g.cs'))</ExpectedGeneratedSource>
              </PropertyGroup>

              <ItemGroup>
                <SpreadsheetAsData Include="BasicStructure.xlsx" />
                <Compile Include="Unrelated.cs" />
              </ItemGroup>

              <Import Project="Package\buildTransitive\Marimo.SpreadsheetAsData.Build.targets" />

              <Target Name="Build">
                <ItemGroup>
                  <ExpectedGeneratedCompile Include="@(Compile)" Condition="'%(Compile.FullPath)' == '$(ExpectedGeneratedSource)'" />
                </ItemGroup>
                <Error
                  Condition="'@(ExpectedGeneratedCompile->Count())' != '1'"
                  Text="Expected one Compile item for $(ExpectedGeneratedSource)." />
              </Target>
            </Project>
            """);

        var scriptFilePath = Path.Combine(DirectoryPath, "DesignTimeBuild.ps1");
        File.WriteAllText(
            scriptFilePath,
            """
            $ErrorActionPreference = 'Stop'

            dotnet msbuild .\SpreadsheetAsData.DesignTimeBuild.proj /t:Build /nologo /v:minimal
            exit $LASTEXITCODE
            """);

        return scriptFilePath;
    }

    /// <summary>
    /// SDK形式プロジェクトで、生成コードの重複登録とVisual Studio向けメタデータを確認するサンプルを作成します。
    /// </summary>
    /// <returns>実行するPowerShellスクリプトの絶対パス。</returns>
    internal string AddPowerShellSdkProjectNestingSample()
    {
        AddPackageLayout();
        File.WriteAllText(
            Path.Combine(DirectoryPath, "SpreadsheetAsData.SdkProject.csproj"),
            """
            <Project Sdk="Microsoft.NET.Sdk">
              <Import Project="Package\buildTransitive\Marimo.SpreadsheetAsData.Build.props" />

              <PropertyGroup>
                <OutputType>Library</OutputType>
                <TargetFramework>net11.0</TargetFramework>
                <ImplicitUsings>enable</ImplicitUsings>
                <Nullable>enable</Nullable>
                <RootNamespace>Generated</RootNamespace>
                <ExpectedGeneratedSource>$([System.IO.Path]::Combine('$(MSBuildProjectDirectory)', 'BasicStructure.SpreadsheetAsData.g.cs'))</ExpectedGeneratedSource>
                <RestoreProjectStyle>None</RestoreProjectStyle>
              </PropertyGroup>

              <ItemGroup>
                <Reference Include="SpreadsheetAsData" HintPath="Package\tools\net11.0\SpreadsheetAsData.dll" />
                <SpreadsheetAsData Include="BasicStructure.xlsx" />
              </ItemGroup>

              <Import Project="Package\buildTransitive\Marimo.SpreadsheetAsData.Build.targets" />

              <Target Name="CheckGeneratedCompileMetadata">
                <ItemGroup>
                  <_SpreadsheetAsDataExpectedGeneratedCompile
                    Include="@(Compile)"
                    Condition="'%(Compile.FullPath)' == '$(ExpectedGeneratedSource)'" />
                  <_SpreadsheetAsDataVisibleGeneratedNonCompile
                    Include="@(None);@(Content)"
                    Condition="'%(Filename)%(Extension)' == 'BasicStructure.SpreadsheetAsData.g.cs'" />
                  <_SpreadsheetAsDataParentWithLastGeneratedOutput
                    Include="@(SpreadsheetAsData)"
                    Condition="'%(SpreadsheetAsData.Filename)%(SpreadsheetAsData.Extension)' == 'BasicStructure.xlsx' and '%(SpreadsheetAsData.LastGenOutput)' == 'BasicStructure.SpreadsheetAsData.g.cs'" />
                </ItemGroup>

                <Error
                  Condition="'%(_SpreadsheetAsDataExpectedGeneratedCompile.Identity)' != '' and '%(_SpreadsheetAsDataExpectedGeneratedCompile.DependentUpon)' != 'BasicStructure.xlsx'"
                  Text="Generated source was not nested under the Excel file." />
                <Error
                  Condition="'@(_SpreadsheetAsDataExpectedGeneratedCompile->Count())' != '1'"
                  Text="Expected one Compile item for $(ExpectedGeneratedSource)." />
                <Error
                  Condition="'@(_SpreadsheetAsDataVisibleGeneratedNonCompile)' != ''"
                  Text="Generated source was also visible as non-Compile item." />
                <Error
                  Condition="'@(_SpreadsheetAsDataParentWithLastGeneratedOutput)' == ''"
                  Text="Excel file did not declare the generated source as LastGenOutput." />
              </Target>
            </Project>
            """);

        var scriptFilePath = Path.Combine(DirectoryPath, "SdkProject.ps1");
        File.WriteAllText(
            scriptFilePath,
            """
            $ErrorActionPreference = 'Stop'

            function Invoke-DotnetMSBuild {
                dotnet msbuild @args
                if ($LASTEXITCODE -ne 0) {
                    throw "dotnet msbuild $($args -join ' ') failed with exit code $LASTEXITCODE."
                }
            }

            Invoke-DotnetMSBuild .\SpreadsheetAsData.SdkProject.csproj /t:CheckGeneratedCompileMetadata /nologo /v:minimal
            Invoke-DotnetMSBuild .\SpreadsheetAsData.SdkProject.csproj /t:GenerateSpreadsheetAsDataSources /nologo /v:minimal
            Invoke-DotnetMSBuild .\SpreadsheetAsData.SdkProject.csproj /t:CheckGeneratedCompileMetadata /nologo /v:minimal /p:DesignTimeBuild=true
            """);

        return scriptFilePath;
    }

    /// <summary>
    /// 実パッケージから復元する利用者プロジェクトと、指定された検証コマンドを実行するスクリプトを作ります。
    /// 外部依存は復元済みキャッシュから取得し、今回のパッケージと復元先をテストごとに分離します。
    /// </summary>
    /// <param name="packageId">全部入りまたはBuild単体のパッケージID。</param>
    /// <param name="commands">復元後に実行するPowerShellコマンド。</param>
    /// <param name="workbookItems">省略時の基本ブックに代えて登録するSpreadsheetAsData項目のXML。</param>
    /// <param name="programSource">省略時の読み書き例に代えて実行するProgram.cs。</param>
    /// <param name="packageReferences">利用側で併用するPackageReference項目のXML。</param>
    /// <returns>pack、restore、検証の順で実行するスクリプトのパス。</returns>
    internal string AddPowerShellPackageReferenceSample(
        string packageId,
        string commands,
        string? workbookItems = null,
        string? programSource = null,
        string? packageReferences = null)
    {
        Directory.CreateDirectory(DirectoryPath);
        WritePackageSources();
        WriteConsumerProject(packageId, workbookItems, packageReferences);
        WriteConsumerProgram(programSource);
        return WritePackageReferenceScript(commands);
    }

    /// <summary>生成したパッケージと既に復元済みの依存だけを使用する復元設定を書きます。</summary>
    void WritePackageSources()
    {
        using var assets =
            JsonDocument.Parse(File.ReadAllText(
                RepositoryFilePath(@"SpreadsheetAsData.Build\obj\project.assets.json")));
        var sources =
            assets.RootElement.GetProperty("packageFolders").EnumerateObject()
                .Select((folder, index) => (Key: $"cache{index}", Path: folder.Name))
                .ToArray();
        File.WriteAllText(
            Path.Combine(DirectoryPath, "NuGet.Config"),
            new XElement("configuration",
                new XElement("packageSources",
                    new XElement("clear"),
                    new XElement("add", new XAttribute("key", "local"), new XAttribute("value", "packages")),
                    sources.Select(it =>
                        new XElement("add", new XAttribute("key", it.Key), new XAttribute("value", it.Path)))),
                new XElement("packageSourceMapping",
                    new XElement("packageSource", new XAttribute("key", "local"),
                        new XElement("package", new XAttribute("pattern", "Marimo.SpreadsheetAsData*"))),
                    sources.Select(it =>
                        new XElement("packageSource", new XAttribute("key", it.Key),
                            new XElement("package", new XAttribute("pattern", "*"))))))
                .ToString());
    }

    /// <summary>Excelの登録と参照パッケージを含む利用者プロジェクトを書きます。</summary>
    void WriteConsumerProject(string packageId, string? workbookItems, string? packageReferences)
    {
        var version =
            XDocument.Load(RepositoryFilePath("SpreadsheetAsData.PackageMetadata.props"))
                .Descendants("Version").Single().Value;
        File.WriteAllText(
            Path.Combine(DirectoryPath, "Consumer.csproj"),
            $$"""
            <Project Sdk="Microsoft.NET.Sdk">
              <PropertyGroup>
                <TargetFramework>net11.0</TargetFramework>
                <OutputType>Exe</OutputType>
                <RootNamespace>ConsumerModel</RootNamespace>
                <UseSharedCompilation>false</UseSharedCompilation>
                <RestorePackagesPath>$(MSBuildProjectDirectory)/restored</RestorePackagesPath>
                <!-- テスト専用のオフライン復元。通常の利用者の監査設定は変更しません。 -->
                <NuGetAudit>false</NuGetAudit>
                <IncludeWorkbook Condition="'$(IncludeWorkbook)' == ''">true</IncludeWorkbook>
              </PropertyGroup>
              <ItemGroup>
                <PackageReference Include="{{packageId}}" Version="{{version}}" />
                {{packageReferences}}
                {{workbookItems ?? """<SpreadsheetAsData Include="BasicStructure.xlsx" Condition="'$(IncludeWorkbook)' == 'true'" />"""}}
              </ItemGroup>
              <Target Name="InspectProject" DependsOnTargets="ResolveReferences">
                <WriteLinesToFile File="Compile.txt" Lines="@(Compile->'%(Filename)%(Extension)|%(DependentUpon)')" Overwrite="true" />
                <WriteLinesToFile File="OtherItems.txt" Lines="@(None);@(Content)" Overwrite="true" />
                <WriteLinesToFile File="Workbooks.txt" Lines="@(SpreadsheetAsData->'%(Filename)%(Extension)|%(LastGenOutput)')" Overwrite="true" />
                <WriteLinesToFile File="AvailableItems.txt" Lines="@(AvailableItemName)" Overwrite="true" />
                <WriteLinesToFile File="References.txt" Lines="@(ReferencePath->'%(Filename)%(Extension)')" Overwrite="true" />
              </Target>
            </Project>
            """);
    }

    /// <summary>生成した型を使う利用側プログラムを書きます。</summary>
    void WriteConsumerProgram(string? programSource) =>
        File.WriteAllText(
            Path.Combine(DirectoryPath, "Program.cs"),
            programSource ?? """
            using ConsumerModel;

            using (var book = BasicStructureBook.Open("BasicStructure.xlsx"))
            {
                System.Console.WriteLine(book.SalesData.Name);
                book.SalesData.Cells["A1"].Value = "Updated";
                book.SaveAs("Updated.xlsx");
            }
            using var saved = BasicStructureBook.Open("Updated.xlsx");
            string value = saved.SalesData.Cells["A1"].Value;
            System.Console.WriteLine($"saved:{value}");
            """);

    /// <summary>パッケージの作成、復元、利用側の検証を順に行うスクリプトを書きます。</summary>
    string WritePackageReferenceScript(string commands)
    {
        var configuration =
            typeof(GenerateSpreadsheetAsData).Assembly
                .GetCustomAttributes<AssemblyConfigurationAttribute>().Single().Configuration;
        var scriptFilePath = Path.Combine(DirectoryPath, "PackageReference.ps1");
        File.WriteAllText(
            scriptFilePath,
            $$"""
            $ErrorActionPreference = 'Stop'
            [Console]::OutputEncoding = [System.Text.UTF8Encoding]::new($false)
            function Invoke-Dotnet {
                dotnet @args
                if ($LASTEXITCODE -ne 0) { throw "dotnet failed: $LASTEXITCODE" }
            }
            # 任意指定のVisual Studio版MSBuildでも、同じ利用プロジェクトを検証できます。
            function Invoke-MSBuild {
                if ($env:SPREADSHEETASDATA_TEST_MSBUILD) {
                    & $env:SPREADSHEETASDATA_TEST_MSBUILD ./Consumer.csproj /nologo /v:minimal @args
                } else {
                    dotnet msbuild ./Consumer.csproj /nologo /v:minimal @args
                }
                if ($LASTEXITCODE -ne 0) { throw "MSBuild failed: $LASTEXITCODE" }
            }
            function Build-AndRunConsumer {
                Invoke-MSBuild /t:Build
                Invoke-Dotnet run --project ./Consumer.csproj --no-build --no-restore
            }
            foreach ($projectName in @('SpreadsheetAsData', 'SpreadsheetAsData.CodeGeneration', 'SpreadsheetAsData.Build', 'SpreadsheetAsData.Package')) {
                $projectPath = Join-Path '{{RepositoryFilePath("").Replace("'", "''")}}' "$projectName/$projectName.csproj"
                Invoke-Dotnet pack $projectPath --no-build --no-restore --disable-build-servers --configuration '{{configuration}}' --output ./packages --verbosity quiet '-p:TreatWarningsAsErrors=true'
            }
            Invoke-Dotnet restore ./Consumer.csproj --configfile ./NuGet.Config --verbosity quiet
            {{commands}}
            """);
        return scriptFilePath;
    }

    /// <summary>配布パッケージと同じ相対配置にビルド定義とツールを用意します。</summary>
    void AddPackageLayout()
    {
        var buildTransitiveDirectory = Path.Combine(DirectoryPath, "Package", "buildTransitive");
        var toolsDirectory = Path.Combine(DirectoryPath, "Package", "tools", TargetFramework);
        Directory.CreateDirectory(buildTransitiveDirectory);
        Directory.CreateDirectory(toolsDirectory);

        CopyRepositoryFile(
            @"SpreadsheetAsData.Build\buildTransitive\Marimo.SpreadsheetAsData.Build.props",
            Path.Combine(buildTransitiveDirectory, "Marimo.SpreadsheetAsData.Build.props"));
        CopyRepositoryFile(
            @"SpreadsheetAsData.Build\buildTransitive\Marimo.SpreadsheetAsData.Build.targets",
            Path.Combine(buildTransitiveDirectory, "Marimo.SpreadsheetAsData.Build.targets"));

        foreach (var filePath in
            from path in Directory.GetFiles(AppContext.BaseDirectory)
            where Path.GetFileName(path) is
                "SpreadsheetAsData.Build.dll"
                or "SpreadsheetAsData.Build.deps.json"
                or "SpreadsheetAsData.CodeGeneration.dll"
                or "SpreadsheetAsData.dll"
                or "DocumentFormat.OpenXml.dll"
                or "DocumentFormat.OpenXml.Framework.dll"
                or "System.Interactive.dll"
                or "System.IO.Packaging.dll"
            select path)
        {
            File.Copy(
                filePath,
                Path.Combine(toolsDirectory, Path.GetFileName(filePath)),
                true);
        }
    }

    /// <summary>リポジトリ内の実ファイルをテスト用の配置先へコピーします。</summary>
    static void CopyRepositoryFile(
        string relativePathFromCSharpDirectory,
        string destinationPath)
    {
        File.Copy(
            RepositoryFilePath(relativePathFromCSharpDirectory),
            destinationPath,
            true);
    }

    /// <summary>CSharpディレクトリからの相対パスをテスト実行時の絶対パスに解決します。</summary>
    static string RepositoryFilePath(string relativePathFromCSharpDirectory) =>
        Path.GetFullPath(
            Path.Combine(
                AppContext.BaseDirectory,
                "..",
                "..",
                "..",
                "..",
                relativePathFromCSharpDirectory));

    /// <summary>指定のExcelファイルに対応する名前辞書をJSONとして配置します。</summary>
    static string WriteDictionary(
        string directoryPath,
        string excelFileName,
        string json)
    {
        Directory.CreateDirectory(directoryPath);
        var filePath = Path.Combine(directoryPath, DictionaryFileName(excelFileName));
        File.WriteAllText(filePath, json);
        return filePath;
    }

    /// <summary>Excelファイル名に対応してタスクが探す名前辞書のファイル名を返します。</summary>
    static string DictionaryFileName(string excelFileName) =>
        $"{Path.GetFileNameWithoutExtension(excelFileName)}.spreadsheetasdata.json";
}

/// <summary>
/// MSBuild連携タスクの実行結果を、テスト内で観測しやすい形にまとめます。
/// </summary>
sealed record MSBuild連携タスク実行結果(
    bool Succeeded,
    ITaskItem[] GeneratedFiles,
    IReadOnlyList<BuildErrorEventArgs> Errors,
    IReadOnlyList<BuildWarningEventArgs> Warnings)
{
    /// <summary>
    /// 生成ファイルの絶対パス一覧です。
    /// </summary>
    internal string[] GeneratedFilePaths =>
        [.. GeneratedFiles.Select(it => it.ItemSpec)];

    /// <summary>
    /// 生成ファイルが1つであるテストで、そのタスク項目を取得します。
    /// </summary>
    internal ITaskItem SingleGeneratedFile =>
        GeneratedFiles.Single();

    /// <summary>
    /// 生成ファイルが1つであるテストで、そのファイルパスを取得します。
    /// </summary>
    internal string SingleGeneratedFilePath =>
        GeneratedFilePaths.Single();

    /// <summary>
    /// 生成ファイルが1つであるテストで、そのC#ソースを取得します。
    /// </summary>
    internal string SingleGeneratedSource =>
        File.ReadAllText(SingleGeneratedFilePath);
}

/// <summary>
/// PowerShellからの起動結果を表します。
/// </summary>
sealed record PowerShell実行結果(
    int ExitCode,
    string Output)
{
    /// <summary>
    /// PowerShellスクリプトを実行し、標準出力と標準エラーをまとめて取得します。
    /// </summary>
    /// <param name="scriptFilePath">実行するPowerShellスクリプト。</param>
    /// <param name="workingDirectory">実行時の作業ディレクトリ。</param>
    /// <returns>PowerShellの終了コードと出力。</returns>
    internal static async Task<PowerShell実行結果> RunAsync(
        string scriptFilePath,
        string workingDirectory)
    {
        var result =
            await Process.RunAndCaptureTextAsync(new ProcessStartInfo
            {
                FileName = "pwsh",
                Arguments = $"-NoProfile -ExecutionPolicy Bypass -File \"{scriptFilePath}\"",
                WorkingDirectory = workingDirectory,
                RedirectStandardOutput = true,
                RedirectStandardError = true,
                UseShellExecute = false,
                // 一時プロジェクトの DLL がロックされたままにならないよう、子ビルドのノードを再利用しません。
                Environment = { ["MSBUILDDISABLENODEREUSE"] = "1" }
            });

        return new(
            result.ExitStatus.ExitCode,
            result.StandardOutput + result.StandardError);
    }
}

/// <summary>
/// MSBuildタスクが出力したエラーと警告を記録します。
/// </summary>
sealed class RecordingBuildEngine : IBuildEngine
{
    /// <summary>タスクが報告したエラーを発生順に保持します。</summary>
    internal List<BuildErrorEventArgs> Errors { get; } = [];

    /// <summary>タスクが報告した警告を発生順に保持します。</summary>
    internal List<BuildWarningEventArgs> Warnings { get; } = [];

    /// <summary>失敗後の続行を要求しないテスト用ビルドエンジンです。</summary>
    public bool ContinueOnError => false;

    /// <summary>実プロジェクトの行に対応しないため0を返します。</summary>
    public int LineNumberOfTaskNode => 0;

    /// <summary>実プロジェクトの列に対応しないため0を返します。</summary>
    public int ColumnNumberOfTaskNode => 0;

    /// <summary>実プロジェクトを関連付けないため空文字列を返します。</summary>
    public string ProjectFileOfTaskNode => "";

    /// <summary>子プロジェクトのビルドはこの記録用エンジンの対象外で、呼び出しは例外になります。</summary>
    public bool BuildProjectFile(
        string projectFileName,
        string[] targetNames,
        IDictionary globalProperties,
        IDictionary targetOutputs) =>
        throw new NotImplementedException();

    /// <summary>テストの観測対象ではないカスタムイベントを無視します。</summary>
    public void LogCustomEvent(CustomBuildEventArgs e)
    {
    }

    /// <summary>タスクが報告したエラーを後で検証できるように記録します。</summary>
    public void LogErrorEvent(BuildErrorEventArgs e)
    {
        Errors.Add(e);
    }

    /// <summary>エラーや警告ではない通常のメッセージは記録しません。</summary>
    public void LogMessageEvent(BuildMessageEventArgs e)
    {
    }

    /// <summary>タスクが報告した警告を後で検証できるように記録します。</summary>
    public void LogWarningEvent(BuildWarningEventArgs e)
    {
        Warnings.Add(e);
    }
}
