using System.Reflection;
using AwesomeAssertions;
using Marimo.SpreadsheetAsData;
using Marimo.SpreadsheetAsData.CodeGeneration.Test.テスト補助;
using Microsoft.CSharp.RuntimeBinder;
using Xunit;

namespace Marimo.SpreadsheetAsData.CodeGeneration.Test;

/// <summary>コンパイルした生成Bookを利用する側から、構造の検証と型付きプロパティ経由の読み書きを確かめます。</summary>
public sealed class コード生成アクセスのテスト
{
    /// <summary>「BasicStructure」ブックを生成器の入力として使うためのパスです。</summary>
    const string BasicStructureExcelFilePath = @"TestData\コード生成\BasicStructure.xlsx";
    /// <summary>「テーブルなし」ブックを生成器の入力として使うためのパスです。</summary>
    const string WithoutTablesExcelFilePath = @"TestData\コード生成\テーブルなし.xlsx";
    /// <summary>「統合」ブックを生成器の入力として使うためのパスです。</summary>
    const string IntegratedExcelFilePath = @"TestData\コード生成\統合.xlsx";
    /// <summary>ブックスコープの単一セルと範囲の定義名を持つブックです。</summary>
    const string DefinedNamesExcelFilePath = @"TestData\コード生成\ブックスコープ\定義名.xlsx";
    /// <summary>「定義名」ブックを生成器の入力として使うためのパスです。</summary>
    const string DefinedNamesWithSheetScopeExcelFilePath = @"TestData\コード生成\シートローカル単一セル\定義名.xlsx";
    /// <summary>「定義名」ブックを生成器の入力として使うためのパスです。</summary>
    const string DefinedNamesWithoutCollisionsExcelFilePath = @"TestData\コード生成\衝突なし\定義名.xlsx";

    /// <summary>Bookは各ワークシートを型付きプロパティとして公開します。</summary>
    [Fact]
    public void Bookは各ワークシートを型付きプロパティとして公開します()
    {
        var generatedAssembly =
            GeneratedCodeInspection.AssemblyFrom(
                GeneratedCodeInspection.GenerateSources(BasicStructureExcelFilePath));

        var tested =
            generatedAssembly
                .GeneratedType("BasicStructureBook")
                .GetProperty("SalesData");

        tested.Should().NotBeNull();
        tested.PropertyType.Should().Be(
            generatedAssembly.GeneratedType("SalesDataSheet"));
    }

    /// <summary>Bookはワークシートプロパティから型付きSheetを取得します。</summary>
    [Fact]
    public void Bookはワークシートプロパティから型付きSheetを取得します()
    {
        using var book =
            GeneratedCodeInspection
                .AssemblyFrom(
                    GeneratedCodeInspection.GenerateSources(BasicStructureExcelFilePath))
                .GeneratedInstance<Workbook>("BasicStructureBook");

        dynamic bookAccessor = book;
        var tested = bookAccessor.SalesData as object;

        tested.Should().NotBeNull();
    }

    /// <summary>同じSheetプロパティから取得した未格納セルへの最後の書き込みを保存します。</summary>
    [Fact]
    public void 同じSheetプロパティから取得した未格納セルへの最後の書き込みを保存します()
    {
        using var temporaryFiles = new TemporaryExcelFiles();
        var filePath = temporaryFiles.Copy(BasicStructureExcelFilePath);

        using (var tested =
            GeneratedCodeInspection
                       .AssemblyFrom(GeneratedCodeInspection.GenerateSources(BasicStructureExcelFilePath))
                       .GeneratedInstance<Workbook>("BasicStructureBook", filePath))
        {
            dynamic bookAccessor = tested;
            Cell firstCell = bookAccessor.SalesData.Cells["XFD1048576"];
            Cell secondCell = bookAccessor.SalesData.Cells["XFD1048576"];

            firstCell.Value = "first";
            secondCell.Value = "last";
            tested.Save();
        }

        using var savedBook = Workbook.Open(filePath);
        (savedBook.Sheets["SalesData"].Cells["XFD1048576"].Value as object).Should().Be("last");
    }

    /// <summary>Bookは各Excelテーブルを型付きプロパティとして公開します。</summary>
    [Fact]
    public void Bookは各Excelテーブルを型付きプロパティとして公開します()
    {
        var generatedAssembly =
            GeneratedCodeInspection.AssemblyFrom(
                GeneratedCodeInspection.GenerateSources(BasicStructureExcelFilePath));

        var tested =
            generatedAssembly
                .GeneratedType("BasicStructureBook")
                .GetProperty("SalesDetail");

        tested.Should().NotBeNull();
        tested.PropertyType.Should().Be(
            generatedAssembly.GeneratedType("SalesDetailTable"));
    }

    /// <summary>BookはExcelテーブルプロパティから型付きTableを取得します。</summary>
    [Fact]
    public void BookはExcelテーブルプロパティから型付きTableを取得します()
    {
        using var book =
            GeneratedCodeInspection
                .AssemblyFrom(
                    GeneratedCodeInspection.GenerateSources(BasicStructureExcelFilePath))
                .GeneratedInstance<Workbook>("BasicStructureBook");

        dynamic bookAccessor = book;
        var tested = bookAccessor.SalesDetail as object;

        tested.Should().NotBeNull();
    }

    /// <summary>生成されたBook型からWorkbookの非型付きAPIも使用できます。</summary>
    [Fact]
    public void 生成されたBook型からWorkbookの非型付きAPIも使用できます()
    {
        using var tested =
            GeneratedCodeInspection
                .AssemblyFrom(
                    GeneratedCodeInspection.GenerateSources(
                        BasicStructureExcelFilePath))
                .GeneratedInstance<Workbook>("BasicStructureBook");

        tested.Sheets.Should().NotBeNull();
        tested.Tables.Should().NotBeNull();
        tested.Cell.Should().NotBeNull();
        tested.Range.Should().NotBeNull();
        tested["SalesData"].Should().NotBeNull();
    }

    /// <summary>生成されたBook型は欠落を許すとテーブルや列が不足するファイルも開けます。</summary>
    /// <param name="excelFilePath">このケースの入力となるExcelファイルのパス。</param>
    [Theory]
    [InlineData(WithoutTablesExcelFilePath)]
    [InlineData(@"TestData\コード生成\列不足.xlsx")]
    public void 生成されたBook型は欠落を許すとテーブルや列が不足するファイルも開けます(string excelFilePath)
    {
        var bookType = CompileBookType(BasicStructureExcelFilePath, "BasicStructureBook");
        const bool allowMissingTargets = true;

        using var tested = bookType.InvokeStaticMethod<Workbook>("Open", excelFilePath, allowMissingTargets);

        tested.Sheets.Keys.Should().Equal("SalesData", "ProductMaster");
    }

    /// <summary>生成されたBook型は欠落を許すとテーブルや列が不足するStreamも開けます。</summary>
    /// <param name="excelFilePath">このケースの入力となるExcelファイルのパス。</param>
    [Theory]
    [InlineData(WithoutTablesExcelFilePath)]
    [InlineData(@"TestData\コード生成\列不足.xlsx")]
    public void 生成されたBook型は欠落を許すとテーブルや列が不足するStreamも開けます(string excelFilePath)
    {
        var bookType = CompileBookType(BasicStructureExcelFilePath, "BasicStructureBook");
        const bool allowMissingTargets = true;
        using var stream = new MemoryStream(File.ReadAllBytes(excelFilePath));

        using var tested = bookType.InvokeStaticMethod<Workbook>("Open", stream, allowMissingTargets);

        tested.Sheets.Keys.Should().Equal("SalesData", "ProductMaster");
    }

    /// <summary>生成されたBook型はOpenで欠落を許してもReadに必要な項目がなければ失敗します。</summary>
    /// <param name="sourceExcelFilePath">Book型を生成するためのテンプレートのパス。</param>
    /// <param name="bookTypeName">生成元の構造を持ち、実行時の入力を開くBook型の名前。</param>
    /// <param name="openedExcelFilePath">生成済みBook型を使って実行時に開くファイルのパス。</param>
    [Theory]
    [InlineData(BasicStructureExcelFilePath, "BasicStructureBook", WithoutTablesExcelFilePath)]
    [InlineData(BasicStructureExcelFilePath, "BasicStructureBook", @"TestData\コード生成\列不足.xlsx")]
    [InlineData(DefinedNamesExcelFilePath, "定義名Book", IntegratedExcelFilePath)]
    public void 生成されたBook型はOpenで欠落を許してもReadに必要な項目がなければ失敗します(
        string sourceExcelFilePath, string bookTypeName, string openedExcelFilePath)
    {
        var bookType = CompileBookType(sourceExcelFilePath, bookTypeName);
        using (var complete = bookType.InvokeStaticMethod<Workbook>("Open", sourceExcelFilePath))
        {
            dynamic completeAccessor = complete;
            object completeData = completeAccessor.Read();
            completeData.Should().NotBeNull();
        }

        const bool allowMissingTargets = true;
        using var tested = bookType.InvokeStaticMethod<Workbook>("Open", openedExcelFilePath, allowMissingTargets);

        dynamic bookAccessor = tested;
        Action read = () => _ = bookAccessor.Read();

        read.Should().Throw<Exception>().Which.Should().NotBeOfType<RuntimeBinderException>();
    }

    /// <summary>Replaceは異なるスコープの同名定義名に対応すると失敗します。</summary>
    [Fact]
    public void Replaceは異なるスコープの同名定義名に対応すると失敗します()
    {
        using var temporaryFiles = new TemporaryExcelFiles();
        using var tested = Workbook.Open(temporaryFiles.Copy(@"TestData\コード生成\定義名.xlsx"));

        var replace = () => tested.Replace(new { Total = 42d });

        replace.Should().Throw<Exception>().Which.Should().NotBeOfType<RuntimeBinderException>();
    }

    /// <summary>生成されたBook型は必要なシートがないファイルをOpenすると<see cref="InvalidDataException"/> が報告されることを確認します。</summary>
    [Fact]
    public void 生成されたBook型は必要なシートがないファイルをOpenすると失敗します()
    {
        var generatedType = CompileBookType(WithoutTablesExcelFilePath, "テーブルなしBook");

        // 生成元にテーブルや定義名はなく、開くファイルでは必要なシートだけが不足します。
        var tested =
            () =>
            {
                using var book =
                    generatedType.InvokeStaticMethod<Workbook>(
                        "Open", DefinedNamesExcelFilePath);
            };

        // リフレクション経由の呼び出しでは、Openの例外がInnerExceptionに入ります。
        tested.Should().Throw<TargetInvocationException>()
            .WithInnerException<InvalidDataException>();
    }

    /// <summary>生成されたBook型は必要なテーブルがないファイルをOpenすると<see cref="InvalidDataException"/> が報告されることを確認します。</summary>
    [Fact]
    public void 生成されたBook型は必要なテーブルがないファイルをOpenすると失敗します()
    {
        var generatedType = CompileBookType(BasicStructureExcelFilePath, "BasicStructureBook");

        // SalesDataとProductMasterはありますが、sales_detailとProductListはありません。
        var tested =
            () =>
            {
                using var book =
                    generatedType.InvokeStaticMethod<Workbook>(
                        "Open", WithoutTablesExcelFilePath);
            };

        tested.Should().Throw<TargetInvocationException>()
            .WithInnerException<InvalidDataException>();
    }

    /// <summary>生成されたBook型は必要なテーブル列がないファイルをOpenすると<see cref="InvalidDataException"/> が報告されることを確認します。</summary>
    [Fact]
    public void 生成されたBook型は必要なテーブル列がないファイルをOpenすると失敗します()
    {
        var generatedType = CompileBookType(BasicStructureExcelFilePath, "BasicStructureBook");

        // シートとテーブルは同じですが、sales_detailのDescription列がありません。
        var tested =
            () =>
            {
                using var book =
                    generatedType.InvokeStaticMethod<Workbook>(
                        "Open", @"TestData\コード生成\列不足.xlsx");
            };

        tested.Should().Throw<TargetInvocationException>()
            .WithInnerException<InvalidDataException>();
    }

    /// <summary>生成されたBook型は必要なブックスコープの定義名がないファイルをOpenすると<see cref="InvalidDataException"/> が報告されることを確認します。</summary>
    [Fact]
    public void 生成されたBook型は必要なブックスコープの定義名がないファイルをOpenすると失敗します()
    {
        var generatedType = CompileBookType(DefinedNamesExcelFilePath, "定義名Book");

        // シートとテーブル、main_cellはありますが、main_rangeとtotalはありません。
        var tested =
            () =>
            {
                using var book =
                    generatedType.InvokeStaticMethod<Workbook>(
                        "Open", IntegratedExcelFilePath);
            };

        tested.Should().Throw<TargetInvocationException>()
            .WithInnerException<InvalidDataException>();
    }

    /// <summary>生成されたBook型は単一セルのブック定義名が複数セルに変わったファイルをOpenすると<see cref="InvalidDataException"/> が報告されることを確認します。</summary>
    /// <param name="allowMissingTargets">生成ブックを開くときに、欠落したテーブルや列を許容するかどうか。</param>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void 生成されたBook型は単一セルのブック定義名が複数セルに変わったファイルをOpenすると失敗します(
        bool allowMissingTargets)
    {
        var generatedType = CompileBookType(DefinedNamesExcelFilePath, "定義名Book");

        // main_cellの参照先だけがE1からE1:F1へ広がり、他の構造と値は同じです。
        var tested =
            () =>
            {
                using var book =
                    generatedType.InvokeStaticMethod<Workbook>(
                        "Open", @"TestData\コード生成\単一セル定義名の範囲化\定義名.xlsx", allowMissingTargets);
            };

        tested.Should().Throw<TargetInvocationException>()
            .WithInnerException<InvalidDataException>();
    }

    /// <summary>生成されたBook型は必要なシートローカルの定義名がないファイルをOpenすると<see cref="InvalidDataException"/> が報告されることを確認します。</summary>
    [Fact]
    public void 生成されたBook型は必要なシートローカルの定義名がないファイルをOpenすると失敗します()
    {
        var generatedType = CompileBookType(DefinedNamesWithSheetScopeExcelFilePath, "定義名Book");

        // シート、テーブル、ブックスコープの定義名は同じですが、sales_dataのlocal_cellはありません。
        var tested =
            () =>
            {
                using var book =
                    generatedType.InvokeStaticMethod<Workbook>(
                        "Open", DefinedNamesExcelFilePath);
            };

        tested.Should().Throw<TargetInvocationException>()
            .WithInnerException<InvalidDataException>();
    }

    /// <summary>生成されたBook型は単一セルのシートローカル定義名が複数セルに変わったファイルをOpenすると<see cref="InvalidDataException"/> が報告されることを確認します。</summary>
    /// <param name="allowMissingTargets">生成ブックを開くときに、欠落したテーブルや列を許容するかどうか。</param>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void 生成されたBook型は単一セルのシートローカル定義名が複数セルに変わったファイルをOpenすると失敗します(
        bool allowMissingTargets)
    {
        var generatedType = CompileBookType(DefinedNamesWithSheetScopeExcelFilePath, "定義名Book");

        // sales_dataのlocal_cellだけがA2からA2:B2へ広がり、他の構造と値は同じです。
        var tested =
            () =>
            {
                using var book =
                    generatedType.InvokeStaticMethod<Workbook>(
                        "Open", @"TestData\コード生成\シートローカル単一セル定義名の範囲化\定義名.xlsx", allowMissingTargets);
            };

        tested.Should().Throw<TargetInvocationException>()
            .WithInnerException<InvalidDataException>();
    }

    /// <summary>生成されたBook型は同名のブック定義名があっても必要なシートローカル定義名がなければOpenに<see cref="InvalidDataException"/> が報告されることを確認します。</summary>
    [Fact]
    public void 生成されたBook型は同名のブック定義名があっても必要なシートローカル定義名がなければOpenに失敗します()
    {
        var generatedType =
            CompileBookType(
                @"TestData\コード生成\定義名.xlsx",
                "定義名Book",
                options => options.NameMappings = new() { ["sales_data.total"] = "SheetTotal" });

        // totalはブックスコープにだけ存在し、sales_dataではsheet_totalという別名です。
        // その他のシート、テーブル、定義名は生成元と一致します。
        var tested =
            () =>
            {
                using var book =
                    generatedType.InvokeStaticMethod<Workbook>(
                        "Open", DefinedNamesWithoutCollisionsExcelFilePath);
            };

        tested.Should().Throw<TargetInvocationException>()
            .WithInnerException<InvalidDataException>();
    }

    /// <summary>生成されたBook型は別シートの同名定義名を必要なシートローカル定義名の代わりにしません。</summary>
    [Fact]
    public void 生成されたBook型は別シートの同名定義名を必要なシートローカル定義名の代わりにしません()
    {
        var generatedType = CompileBookType(DefinedNamesWithSheetScopeExcelFilePath, "定義名Book");

        // local_cellの参照先は同じsales_data!A2ですが、所属はproduct_masterです。
        var tested =
            () =>
            {
                using var book =
                    generatedType.InvokeStaticMethod<Workbook>(
                        "Open", @"TestData\コード生成\別シートローカル定義名\定義名.xlsx");
            };

        tested.Should().Throw<TargetInvocationException>()
            .WithInnerException<InvalidDataException>();
    }

    /// <summary>生成されたBook型は生成元になかったテーブルや列や定義名が追加されてもOpenできます。</summary>
    /// <param name="sourceExcelFilePath">Book型を生成するためのテンプレートのパス。</param>
    /// <param name="bookTypeName">生成元の構造を持ち、実行時の入力を開くBook型の名前。</param>
    /// <param name="openedExcelFilePath">生成済みBook型を使って実行時に開くファイルのパス。</param>
    [Theory]
    [InlineData(WithoutTablesExcelFilePath, "テーブルなしBook", BasicStructureExcelFilePath)]
    [InlineData(@"TestData\コード生成\列不足.xlsx", "列不足Book", BasicStructureExcelFilePath)]
    [InlineData(DefinedNamesExcelFilePath, "定義名Book", DefinedNamesWithSheetScopeExcelFilePath)]
    public void 生成されたBook型は生成元になかったテーブルや列や定義名が追加されてもOpenできます(
        string sourceExcelFilePath,
        string bookTypeName,
        string openedExcelFilePath)
    {
        var generatedType =
            GeneratedCodeInspection
                .AssemblyFrom(GeneratedCodeInspection.GenerateSources(sourceExcelFilePath))
                .GeneratedType(bookTypeName);

        var tested =
            () =>
            {
                using var book = generatedType.InvokeStaticMethod<Workbook>("Open", openedExcelFilePath);
            };

        tested.Should().NotThrow();
    }

    /// <summary>生成されたBook型は複数セルの定義名が単一セルに変わってもOpenできます。</summary>
    /// <param name="sourceExcelFilePath">Book型を生成するためのテンプレートのパス。</param>
    /// <param name="openedExcelFilePath">生成済みBook型を使って実行時に開くファイルのパス。</param>
    [Theory]
    [InlineData(@"TestData\コード生成\単一セル定義名の範囲化\定義名.xlsx", DefinedNamesExcelFilePath)]
    [InlineData(@"TestData\コード生成\シートローカル単一セル定義名の範囲化\定義名.xlsx", DefinedNamesWithSheetScopeExcelFilePath)]
    public void 生成されたBook型は複数セルの定義名が単一セルに変わってもOpenできます(
        string sourceExcelFilePath,
        string openedExcelFilePath)
    {
        var generatedType =
            GeneratedCodeInspection
                .AssemblyFrom(GeneratedCodeInspection.GenerateSources(sourceExcelFilePath))
                .GeneratedType("定義名Book");

        var tested =
            () =>
            {
                using var book = generatedType.InvokeStaticMethod<Workbook>("Open", openedExcelFilePath);
            };

        tested.Should().NotThrow();
    }

    /// <summary>生成されたBookは単一セルへ縮小した定義名もDataの範囲として読み込みます。</summary>
    [Fact]
    public void 生成されたBookは単一セルへ縮小した定義名もDataの範囲として読み込みます()
    {
        using var book =
            GeneratedCodeInspection
                .AssemblyFrom(GeneratedCodeInspection.GenerateSources(
                    @"TestData\コード生成\単一セル定義名の範囲化\定義名.xlsx"))
                .GeneratedType("定義名Book")
                .InvokeStaticMethod<Workbook>("Open", DefinedNamesExcelFilePath);
        dynamic bookAccessor = book;
        dynamic dataAccessor = bookAccessor.Read();
        IEnumerable<IEnumerable<object?>> tested = dataAccessor.MainCell;

        tested.Should().ContainSingle().Which.Should().Equal("main");
    }

    /// <summary>生成されたBookはDataの範囲から単一セルへ縮小した定義名を置換します。</summary>
    [Fact]
    public void 生成されたBookはDataの範囲から単一セルへ縮小した定義名を置換します()
    {
        using var temporaryFiles = new TemporaryExcelFiles();
        using var book =
            GeneratedCodeInspection
                .AssemblyFrom(GeneratedCodeInspection.GenerateSources(
                    @"TestData\コード生成\単一セル定義名の範囲化\定義名.xlsx"))
                .GeneratedType("定義名Book")
                .InvokeStaticMethod<Workbook>("Open", temporaryFiles.Copy(DefinedNamesExcelFilePath));
        dynamic bookAccessor = book;
        dynamic dataAccessor = bookAccessor.Read();
        IEnumerable<IEnumerable<object?>> replacement = [["changed"]];
        dataAccessor.MainCell = replacement;

        bookAccessor.Replace(dataAccessor);

        (book.Cell["main_cell"].Value as object).Should().Be("changed");
    }

    /// <summary>生成されたBook型は定義名の参照位置だけが変わってもOpenできます。</summary>
    [Fact]
    public void 生成されたBook型は定義名の参照位置だけが変わってもOpenできます()
    {
        var generatedType =
            GeneratedCodeInspection
                .AssemblyFrom(GeneratedCodeInspection.GenerateSources(DefinedNamesWithoutCollisionsExcelFilePath))
                .GeneratedType("定義名Book");

        // main_cellはE1からF1へ、local_cellはA2からB2へ移動しています。
        var tested =
            () =>
            {
                using var book =
                    generatedType.InvokeStaticMethod<Workbook>(
                        "Open", @"TestData\コード生成\定義名参照位置変更\定義名.xlsx");
            };

        tested.Should().NotThrow();
    }

    /// <summary>生成されたBook型はテーブルのデータ行が減っても空になってもOpenできます。</summary>
    /// <param name="excelFilePath">このケースの入力となるExcelファイルのパス。</param>
    [Theory]
    [InlineData(@"TestData\コード生成\データ行減少.xlsx")]
    [InlineData(@"TestData\コード生成\データ行なし.xlsx")]
    public void 生成されたBook型はテーブルのデータ行が減っても空になってもOpenできます(string excelFilePath)
    {
        var generatedType =
            GeneratedCodeInspection
                .AssemblyFrom(GeneratedCodeInspection.GenerateSources(BasicStructureExcelFilePath))
                .GeneratedType("BasicStructureBook");

        var tested =
            () =>
            {
                using var book = generatedType.InvokeStaticMethod<Workbook>("Open", excelFilePath);
            };

        tested.Should().NotThrow();
    }

    /// <summary>生成されたBook型は必要なテーブルが別シートへ移動してもOpenできます。</summary>
    [Fact]
    public void 生成されたBook型は必要なテーブルが別シートへ移動してもOpenできます()
    {
        var generatedType = CompileBookType(BasicStructureExcelFilePath, "BasicStructureBook");

        var tested =
            () =>
            {
                using var book =
                    generatedType.InvokeStaticMethod<Workbook>(
                        "Open", @"TestData\コード生成\テーブル所属シート変更.xlsx");
            };

        tested.Should().NotThrow();
    }

    /// <summary>生成されたBook型は別テーブルの同名列を必要な列の代わりにしません。</summary>
    [Fact]
    public void 生成されたBook型は別テーブルの同名列を必要な列の代わりにしません()
    {
        var generatedType = CompileBookType(BasicStructureExcelFilePath, "BasicStructureBook");

        // DescriptionはProductListにだけあり、sales_detailにはありません。
        var tested =
            () =>
            {
                using var book =
                    generatedType.InvokeStaticMethod<Workbook>(
                        "Open", @"TestData\コード生成\別テーブルに同名列.xlsx");
            };

        tested.Should().Throw<TargetInvocationException>()
            .WithInnerException<InvalidDataException>();
    }

    /// <summary>生成されたBook型はテーブルの列順だけが変わってもOpenできます。</summary>
    [Fact]
    public void 生成されたBook型はテーブルの列順だけが変わってもOpenできます()
    {
        var generatedType =
            GeneratedCodeInspection
                .AssemblyFrom(GeneratedCodeInspection.GenerateSources(BasicStructureExcelFilePath))
                .GeneratedType("BasicStructureBook");

        var tested =
            () =>
            {
                using var book =
                    generatedType.InvokeStaticMethod<Workbook>(
                        "Open", @"TestData\コード生成\列順変更.xlsx");
            };

        tested.Should().NotThrow();
    }

    /// <summary>生成されたBook型は構造の検証でOpenに失敗するとファイルを解放します。</summary>
    [Fact]
    public void 生成されたBook型は構造の検証でOpenに失敗するとファイルを解放します()
    {
        using var temporaryFiles = new TemporaryExcelFiles();
        var excelFilePath = temporaryFiles.Copy(DefinedNamesExcelFilePath);
        var generatedType = CompileBookType(DefinedNamesWithSheetScopeExcelFilePath, "定義名Book");

        var openBook =
            () =>
            {
                using var book = generatedType.InvokeStaticMethod<Workbook>("Open", excelFilePath);
            };

        openBook.Should().Throw<TargetInvocationException>()
            .WithInnerException<InvalidDataException>();

        var tested =
            () =>
            {
                using var stream = File.Open(excelFilePath, FileMode.Open, FileAccess.ReadWrite, FileShare.None);
            };

        tested.Should().NotThrow();
    }

    /// <summary>生成されたBook型は構造の検証条件の評価中に例外が発生してもファイルを解放します。</summary>
    [Fact]
    public void 生成されたBook型は構造の検証条件の評価中に例外が発生してもファイルを解放します()
    {
        using var temporaryFiles = new TemporaryExcelFiles();
        var excelFilePath = temporaryFiles.Copy(@"TestData\テーブル範囲属性省略.xlsx");
        var generatedType = CompileBookType(@"TestData\テーブル.xlsx", "テーブルBook");

        var openBook =
            () =>
            {
                using var book = generatedType.InvokeStaticMethod<Workbook>("Open", excelFilePath);
            };

        openBook.Should().Throw<TargetInvocationException>()
            .WithInnerException<InvalidDataException>();

        var openFileExclusively =
            () =>
            {
                using var stream = File.Open(excelFilePath, FileMode.Open, FileAccess.ReadWrite, FileShare.None);
            };

        try
        {
            openFileExclusively.Should().NotThrow();
        }
        finally
        {
            GC.Collect();
            GC.WaitForPendingFinalizers();
        }
    }

    /// <summary>生成されたBook型は必要なシートがないStreamをOpenすると<see cref="InvalidDataException"/> が報告されることを確認します。</summary>
    [Fact]
    public void 生成されたBook型は必要なシートがないStreamをOpenすると失敗します()
    {
        var generatedType = CompileBookType(WithoutTablesExcelFilePath, "テーブルなしBook");

        // 生成元にテーブルや定義名はなく、開くStreamでは必要なシートだけが不足します。
        using var stream = new MemoryStream(File.ReadAllBytes(DefinedNamesExcelFilePath));
        var tested =
            () =>
            {
                using var book = generatedType.InvokeStaticMethod<Workbook>("Open", stream);
            };

        // リフレクション経由の呼び出しでは、Openの例外がInnerExceptionに入ります。
        tested.Should().Throw<TargetInvocationException>()
            .WithInnerException<InvalidDataException>();
    }

    /// <summary>生成されたBook型は構造の検証でOpenに失敗しても呼び出し側のStreamを閉じません。</summary>
    [Fact]
    public void 生成されたBook型は構造の検証でOpenに失敗しても呼び出し側のStreamを閉じません()
    {
        using var stream = new MemoryStream(File.ReadAllBytes(DefinedNamesExcelFilePath));
        var generatedType = CompileBookType(DefinedNamesWithSheetScopeExcelFilePath, "定義名Book");

        var openBook =
            () =>
            {
                using var book = generatedType.InvokeStaticMethod<Workbook>("Open", stream);
            };

        openBook.Should().Throw<TargetInvocationException>()
            .WithInnerException<InvalidDataException>();

        stream.CanRead.Should().BeTrue();
    }

    /// <summary>生成されたBook型はStreamから開けます。</summary>
    [Fact]
    public void 生成されたBook型はStreamから開けます()
    {
        using var stream =
            new MemoryStream(
                File.ReadAllBytes(BasicStructureExcelFilePath));

        using var tested =
            GeneratedCodeInspection
                .AssemblyFrom(
                    GeneratedCodeInspection.GenerateSources(
                        BasicStructureExcelFilePath))
                .GeneratedType("BasicStructureBook")
                .InvokeStaticMethod<Workbook>("Open", stream);

        tested.Sheets.Keys
            .Should().Equal("SalesData", "ProductMaster");
    }

    /// <summary>生成されたBookのReadとReplaceはCS0109をエラーとしてもコンパイルできます。</summary>
    [Fact]
    public void 生成されたBookのReadとReplaceはCS0109をエラーとしてもコンパイルできます()
    {
        var action =
            () => GeneratedSourceCompiler.Compile(
                GeneratedCodeInspection.GenerateSources(BasicStructureExcelFilePath),
                warningsAsErrors: ["CS0109"]);

        action.Should().NotThrow();
    }

    /// <summary>生成されたBookはDataを型引数なしで読み込みます。</summary>
    [Fact]
    public void 生成されたBookはDataを型引数なしで読み込みます()
    {
        using var book =
            GeneratedCodeInspection
                .AssemblyFrom(
                    GeneratedCodeInspection.GenerateSources(
                        DefinedNamesExcelFilePath))
                .GeneratedInstance<Workbook>(
                    "定義名Book",
                    DefinedNamesExcelFilePath);
        dynamic bookAccessor = book;
        dynamic dataAccessor = bookAccessor.Read();
        object? tested = dataAccessor.MainCell;

        tested.Should().Be("main");
    }

    /// <summary>生成されたBookはシートローカルの単一セル定義名をDataへ読み込みます。</summary>
    [Fact]
    public void 生成されたBookはシートローカルの単一セル定義名をDataへ読み込みます()
    {
        using var book =
            GeneratedCodeInspection
                .AssemblyFrom(
                    GeneratedCodeInspection.GenerateSources(
                        DefinedNamesWithSheetScopeExcelFilePath))
                .GeneratedInstance<Workbook>(
                    "定義名Book",
                    DefinedNamesWithSheetScopeExcelFilePath);
        dynamic bookAccessor = book;
        dynamic dataAccessor = bookAccessor.Read();
        object? tested = dataAccessor.LocalCell;

        tested.Should().Be(1d);
    }

    /// <summary>生成されたBookはシートローカルの複数セル定義名をDataへ読み込みます。</summary>
    [Fact]
    public void 生成されたBookはシートローカルの複数セル定義名をDataへ読み込みます()
    {
        using var book =
            GeneratedCodeInspection
                .AssemblyFrom(
                    GeneratedCodeInspection.GenerateSources(
                        DefinedNamesWithoutCollisionsExcelFilePath))
                .GeneratedInstance<Workbook>(
                    "定義名Book",
                    DefinedNamesWithoutCollisionsExcelFilePath);
        dynamic bookAccessor = book;
        dynamic dataAccessor = bookAccessor.Read();
        IEnumerable<IEnumerable<object?>> tested = dataAccessor.LocalRange;
        var rows =
            tested
                .Select(it => it.ToArray())
                .ToArray();

        rows.Should().HaveCount(2);
        rows[0].Should().Equal(1d, 10.5d);
        rows[1].Should().Equal(2d, 20.5d);
    }

    /// <summary>生成されたBookはData型を明記せず置換できます。</summary>
    [Fact]
    public void 生成されたBookはData型を明記せず置換できます()
    {
        GeneratedSourceCompiler.Compile(
            [
                .. GeneratedCodeInspection.GenerateSources(
                    DefinedNamesExcelFilePath),
                """
                namespace Generated;

                public static class Usage
                {
                    public static void Replace(定義名Book book) =>
                        book.Replace(new()
                        {
                            MainCell = "changed"
                        });
                }
                """
            ]);
    }

    /// <summary>生成されたBookはDataからシートローカルの単一セル定義名を置換します。</summary>
    [Fact]
    public void 生成されたBookはDataからシートローカルの単一セル定義名を置換します()
    {
        using var temporaryFiles = new TemporaryExcelFiles();
        var filePath =
            temporaryFiles.Copy(
                DefinedNamesWithSheetScopeExcelFilePath);

        using (var tested =
            GeneratedCodeInspection
                       .AssemblyFrom(
                           GeneratedCodeInspection.GenerateSources(
                               DefinedNamesWithSheetScopeExcelFilePath))
                       .GeneratedInstance<Workbook>(
                           "定義名Book",
                           filePath))
        {
            dynamic bookAccessor = tested;
            dynamic dataAccessor = bookAccessor.Read();
            dataAccessor.LocalCell = 2d;

            bookAccessor.Replace(dataAccessor);
            tested.Save();
        }

        using var savedBook = Workbook.Open(filePath);

        (savedBook.Sheets["sales_data"].Cell["local_cell"].Value as object)
            .Should().Be(2d);
    }

    /// <summary>生成されたBookはDataからシートローカルの複数セル定義名を置換します。</summary>
    [Fact]
    public void 生成されたBookはDataからシートローカルの複数セル定義名を置換します()
    {
        using var temporaryFiles = new TemporaryExcelFiles();
        var filePath =
            temporaryFiles.Copy(
                DefinedNamesWithoutCollisionsExcelFilePath);
        using var book =
            GeneratedCodeInspection
                .AssemblyFrom(
                    GeneratedCodeInspection.GenerateSources(
                        DefinedNamesWithoutCollisionsExcelFilePath))
                .GeneratedInstance<Workbook>(
                    "定義名Book",
                    filePath);
        dynamic bookAccessor = book;
        dynamic dataAccessor = bookAccessor.Read();
        IEnumerable<IEnumerable<object?>> replacement =
            [
                [3d, 30.5d],
                [4d, 40.5d]
            ];
        dataAccessor.LocalRange = replacement;

        bookAccessor.Replace(dataAccessor);

        book.Sheets["sales_data"].Range["local_range"].Values
            .Should().BeEquivalentTo(
                replacement,
                options => options.WithStrictOrdering());
    }

    /// <summary>Sheetはそのシートに属するExcelテーブルを型付きプロパティとして公開します。</summary>
    [Fact]
    public void Sheetはそのシートに属するExcelテーブルを型付きプロパティとして公開します()
    {
        var generatedAssembly =
            GeneratedCodeInspection.AssemblyFrom(
                GeneratedCodeInspection.GenerateSources(BasicStructureExcelFilePath));

        var sheetType = generatedAssembly.GeneratedType("SalesDataSheet");
        var tested = sheetType.GetProperty("SalesDetail");

        tested.Should().NotBeNull();
        tested.PropertyType.Should().Be(
            generatedAssembly.GeneratedType("SalesDetailTable"));
        sheetType.GetProperty("ProductList").Should().BeNull();
    }

    /// <summary>SheetはExcelテーブルプロパティから型付きTableを取得します。</summary>
    [Fact]
    public void SheetはExcelテーブルプロパティから型付きTableを取得します()
    {
        using var book =
            GeneratedCodeInspection
                .AssemblyFrom(
                    GeneratedCodeInspection.GenerateSources(BasicStructureExcelFilePath))
                .GeneratedInstance<Workbook>("BasicStructureBook");

        dynamic bookAccessor = book;
        var tested = bookAccessor.SalesData.SalesDetail as object;

        tested.Should().NotBeNull();
    }

    /// <summary>生成されたSheet型からWorksheetの非型付きAPIも使用できます。</summary>
    [Fact]
    public void 生成されたSheet型からWorksheetの非型付きAPIも使用できます()
    {
        using var book =
            GeneratedCodeInspection
                .AssemblyFrom(
                    GeneratedCodeInspection.GenerateSources(
                        BasicStructureExcelFilePath))
                .GeneratedInstance<Workbook>("BasicStructureBook");

        dynamic bookAccessor = book;
        Worksheet tested = bookAccessor.SalesData;

        tested.Name.Should().NotBeNull();
        tested.Book.Should().NotBeNull();
        tested.Cell.Should().NotBeNull();
        tested.Range.Should().NotBeNull();
        tested.Cells.Should().NotBeNull();
    }

    /// <summary>
    /// Openの検証とは別に、各ケースの設定で生成したソースをその場でコンパイルします。
    /// </summary>
    static Type CompileBookType(
        string sourcePath,
        string expectedTypeName,
        Action<CodeGenerationOptions>? configure = null) =>
        GeneratedCodeInspection.AssemblyFrom(GeneratedCodeInspection.GenerateSources(sourcePath, configure))
            .GeneratedType(expectedTypeName);
}
