using AwesomeAssertions;
using Marimo.SpreadsheetAsData;
using Marimo.SpreadsheetAsData.CodeGeneration.Test.テスト補助;
using Xunit;

namespace Marimo.SpreadsheetAsData.CodeGeneration.Test;

/// <summary>名前辞書の優先順位と、生成名を変更した場合の元のExcel項目との対応を検証します。</summary>
public sealed class コード生成名前設定のテスト
{
    /// <summary>「簡易名前置換」ブックを生成器の入力として使うためのパスです。</summary>
    const string SimpleNameMappingsExcelFilePath = @"TestData\コード生成\簡易名前置換.xlsx";
    /// <summary>「文脈付き名前置換」ブックを生成器の入力として使うためのパスです。</summary>
    const string ContextualNameMappingsExcelFilePath = @"TestData\コード生成\文脈付き名前置換.xlsx";
    /// <summary>「定義名」ブックを生成器の入力として使うためのパスです。</summary>
    const string DefinedNamesWithoutCollisionsExcelFilePath = @"TestData\コード生成\衝突なし\定義名.xlsx";

    /// <summary>書式文字を含む定義名から生成Dataプロパティへ値を読み込みます。</summary>
    [Fact]
    public void 書式文字を含む定義名から生成Dataプロパティへ値を読み込みます()
    {
        const string excelFilePath = @"TestData\コード生成\FormattingCharacter.xlsx";
        using var book =
            GeneratedCodeInspection
                .AssemblyFrom(GeneratedCodeInspection.GenerateSources(excelFilePath))
                .GeneratedInstance<Workbook>("FormattingCharacterBook", excelFilePath);
        dynamic bookAccessor = book;
        dynamic dataAccessor = bookAccessor.Read();
        object tested = dataAccessor.CustomerName;

        tested.Should().Be("直接文字列");
    }

    /// <summary>NameMappingsは自動名前変換より優先されます。</summary>
    [Fact]
    public void NameMappingsは自動名前変換より優先されます()
    {
        GeneratedCodeInspection
            .GenerateSources(
                SimpleNameMappingsExcelFilePath,
                options => options.NameMappings["cust_id"] = "CustomerID")
            .TypeDeclaration("SalesDetail")
            .PropertyNames.Should().ContainSingle(it => it == "CustomerID");
    }

    /// <summary>NameMappingsはExcelテーブル名へ適用されます。</summary>
    [Fact]
    public void NameMappingsはExcelテーブル名へ適用されます()
    {
        var tested =
            GeneratedCodeInspection.SyntaxFrom(
                GeneratedCodeInspection.GenerateSources(
                    SimpleNameMappingsExcelFilePath,
                    options => options.NameMappings["sales_detail"] = "OrderLine"));

        tested.TypeNames.Should().Contain(["OrderLine", "OrderLineTable"]);
        tested.GeneratedType("簡易名前置換Book")
            .PropertyNames.Should().ContainSingle(it => it == "OrderLine");
        tested.GeneratedType("DataSheet")
            .PropertyNames.Should().ContainSingle(it => it == "OrderLine");
        tested.GeneratedType("簡易名前置換Data")
            .PropertyNames.Should().ContainSingle(it => it == "OrderLine");
    }

    /// <summary>NameMappingsは辞書を代入して設定できます。</summary>
    [Fact]
    public void NameMappingsは辞書を代入して設定できます()
    {
        GeneratedCodeInspection
            .GenerateSources(
                SimpleNameMappingsExcelFilePath,
                options =>
                    options.NameMappings =
                        new()
                        {
                            ["cust_id"] = "CustomerID"
                        })
            .TypeDeclaration("SalesDetail")
            .PropertyNames.Should().ContainSingle(it => it == "CustomerID");
    }

    /// <summary>NameMappingsは対象種類を指定せず同じ元名へ適用されます。</summary>
    [Fact]
    public void NameMappingsは対象種類を指定せず同じ元名へ適用されます()
    {
        var sources =
            GeneratedCodeInspection.GenerateSources(
                SimpleNameMappingsExcelFilePath,
                options => options.NameMappings["data"] = "MappedData");

        GeneratedCodeInspection.SyntaxFrom(sources).TypeNames.Should().ContainSingle(it => it == "MappedDataSheet");
        sources.TypeDeclaration("簡易名前置換Book")
            .PropertyNames.Should().ContainSingle(it => it == "MappedData");
    }

    /// <summary>NameMappingsは文脈付きキーで同じ元列名をテーブルごとに異なる名前へ変更できます。</summary>
    [Fact]
    public void NameMappingsは文脈付きキーで同じ元列名をテーブルごとに異なる名前へ変更できます()
    {
        var sources =
            GeneratedCodeInspection.GenerateSources(
                ContextualNameMappingsExcelFilePath,
                options =>
                    options.NameMappings =
                        new()
                        {
                            ["customers.id"] = "CustomerId",
                            ["products.id"] = "ProductId"
                        });

        sources.TypeDeclaration("Customers")
            .PropertyNames.Should().ContainSingle(it => it == "CustomerId");
        sources.TypeDeclaration("Products")
            .PropertyNames.Should().ContainSingle(it => it == "ProductId");
    }

    /// <summary>NameMappingsは文脈付きキーでブック定義名とシートローカル定義名を区別できます。</summary>
    [Fact]
    public void NameMappingsは文脈付きキーでブック定義名とシートローカル定義名を区別できます()
    {
        var sources =
            GeneratedCodeInspection.GenerateSources(
                ContextualNameMappingsExcelFilePath,
                options =>
                    options.NameMappings =
                        new()
                        {
                            ["book.total"] = "GrandTotal",
                            ["sales_data.total"] = "SheetTotal"
                        });

        sources.TypeDeclaration("文脈付き名前置換Book")
            .PropertyNames.Should().ContainSingle(it => it == "GrandTotal");
        sources.TypeDeclaration("SalesDataSheet")
            .PropertyNames.Should().ContainSingle(it => it == "SheetTotal");
    }

    /// <summary>NameMappingsは文脈付きキーを単純キーより優先します。</summary>
    [Fact]
    public void NameMappingsは文脈付きキーを単純キーより優先します()
    {
        GeneratedCodeInspection
            .GenerateSources(
                ContextualNameMappingsExcelFilePath,
                options =>
                    options.NameMappings =
                        new()
                        {
                            ["id"] = "MappedId",
                            ["customers.id"] = "CustomerId"
                        })
            .TypeDeclaration("Customers")
            .PropertyNames.Should().ContainSingle(it => it == "CustomerId");
    }

    /// <summary>NameMappingsで変更した生成DataプロパティへExcelテーブルの行データを読み込みます。</summary>
    [Fact]
    public void NameMappingsで変更した生成DataプロパティへExcelテーブルの行データを読み込みます()
    {
        using var book =
            GeneratedCodeInspection
                .AssemblyFrom(
                    GeneratedCodeInspection.GenerateSources(
                        SimpleNameMappingsExcelFilePath,
                        options =>
                            options.NameMappings =
                                new()
                                {
                                    ["sales_detail"] = "OrderLine",
                                    ["sales_detail.sales_detail"] = "SalesDetailValue"
                                }))
                .GeneratedInstance<Workbook>(
                    "簡易名前置換Book",
                    SimpleNameMappingsExcelFilePath);
        dynamic bookAccessor = book;
        dynamic dataAccessor = bookAccessor.Read();
        IEnumerable<object> rows = dataAccessor.OrderLine;
        dynamic rowAccessor = rows.Single();
        object? tested = rowAccessor.CustId;

        tested.Should().Be(1);
    }

    /// <summary>NameMappingsで変更した生成DataプロパティからExcelテーブルへ書き込みます。</summary>
    [Fact]
    public void NameMappingsで変更した生成DataプロパティからExcelテーブルへ書き込みます()
    {
        using var temporaryFiles = new TemporaryExcelFiles();
        using var book =
            GeneratedCodeInspection
                .AssemblyFrom(
                    GeneratedCodeInspection.GenerateSources(
                        SimpleNameMappingsExcelFilePath,
                        options =>
                            options.NameMappings =
                                new()
                                {
                                    ["sales_detail"] = "OrderLine",
                                    ["sales_detail.sales_detail"] = "SalesDetailValue"
                                }))
                .GeneratedInstance<Workbook>(
                    "簡易名前置換Book",
                    temporaryFiles.Copy(SimpleNameMappingsExcelFilePath));
        dynamic bookAccessor = book;
        var data = bookAccessor.Read();
        data.OrderLine = Enumerable.ToArray(data.OrderLine);
        data.OrderLine[0].CustId = 2;

        bookAccessor.Replace(data);

        (book.Tables["sales_detail"].Rows.Single()["cust_id"].Value as object)
            .Should().Be(2d);
    }

    /// <summary>NameMappingsで変更した生成Dataプロパティへ定義名の値を読み込みます。</summary>
    [Fact]
    public void NameMappingsで変更した生成Dataプロパティへ定義名の値を読み込みます()
    {
        using var book =
            GeneratedCodeInspection
                .AssemblyFrom(
                    GeneratedCodeInspection.GenerateSources(
                        DefinedNamesWithoutCollisionsExcelFilePath,
                        options => options.NameMappings["book.main_cell"] = "PrimaryCell"))
                .GeneratedInstance<Workbook>(
                    "定義名Book",
                    DefinedNamesWithoutCollisionsExcelFilePath);
        dynamic bookAccessor = book;
        dynamic dataAccessor = bookAccessor.Read();
        object? tested = dataAccessor.PrimaryCell;

        tested.Should().Be("main");
    }

    /// <summary>NameMappingsで変更した生成Dataプロパティから定義名へ書き込みます。</summary>
    [Fact]
    public void NameMappingsで変更した生成Dataプロパティから定義名へ書き込みます()
    {
        using var temporaryFiles = new TemporaryExcelFiles();
        using var book =
            GeneratedCodeInspection
                .AssemblyFrom(
                    GeneratedCodeInspection.GenerateSources(
                        DefinedNamesWithoutCollisionsExcelFilePath,
                        options => options.NameMappings["book.main_cell"] = "PrimaryCell"))
                .GeneratedInstance<Workbook>(
                    "定義名Book",
                    temporaryFiles.Copy(DefinedNamesWithoutCollisionsExcelFilePath));
        dynamic bookAccessor = book;
        dynamic dataAccessor = bookAccessor.Read();
        dataAccessor.PrimaryCell = "changed";

        bookAccessor.Replace(dataAccessor);

        (book.Cell["main_cell"].Value as object).Should().Be("changed");
    }

    /// <summary>NameMappingsで変更した生成Data範囲プロパティへ定義名の値を読み込みます。</summary>
    [Fact]
    public void NameMappingsで変更した生成Data範囲プロパティへ定義名の値を読み込みます()
    {
        using var book =
            GeneratedCodeInspection
                .AssemblyFrom(
                    GeneratedCodeInspection.GenerateSources(
                        DefinedNamesWithoutCollisionsExcelFilePath,
                        options => options.NameMappings["book.main_range"] = "PrimaryRange"))
                .GeneratedInstance<Workbook>(
                    "定義名Book",
                    DefinedNamesWithoutCollisionsExcelFilePath);
        dynamic bookAccessor = book;
        dynamic dataAccessor = bookAccessor.Read();
        IEnumerable<IEnumerable<object?>> tested = dataAccessor.PrimaryRange;
        var rows =
            tested
                .Select(it => it.ToArray())
                .ToArray();

        rows.Should().HaveCount(2);
        rows[0].Should().Equal("main", "range");
        rows[1].Should().Equal(100d, 200d);
    }

    /// <summary>NameMappingsで変更した生成Data範囲プロパティから定義名へ書き込みます。</summary>
    [Fact]
    public void NameMappingsで変更した生成Data範囲プロパティから定義名へ書き込みます()
    {
        using var temporaryFiles = new TemporaryExcelFiles();
        using var book =
            GeneratedCodeInspection
                .AssemblyFrom(
                    GeneratedCodeInspection.GenerateSources(
                        DefinedNamesWithoutCollisionsExcelFilePath,
                        options => options.NameMappings["book.main_range"] = "PrimaryRange"))
                .GeneratedInstance<Workbook>(
                    "定義名Book",
                    temporaryFiles.Copy(DefinedNamesWithoutCollisionsExcelFilePath));
        dynamic bookAccessor = book;
        dynamic dataAccessor = bookAccessor.Read();
        IEnumerable<IEnumerable<object?>> replacement =
            [
                ["changed", "values"],
                [300d, 400d]
            ];
        dataAccessor.PrimaryRange = replacement;

        bookAccessor.Replace(dataAccessor);

        book.Range["main_range"].Values
            .Should().BeEquivalentTo(
                replacement,
                options => options.WithStrictOrdering());
    }

    /// <summary>文脈付きNameMappingsで変更した生成Dataプロパティへシートローカル定義名の値を読み込みます。</summary>
    [Fact]
    public void 文脈付きNameMappingsで変更した生成Dataプロパティへシートローカル定義名の値を読み込みます()
    {
        using var book =
            GeneratedCodeInspection
                .AssemblyFrom(
                    GeneratedCodeInspection.GenerateSources(
                        DefinedNamesWithoutCollisionsExcelFilePath,
                        options => options.NameMappings["sales_data.local_cell"] = "PrimaryLocalCell"))
                .GeneratedInstance<Workbook>(
                    "定義名Book",
                    DefinedNamesWithoutCollisionsExcelFilePath);
        dynamic bookAccessor = book;
        dynamic dataAccessor = bookAccessor.Read();
        object? tested = dataAccessor.PrimaryLocalCell;

        tested.Should().Be(1d);
    }

    /// <summary>文脈付きNameMappingsで変更した生成Dataプロパティからシートローカル定義名へ書き込みます。</summary>
    [Fact]
    public void 文脈付きNameMappingsで変更した生成Dataプロパティからシートローカル定義名へ書き込みます()
    {
        using var temporaryFiles = new TemporaryExcelFiles();
        using var book =
            GeneratedCodeInspection
                .AssemblyFrom(
                    GeneratedCodeInspection.GenerateSources(
                        DefinedNamesWithoutCollisionsExcelFilePath,
                        options => options.NameMappings["sales_data.local_cell"] = "PrimaryLocalCell"))
                .GeneratedInstance<Workbook>(
                    "定義名Book",
                    temporaryFiles.Copy(DefinedNamesWithoutCollisionsExcelFilePath));
        dynamic bookAccessor = book;
        dynamic dataAccessor = bookAccessor.Read();
        dataAccessor.PrimaryLocalCell = 2d;

        bookAccessor.Replace(dataAccessor);

        (book.Sheets["sales_data"].Cell["local_cell"].Value as object)
            .Should().Be(2d);
    }

    /// <summary>文脈付きNameMappingsで変更した生成Data範囲プロパティへシートローカル定義名の値を読み込みます。</summary>
    [Fact]
    public void 文脈付きNameMappingsで変更した生成Data範囲プロパティへシートローカル定義名の値を読み込みます()
    {
        using var book =
            GeneratedCodeInspection
                .AssemblyFrom(
                    GeneratedCodeInspection.GenerateSources(
                        DefinedNamesWithoutCollisionsExcelFilePath,
                        options => options.NameMappings["sales_data.local_range"] = "PrimaryLocalRange"))
                .GeneratedInstance<Workbook>(
                    "定義名Book",
                    DefinedNamesWithoutCollisionsExcelFilePath);
        dynamic bookAccessor = book;
        dynamic dataAccessor = bookAccessor.Read();
        IEnumerable<IEnumerable<object?>> tested = dataAccessor.PrimaryLocalRange;
        var rows =
            tested
                .Select(it => it.ToArray())
                .ToArray();

        rows.Should().HaveCount(2);
        rows[0].Should().Equal(1d, 10.5d);
        rows[1].Should().Equal(2d, 20.5d);
    }

    /// <summary>文脈付きNameMappingsで変更した生成Data範囲プロパティからシートローカル定義名へ書き込みます。</summary>
    [Fact]
    public void 文脈付きNameMappingsで変更した生成Data範囲プロパティからシートローカル定義名へ書き込みます()
    {
        using var temporaryFiles = new TemporaryExcelFiles();
        using var book =
            GeneratedCodeInspection
                .AssemblyFrom(
                    GeneratedCodeInspection.GenerateSources(
                        DefinedNamesWithoutCollisionsExcelFilePath,
                        options => options.NameMappings["sales_data.local_range"] = "PrimaryLocalRange"))
                .GeneratedInstance<Workbook>(
                    "定義名Book",
                    temporaryFiles.Copy(DefinedNamesWithoutCollisionsExcelFilePath));
        dynamic bookAccessor = book;
        dynamic dataAccessor = bookAccessor.Read();
        IEnumerable<IEnumerable<object?>> replacement =
            [
                [3d, 30.5d],
                [4d, 40.5d]
            ];
        dataAccessor.PrimaryLocalRange = replacement;

        bookAccessor.Replace(dataAccessor);

        book.Sheets["sales_data"].Range["local_range"].Values
            .Should().BeEquivalentTo(
                replacement,
                options => options.WithStrictOrdering());
    }
}
