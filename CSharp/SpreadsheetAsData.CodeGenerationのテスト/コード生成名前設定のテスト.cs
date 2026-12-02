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
            GeneratedCodeInspection.CompileAssembly(excelFilePath)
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

    /// <summary>NameMappingsの単純キーは同じ元名のテーブルと列に適用されます。</summary>
    [Fact]
    public void NameMappingsの単純キーは同じ元名のテーブルと列に適用されます()
    {
        var tested =
            GeneratedCodeInspection.SyntaxFrom(
                GeneratedCodeInspection.GenerateSources(
                    SimpleNameMappingsExcelFilePath,
                    options => options.NameMappings["sales_detail"] = "OrderLine"));

        // 生成された行型と列プロパティが同名になるため、構文上の宣言を確認します。
        tested.TypeNames.Should().Contain(["OrderLine", "OrderLineTable"]);
        tested.GeneratedType("OrderLine").PropertyNames.Should().ContainSingle(it => it == "OrderLine");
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

    /// <summary>NameMappingsの単純キーはシートの型名とBookのプロパティ名に適用されます。</summary>
    [Fact]
    public void NameMappingsの単純キーはシートの型名とBookのプロパティ名に適用されます()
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
        using var book = テーブル名を変更したBookを開く(SimpleNameMappingsExcelFilePath);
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
        using var book = テーブル名を変更したBookを開く(temporaryFiles.Copy(SimpleNameMappingsExcelFilePath));
        dynamic bookAccessor = book;
        var data = bookAccessor.Read();
        data.OrderLine = Enumerable.ToArray(data.OrderLine);
        data.OrderLine[0].CustId = 2;

        bookAccessor.Replace(data);

        (book.Tables["sales_detail"].Rows.Single()["cust_id"].Value as object)
            .Should().Be(2d);
    }

    /// <summary>ブック定義名の単一セルを読み書きするときの名前置換です。</summary>
    static readonly (string ScopedKey, string GeneratedName) BookCellMapping = ("book.main_cell", "PrimaryCell");

    /// <summary>NameMappingsで変更した生成Dataプロパティへ定義名の値を読み込みます。</summary>
    [Fact]
    public void NameMappingsで変更した生成Dataプロパティへ定義名の値を読み込みます()
    {
        using var book = 定義名を変更したBookを開く(DefinedNamesWithoutCollisionsExcelFilePath, BookCellMapping);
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
            定義名を変更したBookを開く(temporaryFiles.Copy(DefinedNamesWithoutCollisionsExcelFilePath), BookCellMapping);
        dynamic bookAccessor = book;
        dynamic dataAccessor = bookAccessor.Read();
        dataAccessor.PrimaryCell = "changed";

        bookAccessor.Replace(dataAccessor);

        (book.Cell["main_cell"].Value as object).Should().Be("changed");
    }

    /// <summary>ブック定義名のセル範囲を読み書きするときの名前置換です。</summary>
    static readonly (string ScopedKey, string GeneratedName) BookRangeMapping = ("book.main_range", "PrimaryRange");

    /// <summary>NameMappingsで変更した生成Data範囲プロパティへ定義名の値を読み込みます。</summary>
    [Fact]
    public void NameMappingsで変更した生成Data範囲プロパティへ定義名の値を読み込みます()
    {
        using var book = 定義名を変更したBookを開く(DefinedNamesWithoutCollisionsExcelFilePath, BookRangeMapping);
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
            定義名を変更したBookを開く(temporaryFiles.Copy(DefinedNamesWithoutCollisionsExcelFilePath), BookRangeMapping);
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

    /// <summary>シートローカル定義名の単一セルを読み書きするときの名前置換です。</summary>
    static readonly (string ScopedKey, string GeneratedName) SheetCellMapping = ("sales_data.local_cell", "PrimaryLocalCell");

    /// <summary>文脈付きNameMappingsで変更した生成Dataプロパティへシートローカル定義名の値を読み込みます。</summary>
    [Fact]
    public void 文脈付きNameMappingsで変更した生成Dataプロパティへシートローカル定義名の値を読み込みます()
    {
        using var book = 定義名を変更したBookを開く(DefinedNamesWithoutCollisionsExcelFilePath, SheetCellMapping);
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
            定義名を変更したBookを開く(temporaryFiles.Copy(DefinedNamesWithoutCollisionsExcelFilePath), SheetCellMapping);
        dynamic bookAccessor = book;
        dynamic dataAccessor = bookAccessor.Read();
        dataAccessor.PrimaryLocalCell = 2d;

        bookAccessor.Replace(dataAccessor);

        (book.Sheets["sales_data"].Cell["local_cell"].Value as object)
            .Should().Be(2d);
    }

    /// <summary>シートローカル定義名のセル範囲を読み書きするときの名前置換です。</summary>
    static readonly (string ScopedKey, string GeneratedName) SheetRangeMapping = ("sales_data.local_range", "PrimaryLocalRange");

    /// <summary>文脈付きNameMappingsで変更した生成Data範囲プロパティへシートローカル定義名の値を読み込みます。</summary>
    [Fact]
    public void 文脈付きNameMappingsで変更した生成Data範囲プロパティへシートローカル定義名の値を読み込みます()
    {
        using var book = 定義名を変更したBookを開く(DefinedNamesWithoutCollisionsExcelFilePath, SheetRangeMapping);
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
            定義名を変更したBookを開く(temporaryFiles.Copy(DefinedNamesWithoutCollisionsExcelFilePath), SheetRangeMapping);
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

    /// <summary>変更したテーブル名で行を読み書きするため、指定したExcelファイルを生成Bookとして開きます。</summary>
    /// <param name="workbookPath">読み書きするExcelファイルのパス。</param>
    /// <returns>生成されたテーブル用プロパティを持つBook。</returns>
    static Workbook テーブル名を変更したBookを開く(string workbookPath) =>
        GeneratedCodeInspection.CompileAssembly(
            SimpleNameMappingsExcelFilePath,
            options =>
                options.NameMappings =
                    new()
                    {
                        ["sales_detail"] = "OrderLine",
                        ["sales_detail.sales_detail"] = "SalesDetailValue"
                    })
            .GeneratedInstance<Workbook>("簡易名前置換Book", workbookPath);

    /// <summary>指定した定義名を変更した生成Bookとして、読み書きするExcelファイルを開きます。</summary>
    /// <param name="workbookPath">読み書きするExcelファイルのパス。</param>
    /// <param name="mapping">元の定義名を表す文脈付きキーと生成プロパティ名。</param>
    /// <returns>変更後の名前で定義名にアクセスできるBook。</returns>
    static Workbook 定義名を変更したBookを開く(
        string workbookPath,
        (string ScopedKey, string GeneratedName) mapping) =>
        GeneratedCodeInspection.CompileAssembly(
            DefinedNamesWithoutCollisionsExcelFilePath,
            options => options.NameMappings[mapping.ScopedKey] = mapping.GeneratedName)
            .GeneratedInstance<Workbook>("定義名Book", workbookPath);
}
