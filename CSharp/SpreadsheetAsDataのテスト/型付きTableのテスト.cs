using System.Diagnostics.CodeAnalysis;
using AwesomeAssertions;
using Marimo.SpreadsheetAsData;
using Marimo.SpreadsheetAsData.Test.テスト補助;
using Xunit;

namespace Marimo.SpreadsheetAsData.Test;

/// <summary>列名と行型のプロパティの対応、値変換、行の置換、および対応付けに失敗した際の診断を検証します。</summary>
public sealed class 型付きTableのテスト : IDisposable
{
    /// <summary>列対応や行の列挙を検証するテーブルを含む入力ブックのパスです。</summary>
    const string TestFilePath = @"TestData\テーブル.xlsx";
    /// <summary>属性で列名を指定した行型の検証に使うテーブル名です。</summary>
    const string MappingTableName = "型付き行マッピング";
    /// <summary>属性のないプロパティと同名の列を持つテーブルの名前です。</summary>
    const string PropertyNameMappingTableName = "プロパティ名マッピング";

    /// <summary>各テストが対象のシートやテーブルを取得する元のブックです。</summary>
    readonly Workbook book;
    /// <summary>各テストが入力ブックから取得して検証する Table&lt;TestMappedRow&gt; です。</summary>
    readonly Table<TestMappedRow> tested;
    /// <summary>元のテストデータを変更せず、書き込みや保存を確認するための作業ファイルを管理します。</summary>
    readonly TemporaryExcelFiles temporaryFiles = new();

    /// <summary>明示的な列対応を持つ行型で「型付き行マッピング」テーブルを開きます。</summary>
    public 型付きTableのテスト()
    {
        book = Workbook.Open(TestFilePath);
        tested = book.ReadTable<TestMappedRow>(MappingTableName);
    }

    /// <summary>ブックを閉じてから、このテストで使った一時ファイルを削除します。</summary>
    public void Dispose()
    {
        book.Close();
        temporaryFiles.Dispose();
        GC.SuppressFinalize(this);
    }

    /// <summary>型付きTableは属性で指定した列をプロパティへ設定して各データ行を順に列挙します。</summary>
    [Fact]
    public void 型付きTableは属性で指定した列をプロパティへ設定して各データ行を順に列挙します()
    {
        tested.Should().BeEquivalentTo(
            [
                new TestMappedRow
                {
                    IntegerValue = 1,
                    FloatingPointValue = 4.4,
                    TextValue = "さしすせそ"
                },
                new TestMappedRow
                {
                    IntegerValue = 2,
                    FloatingPointValue = 5.5,
                    TextValue = "たちつてと"
                },
                new TestMappedRow
                {
                    IntegerValue = 3,
                    FloatingPointValue = 6.6,
                    TextValue = "なにぬねの"
                }
            ],
            options => options.WithStrictOrdering());
    }

    /// <summary>型付きTableは真偽値をboolプロパティへ読み込みます。</summary>
    [Fact]
    public void 型付きTableは真偽値をboolプロパティへ読み込みます()
    {
        book.ReadTable<BooleanOnlyRow>(MappingTableName)
            .Select(it => it.BooleanValue)
            .Should().Equal(false, true, false);
    }

    /// <summary>型付きTableは明示的な引数なしコンストラクターを持つ構造体へセル値を読み込みます。</summary>
    [Fact]
    public void 型付きTableは日時列の値をDateTimeプロパティへ読み込みます()
    {
        using var dateTimeBook = Workbook.Open(@"TestData\DateTimeTable.xlsx");

        dateTimeBook.ReadTable<DateTimeRow>("sales_detail")
            .Select(it => it.StartedAt)
            .Should().Equal(new DateTime(2026, 11, 30, 9, 15, 20), new DateTime(2026, 11, 30, 11, 0, 0));
    }

    [Fact]
    public void 型付きTableのReplaceでDateTimeプロパティを書き込んで保存できます()
    {
        var filePath = temporaryFiles.Copy("DateTimeTable.xlsx");
        var startedAt = new DateTime(2026, 12, 1, 14, 30, 45);
        using (var dateTimeBook = Workbook.Open(filePath))
        {
            dateTimeBook.ReadTable<DateTimeRow>("sales_detail").Replace([new() { StartedAt = startedAt }]);
            dateTimeBook.Save();
        }

        using var savedBook = Workbook.Open(filePath);
        (savedBook.Tables["sales_detail"].Rows.First()["StartedAt"].Value as object).Should().Be(startedAt);
    }

    [Fact]
    public void 型付きTableは明示的な引数なしコンストラクターを持つ構造体へセル値を読み込みます()
    {
        book.ReadTable<StructWithParameterlessConstructor>(MappingTableName)
            .Select(it => it.IntegerValue)
            .Should().Equal(1, 2, 3);
    }

    /// <summary>型付きTableは列挙してもstaticプロパティを書き換えません。</summary>
    [Fact]
    public void 型付きTableは列挙してもstaticプロパティを書き換えません()
    {
        RowWithStaticProperty.文字列 = "shared";

        _ = book.ReadTable<RowWithStaticProperty>(MappingTableName).ToArray();

        RowWithStaticProperty.文字列.Should().Be("shared");
    }

    /// <summary>Replaceはstaticプロパティを列へ書き込みません。</summary>
    [Fact]
    public void Replaceはstaticプロパティを列へ書き込みません()
    {
        using var book = Workbook.Open(temporaryFiles.Copy("テーブル.xlsx"));
        RowWithStaticProperty.文字列 = "shared";

        book.ReadTable<RowWithStaticProperty>(MappingTableName)
            .Replace([new RowWithStaticProperty { IntegerValue = 10 }]);

        (book.Tables[MappingTableName].Rows.First()["文字列"].Value as object)
            .Should().Be("さしすせそ");
        (book.Tables[MappingTableName].Rows.First()["数値2"].Value as object)
            .Should().Be(10d);
    }

    /// <summary>型付きTableは数値をnullableなdoubleプロパティへ読み込みます。</summary>
    [Fact]
    public void 型付きTableは数値をnullableなdoubleプロパティへ読み込みます()
    {
        book.ReadTable<NullableDoubleRow>(MappingTableName)
            .Select(it => it.FloatingPointValue)
            .Should().Equal(4.4, 5.5, 6.6);
    }

    /// <summary>型付きTableは空白セルをnullableなdoubleプロパティのnullとして読み込みます。</summary>
    [Fact]
    public void 型付きTableは空白セルをnullableなdoubleプロパティのnullとして読み込みます()
    {
        book.ReadTable<NullableDoubleRow>("空白数値マッピング")
            .Select(it => it.FloatingPointValue)
            .Should().Equal(0d, null);
    }

    /// <summary>型付きTableは整数値をnullableなintプロパティへ読み込みます。</summary>
    [Fact]
    public void 型付きTableは整数値をnullableなintプロパティへ読み込みます()
    {
        book.ReadTable<NullableIntegerRow>(MappingTableName)
            .Select(it => it.IntegerValue)
            .Should().Equal(1, 2, 3);
    }

    /// <summary>型付きTableは空白セルをnullableなintプロパティのnullとして読み込みます。</summary>
    [Fact]
    public void 型付きTableは空白セルをnullableなintプロパティのnullとして読み込みます()
    {
        book.ReadTable<NullableIntegerWithBlankRow>("空白数値マッピング")
            .Select(it => it.IntegerValue)
            .Should().Equal(0, null);
    }

    /// <summary>型付きTableは真偽値をnullableなboolプロパティへ読み込みます。</summary>
    [Fact]
    public void 型付きTableは真偽値をnullableなboolプロパティへ読み込みます()
    {
        book.ReadTable<NullableBooleanRow>(MappingTableName)
            .Select(it => it.BooleanValue)
            .Should().Equal(false, true, false);
    }

    /// <summary>型付きTableは空白セルをnullableなboolプロパティのnullとして読み込みます。</summary>
    [Fact]
    public void 型付きTableは空白セルをnullableなboolプロパティのnullとして読み込みます()
    {
        book.ReadTable<NullableBooleanRow>("空白数値マッピング")
            .Select(it => it.BooleanValue)
            .Should().Equal(false, null);
    }

    /// <summary>型付きTableは空白セルをstringプロパティの空文字列として読み込みます。</summary>
    [Fact]
    public void 型付きTableは空白セルをstringプロパティの空文字列として読み込みます()
    {
        using var book = Workbook.Open(temporaryFiles.Copy("テーブル.xlsx"));
        book.Tables[MappingTableName].Rows.First()["文字列"].Value = null;

        book.ReadTable<StringOnlyRow>(MappingTableName)
            .Select(it => it.TextValue)
            .Should().Equal("", "たちつてと", "なにぬねの");
    }

    /// <summary>型付きTableは空白セルをintプロパティの0として読み込みます。</summary>
    [Fact]
    public void 型付きTableは空白セルをintプロパティの0として読み込みます()
    {
        using var book = Workbook.Open(temporaryFiles.Copy("テーブル.xlsx"));
        book.Tables[MappingTableName].Rows.ElementAt(1)["数値2"].Value = null;

        book.ReadTable<IntegerOnlyRow>(MappingTableName)
            .Select(it => it.IntegerValue)
            .Should().Equal(1, 0, 3);
    }

    /// <summary>型付きTableは空白セルをdoubleプロパティの0として読み込みます。</summary>
    [Fact]
    public void 型付きTableは空白セルをdoubleプロパティの0として読み込みます()
    {
        using var book = Workbook.Open(temporaryFiles.Copy("テーブル.xlsx"));
        book.Tables[MappingTableName].Rows.ElementAt(1)["数値"].Value = null;

        book.ReadTable<TestMappedRow>(MappingTableName)
            .Select(it => it.FloatingPointValue)
            .Should().Equal(4.4, 0d, 6.6);
    }

    /// <summary>型付きTableは空白セルをboolプロパティのfalseとして読み込みます。</summary>
    [Fact]
    public void 型付きTableは空白セルをboolプロパティのfalseとして読み込みます()
    {
        book.ReadTable<BooleanOnlyRow>("空白数値マッピング")
            .Select(it => it.BooleanValue)
            .Should().Equal(false, false);
    }

    /// <summary>型付きTableはデータ行がない場合に空の列挙になります。</summary>
    [Fact]
    public void 型付きTableはデータ行がない場合に空の列挙になります()
    {
        book.ReadTable<EmptyTableRow>("空行マッピング")
            .Should().BeEmpty();
    }

    /// <summary>型付きTableは属性がないプロパティ名を列名として使用します。</summary>
    [Fact]
    public void 型付きTableは属性がないプロパティ名を列名として使用します()
    {
        book.ReadTable<PropertyNameMappedRow>(PropertyNameMappingTableName)
            .Should().BeEquivalentTo(
                [
                    new PropertyNameMappedRow
                    {
                        @float = 1.1,
                        @string = "あいうえお"
                    },
                    new PropertyNameMappedRow
                    {
                        @float = 2.2,
                        @string = "かきくけこ"
                    }
                ],
                options => options.WithStrictOrdering());
    }

    /// <summary>Replaceは属性で指定した列の値を置き換えます。</summary>
    [Fact]
    public void Replaceは属性で指定した列の値を置き換えます()
    {
        var filePath = temporaryFiles.Copy("テーブル.xlsx");

        using (var book = Workbook.Open(filePath))
        {
            book.ReadTable<TestMappedRow>(MappingTableName)
                .Replace(
                    [
                        new()
                        {
                            IntegerValue = 10,
                            FloatingPointValue = 1.5,
                            TextValue = "first"
                        },
                        new()
                        {
                            IntegerValue = 20,
                            FloatingPointValue = 2.5,
                            TextValue = "second"
                        },
                        new()
                        {
                            IntegerValue = 30,
                            FloatingPointValue = 3.5,
                            TextValue = "third"
                        }
                    ]);
            book.Save();
        }

        using var tested = Workbook.Open(filePath);

        tested.ReadTable<TestMappedRow>(MappingTableName)
            .Should().BeEquivalentTo(
                [
                    new TestMappedRow
                    {
                        IntegerValue = 10,
                        FloatingPointValue = 1.5,
                        TextValue = "first"
                    },
                    new TestMappedRow
                    {
                        IntegerValue = 20,
                        FloatingPointValue = 2.5,
                        TextValue = "second"
                    },
                    new TestMappedRow
                    {
                        IntegerValue = 30,
                        FloatingPointValue = 3.5,
                        TextValue = "third"
                    }
                ],
                options => options.WithStrictOrdering());
    }

    /// <summary>Replaceはnullableなdoubleの値とnullを数値と空白として書き込みます。</summary>
    [Fact]
    public void Replaceはnullableなdoubleの値とnullを数値と空白として書き込みます()
    {
        using var book = Workbook.Open(temporaryFiles.Copy("テーブル.xlsx"));

        book.ReadTable<NullableDoubleRow>(MappingTableName)
            .Replace(
                [
                    new NullableDoubleRow { FloatingPointValue = 1.5 },
                    new NullableDoubleRow { FloatingPointValue = null },
                    new NullableDoubleRow { FloatingPointValue = 3.5 }
                ]);

        book.Tables[MappingTableName].Rows
            .Select(it => it["数値"].Value as object)
            .Should().Equal(1.5, new BlankValue(), 3.5);
    }

    /// <summary>Replaceはnullableなintの値とnullを数値と空白として書き込みます。</summary>
    [Fact]
    public void Replaceはnullableなintの値とnullを数値と空白として書き込みます()
    {
        using var book = Workbook.Open(temporaryFiles.Copy("テーブル.xlsx"));

        book.ReadTable<NullableIntegerRow>(MappingTableName)
            .Replace(
                [
                    new NullableIntegerRow { IntegerValue = 10 },
                    new NullableIntegerRow { IntegerValue = null },
                    new NullableIntegerRow { IntegerValue = 30 }
                ]);

        book.Tables[MappingTableName].Rows
            .Select(it => it["数値2"].Value as object)
            .Should().Equal(10d, new BlankValue(), 30d);
    }

    /// <summary>Replaceはnullableなboolの値とnullを真偽値と空白として書き込みます。</summary>
    [Fact]
    public void Replaceはnullableなboolの値とnullを真偽値と空白として書き込みます()
    {
        using var book = Workbook.Open(temporaryFiles.Copy("テーブル.xlsx"));

        book.ReadTable<NullableBooleanRow>(MappingTableName)
            .Replace(
                [
                    new NullableBooleanRow { BooleanValue = true },
                    new NullableBooleanRow { BooleanValue = null },
                    new NullableBooleanRow { BooleanValue = false }
                ]);

        book.Tables[MappingTableName].Rows
            .Select(it => it["真偽値"].Value as object)
            .Should().Equal(true, new BlankValue(), false);
    }

    /// <summary>Replaceは文字列プロパティの空文字列を空白セルとして書き込みます。</summary>
    [Fact]
    public void Replaceは文字列プロパティの空文字列を空白セルとして書き込みます()
    {
        using var book = Workbook.Open(temporaryFiles.Copy("テーブル.xlsx"));

        book.ReadTable<StringOnlyRow>(MappingTableName)
            .Replace(
                [
                    new StringOnlyRow { TextValue = "" },
                    new StringOnlyRow { TextValue = " " },
                    new StringOnlyRow { TextValue = "text" }
                ]);

        book.Tables[MappingTableName].Rows
            .Select(it => it["文字列"].Value as object)
            .Should().Equal(new BlankValue(), " ", "text");
    }

    /// <summary>Replaceは属性がないプロパティ名を列名として使用します。</summary>
    [Fact]
    public void Replaceは属性がないプロパティ名を列名として使用します()
    {
        var filePath = temporaryFiles.Copy("テーブル.xlsx");

        using (var book = Workbook.Open(filePath))
        {
            book.ReadTable<PropertyNameMappedRow>(PropertyNameMappingTableName)
                .Replace(
                    [
                        new()
                        {
                            @float = 10.1,
                            @string = "first"
                        },
                        new()
                        {
                            @float = 20.2,
                            @string = "second"
                        }
                    ]);
            book.Save();
        }

        using var tested = Workbook.Open(filePath);

        tested.ReadTable<PropertyNameMappedRow>(PropertyNameMappingTableName)
            .Should().BeEquivalentTo(
                [
                    new PropertyNameMappedRow
                    {
                        @float = 10.1,
                        @string = "first"
                    },
                    new PropertyNameMappedRow
                    {
                        @float = 20.2,
                        @string = "second"
                    }
                ],
                options => options.WithStrictOrdering());
    }

    /// <summary>Replaceは書き込み元に対応プロパティがない列を変更しません。</summary>
    [Fact]
    public void Replaceは書き込み元に対応プロパティがない列を変更しません()
    {
        var filePath = temporaryFiles.Copy("テーブル.xlsx");

        using (var book = Workbook.Open(filePath))
        {
            book.ReadTable<IntegerOnlyRow>(MappingTableName)
                .Replace(
                    [
                        new() { IntegerValue = 10 },
                        new() { IntegerValue = 20 },
                        new() { IntegerValue = 30 }
                    ]);
            book.Save();
        }

        using var tested = Workbook.Open(filePath);
        var rows = tested.ReadTable<TestMappedRow>(MappingTableName).ToArray();

        rows.Select(it => it.IntegerValue).Should().Equal(10, 20, 30);
        rows.Select(it => it.TextValue).Should().Equal("さしすせそ", "たちつてと", "なにぬねの");
    }

    /// <summary>Replaceはワークシート上の順序でデータ行を置き換えます。</summary>
    [Fact]
    public void Replaceはワークシート上の順序でデータ行を置き換えます()
    {
        var filePath = temporaryFiles.Copy("テーブル.xlsx");

        using (var book = Workbook.Open(filePath))
        {
            book.ReadTable<IntegerOnlyRow>(MappingTableName)
                .Replace(
                    [
                        new() { IntegerValue = 10 },
                        new() { IntegerValue = 20 },
                        new() { IntegerValue = 30 }
                    ]);
            book.Save();
        }

        using var tested = Workbook.Open(filePath);

        tested.Tables[MappingTableName]
            .Rows
            .Select(it => it["数値2"].Value as object)
            .Should().Equal(10d, 20d, 30d);
    }

    /// <summary>ReadTableは置換用の型が存在しない列を指定した場合に<see cref="TableMappingException"/> が報告されることを確認します。</summary>
    [Fact]
    public void ReadTableは置換用の型が存在しない列を指定した場合に失敗します()
    {
        using var book = Workbook.Open(temporaryFiles.Copy("テーブル.xlsx"));

        FluentActions.Invoking(() => book.ReadTable<MissingColumnRow>(MappingTableName))
            .Should().Throw<TableMappingException>();
    }

    /// <summary>ReadTableは置換用の型の複数プロパティが同じ列を指定した場合に<see cref="TableMappingException"/> が報告されることを確認します。</summary>
    [Fact]
    public void ReadTableは置換用の型の複数プロパティが同じ列を指定した場合に失敗します()
    {
        using var book = Workbook.Open(temporaryFiles.Copy("テーブル.xlsx"));

        FluentActions.Invoking(() => book.ReadTable<DuplicateColumnRow>(MappingTableName))
            .Should().Throw<TableMappingException>();
    }

    /// <summary>Replaceは属性を付けたプロパティにpublicなgetterがない場合に<see cref="TableMappingException"/> が報告されることを確認します。</summary>
    [Fact]
    public void Replaceは属性を付けたプロパティにpublicなgetterがない場合に失敗します()
    {
        using var book = Workbook.Open(temporaryFiles.Copy("テーブル.xlsx"));

        var table = book.ReadTable<WritableAttributedPropertyWithoutPublicGetterRow>(MappingTableName);
        var action = () => table.Replace([new WritableAttributedPropertyWithoutPublicGetterRow()]);

        action.Should().Throw<TableMappingException>();
    }

    /// <summary>Replaceは属性のない書き込み専用プロパティを無視します。</summary>
    [Fact]
    public void Replaceは属性のない書き込み専用プロパティを無視します()
    {
        var filePath = temporaryFiles.Copy("テーブル.xlsx");

        using (var book = Workbook.Open(filePath))
        {
            book.ReadTable<WritableRowWithWriteOnlyProperty>(MappingTableName)
                .Replace([new WritableRowWithWriteOnlyProperty { IntegerValue = 10 }]);
            book.Save();
        }

        using var tested = Workbook.Open(filePath);

        (tested.Tables[MappingTableName].Rows.First()["数値2"].Value as object)
            .Should().Be(10d);
    }

    /// <summary>Replaceはセル値へ変換できないプロパティ型の場合に<see cref="TableMappingException"/> が報告されることを確認します。</summary>
    [Fact]
    public void Replaceはセル値へ変換できないプロパティ型の場合に失敗します()
    {
        using var book = Workbook.Open(temporaryFiles.Copy("テーブル.xlsx"));

        var table = book.ReadTable<WritableUnsupportedValueRow>(MappingTableName);
        var action = () => table.Replace([new WritableUnsupportedValueRow { Value = Guid.Empty }]);

        action.Should().Throw<TableMappingException>();
    }

    /// <summary>型付きTableはマッピング先に対応プロパティがない列を無視します。</summary>
    [Fact]
    public void 型付きTableはマッピング先に対応プロパティがない列を無視します()
    {
        book.ReadTable<IntegerOnlyRow>(MappingTableName)
            .Select(row => row.IntegerValue)
            .Should().Equal(1, 2, 3);
    }

    /// <summary>型付きTableは属性で指定した列が存在しない場合に失敗します。</summary>
    [Fact]
    public void 型付きTableは属性で指定した列が存在しない場合に失敗します()
    {
        var thrown =
            FluentActions.Invoking(() => book.ReadTable<MissingColumnRow>(MappingTableName))
                .Should().Throw<TableMappingException>();

        thrown.Which.TableName.Should().Be(MappingTableName);
        thrown.Which.MappingType.Should().Be<MissingColumnRow>();
        thrown.Which.ColumnName.Should().Be("missing");
        thrown.Which.PropertyName.Should().Be(nameof(MissingColumnRow.Value));
        thrown.Which.PropertyType.Should().Be<int>();
        thrown.Which.WorksheetRowIndex.Should().BeNull();
        thrown.Which.SourceValue.Should().BeNull();
    }

    /// <summary>型付きTableはセル値をプロパティ型へ変換できない場合に失敗します。</summary>
    [Fact]
    public void 型付きTableはセル値をプロパティ型へ変換できない場合に失敗します()
    {
        var table = book.ReadTable<StringAsIntegerRow>(MappingTableName);
        var thrown =
            FluentActions.Invoking(() => table.ToArray())
                .Should().Throw<TableMappingException>();

        thrown.Which.TableName.Should().Be(MappingTableName);
        thrown.Which.MappingType.Should().Be<StringAsIntegerRow>();
        thrown.Which.ColumnName.Should().Be("文字列");
        thrown.Which.PropertyName.Should().Be(nameof(StringAsIntegerRow.Value));
        thrown.Which.PropertyType.Should().Be<int>();
        thrown.Which.WorksheetRowIndex.Should().Be(7U);
        thrown.Which.SourceValue.Should().Be("さしすせそ");
    }

    /// <summary>型付きTableは小数をintへ変換しようとした場合に失敗します。</summary>
    [Fact]
    public void 型付きTableは小数をintへ変換しようとした場合に失敗します()
    {
        var table = book.ReadTable<FloatingPointAsIntegerRow>(MappingTableName);
        var thrown =
            FluentActions.Invoking(() => table.ToArray())
                .Should().Throw<TableMappingException>();

        thrown.Which.TableName.Should().Be(MappingTableName);
        thrown.Which.MappingType.Should().Be<FloatingPointAsIntegerRow>();
        thrown.Which.ColumnName.Should().Be("数値");
        thrown.Which.PropertyName.Should().Be(
            nameof(FloatingPointAsIntegerRow.Value));
        thrown.Which.PropertyType.Should().Be<int>();
        thrown.Which.WorksheetRowIndex.Should().Be(7U);
        thrown.Which.SourceValue.Should().Be(4.4);
    }

    /// <summary>型付きTableは小数をnullableなintへ変換しようとした場合に失敗します。</summary>
    [Fact]
    public void 型付きTableは小数をnullableなintへ変換しようとした場合に失敗します()
    {
        var table = book.ReadTable<NullableIntegerWithBlankRow>(MappingTableName);
        var thrown =
            FluentActions.Invoking(() => table.ToArray())
                .Should().Throw<TableMappingException>();

        thrown.Which.PropertyType.Should().Be<int?>();
        thrown.Which.SourceValue.Should().Be(4.4);
    }

    /// <summary>型付きTableはintの範囲外の整数値をintへ変換しようとした場合に<see cref="TableMappingException"/> が報告されることを確認します。</summary>
    /// <param name="value">このケースで変換または判定する入力値。</param>
    [Theory]
    [InlineData((double)int.MinValue - 1)]
    [InlineData((double)int.MaxValue + 1)]
    public void 型付きTableはintの範囲外の整数値をintへ変換しようとした場合に失敗します(double value)
    {
        using var book = Workbook.Open(temporaryFiles.Copy("テーブル.xlsx"));
        book.Tables[MappingTableName].Rows.First()["数値2"].Value = value;

        var table = book.ReadTable<IntegerOnlyRow>(MappingTableName);

        FluentActions.Invoking(() => table.ToArray()).Should().Throw<TableMappingException>()
            .Which.SourceValue.Should().Be(value);
    }

    /// <summary>型付きTableはintの最小値と最大値を読み込めます。</summary>
    /// <param name="value">このケースで変換または判定する入力値。</param>
    [Theory]
    [InlineData(int.MinValue)]
    [InlineData(int.MaxValue)]
    public void 型付きTableはintの最小値と最大値を読み込めます(int value)
    {
        using var book = Workbook.Open(temporaryFiles.Copy("テーブル.xlsx"));
        book.Tables[MappingTableName].Rows.First()["数値2"].Value = value;

        book.ReadTable<IntegerOnlyRow>(MappingTableName).First().IntegerValue
            .Should().Be(value);
    }

    /// <summary>型付きTableは複数のプロパティが同じ列を指定した場合に失敗します。</summary>
    [Fact]
    public void 型付きTableは複数のプロパティが同じ列を指定した場合に失敗します()
    {
        var thrown =
            FluentActions.Invoking(() => book.ReadTable<DuplicateColumnRow>(MappingTableName))
                .Should().Throw<TableMappingException>();

        thrown.Which.TableName.Should().Be(MappingTableName);
        thrown.Which.MappingType.Should().Be<DuplicateColumnRow>();
        thrown.Which.ColumnName.Should().Be("数値2");
        thrown.Which.WorksheetRowIndex.Should().BeNull();
        thrown.Which.SourceValue.Should().BeNull();
    }

    /// <summary>型付きTableは属性を付けたプロパティにpublicなsetterがない場合に失敗します。</summary>
    [Fact]
    public void 型付きTableは属性を付けたプロパティにpublicなsetterがない場合に失敗します()
    {
        var thrown =
            FluentActions.Invoking(() => book.ReadTable<AttributedPropertyWithoutPublicSetterRow>(MappingTableName))
                .Should().Throw<TableMappingException>();

        thrown.Which.TableName.Should().Be(MappingTableName);
        thrown.Which.MappingType.Should().Be<AttributedPropertyWithoutPublicSetterRow>();
        thrown.Which.ColumnName.Should().Be("数値2");
        thrown.Which.PropertyName.Should().Be(
            nameof(
                AttributedPropertyWithoutPublicSetterRow.IntegerValue));
        thrown.Which.PropertyType.Should().Be<int>();
        thrown.Which.WorksheetRowIndex.Should().BeNull();
        thrown.Which.SourceValue.Should().BeNull();
    }

    /// <summary>型付きTableは属性のない読み取り専用プロパティを無視します。</summary>
    [Fact]
    public void 型付きTableは属性のない読み取り専用プロパティを無視します()
    {
        var rows =
            book
                .ReadTable<RowWithReadOnlyProperty>(MappingTableName)
                .ToArray();

        rows
            .Select(row => row.IntegerValue)
            .Should().Equal(1, 2, 3);

        rows
            .Select(row => row.Description)
            .Should().OnlyContain(value => value == "computed");
    }

    /// <summary>型付きTableはpublicな引数なしコンストラクターがない型では失敗します。</summary>
    [Fact]
    public void 型付きTableはpublicな引数なしコンストラクターがない型では失敗します()
    {
        var thrown =
            FluentActions.Invoking(() => book.ReadTable<RowWithoutPublicParameterlessConstructor>(MappingTableName))
                .Should().Throw<TableMappingException>();

        thrown.Which.TableName.Should().Be(MappingTableName);
        thrown.Which.MappingType.Should().Be<RowWithoutPublicParameterlessConstructor>();
        thrown.Which.ColumnName.Should().BeNull();
        thrown.Which.PropertyName.Should().BeNull();
        thrown.Which.PropertyType.Should().BeNull();
        thrown.Which.WorksheetRowIndex.Should().BeNull();
        thrown.Which.SourceValue.Should().BeNull();
    }

    /// <summary>属性に頼らず、予約語を含むプロパティ名を列名に対応付ける行型です。</summary>
    public sealed class PropertyNameMappedRow
    {
#pragma warning disable IDE1006 // 属性を使わず、Excel列名そのものに対応付けるテストです。
        /// <summary>属性を使用せずfloat列に対応する数値です。</summary>
        public double @float { get; set; }

        /// <summary>属性を使用せずstring列に対応する文字列です。</summary>
        public string @string { get; set; } = "";
#pragma warning restore IDE1006
    }

    /// <summary>属性のある列から公開getterを取り除いた場合の書き込みを検証する型です。</summary>
    public sealed class WritableAttributedPropertyWithoutPublicGetterRow
    {
        /// <summary>Excel上の「数値2」に対応付けるプロパティです。</summary>
        [SpreadsheetName("数値2")]
        [SuppressMessage("Performance", "CA1822", Justification = "属性を付けた書き込み専用のインスタンスプロパティを検証するため。")]
        public int IntegerValue
        {
            set { }
        }
    }

    /// <summary>書き込み専用プロパティと通常の列を持ち、置換対象の選択を検証する行型です。</summary>
    public sealed class WritableRowWithWriteOnlyProperty
    {
        /// <summary>Excel上の「数値2」に対応付けるプロパティです。</summary>
        [SpreadsheetName("数値2")]
        public int IntegerValue { get; set; }

        /// <summary>getterのないプロパティで、テーブル置換時に値を取り出せません。</summary>
        [SuppressMessage("Performance", "CA1822", Justification = "行の書き込み専用インスタンスプロパティが置換対象外になることを検証するため。")]
        public string Description
        {
            set { }
        }
    }

    /// <summary>セルが受け付けない型を列の書き込み値として返す行型です。</summary>
    public sealed class WritableUnsupportedValueRow
    {
        /// <summary>Excel上の「数値2」に対応付けるプロパティです。</summary>
        [SpreadsheetName("数値2")]
        public Guid Value { get; set; }
    }

    public sealed class DateTimeRow
    {
        public DateTime StartedAt { get; set; }
    }

    /// <summary>文字列列だけを読み書きする行型です。</summary>
    public sealed class StringOnlyRow
    {
        /// <summary>Excel上の「文字列」に対応付けるプロパティです。</summary>
        [SpreadsheetName("文字列")]
        public string TextValue { get; set; } = "";
    }

    /// <summary>インスタンスの列と静的プロパティを区別するための行型です。</summary>
    public sealed class RowWithStaticProperty
    {
        /// <summary>Excel上の「数値2」に対応付けるプロパティです。</summary>
        [SpreadsheetName("数値2")]
        public int IntegerValue { get; set; }

        /// <summary>静的な値であり、行インスタンスへの読み込み対象には含めません。</summary>
        public static string 文字列 { get; set; } = "";
    }

    /// <summary>小数列の空白をnullとして保持できる行型です。</summary>
    public sealed class NullableDoubleRow
    {
        /// <summary>Excel上の「数値」に対応付けるプロパティです。</summary>
        [SpreadsheetName("数値")]
        public double? FloatingPointValue { get; set; }
    }

    /// <summary>整数列の空白をnullとして保持できる行型です。</summary>
    public sealed class NullableIntegerRow
    {
        /// <summary>Excel上の「数値2」に対応付けるプロパティです。</summary>
        [SpreadsheetName("数値2")]
        public int? IntegerValue { get; set; }
    }

    /// <summary>空白を含む数値列をnullableな整数として受け取る行型です。</summary>
    public sealed class NullableIntegerWithBlankRow
    {
        /// <summary>Excel上の「数値」に対応付けるプロパティです。</summary>
        [SpreadsheetName("数値")]
        public int? IntegerValue { get; set; }
    }

    /// <summary>真偽値列の空白をnullとして保持できる行型です。</summary>
    public sealed class NullableBooleanRow
    {
        /// <summary>Excel上の「真偽値」に対応付けるプロパティです。</summary>
        [SpreadsheetName("真偽値")]
        public bool? BooleanValue { get; set; }
    }

    /// <summary>真偽値列を非nullableなboolで受け取る行型です。</summary>
    public sealed class BooleanOnlyRow
    {
        /// <summary>Excel上の「真偽値」に対応付けるプロパティです。</summary>
        [SpreadsheetName("真偽値")]
        public bool BooleanValue { get; set; }
    }

    /// <summary>数値列を非nullableな整数で受け取る行型です。</summary>
    public sealed class IntegerOnlyRow
    {
        /// <summary>Excel上の「数値2」に対応付けるプロパティです。</summary>
        [SpreadsheetName("数値2")]
        public int IntegerValue { get; set; }
    }

    /// <summary>既定値とは異なる初期値を設定し、読み込み時の構造体の初期化を検証します。</summary>
    public struct StructWithParameterlessConstructor
    {
        /// <summary>既定値とは異なる初期値を設定し、読み込み時の構造体の初期化を検証します。</summary>
        public StructWithParameterlessConstructor()
        {
            IntegerValue = -1;
        }

        /// <summary>Excel上の「数値2」に対応付けるプロパティです。</summary>
        [SpreadsheetName("数値2")]
        public int IntegerValue { get; set; }
    }

    /// <summary>Excelに存在しない列を指定する行型です。</summary>
    public sealed class MissingColumnRow
    {
        /// <summary>Excel上の「missing」に対応付けるプロパティです。</summary>
        [SpreadsheetName("missing")]
        public int Value { get; set; }
    }

    /// <summary>文字列列から整数への非対応の変換を検証する行型です。</summary>
    public sealed class StringAsIntegerRow
    {
        /// <summary>Excel上の「文字列」に対応付けるプロパティです。</summary>
        [SpreadsheetName("文字列")]
        public int Value { get; set; }
    }

    /// <summary>小数を含む列を整数で受け取り、変換できない値を検証する行型です。</summary>
    public sealed class FloatingPointAsIntegerRow
    {
        /// <summary>Excel上の「数値」に対応付けるプロパティです。</summary>
        [SpreadsheetName("数値")]
        public int Value { get; set; }
    }

    /// <summary>データ行のないテーブルの二つの列に対応する型です。</summary>
    public sealed class EmptyTableRow
    {
        /// <summary>Excel上の「列1」に対応付けるプロパティです。</summary>
        [SpreadsheetName("列1")]
        public string FirstValue { get; set; } = "";

        /// <summary>Excel上の「列2」に対応付けるプロパティです。</summary>
        [SpreadsheetName("列2")]
        public string SecondValue { get; set; } = "";
    }

    /// <summary>二つのプロパティが同じ列を指定する場合の検証に使う型です。</summary>
    public sealed class DuplicateColumnRow
    {
        /// <summary>Excel上の「数値2」に対応付けるプロパティです。</summary>
        [SpreadsheetName("数値2")]
        public int FirstValue { get; set; }

        /// <summary>Excel上の「数値2」に対応付けるプロパティです。</summary>
        [SpreadsheetName("数値2")]
        public int SecondValue { get; set; }
    }

    /// <summary>属性で指定した列のsetterを非公開にした行型です。</summary>
    public sealed class AttributedPropertyWithoutPublicSetterRow
    {
        /// <summary>Excel上の「数値2」に対応付けるプロパティです。</summary>
        [SpreadsheetName("数値2")]
        public int IntegerValue { get; private set; }
    }

    /// <summary>読み取り専用の計算プロパティと書き込み可能な列を持つ行型です。</summary>
    public sealed class RowWithReadOnlyProperty
    {
        /// <summary>Excel上の「数値2」に対応付けるプロパティです。</summary>
        [SpreadsheetName("数値2")]
        public int IntegerValue { get; set; }

        /// <summary>setterのない計算値で、セル値の代入対象には含めません。</summary>
        [SuppressMessage("Performance", "CA1822", Justification = "行の読み取り専用インスタンスプロパティが読み込み対象外になることを検証するため。")]
        public string Description => "computed";
    }

    /// <summary>引数なしで生成できない行型の読み込みを検証します。</summary>
    public sealed class RowWithoutPublicParameterlessConstructor(int value)
    {
        /// <summary>Excel上の「数値2」に対応付けるプロパティです。</summary>
        [SpreadsheetName("数値2")]
        public int Value { get; set; } = value;
    }
}
