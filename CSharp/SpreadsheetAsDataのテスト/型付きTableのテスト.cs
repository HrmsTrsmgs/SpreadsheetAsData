using System.Diagnostics.CodeAnalysis;
using AwesomeAssertions;
using Marimo.SpreadsheetAsData;
using Marimo.SpreadsheetAsData.Test.テスト補助;
using Xunit;

namespace Marimo.SpreadsheetAsData.Test;

/// <summary>列名と行型のプロパティの対応、値変換、行の置換、および対応付けに失敗した際の診断を検証します。</summary>
public sealed class 型付きTableのテスト : IDisposable
{
    /// <summary>列対応や行の列挙を検証するテーブルを含む入力ブックのファイル名です。</summary>
    const string TableFileName = "テーブル.xlsx";

    /// <summary>名前が重複する列とデータ行を持つテーブルの入力ファイルです。</summary>
    const string DuplicateColumnsFilePath = @"TestData\列名重複.xlsx";
    /// <summary>属性で列名を指定した行型の検証に使うテーブル名です。</summary>
    const string MappingTableName = "型付き行マッピング";
    /// <summary>属性のないプロパティと同名の列を持つテーブルの名前です。</summary>
    const string PropertyNameMappingTableName = "プロパティ名マッピング";
    /// <summary>Excelの日時列を読み書きするテーブル名です。</summary>
    const string DateTimeTableName = "sales_detail";

    /// <summary>このテストで列と行型の対応を検証する入力ブックです。</summary>
    Workbook? tableDataBook;

    /// <summary>共通の入力データが必要になったときにブックを開きます。</summary>
    Workbook TableDataBook => tableDataBook ??= Workbook.Open(Path.Combine("TestData", TableFileName));

    /// <summary>元のテストデータを変更せず、書き込みや保存を確認するための作業ファイルを管理します。</summary>
    readonly TemporaryExcelFiles temporaryFiles = new();

    /// <summary>ブックを閉じてから、このテストで使った一時ファイルを削除します。</summary>
    public void Dispose()
    {
        tableDataBook?.Close();
        temporaryFiles.Dispose();
        GC.SuppressFinalize(this);
    }

    /// <summary>型付きTableは属性で指定した列をプロパティへ設定して各データ行を順に列挙します。</summary>
    [Fact]
    public void 型付きTableは属性で指定した列をプロパティへ設定して各データ行を順に列挙します()
    {
        TableDataBook.ReadTable<TestMappedRow>(MappingTableName).Should().BeEquivalentTo(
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

    /// <summary>Excelの日時列をDateTimeプロパティとして読み込みます。</summary>
    [Fact]
    public void 型付きTableは日時列の値をDateTimeプロパティへ読み込みます()
    {
        using var dateTimeBook = Workbook.Open(@"TestData\DateTimeTable.xlsx");

        dateTimeBook.ReadTable<DateTimeRow>(DateTimeTableName)
            .Select(it => it.StartedAt)
            .Should().Equal(new DateTime(2026, 11, 30, 9, 15, 20), new DateTime(2026, 11, 30, 11, 0, 0));
    }

    /// <summary>DateTimeプロパティを書き込み、保存したExcelのセルを日時として読み込めます。</summary>
    [Fact]
    public void 型付きTableのReplaceでDateTimeプロパティを書き込んで保存できます()
    {
        var startedAt = new DateTime(2026, 12, 1, 14, 30, 45);
        string filePath;
        using (var dateTimeBook = ArrangeEditableBook(out filePath, "DateTimeTable.xlsx"))
        {
            dateTimeBook.ReadTable<DateTimeRow>(DateTimeTableName).Replace([new() { StartedAt = startedAt }]);
            dateTimeBook.Save();
        }

        using var savedBook = Workbook.Open(filePath);
        (savedBook.Tables[DateTimeTableName].Rows.First()["StartedAt"].Value as object).Should().Be(startedAt);
    }

    /// <summary>構造体の初期値と異なる値をセルから読み取り、行のプロパティへ設定します。</summary>
    [Fact]
    public void 型付きTableは明示的な引数なしコンストラクターを持つ構造体へセル値を読み込みます()
    {
        TableDataBook.ReadTable<StructWithParameterlessConstructor>(MappingTableName)
            .Select(it => it.IntegerValue)
            .Should().Equal(1, 2, 3);
    }

    /// <summary>型付きTableは列挙してもstaticプロパティを書き換えません。</summary>
    [Fact]
    public void 型付きTableは列挙してもstaticプロパティを書き換えません()
    {
        RowWithStaticProperty.文字列 = "shared";

        _ = TableDataBook.ReadTable<RowWithStaticProperty>(MappingTableName).ToArray();

        RowWithStaticProperty.文字列.Should().Be("shared");
    }

    /// <summary>Replaceはstaticプロパティを列へ書き込みません。</summary>
    [Fact]
    public void Replaceはstaticプロパティを列へ書き込みません()
    {
        using var book = ArrangeEditableBook();
        RowWithStaticProperty.文字列 = "shared";

        book.ReadTable<RowWithStaticProperty>(MappingTableName)
            .Replace([new RowWithStaticProperty { IntegerValue = 10 }]);

        (book.Tables[MappingTableName].Rows.First()["文字列"].Value as object)
            .Should().Be("さしすせそ");
        (book.Tables[MappingTableName].Rows.First()["数値2"].Value as object)
            .Should().Be(10d);
    }

    /// <summary>型付きTableは空白セルをnullableなdoubleプロパティのnullとして読み込みます。</summary>
    [Fact]
    public void 型付きTableは空白セルをnullableなdoubleプロパティのnullとして読み込みます()
    {
        TableDataBook.ReadTable<NullableDoubleRow>("空白数値マッピング")
            .Select(it => it.FloatingPointValue)
            .Should().Equal(0d, null);
    }

    /// <summary>型付きTableは空白セルをstringプロパティの空文字列として読み込みます。</summary>
    [Fact]
    public void 型付きTableは空白セルをstringプロパティの空文字列として読み込みます()
    {
        using var book = ArrangeEditableBook();
        book.Tables[MappingTableName].Rows.First()["文字列"].Value = null;

        book.ReadTable<StringOnlyRow>(MappingTableName)
            .Select(it => it.TextValue)
            .Should().Equal("", "たちつてと", "なにぬねの");
    }

    /// <summary>型付きTableはデータ行がない場合に空の列挙になります。</summary>
    [Fact]
    public void 型付きTableはデータ行がない場合に空の列挙になります()
    {
        TableDataBook.ReadTable<EmptyTableRow>("空行マッピング")
            .Should().BeEmpty();
    }

    /// <summary>取得した型付きTableは既存範囲に追加されたデータ行を列挙します。</summary>
    [Fact]
    public void 型付きTableは既存範囲に追加されたデータ行を列挙します()
    {
        var table = TableDataBook.ReadTable<EmptyTableRow>("空行マッピング");

        table.Worksheet.Cells["A4"].Value = "追加データ";

        table.Select(it => it.FirstValue).Should().Equal("追加データ");
    }

    /// <summary>Excel側の列名の重複はデータ行の読み取り時に検出されます。</summary>
    [Fact]
    public void Excel側に同名の列があると型付きTableのデータ行を読み取るときに失敗します()
    {
        using var book = Workbook.Open(DuplicateColumnsFilePath);
        var tested = book.ReadTable<TestMappedRow>(MappingTableName);

        FluentActions.Invoking(() => tested.First())
            .Should().ThrowExactly<InvalidOperationException>();
    }

    /// <summary>データ行がなければ列名が重複していても空の列挙を返します。</summary>
    [Fact]
    public void Excel側に同名の列があってもデータ行がなければ空の列挙を返します()
    {
        using var book = Workbook.Open(@"TestData\列名重複かつ行なし.xlsx");

        book.ReadTable<TestMappedRow>(MappingTableName).Should().BeEmpty();
    }

    /// <summary>置換は重複列に到達するまでに対応付けたセルへ書き込みます。</summary>
    [Fact]
    public void ReplaceはExcel側の同名列に到達するまで先行するセルを書き換えます()
    {
        using var book = Workbook.Open(DuplicateColumnsFilePath);
        var tested = book.ReadTable<TestMappedRow>(MappingTableName);

        FluentActions.Invoking(() => tested.Replace([new() { IntegerValue = 10 }]))
            .Should().ThrowExactly<InvalidOperationException>();

        var firstUpdatedCell = tested.Rows.First()["数値2"];
        firstUpdatedCell.TypedValue.Value.Should().Be(10d);
    }

    /// <summary>型付きTableは属性がないプロパティ名を列名として使用します。</summary>
    [Fact]
    public void 型付きTableは属性がないプロパティ名を列名として使用します()
    {
        TableDataBook.ReadTable<PropertyNameMappedRow>(PropertyNameMappingTableName)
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
        string filePath;
        using (var book = ArrangeEditableBook(out filePath))
        {
            book.ReadTable<TestMappedRow>(MappingTableName)
                .Replace(ArrangeForReplaceは属性で指定した列の値を置き換えます(
                    (10, 1.5, "first"),
                    (20, 2.5, "second"),
                    (30, 3.5, "third")));
            book.Save();
        }

        using var tested = Workbook.Open(filePath);

        tested.Tables[MappingTableName].Rows
            .Select(row => (
                row["数値2"].Value as object,
                row["数値"].Value as object,
                row["文字列"].Value as object))
            .Should().Equal(
                (10d, 1.5, "first"),
                (20d, 2.5, "second"),
                (30d, 3.5, "third"));
    }

    /// <summary>属性で列を特定する行データを、指定した三列の値から用意します。</summary>
    static TestMappedRow[] ArrangeForReplaceは属性で指定した列の値を置き換えます(
        params (int Integer, double FloatingPoint, string Text)[] values) =>
        [
            .. from value in values
            select new TestMappedRow
            {
                IntegerValue = value.Integer,
                FloatingPointValue = value.FloatingPoint,
                TextValue = value.Text
            }
        ];

    /// <summary>Replaceはnullableなdoubleの値とnullを数値と空白として書き込みます。</summary>
    [Fact]
    public void Replaceはnullableなdoubleの値とnullを数値と空白として書き込みます()
    {
        using var book = ArrangeEditableBook();

        book.ReadTable<NullableDoubleRow>(MappingTableName)
            .Replace(ArrangeForReplaceはnullableなdoubleの値とnullを数値と空白として書き込みます(1.5, null, 3.5));

        book.Tables[MappingTableName].Rows
            .Select(it => it["数値"].Value as object)
            .Should().Equal(1.5, new BlankValue(), 3.5);
    }

    /// <summary>指定された数値またはnullを小数列の置換用行データにします。</summary>
    static NullableDoubleRow[] ArrangeForReplaceはnullableなdoubleの値とnullを数値と空白として書き込みます(
        params double?[] values) =>
        [.. values.Select(it => new NullableDoubleRow { FloatingPointValue = it })];

    /// <summary>数値と空白を含むテーブルを読み書きして保存した後も、値の種類を維持します。</summary>
    /// <param name="convertToNumber">空白を明示的に数値化して書く場合はtrue。</param>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Replaceはテーブルの空白と数値の0を区別して保存します(bool convertToNumber)
    {
        using var book = ArrangeEditableBook();
        var table = book.ReadTable<ObjectNumericRow>("空白数値マッピング");
        var rows = table.ToArray();
        var blankRow = rows.Last();
        var blank = (BlankValue)blankRow.Value;
        blankRow.Value = convertToNumber ? (object)(double)blank : blank;

        table.Replace(rows);
        using var saved = new MemoryStream();
        book.SaveAs(saved);

        saved.Position = 0;
        using var reopened = Workbook.Open(saved);
        reopened.ReadTable<ObjectNumericRow>("空白数値マッピング").Select(it => it.Value)
            .Should().Equal(0d, convertToNumber ? (object)0d : new BlankValue());
    }

    /// <summary>Replaceは文字列プロパティの空文字列を空白セルとして書き込みます。</summary>
    [Fact]
    public void Replaceは文字列プロパティの空文字列を空白セルとして書き込みます()
    {
        using var book = ArrangeEditableBook();

        book.ReadTable<StringOnlyRow>(MappingTableName)
            .Replace(ArrangeForReplaceは文字列プロパティの空文字列を空白セルとして書き込みます("", " ", "text"));

        book.Tables[MappingTableName].Rows
            .Select(it => it["文字列"].Value as object)
            .Should().Equal(new BlankValue(), " ", "text");
    }

    /// <summary>指定された文字列を文字列列の置換用行データにします。</summary>
    static StringOnlyRow[] ArrangeForReplaceは文字列プロパティの空文字列を空白セルとして書き込みます(
        params string[] values) =>
        [.. values.Select(it => new StringOnlyRow { TextValue = it })];

    /// <summary>Replaceは属性がないプロパティ名を列名として使用します。</summary>
    [Fact]
    public void Replaceは属性がないプロパティ名を列名として使用します()
    {
        string filePath;
        using (var book = ArrangeEditableBook(out filePath))
        {
            book.ReadTable<PropertyNameMappedRow>(PropertyNameMappingTableName)
                .Replace(ArrangeForReplaceは属性がないプロパティ名を列名として使用します(
                    (@float: 10.1, @string: "first"),
                    (@float: 20.2, @string: "second")));
            book.Save();
        }

        using var tested = Workbook.Open(filePath);

        tested.Tables[PropertyNameMappingTableName].Rows
            .Select(row => (row["float"].Value as object, row["string"].Value as object))
            .Should().Equal((10.1, "first"), (20.2, "second"));
    }

    /// <summary>属性なしで列名と同じプロパティを持つ行データを用意します。</summary>
    static PropertyNameMappedRow[] ArrangeForReplaceは属性がないプロパティ名を列名として使用します(
        params (double @float, string @string)[] values) =>
        [.. values.Select(it => new PropertyNameMappedRow { @float = it.@float, @string = it.@string })];

    /// <summary>Replaceは書き込み元に対応プロパティがない列を変更しません。</summary>
    [Fact]
    public void Replaceは書き込み元に対応プロパティがない列を変更しません()
    {
        string filePath;
        using (var book = ArrangeEditableBook(out filePath))
        {
            book.ReadTable<IntegerOnlyRow>(MappingTableName)
                .Replace(ArrangeReplacementIntegerRows());
            book.Save();
        }

        using var tested = Workbook.Open(filePath);
        tested.Tables[MappingTableName].Rows
            .Select(row => row["文字列"].Value as object)
            .Should().Equal("さしすせそ", "たちつてと", "なにぬねの");
    }

    /// <summary>Replaceはワークシート上の順序でデータ行を置き換えます。</summary>
    [Fact]
    public void Replaceはワークシート上の順序でデータ行を置き換えます()
    {
        string filePath;
        using (var book = ArrangeEditableBook(out filePath))
        {
            book.ReadTable<IntegerOnlyRow>(MappingTableName)
                .Replace(ArrangeReplacementIntegerRows());
            book.Save();
        }

        using var tested = Workbook.Open(filePath);

        tested.Tables[MappingTableName]
            .Rows
            .Select(it => it["数値2"].Value as object)
            .Should().Equal(10d, 20d, 30d);
    }

    /// <summary>Replaceは属性を付けたプロパティにpublicなgetterがない場合に<see cref="TableMappingException"/> が報告されることを確認します。</summary>
    [Fact]
    public void Replaceは属性を付けたプロパティにpublicなgetterがない場合に失敗します()
    {
        using var book = ArrangeEditableBook();

        var table = book.ReadTable<WritableAttributedPropertyWithoutPublicGetterRow>(MappingTableName);
        var action = () => table.Replace([new WritableAttributedPropertyWithoutPublicGetterRow()]);

        action.Should().Throw<TableMappingException>();
    }

    /// <summary>Replaceは属性のない書き込み専用プロパティを無視します。</summary>
    [Fact]
    public void Replaceは属性のない書き込み専用プロパティを無視します()
    {
        string filePath;
        using (var book = ArrangeEditableBook(out filePath))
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
        using var book = ArrangeEditableBook();

        var table = book.ReadTable<WritableUnsupportedValueRow>(MappingTableName);
        var action = () => table.Replace([new WritableUnsupportedValueRow { Value = Guid.Empty }]);

        var thrown = action.Should().Throw<TableMappingException>();
        thrown.Which.TableName.Should().Be(MappingTableName);
        thrown.Which.MappingType.Should().Be<WritableUnsupportedValueRow>();
        thrown.Which.ColumnName.Should().Be("数値2");
        thrown.Which.PropertyName.Should().Be(nameof(WritableUnsupportedValueRow.Value));
        thrown.Which.PropertyType.Should().Be<Guid>();
        thrown.Which.WorksheetRowIndex.Should().Be(7U);
        thrown.Which.SourceValue.Should().Be(Guid.Empty);
    }

    /// <summary>型付きTableはマッピング先に対応プロパティがない列を無視します。</summary>
    [Fact]
    public void 型付きTableはマッピング先に対応プロパティがない列を無視します()
    {
        TableDataBook.ReadTable<IntegerOnlyRow>(MappingTableName)
            .Select(row => row.IntegerValue)
            .Should().Equal(1, 2, 3);
    }

    /// <summary>ReadTableは属性で指定した列が存在しない場合に構築時点で失敗します。</summary>
    [Fact]
    public void ReadTableは属性で指定した列が存在しない場合に構築時点で失敗します()
    {
        var thrown =
            FluentActions.Invoking(() => TableDataBook.ReadTable<MissingColumnRow>(MappingTableName))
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
        var table = TableDataBook.ReadTable<StringAsIntegerRow>(MappingTableName);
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
        var table = TableDataBook.ReadTable<FloatingPointAsIntegerRow>(MappingTableName);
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

    /// <summary>ReadTableは複数のプロパティが同じ列を指定した場合に構築時点で失敗します。</summary>
    [Fact]
    public void ReadTableは複数のプロパティが同じ列を指定した場合に構築時点で失敗します()
    {
        var thrown =
            FluentActions.Invoking(() => TableDataBook.ReadTable<DuplicateColumnRow>(MappingTableName))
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
            FluentActions.Invoking(() => TableDataBook.ReadTable<AttributedPropertyWithoutPublicSetterRow>(MappingTableName))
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
            TableDataBook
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
            FluentActions.Invoking(() => TableDataBook.ReadTable<RowWithoutPublicParameterlessConstructor>(MappingTableName))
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

    /// <summary>数値列を非nullableな整数で受け取る行型です。</summary>
    public sealed class IntegerOnlyRow
    {
        /// <summary>Excel上の「数値2」に対応付けるプロパティです。</summary>
        [SpreadsheetName("数値2")]
        public int IntegerValue { get; set; }
    }

    /// <summary>初期値を持ち、列の数値を受け取るためのテスト用行型です。</summary>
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

    /// <summary>数値列を読み取った型のまま保持する行です。</summary>
    public sealed class ObjectNumericRow
    {
        /// <summary>Excel上の「数値」列の値です。</summary>
        [SpreadsheetName("数値")]
        public object Value { get; set; } = new BlankValue();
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

    /// <summary>既定のテーブルを含む一時コピーを開きます。呼び出し元で閉じます。</summary>
    Workbook ArrangeEditableBook() => ArrangeEditableBook(out _);

    /// <summary>元のExcelファイルから編集先を分離するため、一時コピーを開きます。</summary>
    /// <param name="filePath">保存後に確認できる一時コピーのパス。</param>
    /// <param name="fileName">編集するテーブルがあるExcelファイル名。</param>
    /// <returns>呼び出し元で閉じる、編集可能なブック。</returns>
    Workbook ArrangeEditableBook(out string filePath, string fileName = TableFileName)
    {
        filePath = temporaryFiles.Copy(fileName);
        return Workbook.Open(filePath);
    }

    /// <summary>同じ三行の整数値で、置換の対象列と行順を別々に確認します。</summary>
    static IntegerOnlyRow[] ArrangeReplacementIntegerRows() =>
        [
            new() { IntegerValue = 10 },
            new() { IntegerValue = 20 },
            new() { IntegerValue = 30 }
        ];
}
