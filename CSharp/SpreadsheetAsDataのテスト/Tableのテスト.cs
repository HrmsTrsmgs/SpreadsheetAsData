using AwesomeAssertions;
using Marimo.SpreadsheetAsData;
using Xunit;

namespace Marimo.SpreadsheetAsData.Test;

/// <summary>テーブルの名前、所属シート、列定義、データ行をExcelの構造に沿って取得できることを検証します。</summary>
public class Tableのテスト : IDisposable
{
    /// <summary>列対応や行の列挙を検証するテーブルを含む入力ブックのパスです。</summary>
    const string TestFilePath = @"TestData\テーブル.xlsx";

    /// <summary>各テストが対象のシートやテーブルを取得する元のブックです。</summary>
    readonly Workbook book;
    /// <summary>各テストが入力ブックから取得して検証する Table です。</summary>
    readonly Table tested;
    /// <summary>行データ型との対応付けに使うExcelテーブルです。</summary>
    readonly Table typedMappingTable;

    /// <summary>テーブル定義と行の列挙を検証するブックを開きます。</summary>
    public Tableのテスト()
    {
        book = Workbook.Open(TestFilePath);
        tested = book.Tables["型付き行マッピング"];
        typedMappingTable = book.Tables["型付き行マッピング"];
    }

    /// <summary>このテストが開いたブックを閉じます。</summary>
    public void Dispose()
    {
        book.Close();
        GC.SuppressFinalize(this);
    }

    /// <summary>NameはExcelテーブル名を返します。</summary>
    [Fact]
    public void NameはExcelテーブル名を返します()
    {
        tested.Name.Should().Be("型付き行マッピング");
    }

    /// <summary>Nameはname属性がない場合displayNameを返します。</summary>
    [Fact]
    public void Nameはname属性がない場合displayNameを返します()
    {
        using var book = Workbook.Open(@"TestData\テーブル名属性省略.xlsx");

        book.Tables["型付き行マッピング"].Name.Should().Be("型付き行マッピング");
    }

    /// <summary>Nameは両方の名前属性がない場合InvalidDataExceptionを投げます。</summary>
    [Fact]
    public void Nameは両方の名前属性がない場合InvalidDataExceptionを投げます()
    {
        using var book = Workbook.Open(@"TestData\テーブル名属性全省略.xlsx");
        var tested = book.Tables.Single(it => it.Range.ToString() == "B6:E9");
        var action = () => { _ = tested.Name; };

        action.Should().Throw<InvalidDataException>();
    }

    /// <summary>ToStringはExcelテーブル名を返します。</summary>
    [Fact]
    public void ToStringはExcelテーブル名を返します()
    {
        tested.ToString().Should().Be("型付き行マッピング");
        book.Tables["別シート行列挙"].ToString().Should().Be("別シート行列挙");
    }

    /// <summary>WorksheetはExcelテーブルが属するワークシートを返します。</summary>
    [Fact]
    public void WorksheetはExcelテーブルが属するワークシートを返します()
    {
        tested.Worksheet.Should().BeSameAs(
            book.Sheets["Sheet1"]);
    }

    /// <summary>RangeはExcelテーブル全体の対象範囲を返します。</summary>
    [Fact]
    public void RangeはExcelテーブル全体の対象範囲を返します()
    {
        tested.Range.ToString().Should().Be("B6:E9");
    }

    /// <summary>範囲属性のないExcelテーブルはInvalidDataExceptionで拒否します。</summary>
    [Fact]
    public void 範囲属性のないExcelテーブルはInvalidDataExceptionで拒否します()
    {
        using var book = Workbook.Open(@"TestData\テーブル範囲属性省略.xlsx");

        FluentActions.Invoking(() => book.Tables["型付き行マッピング"])
            .Should().Throw<InvalidDataException>();
    }

    /// <summary>テーブル要素がない場合InvalidDataExceptionで拒否します。</summary>
    [Fact]
    public void テーブル要素がない場合InvalidDataExceptionで拒否します()
    {
        using var book = Workbook.Open(@"TestData\テーブル要素省略.xlsx");

        FluentActions.Invoking(() => book.Tables["型付き行マッピング"])
            .Should().Throw<InvalidDataException>();
    }

    /// <summary>ColumnsはExcelテーブルの列を定義順に列挙します。</summary>
    [Fact]
    public void ColumnsはExcelテーブルの列を定義順に列挙します()
    {
        (
            from column in tested.Columns
            select column.Name
        )
            .Should().Equal("数値", "数値2", "文字列", "真偽値");
    }

    /// <summary>Columnsは同じExcelテーブル列を同一オブジェクトとして扱います。</summary>
    [Fact]
    public void Columnsは同じExcelテーブル列を同一オブジェクトとして扱います()
    {
        var firstEnumeration = tested.Columns.ToArray();
        var secondEnumeration = tested.Columns.ToArray();

        firstEnumeration[1].Should().BeSameAs(secondEnumeration[1]);
    }

    /// <summary>既存のテーブル範囲内に書き込むと取得済みのTableにも行が現れます。</summary>
    [Fact]
    public void Rowsは既存のテーブル範囲内の書き込みを反映します()
    {
        var emptyTable = book.Tables["空行マッピング"];

        emptyTable.Worksheet.Cells["A4"].Value = "追加データ";

        emptyTable.Rows.Select(it => it.WorksheetRowIndex).Should().Equal(4u);
    }

    /// <summary>前に行が追加されても取得済みの行を保持し、行の位置を更新します。</summary>
    [Fact]
    public void Rowsは前に行を追加した後も同じ行を返します()
    {
        var emptyTable = book.Tables["空行マッピング"];
        emptyTable.Worksheet.Cells["A4"].Value = "取得する行";
        var fourthRow = emptyTable.Rows.Single();

        emptyTable.Worksheet.Cells["A2"].Value = "前に追加する行";

        emptyTable.Rows.Last().Should().BeSameAs(fourthRow);
        fourthRow.Ordinal.Should().Be(1);
    }

    /// <summary>Rowsはすべてのデータ行を列挙します。</summary>
    [Fact]
    public void Rowsはすべてのデータ行を列挙します()
    {
        tested.Rows.Should().HaveCount(3);
    }

    /// <summary>セル参照属性のないセルを含むExcelテーブルは拒否します。</summary>
    [Fact]
    public void セル参照属性のないセルを含むExcelテーブルは拒否します()
    {
        using var book = Workbook.Open(@"TestData\テーブル内セル参照属性省略.xlsx");

        FluentActions.Invoking(() => book.Tables["型付き行マッピング"])
            .Should().Throw<NotSupportedException>();
    }

    /// <summary>Rowsはデータ行をワークシート上の順序で列挙します。</summary>
    [Fact]
    public void Rowsはデータ行をワークシート上の順序で列挙します()
    {
        (
            from row in tested.Rows
            select row.WorksheetRowIndex
        )
            .Should().Equal(7u, 8u, 9u);
    }

    /// <summary>Rowsは同じデータ行を同一オブジェクトとして扱います。</summary>
    [Fact]
    public void Rowsは同じデータ行を同一オブジェクトとして扱います()
    {
        var firstEnumeration = tested.Rows.ToArray();
        var secondEnumeration = tested.Rows.ToArray();

        firstEnumeration[1].Should().BeSameAs(secondEnumeration[1]);
    }

    /// <summary>EnumerateはReadTableで取得した型付きTableと同じ結果を列挙します。</summary>
    [Fact]
    public void EnumerateはReadTableで取得した型付きTableと同じ結果を列挙します()
    {
        typedMappingTable.Enumerate<TestMappedRow>()
            .Should().BeEquivalentTo(
                book.ReadTable<TestMappedRow>("型付き行マッピング"),
                options => options.WithStrictOrdering());
    }

}
