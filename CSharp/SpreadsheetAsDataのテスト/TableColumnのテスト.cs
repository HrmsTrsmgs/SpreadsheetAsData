using AwesomeAssertions;
using Marimo.SpreadsheetAsData;
using Xunit;

namespace Marimo.SpreadsheetAsData.Test;

/// <summary>Excel列定義が持つ名前、テーブル内の列位置、所属テーブルを検証します。</summary>
public class TableColumnのテスト : IDisposable
{
    /// <summary>列対応や行の列挙を検証するテーブルを含む入力ブックのパスです。</summary>
    const string TestFilePath = @"TestData\テーブル.xlsx";

    /// <summary>各テストが対象のシートやテーブルを取得する元のブックです。</summary>
    readonly Workbook book;
    /// <summary>検証対象の行や列が所属するExcelテーブルです。</summary>
    readonly Table table;
    /// <summary>各テストが入力ブックから取得して検証する TableColumn です。</summary>
    readonly TableColumn tested;

    /// <summary>「数値2」列を取得し、名前・位置・所属テーブルを確認できる状態にします。</summary>
    public TableColumnのテスト()
    {
        book = Workbook.Open(TestFilePath);
        table = book.Tables["型付き行マッピング"];
        tested = table.Columns["数値2"];
    }

    /// <summary>このテストが開いたブックを閉じます。</summary>
    public void Dispose()
    {
        book.Close();
        GC.SuppressFinalize(this);
    }

    /// <summary>NameはExcelテーブルの列名を返します。</summary>
    [Fact]
    public void NameはExcelテーブルの列名を返します()
    {
        tested.Name.Should().Be("数値2");
    }

    /// <summary>Nameは列名属性がない場合InvalidDataExceptionを投げます。</summary>
    [Fact]
    public void Nameは列名属性がない場合InvalidDataExceptionを投げます()
    {
        using var book = Workbook.Open(@"TestData\テーブル列名属性省略.xlsx");
        var tested = book.Tables["型付き行マッピング"].Columns.First();
        var action = () => { _ = tested.Name; };

        action.Should().Throw<InvalidDataException>();
    }

    /// <summary>ToStringはExcelテーブルの列名を返します。</summary>
    [Fact]
    public void ToStringはExcelテーブルの列名を返します()
    {
        tested.ToString().Should().Be("数値2");
        table.Columns["文字列"].ToString().Should().Be("文字列");
    }

    /// <summary>Ordinalはテーブル内の0始まりの列位置を返します。</summary>
    [Fact]
    public void Ordinalはテーブル内の0始まりの列位置を返します()
    {
        tested.Ordinal.Should().Be(1);
    }

    /// <summary>Tableは列が属するExcelテーブルを返します。</summary>
    [Fact]
    public void Tableは列が属するExcelテーブルを返します()
    {
        tested.Table.Should().BeSameAs(table);
    }
}
