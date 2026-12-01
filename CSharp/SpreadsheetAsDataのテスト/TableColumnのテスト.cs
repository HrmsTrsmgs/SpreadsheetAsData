using AwesomeAssertions;
using Marimo.SpreadsheetAsData;
using Xunit;

namespace Marimo.SpreadsheetAsData.Test;

public class TableColumnのテスト : IDisposable
{
    const string TestFilePath = @"TestData\テーブル.xlsx";

    readonly Workbook book;
    readonly Table table;
    readonly TableColumn tested;

    public TableColumnのテスト()
    {
        book = Workbook.Open(TestFilePath);
        table = book.Tables["型付き行マッピング"];
        tested = table.Columns["数値2"];
    }

    public void Dispose()
    {
        book.Close();
        GC.SuppressFinalize(this);
    }

    [Fact]
    public void NameはExcelテーブルの列名を返します()
    {
        tested.Name.Should().Be("数値2");
    }

    [Fact]
    public void Nameは列名属性がない場合InvalidDataExceptionを投げます()
    {
        using var book = Workbook.Open(@"TestData\テーブル列名属性省略.xlsx");
        var tested = book.Tables["型付き行マッピング"].Columns[0];
        var action = () => { _ = tested.Name; };

        action.Should().Throw<InvalidDataException>();
    }

    [Fact]
    public void ToStringはExcelテーブルの列名を返します()
    {
        tested.ToString().Should().Be("数値2");
        table.Columns["文字列"].ToString().Should().Be("文字列");
    }

    [Fact]
    public void Ordinalはテーブル内の0始まりの列位置を返します()
    {
        tested.Ordinal.Should().Be(1);
    }

    [Fact]
    public void Tableは列が属するExcelテーブルを返します()
    {
        tested.Table.Should().BeSameAs(table);
    }
}
