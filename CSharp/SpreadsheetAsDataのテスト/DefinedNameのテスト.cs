using FluentAssertions;
using Marimo.SpreadsheetAsData;
using Xunit;

namespace Marimo.SpreadsheetAsData.Test;

public class DefinedNameのテスト
{
    [Fact]
    public void ToStringはExcel上の定義名を返します()
    {
        using var book = Workbook.Open(@"TestData\定義名.xlsx");

        book.DefinedNames
            .Single(it => it.Name == "book_cell")
            .ToString().Should().Be("book_cell");
        book.DefinedNames
            .Single(it => it.Name == "cell_name")
            .ToString().Should().Be("cell_name");
    }

    [Fact]
    public void Valueは定義名の数値定数を返します()
    {
        using var book = Workbook.Open(@"TestData\定義名の定数\数値定数.xlsx");
        var tested = book.DefinedNames.Single(it => it.Name == "TaxRate");

        tested.Value.Should().BeOfType<double>().Which.Should().Be(0.1);
    }

    [Fact]
    public void Valueは外部セルの保存値を返します()
    {
        using var book = Workbook.Open(@"TestData\定義名の外部キャッシュ\参照先のキャッシュあり.xlsx");

        book.DefinedNames.Single(it => it.Name == "RemoteAmount").Value.Should().Be(142d);
    }

    [Fact]
    public void Valueは外部の参照先セルに保存値がなければエラーにします()
    {
        using var book = Workbook.Open(@"TestData\定義名の外部キャッシュ\参照先のキャッシュなし.xlsx");
        var tested = book.DefinedNames.Single(it => it.Name == "RemoteAmount");

        var action = () => tested.Value;

        action.Should().ThrowExactly<InvalidOperationException>();
    }
}
