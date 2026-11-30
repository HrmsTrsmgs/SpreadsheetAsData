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

    [Fact(Skip = "定義名の外部キャッシュ 1: Valueが未実装。外部セルの保存値を読み取るRedで解除。")]
    public void Valueは外部セルの保存値を返します()
    {
        using var book = Workbook.Open(@"TestData\定義名の外部キャッシュ\参照先のキャッシュあり.xlsx");

        book.DefinedNames.Single(it => it.Name == "RemoteAmount").Value.Should().Be(142d);
    }

    [Fact(Skip = "定義名の外部キャッシュ 2: キャッシュの欠落処理が未実装。対象セルの保存値がない場合のRedで解除。")]
    public void Valueは外部の参照先セルに保存値がなければエラーにします()
    {
        using var book = Workbook.Open(@"TestData\定義名の外部キャッシュ\参照先のキャッシュなし.xlsx");
        var tested = book.DefinedNames.Single(it => it.Name == "RemoteAmount");

        var action = () => tested.Value;

        action.Should().ThrowExactly<InvalidOperationException>();
    }
}

// Skipを解除するときは、製品のValueを使うようにこの仮APIを削除します。
file static class DefinedNameValueの仮API
{
    extension(DefinedName self)
    {
        internal object Value => throw new NotImplementedException();
    }
}
