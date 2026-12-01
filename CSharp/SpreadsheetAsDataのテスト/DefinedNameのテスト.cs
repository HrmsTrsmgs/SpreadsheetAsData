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
    public void Valueは定義名の文字列定数を返します()
    {
        using var book = Workbook.Open(@"TestData\定義名の定数\文字列定数.xlsx");
        var tested = book.DefinedNames.Single(it => it.Name == "Greeting");

        tested.Value.Should().BeOfType<string>().Which.Should().Be("Hello");
    }

    [Fact(Skip = "定義名の定数 1 引用符を含む文字列定数の対応前のため保留。文字列定数のエスケープを扱うときに解除します。")]
    public void Valueは定義名の文字列定数の引用符を復元します()
    {
        using var book = Workbook.Open(@"TestData\定義名の定数\引用符を含む文字列定数.xlsx");

        book.DefinedNames.Single(it => it.Name == "QuotedText").Value.Should().BeOfType<string>().Which.Should().Be("He said \"OK\"");
    }

    [Fact(Skip = "定義名の定数 2 空文字列定数の対応前のため保留。空文字列定数の読み取りを扱うときに解除します。")]
    public void Valueは空文字列の定数を空文字列として返します()
    {
        using var book = Workbook.Open(@"TestData\定義名の定数\空文字列定数.xlsx");

        book.DefinedNames.Single(it => it.Name == "EmptyText").Value.Should().BeOfType<string>().Which.Should().Be(string.Empty);
    }

    [Fact(Skip = "定義名の定数 3 真偽値の定数への対応前のため保留。TRUEの読み取りを扱うときに解除します。")]
    public void Valueは定義名のTRUEを真偽値のtrueとして返します()
    {
        using var book = Workbook.Open(@"TestData\定義名の定数\真の定数.xlsx");

        book.DefinedNames.Single(it => it.Name == "Enabled").Value.Should().BeOfType<bool>().Which.Should().BeTrue();
    }

    [Fact(Skip = "定義名の定数 4 真偽値の定数への対応前のため保留。FALSEの読み取りを扱うときに解除します。")]
    public void Valueは定義名のFALSEを真偽値のfalseとして返します()
    {
        using var book = Workbook.Open(@"TestData\定義名の定数\偽の定数.xlsx");

        book.DefinedNames.Single(it => it.Name == "Disabled").Value.Should().BeOfType<bool>().Which.Should().BeFalse();
    }

    [Fact(Skip = "定義名の定数 5 定数対応後のRangeの回帰確認を保留。数値定数で範囲を取得する場合の例外を直接確認するときに解除します。")]
    public void Rangeは数値定数の定義名に対してNotSupportedExceptionをスローします()
    {
        using var book = Workbook.Open(@"TestData\定義名の定数\数値定数.xlsx");
        var tested = book.DefinedNames.Single(it => it.Name == "TaxRate");

        var action = () => tested.Range;

        action.Should().ThrowExactly<NotSupportedException>();
    }

    [Fact(Skip = "定義名の数式 1 数式セルの保存済み計算結果を読む回帰確認を保留。定義名を経由して結果を直接確認するときに解除します。")]
    public void Valueは定義名が参照する数式セルの保存済み計算結果を返します()
    {
        using var book = Workbook.Open(@"TestData\定義名の数式\計算結果を保存した数式セル.xlsx");

        book.DefinedNames.Single(it => it.Name == "CachedTotal").Value.Should().Be(3d);
    }

    [Fact(Skip = "定義名の数式 2 保存済み計算結果がない数式セルの扱いを確認するまで保留。値の取得時に発生する例外を扱うときに解除します。")]
    public void Valueは定義名が参照する数式セルに保存済み計算結果がなければエラーにします()
    {
        using var book = Workbook.Open(@"TestData\定義名の数式\計算結果を保存していない数式セル.xlsx");
        var tested = book.DefinedNames.Single(it => it.Name == "PendingTotal");

        var action = () => tested.Value;

        action.Should().ThrowExactly<InvalidOperationException>();
    }

    [Fact(Skip = "定義名の数式 3 定義名自体が数式の場合の扱いを確認するまで保留。値の取得時に発生する例外を扱うときに解除します。")]
    public void Valueは定義名自体が数式で保存済み計算結果がなければエラーにします()
    {
        using var book = Workbook.Open(@"TestData\定義名の数式\定義名自体が数式.xlsx");
        var tested = book.DefinedNames.Single(it => it.Name == "CalculatedTotal");

        var action = () => tested.Value;

        action.Should().ThrowExactly<InvalidOperationException>();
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

    [Fact(Skip = "定義名の外部キャッシュ 3 保存済みの文字列の対応前のため保留。外部セルの文字列の読み取りを扱うときに解除します。")]
    public void Valueは外部セルに保存された文字列を返します()
    {
        using var book = Workbook.Open(@"TestData\定義名の外部キャッシュ\文字列と真偽値のキャッシュ.xlsx");

        book.DefinedNames.Single(it => it.Name == "RemoteLabel").Value.Should().BeOfType<string>().Which.Should().Be("Ready");
    }

    [Fact(Skip = "定義名の外部キャッシュ 4 保存済みの真偽値の対応前のため保留。外部セルのtrueの読み取りを扱うときに解除します。")]
    public void Valueは外部セルに保存された真偽値のtrueを返します()
    {
        using var book = Workbook.Open(@"TestData\定義名の外部キャッシュ\文字列と真偽値のキャッシュ.xlsx");

        book.DefinedNames.Single(it => it.Name == "RemoteApproved").Value.Should().BeOfType<bool>().Which.Should().BeTrue();
    }

    [Fact(Skip = "定義名の外部キャッシュ 5 保存済みの真偽値の対応前のため保留。外部セルのfalseの読み取りを扱うときに解除します。")]
    public void Valueは外部セルに保存された真偽値のfalseを返します()
    {
        using var book = Workbook.Open(@"TestData\定義名の外部キャッシュ\文字列と真偽値のキャッシュ.xlsx");

        book.DefinedNames.Single(it => it.Name == "RemotePending").Value.Should().BeOfType<bool>().Which.Should().BeFalse();
    }

    [Fact(Skip = "定義名の外部キャッシュ 6 シートキャッシュがない場合の確認を保留。値の取得時に発生する例外を扱うときに解除します。")]
    public void Valueは外部リンクにシートキャッシュがなければエラーにします()
    {
        using var book = Workbook.Open(@"TestData\定義名の外部キャッシュ\シートキャッシュなし.xlsx");
        var tested = book.DefinedNames.Single(it => it.Name == "RemoteAmount");

        var action = () => tested.Value;

        action.Should().ThrowExactly<InvalidOperationException>();
    }

    [Fact(Skip = "定義名の外部キャッシュ 7 キャッシュセルに値がない場合の確認を保留。値の取得時に発生する例外を扱うときに解除します。")]
    public void Valueは外部のキャッシュセルに保存値がなければエラーにします()
    {
        using var book = Workbook.Open(@"TestData\定義名の外部キャッシュ\キャッシュセルに値なし.xlsx");
        var tested = book.DefinedNames.Single(it => it.Name == "RemoteAmount");

        var action = () => tested.Value;

        action.Should().ThrowExactly<InvalidOperationException>();
    }

    [Fact(Skip = "定義名の外部キャッシュ 8 引用されたシート名からの読み取り確認を保留。空白を含む外部シート名の解決を扱うときに解除します。")]
    public void Valueは空白を含む外部シート名が引用されていても保存値を返します()
    {
        using var book = Workbook.Open(@"TestData\定義名の外部キャッシュ\引用された外部シート名.xlsx");

        book.DefinedNames.Single(it => it.Name == "RemoteAmount").Value.Should().Be(56d);
    }

    [Fact(Skip = "定義名の外部キャッシュ 9 ブック内の外部参照順とリレーション順が異なる場合の確認を保留。外部リンク番号の解決順を扱うときに解除します。")]
    public void Valueはブックの外部参照順で選んだリンクの保存値を返します()
    {
        using var book = Workbook.Open(@"TestData\定義名の外部キャッシュ\外部リンクの順序が異なる.xlsx");

        book.DefinedNames.Single(it => it.Name == "RemoteAmount").Value.Should().Be(305d);
    }

    [Fact(Skip = "定義名の外部キャッシュ 10 外部セルを参照する定義名のRangeの回帰確認を保留。範囲を取得する場合の例外を直接確認するときに解除します。")]
    public void Rangeは外部セルを参照する定義名に対してNotSupportedExceptionをスローします()
    {
        using var book = Workbook.Open(@"TestData\定義名の外部キャッシュ\参照先のキャッシュあり.xlsx");
        var tested = book.DefinedNames.Single(it => it.Name == "RemoteAmount");

        var action = () => tested.Range;

        action.Should().ThrowExactly<NotSupportedException>();
    }
}
