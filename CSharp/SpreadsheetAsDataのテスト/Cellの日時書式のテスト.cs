using AwesomeAssertions;
using Xunit;

namespace Marimo.SpreadsheetAsData.Test;

/// <summary>時刻書式とセルの値の種類が日時への変換に与える影響を検証します。</summary>
public sealed class Cellの日時書式のテスト
{
    /// <summary>明示された書式コードを組み込みIDの既定書式より優先します。</summary>
    [Fact]
    public void 組み込み時刻書式のIDに明示的な数値書式があれば数値を返します()
    {
        using var book = Workbook.Open(@"TestData\時刻の組み込み書式を上書き.xlsx");

        book.Cell["BuiltInTime"].TypedValue.Value.Should().Be(46356.4375);
    }

    /// <summary>不正な数値表記を日時書式で隠さず、数値読み取りの例外を伝えます。</summary>
    [Fact]
    public void 時刻書式でも数値を解析できなければFormatExceptionが発生します()
    {
        using var book = Workbook.Open(@"TestData\CellDates1900.xlsx");
        var tested = book.Cell["BuiltInTime"];
        tested.Xml.CellValue = new("不正な数値");

        var read = () => tested.TypedValue;
        read.Should().ThrowExactly<FormatException>();
    }

    /// <summary>数値として読める値でも、エラー型のセルは日時へ変換しません。</summary>
    [Fact]
    public void 時刻書式のエラー型セルに数値表記があれば数値を返します()
    {
        using var book = Workbook.Open(@"TestData\時刻書式のエラー型セル.xlsx");

        book.Cell["BuiltInTime"].TypedValue.Value.Should().Be(46356.4375);
    }
}

/// <summary>シリアル値を日時または数値として読み取る書式の違いを検証します。</summary>
public sealed class Cellの数値書式のテスト : IDisposable
{
    /// <summary>書式を比較するセルを含む入力ブックです。</summary>
    readonly Workbook book;

    /// <summary>各ケースで読み取るセルを含むシートです。</summary>
    readonly Worksheet tested;

    /// <summary>比較する書式を持つセルのシートを開きます。</summary>
    public Cellの数値書式のテスト()
    {
        book = Workbook.Open(@"TestData\セルの数値書式.xlsx");
        tested = book.Sheets["書式"];
    }

    /// <summary>テストで開いたブックを閉じます。</summary>
    public void Dispose() => book.Dispose();

    /// <summary>異なるユーザー定義の日時書式で、同じ数値を同じ日時として読み取ります。</summary>
    /// <param name="address">日時書式を持つセルの参照。</param>
    [Theory]
    [InlineData("A1")] // yyyy-mm-dd hh:mm:ss
    [InlineData("A2")] // dd/mm/yyyy
    [InlineData("A3")] // hh:mm:ss.000
    public void Valueプロパティは異なるユーザー定義日時書式も日時として読み込みます(string address)
    {
        (tested.Cells[address].Value as object).Should().Be(new DateTime(2026, 11, 30, 9, 15, 20));
    }

    /// <summary>引用、色、区切りなどを含む数値書式で元の数値を読み取ります。</summary>
    /// <param name="address">装飾付き数値書式を持つセルの参照。</param>
    [Theory]
    [InlineData("A4")] // 0.00 "days"
    [InlineData("A5")] // 0.00\y
    [InlineData("A6")] // [Red]0.00
    [InlineData("A7")] // 0.00;-0.00;0.00;@
    public void Valueプロパティは装飾付きのユーザー定義数値書式を数値として読み込みます(string address)
    {
        (tested.Cells[address].Value as object).Should().Be(46356.38564814815);
    }

    /// <summary>組み込み書式IDの異なる日付セルを同じ日時として読み取ります。</summary>
    /// <param name="address">組み込み日付書式を持つセルの参照。</param>
    [Theory]
    [InlineData("A8")] // 書式ID 14
    [InlineData("A9")] // 書式ID 15
    [InlineData("A10")] // 書式ID 16
    [InlineData("A11")] // 書式ID 17
    public void Valueプロパティは組み込み日付書式のシリアル値を日時として読み込みます(string address)
    {
        (tested.Cells[address].Value as object).Should().Be(new DateTime(2026, 11, 30, 10, 30, 0));
    }

    /// <summary>組み込み数値書式ID 2を持つセルはシリアル値を数値として読み取ります。</summary>
    [Fact]
    public void Valueプロパティは組み込み数値書式の値を数値として読み込みます()
    {
        (tested.Cells["A12"].Value as object).Should().Be(46356.4375);
    }
}
