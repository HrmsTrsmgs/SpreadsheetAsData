using AwesomeAssertions;
using Marimo.SpreadsheetAsData;
using Xunit;

namespace Marimo.SpreadsheetAsData.Test;

/// <summary>空白セルの値を文字列や数値として比較・演算した場合の結果を検証します。</summary>
public class BlankValueのテスト : IDisposable
{
    /// <summary>各テストが対象のシートやテーブルを取得する元のブックです。</summary>
    readonly Workbook book;
    /// <summary>各テストが入力ブックから取得して検証する BlankValue です。</summary>
    readonly BlankValue tested;

    /// <summary>Sheet1の空白セルB1から取得した値を比較と変換に使います。</summary>
    public BlankValueのテスト()
    {
        book = Workbook.Open(@"TestData\Book1.xlsx");
        object cellValue = book.Sheets["Sheet1"].Cells["B1"].Value;
        cellValue.Should().BeOfType<BlankValue>();
        tested = (BlankValue)cellValue;
    }

    /// <summary>このテストが開いたブックを閉じます。</summary>
    public void Dispose()
    {
        book.Close();
        GC.SuppressFinalize(this);
    }

    /// <summary>比較すると空白と同じとされます。</summary>
    [Fact]
    public void 比較すると空白と同じとされます()
    {
        (tested == "").Should().BeTrue();
    }

    /// <summary>比較するとdoubleの0と同じとされます。</summary>
    [Fact]
    public void 比較するとdoubleの0と同じとされます()
    {
        (tested == .0).Should().BeTrue();
    }

    /// <summary>文字列として演算すると空白と同じとされます。</summary>
    [Fact]
    public void 文字列として演算すると空白と同じとされます()
    {
        (tested + "A").Should().Be("A");
    }

    /// <summary>数値として加算すると0と同じとされます。</summary>
    [Fact]
    public void 数値として加算すると0と同じとされます()
    {
        (tested + 3).Should().Be(3);
    }

    /// <summary>数値として乗算すると0と同じとされます。</summary>
    [Fact]
    public void 数値として乗算すると0と同じとされます()
    {
        (tested * 3).Should().Be(0);
    }

    /// <summary>ToStringで中かっこに囲まれたBlankとなります。</summary>
    [Fact]
    public void ToStringで中かっこに囲まれたBlankとなります()
    {
        tested.ToString().Should().Be("{Blank}");
    }
}
