using AwesomeAssertions;
using Marimo.SpreadsheetAsData;
using Xunit;

namespace Marimo.SpreadsheetAsData.Test;

/// <summary>空白セルの値を文字列や数値として比較・演算した場合の結果を検証します。</summary>
public class BlankValueのテスト
{
    /// <summary>比較すると空白と同じとされます。</summary>
    [Fact]
    public void 比較すると空白と同じとされます()
    {
        var tested = new BlankValue();

        (tested == "").Should().BeTrue();
    }

    /// <summary>比較するとdoubleの0と同じとされます。</summary>
    [Fact]
    public void 比較するとdoubleの0と同じとされます()
    {
        var tested = new BlankValue();

        (tested == .0).Should().BeTrue();
    }

    /// <summary>文字列として演算すると空白と同じとされます。</summary>
    [Fact]
    public void 文字列として演算すると空白と同じとされます()
    {
        var tested = new BlankValue();

        (tested + "A").Should().Be("A");
    }

    /// <summary>数値として加算すると0と同じとされます。</summary>
    [Fact]
    public void 数値として加算すると0と同じとされます()
    {
        var tested = new BlankValue();

        (tested + 3).Should().Be(3);
    }

    /// <summary>数値として乗算すると0と同じとされます。</summary>
    [Fact]
    public void 数値として乗算すると0と同じとされます()
    {
        var tested = new BlankValue();

        (tested * 3).Should().Be(0);
    }

    /// <summary>ToStringで中かっこに囲まれたBlankとなります。</summary>
    [Fact]
    public void ToStringで中かっこに囲まれたBlankとなります()
    {
        var tested = new BlankValue();

        tested.ToString().Should().Be("{Blank}");
    }
}
