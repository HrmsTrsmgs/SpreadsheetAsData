using AwesomeAssertions;
using Marimo.SpreadsheetAsData;
using Xunit;

namespace Marimo.SpreadsheetAsData.Test;

/// <summary>空白セルの値を文字列や数値として比較・演算した場合の結果を検証します。</summary>
public class BlankValueのテスト
{
    /// <summary>各テストで比較や演算に使う空白値です。</summary>
    readonly BlankValue tested;

    /// <summary>テストごとに空白値を用意します。</summary>
    public BlankValueのテスト()
    {
        tested = new();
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
