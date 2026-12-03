using AwesomeAssertions;
using Marimo.SpreadsheetAsData;
using Xunit;

namespace Marimo.SpreadsheetAsData.Test;

/// <summary>整数範囲に開始位置が含まれ、終了位置が含まれないことを内側と外側の値で検証します。</summary>
public class RangeExtensionsのテスト
{
    /// <summary>Containsは開始位置以上で終了位置より小さい値を含みます。</summary>
    /// <param name="value">このケースで変換または判定する入力値。</param>
    [Theory]
    [InlineData(0)]
    [InlineData(1)]
    [InlineData(2)]
    public void Containsは開始位置以上で終了位置より小さい値を含みます(int value)
    {
        (0..3).Contains(value).Should().BeTrue();
    }

    /// <summary>Containsは開始位置未満または終了位置以上の値を含みません。</summary>
    /// <param name="value">このケースで変換または判定する入力値。</param>
    [Theory]
    [InlineData(-1)]
    [InlineData(3)]
    public void Containsは開始位置未満または終了位置以上の値を含みません(int value)
    {
        (0..3).Contains(value).Should().BeFalse();
    }

    /// <summary>末尾基準の開始位置が指定された範囲は照合できません。</summary>
    [Fact]
    public void Containsは末尾基準の開始位置を拒否します()
    {
        var lookup = () => (^1..3).Contains(1);

        lookup.Should().Throw<NotSupportedException>();
    }

    /// <summary>末尾基準の終了位置が指定された範囲は照合できません。</summary>
    [Fact]
    public void Containsは末尾基準の終了位置を拒否します()
    {
        var lookup = () => (0..^1).Contains(1);

        lookup.Should().Throw<NotSupportedException>();
    }

    /// <summary>符号なし整数でも、先頭基準の開始位置を含み終了位置を含みません。</summary>
    /// <param name="value">照合する符号なし整数。</param>
    /// <param name="expected">指定範囲に値が含まれるかどうか。</param>
    [Theory]
    [InlineData(0U, false)]
    [InlineData(1U, true)]
    [InlineData(2U, true)]
    [InlineData(3U, false)]
    public void Containsは符号なし整数を終端排他で照合します(uint value, bool expected)
    {
        (1..3).Contains(value).Should().Be(expected);
    }

    /// <summary>符号付き整数へ変換できない値は範囲の末尾基準を検査する前に拒否します。</summary>
    [Fact]
    public void Containsはintの上限を超える値を範囲外とします()
    {
        (0..^1).Contains((uint)int.MaxValue + 1).Should().BeFalse();
    }
}
