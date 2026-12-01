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
}
