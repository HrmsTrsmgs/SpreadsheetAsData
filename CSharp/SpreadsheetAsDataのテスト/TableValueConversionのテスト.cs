using AwesomeAssertions;
using Marimo.SpreadsheetAsData;
using Xunit;

namespace Marimo.SpreadsheetAsData.Test;

/// <summary>Excelの数値を端数や範囲超過なく整数へ変換できる条件を検証します。</summary>
public class TableValueConversionのテスト
{
    /// <summary>整数かつintの範囲内の数値だけを変換可能と判定します。</summary>
    /// <param name="value">このケースで変換または判定する入力値。</param>
    /// <param name="expected">この入力に対する期待結果。</param>
    [Theory]
    [InlineData((double)int.MinValue, true)]
    [InlineData((double)int.MaxValue, true)]
    [InlineData((double)int.MinValue - 1, false)]
    [InlineData((double)int.MaxValue + 1, false)]
    [InlineData(1.5, false)]
    [InlineData(double.NaN, false)]
    [InlineData(double.PositiveInfinity, false)]
    public void 整数かつintの範囲内の数値だけを変換可能と判定します(double value, bool expected)
    {
        TableValueConversion.CanConvertToInt32(value).Should().Be(expected);
    }
}
