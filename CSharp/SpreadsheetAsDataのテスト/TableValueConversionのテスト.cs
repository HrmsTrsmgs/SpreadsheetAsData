using AwesomeAssertions;
using Marimo.SpreadsheetAsData;
using Xunit;

namespace Marimo.SpreadsheetAsData.Test;

/// <summary>セル値と型付き行のプロパティ値との変換を検証します。</summary>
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

    /// <summary>数値から整数への変換は最小値と最大値を含み、nullable型でも値を保持します。</summary>
    /// <param name="source">元の数値。</param>
    /// <param name="propertyType">変換先の型。</param>
    /// <param name="expected">変換後の整数。</param>
    [Theory]
    [InlineData((double)int.MinValue, typeof(int), int.MinValue)]
    [InlineData((double)int.MaxValue, typeof(int), int.MaxValue)]
    [InlineData(1d, typeof(int?), 1)]
    [InlineData(2d, typeof(int?), 2)]
    [InlineData(3d, typeof(int?), 3)]
    [InlineData(0d, typeof(int?), 0)]
    public void TryReadは整数として表せる数値をintへ変換します(double source, Type propertyType, int expected)
    {
        TableValueConversion.TryRead(source, propertyType, out var converted).Should().BeTrue();
        converted.Should().Be(expected);
    }

    /// <summary>小数やintの範囲外の数値を整数へ変換できないことを確認します。</summary>
    /// <param name="source">整数として読み込めない数値。</param>
    /// <param name="propertyType">変換先の型。</param>
    [Theory]
    [InlineData(4.4, typeof(int))]
    [InlineData(4.4, typeof(int?))]
    [InlineData((double)int.MinValue - 1, typeof(int))]
    [InlineData((double)int.MaxValue + 1, typeof(int))]
    public void TryReadはintで表せない数値の変換に失敗します(double source, Type propertyType)
    {
        TableValueConversion.TryRead(source, propertyType, out var converted).Should().BeFalse();
        converted.Should().BeNull();
    }

    /// <summary>doubleへの変換は数値をそのまま保持します。</summary>
    /// <param name="source">元の数値。</param>
    /// <param name="propertyType">変換先の型。</param>
    [Theory]
    [InlineData(4.4, typeof(double))]
    [InlineData(4.4, typeof(double?))]
    [InlineData(5.5, typeof(double?))]
    [InlineData(6.6, typeof(double?))]
    public void TryReadは数値をdoubleとして保持します(double source, Type propertyType)
    {
        TableValueConversion.TryRead(source, propertyType, out var converted).Should().BeTrue();
        converted.Should().Be(source);
    }

    /// <summary>boolへの変換は真偽値をそのまま保持します。</summary>
    /// <param name="source">元の真偽値。</param>
    /// <param name="propertyType">変換先の型。</param>
    [Theory]
    [InlineData(false, typeof(bool))]
    [InlineData(true, typeof(bool))]
    [InlineData(false, typeof(bool?))]
    [InlineData(true, typeof(bool?))]
    public void TryReadは真偽値をboolとして保持します(bool source, Type propertyType)
    {
        TableValueConversion.TryRead(source, propertyType, out var converted).Should().BeTrue();
        converted.Should().Be(source);
    }

    /// <summary>セルの日時をDateTimeとして保持します。</summary>
    [Fact]
    public void TryReadは日時をDateTimeとして保持します()
    {
        var source = new DateTime(2026, 11, 30, 9, 15, 20);

        TableValueConversion.TryRead(source, typeof(DateTime), out var converted).Should().BeTrue();
        converted.Should().Be(source);
    }

    /// <summary>文字列は空文字列の場合も読み込んだ文字列をそのまま保持します。</summary>
    /// <param name="source">元の文字列。</param>
    [Theory]
    [InlineData("")]
    [InlineData(" ")]
    [InlineData("text")]
    public void TryReadは文字列をそのまま保持します(string source)
    {
        TableValueConversion.TryRead(source, typeof(string), out var converted).Should().BeTrue();
        converted.Should().Be(source);
    }

    /// <summary>文字列から整数への変換失敗を検証します。</summary>
    [Fact]
    public void TryReadは文字列をintに変換できません()
    {
        TableValueConversion.TryRead("さしすせそ", typeof(int), out var converted).Should().BeFalse();
        converted.Should().BeNull();
    }

    /// <summary>objectへの変換はセルが持つ元の値を保持します。</summary>
    [Fact]
    public void TryReadはobjectに対して空白のセル値を保持します()
    {
        TableValueConversion.TryRead(new BlankValue(), typeof(object), out var converted).Should().BeTrue();
        converted.Should().Be(new BlankValue());
    }

    /// <summary>空白セルをnullableな数値型と真偽値型のnullとして読み込みます。</summary>
    /// <param name="propertyType">変換先のnullable型。</param>
    [Theory]
    [InlineData(typeof(double?))]
    [InlineData(typeof(int?))]
    [InlineData(typeof(bool?))]
    public void TryReadは空白をnullable型のnullへ変換します(Type propertyType)
    {
        TableValueConversion.TryRead(new BlankValue(), propertyType, out var converted).Should().BeTrue();
        converted.Should().BeNull();
    }

    /// <summary>空白セルを文字列用の空文字列や数値型と真偽値型の既定値に変換します。</summary>
    /// <param name="propertyType">変換先の型。</param>
    /// <param name="expected">その型の空白に対応する値。</param>
    [Theory]
    [InlineData(typeof(string), "")]
    [InlineData(typeof(int), 0)]
    [InlineData(typeof(double), 0d)]
    [InlineData(typeof(bool), false)]
    public void TryReadは空白を型に対応する値へ変換します(Type propertyType, object expected)
    {
        TableValueConversion.TryRead(new BlankValue(), propertyType, out var converted).Should().BeTrue();
        converted.Should().Be(expected);
    }

    /// <summary>空白以外のプロパティ値をセルに対応する型で書き込みます。</summary>
    /// <param name="source">元のプロパティ値。</param>
    /// <param name="expected">書き込むセル値。</param>
    [Theory]
    [InlineData(10, 10d)]
    [InlineData(30, 30d)]
    [InlineData(1.5, 1.5)]
    [InlineData(3.5, 3.5)]
    [InlineData(true, true)]
    [InlineData(false, false)]
    [InlineData(" ", " ")]
    [InlineData("text", "text")]
    public void TryWriteはプロパティ値を対応するセル値へ変換します(object source, object expected)
    {
        TableValueConversion.TryWrite(source, out var converted).Should().BeTrue();
        converted.Value.Should().Be(expected);
    }

    /// <summary>プロパティの日時をセルの日時値として保持します。</summary>
    [Fact]
    public void TryWriteはDateTimeをセルの日時値として保持します()
    {
        var source = new DateTime(2026, 12, 1, 14, 30, 45);

        TableValueConversion.TryWrite(source, out var converted).Should().BeTrue();
        converted.Value.Should().Be(source);
    }

    /// <summary>nullと空文字列をいずれも空白セル値へ変換します。</summary>
    /// <param name="source">空白として書き込む値。</param>
    [Theory]
    [InlineData(null)]
    [InlineData("")]
    public void TryWriteは空白を表すプロパティ値を空白セル値へ変換します(string? source)
    {
        TableValueConversion.TryWrite(source, out var converted).Should().BeTrue();
        converted.Value.Should().Be(new BlankValue());
    }

    /// <summary>対応するセル値がない型の変換失敗を検証します。</summary>
    [Fact]
    public void TryWriteはGuidをセル値に変換できません()
    {
        TableValueConversion.TryWrite(Guid.Empty, out var converted).Should().BeFalse();
        converted.Value.Should().BeNull();
    }
}
