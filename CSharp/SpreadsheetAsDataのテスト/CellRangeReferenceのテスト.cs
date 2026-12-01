using AwesomeAssertions;
using Marimo.SpreadsheetAsData;
using Xunit;

namespace Marimo.SpreadsheetAsData.Test;

/// <summary>シート名、絶対参照、範囲の始点と終点を解析し、不正な参照と区別できることを検証します。</summary>
public class CellRangeReferenceのテスト
{
    /// <summary>TryParseは引用されたシート名を元の名前へ戻します。</summary>
    /// <param name="reference">解析対象のセルまたは範囲の参照文字列。</param>
    /// <param name="sheetName">対象のワークシート名。</param>
    [Theory]
    [InlineData("'Order Details'!$A$1", "Order Details")]
    [InlineData("'O''Brien'!$A$1", "O'Brien")]
    [InlineData("'Order!Details'!$A$1", "Order!Details")]
    public void TryParseは引用されたシート名を元の名前へ戻します(string reference, string sheetName)
    {
        CellRangeReference.TryParse(reference, out var tested).Should().BeTrue();

        tested.SheetName.Should().Be(sheetName);
        tested.TopLeft.Should().Be(CellName.Parse("A1"));
        tested.BottomRight.Should().Be(CellName.Parse("A1"));
    }

    /// <summary>TryParseはA1形式の範囲参照を変換します。</summary>
    [Fact]
    public void TryParseはA1形式の範囲参照を変換します()
    {
        CellRangeReference.TryParse("A1:B2", out var tested).Should().BeTrue();

        tested.SheetName.Should().BeNull();
        tested.TopLeft.Should().Be(CellName.Parse("A1"));
        tested.BottomRight.Should().Be(CellName.Parse("B2"));
    }

    /// <summary>TryParseは絶対参照の範囲参照を相対参照へ正規化します。</summary>
    [Fact]
    public void TryParseは絶対参照の範囲参照を相対参照へ正規化します()
    {
        CellRangeReference.TryParse("$A$1:$B$2", out var tested).Should().BeTrue();

        tested.SheetName.Should().BeNull();
        tested.TopLeft.Should().Be(CellName.Parse("A1"));
        tested.BottomRight.Should().Be(CellName.Parse("B2"));
    }

    /// <summary>TryParseはシート名付き範囲参照を変換します。</summary>
    [Fact]
    public void TryParseはシート名付き範囲参照を変換します()
    {
        CellRangeReference.TryParse("Sheet1!A1:B2", out var tested).Should().BeTrue();

        tested.SheetName.Should().Be("Sheet1");
        tested.TopLeft.Should().Be(CellName.Parse("A1"));
        tested.BottomRight.Should().Be(CellName.Parse("B2"));
    }

    /// <summary>TryParseはExcelで使用可能な最大列を含む範囲参照を変換します。</summary>
    [Fact]
    public void TryParseはExcelで使用可能な最大列を含む範囲参照を変換します()
    {
        CellRangeReference.TryParse("A1:XFD1", out var tested).Should().BeTrue();

        tested.SheetName.Should().BeNull();
        tested.TopLeft.Should().Be(CellName.Parse("A1"));
        tested.BottomRight.Should().Be(CellName.Parse("XFD1"));
    }

    /// <summary>TryParseはExcelで使用可能な最大行を含む範囲参照を変換します。</summary>
    [Fact]
    public void TryParseはExcelで使用可能な最大行を含む範囲参照を変換します()
    {
        CellRangeReference.TryParse("A1:A1048576", out var tested).Should().BeTrue();

        tested.SheetName.Should().BeNull();
        tested.TopLeft.Should().Be(CellName.Parse("A1"));
        tested.BottomRight.Should().Be(CellName.Parse("A1048576"));
    }

    /// <summary>TryParseはシート名付き単一セル参照を単一セル範囲として変換します。</summary>
    [Fact]
    public void TryParseはシート名付き単一セル参照を単一セル範囲として変換します()
    {
        CellRangeReference.TryParse("Sheet1!A1", out var tested).Should().BeTrue();

        tested.SheetName.Should().Be("Sheet1");
        tested.TopLeft.Should().Be(CellName.Parse("A1"));
        tested.BottomRight.Should().Be(CellName.Parse("A1"));
    }

    /// <summary>TryParseは単一セル参照を単一セル範囲として変換します。</summary>
    [Fact]
    public void TryParseは単一セル参照を単一セル範囲として変換します()
    {
        CellRangeReference.TryParse("A1", out var tested).Should().BeTrue();

        tested.SheetName.Should().BeNull();
        tested.TopLeft.Should().Be(CellName.Parse("A1"));
        tested.BottomRight.Should().Be(CellName.Parse("A1"));
    }

    /// <summary>TryParseはシート名付き絶対セル参照を相対参照の単一セル範囲へ正規化します。</summary>
    [Fact]
    public void TryParseはシート名付き絶対セル参照を相対参照の単一セル範囲へ正規化します()
    {
        CellRangeReference.TryParse("Sheet1!$A$1", out var tested).Should().BeTrue();

        tested.SheetName.Should().Be("Sheet1");
        tested.TopLeft.Should().Be(CellName.Parse("A1"));
        tested.BottomRight.Should().Be(CellName.Parse("A1"));
    }

    /// <summary>TryParseは絶対セル参照を相対参照の単一セル範囲へ正規化します。</summary>
    [Fact]
    public void TryParseは絶対セル参照を相対参照の単一セル範囲へ正規化します()
    {
        CellRangeReference.TryParse("$A$1", out var tested).Should().BeTrue();

        tested.SheetName.Should().BeNull();
        tested.TopLeft.Should().Be(CellName.Parse("A1"));
        tested.BottomRight.Should().Be(CellName.Parse("A1"));
    }

    /// <summary>ParseはA1形式でない範囲参照を指定した場合に<see cref="FormatException"/> が報告されることを確認します。</summary>
    [Fact]
    public void ParseはA1形式でない範囲参照を指定した場合に失敗します()
    {
        var action = () => CellRangeReference.Parse("A1:B2:C3");

        action.Should().Throw<FormatException>();
    }

    /// <summary>TryParseはA1形式でないセルを含む範囲参照を変換しません。</summary>
    /// <param name="reference">解析対象のセルまたは範囲の参照文字列。</param>
    [Theory]
    [InlineData("abc:def")]
    [InlineData("A$$1:B2")]
    public void TryParseはA1形式でないセルを含む範囲参照を変換しません(
        string reference)
    {
        CellRangeReference.TryParse(reference, out _).Should().BeFalse();
    }

    /// <summary>TryParseはA1形式でない単一セル範囲参照を変換しません。</summary>
    /// <param name="reference">解析対象のセルまたは範囲の参照文字列。</param>
    [Theory]
    [InlineData("Sheet1!abc")]
    [InlineData("Sheet1!A$$1")]
    public void TryParseはA1形式でない単一セル範囲参照を変換しません(
        string reference)
    {
        CellRangeReference.TryParse(reference, out _).Should().BeFalse();
    }

    /// <summary>TryParseはExcelで使用可能な範囲を超えたセル参照を変換しません。</summary>
    /// <param name="reference">解析対象のセルまたは範囲の参照文字列。</param>
    [Theory]
    [InlineData("A0:B1")]
    [InlineData("A1:B0")]
    [InlineData("XFE1:XFE2")]
    [InlineData("A1048577:B1048577")]
    public void TryParseはExcelで使用可能な範囲を超えたセル参照を変換しません(
        string reference)
    {
        CellRangeReference.TryParse(reference, out _).Should().BeFalse();
    }

    /// <summary>TryParseは始点または終点がない範囲参照を変換しません。</summary>
    /// <param name="reference">解析対象のセルまたは範囲の参照文字列。</param>
    [Theory]
    [InlineData(":B2")]
    [InlineData("A1:")]
    public void TryParseは始点または終点がない範囲参照を変換しません(
        string reference)
    {
        CellRangeReference.TryParse(reference, out _).Should().BeFalse();
    }
}
