using AwesomeAssertions;
using Marimo.SpreadsheetAsData;
using Xunit;

namespace Marimo.SpreadsheetAsData.Test;

/// <summary>シート名、絶対参照、範囲の始点と終点を解析し、不正な参照と区別できることを検証します。</summary>
public class CellRangeReferenceのテスト
{
    /// <summary>TryParseは単一セル参照を始点と終点が同じ範囲に正規化します。</summary>
    /// <param name="reference">解析対象のセル参照。</param>
    /// <param name="sheetName">期待するシート名。</param>
    /// <param name="topLeft">期待する始点のセル番地。</param>
    /// <param name="bottomRight">期待する終点のセル番地。</param>
    [Theory]
    [InlineData("A1", null, "A1", "A1")]
    [InlineData("$A$1", null, "A1", "A1")]
    [InlineData("Sheet1!A1", "Sheet1", "A1", "A1")]
    [InlineData("Sheet1!$A$1", "Sheet1", "A1", "A1")]
    public void TryParseは単一セル参照を単一セル範囲に正規化します(
        string reference,
        string? sheetName,
        string topLeft,
        string bottomRight)
    {
        CellRangeReference.TryParse(reference, out var tested).Should().BeTrue();

        AssertParsedRange(tested, sheetName, topLeft, bottomRight);
    }

    /// <summary>TryParseは範囲参照をシート名と始点・終点に正規化します。</summary>
    /// <param name="reference">解析対象の範囲参照。</param>
    /// <param name="sheetName">期待するシート名。</param>
    /// <param name="topLeft">期待する始点のセル番地。</param>
    /// <param name="bottomRight">期待する終点のセル番地。</param>
    [Theory]
    [InlineData("A1:B2", null, "A1", "B2")]
    [InlineData("$A$1:$B$2", null, "A1", "B2")]
    [InlineData("Sheet1!A1:B2", "Sheet1", "A1", "B2")]
    public void TryParseは範囲参照をシート名と始点および終点に正規化します(
        string reference,
        string? sheetName,
        string topLeft,
        string bottomRight)
    {
        CellRangeReference.TryParse(reference, out var tested).Should().BeTrue();

        AssertParsedRange(tested, sheetName, topLeft, bottomRight);
    }

    /// <summary>TryParseはExcelで使用可能な最大の行または列を含む範囲参照を読み取ります。</summary>
    /// <param name="reference">解析対象の範囲参照。</param>
    /// <param name="sheetName">期待するシート名。</param>
    /// <param name="topLeft">期待する始点のセル番地。</param>
    /// <param name="bottomRight">期待する終点のセル番地。</param>
    [Theory]
    [InlineData("A1:XFD1", null, "A1", "XFD1")]
    [InlineData("A1:A1048576", null, "A1", "A1048576")]
    public void TryParseはExcelで使用可能な最大の行または列を含む範囲参照を読み取ります(
        string reference,
        string? sheetName,
        string topLeft,
        string bottomRight)
    {
        CellRangeReference.TryParse(reference, out var tested).Should().BeTrue();

        AssertParsedRange(tested, sheetName, topLeft, bottomRight);
    }

    /// <summary>TryParseは引用されたシート名を元の名前へ戻します。</summary>
    /// <param name="reference">解析対象のセル参照。</param>
    /// <param name="sheetName">期待するシート名。</param>
    /// <param name="topLeft">期待する始点のセル番地。</param>
    /// <param name="bottomRight">期待する終点のセル番地。</param>
    [Theory]
    [InlineData("'Order Details'!$A$1", "Order Details", "A1", "A1")]
    [InlineData("'O''Brien'!$A$1", "O'Brien", "A1", "A1")]
    [InlineData("'Order!Details'!$A$1", "Order!Details", "A1", "A1")]
    public void TryParseは引用されたシート名を元の名前へ戻します(
        string reference,
        string sheetName,
        string topLeft,
        string bottomRight)
    {
        CellRangeReference.TryParse(reference, out var tested).Should().BeTrue();

        AssertParsedRange(tested, sheetName, topLeft, bottomRight);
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

    /// <summary>解析したシート名と始点・終点を、期待するシート名とセル番地に照合します。</summary>
    static void AssertParsedRange(CellRangeReference tested, string? sheetName, string topLeft, string bottomRight)
    {
        tested.SheetName.Should().Be(sheetName);
        tested.TopLeft.ToString().Should().Be(topLeft);
        tested.BottomRight.ToString().Should().Be(bottomRight);
    }
}
