using DocumentFormat.OpenXml.Spreadsheet;
using FluentAssertions;
using Xunit;

namespace Marimo.SpreadsheetAsData.Test;

/// <summary>
/// ExcelがStrict保存で日付型にする書式とセル値の条件を検証します。
/// </summary>
public sealed class ExcelDateClassificationTests
{
    const string DateFormat = "yyyy-mm-dd hh:mm:ss";

    [Theory]
    [InlineData("yyyy", "\"yyyy\"")]
    [InlineData("h:mm AM/PM", "AM/PM")]
    [InlineData("B2m", "B2")]
    [InlineData("0;0;yyyy;@", "0;0;0;@")]
    [InlineData("[$-F800]dddd\\,\\ mmmm\\ dd\\,\\ yyyy", "[$-F800]0")]
    [InlineData("[$-F400]h:mm:ss\\ AM/PM", "[$-F400]0")]
    public void 日時記号が書式として有効かどうかで判定が分かれます(string dateTimeFormat, string otherFormat)
    {
        ExcelDateClassification.IsDateOrTimeFormat(dateTimeFormat).Should().BeTrue();
        ExcelDateClassification.IsDateOrTimeFormat(otherFormat).Should().BeFalse();
    }

    [Theory]
    [InlineData("mm")]
    [InlineData("dd")]
    [InlineData("h")]
    [InlineData("mm:ss")]
    [InlineData("ss")]
    [InlineData("ss.000")]
    [InlineData("yyyy\"年\"mm\"月\"dd\"日\"")]
    public void 日時記号がある書式は日時書式です(string formatCode)
    {
        ExcelDateClassification.IsDateOrTimeFormat(formatCode).Should().BeTrue();
    }

    [Theory]
    [InlineData("[h]")]
    [InlineData("[hh]:mm")]
    [InlineData("[m]")]
    [InlineData("[mm]:ss")]
    [InlineData("[s].000")]
    [InlineData("[ss]")]
    public void 経過時間の記号がある書式もStrict保存では日付型の対象です(string formatCode)
    {
        ExcelDateClassification.IsDateOrTimeFormat(formatCode).Should().BeTrue();
    }

    [Theory]
    [InlineData("g")]
    [InlineData("e")]
    [InlineData("aaa")]
    [InlineData("aaaa")]
    [InlineData("bb")]
    [InlineData("bbbb")]
    [InlineData("[$-41E]bbbb")]
    public void 元号や曜日や仏暦の年を表す書式は日時書式です(string formatCode)
    {
        ExcelDateClassification.IsDateOrTimeFormat(formatCode).Should().BeTrue();
    }

    [Theory]
    [InlineData("General")]
    [InlineData("G/標準")]
    [InlineData(";;;")]
    [InlineData("0")]
    [InlineData("0.00")]
    [InlineData("0%")]
    [InlineData("# ?/?")]
    [InlineData("0.00E+00")]
    [InlineData("0.0E-00")]
    [InlineData("@")]
    [InlineData("A/P")]
    [InlineData("B1")]
    public void 通常の数値書式や日時の補助指定だけでは日時書式になりません(string formatCode)
    {
        ExcelDateClassification.IsDateOrTimeFormat(formatCode).Should().BeFalse();
    }

    [Theory]
    [InlineData("\\a")]
    [InlineData("\\a\\a")]
    [InlineData("0\"days\" ")]
    [InlineData("0\\d")]
    [InlineData("0_y")]
    [InlineData("0*d")]
    [InlineData("[$USD-409]0.00")]
    [InlineData("[DBNum1][$-411]0")]
    [InlineData("[赤]0.00")]
    public void 引用やエスケープや装飾に含まれる文字は日時記号として扱いません(string formatCode)
    {
        ExcelDateClassification.IsDateOrTimeFormat(formatCode).Should().BeFalse();
    }

    [Theory]
    [InlineData("[青]yyyy")]
    [InlineData("[DBNum1][$-411]ggge\"年\"m\"月\"d\"日\"")]
    [InlineData("\"0\"yyyy")]
    public void 補助指定や表示用の文字と並んでいても日時記号があれば日時書式です(string formatCode)
    {
        ExcelDateClassification.IsDateOrTimeFormat(formatCode).Should().BeTrue();
    }

    [Theory]
    [InlineData("yyyy;0")]
    [InlineData("0;yyyy")]
    [InlineData("0;0;yyyy")]
    [InlineData("[>46000]0;[<0]0;yyyy")]
    [InlineData("[>=5]0;[<3]ss;0")]
    [InlineData("0\"literal;year\";0;yyyy")]
    public void 数値用のセクションに日時記号があれば表示に使わない場合も日時書式です(string formatCode)
    {
        ExcelDateClassification.IsDateOrTimeFormat(formatCode).Should().BeTrue();
    }

    [Theory]
    [InlineData("0\"literal;year\";0")]
    [InlineData("0;0;0;\"yyyy\"@")]
    public void 区切りや文字列用セクションにある表示文字だけでは日時書式になりません(string formatCode)
    {
        ExcelDateClassification.IsDateOrTimeFormat(formatCode).Should().BeFalse();
    }

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    public void 書式コードがなければ日時書式になりません(string? formatCode)
    {
        ExcelDateClassification.IsDateOrTimeFormat(formatCode).Should().BeFalse();
    }

    [Fact]
    public void 同じセクションに日付記号と通常の数値プレースホルダーを混ぜると日時書式になりません()
    {
        ExcelDateClassification.IsDateOrTimeFormat("yyyy年mm月dd日(0)").Should().BeFalse();
    }

    [Fact]
    public void IsDateSerialValueはセル型が数値で範囲内の値に日時書式があればtrueを返します()
    {
        ExcelDateClassification.IsDateSerialValue("46356.4375", CellValues.Number, DateFormat, date1904: false).Should().BeTrue();
    }

    [Fact]
    public void IsDateSerialValueはセル型を省略しても範囲内の数値に日時書式があればtrueを返します()
    {
        ExcelDateClassification.IsDateSerialValue("46356.4375", null, "0;yyyy", date1904: false).Should().BeTrue();
    }

    [Theory]
    [InlineData("0.00")]
    [InlineData("[$-F800]0")]
    [InlineData(null)]
    [InlineData("")]
    public void IsDateSerialValueは範囲内の数値でも日時書式がなければfalseを返します(string? formatCode)
    {
        ExcelDateClassification.IsDateSerialValue("46356.4375", CellValues.Number, formatCode, date1904: false).Should().BeFalse();
    }

    [Theory]
    [InlineData("46356.4375")]
    [InlineData("", Skip = "Excel日時セル判定 08: 空文字列を判定するときに解除")]
    public void IsDateSerialValueは日時書式があってもセル型が文字列ならfalseを返します(string valueString)
    {
        ExcelDateClassification.IsDateSerialValue(valueString, CellValues.String, DateFormat, date1904: false).Should().BeFalse();
    }

    [Theory]
    [InlineData("0", Skip = "Excel日時セル判定 09: 偽の真偽値を判定するときに解除")]
    [InlineData("1", Skip = "Excel日時セル判定 10: 真の真偽値を判定するときに解除")]
    public void IsDateSerialValueは日時書式があってもセル型が真偽値ならfalseを返します(string valueString)
    {
        ExcelDateClassification.IsDateSerialValue(valueString, CellValues.Boolean, DateFormat, date1904: false).Should().BeFalse();
    }

    [Fact(Skip = "Excel日時セル判定 11: 空白セルを判定するときに解除")]
    public void IsDateSerialValueは日時書式があっても空白セルならfalseを返します()
    {
        ExcelDateClassification.IsDateSerialValue(null, null, DateFormat, date1904: false).Should().BeFalse();
    }

    [Fact(Skip = "Excel日時セル判定 12: すでに日時型の値を判定するときに解除")]
    public void IsDateSerialValueはセル型が日時ならfalseを返します()
    {
        ExcelDateClassification.IsDateSerialValue(
            "2026-11-30T10:30:00",
            CellValues.Date,
            DateFormat,
            date1904: false).Should().BeFalse();
    }

    [Theory]
    [InlineData("NaN", Skip = "Excel日時セル判定 13: NaNを判定するときに解除")]
    [InlineData("Infinity", Skip = "Excel日時セル判定 14: 正の無限大を判定するときに解除")]
    [InlineData("-Infinity", Skip = "Excel日時セル判定 15: 負の無限大を判定するときに解除")]
    public void IsDateSerialValueは有限でない数ならfalseを返します(string valueString)
    {
        ExcelDateClassification.IsDateSerialValue(valueString, CellValues.Number, DateFormat, date1904: false).Should().BeFalse();
    }

    [Theory]
    [InlineData("0", Skip = "Excel日時セル判定 16: 1900日付システムの下限を判定するときに解除")]
    [InlineData("1e-8", Skip = "Excel日時セル判定 17: 1900日付システムの下限直後を判定するときに解除")]
    [InlineData("59", Skip = "Excel日時セル判定 18: シリアル値60の前日を判定するときに解除")]
    [InlineData("60", Skip = "Excel日時セル判定 19: Excel上の1900年2月29日を判定するときに解除")]
    [InlineData("61", Skip = "Excel日時セル判定 20: シリアル値60の翌日を判定するときに解除")]
    [InlineData("2958465.99999999", Skip = "Excel日時セル判定 21: 1900日付システムの9999年12月31日の時刻を判定するときに解除")]
    public void IsDateSerialValueは1900日付システムで日付範囲内の数値ならtrueを返します(string serial)
    {
        ExcelDateClassification.IsDateSerialValue(serial, CellValues.Number, DateFormat, date1904: false).Should().BeTrue();
    }

    [Theory]
    [InlineData("-1e-8", Skip = "Excel日時セル判定 22: 1900日付システムの下限を下回る数値を判定するときに解除")]
    [InlineData("2958465.9999999995", Skip = "Excel日時セル判定 23: 1900日付システムの上限に最も近い下側の値をExcelが日付型にしないことを判定するときに解除")]
    [InlineData("2958466", Skip = "Excel日時セル判定 24: 1900日付システムの最終日の翌日の開始を判定するときに解除")]
    [InlineData("2958466.00000001", Skip = "Excel日時セル判定 25: 1900日付システムの上限直後を判定するときに解除")]
    public void IsDateSerialValueは1900日付システムで日付範囲外の数値ならfalseを返します(string serial)
    {
        ExcelDateClassification.IsDateSerialValue(serial, CellValues.Number, DateFormat, date1904: false).Should().BeFalse();
    }

    [Theory]
    [InlineData("0", Skip = "Excel日時セル判定 26: 1904日付システムの下限を判定するときに解除")]
    [InlineData("1e-8", Skip = "Excel日時セル判定 27: 1904日付システムの下限直後を判定するときに解除")]
    [InlineData("2957003.99999999", Skip = "Excel日時セル判定 28: 1904日付システムの9999年12月31日の時刻を判定するときに解除")]
    public void IsDateSerialValueは1904日付システムで日付範囲内の数値ならtrueを返します(string serial)
    {
        ExcelDateClassification.IsDateSerialValue(serial, CellValues.Number, DateFormat, date1904: true).Should().BeTrue();
    }

    [Theory]
    [InlineData("-1e-8", Skip = "Excel日時セル判定 29: 1904日付システムの下限を下回る数値を判定するときに解除")]
    [InlineData("2957003.9999999995", Skip = "Excel日時セル判定 30: 1904日付システムの上限に最も近い下側の値をExcelが日付型にしないことを判定するときに解除")]
    [InlineData("2957004", Skip = "Excel日時セル判定 31: 1904日付システムの最終日の翌日の開始を判定するときに解除")]
    [InlineData("2957004.00000001", Skip = "Excel日時セル判定 32: 1904日付システムの上限直後を判定するときに解除")]
    public void IsDateSerialValueは1904日付システムで日付範囲外の数値ならfalseを返します(string serial)
    {
        ExcelDateClassification.IsDateSerialValue(serial, CellValues.Number, DateFormat, date1904: true).Should().BeFalse();
    }
}
