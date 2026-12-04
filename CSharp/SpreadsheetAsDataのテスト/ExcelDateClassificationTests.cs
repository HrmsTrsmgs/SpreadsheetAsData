using AwesomeAssertions;
using DocumentFormat.OpenXml.Spreadsheet;
using Xunit;

namespace Marimo.SpreadsheetAsData.Test;

/// <summary>
/// ExcelがStrict保存で日付型にする書式とセル値の条件を検証します。
/// </summary>
public sealed class ExcelDateClassificationのテスト
{
    /// <summary>日付と時刻の判定に使う代表的なExcel書式です。</summary>
    const string DateFormat = "yyyy-mm-dd hh:mm:ss";

    /// <summary>日時として機能する記号と、似た文字を別の意味で使う書式を区別します。</summary>
    /// <param name="dateTimeFormat">日時として判定される書式コード。</param>
    /// <param name="otherFormat">日時にならない比較用の書式コード。</param>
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

    /// <summary>単独または時分秒を組み合わせた日時記号を認識します。</summary>
    /// <param name="formatCode">検証する日時書式コード。</param>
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

    /// <summary>角括弧内の経過時間記号を日時書式として認識します。</summary>
    /// <param name="formatCode">検証する経過時間の書式コード。</param>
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

    /// <summary>和暦・曜日・仏暦を表すExcel固有の記号を日時書式として認識します。</summary>
    /// <param name="formatCode">地域固有の日時記号を含む書式コード。</param>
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

    /// <summary>日時を表す記号のない通常書式や補助指定を除外します。</summary>
    /// <param name="formatCode">日時記号を持たない書式コード。</param>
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

    /// <summary>引用、エスケープ、装飾として使われる文字を日時判定から除外します。</summary>
    /// <param name="formatCode">日時に似た文字を装飾として含む書式コード。</param>
    [Theory]
    [InlineData("\\a")]
    [InlineData("\\a\\a")]
    [InlineData("0\"days\" ")]
    [InlineData("0\\d")]
    [InlineData("#\\h")]
    [InlineData("0_y")]
    [InlineData("0*d")]
    [InlineData("[$USD-409]0.00")]
    [InlineData("[DBNum1][$-411]0")]
    [InlineData("[赤]0.00")]
    public void 引用やエスケープや装飾に含まれる文字は日時記号として扱いません(string formatCode)
    {
        ExcelDateClassification.IsDateOrTimeFormat(formatCode).Should().BeFalse();
    }

    /// <summary>色や地域指定、表示文字と並んだ日時記号を認識します。</summary>
    /// <param name="formatCode">補助指定と有効な日時記号を含む書式コード。</param>
    [Theory]
    [InlineData("[青]yyyy")]
    [InlineData("[DBNum1][$-411]ggge\"年\"m\"月\"d\"日\"")]
    [InlineData("\"0\"yyyy")]
    public void 補助指定や表示用の文字と並んでいても日時記号があれば日時書式です(string formatCode)
    {
        ExcelDateClassification.IsDateOrTimeFormat(formatCode).Should().BeTrue();
    }

    /// <summary>数値の条件やセクションの位置にかかわらず、有効な日時記号を認識します。</summary>
    /// <param name="formatCode">数値用セクションのいずれかに日時記号を持つ書式コード。</param>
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

    /// <summary>セクションの区切りや表示用リテラルを日時記号から区別します。</summary>
    /// <param name="formatCode">日時に似た文字をリテラルとして含む書式コード。</param>
    [Theory]
    [InlineData("0\"literal;year\";0")]
    [InlineData("0;0;0;\"yyyy\"@")]
    public void 区切りや文字列用セクションにある表示文字だけでは日時書式になりません(string formatCode)
    {
        ExcelDateClassification.IsDateOrTimeFormat(formatCode).Should().BeFalse();
    }

    /// <summary>書式コードがnullまたは空文字列の場合は日時書式になりません。</summary>
    /// <param name="formatCode">省略された書式コード。</param>
    [Theory]
    [InlineData(null)]
    [InlineData("")]
    public void 書式コードがなければ日時書式になりません(string? formatCode)
    {
        ExcelDateClassification.IsDateOrTimeFormat(formatCode).Should().BeFalse();
    }

    /// <summary>日時記号と数値の桁指定が共存するセクションを日時判定から除外します。</summary>
    [Fact]
    public void 同じセクションに日付記号と通常の数値プレースホルダーを混ぜると日時書式になりません()
    {
        ExcelDateClassification.IsDateOrTimeFormat("yyyy年mm月dd日(0)").Should().BeFalse();
    }

    /// <summary>数値型セルの範囲内のシリアル値を日時として判定します。</summary>
    [Fact]
    public void IsDateSerialValueはセル型が数値で範囲内の値に日時書式があればtrueを返します()
    {
        ExcelDateClassification.IsDateSerialValue("46356.4375", CellValues.Number, DateFormat, date1904: false).Should().BeTrue();
    }

    /// <summary>型属性を省略したセルでも、日時書式と範囲内の数値から日付シリアル値を判定します。</summary>
    [Fact]
    public void IsDateSerialValueはセル型を省略しても範囲内の数値に日時書式があればtrueを返します()
    {
        ExcelDateClassification.IsDateSerialValue("46356.4375", null, "0;yyyy", date1904: false).Should().BeTrue();
    }

    /// <summary>シリアル値の範囲内でも、書式が数値用または未指定なら日時になりません。</summary>
    /// <param name="formatCode">日時を表さない書式コード。</param>
    [Theory]
    [InlineData("0.00")]
    [InlineData("[$-F800]0")]
    [InlineData(null)]
    [InlineData("")]
    public void IsDateSerialValueは範囲内の数値でも日時書式がなければfalseを返します(string? formatCode)
    {
        ExcelDateClassification.IsDateSerialValue("46356.4375", CellValues.Number, formatCode, date1904: false).Should().BeFalse();
    }

    /// <summary>日時書式を指定した文字列型セルも数値の日付シリアル値から区別します。</summary>
    /// <param name="valueString">文字列型セルの内容。</param>
    [Theory]
    [InlineData("46356.4375")]
    [InlineData("")]
    public void IsDateSerialValueは日時書式があってもセル型が文字列ならfalseを返します(string valueString)
    {
        ExcelDateClassification.IsDateSerialValue(valueString, CellValues.String, DateFormat, date1904: false).Should().BeFalse();
    }

    /// <summary>日時書式のある真偽値型セルの0と1を日付シリアル値から区別します。</summary>
    /// <param name="valueString">真偽値型セルの保存表記。</param>
    [Theory]
    [InlineData("0")]
    [InlineData("1")]
    public void IsDateSerialValueは日時書式があってもセル型が真偽値ならfalseを返します(string valueString)
    {
        ExcelDateClassification.IsDateSerialValue(valueString, CellValues.Boolean, DateFormat, date1904: false).Should().BeFalse();
    }

    /// <summary>空白や不正な数値表記は日付シリアル値として扱いません。</summary>
    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("  ")]
    [InlineData("日付ではない値")]
    public void IsDateSerialValueはセルに数値として読み取れる文字列がなければfalseを返します(string? valueString)
    {
        ExcelDateClassification.IsDateSerialValue(valueString, null, DateFormat, date1904: false).Should().BeFalse();
    }

    /// <summary>日時型のISO表記を数値の日付シリアル値から区別します。</summary>
    [Fact]
    public void IsDateSerialValueはセル型が日時ならfalseを返します()
    {
        ExcelDateClassification.IsDateSerialValue(
            "2026-11-30T10:30:00",
            CellValues.Date,
            DateFormat,
            date1904: false).Should().BeFalse();
    }

    /// <summary>非数と正負の無限大を日付シリアル値から除外します。</summary>
    /// <param name="valueString">有限でない数を表す文字列。</param>
    [Theory]
    [InlineData("NaN")]
    [InlineData("Infinity")]
    [InlineData("-Infinity")]
    public void IsDateSerialValueは有限でない数ならfalseを返します(string valueString)
    {
        ExcelDateClassification.IsDateSerialValue(valueString, CellValues.Number, DateFormat, date1904: false).Should().BeFalse();
    }

    /// <summary>1900日付システムの下限、互換用の値、上限手前の数値を認識します。</summary>
    /// <param name="serial">1900日付システムで範囲内の値の表記。</param>
    [Theory]
    [InlineData("0")]
    [InlineData("1e-8")]
    [InlineData("59")]
    [InlineData("60")]
    [InlineData("61")]
    [InlineData("2958465.99999999")]
    public void IsDateSerialValueは1900日付システムで日付範囲内の数値ならtrueを返します(string serial)
    {
        ExcelDateClassification.IsDateSerialValue(serial, CellValues.Number, DateFormat, date1904: false).Should().BeTrue();
    }

    /// <summary>1900日付システムの下限未満と上限の境界から外れる数値を拒否します。</summary>
    /// <param name="serial">1900日付システムの日付範囲外にある値の表記。</param>
    [Theory]
    [InlineData("-1e-8")]
    [InlineData("2958465.9999999995")]
    [InlineData("2958466")]
    [InlineData("2958466.00000001")]
    public void IsDateSerialValueは1900日付システムで日付範囲外の数値ならfalseを返します(string serial)
    {
        ExcelDateClassification.IsDateSerialValue(serial, CellValues.Number, DateFormat, date1904: false).Should().BeFalse();
    }

    /// <summary>1904日付システムの下限と上限手前の数値を認識します。</summary>
    /// <param name="serial">1904日付システムで範囲内の値の表記。</param>
    [Theory]
    [InlineData("0")]
    [InlineData("1e-8")]
    [InlineData("2957003.99999999")]
    public void IsDateSerialValueは1904日付システムで日付範囲内の数値ならtrueを返します(string serial)
    {
        ExcelDateClassification.IsDateSerialValue(serial, CellValues.Number, DateFormat, date1904: true).Should().BeTrue();
    }

    /// <summary>1904日付システムの下限未満と上限の境界から外れる数値を拒否します。</summary>
    /// <param name="serial">1904日付システムの日付範囲外にある値の表記。</param>
    [Theory]
    [InlineData("-1e-8")]
    [InlineData("2957003.9999999995")]
    [InlineData("2957004")]
    [InlineData("2957004.00000001")]
    public void IsDateSerialValueは1904日付システムで日付範囲外の数値ならfalseを返します(string serial)
    {
        ExcelDateClassification.IsDateSerialValue(serial, CellValues.Number, DateFormat, date1904: true).Should().BeFalse();
    }
}
