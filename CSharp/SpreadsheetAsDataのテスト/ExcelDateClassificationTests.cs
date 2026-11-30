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
    [InlineData("yyyy", "\"yyyy\"", Skip = "Excel日時書式の対照 01: 年の記号と引用された表示文字を区別するときに解除")]
    [InlineData("h:mm AM/PM", "AM/PM", Skip = "Excel日時書式の対照 02: 時刻と午前午後の表示指定だけの書式を区別するときに解除")]
    [InlineData("B2m", "B2", Skip = "Excel日時書式の対照 03: 月の記号を持つ書式と暦の選択だけの書式を区別するときに解除")]
    [InlineData("0;0;yyyy;@", "0;0;0;@", Skip = "Excel日時書式の対照 04: 第3セクションの年の記号と数値記号を区別するときに解除")]
    [InlineData("[$-F800]dddd\\,\\ mmmm\\ dd\\,\\ yyyy", "[$-F800]0", Skip = "Excel日時書式の対照 05: システム日付指定の後に日時記号があるかを判定するときに解除")]
    [InlineData("[$-F400]h:mm:ss\\ AM/PM", "[$-F400]0", Skip = "Excel日時書式の対照 06: システム時刻指定の後に時刻記号があるかを判定するときに解除")]
    public void 日時記号が書式として有効かどうかで判定が分かれます(string dateTimeFormat, string otherFormat)
    {
        ExcelDateClassification.IsDateOrTimeFormat(dateTimeFormat).Should().BeTrue();
        ExcelDateClassification.IsDateOrTimeFormat(otherFormat).Should().BeFalse();
    }

    [Theory]
    [InlineData("mm", Skip = "Excel日時書式判定 01: 月だけの書式を判定するときに解除")]
    [InlineData("dd", Skip = "Excel日時書式判定 02: 日だけの書式を判定するときに解除")]
    [InlineData("h", Skip = "Excel日時書式判定 03: 時だけの書式を判定するときに解除")]
    [InlineData("mm:ss", Skip = "Excel日時書式判定 04: 分と秒の書式を判定するときに解除")]
    [InlineData("ss", Skip = "Excel日時書式判定 05: 秒だけの書式を判定するときに解除")]
    [InlineData("ss.000", Skip = "Excel日時書式判定 06: 秒の小数部を含む書式を判定するときに解除")]
    [InlineData("yyyy\"年\"mm\"月\"dd\"日\"", Skip = "Excel日時書式判定 07: 単位を引用した日付書式を判定するときに解除")]
    public void 日時記号がある書式は日時書式です(string formatCode)
    {
        ExcelDateClassification.IsDateOrTimeFormat(formatCode).Should().BeTrue();
    }

    [Theory]
    [InlineData("[h]", Skip = "Excel日時書式判定 08: 経過時間の時間書式を判定するときに解除")]
    [InlineData("[hh]:mm", Skip = "Excel日時書式判定 09: 2桁の経過時間の時間書式を判定するときに解除")]
    [InlineData("[m]", Skip = "Excel日時書式判定 10: 経過時間の分書式を判定するときに解除")]
    [InlineData("[mm]:ss", Skip = "Excel日時書式判定 11: 2桁の経過時間の分書式を判定するときに解除")]
    [InlineData("[s].000", Skip = "Excel日時書式判定 12: 小数秒を含む経過時間書式を判定するときに解除")]
    [InlineData("[ss]", Skip = "Excel日時書式判定 13: 2桁の経過時間の秒書式を判定するときに解除")]
    public void 経過時間の記号がある書式もStrict保存では日付型の対象です(string formatCode)
    {
        ExcelDateClassification.IsDateOrTimeFormat(formatCode).Should().BeTrue();
    }

    [Theory]
    [InlineData("g", Skip = "Excel日時書式判定 14: 元号の書式を判定するときに解除")]
    [InlineData("e", Skip = "Excel日時書式判定 15: 元号年の書式を判定するときに解除")]
    [InlineData("aaa", Skip = "Excel日時書式判定 16: 曜日の略称書式を判定するときに解除")]
    [InlineData("aaaa", Skip = "Excel日時書式判定 17: 曜日の正式名書式を判定するときに解除")]
    [InlineData("bb", Skip = "Excel日時書式判定 18: 仏暦の年の短い書式を判定するときに解除")]
    [InlineData("bbbb", Skip = "Excel日時書式判定 19: 仏暦の年の長い書式を判定するときに解除")]
    [InlineData("[$-41E]bbbb", Skip = "Excel日時書式判定 20: ロケールを指定した暦年の書式を判定するときに解除")]
    public void 元号や曜日や仏暦の年を表す書式は日時書式です(string formatCode)
    {
        ExcelDateClassification.IsDateOrTimeFormat(formatCode).Should().BeTrue();
    }

    [Theory]
    [InlineData("General", Skip = "Excel日時書式判定 21: 標準書式を判定するときに解除")]
    [InlineData("G/標準", Skip = "Excel日時書式判定 22: 日本語環境の標準書式を判定するときに解除")]
    [InlineData(";;;", Skip = "Excel日時書式判定 23: 値を表示しない書式を判定するときに解除")]
    [InlineData("0", Skip = "Excel日時書式判定 24: 整数書式を判定するときに解除")]
    [InlineData("0.00", Skip = "Excel日時書式判定 25: 小数書式を判定するときに解除")]
    [InlineData("0%", Skip = "Excel日時書式判定 26: 割合書式を判定するときに解除")]
    [InlineData("# ?/?", Skip = "Excel日時書式判定 27: 分数書式を判定するときに解除")]
    [InlineData("0.00E+00", Skip = "Excel日時書式判定 28: 正の指数記号を含む科学表記を判定するときに解除")]
    [InlineData("0.0E-00", Skip = "Excel日時書式判定 29: 負の指数記号を含む科学表記を判定するときに解除")]
    [InlineData("@", Skip = "Excel日時書式判定 30: 文字列用の書式を判定するときに解除")]
    [InlineData("A/P", Skip = "Excel日時書式判定 31: 午前午後の省略指定だけの書式を判定するときに解除")]
    [InlineData("B1", Skip = "Excel日時書式判定 32: 暦の指定だけの書式を判定するときに解除")]
    public void 通常の数値書式や日時の補助指定だけでは日時書式になりません(string formatCode)
    {
        ExcelDateClassification.IsDateOrTimeFormat(formatCode).Should().BeFalse();
    }

    [Theory]
    [InlineData("\\a", Skip = "Excel日時書式判定 33: エスケープされた曜日記号を判定するときに解除")]
    [InlineData("\\a\\a", Skip = "Excel日時書式判定 34: 続けてエスケープされた文字を判定するときに解除")]
    [InlineData("0\"days\" ", Skip = "Excel日時書式判定 35: 単位を引用した数値書式を判定するときに解除")]
    [InlineData("0\\d", Skip = "Excel日時書式判定 36: 日付記号をエスケープした数値書式を判定するときに解除")]
    [InlineData("0_y", Skip = "Excel日時書式判定 37: 日時記号を空白幅の指定に使った数値書式を判定するときに解除")]
    [InlineData("0*d", Skip = "Excel日時書式判定 38: 日時記号を埋め文字に使った数値書式を判定するときに解除")]
    [InlineData("[$USD-409]0.00", Skip = "Excel日時書式判定 39: 通貨と地域を指定した数値書式を判定するときに解除")]
    [InlineData("[DBNum1][$-411]0", Skip = "Excel日時書式判定 40: 漢数字で表示する数値書式を判定するときに解除")]
    [InlineData("[赤]0.00", Skip = "Excel日時書式判定 41: 色を指定した数値書式を判定するときに解除")]
    public void 引用やエスケープや装飾に含まれる文字は日時記号として扱いません(string formatCode)
    {
        ExcelDateClassification.IsDateOrTimeFormat(formatCode).Should().BeFalse();
    }

    [Theory]
    [InlineData("[青]yyyy", Skip = "Excel日時書式判定 42: 色を指定した年の書式を判定するときに解除")]
    [InlineData("[DBNum1][$-411]ggge\"年\"m\"月\"d\"日\"", Skip = "Excel日時書式判定 43: 漢数字と元号を指定した日付書式を判定するときに解除")]
    [InlineData("\"0\"yyyy", Skip = "Excel日時書式判定 44: 0を固定文字として含む年の書式を判定するときに解除")]
    public void 補助指定や表示用の文字と並んでいても日時記号があれば日時書式です(string formatCode)
    {
        ExcelDateClassification.IsDateOrTimeFormat(formatCode).Should().BeTrue();
    }

    [Theory]
    [InlineData("yyyy;0", Skip = "Excel日時書式判定 45: 正数用セクションの日付書式を判定するときに解除")]
    [InlineData("0;yyyy", Skip = "Excel日時書式判定 46: 正数は数値表示だが負数用セクションに日付記号がある書式を判定するときに解除")]
    [InlineData("0;0;yyyy", Skip = "Excel日時書式判定 47: ゼロ用セクションの日付書式を判定するときに解除")]
    [InlineData("[>46000]0;[<0]0;yyyy", Skip = "Excel日時書式判定 48: 条件外のセクションに日付記号がある書式を判定するときに解除")]
    [InlineData("[>=5]0;[<3]ss;0", Skip = "Excel日時書式判定 49: 別の値条件のセクションに時刻記号がある書式を判定するときに解除")]
    [InlineData("0\"literal;year\";0;yyyy", Skip = "Excel日時書式判定 50: 引用内の区切りを含む第3セクションの日付書式を判定するときに解除")]
    public void 数値用のセクションに日時記号があれば表示に使わない場合も日時書式です(string formatCode)
    {
        ExcelDateClassification.IsDateOrTimeFormat(formatCode).Should().BeTrue();
    }

    [Theory]
    [InlineData("0\"literal;year\";0", Skip = "Excel日時書式判定 51: 引用内のセミコロンと日時に見える文字を含む書式を判定するときに解除")]
    [InlineData("0;0;0;\"yyyy\"@", Skip = "Excel日時書式判定 52: 文字列用の第4セクションに日時の文字を表示する書式を判定するときに解除")]
    public void 区切りや文字列用セクションにある表示文字だけでは日時書式になりません(string formatCode)
    {
        ExcelDateClassification.IsDateOrTimeFormat(formatCode).Should().BeFalse();
    }

    [Theory]
    [InlineData(null, Skip = "Excel日時書式判定 53: 書式コードがない場合を判定するときに解除")]
    [InlineData("", Skip = "Excel日時書式判定 54: 書式コードが空の場合を判定するときに解除")]
    public void 書式コードがなければ日時書式になりません(string? formatCode)
    {
        ExcelDateClassification.IsDateOrTimeFormat(formatCode).Should().BeFalse();
    }

    [Fact(Skip = "Excel日時書式判定 55: Excelが拒否する日時と通常の数値記号の混在書式を判定するときに解除")]
    public void 同じセクションに日付記号と通常の数値プレースホルダーを混ぜると日時書式になりません()
    {
        ExcelDateClassification.IsDateOrTimeFormat("yyyy年mm月dd日(0)").Should().BeFalse();
    }

    [Theory]
    [InlineData(DateFormat, Skip = "Excel日時セル判定 01: 通常の日時書式が付いた数値を判定するときに解除")]
    [InlineData("0;yyyy", Skip = "Excel日時セル判定 02: 数値表示だが別のセクションに日付記号がある数値を判定するときに解除")]
    public void 範囲内の数値に日時書式があれば日付シリアル値です(string formatCode)
    {
        ExcelDateClassification.IsDateSerialValue(46356.4375, formatCode, date1904: false).Should().BeTrue();
    }

    [Theory]
    [InlineData("0.00", Skip = "Excel日時セル判定 03: 通常の数値書式が付いた数値を判定するときに解除")]
    [InlineData("[$-F800]0", Skip = "Excel日時セル判定 04: 画面上だけ日付として表示される数値を判定するときに解除")]
    [InlineData(null, Skip = "Excel日時セル判定 05: 書式コードがない数値を判定するときに解除")]
    [InlineData("", Skip = "Excel日時セル判定 06: 空の書式コードを持つ数値を判定するときに解除")]
    public void 数値が範囲内でも日時を表す書式コードがなければ日付シリアル値になりません(string? formatCode)
    {
        ExcelDateClassification.IsDateSerialValue(46356.4375, formatCode, date1904: false).Should().BeFalse();
    }

    [Theory]
    [InlineData("46356.4375", Skip = "Excel日時セル判定 07: 数値に見える文字列を判定するときに解除")]
    [InlineData("", Skip = "Excel日時セル判定 08: 空文字列を判定するときに解除")]
    public void 日時書式があっても数値に見える文字列は日付シリアル値になりません(string text)
    {
        ExcelDateClassification.IsDateSerialValue(text, DateFormat, date1904: false).Should().BeFalse();
    }

    [Theory]
    [InlineData(false, Skip = "Excel日時セル判定 09: 偽の真偽値を判定するときに解除")]
    [InlineData(true, Skip = "Excel日時セル判定 10: 真の真偽値を判定するときに解除")]
    public void 日時書式があっても真偽値は日付シリアル値になりません(bool value)
    {
        ExcelDateClassification.IsDateSerialValue(value, DateFormat, date1904: false).Should().BeFalse();
    }

    [Fact(Skip = "Excel日時セル判定 11: 空白セルを判定するときに解除")]
    public void 日時書式があっても空白セルは日付シリアル値になりません()
    {
        ExcelDateClassification.IsDateSerialValue(new BlankValue(), DateFormat, date1904: false).Should().BeFalse();
    }

    [Fact(Skip = "Excel日時セル判定 12: すでに日時型の値を判定するときに解除")]
    public void すでに日時型を持つ値は数値のシリアル値として扱いません()
    {
        ExcelDateClassification.IsDateSerialValue(new DateTime(2026, 11, 30, 10, 30, 0), DateFormat, date1904: false)
            .Should().BeFalse();
    }

    [Theory]
    [InlineData(double.NaN, Skip = "Excel日時セル判定 13: NaNを判定するときに解除")]
    [InlineData(double.PositiveInfinity, Skip = "Excel日時セル判定 14: 正の無限大を判定するときに解除")]
    [InlineData(double.NegativeInfinity, Skip = "Excel日時セル判定 15: 負の無限大を判定するときに解除")]
    public void 有限でない数は日付シリアル値になりません(double value)
    {
        ExcelDateClassification.IsDateSerialValue(value, DateFormat, date1904: false).Should().BeFalse();
    }

    [Theory]
    [InlineData(0d, Skip = "Excel日時セル判定 16: 1900日付システムの下限を判定するときに解除")]
    [InlineData(1e-8, Skip = "Excel日時セル判定 17: 1900日付システムの下限直後を判定するときに解除")]
    [InlineData(59d, Skip = "Excel日時セル判定 18: シリアル値60の前日を判定するときに解除")]
    [InlineData(60d, Skip = "Excel日時セル判定 19: Excel上の1900年2月29日を判定するときに解除")]
    [InlineData(61d, Skip = "Excel日時セル判定 20: シリアル値60の翌日を判定するときに解除")]
    [InlineData(2958465.99999999, Skip = "Excel日時セル判定 21: 1900日付システムの9999年12月31日の時刻を判定するときに解除")]
    public void Excelの1900日付システムの日付範囲内の数値は日付シリアル値です(double serial)
    {
        ExcelDateClassification.IsDateSerialValue(serial, DateFormat, date1904: false).Should().BeTrue();
    }

    [Theory]
    [InlineData(-1e-8, Skip = "Excel日時セル判定 22: 1900日付システムの下限を下回る数値を判定するときに解除")]
    [InlineData(2958465.9999999995, Skip = "Excel日時セル判定 23: 1900日付システムの上限に最も近い下側の値をExcelが日付型にしないことを判定するときに解除")]
    [InlineData(2958466d, Skip = "Excel日時セル判定 24: 1900日付システムの最終日の翌日の開始を判定するときに解除")]
    [InlineData(2958466.00000001, Skip = "Excel日時セル判定 25: 1900日付システムの上限直後を判定するときに解除")]
    public void Excelの1900日付システムの日付範囲外の数値は日付シリアル値になりません(double serial)
    {
        ExcelDateClassification.IsDateSerialValue(serial, DateFormat, date1904: false).Should().BeFalse();
    }

    [Theory]
    [InlineData(0d, Skip = "Excel日時セル判定 26: 1904日付システムの下限を判定するときに解除")]
    [InlineData(1e-8, Skip = "Excel日時セル判定 27: 1904日付システムの下限直後を判定するときに解除")]
    [InlineData(2957003.99999999, Skip = "Excel日時セル判定 28: 1904日付システムの9999年12月31日の時刻を判定するときに解除")]
    public void Excelの1904日付システムの日付範囲内の数値は日付シリアル値です(double serial)
    {
        ExcelDateClassification.IsDateSerialValue(serial, DateFormat, date1904: true).Should().BeTrue();
    }

    [Theory]
    [InlineData(-1e-8, Skip = "Excel日時セル判定 29: 1904日付システムの下限を下回る数値を判定するときに解除")]
    [InlineData(2957003.9999999995, Skip = "Excel日時セル判定 30: 1904日付システムの上限に最も近い下側の値をExcelが日付型にしないことを判定するときに解除")]
    [InlineData(2957004d, Skip = "Excel日時セル判定 31: 1904日付システムの最終日の翌日の開始を判定するときに解除")]
    [InlineData(2957004.00000001, Skip = "Excel日時セル判定 32: 1904日付システムの上限直後を判定するときに解除")]
    public void Excelの1904日付システムの日付範囲外の数値は日付シリアル値になりません(double serial)
    {
        ExcelDateClassification.IsDateSerialValue(serial, DateFormat, date1904: true).Should().BeFalse();
    }
}
