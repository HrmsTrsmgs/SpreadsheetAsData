using System.Globalization;
using System.Text.RegularExpressions;
using DocumentFormat.OpenXml.Spreadsheet;

namespace Marimo.SpreadsheetAsData;

/// <summary>
/// Excelが数値をStrict保存で日付型にする書式と値の条件を判定します。
/// </summary>
static partial class ExcelDateClassification
{
    /// <summary>
    /// 日付型に変換できるシリアル値の下限です。
    /// </summary>
    const double MinimumDateSerialValue = 0;

    /// <summary>
    /// 1900日付システムで表せる最終日の翌日の開始を表すシリアル値です。
    /// Excelは、この値の直前に表せる <see cref="double"/> も日付型に変換しません。
    /// </summary>
    const double DayAfterLastDateSerialValue1900 = 2958466d;

    /// <summary>
    /// 1904日付システムで表せる最終日の翌日の開始を表すシリアル値です。
    /// Excelは、この値の直前に表せる <see cref="double"/> も日付型に変換しません。
    /// </summary>
    const double DayAfterLastDateSerialValue1904 = 2957004d;

    /// <summary>
    /// 解決済みの表示書式コードが、日付・時刻・経過時間を表すかを判定します。
    /// </summary>
    internal static bool IsDateOrTimeFormat(string? formatCode)
    {
        if (formatCode is "B2m")
        {
            return true;
        }

        if (formatCode is null or "General")
        {
            return false;
        }

        var insideBracket = false;
        var hasZeroPlaceholder = false;
        var hasDateOrTimeSymbol = false;
        foreach (var token in FormatTokenPattern().EnumerateMatches(formatCode))
        {
            switch (formatCode.AsSpan(token.Index, token.Length))
            {
                case "" or ";":
                    if (hasDateOrTimeSymbol && !hasZeroPlaceholder)
                    {
                        return true;
                    }

                    insideBracket = false;
                    hasZeroPlaceholder = false;
                    hasDateOrTimeSymbol = false;
                    break;
                case ['"', ..]:
                    break;
                case ['\\', ..]:
                    break;
                case "[":
                    insideBracket = true;
                    break;
                case ['[', ..]:
                    // 経過時間の記号は閉じ角括弧までを含みます。
                    hasDateOrTimeSymbol = true;
                    insideBracket = false;
                    break;
                case "]":
                    insideBracket = false;
                    break;
                case "0":
                    hasZeroPlaceholder |= !insideBracket;
                    break;
                default:
                    hasDateOrTimeSymbol |= !insideBracket;
                    break;
            }
        }

        return false;
    }

    /// <summary>Excel書式コードから日時記号、数値記号、引用文字列とセクション区切りを検出します。</summary>
    [GeneratedRegex(
        """
        "[^"]*(?:"|\z)                     # 引用された表示文字。閉じない場合は書式の末尾まで
        | (?:s{2,}|\[s\])(?:\.0+)?         # 秒・経過秒と、その直後の小数秒
        | \[(?:[hm]|ss)\]                  # その他の経過時間の記号
        | \\.                              # エスケープされた表示文字
        | yyyy | [geh] | mm | dd | aaa | bb # その他の日付・時刻記号
        | 0 | \[ | \]                      # 数値プレースホルダーと角括弧
        | ; | \z                           # セクションの終端
        """,
        RegexOptions.IgnorePatternWhitespace)]
    private static partial Regex FormatTokenPattern();

    /// <summary>
    /// セルの値要素と型属性、および表示書式コードから、日付シリアル値かどうかを判定します。
    /// </summary>
    internal static bool IsDateSerialValue(
        string? valueString,
        CellValues? cellType,
        string? formatCode,
        bool date1904) =>
        double.TryParse(valueString, CultureInfo.InvariantCulture, out var value)
        && IsDateSerialValue(value, cellType, formatCode, date1904);

    /// <summary>
    /// 読み取り済みの数値が、セル型・表示書式・日付システムに従って日付シリアル値になるかを判定します。
    /// </summary>
    internal static bool IsDateSerialValue(
        double value,
        CellValues? cellType,
        string? formatCode,
        bool date1904) =>
        (cellType is null || cellType == CellValues.Number)
        && double.IsFinite(value)
        && value >= MinimumDateSerialValue
        && value < Math.BitDecrement(date1904 ? DayAfterLastDateSerialValue1904 : DayAfterLastDateSerialValue1900)
        && IsDateOrTimeFormat(formatCode);
}
