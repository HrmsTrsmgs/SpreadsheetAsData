namespace Marimo.SpreadsheetAsData;

/// <summary>
/// Excelが数値をStrict保存で日付型にする書式と値の条件を判定します。
/// </summary>
static class ExcelDateClassification
{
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

        // 引用符の外にあるセミコロンがセクションを区切ります。
        var sectionStart = 0;
        var insideQuotes = false;
        for (var index = 0; index <= formatCode.Length; index++)
        {
            if (index == formatCode.Length || (formatCode[index] == ';' && !insideQuotes))
            {
                if (IsDateOrTimeSection(formatCode.AsSpan(sectionStart, index - sectionStart)))
                {
                    return true;
                }

                sectionStart = index + 1;
            }
            else if (formatCode[index] == '"')
            {
                insideQuotes = !insideQuotes;
            }
        }

        return false;
    }

    static bool IsDateOrTimeSection(ReadOnlySpan<char> section)
    {
        var insideQuotes = false;
        var insideBracket = false;
        var hasZeroPlaceholder = false;
        var hasDateOrTimeSymbol = false;
        for (var index = 0; index < section.Length; index++)
        {
            if (section[index] == '"')
            {
                insideQuotes = !insideQuotes;
            }
            else if (!insideQuotes && section[index] == '[')
            {
                // 角括弧内では、経過時間の記号だけを日時書式の判定に使います。
                hasDateOrTimeSymbol |= StartsWithElapsedTimeSymbol(section[index..]);
                insideBracket = true;
            }
            else if (!insideQuotes && section[index] == ']')
            {
                insideBracket = false;
            }
            else if (!insideQuotes && !insideBracket)
            {
                // 通常の数値プレースホルダーと、秒の小数部を指定する 0 を区別します。
                hasZeroPlaceholder |= section[index] == '0' && !IsFractionalSecondZero(section, index);
                hasDateOrTimeSymbol |= StartsWithDateOrTimeSymbol(section[index..]);
            }
        }

        return hasDateOrTimeSymbol && !hasZeroPlaceholder;
    }

    static bool StartsWithElapsedTimeSymbol(ReadOnlySpan<char> remaining) =>
        remaining.StartsWith("[h]")
        || remaining.StartsWith("[m]")
        || remaining.StartsWith("[s]")
        || remaining.StartsWith("[ss]");

    static bool StartsWithDateOrTimeSymbol(ReadOnlySpan<char> remaining) =>
        remaining.StartsWith("yyyy")
        || remaining.StartsWith("g")
        || remaining.StartsWith("e")
        || remaining.StartsWith("h")
        || remaining.StartsWith("mm")
        || remaining.StartsWith("ss")
        || remaining.StartsWith("dd")
        || remaining.StartsWith("aaa")
        || remaining.StartsWith("bb");

    static bool IsFractionalSecondZero(ReadOnlySpan<char> section, int index)
    {
        var decimalPoint = index - 1;
        while (decimalPoint >= 0 && section[decimalPoint] == '0')
        {
            decimalPoint--;
        }

        if (decimalPoint < 0 || section[decimalPoint] != '.')
        {
            return false;
        }

        var beforeDecimalPoint = section[..decimalPoint];
        return beforeDecimalPoint.EndsWith("ss") || beforeDecimalPoint.EndsWith("[s]");
    }

    /// <summary>
    /// 型が分かったセル値と表示書式コードから、日付シリアル値かどうかを判定します。
    /// </summary>
    internal static bool IsDateSerialValue(TypedValue value, string? formatCode, bool date1904) =>
        throw new NotImplementedException();
}
