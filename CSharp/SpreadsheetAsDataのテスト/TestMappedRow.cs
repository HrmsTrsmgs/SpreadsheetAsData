using Marimo.SpreadsheetAsData;

namespace Marimo.SpreadsheetAsData.Test;

/// <summary>明示したExcel列名で整数・小数・文字列を読み書きする共通の行データです。</summary>
public sealed class TestMappedRow
{
    /// <summary>Excel上の「数値2」に対応付けるプロパティです。</summary>
    [SpreadsheetName("数値2")]
    public int IntegerValue { get; set; }

    /// <summary>Excel上の「数値」に対応付けるプロパティです。</summary>
    [SpreadsheetName("数値")]
    public double FloatingPointValue { get; set; }

    /// <summary>Excel上の「文字列」に対応付けるプロパティです。</summary>
    [SpreadsheetName("文字列")]
    public string TextValue { get; set; } = "";
}
