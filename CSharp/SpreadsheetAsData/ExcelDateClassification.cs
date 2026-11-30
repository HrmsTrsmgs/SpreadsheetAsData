namespace Marimo.SpreadsheetAsData;

/// <summary>
/// Excelが数値をStrict保存で日付型にする書式と値の条件を判定します。
/// </summary>
static class ExcelDateClassification
{
    /// <summary>
    /// 解決済みの表示書式コードが、日付・時刻・経過時間を表すかを判定します。
    /// </summary>
    internal static bool IsDateOrTimeFormat(string? formatCode) =>
        throw new NotImplementedException();

    /// <summary>
    /// 型が分かったセル値と表示書式コードから、日付シリアル値かどうかを判定します。
    /// </summary>
    internal static bool IsDateSerialValue(TypedValue value, string? formatCode, bool date1904) =>
        throw new NotImplementedException();
}
