using System.Globalization;

namespace Marimo.SpreadsheetAsData;

/// <summary>定義名が参照する、ブック内の外部リンクと参照先のシート、セルを表します。</summary>
/// <param name="WorkbookIndex">ブックに記録された外部リンクの0始まりの位置。</param>
/// <param name="SheetName">引用符を展開した参照先のシート名。</param>
/// <param name="CellReference">保存済みキャッシュの検索に使うセル参照。</param>
readonly record struct ExternalCellReference(int WorkbookIndex, string SheetName, string CellReference)
{
    /// <summary>定義名の式の先頭から外部参照と判定します。参照の解析は値を取得するときに行います。</summary>
    internal static bool IsExternal(string formula) =>
        formula.StartsWith('[') || formula.StartsWith("'[", StringComparison.Ordinal);

    /// <summary>外部リンクの番号と参照先を A1 形式の式から読み取ります。</summary>
    internal static ExternalCellReference Parse(string formula)
    {
        var range = CellRangeReference.Parse(formula);
        // 外部参照はブック番号を含むシート名から始まり、Parse成功時はシート名が存在します。
        var qualifiedSheetName = range.SheetName!;
        var closingBracket = qualifiedSheetName.IndexOf(']');
        var workbookIndex =
            int.Parse(
                qualifiedSheetName.AsSpan(1, closingBracket - 1),
                CultureInfo.InvariantCulture) - 1;

        // キャッシュのセル参照と照合するため、元の表記から絶対参照記号だけを取り除きます。
        return new(
            workbookIndex,
            qualifiedSheetName[(closingBracket + 1)..],
            formula[(formula.LastIndexOf('!') + 1)..].Replace("$", ""));
    }
}
