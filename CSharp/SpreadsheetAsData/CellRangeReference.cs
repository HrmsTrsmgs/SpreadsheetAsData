using System.Diagnostics.CodeAnalysis;
using System.Text.RegularExpressions;

namespace Marimo.SpreadsheetAsData;
/// <summary>
/// A1形式のセル範囲参照を表します。
/// </summary>
readonly partial struct CellRangeReference
{
    /// <summary>
    /// シート名を取得します。
    /// </summary>
    public string? SheetName { get; }

    /// <summary>
    /// 左上セル参照を取得します。
    /// </summary>
    public CellName TopLeft { get; }

    /// <summary>
    /// 右下セル参照を取得します。
    /// </summary>
    public CellName BottomRight { get; }

    /// <summary>
    /// 左上セル参照と右下セル参照からセル範囲参照を作成します。
    /// </summary>
    /// <param name="sheetName">シート名。</param>
    /// <param name="topLeft">左上セル参照。</param>
    /// <param name="bottomRight">右下セル参照。</param>
    CellRangeReference(string? sheetName, CellName topLeft, CellName bottomRight)
    {
        SheetName = sheetName;
        TopLeft = topLeft;
        BottomRight = bottomRight;
    }

    /// <summary>
    /// A1形式の範囲参照をセル範囲参照へ変換します。
    /// </summary>
    /// <param name="reference">A1形式の範囲参照。</param>
    /// <returns>変換したセル範囲参照。</returns>
    public static CellRangeReference Parse(string reference) =>
        TryParse(reference, out var result)
            ? result
            : throw new FormatException();

    /// <summary>絶対参照のドル記号を許容し、セル参照の列と行の表記を照合します。</summary>
    [GeneratedRegex(
@"^\$?[A-Z]+\$?\d+$")]
    private static partial Regex CellReferencePattern();

    /// <summary>
    /// A1形式の範囲参照をセル範囲参照へ変換できる場合は変換します。
    /// </summary>
    /// <param name="reference">A1形式の範囲参照。</param>
    /// <param name="result">変換できた場合はセル範囲参照。変換できない場合は既定値。</param>
    /// <returns>変換できた場合はtrue。変換できない場合はfalse。</returns>
    public static bool TryParse(string reference, out CellRangeReference result)
    {
        result = default;

        if (!CellRangeReferenceText.TryCreate(reference, out var referenceText))
        {
            return false;
        }

        if (!TryParseCellReference(referenceText.StartCellReference, out var topLeft)
            || !TryParseCellReference(referenceText.EndCellReference, out var bottomRight))
        {
            return false;
        }

        result =
            new(
                referenceText.SheetName,
                topLeft,
                bottomRight);
        return true;
    }

    /// <summary>A1形式を確認して絶対参照の印を取り除き、行と列を解析します。</summary>
    static bool TryParseCellReference(string reference, out CellName result)
    {
        result = default;

        return CellReferencePattern().IsMatch(reference)
            && CellName.TryParse(reference.Replace("$", ""), out result);
    }

    /// <summary>
    /// 正規表現の一致結果を、範囲参照として扱いやすい文字列へ成形します。
    /// </summary>
    sealed partial class CellRangeReferenceText
    {
        /// <summary>シート名と両端のセル参照を取り出すための一致結果です。</summary>
        readonly Match match;

        /// <summary>一致結果を保持し、参照の各部分をグループ名で取り出せるようにします。</summary>
        CellRangeReferenceText(Match match)
        {
            this.match = match;
        }

        /// <summary>
        /// シート名を取得します。
        /// </summary>
        public string? SheetName =>
            match.Groups["quotedSheet"].Success
                ? GroupValue("quotedSheet").Replace("''", "'")
                : OptionalGroupValue("sheet");

        /// <summary>
        /// 始点セルの参照文字列を取得します。
        /// </summary>
        public string StartCellReference => GroupValue("startCell");

        /// <summary>
        /// 終点セルの参照文字列を取得します。
        /// </summary>
        public string EndCellReference => OptionalGroupValue("endCell") ?? StartCellReference;

        /// <summary>
        /// 参照文字列を正規表現で読み取り、範囲参照の文字列要素として取得します。
        /// </summary>
        /// <param name="reference">A1形式の範囲参照。</param>
        /// <param name="result">読み取れた場合は範囲参照の文字列要素。</param>
        /// <returns>正規表現で読み取れた場合はtrue。</returns>
        public static bool TryCreate(
            string reference,
            [NotNullWhen(true)] out CellRangeReferenceText? result)
        {
            var match = CellRangeReferencePattern().Match(reference);

            if (!match.Success)
            {
                result = null;
                return false;
            }

            result = new(match);
            return true;
        }

        /// <summary>参照文字列から指定した名前のグループの文字列を取り出します。</summary>
        string GroupValue(string groupName) => match.Groups[groupName].Value;

        /// <summary>省略可能な部分が一致しなかったときは空文字列ではなくnullを返します。</summary>
        string? OptionalGroupValue(string groupName)
        {
            var group = match.Groups[groupName];
            return group.Success
                ? group.Value
                : null;
        }

        /// <summary>引用されたシート名内のアポストロフィを考慮して、シート名と範囲の両端を分離します。</summary>
        [GeneratedRegex(
@"^(?:(?:'(?<quotedSheet>(?:[^']|'')*)'|(?<sheet>[^!']*))!)?(?<startCell>[^!:]*)(?::(?<endCell>[^!:]*))?$")]
        private static partial Regex CellRangeReferencePattern();
    }
}
