namespace Marimo.SpreadsheetAsData;

/// <summary>
/// ワークシート上のセル範囲を表します。
/// </summary>
public class CellRange
{
    /// <summary>
    /// <see cref="ToString"/> で A1 形式の範囲を復元するための右下セル参照です。
    /// </summary>
    readonly CellName bottomRight;

    /// <summary>
    /// 名前付き範囲として取得された場合の名前です。
    /// </summary>
    readonly string? name;

    /// <summary>
    /// 範囲のセル解決に使用するワークシートです。
    /// </summary>
    readonly Worksheet sheet;

    /// <summary>
    /// <see cref="ToString"/> で A1 形式の範囲を復元するための左上セル参照です。
    /// </summary>
    readonly CellName topLeft;

    /// <summary>
    /// 指定したワークシート上の左上セルと右下セルでセル範囲を作成します。
    /// </summary>
    /// <param name="sheet">範囲が属するワークシート。</param>
    /// <param name="topLeft">範囲の左上セル参照。</param>
    /// <param name="bottomRight">範囲の右下セル参照。</param>
    /// <param name="name">名前付き範囲として取得された場合の名前。</param>
    internal CellRange(Worksheet sheet, CellName topLeft, CellName bottomRight, string? name = null)
    {
        this.sheet = sheet;
        this.topLeft = topLeft;
        this.bottomRight = bottomRight;
        this.name = name;
    }

    /// <summary>
    /// 名前付き範囲として取得された場合の名前を取得します。
    /// </summary>
    public string? Name => name;

    /// <summary>
    /// 範囲の左上セルを取得します。
    /// </summary>
    public Cell TopLeftCell => ResolveEndpoint(topLeft);

    /// <summary>
    /// 範囲が単一セルを表す場合に、そのセルを取得します。
    /// </summary>
    internal Cell SingleCell =>
        IsSingleCell
            ? TopLeftCell
            : throw new InvalidOperationException();

    /// <summary>
    /// 範囲の右下セルを取得します。
    /// </summary>
    public Cell BottomRightCell => ResolveEndpoint(bottomRight);

    /// <summary>左上と右下の座標が同じで、範囲が単一セルを表すかを返します。</summary>
    internal bool IsSingleCell => topLeft == bottomRight;

    /// <summary>有効な端点を、同じワークシートのセルへ解決します。</summary>
    /// <param name="reference">左上または右下のセル座標。</param>
    /// <returns>指定された端点のセル。</returns>
    /// <exception cref="FormatException">端点が既定座標の場合。</exception>
    Cell ResolveEndpoint(CellName reference) =>
        reference == default
            ? throw new FormatException()
            : sheet.Cells[reference];

    /// <summary>上下両端のセルを含む行数です。</summary>
    int RowCount => (int)(bottomRight.RowIndex - topLeft.RowIndex + 1);

    /// <summary>左右両端のセルを含む列数です。</summary>
    int ColumnCount => (int)(bottomRight.ColumnIndex - topLeft.ColumnIndex + 1);

    /// <summary>
    /// 範囲内のセル値を、左上から右下へ向かう行ごとの列挙として取得または設定します。
    /// </summary>
    /// <exception cref="ArgumentException">書き込む行数または各行の列数がセル範囲と一致しない場合。寸法は書き込み前に検証します。</exception>
    public IEnumerable<IEnumerable<dynamic?>> Values
    {
        get =>
            from rowIndex in Enumerable.Range((int)topLeft.RowIndex, RowCount)
            select
                from columnIndex in Enumerable.Range((int)topLeft.ColumnIndex, ColumnCount)
                select sheet.Cells[(uint)columnIndex, (uint)rowIndex].Value;
        set
        {
            var rows = value.Select(it => it.ToArray()).ToArray();
            if (rows.Length != RowCount || rows.Any(row => row.Length != ColumnCount))
            {
#pragma warning disable CA2208 // 寸法が合わない場合も従来の例外メッセージとParamNameを保ちます。
                throw new ArgumentException();
#pragma warning restore CA2208
            }

            foreach (var (cell, cellValue) in
                from row in rows.WithIndex((int)topLeft.RowIndex)
                from item in row.Value.WithIndex((int)topLeft.ColumnIndex)
                select (Cell: sheet.Cells[(uint)item.Index, (uint)row.Index], item.Value))
            {
                cell.TypedValue = Cell.NormalizeValue(cellValue);
            }
        }
    }

    /// <summary>
    /// 名前付き範囲では名前を返し、名前なし範囲では A1 形式のセル範囲を返します。
    /// </summary>
    /// <returns>名前または A1 形式のセル範囲。</returns>
    public override string ToString() => name ?? $"{topLeft}:{bottomRight}";
}
