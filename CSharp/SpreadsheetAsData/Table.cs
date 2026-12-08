
using Packaging = DocumentFormat.OpenXml.Packaging;
using Spreadsheet = DocumentFormat.OpenXml.Spreadsheet;

namespace Marimo.SpreadsheetAsData;
/// <summary>
/// ブック内の Excel テーブルを表します。
/// </summary>
public class Table
{
    /// <summary>
    /// Excel テーブル定義を保持する Open XML パートです。
    /// </summary>
    internal Packaging.TableDefinitionPart TableDefinitionPart { get; }

    /// <summary>
    /// Open XML のテーブル要素を取得します。
    /// </summary>
    internal Spreadsheet.Table TableXml =>
        TableDefinitionPart.Table ?? throw new InvalidDataException();

    /// <summary>
    /// Excel テーブル全体のセル範囲参照です。
    /// </summary>
    readonly CellRangeReference rangeReference;

    /// <summary>現在のテーブル行一覧です。</summary>
    TableRow[] rows;

    /// <summary>行一覧を作ったときのセル構造の版番号です。</summary>
    int rowsVersion;

    /// <summary>一覧を更新しても、同じワークシート行は同じインスタンスで返します。</summary>
    readonly Dictionary<uint, TableRow> rowsByIndex = [];

    /// <summary>
    /// データ行が始まるワークシート上の 1 始まりの行番号です。
    /// </summary>
    uint FirstDataRowIndex =>
        rangeReference.TopLeft.RowIndex + 1;

    /// <summary>見出しを除くテーブル行のワークシート上の範囲です。終了位置は含みません。</summary>
    Range DataRowIndexRange =>
        (int)FirstDataRowIndex..((int)rangeReference.BottomRight.RowIndex + 1);

    /// <summary>テーブルに属する列のワークシート上の範囲です。終了位置は含みません。</summary>
    Range ColumnIndexRange =>
        (int)rangeReference.TopLeft.ColumnIndex..((int)rangeReference.BottomRight.ColumnIndex + 1);

    /// <summary>
    /// 指定した Open XML テーブル定義からテーブルを作成します。
    /// </summary>
    /// <param name="tableDefinitionPart">テーブル定義を保持する Open XML パート。</param>
    /// <param name="worksheet">Excel テーブルが属するワークシート。</param>
    internal Table(Packaging.TableDefinitionPart tableDefinitionPart, Worksheet worksheet)
    {
        TableDefinitionPart = tableDefinitionPart;
        Worksheet = worksheet;
        rangeReference =
            CellRangeReference.Parse(
                TableXml.Reference?.Value ?? throw new InvalidDataException());
        Columns = new(this);
        rows = ReadRows();
        rowsVersion = Worksheet.Book.CellStructureVersion;
    }

    /// <summary>データ領域のセルから、列挙するワークシート行番号を求めます。</summary>
    IEnumerable<uint> DataRowIndexes =>
        (
            from cell in Worksheet.WorksheetXml.Descendants<Spreadsheet.Cell>()
            let cellName = CellName.Parse(cell.CellReference?.Value ?? throw new NotSupportedException())
            where IsDataCell(cellName)
            orderby cellName.RowIndex
            select cellName.RowIndex
        ).Distinct();

    /// <summary>セルが見出しを除いたテーブルの行範囲と列範囲の両方に入るかを判定します。</summary>
    bool IsDataCell(CellName cellName) =>
        DataRowIndexRange.Contains(cellName.RowIndex)
            && ColumnIndexRange.Contains(cellName.ColumnIndex);

    /// <summary>
    /// Excel テーブル名を取得します。
    /// </summary>
    public string Name =>
        TableXml.Name?.Value
            ?? TableXml.DisplayName?.Value
            ?? throw new InvalidDataException();

    /// <summary>
    /// この Excel テーブルが属するワークシートを取得します。
    /// </summary>
    public Worksheet Worksheet { get; }

    /// <summary>
    /// ヘッダー行を含む Excel テーブル全体のセル範囲を取得します。
    /// </summary>
    public CellRange Range =>
        Worksheet.Range[rangeReference.TopLeft, rangeReference.BottomRight];

    /// <summary>
    /// Excel テーブルの列定義を取得します。同じ列定義は同じ <see cref="TableColumn"/> インスタンスとして返します。
    /// </summary>
    public TableColumnCollection Columns { get; }

    /// <summary>
    /// Excel テーブルのデータ行をワークシート上の順序で取得します。
    /// </summary>
    /// <remarks>テーブルの既存範囲内にデータを書き込んだ行は、次に取得する一覧に含まれます。</remarks>
    public IEnumerable<TableRow> Rows
    {
        get
        {
            var currentVersion = Worksheet.Book.CellStructureVersion;
            if (rowsVersion != currentVersion)
            {
                rows = ReadRows();
                rowsVersion = currentVersion;
            }

            return rows;
        }
    }

    /// <summary>ワークシート上に現在存在するデータ行を順に取得します。</summary>
    TableRow[] ReadRows()
    {
        var current =
            (
                from row in DataRowIndexes.WithIndex()
                select rowsByIndex.GetValue(row.Value, () => new(this, row.Index, row.Value))
            ).ToArray();

        foreach (var (row, index) in current.WithIndex())
        {
            row.UpdateOrdinal(index);
        }

        return current;
    }

    /// <summary>
    /// Excel テーブルの各データ行を <typeparamref name="T"/> へ対応付けて列挙します。
    /// </summary>
    /// <typeparam name="T">各データ行を対応付ける型。</typeparam>
    /// <returns>型付き行の列挙。</returns>
    public IEnumerable<T> Enumerate<T>() =>
        new Table<T>(this, allowMissingColumns: false);

    /// <summary>置換時に存在しない列を許容する型付きテーブルを作成します。</summary>
    internal Table<T> EnumerateForReplacement<T>() =>
        new(this, allowMissingColumns: true);

    /// <summary>
    /// テーブル行と列定義の交点にあるワークシートセルを取得します。
    /// </summary>
    /// <param name="row">取得するセルが属するテーブル行。</param>
    /// <param name="column">取得するセルが属するテーブル列。</param>
    /// <returns>行と列の交点にあるセル。</returns>
    internal Cell ResolveCell(TableRow row, TableColumn column) =>
        column.Table == this
            ? Worksheet.Cells[
                new CellName(
                    rangeReference.TopLeft.ColumnIndex + (uint)column.Ordinal,
                    row.WorksheetRowIndex)]
            : throw new ArgumentException(null, nameof(column));

    /// <summary>
    /// Excel テーブル名を返します。
    /// </summary>
    /// <returns>Excel テーブル名。</returns>
    public override string ToString() => Name;
}
