
using Spreadsheet = DocumentFormat.OpenXml.Spreadsheet;

namespace Marimo.SpreadsheetAsData;
/// <summary>
/// Excel テーブル内の列定義を表します。
/// </summary>
public class TableColumn
{
    /// <summary>
    /// Open XML の列定義です。
    /// </summary>
    readonly Spreadsheet.TableColumn xml;

    /// <summary>
    /// 指定した Open XML 列定義からテーブル列を作成します。
    /// </summary>
    /// <param name="table">列が属する Excel テーブル。</param>
    /// <param name="xml">列名などを保持する Open XML 列定義。</param>
    /// <param name="ordinal">Excel テーブル内での 0 始まりの列位置。</param>
    internal TableColumn(Table table, Spreadsheet.TableColumn xml, int ordinal)
    {
        Table = table;
        this.xml = xml;
        Ordinal = ordinal;
    }

    /// <summary>
    /// Excel テーブル内の列名を取得します。
    /// </summary>
    public string Name =>
        xml.Name?.Value ?? throw new InvalidDataException();

    /// <summary>
    /// Excel テーブル内での 0 始まりの列位置を取得します。
    /// </summary>
    public int Ordinal { get; }

    /// <summary>
    /// この列が属する Excel テーブルを取得します。
    /// </summary>
    public Table Table { get; }

    /// <summary>
    /// Excel テーブル内の列名を返します。
    /// </summary>
    /// <returns>Excel テーブル内の列名。</returns>
    public override string ToString() => Name;
}
