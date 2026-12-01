namespace Marimo.SpreadsheetAsData;

/// <summary>
/// Excelブックに定義された名前を表します。
/// 名前付きセルや名前付き範囲を対象とし、Excelテーブル名は含みません。
/// </summary>
public sealed class DefinedName
{
    readonly CellRange? range;
    readonly Func<double>? externalValue;
    readonly object? constantValue;

    /// <summary>
    /// 定義名を作成します。
    /// </summary>
    /// <param name="name">Excel上の定義名。</param>
    /// <param name="worksheet">定義名が属するワークシート。ブックスコープの場合は null。</param>
    /// <param name="range">定義名が表すセル範囲。外部ブック参照では null。</param>
    /// <param name="externalValue">外部ブック参照の場合に保存された値。</param>
    /// <param name="constantValue">定義名が表す定数。</param>
    internal DefinedName(
        string name,
        Worksheet? worksheet,
        CellRange? range,
        Func<double>? externalValue = null,
        object? constantValue = null)
    {
        Name = name;
        Worksheet = worksheet;
        this.range = range;
        this.externalValue = externalValue;
        this.constantValue = constantValue;
    }

    /// <summary>
    /// Excel上の定義名を取得します。
    /// </summary>
    public string Name { get; }

    /// <summary>
    /// 定義名が属するワークシートを取得します。
    /// ブックスコープの定義名では null を返します。
    /// </summary>
    public Worksheet? Worksheet { get; }

    /// <summary>
    /// 定義名が表すセル範囲を取得します。セル範囲を表さない定義名では取得できません。
    /// </summary>
    /// <exception cref="NotSupportedException">定義名がセル範囲を表さない場合。</exception>
    public CellRange Range => range ?? throw new NotSupportedException();

    /// <summary>
    /// 定義名が表す単一セルの値、数値・文字列・真偽値の定数を取得します。
    /// 外部ブックを参照する定義名では、ブックに保存された単一セルの数値キャッシュを返します。
    /// </summary>
    /// <exception cref="NotSupportedException">定義名が対応する値を持たない場合。</exception>
    /// <exception cref="InvalidOperationException">参照先セルに保存済み計算結果がない場合、または外部ブックを参照する定義名に単一セルの数値キャッシュがない場合。</exception>
    public object Value
    {
        get
        {
            if (range is not null)
            {
                var cell = range.SingleCell;
                if (cell.Xml.CellFormula is not null && cell.Xml.CellValue is null)
                {
                    throw new InvalidOperationException();
                }

                return cell.Value;
            }

            return externalValue is not null
                ? externalValue()
                : constantValue ?? throw new NotSupportedException();
        }
    }

    /// <summary>
    /// Excel 上の定義名を返します。
    /// </summary>
    /// <returns>Excel 上の定義名。</returns>
    public override string ToString() => Name;
}
