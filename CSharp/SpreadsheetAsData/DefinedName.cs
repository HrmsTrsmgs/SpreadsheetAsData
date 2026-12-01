namespace Marimo.SpreadsheetAsData;

/// <summary>
/// Excelブックに定義された名前を表します。
/// 名前付きセルや名前付き範囲を対象とし、Excelテーブル名は含みません。
/// </summary>
public sealed class DefinedName
{
    readonly CellRange? range;
    readonly Func<double>? externalValue;

    /// <summary>
    /// 定義名を作成します。
    /// </summary>
    /// <param name="name">Excel上の定義名。</param>
    /// <param name="worksheet">定義名が属するワークシート。ブックスコープの場合は null。</param>
    /// <param name="range">定義名が表すセル範囲。外部ブック参照では null。</param>
    /// <param name="externalValue">外部ブック参照の場合に保存された値。</param>
    internal DefinedName(string name, Worksheet? worksheet, CellRange? range, Func<double>? externalValue = null)
    {
        Name = name;
        Worksheet = worksheet;
        this.range = range;
        this.externalValue = externalValue;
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
    /// 定義名が表すセル範囲を取得します。外部ブック参照では取得できません。
    /// </summary>
    /// <exception cref="NotSupportedException">外部ブックを参照する定義名の場合。</exception>
    public CellRange Range => range ?? throw new NotSupportedException();

    /// <summary>
    /// 定義名が表す単一セルの値を取得します。
    /// 外部ブックを参照する定義名では、ブックに保存された単一セルの数値キャッシュを返します。
    /// </summary>
    /// <exception cref="InvalidOperationException">外部ブックを参照する定義名に単一セルの数値キャッシュがない場合。</exception>
    public object Value => range is not null
        ? range.SingleCell.Value
        : externalValue?.Invoke() ?? throw new NotSupportedException();

    /// <summary>
    /// Excel 上の定義名を返します。
    /// </summary>
    /// <returns>Excel 上の定義名。</returns>
    public override string ToString() => Name;
}
