namespace Marimo.SpreadsheetAsData;

/// <summary>
/// Excelブックに定義された名前を表します。
/// セルや範囲の参照のほか、定数や外部参照を含みます。Excelテーブル名とは別に扱います。
/// </summary>
public sealed class DefinedName
{
    /// <summary>ブック内のセルまたは範囲を参照する定義名の解決先です。</summary>
    readonly CellRange? range;
    /// <summary>外部ブックを参照する定義名の値を、要求された時点で解決する処理です。</summary>
    readonly Func<object>? externalValue;
    /// <summary>セルを参照しない定義名が直接保持する定数です。</summary>
    readonly object? constantValue;

    /// <summary>
    /// 定義名を作成します。
    /// </summary>
    /// <param name="name">Excel上の定義名。</param>
    /// <param name="worksheet">定義名が属するワークシート。ブックスコープの場合は null。</param>
    /// <param name="range">定義名が表すセル範囲。外部ブック参照では null。</param>
    /// <param name="externalValue">外部参照の保存済みキャッシュ値を取得する処理。</param>
    /// <param name="constantValue">定義名が表す定数。</param>
    internal DefinedName(
        string name,
        Worksheet? worksheet,
        CellRange? range,
        Func<object>? externalValue = null,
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

    /// <summary>参照内容を判定します。セルの値や保存済みキャッシュは取得しません。</summary>
    internal DefinedNameKind Kind =>
        range is not null
            ? DefinedNameKind.LocalRange
        : externalValue is not null
            ? DefinedNameKind.ExternalReference
        : constantValue is not null
            ? DefinedNameKind.Constant
        : DefinedNameKind.Expression;

    /// <summary>
    /// 定義名が表すセル範囲を取得します。セル範囲を表さない定義名では取得できません。
    /// </summary>
    /// <exception cref="NotSupportedException">定義名がセル範囲を表さない場合。</exception>
    public CellRange Range => range ?? throw new NotSupportedException();

    /// <summary>
    /// 定義名が表す単一セルの値、数値・文字列・真偽値の定数を取得します。
    /// 外部ブックを参照する定義名では、ブックに保存された単一セルの数値、文字列または真偽値のキャッシュを返します。
    /// </summary>
    /// <exception cref="InvalidOperationException">参照先が複数セルの場合、対応する定数や計算結果がない場合、または外部参照のキャッシュから値を取得できない場合。</exception>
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
                : constantValue ?? throw new InvalidOperationException();
        }
    }

    /// <summary>
    /// Excel 上の定義名を返します。
    /// </summary>
    /// <returns>Excel 上の定義名。</returns>
    public override string ToString() => Name;
}

/// <summary>定義名の解決先の種類を表します。</summary>
enum DefinedNameKind
{
    /// <summary>現在のブック内のセルまたは範囲を参照します。</summary>
    LocalRange,
    /// <summary>別ブック内の範囲を参照します。</summary>
    ExternalReference,
    /// <summary>数値、文字列、真偽値の定数を保持します。</summary>
    Constant,
    /// <summary>定義名自体が式であり、取得できる値がありません。</summary>
    Expression
}
