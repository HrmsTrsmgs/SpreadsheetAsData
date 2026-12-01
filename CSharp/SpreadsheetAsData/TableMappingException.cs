namespace Marimo.SpreadsheetAsData;

/// <summary>
/// Excel テーブル行を利用者定義型へ対応付ける処理に失敗したことを表します。
/// </summary>
public sealed class TableMappingException : Exception
{
    /// <summary>
    /// 空のマッピング例外を作成します。
    /// </summary>
    public TableMappingException()
    {
    }

    /// <summary>対応付けに失敗したテーブルと行データ型を記録します。</summary>
    internal TableMappingException(
        Table table,
        Type mappingType)
    {
        TableName = table.Name;
        MappingType = mappingType;
    }

    /// <summary>対応付けに失敗したテーブル、行型、列名を記録します。</summary>
    internal TableMappingException(
        Table table,
        Type mappingType,
        string columnName)
        : this(table, mappingType)
    {
        ColumnName = columnName;
    }

    /// <summary>対応付けに失敗した列とプロパティを記録します。</summary>
    internal TableMappingException(
        Table table,
        Type mappingType,
        string columnName,
        System.Reflection.PropertyInfo property)
        : this(table, mappingType, columnName)
    {
        PropertyName = property.Name;
        PropertyType = property.PropertyType;
    }

    /// <summary>変換に失敗した行と元のセル値を列・プロパティの情報に加えます。</summary>
    internal TableMappingException(
        Table table,
        Type mappingType,
        string columnName,
        System.Reflection.PropertyInfo property,
        TableRow row,
        object sourceValue)
        : this(table, mappingType, columnName, property)
    {
        WorksheetRowIndex = row.WorksheetRowIndex;
        SourceValue = sourceValue;
    }

    /// <summary>
    /// マッピングに失敗した Excel テーブル名を取得または設定します。
    /// </summary>
    public string? TableName { get; init; }

    /// <summary>
    /// マッピング先の型を取得または設定します。
    /// </summary>
    public Type? MappingType { get; init; }

    /// <summary>
    /// マッピングに失敗した Excel テーブル列名を取得または設定します。
    /// </summary>
    public string? ColumnName { get; init; }

    /// <summary>
    /// マッピングに失敗したプロパティ名を取得または設定します。
    /// </summary>
    public string? PropertyName { get; init; }

    /// <summary>
    /// マッピングに失敗したプロパティの型を取得または設定します。
    /// </summary>
    public Type? PropertyType { get; init; }

    /// <summary>
    /// 値変換に失敗したワークシート上の 1 始まりの行番号を取得または設定します。
    /// </summary>
    public uint? WorksheetRowIndex { get; init; }

    /// <summary>
    /// 読み込み時のセル値、または書き込み時にセル値へ変換できなかったプロパティ値を示します。
    /// </summary>
    public object? SourceValue { get; init; }
}
