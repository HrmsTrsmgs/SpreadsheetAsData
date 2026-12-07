using Marimo.SpreadsheetAsData;

namespace Marimo.SpreadsheetAsData.CodeGeneration;

/// <summary>
/// Excelの値から、生成するC#プロパティの型名を決定します。
/// </summary>
static class PropertyTypeInference
{
    /// <summary>
    /// 既存の型付きTableマッピングで読み込めるプロパティ型名を、列の値から決定します。
    /// </summary>
    internal static string ColumnPropertyTypeName(TableColumn column)
    {
        TypedValue[] values =
        [
            .. from row in column.Table.Rows
               select row[column].TypedValue
        ];

        if (values.All(it => it is string or BlankValue))
        {
            return "string";
        }

        if (values.All(it => it is DateTime))
        {
            return "global::System.DateTime";
        }

        if (values.All(it => it is DateTime or BlankValue))
        {
            return "global::System.DateTime?";
        }

        var nonBlankValues =
            from value in values
            where value is not BlankValue
            select value;
        var typeName =
            nonBlankValues.All(CanConvertToInt32)
                ? "int"
            : nonBlankValues.All(it => it is double)
                ? "double"
            : nonBlankValues.All(it => it is bool)
                ? "bool"
            : "dynamic";

        return typeName != "dynamic" && values.Any(it => it is BlankValue)
            ? $"{typeName}?"
            : typeName;

        // セル値がintの範囲に収まる整数値かどうかを判定します。
        static bool CanConvertToInt32(TypedValue value) =>
            value is double number
            && TableValueConversion.CanConvertToInt32(number);
    }

    /// <summary>
    /// セルの現在値を表すC#プロパティ型名を返します。
    /// </summary>
    internal static string CellValueTypeName(TypedValue value) =>
        value switch
        {
            string => "string",
            double => "double",
            bool => "bool",
            _ => "dynamic"
        };
}
