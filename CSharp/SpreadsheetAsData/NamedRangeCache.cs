namespace Marimo.SpreadsheetAsData;

/// <summary>
/// 一つのスコープで解決できた定義名だけを記憶し、同じ名前には同じ範囲を返します。
/// </summary>
sealed class NamedRangeCache(Func<string, CellRange?> resolve)
{
    /// <summary>名前の解決に成功した範囲を保持し、再取得時にも同じインスタンスを返すためのキャッシュです。</summary>
    readonly Dictionary<string, CellRange> ranges = [];

    /// <summary>名前に対応する範囲を返します。見つからなかった結果はキャッシュしません。</summary>
    internal CellRange? Find(string name)
    {
        if (ranges.TryGetValue(name, out var cached))
        {
            return cached;
        }

        var range = resolve(name);
        if (range is not null)
        {
            ranges.Add(name, range);
        }
        return range;
    }
}
