namespace Marimo.SpreadsheetAsData;

/// <summary>
/// 一つのスコープで解決できた定義名だけを記憶し、同じ名前には同じ範囲を返します。
/// </summary>
sealed class NamedRangeCache(Func<string, CellRange?> resolve)
{
    /// <summary>名前の解決に成功した範囲を保持し、再取得時にも同じインスタンスを返すためのキャッシュです。</summary>
    readonly Dictionary<string, CellRange> ranges = [];

    /// <summary>名前に対応する範囲を返します。見つからなかった結果はキャッシュしません。</summary>
    /// <param name="name">このスコープの定義名。</param>
    /// <param name="resolveRange">参照を解析済みの場合に使う解決処理。未登録時だけ呼び出します。</param>
    internal CellRange? Find(string name, Func<CellRange?>? resolveRange = null)
    {
        if (ranges.TryGetValue(name, out var cached))
        {
            return cached;
        }

        var range = resolveRange is null ? resolve(name) : resolveRange();
        if (range is not null)
        {
            ranges.Add(name, range);
        }
        return range;
    }
}
