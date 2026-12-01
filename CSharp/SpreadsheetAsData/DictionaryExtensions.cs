namespace Marimo.SpreadsheetAsData;

/// <summary>
/// 値を再利用する辞書を補助します。
/// </summary>
static class DictionaryExtensions
{
    /// <summary>解決済みの値を辞書から取り出し、未登録のキーに対してだけ値を生成します。</summary>
    extension<TKey, TValue>(IDictionary<TKey, TValue> self)
        where TKey : notnull
    {
        /// <summary>
        /// 指定したキーに対応する値を返します。
        /// </summary>
        /// <param name="key">値を取得するキー。</param>
        /// <param name="valueFactory">値がまだ保存されていない場合に使用する作成処理。</param>
        /// <returns>指定したキーに対応する値。</returns>
        internal TValue GetValue(TKey key, Func<TValue> valueFactory)
        {
            if (!self.TryGetValue(key, out var value))
            {
                value = valueFactory();
                self[key] = value;
            }

            return value;
        }
    }
}
