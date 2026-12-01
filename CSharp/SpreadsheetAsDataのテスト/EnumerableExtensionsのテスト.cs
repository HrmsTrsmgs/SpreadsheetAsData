using AwesomeAssertions;
using Xunit;

namespace Marimo.SpreadsheetAsData.Test;

/// <summary>元の要素の並びを保ったまま、指定した開始位置から添字を付けられることを検証します。</summary>
public class EnumerableExtensionsのテスト
{
    /// <summary>位置を付けた後も要素の順序を確認できる、互いに異なる三つの値です。</summary>
    static readonly string[] values = ["a", "b", "c"];

    /// <summary>WithIndexは各要素に0始まりの位置を付けます。</summary>
    [Fact]
    public void WithIndexは各要素に0始まりの位置を付けます()
    {
        values.WithIndex().Should().Equal(("a", 0), ("b", 1), ("c", 2));
    }

    /// <summary>WithIndexは指定した開始位置から各要素に位置を付けます。</summary>
    [Fact]
    public void WithIndexは指定した開始位置から各要素に位置を付けます()
    {
        values.WithIndex(1).Should().Equal(("a", 1), ("b", 2), ("c", 3));
    }
}
