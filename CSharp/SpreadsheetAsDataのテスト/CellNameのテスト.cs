using AwesomeAssertions;
using Marimo.SpreadsheetAsData;
using Xunit;

namespace Marimo.SpreadsheetAsData.Test;

/// <summary>A1形式のセル参照と1始まりの座標の相互変換、Excelの範囲制限、座標の等価性を検証します。</summary>
public class CellNameのテスト
{
    /// <summary>有効なA1参照を、Excelの列・行の上限を含めて解析します。</summary>
    /// <param name="reference">解析するA1参照。</param>
    /// <param name="column">期待する1始まりの列番号。</param>
    /// <param name="row">期待する1始まりの行番号。</param>
    [Theory]
    [InlineData("A1", 1U, 1U)]
    [InlineData("C3", 3U, 3U)]
    [InlineData("Z1", 26U, 1U)]
    [InlineData("AA1", 27U, 1U)]
    [InlineData("ZZ1", 702U, 1U)]
    [InlineData("AAA1", 703U, 1U)]
    [InlineData("XFD1", 16384U, 1U)]
    [InlineData("A1048576", 1U, 1048576U)]
    public void TryParseは有効なセル参照から列と行を取得します(string reference, uint column, uint row)
    {
        CellName.TryParse(reference, out var tested).Should().BeTrue();

        tested.ColumnIndex.Should().Be(column);
        tested.RowIndex.Should().Be(row);
    }

    /// <summary>記法や範囲制限に合わないセル参照を拒否します。</summary>
    /// <param name="reference">拒否する文字列。</param>
    [Theory]
    [InlineData("cell_name")]
    [InlineData("a1")]
    [InlineData("A1\n")]
    [InlineData("A0")]
    [InlineData("A1048577")]
    [InlineData("A4294967296")]
    [InlineData("XFE1")]
    [InlineData("ZZZ1")]
    [InlineData("AAAA1")]
    public void TryParseは無効なセル参照を拒否します(string reference)
    {
        CellName.TryParse(reference, out _).Should().BeFalse();
    }

    /// <summary>ParseメソッドでCellNameが生成できます。</summary>
    [Fact]
    public void ParseメソッドでCellNameが生成できます()
    {
        FluentActions.Invoking(
            () => CellName.Parse("A1")
        ).Should().NotThrow();
    }

    /// <summary>列番号と行番号を指定してCellNameが生成できます。</summary>
    [Fact]
    public void 列番号と行番号を指定してCellNameが生成できます()
    {
        FluentActions.Invoking(
            () => new CellName(1, 1)
        ).Should().NotThrow();
    }

    /// <summary>同じセル位置は同一として扱われます。</summary>
    [Fact]
    public void 同じセル位置は同一として扱われます()
    {
        CellName.Parse("A1").Should().Be(CellName.Parse("A1"));
    }

    /// <summary>行が違うと同一ではないとして扱われます。</summary>
    [Fact]
    public void 行が違うと同一ではないとして扱われます()
    {
        CellName.Parse("A2").Should().NotBe(CellName.Parse("A1"));
    }

    /// <summary>列が違うと同一ではないとして扱われます。</summary>
    [Fact]
    public void 列が違うと同一ではないとして扱われます()
    {
        CellName.Parse("B1").Should().NotBe(CellName.Parse("A1"));
    }

    /// <summary>同じセル位置は等値演算子で同一として扱われます。</summary>
    [Fact]
    public void 同じセル位置は等値演算子で同一として扱われます()
    {
        var tested = CellName.Parse("A1") == CellName.Parse("A1");

        tested.Should().BeTrue();
    }

    /// <summary>違うセル位置は等値演算子で同一ではないとして扱われます。</summary>
    [Fact]
    public void 違うセル位置は等値演算子で同一ではないとして扱われます()
    {
        var tested = CellName.Parse("A2") == CellName.Parse("A1");

        tested.Should().BeFalse();
    }

    /// <summary>違うセル位置は非等値演算子で同一ではないとして扱われます。</summary>
    [Fact]
    public void 違うセル位置は非等値演算子で同一ではないとして扱われます()
    {
        var tested = CellName.Parse("A2") != CellName.Parse("A1");

        tested.Should().BeTrue();
    }

    /// <summary>指定したセルの位置を一意としてハッシュのキーとして使えます。</summary>
    [Fact]
    public void 指定したセルの位置を一意としてハッシュのキーとして使えます()
    {
        var set = ArrangeFor指定したセルの位置を一意としてハッシュのキーとして使えます();

        set.Should().ContainSingle();
        set.Add(CellName.Parse("A1"));
        set.Should().ContainSingle();
        set.Add(CellName.Parse("B1"));
        set.Should().HaveCount(2);
        set.Add(CellName.Parse("A2"));
        set.Should().HaveCount(3);
    }

    /// <summary>記録済みのセルと同じ座標や別の座標を追加できるよう、A1を集合に登録します。</summary>
    static HashSet<CellName> ArrangeFor指定したセルの位置を一意としてハッシュのキーとして使えます() =>
        [CellName.Parse("A1")];

    /// <summary>Parseメソッドに無効なセル名を指定するとFormatExceptionを投げます。</summary>
    [Fact]
    public void Parseメソッドに無効なセル名を指定するとFormatExceptionを投げます()
    {
        FluentActions.Invoking(
            () => CellName.Parse("A")
        ).Should().Throw<FormatException>();
        FluentActions.Invoking(
            () => CellName.Parse("1")
        ).Should().Throw<FormatException>();
        FluentActions.Invoking(
            () => CellName.Parse("A1A1")
        ).Should().Throw<FormatException>();
    }

    /// <summary>Parseは行番号が0のセル参照を変換しません。</summary>
    [Fact]
    public void Parseは行番号が0のセル参照を変換しません()
    {
        var action = () => CellName.Parse("A0");

        action.Should().Throw<FormatException>();
    }

    /// <summary>Parseメソッドに大きすぎる列名を指定した場合はFormatExceptionを投げます。</summary>
    [Fact]
    public void Parseメソッドに大きすぎる列名を指定した場合はFormatExceptionを投げます()
    {
        FluentActions.Invoking(
            () => CellName.Parse("XFE1")
        ).Should().Throw<FormatException>();
        FluentActions.Invoking(
            () => CellName.Parse("AAAA1")
        ).Should().Throw<FormatException>();
    }

    /// <summary>コンストラクタに大きすぎる列番号を指定した場合はFormatExceptionを投げます。</summary>
    [Fact]
    public void コンストラクタに大きすぎる列番号を指定した場合はFormatExceptionを投げます()
    {
        FluentActions.Invoking(
            () => new CellName(16385, 1)
        ).Should().Throw<FormatException>();
    }

    /// <summary>コンストラクターは列番号が0の場合に<see cref="FormatException"/> が報告されることを確認します。</summary>
    [Fact]
    public void コンストラクターは列番号が0の場合に失敗します()
    {
        var action = () => new CellName(0, 1);

        action.Should().Throw<FormatException>();
    }

    /// <summary>Parseメソッドに大きすぎる行番号を指定した場合はFormatExceptionを投げます。</summary>
    [Fact]
    public void Parseメソッドに大きすぎる行番号を指定した場合はFormatExceptionを投げます()
    {
        FluentActions.Invoking(
            () => CellName.Parse("A1048577")
        ).Should().Throw<FormatException>();
    }

    /// <summary>Parseはuintに収まらない行番号の場合にFormatExceptionを投げます。</summary>
    [Fact]
    public void Parseはuintに収まらない行番号の場合にFormatExceptionを投げます()
    {
        var action = () => CellName.Parse("A4294967296");

        action.Should().Throw<FormatException>();
    }

    /// <summary>コンストラクタに大きすぎる行番号を指定した場合はFormatExceptionを投げます。</summary>
    [Fact]
    public void コンストラクタに大きすぎる行番号を指定した場合はFormatExceptionを投げます()
    {
        FluentActions.Invoking(
            () => new CellName(1, 1048577)
        ).Should().Throw<FormatException>();
    }

    /// <summary>コンストラクターは行番号が0の場合に<see cref="FormatException"/> が報告されることを確認します。</summary>
    [Fact]
    public void コンストラクターは行番号が0の場合に失敗します()
    {
        var action = () => new CellName(1, 0);

        action.Should().Throw<FormatException>();
    }

    /// <summary>ColumnNameプロパティで列名を取得できます。</summary>
    [Fact]
    public void ColumnNameプロパティで列名を取得できます()
    {
        CellName.Parse("A1").ColumnName.Should().Be("A");
        CellName.Parse("B1").ColumnName.Should().Be("B");
    }

    /// <summary>行列番号で生成した場合にColumnNameプロパティで列名を取得できます。</summary>
    [Fact]
    public void 行列番号で生成した場合にColumnNameプロパティで列名を取得できます()
    {
        new CellName(1, 1).ColumnName.Should().Be("A");
        new CellName(2, 1).ColumnName.Should().Be("B");
    }

    /// <summary>ColumnIndexプロパティで一文字の列番号を取得できます。</summary>
    [Fact]
    public void ColumnIndexプロパティで一文字の列番号を取得できます()
    {
        CellName.Parse("A1").ColumnIndex.Should().Be(1U);
        CellName.Parse("Z1").ColumnIndex.Should().Be(26U);
    }

    /// <summary>ColumnIndexプロパティで二文字の列名から列番号を取得できます。</summary>
    [Fact]
    public void ColumnIndexプロパティで二文字の列名から列番号を取得できます()
    {
        CellName.Parse("AA1").ColumnIndex.Should().Be(27U);
        CellName.Parse("ZZ1").ColumnIndex.Should().Be(702U);
    }

    /// <summary>ColumnIndexプロパティで三文字の列名から列番号を取得できます。</summary>
    [Fact]
    public void ColumnIndexプロパティで三文字の列名から列番号を取得できます()
    {
        CellName.Parse("AAA1").ColumnIndex.Should().Be(703U);
        CellName.Parse("XFD1").ColumnIndex.Should().Be(16384U);
    }

    /// <summary>コンストラクタで生成した場合にColumnIndexプロパティで最大列番号を取得できます。</summary>
    [Fact]
    public void コンストラクタで生成した場合にColumnIndexプロパティで最大列番号を取得できます()
    {
        new CellName(16384, 1).ColumnIndex.Should().Be(16384U);
    }

    /// <summary>RowIndexプロパティで行番号を取得できます。</summary>
    [Fact]
    public void RowIndexプロパティで行番号を取得できます()
    {
        CellName.Parse("A1").RowIndex.Should().Be(1U);
        CellName.Parse("A2").RowIndex.Should().Be(2U);
    }

    /// <summary>行列番号で生成した場合にRowIndexプロパティで行番号を取得できます。</summary>
    [Fact]
    public void 行列番号で生成した場合にRowIndexプロパティで行番号を取得できます()
    {
        new CellName(1, 1).RowIndex.Should().Be(1U);
        new CellName(1, 2).RowIndex.Should().Be(2U);
    }

    /// <summary>Parseメソッドで生成した場合にRowIndexプロパティで大きな行番号を取得できます。</summary>
    [Fact]
    public void Parseメソッドで生成した場合にRowIndexプロパティで大きな行番号を取得できます()
    {
        CellName.Parse("A1048576").RowIndex.Should().Be(1048576U);
    }

    /// <summary>コンストラクタで生成した場合にRowIndexプロパティで大きな行番号を取得できます。</summary>
    [Fact]
    public void コンストラクタで生成した場合にRowIndexプロパティで大きな行番号を取得できます()
    {
        new CellName(1, 1048576).RowIndex.Should().Be(1048576U);
    }

    /// <summary>ToStringメソッドはA1形式で文字列を返します。</summary>
    [Fact]
    public void ToStringメソッドはA1形式で文字列を返します()
    {
        CellName.Parse("A1").ToString().Should().Be("A1");
        CellName.Parse("B2").ToString().Should().Be("B2");
        CellName.Parse("AA1").ToString().Should().Be("AA1");
        CellName.Parse("AAA1").ToString().Should().Be("AAA1");
        CellName.Parse("XFD1048576").ToString().Should().Be("XFD1048576");
    }
}
