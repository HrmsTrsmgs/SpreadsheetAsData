using AwesomeAssertions;
using Marimo.SpreadsheetAsData;
using Xunit;

namespace Marimo.SpreadsheetAsData.Test;

/// <summary>A1形式のセル参照と1始まりの座標の相互変換、Excelの範囲制限、座標の等価性を検証します。</summary>
public class CellNameのテスト
{
    /// <summary>TryParseはA1形式のセル参照を解析します。</summary>
    [Fact]
    public void TryParseはA1形式のセル参照を解析します()
    {
        CellName.TryParse("C3", out var tested).Should().BeTrue();

        tested.Should().Be(new CellName(3, 3));
    }

    /// <summary>TryParseはA1形式でない文字列の場合にfalseを返します。</summary>
    [Fact]
    public void TryParseはA1形式でない文字列の場合にfalseを返します()
    {
        CellName.TryParse("cell_name", out _).Should().BeFalse();
    }

    /// <summary>A1形式に終端の改行が付いた入力はセル参照として受け付けません。</summary>
    [Fact]
    public void TryParseは末尾に改行があるセル参照を拒否します()
    {
        CellName.TryParse("A1\n", out _).Should().BeFalse();
    }

    /// <summary>TryParseは行番号が0の場合にfalseを返します。</summary>
    [Fact]
    public void TryParseは行番号が0の場合にfalseを返します()
    {
        CellName.TryParse("A0", out _).Should().BeFalse();
    }

    /// <summary>TryParseは最大行番号を超える場合にfalseを返します。</summary>
    [Fact]
    public void TryParseは最大行番号を超える場合にfalseを返します()
    {
        CellName.TryParse("A1048577", out _).Should().BeFalse();
    }

    /// <summary>TryParseは最大列番号を超える場合にfalseを返します。</summary>
    [Fact]
    public void TryParseは最大列番号を超える場合にfalseを返します()
    {
        CellName.TryParse("XFE1", out _).Should().BeFalse();
    }

    /// <summary>TryParseはuintに収まらない行番号の場合にfalseを返します。</summary>
    [Fact]
    public void TryParseはuintに収まらない行番号の場合にfalseを返します()
    {
        CellName.TryParse("A4294967296", out _).Should().BeFalse();
    }

    /// <summary>ParseメソッドでCellNameが生成できます。</summary>
    [Fact]
    public void ParseメソッドでCellNameが生成できます()
    {
        FluentActions.Invoking(
            () => CellName.Parse("A1")
        ).Should().NotThrow();
    }

    /// <summary>列番号と行番号を指定してCellNameがせいせいできます。</summary>
    [Fact]
    public void 列番号と行番号を指定してCellNameがせいせいできます()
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
        var set =
            new HashSet<CellName>
            {
                CellName.Parse("A1")
            };
        set.Should().ContainSingle();
        set.Add(CellName.Parse("A1"));
        set.Should().ContainSingle();
        set.Add(CellName.Parse("B1"));
        set.Should().HaveCount(2);
        set.Add(CellName.Parse("A2"));
        set.Should().HaveCount(3);
    }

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

    /// <summary>ColumnIndexプロパティで二文字のの列番号を取得できます。</summary>
    [Fact]
    public void ColumnIndexプロパティで二文字のの列番号を取得できます()
    {
        CellName.Parse("AA1").ColumnIndex.Should().Be(27U);
        CellName.Parse("ZZ1").ColumnIndex.Should().Be(702U);
    }

    /// <summary>ColumnIndexプロパティで三文字のの列番号を取得できます。</summary>
    [Fact]
    public void ColumnIndexプロパティで三文字のの列番号を取得できます()
    {
        CellName.Parse("AAA1").ColumnIndex.Should().Be(703U);
        CellName.Parse("XFD1").ColumnIndex.Should().Be(16384U);
    }

    /// <summary>コンストラクタで生成した場合にColumnIndexプロパティで大きな行番号を取得できます。</summary>
    [Fact]
    public void コンストラクタで生成した場合にColumnIndexプロパティで大きな行番号を取得できます()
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
