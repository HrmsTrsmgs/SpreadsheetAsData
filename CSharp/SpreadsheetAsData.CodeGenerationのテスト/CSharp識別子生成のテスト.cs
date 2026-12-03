using AwesomeAssertions;
using Marimo.SpreadsheetAsData.CodeGeneration.Test.テスト補助;
using Xunit;

namespace Marimo.SpreadsheetAsData.CodeGeneration.Test;

/// <summary>Excel上の名前をC#識別子に変換するときの単語境界と文字の扱いを検証します。</summary>
public sealed class CSharpIdentifierのテスト
{
    /// <summary>キャメルケースのExcel由来名はPascalCase識別子へ変換します。</summary>
    /// <param name="excelName">識別子に変換する前のExcel上の名前。</param>
    /// <param name="identifierBody">変換後に期待するC#の識別子。</param>
    [Theory]
    [InlineData("salesReport", "SalesReport")]
    [InlineData("salesData", "SalesData")]
    [InlineData("salesDetail", "SalesDetail")]
    [InlineData("customerId", "CustomerId")]
    public void キャメルケースのExcel由来名はPascalCase識別子へ変換します(
        string excelName,
        string identifierBody)
    {
        excelName.ToCSharpIdentifier()
            .Should().Be(identifierBody);
    }

    /// <summary>ASCII名は区切り文字を単語境界としてPascalCase識別子へ変換します。</summary>
    /// <param name="excelName">識別子に変換する前のExcel上の名前。</param>
    /// <param name="identifierBody">変換後に期待するC#の識別子。</param>
    [Theory]
    [InlineData("sales_detail", "SalesDetail")]
    [InlineData("sales-detail", "SalesDetail")]
    [InlineData("sales detail", "SalesDetail")]
    public void ASCII名は区切り文字を単語境界としてPascalCase識別子へ変換します(
        string excelName,
        string identifierBody)
    {
        excelName.ToCSharpIdentifier()
            .Should().Be(identifierBody);
    }

    /// <summary>ASCII名は全大文字の単語をPascalCase識別子へ正規化します。</summary>
    [Fact]
    public void ASCII名は全大文字の単語をPascalCase識別子へ正規化します()
    {
        "SALES_DETAIL1".ToCSharpIdentifier()
            .Should().Be("SalesDetail1");
    }

    /// <summary>ASCII名は二文字頭字語を両方大文字の識別子へ変換します。</summary>
    [Fact]
    public void ASCII名は二文字頭字語を両方大文字の識別子へ変換します()
    {
        "IO_stream".ToCSharpIdentifier()
            .Should().Be("IOStream");
    }

    /// <summary>ASCII名はIdを二文字頭字語の例外として変換します。</summary>
    [Fact]
    public void ASCII名はIdを二文字頭字語の例外として変換します()
    {
        "customer_ID".ToCSharpIdentifier()
            .Should().Be("CustomerId");
    }

    /// <summary>非ASCIIを含む名は内部の単語境界を推測しません。</summary>
    /// <param name="excelName">識別子に変換する前のExcel上の名前。</param>
    /// <param name="identifierBody">変換後に期待するC#の識別子。</param>
    [Theory]
    [InlineData("商品_明細", "商品_明細")]
    [InlineData("商品-明細", "商品_明細")]
    [InlineData("sales商品-detail", "Sales商品_detail")]
    public void 非ASCIIを含む名は内部の単語境界を推測しません(
        string excelName,
        string identifierBody)
    {
        excelName.ToCSharpIdentifier()
            .Should().Be(identifierBody);
    }

    /// <summary>識別子に使えない文字はアンダースコアへ置換します。</summary>
    /// <param name="excelName">識別子に変換する前のExcel上の名前。</param>
    /// <param name="identifierBody">変換後に期待するC#の識別子。</param>
    [Theory]
    [InlineData("price/rate", "Price_rate")]
    [InlineData("price)rate", "Price_rate")]
    [InlineData("price$rate", "Price_rate")]
    [InlineData("price－rate", "Price_rate")]
    [InlineData("price＋rate", "Price_rate")]
    [InlineData("price\u3000rate", "Price_rate")]
    [InlineData("price\u0001rate", "Price_rate")]
    [InlineData("price\u00B2rate", "Price_rate")]
    [InlineData("商品⿰明細", "商品_明細")]
    public void 識別子に使えない文字はアンダースコアへ置換します(
        string excelName,
        string identifierBody)
    {
        excelName.ToCSharpIdentifier()
            .Should().Be(identifierBody);
    }

    /// <summary>数字から始まる名は有効なCSharp識別子へ補正します。</summary>
    /// <param name="excelName">識別子に変換する前のExcel上の名前。</param>
    /// <param name="identifierBody">変換後に期待するC#の識別子。</param>
    [Theory]
    [InlineData("2026_sales", "_2026Sales")]
    [InlineData("2026商品", "_2026商品")]
    public void 数字から始まる名は有効なCSharp識別子へ補正します(
        string excelName,
        string identifierBody)
    {
        excelName.ToCSharpIdentifier()
            .Should().Be(identifierBody);
    }

    /// <summary>開始文字として使用できないカテゴリで始まる名は有効なCSharp識別子へ補正します。</summary>
    /// <param name="excelName">識別子に変換する前のExcel上の名前。</param>
    /// <param name="identifierBody">変換後に期待するC#の識別子。</param>
    [Theory]
    [InlineData("\u203Fsales", "_\u203Fsales")]
    [InlineData("\u0301sales", "_\u0301sales")]
    [InlineData("\u0903sales", "_\u0903sales")]
    [InlineData("\u200Csales", "_\u200Csales")]
    public void 開始文字として使用できないカテゴリで始まる名は有効なCSharp識別子へ補正します(
        string excelName,
        string identifierBody)
    {
        excelName.ToCSharpIdentifier()
            .Should().Be(identifierBody);
    }

    /// <summary>非ASCII名の先頭のアンダースコアと、後続で使える連結用句読点・結合記号を保持します。</summary>
    /// <param name="excelName">変換しても変わらないExcel上の名前。</param>
    [Theory]
    [InlineData("_商品")]
    [InlineData("商品\u203F明細")]
    [InlineData("商品\u0301明細")]
    [InlineData("商品\u0903明細")]
    public void 非ASCII名は許可された位置の識別子構成文字を保持します(string excelName)
    {
        excelName.ToCSharpIdentifier().Should().Be(excelName);
    }

    /// <summary>CSharpキーワードと同じExcel名はキーワードでない識別子へ変換します。</summary>
    [Fact]
    public void CSharpキーワードと同じExcel名はキーワードでない識別子へ変換します()
    {
        "class".ToCSharpIdentifier()
            .Should().Be("Class");
    }
}

/// <summary>生成名に指定できるC#識別子と、拒否される予約語を検証します。</summary>
public sealed class CSharpIdentifierNamesのテスト
{
    /// <summary>エスケープされていない予約語を生成する識別子として拒否します。</summary>
    /// <param name="keyword">生成名として判定するC#の予約語。</param>
    [Theory]
    [InlineData("class")]
    [InlineData("struct")]
    [InlineData("enum")]
    [InlineData("interface")]
    [InlineData("namespace")]
    [InlineData("public")]
    [InlineData("int")]
    [InlineData("void")]
    [InlineData("if")]
    [InlineData("return")]
    [InlineData("new")]
    [InlineData("using")]
    [InlineData("null")]
    [InlineData("true")]
    [InlineData("abstract")]
    [InlineData("as")]
    [InlineData("base")]
    [InlineData("bool")]
    [InlineData("break")]
    [InlineData("byte")]
    [InlineData("case")]
    [InlineData("catch")]
    [InlineData("char")]
    [InlineData("checked")]
    [InlineData("const")]
    [InlineData("continue")]
    [InlineData("decimal")]
    [InlineData("default")]
    [InlineData("delegate")]
    [InlineData("do")]
    [InlineData("double")]
    [InlineData("else")]
    [InlineData("event")]
    [InlineData("explicit")]
    [InlineData("extern")]
    [InlineData("false")]
    [InlineData("finally")]
    [InlineData("fixed")]
    [InlineData("float")]
    [InlineData("for")]
    [InlineData("foreach")]
    [InlineData("goto")]
    [InlineData("implicit")]
    [InlineData("in")]
    [InlineData("internal")]
    [InlineData("is")]
    [InlineData("lock")]
    [InlineData("long")]
    [InlineData("object")]
    [InlineData("operator")]
    [InlineData("out")]
    [InlineData("override")]
    [InlineData("params")]
    [InlineData("private")]
    [InlineData("protected")]
    [InlineData("readonly")]
    [InlineData("ref")]
    [InlineData("sbyte")]
    [InlineData("sealed")]
    [InlineData("short")]
    [InlineData("sizeof")]
    [InlineData("stackalloc")]
    [InlineData("static")]
    [InlineData("string")]
    [InlineData("switch")]
    [InlineData("this")]
    [InlineData("throw")]
    [InlineData("try")]
    [InlineData("typeof")]
    [InlineData("uint")]
    [InlineData("ulong")]
    [InlineData("unchecked")]
    [InlineData("unsafe")]
    [InlineData("ushort")]
    [InlineData("virtual")]
    [InlineData("volatile")]
    [InlineData("while")]
    public void IsValidGeneratedIdentifierはCSharp予約語を拒否します(string keyword)
    {
        keyword.IsValidGeneratedIdentifier.Should().BeFalse();
    }

    /// <summary>生成名でアンダースコアを先頭または途中に使用できます。</summary>
    /// <param name="identifier">アンダースコアを含む生成名。</param>
    [Theory]
    [InlineData("_Sales")]
    [InlineData("Sales_Data")]
    public void 生成名は先頭と途中のアンダースコアを受け付けます(string identifier)
    {
        identifier.IsValidGeneratedIdentifier.Should().BeTrue();
    }

    /// <summary>生成名で連結用句読点・数字・非空白結合記号を後続に使用できます。</summary>
    /// <param name="identifier">後続で使える識別子構成文字を含む生成名。</param>
    [Theory]
    [InlineData("Sales\u203FData")]
    [InlineData("Sales2Data")]
    [InlineData("Sales\u0301Data")]
    public void 生成名は許可された後続文字を受け付けます(string identifier)
    {
        identifier.IsValidGeneratedIdentifier.Should().BeTrue();
    }
}

public sealed partial class WorkbookWrapperGeneratorのテスト
{
    /// <summary>「salesReport」ブックを生成器の入力として使うためのパスです。</summary>
    const string キャメルケースIdentifierExcelFilePath = @"TestData\コード生成\salesReport.xlsx";
    /// <summary>「日本語混在名前」ブックを生成器の入力として使うためのパスです。</summary>
    const string JapaneseMixedNameExcelFilePath = @"TestData\コード生成\日本語混在名前.xlsx";

    /// <summary>キャメルケースブック名はPascalCaseのBook型名へ変換します。</summary>
    [Fact]
    public void キャメルケースブック名はPascalCaseのBook型名へ変換します()
    {
        GeneratedCodeInspection
            .SyntaxFrom(
                GeneratedCodeInspection.GenerateSources(
                    キャメルケースIdentifierExcelFilePath))
            .TypeNames
            .Should().Contain("SalesReportBook");
    }

    /// <summary>キャメルケースシート名はPascalCaseのSheet型名へ変換します。</summary>
    [Fact]
    public void キャメルケースシート名はPascalCaseのSheet型名へ変換します()
    {
        GeneratedCodeInspection
            .SyntaxFrom(
                GeneratedCodeInspection.GenerateSources(
                    キャメルケースIdentifierExcelFilePath))
            .TypeNames
            .Should().Contain("SalesDataSheet");
    }

    /// <summary>キャメルケーステーブル名はPascalCaseのTable型名へ変換します。</summary>
    [Fact]
    public void キャメルケーステーブル名はPascalCaseのTable型名へ変換します()
    {
        GeneratedCodeInspection
            .SyntaxFrom(
                GeneratedCodeInspection.GenerateSources(
                    キャメルケースIdentifierExcelFilePath))
            .TypeNames
            .Should().Contain("SalesDetailTable");
    }

    /// <summary>キャメルケーステーブル名はPascalCaseの行データ型名へ変換します。</summary>
    [Fact]
    public void キャメルケーステーブル名はPascalCaseの行データ型名へ変換します()
    {
        GeneratedCodeInspection
            .SyntaxFrom(
                GeneratedCodeInspection.GenerateSources(
                    キャメルケースIdentifierExcelFilePath))
            .TypeNames
            .Should().Contain("SalesDetail");
    }

    /// <summary>キャメルケース列名はPascalCaseの行データプロパティ名へ変換します。</summary>
    [Fact]
    public void キャメルケース列名はPascalCaseの行データプロパティ名へ変換します()
    {
        GeneratedCodeInspection
            .SyntaxFrom(
                GeneratedCodeInspection.GenerateSources(
                    キャメルケースIdentifierExcelFilePath))
            .GeneratedType("SalesDetail")
            .PropertyNames
            .Should().Contain("CustomerId");
    }

    /// <summary>非ASCIIを含む列プロパティ名は識別子を使用します。</summary>
    [Fact]
    public void 非ASCIIを含む列プロパティ名は識別子を使用します()
    {
        GeneratedCodeInspection
            .SyntaxFrom(
                GeneratedCodeInspection.GenerateSources(
                    JapaneseMixedNameExcelFilePath))
            .GeneratedType("商品_明細")
            .PropertyNames
            .Should().Contain(["商品_id", "Sales商品_detail", "商品sales_detail"]);
    }
}
