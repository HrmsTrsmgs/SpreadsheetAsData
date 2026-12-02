using System.Reflection;
using Marimo.SpreadsheetAsData.CodeGeneration;
using Microsoft.CodeAnalysis.CSharp.Syntax;

namespace Marimo.SpreadsheetAsData.CodeGeneration.Test.テスト補助;

/// <summary>
/// コード生成テストで、生成結果を観測するための入口を提供します。
/// </summary>
static class GeneratedCodeInspection
{
    /// <summary>
    /// テスト内で生成コードをコンパイルするときの既定の名前空間です。
    /// </summary>
    internal const string NamespaceName = "Generated";

    /// <summary>
    /// 生成済みソースコードを構文として観測します。
    /// </summary>
    /// <param name="sources">観測するC#ソースコード。</param>
    /// <returns>生成コードを観測するためのテスト用オブジェクト。</returns>
    internal static GeneratedCode SyntaxFrom(IEnumerable<string> sources) =>
        new(() => [.. sources]);

    /// <summary>
    /// テスト内で直接用意した生成済みソースコードを構文として観測します。
    /// </summary>
    /// <param name="sources">観測するC#ソースコード。</param>
    /// <returns>生成コードを観測するためのテスト用オブジェクト。</returns>
    internal static GeneratedCode SyntaxFrom(params string[] sources) =>
        SyntaxFrom((IEnumerable<string>)sources);

    /// <summary>
    /// 指定したExcelファイルから生成されるC#ソースコードを取得します。
    /// </summary>
    /// <param name="filePath">コード生成元のExcelファイル。</param>
    /// <param name="configure">コード生成設定を変更する処理。</param>
    /// <returns>生成されたC#ソースコード。</returns>
    internal static string[] GenerateSources(
        string filePath,
        Action<CodeGenerationOptions>? configure = null) =>
        WorkbookWrapperGenerator.GenerateSources(filePath, configure);

    /// <summary>
    /// 製品コードのコード生成診断APIを呼び出します。
    /// </summary>
    /// <param name="filePath">診断対象のExcelファイル。</param>
    /// <param name="configure">コード生成設定を変更する処理。</param>
    /// <returns>コード生成前に検出された診断情報。</returns>
    internal static CodeGenerationDiagnostic[] GenerateDiagnostics(
        string filePath,
        Action<CodeGenerationOptions>? configure = null) =>
        WorkbookWrapperGenerator.GenerateDiagnostics(filePath, configure);

    /// <summary>
    /// 生成済みソースコードをコンパイルします。
    /// </summary>
    /// <param name="sources">コンパイルするC#ソースコード。</param>
    /// <returns>生成コードをコンパイルしたアセンブリ。</returns>
    internal static Assembly AssemblyFrom(IEnumerable<string> sources) =>
        GeneratedSourceCompiler.Compile(sources);

    /// <summary>指定したExcelファイルと生成設定で生成コードをコンパイルします。</summary>
    /// <param name="sourcePath">コード生成元のExcelファイル。</param>
    /// <param name="configure">コード生成設定を変更する処理。</param>
    /// <returns>生成コードをコンパイルしたアセンブリ。</returns>
    internal static Assembly CompileAssembly(
        string sourcePath,
        Action<CodeGenerationOptions>? configure = null) =>
        AssemblyFrom(GenerateSources(sourcePath, configure));

    /// <summary>指定したExcelファイルと生成設定で生成したBook型を取得します。</summary>
    /// <param name="sourcePath">コード生成元のExcelファイル。</param>
    /// <param name="expectedTypeName">既定名前空間を除いた生成Book型名。</param>
    /// <param name="configure">コード生成設定を変更する処理。</param>
    /// <returns>指定した生成Book型。</returns>
    internal static Type CompileBookType(
        string sourcePath,
        string expectedTypeName,
        Action<CodeGenerationOptions>? configure = null) =>
        CompileAssembly(sourcePath, configure).GeneratedType(expectedTypeName);

    /// <summary>生成アセンブリから既定の名前空間の型を探します。</summary>
    extension(Assembly self)
    {
        /// <summary>
        /// 生成コードをコンパイルしたアセンブリから、既定名前空間内の生成型を取得します。
        /// </summary>
        /// <param name="typeName">既定名前空間を除いた生成型名。</param>
        /// <returns>指定した生成型。</returns>
        internal Type GeneratedType(string typeName) =>
            self.GetType($"{NamespaceName}.{typeName}")
                ?? throw new InvalidOperationException(typeName);

        /// <summary>
        /// 生成コードをコンパイルしたアセンブリから、指定した型として生成型のインスタンスを作成します。
        /// </summary>
        /// <typeparam name="T">作成したインスタンスを扱う型。</typeparam>
        /// <param name="typeName">既定名前空間を除いた生成型名。</param>
        /// <returns>指定した型として扱う生成型のインスタンス。</returns>
        internal T GeneratedInstance<T>(string typeName) =>
            Activator.CreateInstance(self.GeneratedType(typeName)) is T instance
                ? instance
                : throw new InvalidOperationException(typeName);

        /// <summary>
        /// 生成コードをコンパイルしたアセンブリから、指定した引数で生成型のインスタンスを作成します。
        /// </summary>
        /// <typeparam name="T">作成したインスタンスを扱う型。</typeparam>
        /// <param name="typeName">既定名前空間を除いた生成型名。</param>
        /// <param name="arguments">生成型のコンストラクターへ渡す引数。</param>
        /// <returns>指定した型として扱う生成型のインスタンス。</returns>
        internal T GeneratedInstance<T>(string typeName, params object?[] arguments) =>
            Activator.CreateInstance(self.GeneratedType(typeName), arguments) is T instance
                ? instance
                : throw new InvalidOperationException(typeName);
    }

    /// <summary>生成型の公開メソッドやプロパティを名前で指定して実行または検査します。</summary>
    extension(Type self)
    {
        /// <summary>
        /// 生成型のpublicなstaticメソッドを呼び出し、指定した型として結果を取得します。
        /// </summary>
        /// <typeparam name="T">呼び出し結果を扱う型。</typeparam>
        /// <param name="methodName">呼び出すメソッド名。</param>
        /// <param name="arguments">メソッドへ渡す引数。</param>
        /// <returns>指定した型として扱う呼び出し結果。</returns>
        internal T InvokeStaticMethod<T>(
            string methodName,
            params object?[] arguments) =>
            self.InvokeMember(
                methodName,
                BindingFlags.Public |
                    BindingFlags.Static |
                    BindingFlags.InvokeMethod,
                binder: null,
                target: null,
                arguments) is T result
                    ? result
                    : throw new InvalidOperationException(methodName);
    }
}

/// <summary>
/// 生成されたC#ソースコード全体を、コード生成テスト向けの語彙で観測します。
/// </summary>
sealed class GeneratedCode(Func<string[]> getSources)
{
    /// <summary>
    /// 生成ソースの取得を一度だけに固定するためのキャッシュです。
    /// </summary>
    string[]? sources;

    /// <summary>
    /// 観測対象のC#ソースコードを取得します。
    /// </summary>
    internal string[] Sources => sources ??= getSources();

    /// <summary>
    /// 生成ソースに含まれる型名を取得します。
    /// </summary>
    internal string[] TypeNames =>
        [.. from type in Sources.TypeDeclarations()
            select type.Identifier.ValueText];

    /// <summary>
    /// 指定した生成型を観測します。
    /// </summary>
    /// <param name="name">観測する生成型名。</param>
    /// <returns>指定した生成型を観測するためのテスト用オブジェクト。</returns>
    internal GeneratedType GeneratedType(string name) =>
        new(Sources.TypeDeclaration(name));

}

/// <summary>
/// 生成された1つの型を、コード生成テスト向けの語彙で観測します。
/// </summary>
sealed class GeneratedType(TypeDeclarationSyntax declaration)
{
    /// <summary>
    /// 生成型の名前を取得します。
    /// </summary>
    internal string Name => declaration.Identifier.ValueText;

    /// <summary>
    /// 生成型が宣言されている名前空間を取得します。
    /// </summary>
    internal string? NamespaceName =>
        declaration
            .Ancestors()
            .OfType<BaseNamespaceDeclarationSyntax>()
            .FirstOrDefault()
            ?.Name
            .ToString();

    /// <summary>
    /// 生成型に宣言されたプロパティ名を取得します。
    /// </summary>
    internal string[] PropertyNames => [.. declaration.PropertyNames];

    /// <summary>
    /// 指定した名前のプロパティ宣言を取得します。
    /// </summary>
    /// <param name="name">取得するプロパティ名。</param>
    /// <returns>指定したプロパティ宣言。</returns>
    internal PropertyDeclarationSyntax Property(string name) =>
        declaration.PropertyDeclaration(name);

    /// <summary>検証に失敗したときに型名と名前空間を区別できる表記を返します。</summary>
    public override string ToString() =>
        $"{Name}: {NamespaceName ?? "(名前空間なし)"}";
}
