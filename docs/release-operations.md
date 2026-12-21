# 公開運用

この文書は、SpreadsheetAsDataの公開作業で使用する手順を記録します。
利用者向けの説明ではなく、リリース作業やGitHub Pages更新を行う開発者向けのメモです。

## NuGetのREADME

NuGetのパッケージページでは、同梱READMEのリポジトリ内相対リンクが空になることがあります。公開前に、NuGetからも必要なサンプルを取得でき、詳しい文書は「Project website」からたどれることを確認します。サンプルのダウンロード先は、案内しているパッケージと同じ公開タグに揃えます。

GitHubのREADMEを直しても、すでに公開したパッケージの同梱READMEは変わりません。次のパッケージの公開後は、NuGet上でリンクを開いて操作を確認します。

## GitHub Pages

C# APIドキュメントは、DocFXで生成した静的サイトをGitHub Pagesへ公開します。

ローカルでGitHub Pages用の成果物を生成する場合は、次のスクリプトを使用します。

```powershell
pwsh -NoProfile -File .\scripts\build-github-pages.ps1
```

生成先は `artifacts/github-pages/` です。
C# APIドキュメントは `artifacts/github-pages/api/csharp/` に配置します。
Pagesルートには、C# APIへ移動する `index.html` と、GitHub PagesのJekyll処理を無効にする `.nojekyll` を生成します。

`main` へpushすると、`.github/workflows/publish-api-docs.yml` が同じ生成処理を実行し、GitHub Pagesへデプロイします。
リポジトリのPages設定では、公開元にGitHub Actionsを選択します。

公開後のC# APIドキュメントは次のURLで参照します。

```text
https://hrmstrsmgs.github.io/SpreadsheetAsData/api/csharp/
```
