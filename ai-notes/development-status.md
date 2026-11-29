# 開発再開メモ

更新: 2026-11-29。現在の作業だけを上書き更新し、過去の経過はGit履歴を参照する。

## 現在の作業

* 目的: C# 15 の `union` で失敗する DocFX のAPIドキュメント生成を復旧する。[非公開GitHub Project](https://github.com/users/HrmsTrsmgs/projects/1)の「SpreadsheetAsData: DocFXのC# 15対応を復旧する」。
* 基準: `origin/main` の `ed2fb74`。元の作業ツリーの `codex/update-docfx` でローカルツールを2.78.5から2.81.0へ更新した。ライブラリと配布パッケージの依存は変更していない。

## 検証と次回

* 旧版は `union` を解析できず終了コード1。SDK 11.0.100のライブラリビルドは成功。更新後は `./scripts/serve-csharp-api-docs.ps1 -BuildOnly` と `./scripts/build-github-pages.ps1 -OutputPath <新規のローカル出力先>` が警告・エラー0件で成功。`TypedValue` の新規YAML、HTML、相互参照と、Pages用の出力への収録を確認。DocFXは型ページの宣言を `struct` と表示する。
* 生成物と旧出力の退避はGit管理外。製品コードに変更がないためユニットテストは未実行。GitHub Pagesへの公開は未実施。
* 取り込み: `main` 宛てのPRで取り込む。完了の状態とPRへの参照はGitHub Projectに記録する。取り込み後の着手項目は未選定。
