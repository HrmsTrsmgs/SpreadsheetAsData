# SpreadsheetAsData プロジェクト概要

> この文書は作業ツリーの基準 `c3bb61f` 時点の記述です。現行版の保証として扱わず、[分類と参照版の差](roadmap.md#参照版の差)を確認してください。実装例や説明はそれ自体では個々の設計判断への合意を示しません。

## 目的

SpreadsheetAsDataは、ExcelファイルをExcelアプリケーションの操作対象ではなく、構造化されたデータソースとして扱うためのライブラリです。

C#版はOpen XML SDKを内部実装として使います。利用側コードからはOOXMLの要素構造を意識せず、ワークブック、ワークシート、定義名、テーブル、行、列、セルをコレクションに近い形で扱えます。

ExcelのオブジェクトモデルやVBAのAPIをC#上へ再現することは目的としません。

## C#版でできること

[READMEのチュートリアル](../README.md#最初のチュートリアル)は、サンプルのExcelをVisual StudioまたはCLIで登録して、生成した型で読み取る例です。操作ごとの契約や境界例は、次の説明とテストから確認できます。

| 操作 | 利用方法 | 実装・テスト |
| --- | --- | --- |
| ブックを開き、セルを読み書きして保存する | [セル](../README.md#ワークシートとセルを読む)、[保存](../README.md#書き込みと保存) | [Workbook](../CSharp/SpreadsheetAsData/Workbook.cs)・[保存のテスト](../CSharp/SpreadsheetAsDataのテスト/Workbookのテスト.cs) |
| 定義名からセルや範囲、定数を読む | [定義名の利用例](../README.md#定義名とセル範囲を読む)、[公開版の契約](public-release-scope.md#定義名) | [DefinedName](../CSharp/SpreadsheetAsData/DefinedName.cs)・[定義名のテスト](../CSharp/SpreadsheetAsDataのテスト/DefinedNameのテスト.cs) |
| 列名でデータにアクセスし、型付きの行を読み書きする | [列名での参照](typed-reading.md#1-excelテーブルを列名で扱う)、[型付き行](typed-reading.md#2-利用者定義型へ対応付けて読み書きする) | [Table](../CSharp/SpreadsheetAsData/Table.cs)・[型付きTableのテスト](../CSharp/SpreadsheetAsDataのテスト/型付きTableのテスト.cs) |
| ブック全体を型付きデータへ対応付ける | [データオブジェクト](typed-reading.md#3-ブック全体をデータオブジェクトへ対応付ける) | [Workbook](../CSharp/SpreadsheetAsData/Workbook.cs)・[読み書きのテスト](../CSharp/SpreadsheetAsDataのテスト/Workbookのテスト.cs) |
| Excelからブック・シート・行の読み書き用C#コードを生成する | [型付きコード生成](typed-reading.md#4-xlsx-から型付き読み書きコードを生成する) | [コード生成](../CSharp/SpreadsheetAsData.CodeGeneration/)・[生成型の利用テスト](../CSharp/SpreadsheetAsData.CodeGenerationのテスト/コード生成アクセスのテスト.cs) |

テストが使うブックの構造は[テストデータの仕様](../TestData/README.md)で確認できます。配布済みの機能は[現行公開版の範囲](public-release-scope.md)、判断の理由は[設計方針](design.md)を参照してください。

## プロジェクトの経緯

このプロジェクトは、およそ10年前にExcelをデータソースとして扱うためのライブラリとして開始しました。

その後、何度か開発を再開しましたが、再開のたびに.NET、テスト環境、依存ライブラリ、コード記述方式などの更新が必要になり、本来の機能開発へ戻る前に中断する状態が続いていました。

2026年の再整備では、AI支援を利用して既存コードの調査、環境更新、テスト基盤の移行、ドキュメント整備を進め、環境更新だけで終了する循環を初めて抜けました。

利用者に必要なデータ操作を優先する方針は変えていません。合意した開発計画と、まだ採否が決まっていない候補は[開発計画の管理先](roadmap.md)からたどれます。
