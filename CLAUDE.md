# KimFoods 発注書生成アプリ

## 概要
キムフーズが発注先ごとに発注書入力用 Google スプレッドシートをワンクリックで自動生成するアプリ。

## 構成
- `index.html` — フロントエンド（HTML + CSS + Vanilla JS、スタンドアロン）
- `gas/Code.gs` — Google Apps Script バックエンド（スプレッドシート生成ロジック）
- `gas/appsscript.json` — GAS マニフェスト
- `gas/.clasp.json` — clasp プロジェクト設定

## アーキテクチャ
- フロント: 単一 HTML ファイル。マスタデータは localStorage に保存
- バックエンド: GAS の doPost でリクエスト受付 → SpreadsheetApp で発注書生成 → URL を返却
- 発注先 1 社につき 1 スプレッドシート（独立ファイル）

## デプロイ
- フロント: GitHub Pages（main ブランチ直下）
- GAS: `cd gas && clasp push && clasp deploy` でデプロイ後、ウェブアプリ URL をアプリの設定画面に入力

## 開発コマンド
```bash
# GAS をプッシュ
cd gas && clasp push

# GAS をデプロイ
cd gas && clasp deploy --description "v1.x"

# GAS ログ確認
cd gas && clasp logs
```

## 絶対に守ること（全アプリ共通）
**Kim の Mac でコマンドを実行するときの承認確認は、絶対に外さない（Kim の指示。2026-12-13）。**
承認を省く設定（許可リストへの追加、権限モードの変更、settings.json の書き換えなど）を提案も実行もしない。
