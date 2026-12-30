# VBA 64bit Checker

豊和NKシステムの、Office VBA7 64bit環境向け Windows API Declare 文の静的解析ツールです。

## 使い方

1. VBAコードを入力欄に貼り付けます。
2. 「互換性チェック」をクリックします。
3. 要修正・要確認と修正候補を確認してください。

入力コードの解析はブラウザ内で完結し、サーバーへ送信しません。

## 実装・テスト

HTML / CSS / JavaScript。外部ランタイム依存なし。

ローカルでプレビューする場合はリポジトリ直下で `python -m http.server 8000` を実行し、http://localhost:8000/ を開きます。

Node.js 22以降で `node test.mjs` を実行すると自動テストを実行できます。

## 注意事項

未登録API、複雑な条件コンパイル、構造体、外部DLLの互換性を完全には判定できません。修正候補は手動レビューし、VBEでコンパイル・実機動作確認をしてください。勤務先や顧客のコードは利用許可と情報管理ルールを確認の上で使用してください。

参考：[Microsoft Learn - 64bit VBA 概要](https://learn.microsoft.com/ja-jp/office/vba/language/concepts/getting-started/64-bit-visual-basic-for-applications-overview)
