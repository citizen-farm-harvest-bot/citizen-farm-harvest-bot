# citizen-farm-harvest-bot

市民農園向けの収穫記録Botです。  
LINEで収穫した野菜の写真を送ると、AIが自動で品目・個数・等級（A品/B品）を判定し、Googleスプレッドシートに記録します。

## 構成

- LINE公式アカウント（Messaging API）
- Google Apps Script (GAS)
- Gemini API
- Googleスプレッドシート

## 機能

- 写真から複数品目を同時にカウント
- A品/B品の等級判定
- 畑に植わったままの作物は除外（収穫済みのみ記録）
- テキストで月別通算を照会（例：「今月」「先月」「2025年6月」など）
- 同じ野菜でも色やサイズが異なる場合は別品目として分類（例：ミニトマト（赤）とミニトマト（黄））

## セットアップ

1. Googleスプレッドシートを作成し、3つのシートを準備する（設定・利用者名簿・収穫記録）
2. GASで本プロジェクトのコードを貼り付ける
3. 設定シートに以下を記入する
   - authToken: （任意の文字列）
   - lineChannelToken: （LINE Developersで発行）
   - geminiApiKey: （Google AI Studioで発行）
4. GASをWebアプリとしてデプロイし、URLをLINEのWebhookに設定する

## 注意

- GASの実行時間上限は30秒です
- 画像認識のため、初回の応答には数秒かかることがあります
- スプレッドシートIDや各種トークンは公開しないでください

## ライセンス

MIT License
