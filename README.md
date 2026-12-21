# citizen-farm-harvest-bot

市民農園の収穫記録Botです。
LINEで収穫した野菜の写真と、AIが自動で品目・個数・等級（A品/B品向け）を判定し、Googleスプレッドシートに記録します。

## 構成

- LINE公式アカウント（メッセージングAPI）
- Google Apps Script (GAS)
- Gemini API
- Googleスプレッドシート

## 機能

- 写真から野菜の種類と個数を自動でカウント
- A品/B品の等級
- 畑に植えたままの作物はスルーして、収穫済みのもののみ記録
- テキストで月を別算する（例：「…」「先月」「2025年6月」など）
- 同じ野菜でも色やサイズが異なるため、別品目として分類（例：ミニトマト（赤）とミニトマト（黄））

## セットアップ

1. Googleスプレッドシートを作成し、3つのシートを準備する（設定・利用者リスト・収穫記録）
2. GASで本プロジェクトのコードを貼り付ける
3. 設定シートに以下を記入する
   - authToken: （任意の文字列）
   - lineChannelToken: （LINE Developersで発行）
   - geminiApiKey: （Google AI Studioで発行）
4. GASをWebアプリとして、URLをLINEのWebhook

## 変更履歴

### v3.5.14 (2026-12-21)
- Gemini Helium 対応（thinkingLevel: LOW）
- thought パート除外で JSON パースを安定化
- 429/500/503 以外の全 HTTP エラーでも Flash-Lite に自動フォールバック
- J列（備考）に使用モデル名を記録（Helium / Flash-Lite の判別が可能に）
- temperature をモデルごとに出し分け（Helium では無視されるため外す）

### v3.5.10 (2026-12-19)
- 二重登録防止（claimEventOnce + releaseEvent）
- 混み合い返信対応
- 修正リプライ機能
- 直前記録との照合による自動修正判定

## 注意

- GASの実行時間上限は30秒です
- 画像認識のため、初回の応答には数秒かかります
- スプレッドシートIDや各種認証は公開しないでください

## ライセンス

MITライセンス
