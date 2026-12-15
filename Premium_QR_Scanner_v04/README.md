# Premium QR Scanner v03

Google Apps Script (GAS) 内で完結する、イベント受付向けの高精度・データ保護型 QRコードスキャナーアプリです。
[`Premium_QR_Scanner_v02`](file:///g:/共有ドライブ/KiriPlayPark/Tool/Antigravity/kiriplaypark-projects/Premium_QR_Scanner_v02) をベースに、モード選択・名簿3行表示・重複防止・オートフォーカス・読取り精度向上を組み込んでいます。

## 主な機能

1. **`ScanMode` プルダウン選択 ＆ 右端列出力**: `設定表` シートからモード一覧を読み込み、`checkIn` シートのC列へ自動記録。
2. **オートフォーカス対応**: 対応端末で連続オートフォーカス（`continuous`）を自動有効化、映像タップでの再フォーカスにも対応。
3. **名簿データの3秒間・大きく3行表示**: 読取瞬間に `名簿データ` シートの「QRコード内容」「ニックネーム」「オプション1」を3秒間大きく表示。
4. **重複スキャン完全防止**: 同一 `ScanMode × QRコード` の再スキャンをクライアント・サーバー双方でブロック。
5. **読取り精度UP ＆ データ損失防止**: HD解像度・高FPS・BarcodeDetector活用に加え、`localStorage` 送信キューと `LockService` 排他制御でデータ欠落ゼロを実現。

## 構成ファイル

- [`Code.gs`](file:///g:/共有ドライブ/KiriPlayPark/Tool/Antigravity/kiriplaypark-projects/Premium_QR_Scanner_v03/Code.gs): GAS バックエンドスクリプト
- [`index.html`](file:///g:/共有ドライブ/KiriPlayPark/Tool/Antigravity/kiriplaypark-projects/Premium_QR_Scanner_v03/index.html): フロントエンド UI ＆ カメラ子ウィンドウ
- [`仕様書.md`](file:///g:/共有ドライブ/KiriPlayPark/Tool/Antigravity/kiriplaypark-projects/Premium_QR_Scanner_v03/仕様書.md): システム仕様書・データ定義
- [`操作手順書.md`](file:///g:/共有ドライブ/KiriPlayPark/Tool/Antigravity/kiriplaypark-projects/Premium_QR_Scanner_v03/操作手順書.md): 事前準備・現場操作・導入手順
- [`セキュリティ監査チェックリスト.md`](file:///g:/共有ドライブ/KiriPlayPark/Tool/Antigravity/kiriplaypark-projects/Premium_QR_Scanner_v03/セキュリティ監査チェックリスト.md): セキュリティ監査結果・監査ログ
- [`.gitignore`](file:///g:/共有ドライブ/KiriPlayPark/Tool/Antigravity/kiriplaypark-projects/Premium_QR_Scanner_v03/.gitignore): 機密情報・実データ除外設定
