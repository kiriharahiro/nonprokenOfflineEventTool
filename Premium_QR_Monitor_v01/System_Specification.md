# 📊 参加者・支払状況リアルタイムコンソール (Premium_QR_Monitor_v01) システム仕様書

**バージョン**: `v01`  
**作成日**: 2026年12月13日  
**ステータス**: 初版作成

---

## 1. システム概要

本システムは、`Premium_QR_Scanner_v03` と同一の Google スプレッドシート（`participants` / `checkIn` / `receipt`）を参照し、**名簿一覧をベースに「参加者（`checkIn`）」および「支払済者（`receipt` / 名簿支払ステータス）」をタイムスタンプ付きでリアルタイム識別するコンソール Web アプリ**です。

放課後子ども教室「わしの子ゆうゆうプラザ」の `01_参加状況リアルタイムモニター (v04)` の高速 SPA・自動差分同期・直感的なステータスカード UI を参考に設計しています。

---

## 2. システム構成・［入力］［処理］［出力］3分割設計

```mermaid
flowchart TD
    subgraph Input["【入力】Google スプレッドシート"]
        P["participants / 名簿データ<br>(名簿一覧・区分・事前支払ステータス)"]
        CI["checkIn シート<br>(A列: Timestamp / B列: Scanned Text)"]
        RC["receipt シート<br>(A列: Timestamp / B列: Scanned Text)"]
        ST["settings / 設定表<br>(任意: イベント名等)"]
    end

    subgraph Process["【処理】GAS バックエンド & SPA フロントエンド"]
        GAS["Code.gs<br>getInitialConsoleData / getLiveScanData"]
        Merge["突合エンジン (Monitor.html)<br>IDベースで名簿×checkIn×receipt統合"]
        Poll["5秒ごと自動差分同期"]
    end

    subgraph Output["【出力】リアルタイムコンソール画面"]
        Summary["6種サマリーカード<br>(クリックでワンタッチ絞り込み)"]
        Cards["カード表示 / テーブル表示切替<br>(青: checkIn時刻 / 緑: receipt時刻)"]
        Extra["名簿外スキャン検知エリア"]
    end

    P --> GAS
    CI --> GAS
    RC --> GAS
    ST --> GAS
    GAS --> Merge
    Poll -.->|5秒間隔| GAS
    Merge --> Summary
    Merge --> Cards
    Merge --> Extra
```

---

## 3. スプレッドシート定義（fieldList）

### 3.1 名簿シート（`participants` または `名簿データ`）
| No | 参照候補ヘッダー名 | 内部キー | 用途 |
| :---: | :--- | :--- | :--- |
| 1 | `参加ID（QR値）` / `QRコード内容` / `participantId` 等 | `id` | `checkIn` / `receipt` シートとの突合キー |
| 2 | `Slack表示名` / `ニックネーム` | `slackName` | 主表示名（空の場合は氏名を使用） |
| 3 | `氏名（またはハンドル名）` / `氏名` | `name` | サブ表示名・フォールバック表示名 |
| 4 | `参加区分` / `category` / `オプション1` | `category` | 区分バッジ・区分フィルター |
| 5 | `支払ステータス` / `paymentStatus` | `rosterPaymentStatus` | `receipt` 未打刻時の事前支払済判定 |

### 3.2 スキャン記録シート（`checkIn` / `receipt`）
| 列 | 項目名 | 用途 |
| :---: | :--- | :--- |
| A列 | `Timestamp` | 打刻日時（JST `HH:mm:ss` で表示） |
| B列 | `Scanned Text` | 読み取った参加ID（`participants` と突合） |
| C列 | `ScanMode` | `checkIn` または `receipt` |

---

## 4. ステータス識別仕様

1. **参加状況（`checkIn`）**
   - `checkIn` シートに打刻あり → **「✅ 参加済 (checkIn)」＋ 打刻時刻（青バッジ）**
   - 打刻なし → **「⏳ 未受付」（オレンジバッジ）**
2. **支払状況（`receipt` / 名簿）**
   - `receipt` シートに打刻あり → **「💰 支払済 (receipt)」＋ 打刻時刻（緑バッジ）**
   - `receipt` 打刻なし かつ 名簿の支払ステータスに `済 / 支払済 / 領収済 / 決済済 / 無料 / 招待` を含む → **「💳 事前支払済」（水色バッジ）**
   - 上記以外 → **「❗ 未払い」（ローズバッジ）**
3. **参加済・未払いアラート**
   - `checkIn` 済かつ未払いの参加者を **「⚠️ 参加済・未払い」** サマリーカードで自動カウントし、ワンクリックで抽出可能。
4. **画面相互切替（`index.html` ⇔ `Monitor.html`）**
   - ヘッダー右上のボタン（スキャナー側「📊 コンソール」／コンソール側「📷 スキャナー」）により、`ScriptApp.getService().getUrl()` と `target="_top"` を用いて同一タブで相互に切り替え可能。

---

## 5. ディレクトリ構成

```text
Premium_QR_Monitor_v01/
├── Code.gs                        # バックエンド GAS（名簿・打刻マップ取得 / V8規約準拠）
├── Monitor.html                   # リアルタイムコンソール UI（カード/テーブル切替・5秒自動同期）
├── appsscript.json                # GAS マニフェスト（MYSELF / USER_ACCESSING）
├── System_Specification.md        # 本仕様書
├── 操作手順書.md                  # ユーザーマニュアル
└── セキュリティ監査チェックリスト.md # セキュリティ監査チェックリスト ＆ 監査ログ
```
