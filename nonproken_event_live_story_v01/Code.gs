/**
 * ====================================================================
 * ノンプロ研 イベントサポートツール - リアルタイムまとめ＆思考ストーリー (Code.gs)
 * ====================================================================
 *
 * 【目的】
 * ・本番受付アプリ（Premium_QR_Scanner_v03）とは完全に分離した独立閲覧用GAS Webアプリ
 * ・これまでのAIとのやり取り・思考ストーリーを時系列で見える化
 * ・仕様変更点（Slack→Email、fieldList拡張、セルフチェックイン等）は「最終版」を明示して誤認を防止
 * ・今夜の #1 キックオフ（ライブ開発）の進捗を、スプレッドシート更新のみでリアルタイム配信
 *
 * 【セキュリティ設計】
 * ・個人情報（実名・メールアドレス・本番シートID・トークン）は一切保持・配信しない
 * ・GAS V8標準規約（const/let、console.log、アロー関数、末尾セミコロン）完全準拠
 */

const STORY_SHEET_NAME = 'storyTimeline';
const CHANGE_SHEET_NAME = 'changeHighlights';
const FIELD_SHEET_NAME = 'finalFieldList';

/**
 * Webアプリ初期表示（ログイン不要・公開ビューアー）
 * @returns {GoogleAppsScript.HTML.HtmlOutput}
 */
function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setTitle('ノンプロ研 イベントサポートツール｜思考ストーリー＆最新仕様ライブ');
}

/**
 * スプレッドシート起動時にライブ更新用メニューを追加する
 */
function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('📡 ライブまとめ')
    .addItem('① 初期データ（思考ストーリー＆最新仕様）を自動生成', 'initializeLiveStorySheets')
    .addItem('② ライブ開発ログを1件追記する', 'promptAddLiveLog')
    .addToUi();
}

/**
 * クライアント画面（15秒ポーリング）から呼び出されるデータ一括取得API
 * シートが未作成の場合は自動的に初期データを生成して返す
 * @returns {Object} まとめデータ一式
 */
function getLiveSummaryData() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    if (!ss) {
      return { success: false, error: 'スプレッドシートが見つかりません。' };
    }

    // 初回アクセス時にシートがなければ自動セットアップ
    if (!ss.getSheetByName(STORY_SHEET_NAME) || !ss.getSheetByName(CHANGE_SHEET_NAME) || !ss.getSheetByName(FIELD_SHEET_NAME)) {
      setupInitialSheets_(ss, false);
    }

    const stories = readTableRows_(ss.getSheetByName(STORY_SHEET_NAME));
    const changes = readTableRows_(ss.getSheetByName(CHANGE_SHEET_NAME));
    const fields = readTableRows_(ss.getSheetByName(FIELD_SHEET_NAME));

    return {
      success: true,
      updatedAt: Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm:ss'),
      stories: stories,
      changes: changes,
      fields: fields
    };
  } catch (error) {
    console.error(`getLiveSummaryData error: ${error.message || error}`, error);
    return {
      success: false,
      error: error.message || String(error)
    };
  }
}

/**
 * メニューから手動で初期シート・データを生成/リセットする
 */
function initializeLiveStorySheets() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const confirm = ui.alert(
    '初期データの生成',
    '思考ストーリー・重要変更点・最新fieldListのシートを初期データで作成（または更新）します。\nよろしいですか？',
    ui.ButtonSet.YES_NO
  );
  if (confirm !== ui.Button.YES) return;

  setupInitialSheets_(ss, true);
  ui.alert('完了', 'ライブまとめ用の3シートを生成しました！このままWebアプリとしてデプロイできます。', ui.ButtonSet.OK);
}

/**
 * メニューから今夜のライブ開発ログを手軽に1行追記する
 */
function promptAddLiveLog() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss.getSheetByName(STORY_SHEET_NAME)) {
    setupInitialSheets_(ss, false);
  }

  const titleRes = ui.prompt('ライブ更新の追記（1/2）', '見出し（例：【Step1】未払者一覧画面を作成）を入力してください。', ui.ButtonSet.OK_CANCEL);
  if (titleRes.getSelectedButton() !== ui.Button.OK) return;
  const title = titleRes.getResponseText().trim();
  if (!title) return;

  const detailRes = ui.prompt('ライブ更新の追記（2/2）', '詳細・決定事項を入力してください。', ui.ButtonSet.OK_CANCEL);
  if (detailRes.getSelectedButton() !== ui.Button.OK) return;
  const detail = detailRes.getResponseText().trim();

  const sheet = ss.getSheetByName(STORY_SHEET_NAME);
  const nowStr = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'MM/dd HH:mm');
  const nextNo = sheet.getLastRow();
  sheet.appendRow([
    nextNo,
    nowStr,
    'Phase2 ライブ開発',
    'ライブ更新',
    title,
    detail,
    '参加者からの要望・ライブ開発による最新反映'
  ]);
  SpreadsheetApp.flush();
  ui.alert('追記完了', '15秒以内に参加者のPC・スマホ画面へ自動反映されます！', ui.ButtonSet.OK);
}

/**
 * シートの全行をオブジェクト配列として読み込むヘルパー
 */
function readTableRows_(sheet) {
  if (!sheet) return [];
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow <= 1 || lastCol === 0) return [];

  const values = sheet.getRange(1, 1, lastRow, lastCol).getValues();
  const headers = values[0].map(h => String(h || '').trim());
  const rows = [];

  for (let r = 1; r < values.length; r++) {
    const obj = {};
    let hasAny = false;
    for (let c = 0; c < headers.length; c++) {
      const key = headers[c];
      if (!key) continue;
      const val = values[r][c] !== undefined && values[r][c] !== null ? String(values[r][c]).trim() : '';
      if (val) hasAny = true;
      obj[key] = val;
    }
    if (hasAny) {
      rows.push(obj);
    }
  }
  return rows;
}

/**
 * 初回用の3シートとこれまでの思考ストーリー・確定仕様データを構築する
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @param {boolean} overwrite 既存シートを上書きするか
 */
function setupInitialSheets_(ss, overwrite) {
  // 1. 重要変更点（最終版誤認防止ガイド）
  const changeRows = [
    ['category', 'beforeSpec', 'finalSpec', 'reason'],
    [
      '参加証の送付手段',
      'Slack DM（files:write 等）で参加証PNGを送付予定',
      'Email配信が標準（settings!sendAttendantQr = Email で自動切替・Slackも切替可能）',
      'Slack Appのスコープ追加申請がワークスペース制限により保留となったため、確実に届くEmailへ切替。'
    ],
    [
      'participants シート列構成',
      '全14列（M列: qrCodeUrl / N列: qrお知らせ）',
      '全15列（E列に Email を追加、N列: qrCodeUrl、O列: qrお知らせ）',
      'Email配信への切り替えに伴い、E列にメールアドレス列を挿入。'
    ],
    [
      '当日受付の運用体制',
      '受付スタッフ2名でチェックインと集金を分担',
      'Chromebook無人セルフチェックイン（青）＋ 受付担当1名が集金確認（緑）に専念',
      'スタッフ1名体制でも行列を作らずスムーズに集金フォローまで回すため。'
    ],
    [
      'QRを持たない参加者対応',
      '受付スタッフがPCで検索・代行入力',
      '壁貼りQR（?view=lookup）から参加者自身がスマホで参加ID・QRコードを照会',
      '個人情報保護のため名簿一覧は出さず、完全一致した本人のIDと大きく表示したsuffix番号・QRのみ提示。'
    ],
    [
      'QRスキャナー UI',
      '1シート（checkIn）出力・単色・カメラのみ',
      'checkIn（青）/ receipt（緑）のモード別シート分離＆色分け、AF、3秒3行名簿表示、下部suffix手入力対応',
      '2台端末同時進行時の取り違え防止と、QR提示不可時の即時手入力を実現。'
    ]
  ];

  // 2. 最終確定 fieldList（participants A〜R列）
  const fieldRows = [
    ['no', 'col', 'label', 'fieldName', 'note'],
    ['1', 'A', '参加ID（QR値）', 'participantId', '例: T261219-591（Prefix＋Suffix）'],
    ['2', 'B', '氏名（またはハンドル名）', 'name', '申込者名'],
    ['3', 'C', 'Slack表示名', 'slackName', 'カード表示・スキャン時2行目に大きく表示'],
    ['4', 'D', 'SlackユーザーID', 'slackUserId', '将来Slack連携復活時のDM宛先'],
    ['5', 'E', 'Email', 'email', '【最終版で追加】参加証メール・領収メール宛先'],
    ['6', 'F', '参加区分', 'category', '一般 / 一般+懇親会 / スタッフ 等'],
    ['7', 'G', '参加費（予定額）', 'feeAmount', '数値（例: 4000）'],
    ['8', 'H', '申込ステータス', 'registrationStatus', '参加予定 / キャンセル（自動スキップ対象）'],
    ['9', 'I', 'チェックイン日時', 'checkedInAt', 'checkInシートから自動参照'],
    ['10', 'J', '支払方法', 'paymentMethod', '現金 / PayPay'],
    ['11', 'K', '支払ステータス', 'paymentStatus', '未払 / PayPay送金済 / PayPay受領済 / 現金領収済'],
    ['12', 'L', '支払記録日時', 'paidAt', 'receiptシートから自動参照'],
    ['13', 'M', '備考', 'note', '運営メモ'],
    ['14', 'N', 'CheckInQrCode画像URL', 'qrCodeUrl', '【最終版: N列】Drive保存の入場証PNG URL'],
    ['15', 'O', 'CheckInQrお知らせ日時', 'qrAnounce', '【最終版: O列】送信完了タイムスタンプ（空欄=未送付）'],
    ['16', 'P', '登壇順', 'orderOfAppearances', '【追加: P列】登壇順（Step2 登壇管理用）'],
    ['17', 'Q', '登壇資料URL', 'PresentationUrl', '【追加: Q列】登壇資料URL（Step2 登壇管理用）'],
    ['18', 'R', '登壇資料リンク', 'PresentationAddress', '【追加: R列】登壇資料リンク（Step2 登壇管理用）']
  ];

  // 3. 思考ストーリー（時系列）
  const storyRows = [
    ['step', 'time', 'phase', 'badge', 'title', 'summary', 'decisionNote'],
    ['1', '12/09 12:05', 'Phase1 基盤検討', '初期検討', '要件定義と想定外（例外）への備え', 'Googleドキュメントの要件をベースに、二重スキャン防止・QR忘れ対応・複数端末の排他制御・支払ステータス4段階化を整理。', '現場で絶対に止まらない設計を最優先にする方針を決定。'],
    ['2', '12/09 14:02', 'Phase1 基盤検討', '実装完了', '実績ある Premium QR Scanner をベースに v03 を構築', '放課後子ども教室で実績のあるデータ保護キュー＆LockService排他制御を継承し、AF・名簿3秒3行表示・重複防止・checkIn/receiptシート分離を実装。', '1つのシートに混ぜず、checkInとreceiptを別シート・別モードで同時進行させる設計を採用。'],
    ['3', '12/09 19:21', 'Phase1 基盤検討', '実装完了', 'settings シート設計＆Slack API調査', 'eventName・qrPrefix・memberStatus・category・eventFee・scanModeをsettingsシートに集約。Slack APIは既存Appへの権限追加（承認制）を確認。', 'コードに固定値を持たず、settingsシートとスクリプトプロパティに分離。'],
    ['4', '12/11 00:34', 'Phase1 入場証生成', '実装完了', 'Googleスライド1枚テンプレートで入場証PNG自動生成', 'シートのGIF書出より高画質・安定する「Googleスライド1枚テンプレート＋Slides Thumbnail API（PNG）」を採用。Drive非公開保存しURLを記録。', 'HTTP 403はApps Scriptの「Google Slides API」サービス追加で解消。'],
    ['5', '12/12 11:27', 'Phase1 企画・図解', '実装完了', 'イベント告知メモ＆東京BT2026会場挿絵の作成', '12/14キックオフのタイムスケジュール整理と、カオマンガイ食堂（コンクリート壁・白いガーデンチェア・冬服）の受付シーン挿絵を作成。', '非エンジニアにも一目で伝わるビジュアル資産を整備。'],
    ['6', '12/13 12:13', 'Phase1 スキャナー改善', '実装完了', '2台端末の誤操作防止：青/緑色分け＆suffix手入力', 'checkIn＝青・receipt＝グリーンに画面全体を色分け。さらにカメラ画面下部へsuffix番号手入力欄（スマホ数字テンキー自動起動）を搭載。', '現場で端末の役割を色で瞬時に見分けられるUIに進化。'],
    ['7', '12/14 00:16', 'Phase1 送付切替', '方針変更', '【重要変更】Slack DMから Email 配信へ切り替え', 'Slack Appの権限追加エラーを受け、settings!sendAttendantQr = Email でメール送付（MailApp）へ切替。participants E列にEmailを追加。', '将来Slackが使えるようになったらsettingsの値をSlackに戻すだけで切替可能。'],
    ['8', '12/14 10:01', 'Phase2 キックオフ', '実装完了', '#1 キックオフ資料＆最新インフォグラフィック作成', 'Step1（受付・集金・参加状況）とStep2（登壇順抽選・現在/次の登壇者）を整理したインフォグラフィックv2とキックオフ資料を公開。', 'Antigravity Appを使った参加型バイブコーディングでPhase3へ進む体制を確立。'],
    ['9', '12/14 10:21', 'Phase2 運用最適化', '方針変更', '【重要変更】受付1名体制：無人Chromebook＋参加ID自己照会画面（?view=lookup）', '入口Chromebookで参加者自身がQRスキャンし、1名の受付担当が集金に専念。QR忘れ時は壁貼りQR（?view=lookup）から本人のみ照会（suffixを大きく表示）。', '個人情報保護（一覧非公開）と少人数運営の両立を実現。'],
    ['10', '12/14 12:03', 'Phase2 ライブ共有', 'ライブ更新', '本リアルタイムまとめ画面（思考ストーリー＆最終仕様ビューアー）を公開', '本番スキャナーと分離した独立GASとして構築。15秒ごとの自動更新で今夜のライブ開発進捗を手元のPC・スマホへ配信。', '過去の案と混同しないよう、上部に「最終版ガイド」を常時表示。']
  ];

  writeSheetData_(ss, CHANGE_SHEET_NAME, changeRows, overwrite);
  writeSheetData_(ss, FIELD_SHEET_NAME, fieldRows, overwrite);
  writeSheetData_(ss, STORY_SHEET_NAME, storyRows, overwrite);
}

/**
 * 指定シートへ2次元配列を書き込むヘルパー
 */
function writeSheetData_(ss, sheetName, rows, overwrite) {
  let sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
  } else if (!overwrite && sheet.getLastRow() > 0) {
    return;
  } else {
    sheet.clearContents();
  }
  sheet.getRange(1, 1, rows.length, rows[0].length).setValues(rows);
  sheet.getRange(1, 1, 1, rows[0].length).setFontWeight('bold');
  SpreadsheetApp.flush();
}
