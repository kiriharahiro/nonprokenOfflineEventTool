/**
 * ====================================================================
 * ノンプロ研オフラインイベント受付システム v05 - バックエンドスクリプト (Code.gs)
 * ====================================================================
 *
 * 【主な機能】
 * ・設定表シートから ScanMode プルダウン選択肢を動的取得
 * ・選択した ScanMode ごとに専用シート（checkIn / receipt）へ分離出力
 * ・名簿データシートを一括取得し、読取時の即時3行表示に対応
 * ・各モードシートの右端列（C列）へ ScanMode を出力
 * ・同一 ScanMode シート内での重複スキャンをサーバー側でも完全防止
 * ・LockServiceによる同時書き込み排他制御でデータ欠落ゼロ
 * ・GAS V8ランタイム標準規約（const/let、console.log、アロー関数、末尾セミコロン）完全準拠
 */

const SETTINGS_SHEET_NAMES = ['settings', '設定表'];
const ROSTER_SHEET_NAMES = ['participants', '名簿データ'];
const DEFAULT_SCAN_MODES = ['checkIn', 'receipt'];

/**
 * Webアプリ初期表示
 * @returns {GoogleAppsScript.HTML.HtmlOutput}
 */
function doGet(e) {
  if (e && e.parameter && e.parameter.api === 'scan') {
    const result = onScan(
      e.parameter.text || '',
      e.parameter.clientTimestamp || '',
      e.parameter.uuid || '',
      e.parameter.scanMode || '',
      e.parameter.paymentMethod || ''
    );
    return ContentService.createTextOutput(JSON.stringify(result))
      .setMimeType(ContentService.MimeType.JSON);
  }
  if (e && e.parameter && (e.parameter.view === 'monitor' || e.parameter.view === 'stage' || e.parameter.view === 'admin')) {
    const template = HtmlService.createTemplateFromFile('Monitor');
    template.initialView = String(e.parameter.view || 'monitor');
    return template.evaluate()
      .addMetaTag('viewport', 'width=device-width, initial-scale=1')
      .setTitle('ノンプロ研 リアルタイムコンソール＆登壇進行 v05')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }
  if (e && e.parameter && e.parameter.view === 'lookup') {
    return HtmlService.createHtmlOutputFromFile('lookup')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no')
      .setTitle('参加ID・QRコード照会');
  }
  return HtmlService.createHtmlOutputFromFile('index')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no')
    .setTitle('ノンプロ研オフラインイベント受付システム v05');
}

/**
 * 初期起動時および再読込時に必要なデータを一括取得する
 * （ScanMode一覧・モード別本日件数・名簿データマップ・既読キー一覧）
 * @returns {Object} 初期データオブジェクト
 */
function getInitialData() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    if (!ss) {
      return {
        success: false,
        error: 'スプレッドシートが見つかりません。スクリプトがスプレッドシートにバインドされているか確認してください。',
        todayCountsByMode: {},
        scanModes: DEFAULT_SCAN_MODES,
        qrPrefix: '',
        rosterMap: {},
        rosterCount: 0,
        scannedKeys: []
      };
    }

    const scanModes = getScanModes_(ss);
    const qrPrefix = getQrPrefix_(ss);
    const paymentConfig = getPaymentMethodConfig_(ss);
    const rosterResult = getRosterMap_(ss);
    const baseUrl = getScannerWebAppUrl_();
    const monitorUrl = baseUrl ? `${baseUrl}?view=monitor` : '';
    const todayCountsByMode = {};
    const scannedKeySet = new Set();

    // 各 ScanMode に対応するシートから本日件数と既読キーを取得
    scanModes.forEach((mode) => {
      const modeSheet = findSheetCaseInsensitive_(ss, mode);
      todayCountsByMode[mode] = getTodayCount_(modeSheet);
      const keys = getScannedKeysForSheet_(modeSheet, mode);
      keys.forEach(k => scannedKeySet.add(k));
    });

    return {
      success: true,
      todayCountsByMode: todayCountsByMode,
      scanModes: scanModes,
      qrPrefix: qrPrefix,
      paymentMethodCaptureMode: paymentConfig.captureMode,
      paymentMethods: paymentConfig.methods,
      rosterMap: rosterResult.map,
      rosterCount: rosterResult.count,
      scannedKeys: Array.from(scannedKeySet),
      webAppUrl: baseUrl,
      monitorUrl: monitorUrl
    };
  } catch (error) {
    console.error(`getInitialData error: ${error.message || error}`, error);
    return {
      success: false,
      error: error.message || String(error),
      todayCountsByMode: {},
      scanModes: DEFAULT_SCAN_MODES,
      qrPrefix: '',
      paymentMethodCaptureMode: 'receipt',
      paymentMethods: ['現金', 'PayPay'],
      rosterMap: {},
      rosterCount: 0,
      scannedKeys: [],
      webAppUrl: '',
      monitorUrl: ''
    };
  }
}

/**
 * 現在の Web アプリ公開 URL を取得する
 * @returns {string}
 */
function getScannerWebAppUrl_() {
  try {
    return String(ScriptApp.getService().getUrl() || '').trim();
  } catch (e) {
    return '';
  }
}

/**
 * QRスキャンデータの記録処理（ScanMode別シート出力・排他ロック・重複チェック付き）
 * @param {string} text 読み取ったQRコードの文字列
 * @param {string} [clientTimestamp] クライアント側の読取日時（ISO文字列）
 * @param {string} [uuid] クライアント側で発行した送信識別ID
 * @param {string} [scanMode] 選択中の ScanMode（出力先シート名として使用）
 * @param {string} [paymentMethod] 選択された支払方法（現金 / PayPay 等）
 * @returns {Object} 処理結果
 */
function onScan(text, clientTimestamp, uuid, scanMode, paymentMethod) {
  const lock = LockService.getScriptLock();
  try {
    // 最大20秒間ロック取得を待機し、複数端末の同時書き込み競合を防止
    const hasLock = lock.tryLock(20000);
    if (!hasLock) {
      throw new Error('サーバーが混雑しています。しばらく待ってから再試行してください。');
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    if (!ss) {
      throw new Error('スプレッドシートが見つかりません。スクリプトがスプレッドシートにバインドされているか確認してください。');
    }

    const cleanText = String(text || '').trim();
    const cleanMode = String(scanMode || DEFAULT_SCAN_MODES[0]).trim();
    const cleanPaymentMethod = String(paymentMethod || '').trim();
    if (!cleanText) {
      throw new Error('読み取りデータが空です。');
    }

    // ScanMode と同名の出力先シートを取得（大文字小文字の違いを吸収、無ければ自動作成）
    let sheet = findSheetCaseInsensitive_(ss, cleanMode);
    if (!sheet) {
      try {
        sheet = ss.insertSheet(cleanMode);
        sheet.getRange(1, 1, 1, 3).setValues([['Timestamp', 'Scanned Text', 'ScanMode']]);
      } catch (insertError) {
        throw new Error(`シート "${cleanMode}" の作成に失敗しました: ${insertError.message}`);
      }
    }

    // 1回のシート読込でヘッダー・重複キー・当日件数・A〜C列の最終データ行をまとめて取得
    // ※D列のARRAYFORMULAによりappendRowが最下部に追記されるのを防ぐため、A〜C列基準で次の行を算出する
    const lastRow = sheet.getLastRow();
    const targetKey = makeDuplicateKey_(cleanMode, cleanText);
    const existingKeys = new Set();
    let todayCount = 0;
    let lastDataRow = 1; // 1行目はヘッダー
    const todayStart = new Date().setHours(0, 0, 0, 0);

    if (lastRow === 0) {
      sheet.getRange(1, 1, 1, 3).setValues([['Timestamp', 'Scanned Text', 'ScanMode']]);
    } else {
      const sheetValues = sheet.getRange(1, 1, lastRow, 3).getValues();
      const headerC1 = String(sheetValues[0][2] || '').trim();
      if (!headerC1) {
        sheet.getRange(1, 3).setValue('ScanMode');
      }

      for (let i = 1; i < sheetValues.length; i++) {
        const rawDate = sheetValues[i][0];
        const textVal = String(sheetValues[i][1] || '').trim();
        const modeVal = String(sheetValues[i][2] || '').trim();
        if (rawDate !== '' || textVal !== '' || modeVal !== '') {
          lastDataRow = i + 1;
        }
        if (textVal) {
          existingKeys.add(makeDuplicateKey_(cleanMode, textVal));
        }
        if (rawDate) {
          const rowDate = new Date(rawDate).setHours(0, 0, 0, 0);
          if (rowDate === todayStart) {
            todayCount++;
          }
        }
      }
    }

    if (existingKeys.has(targetKey)) {
      return {
        success: true,
        duplicate: true,
        uuid: uuid || null,
        scanMode: cleanMode,
        duplicateKey: targetKey,
        totalToday: todayCount,
        lastScan: Utilities.formatDate(new Date(), 'Asia/Tokyo', 'HH:mm:ss'),
        message: `シート「${sheet.getName()}」に既にスキャン済みのデータです`
      };
    }

    // クライアント側の読取時刻が有効であれば優先採用（遅延・オフライン再送時の時刻ズレ防止）
    let recordDate = new Date();
    if (clientTimestamp) {
      const parsedDate = new Date(clientTimestamp);
      if (!isNaN(parsedDate.getTime())) {
        recordDate = parsedDate;
      }
    }

    // A〜C列の最終データ行のすぐ次の行へ詰めて書き込む（D列のARRAYFORMULAの影響を回避）
    const nextRow = lastDataRow + 1;
    sheet.getRange(nextRow, 1, 1, 3).setValues([[recordDate, cleanText, cleanMode]]);

    // 支払方法が渡された場合は、D列(ARRAYFORMULA)を避けてE列へ記録し、participantsのJ列も更新
    if (cleanPaymentMethod) {
      const headerE1 = String(sheet.getRange(1, 5).getValue() || '').trim();
      if (!headerE1) {
        sheet.getRange(1, 5).setValue('PaymentMethod');
      }
      sheet.getRange(nextRow, 5).setValue(cleanPaymentMethod);
      updateParticipantPaymentMethod_(ss, cleanText, cleanPaymentMethod);
    }

    const recordDay = new Date(recordDate).setHours(0, 0, 0, 0);
    if (recordDay === todayStart) {
      todayCount++;
    }

    return {
      success: true,
      duplicate: false,
      uuid: uuid || null,
      scanMode: cleanMode,
      paymentMethod: cleanPaymentMethod,
      sheetName: sheet.getName(),
      duplicateKey: targetKey,
      totalToday: todayCount,
      lastScan: Utilities.formatDate(recordDate, 'Asia/Tokyo', 'HH:mm:ss')
    };
  } catch (error) {
    console.error(`onScan error: ${error.message || error}`, error);
    return {
      success: false,
      duplicate: false,
      uuid: uuid || null,
      error: error.message || String(error)
    };
  } finally {
    try {
      lock.releaseLock();
    } catch (releaseErr) {
      // ロック未取得時の解放エラーは無視
    }
  }
}

/**
 * 大文字・小文字を区別せずにシートを検索する（CheckIn / checkIn の衝突を防止）
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @param {string} targetName
 * @returns {GoogleAppsScript.Spreadsheet.Sheet|null}
 */
function findSheetCaseInsensitive_(ss, targetName) {
  const normalizedTarget = String(targetName || '').trim().toLowerCase();
  if (!normalizedTarget) return null;

  const exact = ss.getSheetByName(targetName);
  if (exact) return exact;

  const sheets = ss.getSheets();
  for (let i = 0; i < sheets.length; i++) {
    if (sheets[i].getName().trim().toLowerCase() === normalizedTarget) {
      return sheets[i];
    }
  }
  return null;
}

/**
 * 候補名のリストから最初に見つかったシートを返す（大文字・小文字を区別しない）
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @param {string[]} candidateNames
 * @returns {GoogleAppsScript.Spreadsheet.Sheet|null}
 */
function findFirstSheet_(ss, candidateNames) {
  for (let i = 0; i < candidateNames.length; i++) {
    const found = findSheetCaseInsensitive_(ss, candidateNames[i]);
    if (found) return found;
  }
  return null;
}

/**
 * settings（または設定表）シートから ScanMode の選択肢一覧を取得する
 * パターン1: fieldName 列（B列等）に「scanMode」がある行の、その右側の列（value / value2 ...）を取得
 * パターン2: 1行目のヘッダーに「ScanMode」がある列の2行目以降を取得（縦並び形式）
 * パターン3: A列に「ScanMode / スキャンモード」がある行の右側の列（カンマ区切り対応）を取得
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @returns {string[]} ScanMode の選択肢配列
 */
function getScanModes_(ss) {
  const sheet = findFirstSheet_(ss, SETTINGS_SHEET_NAMES);
  if (!sheet) {
    console.log(`設定シート（${SETTINGS_SHEET_NAMES.join(' / ')}）が見つからないためデフォルト値を使用します。`);
    return DEFAULT_SCAN_MODES;
  }

  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow === 0 || lastCol === 0) {
    return DEFAULT_SCAN_MODES;
  }

  const values = sheet.getRange(1, 1, lastRow, lastCol).getValues();
  const modes = [];
  const seen = new Set();

  const pushMode = (rawVal) => {
    const str = String(rawVal || '').trim();
    if (str && !seen.has(str)) {
      seen.add(str);
      modes.push(str);
    }
  };

  // パターン1: 1行目に「fieldName」列がある設定表（例: A=項目名, B=fieldName, C=value, D=value2...）
  let fieldNameColIndex = -1;
  for (let c = 0; c < values[0].length; c++) {
    const header = String(values[0][c] || '').trim().toLowerCase();
    if (header === 'fieldname' || header === 'field_name') {
      fieldNameColIndex = c;
      break;
    }
  }

  if (fieldNameColIndex !== -1) {
    for (let r = 1; r < values.length; r++) {
      const fieldVal = String(values[r][fieldNameColIndex] || '').trim().toLowerCase();
      if (fieldVal === 'scanmode' || fieldVal === 'scan_mode') {
        for (let c = fieldNameColIndex + 1; c < values[r].length; c++) {
          const cellVal = String(values[r][c] || '').trim();
          if (!cellVal) continue;
          cellVal.split(/[,、]/).forEach(part => pushMode(part));
        }
        break;
      }
    }
  }

  // パターン2: 1行目から「ScanMode」列を探す（縦並び形式）
  if (modes.length === 0) {
    let modeColIndex = -1;
    for (let c = 0; c < values[0].length; c++) {
      const header = String(values[0][c] || '').trim().toLowerCase();
      if (header === 'scanmode' || header === 'scan mode' || header === 'スキャンモード') {
        modeColIndex = c;
        break;
      }
    }

    if (modeColIndex !== -1) {
      for (let r = 1; r < values.length; r++) {
        pushMode(values[r][modeColIndex]);
      }
    }
  }

  // パターン3: A列から「ScanMode / スキャンモード」行を探す（横並び・カンマ区切り対応）
  if (modes.length === 0) {
    for (let r = 0; r < values.length; r++) {
      const label = String(values[r][0] || '').trim().toLowerCase();
      if (label === 'scanmode' || label === 'scan mode' || label === 'スキャンモード') {
        // B列が fieldName（'scanmode'）の場合は C列以降から取得
        const firstNext = String(values[r][1] || '').trim().toLowerCase();
        const startCol = (firstNext === 'scanmode' || firstNext === 'scan_mode') ? 2 : 1;
        for (let c = startCol; c < values[r].length; c++) {
          const cellVal = String(values[r][c] || '').trim();
          if (!cellVal) continue;
          cellVal.split(/[,、]/).forEach(part => pushMode(part));
        }
        break;
      }
    }
  }

  return modes.length > 0 ? modes : DEFAULT_SCAN_MODES;
}

/**
 * settings（または設定表）シートから QRコードヘッダー（qrPrefix）を取得する
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @returns {string} QRコードのPrefix文字列（未設定時は空文字）
 */
function getQrPrefix_(ss) {
  const sheet = findFirstSheet_(ss, SETTINGS_SHEET_NAMES);
  if (!sheet) return '';

  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow === 0 || lastCol === 0) return '';

  const values = sheet.getRange(1, 1, lastRow, lastCol).getValues();

  // パターン1: 1行目に「fieldName」列がある設定表（例: B列=qrPrefix, C列=TBT261219-）
  let fieldNameColIndex = -1;
  for (let c = 0; c < values[0].length; c++) {
    const header = String(values[0][c] || '').trim().toLowerCase();
    if (header === 'fieldname' || header === 'field_name') {
      fieldNameColIndex = c;
      break;
    }
  }

  if (fieldNameColIndex !== -1) {
    for (let r = 1; r < values.length; r++) {
      const fieldVal = String(values[r][fieldNameColIndex] || '').trim().toLowerCase();
      if (fieldVal === 'qrprefix' || fieldVal === 'qr_prefix') {
        if (fieldNameColIndex + 1 < values[r].length) {
          return String(values[r][fieldNameColIndex + 1] || '').trim();
        }
      }
    }
  }

  // パターン2: A列に「QRコードヘッダー / qrPrefix」がある行の右隣の値を取得
  for (let r = 0; r < values.length; r++) {
    const label = String(values[r][0] || '').trim().toLowerCase();
    if (label === 'qrprefix' || label === 'qr_prefix' || label === 'qrコードヘッダー') {
      const firstNext = String(values[r][1] || '').trim().toLowerCase();
      const valueCol = (firstNext === 'qrprefix' || firstNext === 'qr_prefix') ? 2 : 1;
      if (valueCol < values[r].length) {
        return String(values[r][valueCol] || '').trim();
      }
    }
  }

  return '';
}

/**
 * participants（または名簿データ）シートから QRコード内容 → { qr, nickname, option1 } のマップを生成する
 * ・2行目（nickname）: Slack表示名を優先し、空の場合は氏名（またはハンドル名）を使用
 * ・3行目（option1） : 参加区分と支払ステータスを「 / 」で結合（旧「オプション1」列にも対応）
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @returns {{ map: Object, count: number }}
 */
function getRosterMap_(ss) {
  const sheet = findFirstSheet_(ss, ROSTER_SHEET_NAMES);
  if (!sheet) {
    console.log(`名簿シート（${ROSTER_SHEET_NAMES.join(' / ')}）が見つかりません。`);
    return { map: {}, count: 0 };
  }

  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow <= 1 || lastCol === 0) {
    return { map: {}, count: 0 };
  }

  const values = sheet.getRange(1, 1, lastRow, lastCol).getValues();
  const headers = values[0].map(h => String(h || '').trim());

  const findCol = (candidates, fallbackIndex) => {
    for (let i = 0; i < headers.length; i++) {
      const normalized = headers[i].toLowerCase();
      if (candidates.some(cand => normalized === cand.toLowerCase())) {
        return i;
      }
    }
    return fallbackIndex;
  };

  const qrCol = findCol(['参加ID（QR値）', '参加ID(QR値)', 'QRコード内容', 'QRコード', 'QR', '参加ID', 'participantId', 'ID'], 0);
  const slackNameCol = findCol(['Slack表示名', 'slackName', 'ニックネーム', 'nickname'], -1);
  const nameCol = findCol(['申込氏名', '氏名（またはハンドル名）', '氏名(またはハンドル名)', '氏名', '名前', 'name'], 1);
  const categoryCol = findCol(['参加区分', 'category', '区分'], -1);
  const feeCol = findCol(['参加費', '参加費（予定額）', '参加費(予定額)', 'feeAmount'], -1);
  const paymentMethodCol = findCol(['支払方法', 'paymentMethod'], -1);
  const paymentStatusCol = findCol(['支払ステータス', 'paymentStatus'], -1);
  const legacyOption1Col = findCol(['オプション1', 'オプション１', 'option1'], -1);

  const getCellStr = (row, colIndex) => {
    if (colIndex < 0 || colIndex >= row.length || row[colIndex] === undefined || row[colIndex] === null) {
      return '';
    }
    return String(row[colIndex]).trim();
  };

  const map = {};
  let count = 0;

  for (let r = 1; r < values.length; r++) {
    const row = values[r];
    const qrVal = getCellStr(row, qrCol);
    if (!qrVal) continue;

    // 2行目：Slack表示名（空なら氏名・ハンドル名）
    const slackNameVal = getCellStr(row, slackNameCol);
    const nameVal = getCellStr(row, nameCol);
    const displayNickname = slackNameVal || nameVal;

    // 3行目：参加区分＋参加費＋支払方法＋支払ステータス
    const categoryVal = getCellStr(row, categoryCol);
    const feeVal = getCellStr(row, feeCol);
    const payMethodVal = getCellStr(row, paymentMethodCol);
    const paymentStatusVal = getCellStr(row, paymentStatusCol);
    let displayOption1 = '';
    if (categoryVal || feeVal || payMethodVal || paymentStatusVal) {
      const feeLabel = feeVal ? (String(feeVal).indexOf('円') !== -1 ? feeVal : `${feeVal}円`) : '';
      displayOption1 = [categoryVal, feeLabel, payMethodVal, paymentStatusVal].filter(Boolean).join(' / ');
    } else if (legacyOption1Col !== -1) {
      displayOption1 = getCellStr(row, legacyOption1Col);
    }

    map[qrVal] = {
      qr: qrVal,
      nickname: displayNickname,
      option1: displayOption1
    };
    count++;
  }

  return { map: map, count: count };
}

/**
 * 指定モードシートのB列（Scanned Text）から既読キー一覧を取得する
 * @param {GoogleAppsScript.Spreadsheet.Sheet|null} sheet
 * @param {string} scanMode
 * @returns {string[]} 重複チェック用キー配列
 */
function getScannedKeysForSheet_(sheet, scanMode) {
  if (!sheet) return [];
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return [];

  // B列のみを一括取得して高速化
  const textValues = sheet.getRange(2, 2, lastRow - 1, 1).getValues();
  const keySet = new Set();

  for (let i = 0; i < textValues.length; i++) {
    const textVal = String(textValues[i][0] || '').trim();
    if (!textVal) continue;
    keySet.add(makeDuplicateKey_(scanMode, textVal));
  }

  return Array.from(keySet);
}

/**
 * 重複チェック用の複合キーを生成する（ScanMode × QRコード内容）
 * @param {string} scanMode
 * @param {string} text
 * @returns {string}
 */
function makeDuplicateKey_(scanMode, text) {
  return `${String(scanMode || '').trim()}||${String(text || '').trim()}`;
}

/**
 * 指定シートの本日のスキャン合計件数を集計する
 * @param {GoogleAppsScript.Spreadsheet.Sheet|null} sheet 対象シート
 * @returns {number} 本日の件数
 */
function getTodayCount_(sheet) {
  try {
    if (!sheet) return 0;

    const lastRow = sheet.getLastRow();
    if (lastRow <= 1) return 0;

    // A列の日時のみをピンポイント取得して高速化
    const dateValues = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
    const today = new Date().setHours(0, 0, 0, 0);
    let count = 0;

    for (let i = 0; i < dateValues.length; i++) {
      const rawVal = dateValues[i][0];
      if (!rawVal) continue;
      const rowDate = new Date(rawVal).setHours(0, 0, 0, 0);
      if (rowDate === today) {
        count++;
      }
    }
    return count;
  } catch (error) {
    console.error(`getTodayCount_ error: ${error.message || error}`, error);
    return 0;
  }
}

/**
 * 参加ID照会画面（lookup.html）の初期情報（イベント名）を返す
 * @returns {Object}
 */
function getLookupInitInfo() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    if (!ss) return { success: false, eventName: 'イベント受付' };
    const settingsSheet = findFirstSheet_(ss, SETTINGS_SHEET_NAMES);
    let eventName = 'イベント受付';
    if (settingsSheet && settingsSheet.getLastRow() >= 2) {
      const vals = settingsSheet.getRange(2, 2, settingsSheet.getLastRow() - 1, 2).getValues();
      for (let i = 0; i < vals.length; i++) {
        if (String(vals[i][0] || '').trim() === 'eventName') {
          eventName = String(vals[i][1] || '').trim() || eventName;
          break;
        }
      }
    }
    return { success: true, eventName: eventName };
  } catch (error) {
    console.error(`getLookupInitInfo error: ${error.message || error}`, error);
    return { success: false, eventName: 'イベント受付' };
  }
}

/**
 * 参加者自身の入力（メールアドレス / Slack表示名 / 氏名）から本人の参加IDのみを照会する
 * 個人情報保護のため一覧は返さず、完全一致（大文字小文字・空白無視）の1件のみ返却する
 * @param {string} rawQuery 入力されたメールアドレスまたは表示名・氏名
 * @returns {Object} 照会結果
 */
function lookupParticipantId(rawQuery) {
  try {
    const normalize = (val) => String(val || '').replace(/[\s\u3000]+/g, '').toLowerCase();
    const query = normalize(rawQuery);
    if (!query) {
      return { success: false, message: 'メールアドレス、Slack表示名、またはお名前を入力してください。' };
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    if (!ss) {
      return { success: false, message: 'スプレッドシートに接続できません。' };
    }

    const sheet = findFirstSheet_(ss, ROSTER_SHEET_NAMES);
    if (!sheet || sheet.getLastRow() <= 1) {
      return { success: false, message: '名簿データが見つかりません。' };
    }

    const values = sheet.getRange(1, 1, sheet.getLastRow(), sheet.getLastColumn()).getValues();
    const headers = values[0].map(h => String(h || '').trim());

    const findCol = (candidates, fallbackIndex) => {
      for (let i = 0; i < headers.length; i++) {
        const normalized = headers[i].toLowerCase();
        if (candidates.some(cand => normalized === cand.toLowerCase())) {
          return i;
        }
      }
      return fallbackIndex;
    };

    const qrCol = findCol(['参加ID（QR値）', '参加ID(QR値)', 'participantId', '参加ID'], 0);
    const nameCol = findCol(['申込氏名', '氏名（またはハンドル名）', '氏名(またはハンドル名)', 'name', '氏名'], 1);
    const slackNameCol = findCol(['Slack表示名', 'slackName'], 2);
    const iconCol = findCol(['アイコンアドレス', 'アイコン画像URL', 'iconUrl'], 3);
    const emailCol = findCol(['Email', 'email', 'メールアドレス'], 4);
    const categoryCol = findCol(['参加区分', 'category'], 5);
    const feeCol = findCol(['参加費', '参加費（予定額）', '参加費(予定額)', 'feeAmount'], 6);
    const regStatusCol = findCol(['申込状況', '申込ステータス', 'registrationStatus'], 7);

    const matches = [];
    for (let r = 1; r < values.length; r++) {
      const row = values[r];
      const pid = String(row[qrCol] || '').trim();
      if (!pid) continue;

      const regStatus = regStatusCol < row.length ? String(row[regStatusCol] || '').trim() : '';
      if (regStatus === 'キャンセル') continue;

      const nameVal = nameCol < row.length ? String(row[nameCol] || '').trim() : '';
      const slackNameVal = slackNameCol < row.length ? String(row[slackNameCol] || '').trim() : '';
      const rawIconUrl = iconCol < row.length ? String(row[iconCol] || '').trim() : '';
      const emailVal = emailCol < row.length ? String(row[emailCol] || '').trim() : '';

      const toThumbUrl = (url) => {
        if (!url) return '';
        if (url.indexOf('drive.google.com') !== -1) {
          const m = url.match(/\/d\/([a-zA-Z0-9_-]+)/) || url.match(/[?&]id=([a-zA-Z0-9_-]+)/);
          if (m && m[1]) return `https://drive.google.com/thumbnail?id=${m[1]}&sz=w400`;
        }
        return /^https?:\/\//i.test(url) ? url : '';
      };

      if (
        (emailVal && normalize(emailVal) === query) ||
        (slackNameVal && normalize(slackNameVal) === query) ||
        (nameVal && normalize(nameVal) === query)
      ) {
        matches.push({
          participantId: pid,
          displayName: slackNameVal || nameVal,
          iconUrl: toThumbUrl(rawIconUrl),
          category: categoryCol < row.length ? String(row[categoryCol] || '').trim() : '',
          feeAmount: feeCol < row.length ? String(row[feeCol] || '').trim() : ''
        });
      }
    }

    if (matches.length === 0) {
      return {
        success: false,
        message: '一致する参加者が見つかりませんでした。\n登録したメールアドレス、Slack表示名、またはお名前をご確認ください。'
      };
    }

    if (matches.length > 1) {
      return {
        success: false,
        message: '同じお名前の参加者が複数見つかりました。\nご本人確認のため「メールアドレス」で検索してください。'
      };
    }

    const qrPrefix = getQrPrefix_(ss);
    const matched = matches[0];
    let idPrefix = '';
    let idSuffix = matched.participantId;
    if (qrPrefix && matched.participantId.indexOf(qrPrefix) === 0) {
      idPrefix = qrPrefix;
      idSuffix = matched.participantId.slice(qrPrefix.length);
    } else {
      const dashIdx = matched.participantId.lastIndexOf('-');
      if (dashIdx !== -1) {
        idPrefix = matched.participantId.slice(0, dashIdx + 1);
        idSuffix = matched.participantId.slice(dashIdx + 1);
      }
    }
    matched.idPrefix = idPrefix;
    matched.idSuffix = idSuffix;

    return {
      success: true,
      participant: matched
    };
  } catch (error) {
    console.error(`lookupParticipantId error: ${error.message || error}`, error);
    return {
      success: false,
      message: '照会中にエラーが発生しました。受付スタッフにお声がけください。'
    };
  }
}

/**
 * settings シートから支払方法の取得モード（paymentMethodCaptureMode）と選択肢（paymentMethod）を取得する
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @returns {{ captureMode: string, methods: string[] }}
 */
function getPaymentMethodConfig_(ss) {
  const defaultConfig = { captureMode: 'receipt', methods: ['現金', 'PayPay'] };
  const sheet = findFirstSheet_(ss, SETTINGS_SHEET_NAMES);
  if (!sheet || sheet.getLastRow() <= 1 || sheet.getLastColumn() === 0) {
    return defaultConfig;
  }

  const values = sheet.getRange(1, 1, sheet.getLastRow(), sheet.getLastColumn()).getValues();
  let fieldNameCol = 1;
  for (let c = 0; c < values[0].length; c++) {
    const h = String(values[0][c] || '').trim().toLowerCase();
    if (h === 'fieldname' || h === 'field_name') {
      fieldNameCol = c;
      break;
    }
  }

  let captureMode = 'receipt';
  const methods = [];

  for (let r = 1; r < values.length; r++) {
    const key = String(values[r][fieldNameCol] || '').trim().toLowerCase();
    if (key === 'paymentmethodcapturemode' || key === 'payment_method_capture_mode') {
      const raw = String(values[r][fieldNameCol + 1] || '').trim();
      const low = raw.toLowerCase();
      if (low === 'しない' || low === 'なし' || low === 'none' || low === 'off' || low === 'false') {
        captureMode = 'none';
      } else if (raw) {
        captureMode = raw;
      }
    } else if (key === 'paymentmethod' || key === 'payment_method') {
      for (let c = fieldNameCol + 1; c < values[r].length; c++) {
        const val = String(values[r][c] || '').trim();
        if (val) methods.push(val);
      }
    }
  }

  return {
    captureMode: captureMode,
    methods: methods.length > 0 ? methods : defaultConfig.methods
  };
}

/**
 * participants シートの該当参加者の J列（支払方法）を更新する
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @param {string} participantId
 * @param {string} paymentMethod
 */
function updateParticipantPaymentMethod_(ss, participantId, paymentMethod) {
  try {
    const sheet = findFirstSheet_(ss, ROSTER_SHEET_NAMES);
    if (!sheet || sheet.getLastRow() <= 1) return;

    const lastRow = sheet.getLastRow();
    const lastCol = sheet.getLastColumn();
    const values = sheet.getRange(1, 1, lastRow, lastCol).getValues();
    const headers = values[0].map(h => String(h || '').trim().toLowerCase());

    const findCol = (candidates, fallback) => {
      for (let i = 0; i < headers.length; i++) {
        if (candidates.some(c => headers[i] === c.toLowerCase())) return i;
      }
      return fallback;
    };

    const idCol = findCol(['参加id（qr値）', '参加id(qr値)', '参加id', 'participantid'], 0);
    const payCol = findCol(['支払方法', 'paymentmethod'], 9);
    const targetId = String(participantId || '').trim();

    for (let r = 1; r < values.length; r++) {
      if (String(values[r][idCol] || '').trim() === targetId) {
        sheet.getRange(r + 1, payCol + 1).setValue(paymentMethod);
        break;
      }
    }
  } catch (error) {
    console.warn(`updateParticipantPaymentMethod_ warning: ${error.message || error}`);
  }
}
