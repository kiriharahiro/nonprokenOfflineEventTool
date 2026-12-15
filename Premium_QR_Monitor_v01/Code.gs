/**
 * ====================================================================
 * Premium QR Monitor v01 - 参加者・支払状況リアルタイムコンソール (Code.gs)
 * ====================================================================
 *
 * 【主な機能】
 * ・Premium_QR_Scanner_v03 と同一スプレッドシート（participants / checkIn / receipt）を参照
 * ・名簿一覧をベースに、タイムスタンプ付きで「参加済(checkIn)」「支払済(receipt)」を即時識別
 * ・5秒ごとの軽量差分同期（getLiveScanData）に対応
 * ・GAS V8ランタイム標準規約（const/let、console.log、アロー関数、末尾セミコロン）完全準拠
 */

const MONITOR_ROSTER_SHEET_NAMES = ['participants', '名簿データ'];
const MONITOR_CHECKIN_SHEET_NAMES = ['checkIn', 'checkin'];
const MONITOR_RECEIPT_SHEET_NAMES = ['receipt'];
const MONITOR_SETTINGS_SHEET_NAMES = ['settings', '設定表'];

/**
 * Webアプリ初期表示
 * ※スキャナー（Premium_QR_Scanner_v03）と同じ GAS プロジェクトに同居させる場合は、
 *   この doGet() は削除し、スキャナー側 URL の末尾に ?view=monitor を付けて開いてください。
 * @returns {GoogleAppsScript.HTML.HtmlOutput}
 */
function doGet() {
  console.log('doGet: Premium QR Monitor v01 起動');
  return HtmlService.createHtmlOutputFromFile('Monitor')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setTitle('参加者・支払状況リアルタイムコンソール v01')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * 対象スプレッドシートを取得する（バインドSS優先、未バインド時はスクリプトプロパティを参照）
 * @returns {GoogleAppsScript.Spreadsheet.Spreadsheet}
 */
function getMonitorSpreadsheet_() {
  const activeSs = SpreadsheetApp.getActiveSpreadsheet();
  if (activeSs) {
    return activeSs;
  }
  const propId = String(PropertiesService.getScriptProperties().getProperty('TARGET_SPREADSHEET_ID') || '').trim();
  if (propId) {
    return SpreadsheetApp.openById(propId);
  }
  throw new Error('スプレッドシートが見つかりません。スプレッドシートにバインドするか、スクリプトプロパティ TARGET_SPREADSHEET_ID を設定してください。');
}

/**
 * 大文字小文字を区別せず候補リストから最初に見つかったシートを返す
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @param {string[]} candidates
 * @returns {GoogleAppsScript.Spreadsheet.Sheet|null}
 */
function findMonitorSheet_(ss, candidates) {
  const sheets = ss.getSheets();
  for (let c = 0; c < candidates.length; c++) {
    const targetLower = String(candidates[c] || '').trim().toLowerCase();
    for (let i = 0; i < sheets.length; i++) {
      if (sheets[i].getName().trim().toLowerCase() === targetLower) {
        return sheets[i];
      }
    }
  }
  return null;
}

/**
 * 日時値を ISO 文字列と表示用 HH:mm:ss / yyyy/MM/dd HH:mm:ss に整形する
 * @param {*} rawVal
 * @returns {{ timeStr: string, fullStr: string, ms: number }}
 */
function formatMonitorTimestamp_(rawVal) {
  if (!rawVal) {
    return { timeStr: '', fullStr: '', ms: 0 };
  }
  const dt = (rawVal instanceof Date) ? rawVal : new Date(rawVal);
  if (isNaN(dt.getTime())) {
    const str = String(rawVal).trim();
    return { timeStr: str, fullStr: str, ms: 0 };
  }
  return {
    timeStr: Utilities.formatDate(dt, 'Asia/Tokyo', 'HH:mm:ss'),
    fullStr: Utilities.formatDate(dt, 'Asia/Tokyo', 'yyyy/MM/dd HH:mm:ss'),
    ms: dt.getTime()
  };
}

/**
 * 名簿シート（participants / 名簿データ）から参加者一覧を読み込む
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @returns {Array<Object>}
 */
function loadMonitorRoster_(ss) {
  const sheet = findMonitorSheet_(ss, MONITOR_ROSTER_SHEET_NAMES);
  if (!sheet) {
    console.log(`名簿シート（${MONITOR_ROSTER_SHEET_NAMES.join(' / ')}）が見つかりません。`);
    return [];
  }

  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow <= 1 || lastCol === 0) {
    return [];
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
  const slackCol = findCol(['Slack表示名', 'slackName', 'ニックネーム', 'nickname'], -1);
  const nameCol = findCol(['氏名（またはハンドル名）', '氏名(またはハンドル名)', '氏名', '名前', 'name'], 1);
  const categoryCol = findCol(['参加区分', 'category', '区分'], -1);
  const paymentCol = findCol(['支払ステータス', 'paymentStatus'], -1);
  const legacyOptCol = findCol(['オプション1', 'オプション１', 'option1'], -1);

  const getCell = (row, colIndex) => {
    if (colIndex < 0 || colIndex >= row.length || row[colIndex] === undefined || row[colIndex] === null) {
      return '';
    }
    return String(row[colIndex]).trim();
  };

  const list = [];
  for (let r = 1; r < values.length; r++) {
    const row = values[r];
    const qrVal = getCell(row, qrCol);
    if (!qrVal) continue;

    const slackName = getCell(row, slackCol);
    const fullName = getCell(row, nameCol);
    const category = getCell(row, categoryCol) || (legacyOptCol !== -1 ? getCell(row, legacyOptCol) : '');
    const paymentStatus = getCell(row, paymentCol);

    list.push({
      rowNo: r,
      id: qrVal,
      slackName: slackName,
      name: fullName,
      displayName: slackName || fullName || qrVal,
      category: category,
      rosterPaymentStatus: paymentStatus
    });
  }

  return list;
}

/**
 * スキャンシート（checkIn / receipt）から ID -> 最新または初回タイムスタンプマップを作成する
 * @param {GoogleAppsScript.Spreadsheet.Sheet|null} sheet
 * @returns {{ map: Object, count: number }}
 */
function buildMonitorScanMap_(sheet) {
  if (!sheet) {
    return { map: {}, count: 0 };
  }
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) {
    return { map: {}, count: 0 };
  }

  // A列(Timestamp), B列(Scanned Text) を一括取得
  const values = sheet.getRange(2, 1, lastRow - 1, 2).getValues();
  const map = {};
  let count = 0;

  for (let i = 0; i < values.length; i++) {
    const rawTime = values[i][0];
    const idText = String(values[i][1] || '').trim();
    if (!idText) continue;

    const tsInfo = formatMonitorTimestamp_(rawTime);
    if (!map[idText]) {
      map[idText] = tsInfo;
      count++;
    } else if (tsInfo.ms >= map[idText].ms) {
      map[idText] = tsInfo;
    }
  }

  return { map: map, count: count };
}

/**
 * settings / 設定表 シートからコンソール表示タイトル等の任意設定を取得する
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @returns {Object}
 */
function getMonitorSettings_(ss) {
  const sheet = findMonitorSheet_(ss, MONITOR_SETTINGS_SHEET_NAMES);
  if (!sheet) {
    return { eventTitle: '', webAppUrl: '' };
  }
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow === 0 || lastCol === 0) {
    return { eventTitle: '', webAppUrl: '' };
  }
  const values = sheet.getRange(1, 1, lastRow, lastCol).getValues();
  let eventTitle = '';
  let webAppUrl = '';

  for (let r = 0; r < values.length; r++) {
    const k0 = String(values[r][0] || '').trim().toLowerCase();
    const k1 = (values[r].length > 1) ? String(values[r][1] || '').trim().toLowerCase() : '';
    if (k0 === 'eventtitle' || k0 === 'イベント名' || k0 === 'site') {
      eventTitle = String(values[r][1] || '').trim();
    } else if (k1 === 'eventtitle' || k1 === 'eventname' || k1 === 'site') {
      eventTitle = (values[r].length > 2) ? String(values[r][2] || '').trim() : '';
    }
    if (k1 === 'webappurl' || k0 === 'アプリ起動url') {
      webAppUrl = (values[r].length > 2) ? String(values[r][2] || '').trim() : '';
    }
  }
  return { eventTitle: eventTitle, webAppUrl: webAppUrl };
}

/**
 * 初回ロード用：名簿一覧＋最新スキャン状況を一括返却する
 * @returns {Object}
 */
function getInitialConsoleData() {
  try {
    const ss = getMonitorSpreadsheet_();
    const roster = loadMonitorRoster_(ss);
    const checkInRes = buildMonitorScanMap_(findMonitorSheet_(ss, MONITOR_CHECKIN_SHEET_NAMES));
    const receiptRes = buildMonitorScanMap_(findMonitorSheet_(ss, MONITOR_RECEIPT_SHEET_NAMES));
    const settings = getMonitorSettings_(ss);
    const scannerUrl = getMonitorWebAppUrl_(settings);

    return {
      success: true,
      spreadsheetName: ss.getName(),
      eventTitle: settings.eventTitle,
      roster: roster,
      checkInMap: checkInRes.map,
      receiptMap: receiptRes.map,
      scannerUrl: scannerUrl,
      syncedAt: Utilities.formatDate(new Date(), 'Asia/Tokyo', 'HH:mm:ss')
    };
  } catch (error) {
    console.error(`getInitialConsoleData error: ${error.message || error}`, error);
    return {
      success: false,
      error: error.message || String(error),
      roster: [],
      checkInMap: {},
      receiptMap: {},
      scannerUrl: '',
      syncedAt: ''
    };
  }
}

/**
 * 現在の Web アプリ公開 URL（スキャナー画面へ戻るベース URL）を取得する
 * @returns {string}
 */
function getMonitorWebAppUrl_(settings) {
  try {
    const propUrl = String(PropertiesService.getScriptProperties().getProperty('SCANNER_APP_URL') || '').trim();
    if (propUrl) {
      return propUrl;
    }
    const serviceUrl = String(ScriptApp.getService().getUrl() || '').trim();
    if (serviceUrl) {
      return serviceUrl;
    }
    const rawSettingUrl = settings && settings.webAppUrl ? String(settings.webAppUrl).trim() : '';
    if (rawSettingUrl) {
      return rawSettingUrl.split('?')[0];
    }
    return '';
  } catch (e) {
    return '';
  }
}

/**
 * 5秒ごと差分同期用：checkIn / receipt の打刻マップのみを高速返却する
 * @returns {Object}
 */
function getLiveScanData() {
  try {
    const ss = getMonitorSpreadsheet_();
    const checkInRes = buildMonitorScanMap_(findMonitorSheet_(ss, MONITOR_CHECKIN_SHEET_NAMES));
    const receiptRes = buildMonitorScanMap_(findMonitorSheet_(ss, MONITOR_RECEIPT_SHEET_NAMES));

    return {
      success: true,
      checkInMap: checkInRes.map,
      receiptMap: receiptRes.map,
      syncedAt: Utilities.formatDate(new Date(), 'Asia/Tokyo', 'HH:mm:ss')
    };
  } catch (error) {
    console.error(`getLiveScanData error: ${error.message || error}`, error);
    return {
      success: false,
      error: error.message || String(error),
      checkInMap: {},
      receiptMap: {},
      syncedAt: ''
    };
  }
}
