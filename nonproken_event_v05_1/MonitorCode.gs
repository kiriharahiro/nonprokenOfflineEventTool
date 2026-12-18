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

  const range = sheet.getRange(1, 1, lastRow, lastCol);
  const values = range.getValues();
  const richValues = range.getRichTextValues();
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
  const nameCol = findCol(['申込氏名', '氏名（またはハンドル名）', '氏名(またはハンドル名)', '氏名', '名前', 'name'], 1);
  const slackCol = findCol(['Slack表示名', 'slackName', 'ニックネーム', 'nickname'], 2);
  const iconCol = findCol(['アイコンアドレス', 'アイコン画像URL', 'iconUrl'], 3);
  const categoryCol = findCol(['参加区分', 'category', '区分'], 5);
  const feeCol = findCol(['参加費', '参加費（予定額）', 'feeAmount'], 6);
  const regStatusCol = findCol(['申込状況', '申込ステータス', 'registrationStatus'], 7);
  const payMethodCol = findCol(['支払方法', 'paymentMethod'], 9);
  const paymentCol = findCol(['支払ステータス', 'paymentStatus'], 10);
  const orderCol = findCol(['登壇順', '登壇順序', 'orderOfAppearances'], 15);
  const presUrlCol = findCol(['スライドURL', '資料URL', '登壇資料URL', 'PresentationUrl'], 16);
  const curPresCol = findCol(['登壇中', 'currentPresenter'], 17);

  const getCell = (row, colIndex) => {
    if (colIndex < 0 || colIndex >= row.length || row[colIndex] === undefined || row[colIndex] === null) {
      return '';
    }
    return String(row[colIndex]).trim();
  };

  const toThumbUrl = (rawUrl) => {
    if (!rawUrl) return '';
    const m1 = rawUrl.match(/\/d\/([a-zA-Z0-9_-]{15,})/);
    const m2 = rawUrl.match(/[?&]id=([a-zA-Z0-9_-]{15,})/);
    const fid = (m1 && m1[1]) || (m2 && m2[1]) || '';
    if (fid) return `https://drive.google.com/thumbnail?id=${fid}&sz=w160`;
    return /^https?:\/\//i.test(rawUrl) ? rawUrl : '';
  };

  const list = [];
  const extUrlMap = buildExternalSlideUrlMap_(ss);
  const normName = (s) => String(s || '').replace(/[\s\u3000]+/g, '').toLowerCase();
  for (let r = 1; r < values.length; r++) {
    const row = values[r];
    const qrVal = getCell(row, qrCol);
    const slackName = getCell(row, slackCol);
    const fullName = getCell(row, nameCol);
    if (!qrVal && !slackName && !fullName) continue;

    const regStatus = getCell(row, regStatusCol);
    if (regStatus === 'キャンセル') continue;

    const rawIconUrl = getCell(row, iconCol);
    let rawPresUrl = getCell(row, presUrlCol);
    if (!/^https?:\/\//i.test(rawPresUrl) && presUrlCol >= 0 && presUrlCol < richValues[r].length) {
      const rt = richValues[r][presUrlCol];
      if (rt) {
        const directLink = rt.getLinkUrl();
        if (directLink && /^https?:\/\//i.test(directLink)) {
          rawPresUrl = directLink;
        } else if (typeof rt.getRuns === 'function') {
          const runs = rt.getRuns();
          for (let k = 0; k < runs.length; k++) {
            const runLink = runs[k].getLinkUrl();
            if (runLink && /^https?:\/\//i.test(runLink)) {
              rawPresUrl = runLink;
              break;
            }
          }
        }
      }
    }
    let validPresUrl = /^https?:\/\//i.test(rawPresUrl) ? rawPresUrl : '';
    if (!validPresUrl && extUrlMap) {
      validPresUrl = extUrlMap.get(normName(fullName)) || extUrlMap.get(normName(slackName)) || '';
    }
    const rawCur = (curPresCol >= 0 && curPresCol < row.length) ? row[curPresCol] : false;
    const isCurrentPresenter = (rawCur === true || String(rawCur).trim().toLowerCase() === 'true');
    const rawOrder = getCell(row, orderCol);
    const orderNum = rawOrder !== '' && !isNaN(Number(rawOrder)) ? Number(rawOrder) : null;

    list.push({
      rowNo: r,
      sheetRow: r + 1,
      id: qrVal || `ROW-${r + 1}`,
      slackName: slackName,
      name: fullName,
      displayName: slackName || fullName || qrVal,
      iconUrl: toThumbUrl(rawIconUrl),
      category: getCell(row, categoryCol),
      feeAmount: getCell(row, feeCol),
      registrationStatus: regStatus,
      paymentMethod: getCell(row, payMethodCol),
      rosterPaymentStatus: getCell(row, paymentCol),
      stageOrder: orderNum,
      stageOrderLabel: rawOrder,
      presentationUrl: validPresUrl,
      isCurrentPresenter: isCurrentPresenter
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

  // A列(Timestamp), B列(Scanned Text), および E列(PaymentMethod)があれば一括取得
  const colCount = Math.min(5, sheet.getLastColumn());
  const values = sheet.getRange(2, 1, lastRow - 1, colCount).getValues();
  const map = {};
  let count = 0;

  for (let i = 0; i < values.length; i++) {
    const rawTime = values[i][0];
    const idText = String(values[i][1] || '').trim();
    if (!idText) continue;

    const tsInfo = formatMonitorTimestamp_(rawTime);
    tsInfo.paymentMethod = colCount >= 5 ? String(values[i][4] || '').trim() : '';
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
    const presenterMap = buildPresenterStateMap_(ss);

    return {
      success: true,
      checkInMap: checkInRes.map,
      receiptMap: receiptRes.map,
      presenterMap: presenterMap,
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


/**
 * R列（登壇中 True/False）の現在状態を sheetRow -> boolean マップで高速取得する
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @returns {Object}
 */
function buildPresenterStateMap_(ss) {
  const sheet = findMonitorSheet_(ss, MONITOR_ROSTER_SHEET_NAMES);
  if (!sheet || sheet.getLastRow() <= 1) return {};

  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(h => String(h || '').trim().toLowerCase());
  let curCol = headers.indexOf('登壇中');
  if (curCol === -1) curCol = headers.indexOf('currentpresenter');
  if (curCol === -1) curCol = 17; // R列フォールバック
  if (curCol >= lastCol) return {};

  const colVals = sheet.getRange(2, curCol + 1, lastRow - 1, 1).getValues();
  const map = {};
  for (let i = 0; i < colVals.length; i++) {
    const v = colVals[i][0];
    map[String(i + 2)] = (v === true || String(v).trim().toLowerCase() === 'true');
  }
  return map;
}

/**
 * 【管理者用】指定行の R列（登壇中チェックボックス）を ON (true) / OFF (false) に更新する
 * @param {number} sheetRow スプレッドシート上の行番号（2以上）
 * @param {boolean} isOn true=登壇中ON / false=OFF
 * @returns {Object}
 */
function setPresenterActive(sheetRow, isOn) {
  const lock = LockService.getScriptLock();
  try {
    if (!lock.tryLock(10000)) {
      return { success: false, error: '混雑しています。もう一度お試しください。' };
    }
    const ss = getMonitorSpreadsheet_();
    const sheet = findMonitorSheet_(ss, MONITOR_ROSTER_SHEET_NAMES);
    if (!sheet) return { success: false, error: 'participants シートが見つかりません。' };

    const rowNum = Number(sheetRow);
    if (!rowNum || rowNum < 2 || rowNum > sheet.getLastRow()) {
      return { success: false, error: '対象行が不正です。' };
    }

    const lastCol = sheet.getLastColumn();
    const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(h => String(h || '').trim().toLowerCase());
    let curCol = headers.indexOf('登壇中');
    if (curCol === -1) curCol = headers.indexOf('currentpresenter');
    if (curCol === -1) curCol = 17; // R列

    sheet.getRange(rowNum, curCol + 1).setValue(Boolean(isOn));
    SpreadsheetApp.flush();

    return {
      success: true,
      sheetRow: rowNum,
      isOn: Boolean(isOn),
      presenterMap: buildPresenterStateMap_(ss)
    };
  } catch (error) {
    console.error(`setPresenterActive error: ${error.message || error}`, error);
    return { success: false, error: error.message || String(error) };
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

/**
 * settings シートから「外部参照ファイル2（登壇資料リスト）」のスプレッドシートIDを取得する
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @returns {string}
 */
function getExternalSlideListSpreadsheetId_(ss) {
  const settingsSheet = findMonitorSheet_(ss, MONITOR_SETTINGS_SHEET_NAMES);
  if (!settingsSheet || settingsSheet.getLastRow() <= 1 || settingsSheet.getLastColumn() === 0) {
    return '';
  }

  const values = settingsSheet.getRange(1, 1, settingsSheet.getLastRow(), settingsSheet.getLastColumn()).getValues();
  for (let r = 1; r < values.length; r++) {
    const rowStr = values[r].map(c => String(c || '').trim()).join(' ');
    const isTargetRow =
      rowStr.indexOf('外部参照ファイル2') !== -1 ||
      rowStr.indexOf('登壇資料リスト') !== -1 ||
      rowStr.toLowerCase().indexOf('slidelistspreadsheetid') !== -1;
    if (!isTargetRow) continue;

    for (let c = 0; c < values[r].length; c++) {
      const cell = String(values[r][c] || '').trim();
      if (!cell) continue;
      const urlMatch = cell.match(/\/d\/([a-zA-Z0-9_-]{20,})/);
      if (urlMatch && urlMatch[1]) return urlMatch[1];
      if (/^[a-zA-Z0-9_-]{25,}$/.test(cell)) return cell;
    }
  }
  return '';
}

/**
 * 外部参照ファイル2（登壇資料リスト / Form_Responses）から 氏名 -> スライドURL のマップを取得する
 * （IMPORTRANGE経由で消えるリッチテキストリンク／スマートチップURLも直接読み取る）
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @returns {Map<string, string>|null}
 */
function buildExternalSlideUrlMap_(ss) {
  try {
    const extId = getExternalSlideListSpreadsheetId_(ss);
    if (!extId) return null;

    const extSs = SpreadsheetApp.openById(extId);
    const sheet = extSs.getSheetByName('登壇資料リスト') || extSs.getSheetByName('Form_Responses') || extSs.getSheets()[0];
    if (!sheet || sheet.getLastRow() <= 1) return null;

    const lastRow = sheet.getLastRow();
    const lastCol = Math.max(4, sheet.getLastColumn());
    const range = sheet.getRange(1, 1, lastRow, lastCol);
    const values = range.getValues();
    const richValues = range.getRichTextValues();
    const headers = values[0].map(h => String(h || '').trim().toLowerCase());

    let nameCol = headers.findIndex(h => h === '申込氏名' || h === 'お名前' || h === '氏名' || h === 'name');
    if (nameCol === -1) nameCol = 1; // B列
    let urlCol = headers.findIndex(h => h === 'スライドurl' || h === '資料url' || h === 'presentationurl');
    if (urlCol === -1) urlCol = 3; // D列

    const norm = (s) => String(s || '').replace(/[\s\u3000]+/g, '').toLowerCase();
    const map = new Map();

    for (let r = 1; r < values.length; r++) {
      const nameVal = String(values[r][nameCol] || '').trim();
      if (!nameVal) continue;
      let urlVal = String(values[r][urlCol] || '').trim();

      if (!/^https?:\/\//i.test(urlVal) && richValues[r] && richValues[r][urlCol]) {
        const rt = richValues[r][urlCol];
        const direct = rt.getLinkUrl();
        if (direct && /^https?:\/\//i.test(direct)) {
          urlVal = direct;
        } else if (typeof rt.getRuns === 'function') {
          const runs = rt.getRuns();
          for (let k = 0; k < runs.length; k++) {
            const rl = runs[k].getLinkUrl();
            if (rl && /^https?:\/\//i.test(rl)) {
              urlVal = rl;
              break;
            }
          }
        }
      }

      const resolveDriveFileUrl = (file) => {
        const mime = String(file.getMimeType() || '');
        if (
          mime === 'application/vnd.google-apps.presentation' ||
          mime === 'application/vnd.google-apps.document' ||
          mime === 'application/vnd.google-apps.spreadsheet'
        ) {
          return file.getUrl();
        }
        return `https://drive.google.com/uc?export=download&id=${file.getId()}`;
      };

      // スマートチップ（黄色いスライドアイコン等）でテキストだけ（ファイル名）が返る場合は Drive から同名ファイルを検索
      if (!/^https?:\/\//i.test(urlVal) && urlVal && urlVal !== '-' && urlVal !== 'ー' && urlVal !== '―' && urlVal.length >= 3) {
        try {
          const files = DriveApp.getFilesByName(urlVal);
          if (files.hasNext()) {
            urlVal = resolveDriveFileUrl(files.next());
          }
        } catch (driveErr) {
          console.warn(`DriveApp.getFilesByName skip (${urlVal}): ${driveErr.message}`);
        }
      } else if (/^https?:\/\/(drive|docs)\.google\.com\//i.test(urlVal)) {
        // 既にURLがある場合でも、実体が.ppt/.pptx/.pdf等なら直接ダウンロードURLへ正規化
        const m = urlVal.match(/\/d\/([a-zA-Z0-9_-]{20,})/) || urlVal.match(/[?&]id=([a-zA-Z0-9_-]{20,})/);
        if (m && m[1]) {
          try {
            urlVal = resolveDriveFileUrl(DriveApp.getFileById(m[1]));
          } catch (e) {}
        }
      }

      if (/^https?:\/\//i.test(urlVal)) {
        map.set(norm(nameVal), urlVal);
      }
    }
    return map;
  } catch (error) {
    console.warn(`buildExternalSlideUrlMap_ warning: ${error.message || error}`);
    return null;
  }
}

/**
 * 【管理者用】決定した登壇順を外部スプレッドシート（登壇資料リスト）のA列へ一括保存する
 * @param {Array<{name: string, slackName: string, order: number|string}>} assignments
 * @returns {Object}
 */
function saveStageOrderToExternalSheet(assignments) {
  const lock = LockService.getScriptLock();
  try {
    if (!lock.tryLock(15000)) {
      return { success: false, error: 'サーバーが混雑しています。もう一度お試しください。' };
    }
    if (!Array.isArray(assignments) || assignments.length === 0) {
      return { success: false, error: '保存する登壇順データが空です。' };
    }

    const ss = getMonitorSpreadsheet_();
    const extId = getExternalSlideListSpreadsheetId_(ss);
    if (!extId) {
      return {
        success: false,
        error: 'settings シートに「外部参照ファイル2（登壇資料リスト）」のIDが見つかりません。'
      };
    }

    const extSs = SpreadsheetApp.openById(extId);
    const targetSheet = extSs.getSheetByName('登壇資料リスト') || extSs.getSheetByName('Form_Responses') || extSs.getSheets()[0];
    if (!targetSheet || targetSheet.getLastRow() <= 1) {
      return { success: false, error: '外部スプレッドシートの「登壇資料リスト」にデータがありません。' };
    }

    const lastRow = targetSheet.getLastRow();
    const rowsCount = lastRow - 1;
    const rangeAB = targetSheet.getRange(2, 1, rowsCount, 2).getValues();

    const norm = (s) => String(s || '').replace(/[\s\u3000]+/g, '').toLowerCase();
    const assignMap = new Map();
    assignments.forEach((item) => {
      const orderVal = (item.order !== '' && item.order !== null && item.order !== undefined)
        ? Number(item.order)
        : '';
      const n1 = norm(item.name);
      const n2 = norm(item.slackName);
      if (n1) assignMap.set(n1, orderVal);
      if (n2 && !assignMap.has(n2)) assignMap.set(n2, orderVal);
    });

    const newColA = [];
    let updatedCount = 0;
    let clearedCount = 0;

    for (let i = 0; i < rangeAB.length; i++) {
      const existingA = rangeAB[i][0];
      const nameB = String(rangeAB[i][1] || '').trim();
      const key = norm(nameB);
      if (key && assignMap.has(key)) {
        const val = assignMap.get(key);
        newColA.push([val]);
        if (val === '') clearedCount++;
        else updatedCount++;
      } else {
        newColA.push([existingA]);
      }
    }

    targetSheet.getRange(2, 1, rowsCount, 1).setValues(newColA);
    SpreadsheetApp.flush();

    return {
      success: true,
      updatedCount: updatedCount,
      clearedCount: clearedCount,
      sheetName: targetSheet.getName()
    };
  } catch (error) {
    console.error(`saveStageOrderToExternalSheet error: ${error.message || error}`, error);
    return { success: false, error: error.message || String(error) };
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}
