/**
 * ====================================================================
 * ノンプロ研オフラインイベント受付システム v05
 * 入場証カード（PNG・アイコン入り）自動生成 ＆ 参加証Email一斉送信 (QrCardAndEmail.gs)
 * ====================================================================
 *
 * 【主な機能】
 * 1. Googleスライド1枚テンプレート＆保存フォルダの自動セットアップ
 * 2. participants の N列（qrCodeUrl）空欄者を対象に、入場証PNG（タイトル＋QR＋ID＋ニックネーム）を一括生成・Drive保存
 * 3. settings の sendAttendantQr（Email / Slack）に応じて送付手段を自動切替
 *    - Email: participants の E列（Email）宛てに入場証PNGを添付してメール送信
 *    - Slack: participants の D列（SlackユーザーID）宛てに入場証PNGをDM添付送信
 * 4. 送信完了時に O列（CheckInQrお知らせ日時）へタイムスタンプを記録し、二重送信を防止
 * 5. 本番一斉送信前に自分の宛先へ1件テスト送信できる安全確認機能
 *
 * 【セキュリティ設計】
 * ・Slack Bot Token はコードやシートに直書きせず、スクリプトプロパティ（SLACK_BOT_TOKEN）から動的取得
 * ・GAS V8標準規約（const/let、console.log、アロー関数、末尾セミコロン）完全準拠
 */

const SHEET_NAMES = {
  PARTICIPANTS: 'participants',
  SETTINGS: 'settings'
};

// participants シートの列番号（1始まり・fieldList準拠）
const COL = {
  PARTICIPANT_ID: 1,       // A列: 参加ID（QR値）
  NAME: 2,                 // B列: 申込氏名
  SLACK_NAME: 3,           // C列: Slack表示名
  ICON_URL: 4,             // D列: アイコンアドレス (iconUrl)
  EMAIL: 5,                // E列: email
  CATEGORY: 6,             // F列: 参加区分
  FEE_AMOUNT: 7,           // G列: 参加費
  REGISTRATION_STATUS: 8,  // H列: 申込状況
  CHECKED_IN_AT: 9,        // I列: チェックイン日時
  PAYMENT_METHOD: 10,      // J列: 支払方法
  PAYMENT_STATUS: 11,      // K列: 支払ステータス
  PAID_AT: 12,             // L列: 支払記録日時
  NOTE: 13,                // M列: 備考
  QR_CODE_URL: 14,         // N列: CheckInQrCode画像URL (qrCodeUrl)
  QR_INFORMED_AT: 15,      // O列: CheckInQrお知らせ日時 (qrAnounce)
  ORDER_OF_APPEARANCES: 16,// P列: 登壇順 (orderOfAppearances)
  PRESENTATION_URL: 17,    // Q列: スライドURL (PresentationUrl)
  CURRENT_PRESENTER: 18    // R列: 登壇中 (currentPresenter True/False)
};

// GASの6分実行時間制限を避けるため、1回の実行で4分半経過したら安全に中断する
const MAX_EXECUTION_MS = 270000;

/**
 * スプレッドシート起動時にカスタムメニューを追加する
 */
function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('🎫 イベント受付')
    .addItem('① 初期セットアップ（スライドテンプレート＆フォルダ作成）', 'setupQrCardAssets')
    .addItem('🎨 テンプレートを縦長（自己照会デザイン）に更新', 'rebuildTemplateAsLookupDesign')
    .addItem('② 参加ID（A列）を自動採番（qrPrefix＋3桁）', 'assignMissingParticipantIds')
    .addSeparator()
    .addItem('③ 入場証QR画像（PNG）を一括生成', 'generateQrCards')
    .addSeparator()
    .addItem('④ 参加証 テスト送信（自分の宛先へ1件）', 'sendTestQrCode')
    .addItem('⑤ 参加証を一斉送信（Email / Slack）', 'sendQrCodeNotifications')
    .addToUi();
}

/**
 * ① 初期セットアップ：入場証Googleスライド（1枚テンプレート）と画像保存フォルダを自動作成し、
 * settings シートに ID を自動登録する
 */
function setupQrCardAssets() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const settingsMap = getSettingsMap_(ss);

  let parentFolder = DriveApp.getRootFolder();
  try {
    const parents = DriveApp.getFileById(ss.getId()).getParents();
    if (parents.hasNext()) {
      parentFolder = parents.next();
    }
  } catch (error) {
    console.warn(`親フォルダ取得に失敗したためマイドライブ直下を使用します: ${error.message}`);
  }

  // 1. QR画像保存フォルダを作成（未設定時のみ）
  let folderId = settingsMap.qrFolderId || '';
  if (!folderId) {
    const eventName = settingsMap.eventName || 'イベント受付';
    const newFolder = parentFolder.createFolder(`${eventName}_QRコード画像`);
    folderId = newFolder.getId();
    upsertSettingRow_(ss, 'QR画像保存フォルダID', 'qrFolderId', folderId);
  }

  // 2. 入場証カード用Googleスライド（1枚テンプレート）を作成（既存時は再作成するか確認）
  let templateId = settingsMap.qrSlideTemplateId || '';
  let recreateTemplate = !templateId;
  if (templateId) {
    const res = ui.alert(
      'テンプレート再作成の確認',
      'すでにスライドテンプレートIDが登録されています。\n縦長レイアウトでテンプレートを新しく作り直しますか？\n（「いいえ」を選ぶと現在のテンプレートをそのまま使います）',
      ui.ButtonSet.YES_NO
    );
    if (res === ui.Button.YES) {
      recreateTemplate = true;
    }
  }

  if (recreateTemplate) {
    templateId = createAdmissionCardTemplateSlide_(parentFolder, settingsMap.eventName || 'イベント');
    upsertSettingRow_(ss, '入場証スライドテンプレートID', 'qrSlideTemplateId', templateId);
  }

  let slideSizeText = '';
  try {
    const checkPres = SlidesApp.openById(templateId);
    slideSizeText = `（${Math.round(checkPres.getPageWidth())} x ${Math.round(checkPres.getPageHeight())} pt）`;
  } catch (e) {
    // サイズ取得失敗時は空文字のまま
  }

  const templateUrl = `https://docs.google.com/presentation/d/${templateId}/edit`;
  const folderUrl = `https://drive.google.com/drive/folders/${folderId}`;
  console.log(`セットアップ完了: templateId=${templateId}, folderId=${folderId} ${slideSizeText}`);

  ui.alert(
    '初期セットアップ完了',
    `入場証テンプレート（Googleスライド）${slideSizeText}と画像保存フォルダを準備し、settingsシートに登録しました。\n\n` +
    `・スライドテンプレート:\n${templateUrl}\n\n` +
    `・画像保存フォルダ:\n${folderUrl}\n\n` +
    `※デザインを変更した場合は、participantsシートのN列（CheckInQrCode画像URL）を空にしてから「③ 入場証QR画像（PNG）を一括生成」を実行してください。`,
    ui.ButtonSet.OK
  );
}

/**
 * 縦長に設定したテンプレートスライドの中身を、自己照会画面（lookup.html）と同じデザインに更新する
 */
function rebuildTemplateAsLookupDesign() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const settings = getSettingsMap_(ss);

  const templateId = settings.qrSlideTemplateId || '';
  if (!templateId) {
    ui.alert('設定不足', '先に「① 初期セットアップ」を実行してテンプレートを作成してください。', ui.ButtonSet.OK);
    return;
  }

  const pres = SlidesApp.openById(templateId);
  const slideW = pres.getPageWidth();
  const slideH = pres.getPageHeight();
  const templateUrl = `https://docs.google.com/presentation/d/${templateId}/edit`;

  if (slideH <= slideW) {
    ui.alert(
      'スライドを縦長に設定してください',
      `現在のテンプレートはまだ横長（${Math.round(slideW)} x ${Math.round(slideH)} pt）です。\n\n` +
      `Google スライドの仕様上、ページサイズ変更だけは手動で行う必要があります。\n` +
      `1. 下記URLを開き、「ファイル ＞ ページ設定 ＞ カスタム」で\n` +
      `   幅 15.5 cm × 高さ 29 cm（縦長）に変更して「適用」を押してください。\n` +
      `2. そのあと、もう一度「🎨 テンプレートを縦長（自己照会デザイン）に更新」を実行してください。\n\n` +
      `テンプレートURL:\n${templateUrl}`,
      ui.ButtonSet.OK
    );
    return;
  }

  buildLookupDesignOnSlide_(pres);
  pres.saveAndClose();

  ui.alert(
    'テンプレート更新完了',
    `縦長スライド（${Math.round(slideW)} x ${Math.round(slideH)} pt）を自己照会デザインに更新しました！\n\n` +
    `次は participants シートの N列（CheckInQrCode画像URL）を空にしてから\n「③ 入場証QR画像（PNG）を一括生成」を実行してください。\n\n` +
    `テンプレートURL:\n${templateUrl}`,
    ui.ButtonSet.OK
  );
}

/**
 * 縦長（または任意サイズ）のスライドに自己照会画面（lookup.html）と同一デザインを構築する
 * @param {GoogleAppsScript.Slides.Presentation} presentation
 */
function buildLookupDesignOnSlide_(presentation) {
  const slide = presentation.getSlides()[0];
  slide.getPageElements().forEach(el => el.remove());

  const slideW = presentation.getPageWidth();
  const slideH = presentation.getPageHeight();
  const isPortrait = slideH > slideW;

  if (!isPortrait) {
    slide.getBackground().setSolidFill('#FFFFFF');
    const cardW = 440;
    const cardH = 385;
    const cardLeft = (slideW - cardW) / 2;
    const cardTop = (slideH - cardH) / 2;

    const cardBg = slide.insertShape(SlidesApp.ShapeType.ROUND_RECTANGLE, cardLeft, cardTop, cardW, cardH);
    cardBg.getFill().setSolidFill('#FFFFFF');
    cardBg.getBorder().getLineFill().setSolidFill('#CBD5E1');
    cardBg.getBorder().setWeight(2);

    const titleBox = slide.insertTextBox('{{eventTitle}}', cardLeft + 16, cardTop + 8, cardW - 32, 34);
    styleCenterText_(titleBox, 20, true, '#111827');

    const boxSize = 116;
    const centerLeft = (slideW - boxSize) / 2;
    const qrTop = cardTop + 46;
    const qrPlaceholder = slide.insertShape(SlidesApp.ShapeType.RECTANGLE, centerLeft, qrTop, boxSize, boxSize);
    qrPlaceholder.getFill().setSolidFill('#F8FAFC');
    qrPlaceholder.getBorder().getLineFill().setSolidFill('#E2E8F0');
    qrPlaceholder.getText().setText('{{QR_CODE}}');
    styleCenterText_(qrPlaceholder, 14, false, '#94A3B8');

    const idTop = qrTop + boxSize + 3;
    const idBox = slide.insertTextBox('{{participantId}}', cardLeft + 16, idTop, cardW - 32, 28);
    styleCenterText_(idBox, 18, true, '#111827');

    const iconTop = idTop + 32;
    const iconBox = slide.insertShape(SlidesApp.ShapeType.RECTANGLE, centerLeft, iconTop, boxSize, boxSize);
    iconBox.getFill().setSolidFill('#F1F5F9');
    iconBox.getBorder().getLineFill().setSolidFill('#CBD5E1');
    iconBox.getText().setText('{{ICON_IMAGE}}');
    styleCenterText_(iconBox, 12, false, '#94A3B8');

    const nameTop = iconTop + boxSize + 6;
    const nameBox = slide.insertTextBox('{{slackName}}', cardLeft + 16, nameTop, cardW - 32, 48);
    styleCenterText_(nameBox, 20, true, '#111827');
    return;
  }

  // 縦長（自己照会デザイン）：濃紺背景 + 白角丸カード
  slide.getBackground().setSolidFill('#0F172A');
  const margin = 14;
  const cardW = slideW - margin * 2;
  const cardH = slideH - margin * 2;
  const cardLeft = margin;
  const cardTop = margin;

  const cardBg = slide.insertShape(SlidesApp.ShapeType.ROUND_RECTANGLE, cardLeft, cardTop, cardW, cardH);
  cardBg.getFill().setSolidFill('#FFFFFF');
  cardBg.getBorder().getLineFill().setSolidFill('#E2E8F0');
  cardBg.getBorder().setWeight(1);

  // 1. イベントタイトル
  const titleTop = cardTop + 14;
  const titleBox = slide.insertTextBox('{{eventTitle}}', cardLeft + 16, titleTop, cardW - 32, 46);
  styleCenterText_(titleBox, 17, true, '#0F172A');

  // 2. QRコード（正方形）
  const qrSize = Math.min(200, Math.round(cardH * 0.25));
  const qrLeft = (slideW - qrSize) / 2;
  const qrTop = titleTop + 50;
  const qrPlaceholder = slide.insertShape(SlidesApp.ShapeType.RECTANGLE, qrLeft, qrTop, qrSize, qrSize);
  qrPlaceholder.getFill().setSolidFill('#FFFFFF');
  qrPlaceholder.getBorder().getLineFill().setSolidFill('#E2E8F0');
  qrPlaceholder.getText().setText('{{QR_CODE}}');
  styleCenterText_(qrPlaceholder, 14, false, '#94A3B8');

  // 3. 参加ID（Prefix + Suffix）
  const idTop = qrTop + qrSize + 8;
  const idBox = slide.insertTextBox('{{idPrefix}}{{idSuffix}}', cardLeft + 12, idTop, cardW - 24, 42);
  styleCenterText_(idBox, 28, true, '#0F172A');

  // 4. Slack表示名（青字）
  const nameTop = idTop + 44;
  const nameBox = slide.insertTextBox('{{slackName}}', cardLeft + 16, nameTop, cardW - 32, 30);
  styleCenterText_(nameBox, 18, true, '#1D4ED8');

  // 5. 参加区分・参加費ピル
  const metaTop = nameTop + 34;
  const metaW = Math.min(cardW - 44, 270);
  const metaLeft = (slideW - metaW) / 2;
  const metaBox = slide.insertShape(SlidesApp.ShapeType.ROUND_RECTANGLE, metaLeft, metaTop, metaW, 28);
  metaBox.getFill().setSolidFill('#F1F5F9');
  metaBox.getBorder().setTransparent();
  metaBox.getText().setText('{{categoryAndFee}}');
  styleCenterText_(metaBox, 11.5, true, '#334155');

  // 6. 参加者アイコン画像（{{ICON_IMAGE}}）
  const guideH = 104;
  const iconTop = metaTop + 38;
  const remainForIcon = (cardTop + cardH) - iconTop - guideH - 28;
  const iconSize = Math.min(185, Math.max(95, remainForIcon));
  const iconLeft = (slideW - iconSize) / 2;
  const iconBox = slide.insertShape(SlidesApp.ShapeType.RECTANGLE, iconLeft, iconTop, iconSize, iconSize);
  iconBox.getFill().setSolidFill('#F8FAFC');
  iconBox.getBorder().getLineFill().setSolidFill('#CBD5E1');
  iconBox.getText().setText('{{ICON_IMAGE}}');
  styleCenterText_(iconBox, 12, false, '#94A3B8');

  // 7. 緑色の【受付方法】案内枠（アイコン画像の下に配置）
  const guideTop = iconTop + iconSize + 14;
  const guideBox = slide.insertShape(SlidesApp.ShapeType.ROUND_RECTANGLE, cardLeft + 16, guideTop, cardW - 32, guideH);
  guideBox.getFill().setSolidFill('#ECFDF5');
  guideBox.getBorder().getLineFill().setSolidFill('#A7F3D0');
  guideBox.getBorder().setWeight(1);
  const guideText = guideBox.getText();
  guideText.setText(
    '【受付方法】\n' +
    '1. このQRコードを入口の Chromebook（青画面） にかざしてチェックインしてください。\n' +
    '2. 続いて隣の受付担当へお進みいただき、参加費のお支払いをお願いします。'
  );
  guideText.getParagraphStyle().setParagraphAlignment(SlidesApp.ParagraphAlignment.START);
  const gStyle = guideText.getTextStyle();
  gStyle.setFontFamily('Noto Sans JP');
  gStyle.setFontSize(10.5);
  gStyle.setForegroundColor('#475569');
  guideText.getRange(0, 6).getTextStyle().setBold(true).setForegroundColor('#0F172A');
}

/**
 * 入場証デザイン（タイトル・QR枠・participantId・slackName）のGoogleスライドを1枚自動生成する
 * @param {GoogleAppsScript.Drive.Folder} parentFolder
 * @param {string} eventName
 * @returns {string} 作成したスライドのプレゼンテーションID
 */
function createAdmissionCardTemplateSlide_(parentFolder, eventName) {
  // スマホで見やすい縦長サイズ（450pt x 750pt）のスライドを作成
  const slideTitle = `${eventName}_入場証テンプレート`;
  const pageSizePayload = {
    width: { magnitude: 450, unit: 'PT' },
    height: { magnitude: 750, unit: 'PT' }
  };

  let presId = '';
  let apiErrorDetail = '';

  // 1. 拡張サービス（Google Slides API）が有効な場合は優先して使用
  if (typeof Slides !== 'undefined' && Slides.Presentations) {
    try {
      const created = Slides.Presentations.create({
        title: slideTitle,
        pageSize: pageSizePayload
      });
      presId = created && created.presentationId ? created.presentationId : '';
    } catch (e) {
      apiErrorDetail = `Slides.Presentations.create error: ${e.message || e}`;
    }
  }

  // 2. REST API（UrlFetchApp）で縦長スライドを作成
  if (!presId) {
    const createResp = UrlFetchApp.fetch('https://slides.googleapis.com/v1/presentations', {
      method: 'post',
      contentType: 'application/json',
      headers: { Authorization: `Bearer ${ScriptApp.getOAuthToken()}` },
      payload: JSON.stringify({
        title: slideTitle,
        pageSize: pageSizePayload
      }),
      muteHttpExceptions: true
    });

    if (createResp.getResponseCode() === 200) {
      const createdJson = JSON.parse(createResp.getContentText());
      presId = createdJson.presentationId || '';
    } else {
      apiErrorDetail += ` | REST HTTP ${createResp.getResponseCode()}: ${createResp.getContentText()}`;
    }
  }

  if (!presId) {
    throw new Error(`縦長スライドの作成に失敗しました。Google Slides API が有効か確認してください。(${apiErrorDetail})`);
  }

  const presentation = SlidesApp.openById(presId);

  // 親フォルダへ移動
  try {
    DriveApp.getFileById(presId).moveTo(parentFolder);
  } catch (error) {
    console.warn(`スライドのフォルダ移動をスキップしました: ${error.message}`);
  }

  const slide = presentation.getSlides()[0];
  // デフォルトのプレースホルダーを全削除して白背景に統一
  slide.getPageElements().forEach(el => el.remove());
  slide.getBackground().setSolidFill('#FFFFFF');

  // スライドサイズ（デフォルトは 720pt x 405pt）に合わせてカード内に収まるよう配置
  const slideW = presentation.getPageWidth();
  const slideH = presentation.getPageHeight();
  const isPortrait = slideH >= 650;
  const cardW = isPortrait ? Math.min(410, slideW - 30) : 440;
  const cardH = isPortrait ? Math.min(710, slideH - 30) : 385;
  const cardLeft = (slideW - cardW) / 2;
  const cardTop = (slideH - cardH) / 2;

  // 外枠（角丸の白カード＋薄いグレー枠線）
  const cardBg = slide.insertShape(SlidesApp.ShapeType.ROUND_RECTANGLE, cardLeft, cardTop, cardW, cardH);
  cardBg.getFill().setSolidFill('#FFFFFF');
  cardBg.getBorder().getLineFill().setSolidFill('#CBD5E1');
  cardBg.getBorder().setWeight(2);

  // 1行目: イベントタイトル（{{eventTitle}}）
  const titleH = isPortrait ? 44 : 34;
  const titleBox = slide.insertTextBox('{{eventTitle}}', cardLeft + 16, cardTop + (isPortrait ? 18 : 8), cardW - 32, titleH);
  styleCenterText_(titleBox, isPortrait ? 22 : 20, true, '#111827');

  // QRコードとアイコン画像を同じサイズで縦に並べる（405pt高さでも絶対に枠内に収まるサイズ）
  const boxSize = isPortrait ? 230 : 116;
  const centerLeft = (slideW - boxSize) / 2;

  // 2段目: QRコード配置用の目印ボックス（{{QR_CODE}}）
  const qrTop = cardTop + (isPortrait ? 72 : 46);
  const qrPlaceholder = slide.insertShape(SlidesApp.ShapeType.RECTANGLE, centerLeft, qrTop, boxSize, boxSize);
  qrPlaceholder.getFill().setSolidFill('#F8FAFC');
  qrPlaceholder.getBorder().getLineFill().setSolidFill('#E2E8F0');
  qrPlaceholder.getText().setText('{{QR_CODE}}');
  styleCenterText_(qrPlaceholder, 14, false, '#94A3B8');

  // 3段目: participantId（{{participantId}}）
  const idTop = qrTop + boxSize + (isPortrait ? 8 : 3);
  const idBox = slide.insertTextBox('{{participantId}}', cardLeft + 16, idTop, cardW - 32, isPortrait ? 36 : 28);
  styleCenterText_(idBox, isPortrait ? 22 : 18, true, '#111827');

  // 4段目: QRコードと同サイズのアイコン画像（{{ICON_IMAGE}}）
  const iconTop = idTop + (isPortrait ? 44 : 32);
  const iconBox = slide.insertShape(SlidesApp.ShapeType.RECTANGLE, centerLeft, iconTop, boxSize, boxSize);
  iconBox.getFill().setSolidFill('#F1F5F9');
  iconBox.getBorder().getLineFill().setSolidFill('#CBD5E1');
  iconBox.getText().setText('{{ICON_IMAGE}}');
  styleCenterText_(iconBox, 12, false, '#94A3B8');

  // 5段目: slackName（{{slackName}}）
  const nameTop = iconTop + boxSize + (isPortrait ? 12 : 6);
  const nameBox = slide.insertTextBox('{{slackName}}', cardLeft + 16, nameTop, cardW - 32, isPortrait ? 68 : 48);
  styleCenterText_(nameBox, isPortrait ? 24 : 20, true, '#111827');

  presentation.saveAndClose();
  return presId;
}

/**
 * スライド内テキストを中央揃え・Noto Sans JPで装飾するヘルパー
 */
function styleCenterText_(shape, fontSize, isBold, hexColor) {
  const textRange = shape.getText();
  textRange.getParagraphStyle().setParagraphAlignment(SlidesApp.ParagraphAlignment.CENTER);
  const style = textRange.getTextStyle();
  style.setFontFamily('Noto Sans JP');
  style.setFontSize(fontSize);
  style.setBold(isBold);
  style.setForegroundColor(hexColor);
}

/**
 * ② participants シートの B列（氏名）または C列（Slack表示名）が入力済みで
 * A列（参加ID）が空欄の行に対し、settings の qrPrefix＋重複しない3桁番号を自動採番する
 */
function assignMissingParticipantIds() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const settings = getSettingsMap_(ss);
  const prefix = String(settings.qrPrefix || '').trim();

  if (!prefix) {
    ui.alert('設定不足', 'settings シートに qrPrefix（例: T261219-）を設定してください。', ui.ButtonSet.OK);
    return;
  }

  const sheet = ss.getSheetByName(SHEET_NAMES.PARTICIPANTS);
  if (!sheet) {
    ui.alert('エラー', `シート「${SHEET_NAMES.PARTICIPANTS}」が見つかりません。`, ui.ButtonSet.OK);
    return;
  }

  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) {
    ui.alert('対象なし', 'participants シートにデータがありません。', ui.ButtonSet.OK);
    return;
  }

  const values = sheet.getRange(2, 1, lastRow - 1, COL.SLACK_NAME).getValues();
  const existingIds = new Set();

  // 既存の参加IDを収集して重複を防止
  values.forEach(row => {
    const id = String(row[COL.PARTICIPANT_ID - 1] || '').trim();
    if (id) {
      existingIds.add(id);
    }
  });

  let assignedCount = 0;
  const updatedColA = values.map(row => {
    const currentId = String(row[COL.PARTICIPANT_ID - 1] || '').trim();
    const name = String(row[COL.NAME - 1] || '').trim();
    const slackName = String(row[COL.SLACK_NAME - 1] || '').trim();

    if (currentId || (!name && !slackName)) {
      return [currentId];
    }

    const newId = generateUnique3DigitId_(prefix, existingIds);
    existingIds.add(newId);
    assignedCount++;
    return [newId];
  });

  if (assignedCount > 0) {
    sheet.getRange(2, COL.PARTICIPANT_ID, updatedColA.length, 1).setValues(updatedColA);
    SpreadsheetApp.flush();
  }

  console.log(`参加ID自動採番完了: ${assignedCount}件 (prefix=${prefix})`);
  ui.alert(
    '参加ID 自動採番結果',
    assignedCount > 0
      ? `A列が空欄の参加者へ ${assignedCount} 件の参加IDを採番しました！\n（Prefix: ${prefix}）\n\n続けて「③ 入場証QR画像（PNG）を一括生成」を実行してください。`
      : '採番対象の行はありませんでした（すでに全件入力済みか、氏名・Slack表示名が空欄です）。',
    ui.ButtonSet.OK
  );
}

/**
 * 既存IDと重複しない「prefix + 3桁番号（001〜999）」を生成するヘルパー
 * @param {string} prefix
 * @param {Set<string>} existingIds
 * @returns {string}
 */
function generateUnique3DigitId_(prefix, existingIds) {
  for (let attempt = 0; attempt < 2000; attempt++) {
    const num = Math.floor(Math.random() * 999) + 1;
    const suffix = String(num).padStart(3, '0');
    const candidate = `${prefix}${suffix}`;
    if (!existingIds.has(candidate)) {
      return candidate;
    }
  }
  // 万一ランダム試行で埋まった場合は先頭から空きを探索
  for (let num = 1; num <= 999; num++) {
    const candidate = `${prefix}${String(num).padStart(3, '0')}`;
    if (!existingIds.has(candidate)) {
      return candidate;
    }
  }
  throw new Error(`Prefix「${prefix}」の3桁番号（001〜999）がすべて使用済みです。`);
}

/**
 * ③ participants シートの N列（qrCodeUrl）が空欄の参加者を対象に、
 * 入場証カード画像（PNG）を一括生成して Google Drive に保存し、N列へURLを書き込む
 */
function generateQrCards() {
  const startTime = Date.now();
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const settings = getSettingsMap_(ss);

  if (!settings.qrSlideTemplateId || !settings.qrFolderId) {
    ui.alert('設定不足', '先にメニュー「① 初期セットアップ」を実行してください。', ui.ButtonSet.OK);
    return;
  }

  const sheet = ss.getSheetByName(SHEET_NAMES.PARTICIPANTS);
  if (!sheet) {
    ui.alert('エラー', `シート「${SHEET_NAMES.PARTICIPANTS}」が見つかりません。`, ui.ButtonSet.OK);
    return;
  }

  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) {
    ui.alert('対象なし', 'participants シートにデータがありません。', ui.ButtonSet.OK);
    return;
  }

  const values = sheet.getRange(2, 1, lastRow - 1, COL.QR_INFORMED_AT).getValues();
  const targetFolder = DriveApp.getFolderById(settings.qrFolderId);
  const eventTitle = `${settings.eventName || 'イベント'}参加証`;
  const templateFile = DriveApp.getFileById(settings.qrSlideTemplateId);

  let createdCount = 0;
  let skippedCount = 0;
  let stoppedByTime = false;

  for (let i = 0; i < values.length; i++) {
    // GAS 6分制限対策：4分半経過したら安全に中断
    if (Date.now() - startTime > MAX_EXECUTION_MS) {
      stoppedByTime = true;
      break;
    }

    const row = values[i];
    const rowNumber = i + 2;
    const participantId = String(row[COL.PARTICIPANT_ID - 1] || '').trim();
    const slackName = String(row[COL.SLACK_NAME - 1] || row[COL.NAME - 1] || '').trim();
    const category = String(row[COL.CATEGORY - 1] || '').trim();
    const feeAmount = String(row[COL.FEE_AMOUNT - 1] || '').trim();
    const regStatus = String(row[COL.REGISTRATION_STATUS - 1] || '').trim();
    const iconUrl = String(row[COL.ICON_URL - 1] || '').trim();
    const existingUrl = String(row[COL.QR_CODE_URL - 1] || '').trim();

    if (!participantId || existingUrl || regStatus === 'キャンセル') {
      skippedCount++;
      continue;
    }

    // 1名分の入場証PNGを生成してDriveに保存
    const pngBlob = renderAdmissionCardPng_(
      templateFile,
      targetFolder,
      eventTitle,
      participantId,
      slackName,
      iconUrl,
      settings.qrPrefix || '',
      category,
      feeAmount
    );
    const safeFileName = `${participantId}_${sanitizeFileName_(slackName || 'member')}.png`;
    pngBlob.setName(safeFileName);

    const savedFile = targetFolder.createFile(pngBlob);
    const fileUrl = savedFile.getUrl();

    // 途中中断しても再開できるよう、1件ごとにN列へ即時書き込み
    sheet.getRange(rowNumber, COL.QR_CODE_URL).setValue(fileUrl);
    SpreadsheetApp.flush();
    createdCount++;
    console.log(`QR入場証生成完了 (${rowNumber}行目): ${safeFileName}`);
  }

  const msg = stoppedByTime
    ? `実行時間の上限に近づいたため安全に中断しました。\n今回生成: ${createdCount}件（スキップ: ${skippedCount}件）\n\nもう一度「② 入場証QR画像（PNG）を一括生成」を実行すると、続きから再開します。`
    : `入場証PNGの生成が完了しました！\n今回生成: ${createdCount}件（スキップ: ${skippedCount}件）`;

  ui.alert('入場証PNG生成結果', msg, ui.ButtonSet.OK);
}

/**
 * テンプレートスライドを一時複製して文字＆QR画像を差し込み、Slides APIで高画質PNGを取得する
 * @param {GoogleAppsScript.Drive.File} templateFile
 * @param {GoogleAppsScript.Drive.Folder} tempFolder
 * @param {string} eventTitle
 * @param {string} participantId
 * @param {string} slackName
 * @returns {GoogleAppsScript.Base.Blob} PNG画像Blob
 */
function renderAdmissionCardPng_(templateFile, tempFolder, eventTitle, participantId, slackName, iconUrl, qrPrefix, category, feeAmount) {
  const tempCopy = templateFile.makeCopy(`_tmp_card_${participantId}_${Date.now()}`, tempFolder);
  const tempId = tempCopy.getId();

  try {
    const pres = SlidesApp.openById(tempId);
    const slide = pres.getSlides()[0];

    // 参加IDを prefix と suffix に分離
    let idPrefix = '';
    let idSuffix = participantId;
    const cleanPrefix = String(qrPrefix || '').trim();
    if (cleanPrefix && participantId.indexOf(cleanPrefix) === 0) {
      idPrefix = cleanPrefix;
      idSuffix = participantId.slice(cleanPrefix.length);
    } else {
      const dashIdx = participantId.lastIndexOf('-');
      if (dashIdx !== -1) {
        idPrefix = participantId.slice(0, dashIdx + 1);
        idSuffix = participantId.slice(dashIdx + 1);
      }
    }

    const metaParts = [];
    if (category) metaParts.push(category);
    if (feeAmount) metaParts.push(`参加費: ${feeAmount}円`);
    const categoryAndFee = metaParts.join(' / ');

    // {{idPrefix}}{{idSuffix}} の文字サイズ差別化（Prefixは小さくグレー、Suffixは大きく濃紺）
    const preShapes = slide.getShapes();
    for (let i = 0; i < preShapes.length; i++) {
      const tr = preShapes[i].getText();
      const rawTxt = tr.asString();
      if (rawTxt.indexOf('{{idPrefix}}') !== -1 || rawTxt.indexOf('{{idSuffix}}') !== -1) {
        tr.setText(`${idPrefix}${idSuffix}`);
        if (idPrefix) {
          tr.getRange(0, idPrefix.length).getTextStyle().setFontSize(16).setBold(true).setForegroundColor('#64748B');
        }
        if (idSuffix) {
          tr.getRange(idPrefix.length, idPrefix.length + idSuffix.length).getTextStyle().setFontSize(28).setBold(true).setForegroundColor('#0F172A');
        }
      }
    }

    // テキスト置換
    slide.replaceAllText('{{eventTitle}}', eventTitle);
    slide.replaceAllText('{{participantId}}', participantId);
    slide.replaceAllText('{{slackName}}', slackName);
    slide.replaceAllText('{{categoryAndFee}}', categoryAndFee);

    // {{QR_CODE}} プレースホルダーを探して高画質QRコードPNGに差し替え
    const qrApiUrl = `https://quickchart.io/qr?text=${encodeURIComponent(participantId)}&size=500&margin=2&ecLevel=M`;
    const qrResp = UrlFetchApp.fetch(qrApiUrl, { muteHttpExceptions: true });
    if (qrResp.getResponseCode() !== 200) {
      throw new Error(`QRコード画像生成APIエラー (HTTP ${qrResp.getResponseCode()})`);
    }
    const qrBlob = qrResp.getBlob().setName(`${participantId}_qr.png`);

    const shapes = slide.getShapes();
    let replacedQr = false;
    for (let i = 0; i < shapes.length; i++) {
      const shape = shapes[i];
      if (shape.getText().asString().indexOf('{{QR_CODE}}') !== -1) {
        const left = shape.getLeft();
        const top = shape.getTop();
        const width = shape.getWidth();
        const height = shape.getHeight();
        shape.remove();
        slide.insertImage(qrBlob, left, top, width, height);
        replacedQr = true;
        break;
      }
    }

    if (!replacedQr) {
      throw new Error('テンプレートスライド内に {{QR_CODE}} の配置枠が見つかりません。');
    }

    // {{ICON_IMAGE}} プレースホルダーがあれば D列のアイコン画像を差し込む（無ければ枠を消す）
    const shapesAfterQr = slide.getShapes();
    for (let i = 0; i < shapesAfterQr.length; i++) {
      const shape = shapesAfterQr[i];
      if (shape.getText().asString().indexOf('{{ICON_IMAGE}}') !== -1) {
        const left = shape.getLeft();
        const top = shape.getTop();
        const width = shape.getWidth();
        const height = shape.getHeight();
        shape.remove();
        if (iconUrl) {
          const iconBlob = fetchIconBlob_(iconUrl);
          if (iconBlob) {
            slide.insertImage(iconBlob, left, top, width, height);
          }
        }
        break;
      }
    }

    const pageId = slide.getObjectId();
    pres.saveAndClose();

    // Google Slides REST API で高画質（LARGE）サムネイルPNGを取得
    const thumbEndpoint = `https://slides.googleapis.com/v1/presentations/${tempId}/pages/${pageId}/thumbnail?thumbnailProperties.thumbnailSize=LARGE&thumbnailProperties.mimeType=PNG`;
    const thumbResp = UrlFetchApp.fetch(thumbEndpoint, {
      method: 'get',
      headers: { Authorization: `Bearer ${ScriptApp.getOAuthToken()}` },
      muteHttpExceptions: true
    });

    if (thumbResp.getResponseCode() !== 200) {
      throw new Error(`Slides Thumbnail API エラー (HTTP ${thumbResp.getResponseCode()}): ${thumbResp.getContentText()}`);
    }

    const thumbJson = JSON.parse(thumbResp.getContentText());
    const contentUrl = thumbJson.contentUrl;
    if (!contentUrl) {
      throw new Error('Slides Thumbnail API から画像URLを取得できませんでした。');
    }

    const imgResp = UrlFetchApp.fetch(contentUrl, { muteHttpExceptions: true });
    if (imgResp.getResponseCode() !== 200) {
      throw new Error(`PNG画像ダウンロードエラー (HTTP ${imgResp.getResponseCode()})`);
    }

    return imgResp.getBlob();
  } finally {
    // 一時作業スライドを必ずゴミ箱へ削除
    try {
      tempCopy.setTrashed(true);
    } catch (trashError) {
      console.warn(`一時スライドの削除に失敗: ${trashError.message}`);
    }
  }
}

/**
 * ③ テスト送信：settings の sendAttendantQr（Email / Slack）に応じて、
 * 自分の宛先へ先頭1名分の参加証PNGをテスト送信する（O列は更新しない）
 */
function sendTestQrCode() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const settings = getSettingsMap_(ss);
  const sendMethod = getSendMethod_(settings);

  let token = '';
  if (sendMethod === 'Slack') {
    token = getSlackBotToken_();
    if (!token) {
      ui.alert('トークン未設定', 'スクリプトプロパティに SLACK_BOT_TOKEN が設定されていません。操作手順書を確認してください。', ui.ButtonSet.OK);
      return;
    }
  }

  const promptTitle = sendMethod === 'Email'
    ? '参加証 Email テスト送信'
    : '参加証 Slack DM テスト送信';
  const promptBody = sendMethod === 'Email'
    ? 'テスト送信先となるご自身のメールアドレスを入力してください。\n※ participants シートの N列（qrCodeUrl）が入っている最初の1名分の入場証を送信します（O列は更新しません）。'
    : 'テスト送信先となるご自身の SlackユーザーID（例: U01234567）を入力してください。\n※ participants シートの N列（qrCodeUrl）が入っている最初の1名分の入場証を送信します（O列は更新しません）。';

  const promptRes = ui.prompt(promptTitle, promptBody, ui.ButtonSet.OK_CANCEL);
  if (promptRes.getSelectedButton() !== ui.Button.OK) return;

  const testTarget = promptRes.getResponseText().trim();
  if (!testTarget) {
    ui.alert('エラー', '送信先が入力されていません。', ui.ButtonSet.OK);
    return;
  }

  const sheet = ss.getSheetByName(SHEET_NAMES.PARTICIPANTS);
  if (!sheet) {
    ui.alert('エラー', `シート「${SHEET_NAMES.PARTICIPANTS}」が見つかりません。`, ui.ButtonSet.OK);
    return;
  }

  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) {
    ui.alert('エラー', 'participants シートにデータがありません。', ui.ButtonSet.OK);
    return;
  }

  const messageTemplate = getQrInformMessage_(ss);
  const eventName = settings.eventName || 'イベント';
  const values = sheet.getRange(2, 1, lastRow - 1, COL.QR_INFORMED_AT).getValues();

  for (let i = 0; i < values.length; i++) {
    const row = values[i];
    const qrUrl = String(row[COL.QR_CODE_URL - 1] || '').trim();
    if (!qrUrl) continue;

    const participantId = String(row[COL.PARTICIPANT_ID - 1] || '').trim();
    const slackName = String(row[COL.SLACK_NAME - 1] || row[COL.NAME - 1] || '').trim();
    const category = String(row[COL.CATEGORY - 1] || '').trim();
    const feeAmount = String(row[COL.FEE_AMOUNT - 1] || '').trim();
    const iconUrl = String(row[COL.ICON_URL - 1] || '').trim();

    if (sendMethod === 'Email') {
      const subject = `【テスト送信】【${eventName}】受付用QRコード（参加証）のお知らせ`;
      sendEmailWithLookupCard_(testTarget, subject, {
        eventName: eventName,
        qrPrefix: settings.qrPrefix || '',
        participantId: participantId,
        displayName: slackName,
        category: category,
        feeAmount: feeAmount,
        iconUrl: iconUrl,
        messageTemplate: messageTemplate,
        driveFileUrl: qrUrl
      });
      ui.alert('テスト送信完了', `メールアドレス「${testTarget}」宛てにテストメールを送信しました！\n受信トレイをご確認ください。`, ui.ButtonSet.OK);
    } else {
      const dmText = `【テスト送信】\n${slackName} さん\n\n${messageTemplate}\n参加ID: ${participantId}`;
      sendSlackDmWithDriveImage_(token, testTarget, dmText, qrUrl);
      ui.alert('テスト送信完了', `SlackユーザーID「${testTarget}」宛てにテストDMを送信しました！\nSlackで表示をご確認ください。`, ui.ButtonSet.OK);
    }
    return;
  }

  ui.alert('対象なし', 'N列（qrCodeUrl）が生成済みの参加者が1名もいません。先に「② 入場証QR画像（PNG）を一括生成」を実行してください。', ui.ButtonSet.OK);
}

/**
 * 旧メニュー名との互換用ラッパー
 */
function sendTestQrCodeDM() {
  sendTestQrCode();
}

/**
 * ④ 参加証を一斉送信する（settings の sendAttendantQr に応じて Email / Slack を自動切替）
 * 対象条件: N列（qrCodeUrl）あり ＆ O列（qrお知らせ）空欄 ＆ 宛先（Email または SlackユーザーID）あり
 */
function sendQrCodeNotifications() {
  const startTime = Date.now();
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const settings = getSettingsMap_(ss);
  const sendMethod = getSendMethod_(settings);

  let token = '';
  if (sendMethod === 'Slack') {
    token = getSlackBotToken_();
    if (!token) {
      ui.alert('トークン未設定', 'スクリプトプロパティに SLACK_BOT_TOKEN が設定されていません。操作手順書を確認してください。', ui.ButtonSet.OK);
      return;
    }
  }

  const sheet = ss.getSheetByName(SHEET_NAMES.PARTICIPANTS);
  if (!sheet) {
    ui.alert('エラー', `シート「${SHEET_NAMES.PARTICIPANTS}」が見つかりません。`, ui.ButtonSet.OK);
    return;
  }

  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) {
    ui.alert('対象なし', 'participants シートにデータがありません。', ui.ButtonSet.OK);
    return;
  }

  const messageTemplate = getQrInformMessage_(ss);
  const eventName = settings.eventName || 'イベント';
  const values = sheet.getRange(2, 1, lastRow - 1, COL.QR_INFORMED_AT).getValues();

  // 送信対象件数を事前カウントして確認ダイアログを表示
  let targetCount = 0;
  for (let i = 0; i < values.length; i++) {
    const row = values[i];
    const qrUrl = String(row[COL.QR_CODE_URL - 1] || '').trim();
    const informedAt = row[COL.QR_INFORMED_AT - 1];
    const dest = sendMethod === 'Email'
      ? String(row[COL.EMAIL - 1] || '').trim()
      : String(row[COL.SLACK_USER_ID - 1] || '').trim();
    const regStatus = String(row[COL.REGISTRATION_STATUS - 1] || '').trim();
    if (qrUrl && !informedAt && dest && regStatus !== 'キャンセル') {
      targetCount++;
    }
  }

  if (targetCount === 0) {
    const destColName = sendMethod === 'Email' ? 'E列（Email）' : 'D列（SlackユーザーID）';
    ui.alert('送信対象なし', `送付手段「${sendMethod}」での未送信対象者（N列あり・O列空欄・${destColName}あり）は 0名 です。`, ui.ButtonSet.OK);
    return;
  }

  const confirm = ui.alert(
    `参加証 一斉送信の確認（送付手段: ${sendMethod}）`,
    `対象者 ${targetCount}名 に受付用QRコード（PNG画像）を ${sendMethod} で送信します。\nよろしいですか？`,
    ui.ButtonSet.YES_NO
  );
  if (confirm !== ui.Button.YES) return;

  let sentCount = 0;
  let errorCount = 0;
  let stoppedByTime = false;

  for (let i = 0; i < values.length; i++) {
    if (Date.now() - startTime > MAX_EXECUTION_MS) {
      stoppedByTime = true;
      break;
    }

    const row = values[i];
    const rowNumber = i + 2;
    const participantId = String(row[COL.PARTICIPANT_ID - 1] || '').trim();
    const slackName = String(row[COL.SLACK_NAME - 1] || row[COL.NAME - 1] || '').trim();
    const category = String(row[COL.CATEGORY - 1] || '').trim();
    const feeAmount = String(row[COL.FEE_AMOUNT - 1] || '').trim();
    const iconUrl = String(row[COL.ICON_URL - 1] || '').trim();
    const dest = sendMethod === 'Email'
      ? String(row[COL.EMAIL - 1] || '').trim()
      : String(row[COL.SLACK_USER_ID - 1] || '').trim();
    const regStatus = String(row[COL.REGISTRATION_STATUS - 1] || '').trim();
    const qrUrl = String(row[COL.QR_CODE_URL - 1] || '').trim();
    const informedAt = row[COL.QR_INFORMED_AT - 1];

    if (!qrUrl || informedAt || !dest || regStatus === 'キャンセル') {
      continue;
    }

    try {
      if (sendMethod === 'Email') {
        const subject = `【${eventName}】受付用QRコード（参加証）のお知らせ`;
        sendEmailWithLookupCard_(dest, subject, {
          eventName: eventName,
          qrPrefix: settings.qrPrefix || '',
          participantId: participantId,
          displayName: slackName,
          category: category,
          feeAmount: feeAmount,
          iconUrl: iconUrl,
          messageTemplate: messageTemplate,
          driveFileUrl: qrUrl
        });
      } else {
        const dmText = `${slackName} さん\n\n${messageTemplate}\n参加ID: ${participantId}`;
        sendSlackDmWithDriveImage_(token, dest, dmText, qrUrl);
        // Slack API レートリミット対策（1秒待機）
        Utilities.sleep(1000);
      }

      // 送信成功したら即座にO列へタイムスタンプを記録（二重送信防止）
      sheet.getRange(rowNumber, COL.QR_INFORMED_AT).setValue(new Date());
      SpreadsheetApp.flush();
      sentCount++;
      console.log(`${sendMethod} 送信完了 (${rowNumber}行目): ${participantId}`);
    } catch (error) {
      errorCount++;
      console.error(`${sendMethod} 送信失敗 (${rowNumber}行目 / ${participantId}): ${error.message}`, error);
    }
  }

  const summary = stoppedByTime
    ? `実行時間上限に近づいたため安全に中断しました。\n送信完了: ${sentCount}件 / エラー: ${errorCount}件\nもう一度実行すると未送信の続きから再開します。`
    : `${sendMethod} 一斉送信が完了しました！\n送信完了: ${sentCount}件 / エラー: ${errorCount}件`;

  ui.alert(`参加証 ${sendMethod} 送信結果`, summary, ui.ButtonSet.OK);
}

/**
 * 旧メニュー名との互換用ラッパー
 */
function sendQrCodeDMs() {
  sendQrCodeNotifications();
}

/**
 * 自己照会画面（lookup.html）と同じデザインの参加証カードHTMLメールを送信する
 * （QRコード画像とアイコン画像をインライン埋め込みし、Drive上のPNG画像も添付）
 * @param {string} toEmail 送信先メールアドレス
 * @param {string} subject 件名
 * @param {Object} info 参加者・イベント情報
 */
function sendEmailWithLookupCard_(toEmail, subject, info) {
  const pid = String(info.participantId || '').trim();
  const displayName = String(info.displayName || '').trim();
  const eventName = String(info.eventName || 'イベント').trim();
  const messageTemplate = String(info.messageTemplate || '').trim();

  // 参加IDを prefix と suffix に分離
  let idPrefix = '';
  let idSuffix = pid;
  const qrPrefix = String(info.qrPrefix || '').trim();
  if (qrPrefix && pid.indexOf(qrPrefix) === 0) {
    idPrefix = qrPrefix;
    idSuffix = pid.slice(qrPrefix.length);
  } else {
    const dashIdx = pid.lastIndexOf('-');
    if (dashIdx !== -1) {
      idPrefix = pid.slice(0, dashIdx + 1);
      idSuffix = pid.slice(dashIdx + 1);
    }
  }

  // QRコードPNGを取得（メール本文にインライン埋め込み）
  const qrApiUrl = `https://quickchart.io/qr?text=${encodeURIComponent(pid)}&size=420&margin=2&ecLevel=M`;
  const qrResp = UrlFetchApp.fetch(qrApiUrl, { muteHttpExceptions: true });
  if (qrResp.getResponseCode() !== 200) {
    throw new Error(`QRコード画像取得エラー (HTTP ${qrResp.getResponseCode()})`);
  }
  const qrBlob = qrResp.getBlob().setName(`${pid}_qr.png`);

  const inlineImages = { qrCode: qrBlob };

  // アイコン画像があれば取得してインライン埋め込み
  let hasIcon = false;
  if (info.iconUrl) {
    const iconBlob = fetchIconBlob_(info.iconUrl);
    if (iconBlob) {
      inlineImages.memberIcon = iconBlob.setName(`${pid}_icon.png`);
      hasIcon = true;
    }
  }

  // Drive上の参加証PNGも添付ファイルとして同梱（任意保存用）
  const attachments = [];
  if (info.driveFileUrl) {
    const fileId = extractDriveFileId_(info.driveFileUrl);
    if (fileId) {
      try {
        attachments.push(DriveApp.getFileById(fileId).getBlob());
      } catch (e) {
        console.warn(`添付用PNG取得スキップ: ${e.message}`);
      }
    }
  }

  const metaParts = [];
  if (info.category) metaParts.push(info.category);
  if (info.feeAmount) metaParts.push(`参加費: ${info.feeAmount}円`);
  const metaText = metaParts.join(' / ');

  const esc = (s) => String(s || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');

  const metaHtml = metaText
    ? `<div style="margin:0 0 14px 0;"><span style="display:inline-block;font-size:13px;font-weight:700;padding:6px 14px;border-radius:9999px;background:#f1f5f9;color:#334155;">${esc(metaText)}</span></div>`
    : '';

  const iconHtml = hasIcon
    ? `<div style="margin:4px 0 16px 0;text-align:center;"><img src="cid:memberIcon" alt="参加者アイコン" width="210" style="width:210px;max-width:100%;height:auto;border-radius:16px;border:2px solid #cbd5e1;background:#f8fafc;display:inline-block;"></div>`
    : '';

  const messageHtml = messageTemplate
    ? `<p style="margin:0 0 16px 0;font-size:14px;line-height:1.6;color:#cbd5e1;">${esc(messageTemplate).replace(/\n/g, '<br>')}</p>`
    : '';

  const htmlBody = `
<div style="background:#0f172a;padding:24px 14px;font-family:'Hiragino Sans','Meiryo',sans-serif;">
  <div style="max-width:440px;margin:0 auto;">
    <p style="margin:0 0 10px 0;font-size:16px;font-weight:700;color:#f8fafc;">${esc(displayName)} さん</p>
    ${messageHtml}
    <div style="background:#ffffff;border-radius:20px;padding:24px 18px;text-align:center;color:#0f172a;box-shadow:0 12px 32px rgba(0,0,0,0.35);">
      <div style="font-size:16px;font-weight:800;color:#0f172a;margin-bottom:14px;">${esc(eventName)} 参加証</div>
      <div style="display:inline-block;padding:8px;background:#ffffff;border:1px solid #e2e8f0;border-radius:14px;margin-bottom:14px;max-width:100%;box-sizing:border-box;">
        <img src="cid:qrCode" alt="受付用QRコード" width="210" style="width:210px;max-width:100%;height:auto;aspect-ratio:1/1;display:block;margin:0 auto;">
      </div>
      <div style="margin-bottom:6px;line-height:1.2;">
        ${idPrefix ? `<span style="font-size:17px;font-weight:700;color:#64748b;margin-right:3px;font-family:monospace;">${esc(idPrefix)}</span>` : ''}
        <span style="font-size:32px;font-weight:900;color:#0f172a;letter-spacing:0.05em;font-family:monospace;">${esc(idSuffix)}</span>
      </div>
      <div style="font-size:20px;font-weight:800;color:#1d4ed8;margin-bottom:10px;">${esc(displayName)}</div>
      ${metaHtml}
      ${iconHtml}
      <div style="font-size:13px;color:#475569;line-height:1.6;background:#ecfdf5;border:1px solid #a7f3d0;border-radius:10px;padding:12px 14px;text-align:left;">
        <strong style="color:#0f172a;">【受付方法】</strong><br>
        1. このQRコードを入口の <strong>Chromebook（青画面）</strong> にかざしてチェックインしてください。<br>
        2. 続いて隣の受付担当へお進みいただき、参加費のお支払いをお願いします。
      </div>
    </div>
  </div>
</div>`.trim();

  const plainBody =
    `${displayName} さん\n\n` +
    `${messageTemplate}\n\n` +
    `【${eventName} 参加証】\n` +
    `参加ID: ${pid}\n` +
    (metaText ? `${metaText}\n` : '') +
    `\n【受付方法】\n` +
    `1. このQRコードを入口の Chromebook（青画面） にかざしてチェックインしてください。\n` +
    `2. 続いて隣の受付担当へお進みいただき、参加費のお支払いをお願いします。`;

  MailApp.sendEmail({
    to: toEmail,
    subject: subject,
    body: plainBody,
    htmlBody: htmlBody,
    inlineImages: inlineImages,
    attachments: attachments
  });
}

/**
 * Slack DM チャンネルを開き、Google Drive 上のPNG画像を直接添付して送信する
 * （Slack現行仕様: conversations.open → files.getUploadURLExternal → バイナリPOST → files.completeUploadExternal）
 * @param {string} token Slack Bot Token
 * @param {string} slackUserId 送信先SlackユーザーID
 * @param {string} initialComment お知らせ文面
 * @param {string} driveFileUrl Google Drive ファイルURL
 */
function sendSlackDmWithDriveImage_(token, slackUserId, initialComment, driveFileUrl) {
  const fileId = extractDriveFileId_(driveFileUrl);
  if (!fileId) {
    throw new Error(`Google Drive のファイルIDを抽出できませんでした: ${driveFileUrl}`);
  }

  const driveFile = DriveApp.getFileById(fileId);
  const blob = driveFile.getBlob();
  const bytes = blob.getBytes();
  const fileName = driveFile.getName() || 'admission_card.png';

  // 1. DMチャンネルIDを取得（conversations.open）
  const openResp = UrlFetchApp.fetch('https://slack.com/api/conversations.open', {
    method: 'post',
    contentType: 'application/json; charset=utf-8',
    headers: { Authorization: `Bearer ${token}` },
    payload: JSON.stringify({ users: slackUserId }),
    muteHttpExceptions: true
  });
  const openJson = JSON.parse(openResp.getContentText());
  if (!openJson.ok || !openJson.channel || !openJson.channel.id) {
    throw new Error(`conversations.open 失敗: ${openJson.error || openResp.getContentText()}`);
  }
  const dmChannelId = openJson.channel.id;

  // 2. アップロード用URLを発行（files.getUploadURLExternal）
  const getUrlResp = UrlFetchApp.fetch('https://slack.com/api/files.getUploadURLExternal', {
    method: 'post',
    headers: { Authorization: `Bearer ${token}` },
    payload: {
      filename: fileName,
      length: String(bytes.length)
    },
    muteHttpExceptions: true
  });
  const getUrlJson = JSON.parse(getUrlResp.getContentText());
  if (!getUrlJson.ok || !getUrlJson.upload_url || !getUrlJson.file_id) {
    throw new Error(`files.getUploadURLExternal 失敗: ${getUrlJson.error || getUrlResp.getContentText()}`);
  }

  // 3. 発行されたURLへPNGバイナリをPOST
  const uploadResp = UrlFetchApp.fetch(getUrlJson.upload_url, {
    method: 'post',
    contentType: 'application/octet-stream',
    payload: bytes,
    muteHttpExceptions: true
  });
  if (uploadResp.getResponseCode() !== 200) {
    throw new Error(`画像バイナリ送信失敗 (HTTP ${uploadResp.getResponseCode()})`);
  }

  // 4. DMチャンネルへファイル添付＋お知らせ文面を確定投稿（files.completeUploadExternal）
  const completeResp = UrlFetchApp.fetch('https://slack.com/api/files.completeUploadExternal', {
    method: 'post',
    contentType: 'application/json; charset=utf-8',
    headers: { Authorization: `Bearer ${token}` },
    payload: JSON.stringify({
      files: [{ id: getUrlJson.file_id, title: fileName }],
      channel_id: dmChannelId,
      initial_comment: initialComment
    }),
    muteHttpExceptions: true
  });
  const completeJson = JSON.parse(completeResp.getContentText());
  if (!completeJson.ok) {
    throw new Error(`files.completeUploadExternal 失敗: ${completeJson.error || completeResp.getContentText()}`);
  }
}

/**
 * settings の sendAttendantQr から送付手段（'Email' または 'Slack'）を判定する
 * @param {Object} settings
 * @returns {'Email'|'Slack'}
 */
function getSendMethod_(settings) {
  const raw = String((settings && settings.sendAttendantQr) || '').trim().toLowerCase();
  if (raw === 'slack') {
    return 'Slack';
  }
  return 'Email';
}

/**
 * settings シートから fieldName → value（C列）のマップを取得する
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @returns {Object}
 */
function getSettingsMap_(ss) {
  const sheet = ss.getSheetByName(SHEET_NAMES.SETTINGS);
  const map = {};
  if (!sheet) return map;

  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return map;

  const values = sheet.getRange(2, 1, lastRow - 1, 3).getValues();
  for (let i = 0; i < values.length; i++) {
    const fieldName = String(values[i][1] || '').trim();
    const val = String(values[i][2] || '').trim();
    if (fieldName) {
      map[fieldName] = val;
    }
  }
  return map;
}

/**
 * settings シートの指定 fieldName の値を更新、存在しなければ末尾に追加する
 */
function upsertSettingRow_(ss, label, fieldName, value) {
  const sheet = ss.getSheetByName(SHEET_NAMES.SETTINGS);
  if (!sheet) return;

  const lastRow = sheet.getLastRow();
  if (lastRow >= 2) {
    const fieldNames = sheet.getRange(2, 2, lastRow - 1, 1).getValues();
    for (let i = 0; i < fieldNames.length; i++) {
      if (String(fieldNames[i][0] || '').trim() === fieldName) {
        sheet.getRange(i + 2, 3).setValue(value);
        return;
      }
    }
  }
  sheet.appendRow([label, fieldName, value]);
}

/**
 * お知らせ文面を取得する（settings シートの informQrCode または C12 を参照）
 */
function getQrInformMessage_(ss) {
  const settings = getSettingsMap_(ss);
  if (settings.informQrCode) return settings.informQrCode;

  const sheet = ss.getSheetByName(SHEET_NAMES.SETTINGS);
  if (sheet) {
    const c12 = String(sheet.getRange('C12').getValue() || '').trim();
    if (c12) return c12;
  }
  return 'イベントにご参加ありがとうございます。受付用QRコードをお送りします。当日受付にてご提示ください。';
}

/**
 * スクリプトプロパティから Slack Bot Token を取得する
 * @returns {string}
 */
function getSlackBotToken_() {
  return String(PropertiesService.getScriptProperties().getProperty('SLACK_BOT_TOKEN') || '').trim();
}

/**
 * Google Drive のURLからファイルIDを抽出する
 * @param {string} url
 * @returns {string}
 */
function extractDriveFileId_(url) {
  const str = String(url || '').trim();
  const matchD = str.match(/\/d\/([a-zA-Z0-9_-]+)/);
  if (matchD) return matchD[1];
  const matchId = str.match(/[?&]id=([a-zA-Z0-9_-]+)/);
  if (matchId) return matchId[1];
  return '';
}

/**
 * ファイル名に使えない記号を安全な文字に置換する
 * @param {string} name
 * @returns {string}
 */
function sanitizeFileName_(name) {
  return String(name || '').replace(/[\\/:*?"<>|\s]+/g, '_');
}


/**
 * D列のアイコンアドレス（Google Drive URL または画像URL）から画像Blobを取得する
 * @param {string} iconUrl
 * @returns {GoogleAppsScript.Base.Blob|null}
 */
function fetchIconBlob_(iconUrl) {
  try {
    const fileId = extractDriveFileId_(iconUrl);
    if (fileId) {
      return DriveApp.getFileById(fileId).getBlob();
    }
    if (/^https?:\/\//i.test(iconUrl)) {
      const resp = UrlFetchApp.fetch(iconUrl, { muteHttpExceptions: true });
      if (resp.getResponseCode() === 200) {
        return resp.getBlob();
      }
    }
  } catch (err) {
    console.warn(`アイコン画像の取得をスキップしました (${iconUrl}): ${err.message}`);
  }
  return null;
}
