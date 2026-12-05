/**
 * 出張報告書 自動作成システム（Googleフォーム × スプレッドシート × GAS）
 *
 * できること
 *   1. setup() を1回実行すると、フォーム・スプレッドシート・保存フォルダ・トリガーを自動作成
 *   2. フォームが送信されるたびに、テンプレートから報告書シートを作成
 *   3. 報告書をPDF化してGoogleドライブに保存
 *   4. 一覧シートに記録し、担当者へPDF付きメールで通知
 */

// ===== 設定 =====
const CONFIG = {
  APP_NAME: '出張報告書システム',
  TEMPLATE_SHEET: 'テンプレート',
  LIST_SHEET: '報告書一覧',
  // 通知先。空なら実行ユーザー自身に送る
  NOTIFY_EMAIL: '',
  DEPARTMENTS: ['営業部', '開発部', '総務部', '経理部', 'その他'],
  TIMEZONE: 'Asia/Tokyo',
};

// フォームの質問タイトル（報告書への転記に使うキー）
const Q = {
  NAME: '氏名',
  DEPT: '部署',
  DEST: '出張先',
  START: '出張開始日',
  END: '出張終了日',
  PURPOSE: '目的',
  TRANSPORT: '交通費（円）',
  HOTEL: '宿泊費（円）',
  ALLOWANCE: '日当（円）',
  REPORT: '報告内容',
};

const PROP = PropertiesService.getScriptProperties();

// ===== 初期セットアップ（最初に1回だけ実行） =====
function setup() {
  if (PROP.getProperty('SPREADSHEET_ID')) {
    throw new Error('セットアップ済みです。やり直す場合は resetSetup() を実行してください。');
  }

  // 1. スプレッドシート
  const ss = SpreadsheetApp.create(CONFIG.APP_NAME);
  buildTemplateSheet_(ss);
  buildListSheet_(ss);

  // 2. フォーム（回答先をスプレッドシートに設定）
  const form = buildForm_();
  form.setDestination(FormApp.DestinationType.SPREADSHEET, ss.getId());

  // 初期の「シート1」は不要なので削除（回答シートは自動で追加される）
  const defaultSheet = ss.getSheetByName('シート1') || ss.getSheetByName('Sheet1');
  if (defaultSheet && ss.getSheets().length > 1) ss.deleteSheet(defaultSheet);

  // 3. PDF保存フォルダ
  const folder = DriveApp.createFolder(CONFIG.APP_NAME + '_PDF');

  // 4. フォーム送信トリガー
  ScriptApp.newTrigger('onFormSubmit').forForm(form).onFormSubmit().create();

  PROP.setProperties({
    SPREADSHEET_ID: ss.getId(),
    FORM_ID: form.getId(),
    FOLDER_ID: folder.getId(),
  });

  Logger.log('セットアップ完了');
  Logger.log('フォーム（回答用）: ' + form.getPublishedUrl());
  Logger.log('フォーム（編集用）: ' + form.getEditUrl());
  Logger.log('スプレッドシート : ' + ss.getUrl());
  Logger.log('PDF保存フォルダ  : ' + folder.getUrl());
}

// ===== フォーム送信時の処理 =====
function onFormSubmit(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30 * 1000); // 同時送信時のシート名の重複を防ぐ
  try {
    const answers = toAnswerMap_(e.response);
    const ss = SpreadsheetApp.openById(PROP.getProperty('SPREADSHEET_ID'));

    const reportSheet = createReportSheet_(ss, answers);
    SpreadsheetApp.flush(); // 書き込みを確定させてからPDF化

    const pdf = exportSheetAsPdf_(ss, reportSheet);
    const folder = DriveApp.getFolderById(PROP.getProperty('FOLDER_ID'));
    const file = folder.createFile(pdf);

    appendToList_(ss, answers, reportSheet, file);
    notify_(answers, file);
  } catch (err) {
    console.error(err);
    MailApp.sendEmail(getNotifyEmail_(), '[' + CONFIG.APP_NAME + '] エラーが発生しました', String(err.stack || err));
    throw err;
  } finally {
    lock.releaseLock();
  }
}

// ===== 動作確認用：テスト回答を1件送信 =====
function sendTestResponse() {
  const form = FormApp.openById(PROP.getProperty('FORM_ID'));
  const sample = {};
  sample[Q.NAME] = '山田 太郎';
  sample[Q.DEPT] = '開発部';
  sample[Q.DEST] = '大阪支社';
  sample[Q.START] = '2026-12-10';
  sample[Q.END] = '2026-12-11';
  sample[Q.PURPOSE] = '新システム導入の打ち合わせ';
  sample[Q.TRANSPORT] = '29000';
  sample[Q.HOTEL] = '12000';
  sample[Q.ALLOWANCE] = '4000';
  sample[Q.REPORT] = '導入スケジュールについて合意。\n次回は1月中旬に現地テストを実施予定。';

  const response = form.createResponse();
  form.getItems().forEach(function (item) {
    const value = sample[item.getTitle()];
    if (value === undefined) return;
    switch (item.getType()) {
      case FormApp.ItemType.TEXT:
        response.withItemResponse(item.asTextItem().createResponse(value));
        break;
      case FormApp.ItemType.PARAGRAPH_TEXT:
        response.withItemResponse(item.asParagraphTextItem().createResponse(value));
        break;
      case FormApp.ItemType.LIST:
        response.withItemResponse(item.asListItem().createResponse(value));
        break;
      case FormApp.ItemType.DATE: {
        const p = value.split('-').map(Number);
        // 正午にしておくと、プロジェクトのタイムゾーンが日本以外でも日付がずれない
        response.withItemResponse(item.asDateItem().createResponse(new Date(p[0], p[1] - 1, p[2], 12)));
        break;
      }
    }
  });
  response.submit();
  Logger.log('テスト回答を送信しました。数十秒後にスプレッドシートとメールを確認してください。');
}

// ===== セットアップ情報のリセット（作成済みファイルは削除しない） =====
function resetSetup() {
  ScriptApp.getProjectTriggers().forEach(function (t) { ScriptApp.deleteTrigger(t); });
  PROP.deleteAllProperties();
  Logger.log('トリガーと設定を削除しました。作成済みのフォーム等は手動で削除してください。');
}

// ===================================================================
// 以下、内部処理
// ===================================================================

function buildForm_() {
  const form = FormApp.create(CONFIG.APP_NAME)
    .setDescription('出張後に入力してください。送信すると報告書（PDF）が自動で作成されます。')
    .setConfirmationMessage('送信ありがとうございました。報告書を作成しました。');

  const yen = FormApp.createTextValidation()
    .requireWholeNumber()
    .setHelpText('半角数字で入力してください（例: 12000）')
    .build();

  form.addTextItem().setTitle(Q.NAME).setRequired(true);
  form.addListItem().setTitle(Q.DEPT).setChoiceValues(CONFIG.DEPARTMENTS).setRequired(true);
  form.addTextItem().setTitle(Q.DEST).setRequired(true);
  form.addDateItem().setTitle(Q.START).setRequired(true);
  form.addDateItem().setTitle(Q.END).setRequired(true);
  form.addParagraphTextItem().setTitle(Q.PURPOSE).setRequired(true);
  form.addTextItem().setTitle(Q.TRANSPORT).setValidation(yen).setRequired(true);
  form.addTextItem().setTitle(Q.HOTEL).setValidation(yen).setRequired(true);
  form.addTextItem().setTitle(Q.ALLOWANCE).setValidation(yen).setRequired(true);
  form.addParagraphTextItem().setTitle(Q.REPORT).setRequired(true);
  return form;
}

function buildTemplateSheet_(ss) {
  const sh = ss.insertSheet(CONFIG.TEMPLATE_SHEET);

  sh.setColumnWidth(1, 110);
  sh.setColumnWidths(2, 3, 150);

  sh.getRange('A1:D1').merge().setValue('出張報告書')
    .setFontSize(18).setFontWeight('bold').setHorizontalAlignment('center');

  const labels = [
    ['A3', '報告日'], ['A4', '氏名'], ['C4', '部署'], ['A5', '出張先'],
    ['A6', '期間'], ['A7', '目的'], ['A9', '経費'], ['A10', '交通費'],
    ['A11', '宿泊費'], ['A12', '日当'], ['A13', '合計'], ['A15', '報告内容'],
  ];
  labels.forEach(function (l) {
    sh.getRange(l[0]).setValue(l[1]).setFontWeight('bold').setBackground('#e8eef7');
  });

  sh.getRange('B5:D5').merge();
  sh.getRange('B6:D6').merge();
  sh.getRange('B7:D7').merge().setWrap(true).setVerticalAlignment('top');
  sh.setRowHeight(7, 45);
  sh.getRange('B10:B13').setNumberFormat('¥#,##0');
  sh.getRange('B13').setFormula('=SUM(B10:B12)').setFontWeight('bold');
  sh.getRange('A16:D24').merge().setWrap(true).setVerticalAlignment('top');

  sh.getRange('A3:D7').setBorder(true, true, true, true, true, true);
  sh.getRange('A10:B13').setBorder(true, true, true, true, true, true);
  sh.getRange('A15:D24').setBorder(true, true, true, true, false, false);
  return sh;
}

function buildListSheet_(ss) {
  const sh = ss.insertSheet(CONFIG.LIST_SHEET, 0);
  sh.appendRow(['作成日時', '氏名', '部署', '出張先', '期間', '経費合計', '報告書シート', 'PDF']);
  sh.getRange('1:1').setFontWeight('bold').setBackground('#e8eef7');
  sh.setFrozenRows(1);
  return sh;
}

/** フォーム回答を { 質問タイトル: 回答 } の形にする */
function toAnswerMap_(formResponse) {
  const map = {};
  formResponse.getItemResponses().forEach(function (r) {
    map[r.getItem().getTitle()] = r.getResponse();
  });
  return map;
}

function createReportSheet_(ss, a) {
  const template = ss.getSheetByName(CONFIG.TEMPLATE_SHEET);
  const now = new Date();
  const name = Utilities.formatDate(now, CONFIG.TIMEZONE, 'yyyyMMdd_HHmmss') + '_' + a[Q.NAME];
  const sh = template.copyTo(ss).setName(name);

  sh.getRange('B3').setValue(Utilities.formatDate(now, CONFIG.TIMEZONE, 'yyyy/MM/dd'));
  sh.getRange('B4').setValue(a[Q.NAME]);
  sh.getRange('D4').setValue(a[Q.DEPT]);
  sh.getRange('B5').setValue(a[Q.DEST]);
  sh.getRange('B6').setValue(formatPeriod_(a[Q.START], a[Q.END]));
  sh.getRange('B7').setValue(a[Q.PURPOSE]);
  sh.getRange('B10').setValue(Number(a[Q.TRANSPORT]));
  sh.getRange('B11').setValue(Number(a[Q.HOTEL]));
  sh.getRange('B12').setValue(Number(a[Q.ALLOWANCE]));
  sh.getRange('A16').setValue(a[Q.REPORT]);
  return sh;
}

/** "2026-12-10" と "2026-12-11" → "2026/12/10 〜 2026/12/11（2日間）" */
function formatPeriod_(start, end) {
  // Dateに変換せず文字列のまま扱い、タイムゾーンによる日付ずれを防ぐ
  const p = function (s) { return s.split('-').map(Number); };
  const s = p(start), e = p(end);
  const days = Math.round(
    (Date.UTC(e[0], e[1] - 1, e[2]) - Date.UTC(s[0], s[1] - 1, s[2])) / 86400000) + 1;
  const f = function (str) { return str.replace(/-/g, '/'); };
  return f(start) + ' 〜 ' + f(end) + (days > 0 ? '（' + days + '日間）' : '');
}

function exportSheetAsPdf_(ss, sheet) {
  const url = 'https://docs.google.com/spreadsheets/d/' + ss.getId() + '/export'
    + '?format=pdf&size=A4&portrait=true&fitw=true'
    + '&gridlines=false&printtitle=false&sheetnames=false&pagenum=UNDEFINED'
    + '&gid=' + sheet.getSheetId();
  const res = UrlFetchApp.fetch(url, {
    headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() },
    muteHttpExceptions: true,
  });
  if (res.getResponseCode() !== 200) {
    throw new Error('PDF出力に失敗しました（HTTP ' + res.getResponseCode() + '）');
  }
  return res.getBlob().setName(sheet.getName() + '.pdf');
}

function appendToList_(ss, a, reportSheet, pdfFile) {
  const total = Number(a[Q.TRANSPORT]) + Number(a[Q.HOTEL]) + Number(a[Q.ALLOWANCE]);
  const sheetUrl = ss.getUrl() + '#gid=' + reportSheet.getSheetId();
  const list = ss.getSheetByName(CONFIG.LIST_SHEET);
  list.appendRow([
    new Date(), a[Q.NAME], a[Q.DEPT], a[Q.DEST],
    formatPeriod_(a[Q.START], a[Q.END]), total,
    '=HYPERLINK("' + sheetUrl + '","開く")',
    '=HYPERLINK("' + pdfFile.getUrl() + '","PDF")',
  ]);
  list.getRange(list.getLastRow(), 6).setNumberFormat('¥#,##0');
}

function notify_(a, pdfFile) {
  const subject = '[' + CONFIG.APP_NAME + '] ' + a[Q.NAME] + 'さんの出張報告書（' + a[Q.DEST] + '）';
  const body = [
    a[Q.NAME] + 'さん（' + a[Q.DEPT] + '）から出張報告書が提出されました。',
    '',
    '出張先: ' + a[Q.DEST],
    '期間  : ' + formatPeriod_(a[Q.START], a[Q.END]),
    '目的  : ' + a[Q.PURPOSE],
    '',
    'PDF: ' + pdfFile.getUrl(),
  ].join('\n');
  MailApp.sendEmail(getNotifyEmail_(), subject, body, { attachments: [pdfFile.getBlob()] });
}

function getNotifyEmail_() {
  return CONFIG.NOTIFY_EMAIL || Session.getEffectiveUser().getEmail();
}
