/**
 * GASのエントリポイント。
 *
 * スプレッドシートを読み、設定シートの条件に合う行を抽出して
 * Slack / Discord / LINE へ通知する。
 *
 * 判定ロジックは logic.js の純粋関数に分離してあるため、
 * このファイルは「GASのAPIを呼ぶだけ」に保っている。
 */

const SETTINGS_SHEET_NAME = '設定';
const NOTIFIED_COLUMN_NAME = '通知済み';

/** スプレッドシートを開いたときにメニューを追加する。 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('通知ツール')
    .addItem('今すぐ条件をチェックして通知', 'checkAndNotify')
    .addItem('通知内容をプレビュー（送信しない）', 'previewMessage')
    .addSeparator()
    .addItem('毎朝9時の自動実行を設定', 'setupDailyTrigger')
    .addItem('自動実行を解除', 'removeTriggers')
    .addToUi();
}

/** 設定シートから設定値とルールを読み込む。 */
function loadSettings() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SETTINGS_SHEET_NAME);
  if (!sheet) {
    throw new Error(`「${SETTINGS_SHEET_NAME}」シートが見つかりません。README の手順をご確認ください。`);
  }

  // B1:B5 に基本設定、A8以降に条件を書く想定（READMEに記載）
  const targetSheetName = String(sheet.getRange('B1').getValue()).trim();
  const title = String(sheet.getRange('B2').getValue()).trim() || '条件に該当する行があります';
  const columnsRaw = String(sheet.getRange('B3').getValue()).trim();
  const markNotified = String(sheet.getRange('B4').getValue()).trim() === 'する';

  if (!targetSheetName) {
    throw new Error('設定シートのB1に、チェック対象のシート名を入力してください。');
  }

  const ruleRows = sheet.getRange('A8:C50').getValues();
  const rules = parseRules(dropEmptyRows(ruleRows));
  if (rules.length === 0) {
    throw new Error('設定シートに条件が1つも入力されていません（A8以降）。');
  }

  return {
    targetSheetName: targetSheetName,
    title: title,
    columns: columnsRaw ? columnsRaw.split(',').map(function (s) { return s.trim(); }) : [],
    markNotified: markNotified,
    rules: rules,
  };
}

/** 対象シートを読み、条件に合う行を返す。 */
function collectMatchedRows(settings) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(settings.targetSheetName);
  if (!sheet) {
    throw new Error(`シート「${settings.targetSheetName}」が見つかりません。`);
  }

  const values = sheet.getDataRange().getValues();
  if (values.length < 2) return { sheet: sheet, matched: [], header: [] };

  const header = values[0];
  const rows = dropEmptyRows(values.slice(1));
  const rowObjects = toObjects(header, rows);

  let candidates = rowObjects;
  // 「通知済み」列があり、重複通知を防ぐ設定なら、未通知の行だけを対象にする
  if (settings.markNotified && header.indexOf(NOTIFIED_COLUMN_NAME) !== -1) {
    candidates = rowObjects.filter(function (row) {
      return String(row[NOTIFIED_COLUMN_NAME] ?? '').trim() === '';
    });
  }

  const matched = filterRows(candidates, settings.rules, new Date());
  return { sheet: sheet, matched: matched, header: header };
}

/** メインの処理。トリガーからも呼ばれる。 */
function checkAndNotify() {
  const settings = loadSettings();
  const result = collectMatchedRows(settings);

  const message = buildMessage(result.matched, {
    title: settings.title,
    columns: settings.columns,
    sheetUrl: SpreadsheetApp.getActiveSpreadsheet().getUrl(),
  });

  if (message === null) {
    Logger.log('該当する行がないため通知しませんでした。');
    return;
  }

  sendNotifications(message);

  if (settings.markNotified) {
    markRowsAsNotified(result.sheet, result.header, result.matched);
  }
  Logger.log(`通知しました（該当 ${result.matched.length} 件）`);
}

/** 送信せずに内容だけ確認する。 */
function previewMessage() {
  const settings = loadSettings();
  const result = collectMatchedRows(settings);
  const message = buildMessage(result.matched, {
    title: settings.title,
    columns: settings.columns,
  });
  SpreadsheetApp.getUi().alert(message === null ? '該当する行はありません。' : message);
}

/** 通知済み列にタイムスタンプを書き込み、次回以降は通知しないようにする。 */
function markRowsAsNotified(sheet, header, matched) {
  const columnIndex = header.indexOf(NOTIFIED_COLUMN_NAME);
  if (columnIndex === -1) return;

  const stamp = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd HH:mm');
  matched.forEach(function (row) {
    sheet.getRange(row.__rowNumber, columnIndex + 1).setValue(stamp);
  });
}

// ---------------------------------------------------------------------------
// 通知先
// 送信先はスクリプトプロパティに保存する（コードに直接書かない）
// ---------------------------------------------------------------------------

function sendNotifications(message) {
  const props = PropertiesService.getScriptProperties();
  const webhookUrl = props.getProperty('WEBHOOK_URL');
  const lineToken = props.getProperty('LINE_CHANNEL_ACCESS_TOKEN');

  if (!webhookUrl && !lineToken) {
    throw new Error(
      '通知先が設定されていません。スクリプトプロパティに WEBHOOK_URL または LINE_CHANNEL_ACCESS_TOKEN を設定してください。'
    );
  }
  if (webhookUrl) sendWebhook(webhookUrl, message);
  if (lineToken) sendLineBroadcast(lineToken, message);
}

/** Slack / Discord 互換のWebhook送信。 */
function sendWebhook(url, message) {
  const payload = { text: message, content: message }; // Slack: text / Discord: content
  const response = UrlFetchApp.fetch(url, {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify(payload),
    muteHttpExceptions: true,
  });
  const code = response.getResponseCode();
  if (code >= 300) {
    throw new Error(`Webhook送信に失敗しました（HTTP ${code}）: ${response.getContentText()}`);
  }
}

/**
 * LINE Messaging API でブロードキャスト送信する。
 * ※ LINE Notify は2025年3月末で提供終了のため、Messaging API を使用している。
 */
function sendLineBroadcast(channelAccessToken, message) {
  const response = UrlFetchApp.fetch('https://api.line.me/v2/bot/message/broadcast', {
    method: 'post',
    contentType: 'application/json',
    headers: { Authorization: 'Bearer ' + channelAccessToken },
    payload: JSON.stringify({ messages: [{ type: 'text', text: message }] }),
    muteHttpExceptions: true,
  });
  const code = response.getResponseCode();
  if (code >= 300) {
    throw new Error(`LINE送信に失敗しました（HTTP ${code}）: ${response.getContentText()}`);
  }
}

// ---------------------------------------------------------------------------
// 定期実行トリガー
// ---------------------------------------------------------------------------

function setupDailyTrigger() {
  removeTriggers();
  ScriptApp.newTrigger('checkAndNotify').timeBased().atHour(9).everyDays(1).create();
  SpreadsheetApp.getUi().alert('毎朝9時台に自動チェックするよう設定しました。');
}

function removeTriggers() {
  ScriptApp.getProjectTriggers().forEach(function (trigger) {
    if (trigger.getHandlerFunction() === 'checkAndNotify') {
      ScriptApp.deleteTrigger(trigger);
    }
  });
}
