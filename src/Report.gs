/**
 * Report.gs  ―  月次集計 ＋ 打刻漏れアラート
 * ------------------------------------------------------------------
 * buildMonthlySummary: 今月の勤怠を氏名ごとに集計して「月次集計」シートへ。
 * checkMissingPunches: 前日の「出勤あり・退勤なし」を検出して通知（日次トリガー）。
 * ------------------------------------------------------------------
 */

/**
 * 【初回のみ実行】打刻漏れチェックの日次トリガー（毎朝7時台）を登録。
 */
function setupTriggers() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'checkMissingPunches') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('checkMissingPunches')
    .timeBased().atHour(7).everyDays(1).create();
  Logger.log('日次トリガーを登録しました（毎朝7時台・打刻漏れチェック）。');
}

/**
 * 今月分を氏名ごとに集計し「月次集計」シートへ出力。
 */
function buildMonthlySummary() {
  try {
    const log = getLogSheet_();
    const map = headerMap_(log);
    const lastRow = log.getLastRow();

    const ym = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM');
    const agg = {}; // staff -> {days, hours}

    for (var row = 2; row <= lastRow; row++) {
      const d = log.getRange(row, map.DATE).getValue();
      const dLabel = d instanceof Date ? Utilities.formatDate(d, 'Asia/Tokyo', 'yyyy/MM') : String(d).slice(0, 7).replace('/', '/');
      if (String(dLabel).slice(0, 7) !== ym) continue;

      const staff = String(log.getRange(row, map.STAFF).getValue());
      const hours = Number(log.getRange(row, map.WORK_HOURS).getValue()) || 0;
      if (!staff) continue;
      if (!agg[staff]) agg[staff] = { days: 0, hours: 0 };
      agg[staff].days += 1;
      agg[staff].hours += hours;
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sum = ss.getSheetByName(CONFIG.SUMMARY_SHEET_NAME);
    if (sum) sum.clear(); else sum = ss.insertSheet(CONFIG.SUMMARY_SHEET_NAME);

    sum.appendRow(['対象月', ym]);
    sum.appendRow(['氏名', '出勤日数', '合計勤務時間(h)']);
    Object.keys(agg).forEach(function (staff) {
      sum.appendRow([staff, agg[staff].days, Math.round(agg[staff].hours * 10) / 10]);
    });
    sum.setColumnWidth(1, 220);

    SpreadsheetApp.getActiveSpreadsheet().toast(ym + ' の集計を更新しました。', '勤怠', 5);
  } catch (err) { handleError_('buildMonthlySummary', err); }
}

/**
 * 前日の打刻漏れ（出勤あり・退勤なし）を検出して通知。
 */
function checkMissingPunches() {
  try {
    const log = getLogSheet_();
    const map = headerMap_(log);
    const lastRow = log.getLastRow();
    if (lastRow < 2) return;

    const y = new Date(); y.setDate(y.getDate() - 1);
    const yLabel = Utilities.formatDate(y, 'Asia/Tokyo', 'yyyy/MM/dd');

    const missing = [];
    for (var row = 2; row <= lastRow; row++) {
      const d = log.getRange(row, map.DATE).getValue();
      const dLabel = d instanceof Date ? Utilities.formatDate(d, 'Asia/Tokyo', 'yyyy/MM/dd') : String(d);
      if (dLabel !== yLabel) continue;

      const inV = log.getRange(row, map.CLOCK_IN).getValue();
      const outV = log.getRange(row, map.CLOCK_OUT).getValue();
      if (inV && !outV) {
        missing.push(String(log.getRange(row, map.STAFF).getValue()));
      }
    }

    if (missing.length === 0) { Logger.log('打刻漏れなし（' + yLabel + '）'); return; }
    notifyMissing_(yLabel, missing);
  } catch (err) { handleError_('checkMissingPunches', err); }
}

/** 打刻漏れを通知（メール / Slack）。 */
function notifyMissing_(dateLabel, staffList) {
  if (!CONFIG.MISSING_PUNCH_ALERT.ENABLED) return;
  const body = [
    dateLabel + ' に退勤打刻がない記録があります。',
    '',
    '対象: ' + staffList.join(', '),
    '',
    '「勤怠ログ」で退勤時刻を補記してください。',
  ].join('\n');

  MailApp.sendEmail({
    to: CONFIG.MISSING_PUNCH_ALERT.TO,
    subject: '【勤怠】打刻漏れの確認（' + dateLabel + '）',
    body: body,
  });

  if (CONFIG.MISSING_PUNCH_ALERT.SLACK_ENABLED) {
    const url = getSlackWebhookUrl_();
    if (url) UrlFetchApp.fetch(url, {
      method: 'post', contentType: 'application/json',
      payload: JSON.stringify({ text: ':warning: 退勤打刻漏れ（' + dateLabel + '）: ' + staffList.join(', ') }),
      muteHttpExceptions: true,
    });
  }
}
