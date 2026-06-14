/**
 * SeedData.gs  ―  テストデータ投入（デモ・動作確認用）
 * ------------------------------------------------------------------
 * seedSampleData を1回実行すると、「勤怠ログ」シートを作成し、
 * 今月のサンプル打刻を入れます（前日分に「退勤漏れ」も1件含む）。
 * ------------------------------------------------------------------
 */
function seedSampleData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(CONFIG.LOG_SHEET_NAME);
  if (sheet) ss.deleteSheet(sheet);
  sheet = ss.insertSheet(CONFIG.LOG_SHEET_NAME);

  const headers = ['日付', '氏名', '出勤', '退勤', '勤務時間', '備考'];
  sheet.appendRow(headers);
  sheet.setFrozenRows(1);

  const today = new Date();
  const day = function (offset) {
    const d = new Date(today.getFullYear(), today.getMonth(), today.getDate() + offset);
    return Utilities.formatDate(d, 'Asia/Tokyo', 'yyyy/MM/dd');
  };
  // 休憩控除後の勤務時間（9:00-18:00, 休憩60分 → 8.0h）
  const H = function (inT, outT) {
    const toMin = function (s) { const m = s.match(/(\d+):(\d+)/); return +m[1] * 60 + +m[2]; };
    let diff = toMin(outT) - toMin(inT) - CONFIG.BREAK_MINUTES;
    return Math.round((Math.max(diff, 0) / 60) * 10) / 10;
  };

  const A = 'tanaka@example.com';
  const B = 'sato@example.com';
  const rows = [
    [day(-3), A, '09:00', '18:00', H('09:00', '18:00'), ''],
    [day(-3), B, '10:00', '19:30', H('10:00', '19:30'), ''],
    [day(-2), A, '09:05', '17:45', H('09:05', '17:45'), ''],
    [day(-2), B, '09:00', '18:00', H('09:00', '18:00'), ''],
    [day(-1), A, '09:00', '',       '', '※退勤打刻漏れ（アラート対象）'], // 退勤なし
    [day(-1), B, '09:30', '18:15', H('09:30', '18:15'), ''],
  ];
  sheet.getRange(2, 1, rows.length, headers.length).setValues(rows);
  sheet.setColumnWidth(2, 200);
  sheet.setColumnWidth(6, 220);

  Logger.log('サンプル投入完了。buildMonthlySummary で集計、checkMissingPunches で前日の打刻漏れ通知を確認できます。');
}
