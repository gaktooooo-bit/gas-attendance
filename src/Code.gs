/**
 * Code.gs  ―  打刻処理（出勤 / 退勤）
 * ------------------------------------------------------------------
 * メニュー「勤怠」から呼ばれ、「勤怠ログ」に当日の打刻を記録します。
 * 打刻者は実行中のGoogleアカウント（メール）で識別します。
 * ------------------------------------------------------------------
 */

/** 出勤打刻。 */
function clockIn() {
  try {
    const ctx = todayContext_();
    let row = findTodayRow_(ctx);
    if (!row) row = appendRow_(ctx);

    const cur = ctx.sheet.getRange(row, ctx.map.CLOCK_IN).getValue();
    if (cur) { toast_('すでに出勤打刻済みです（' + cur + '）'); return; }

    ctx.sheet.getRange(row, ctx.map.CLOCK_IN).setValue(ctx.nowLabel);
    toast_('出勤を記録しました：' + ctx.nowLabel);
  } catch (err) { handleError_('clockIn', err); }
}

/** 退勤打刻（勤務時間も計算）。 */
function clockOut() {
  try {
    const ctx = todayContext_();
    const row = findTodayRow_(ctx);
    if (!row) { toast_('本日の出勤打刻がありません。先に出勤打刻してください。'); return; }

    const inLabel = ctx.sheet.getRange(row, ctx.map.CLOCK_IN).getValue();
    if (!inLabel) { toast_('本日の出勤打刻がありません。'); return; }

    ctx.sheet.getRange(row, ctx.map.CLOCK_OUT).setValue(ctx.nowLabel);

    const hours = workHours_(String(inLabel), ctx.nowLabel);
    ctx.sheet.getRange(row, ctx.map.WORK_HOURS).setValue(hours);
    toast_('退勤を記録しました：' + ctx.nowLabel + '（勤務 ' + hours + 'h）');
  } catch (err) { handleError_('clockOut', err); }
}

/* ── 共通 ───────────────────────────────────────────────── */

/** 今日の打刻に使う文脈（シート・列マップ・ユーザー・時刻）をまとめて返す。 */
function todayContext_() {
  const sheet = getLogSheet_();
  const map = headerMap_(sheet);
  const now = new Date();
  return {
    sheet: sheet, map: map,
    user: Session.getActiveUser().getEmail() || '(不明)',
    dateLabel: Utilities.formatDate(now, 'Asia/Tokyo', 'yyyy/MM/dd'),
    nowLabel: Utilities.formatDate(now, 'Asia/Tokyo', 'HH:mm'),
  };
}

/** 当日・本人の行番号を返す（無ければ null）。 */
function findTodayRow_(ctx) {
  const lastRow = ctx.sheet.getLastRow();
  for (var row = 2; row <= lastRow; row++) {
    const d = ctx.sheet.getRange(row, ctx.map.DATE).getValue();
    const s = ctx.sheet.getRange(row, ctx.map.STAFF).getValue();
    const dLabel = d instanceof Date ? Utilities.formatDate(d, 'Asia/Tokyo', 'yyyy/MM/dd') : String(d);
    if (dLabel === ctx.dateLabel && String(s) === ctx.user) return row;
  }
  return null;
}

/** 当日・本人の新規行を追加して行番号を返す。 */
function appendRow_(ctx) {
  ctx.sheet.appendRow([ctx.dateLabel, ctx.user, '', '', '', '']);
  return ctx.sheet.getLastRow();
}

/** "HH:mm" 2つから勤務時間（時間・小数1桁、休憩控除）を計算。 */
function workHours_(inLabel, outLabel) {
  const toMin = function (s) {
    const m = String(s).match(/(\d{1,2}):(\d{2})/);
    return m ? Number(m[1]) * 60 + Number(m[2]) : 0;
  };
  let diff = toMin(outLabel) - toMin(inLabel) - CONFIG.BREAK_MINUTES;
  if (diff < 0) diff = 0;
  return Math.round((diff / 60) * 10) / 10;
}

function getLogSheet_() {
  const s = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.LOG_SHEET_NAME);
  if (!s) throw new Error('シート「' + CONFIG.LOG_SHEET_NAME + '」が見つかりません。seedSampleData を実行してください。');
  return s;
}

function headerMap_(sheet) {
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const map = {};
  Object.keys(CONFIG.COLUMNS).forEach(function (key) {
    const idx = headers.indexOf(CONFIG.COLUMNS[key]);
    if (idx >= 0) map[key] = idx + 1;
  });
  return map;
}

function toast_(msg) {
  SpreadsheetApp.getActiveSpreadsheet().toast(msg, '勤怠', 5);
}
