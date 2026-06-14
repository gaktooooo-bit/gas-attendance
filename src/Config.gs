/**
 * Config.gs
 * ------------------------------------------------------------------
 * このファイルだけ編集すれば、本体コードを触らず挙動を変えられます。
 *
 * ■ 仕組み
 *   スプレッドシート上部の「勤怠」メニューから出勤/退勤を打刻 →「勤怠ログ」へ記録。
 *   月次集計シートを自動生成。前日の「退勤打刻漏れ」を毎朝チェックして通知。
 *   打刻者は実行中のGoogleアカウント（メール）で識別します。
 * ------------------------------------------------------------------
 */

const CONFIG = {
  // ── シート名 ─────────────────────────────────────────────
  LOG_SHEET_NAME: '勤怠ログ',
  SUMMARY_SHEET_NAME: '月次集計',

  // ── 休憩時間（自動で差し引く分）──────────────────────────
  // 例: 60 なら勤務時間から60分を控除（0で控除なし）
  BREAK_MINUTES: 60,

  // ── 打刻漏れアラート ─────────────────────────────────────
  MISSING_PUNCH_ALERT: {
    ENABLED: true,
    TO: Session.getActiveUser().getEmail(), // 管理者/本人の通知先
    SLACK_ENABLED: false,
  },

  // ── 列マッピング（勤怠ログ・1行目の見出し）──────────────────
  COLUMNS: {
    DATE: '日付',
    STAFF: '氏名',       // 実行ユーザーのメールが入る
    CLOCK_IN: '出勤',
    CLOCK_OUT: '退勤',
    WORK_HOURS: '勤務時間', // 自動計算（時間・小数）
    NOTE: '備考',
  },

  ADMIN_EMAIL: Session.getActiveUser().getEmail(),
};

function getSlackWebhookUrl_() {
  return PropertiesService.getScriptProperties().getProperty('SLACK_WEBHOOK_URL');
}
