/**
 * Menu.gs  ―  スプレッドシートに「勤怠」メニューを追加
 * ------------------------------------------------------------------
 * ボタン感覚で打刻・集計できるよう、開くと上部にメニューが出ます。
 * ------------------------------------------------------------------
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('勤怠')
    .addItem('出勤打刻', 'clockIn')
    .addItem('退勤打刻', 'clockOut')
    .addSeparator()
    .addItem('今月の集計を更新', 'buildMonthlySummary')
    .addToUi();
}
