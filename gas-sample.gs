/**
 * 月次レポート作成サンプル（Googleスプレッドシート + Google Apps Script）
 * 「入力」シートの明細（A:日付 B:種別 C:カテゴリ D:内容 E:金額）を集計し、
 * 「月次集計」シート・CSV・PDF・メール下書きを自動で作成します。
 * ※架空サンプルです。outputFolderId は自分のフォルダIDに置き換えてください。
 */
const CONFIG = {
  inputSheet: '入力',
  summarySheet: '月次集計',
  outputFolderId: 'REPLACE_WITH_FOLDER_ID',
  timezone: 'Asia/Tokyo',
};

/** スプレッドシートを開いたときにメニューを追加する */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('月次レポート')
    .addItem('集計・CSV/PDF出力', 'buildMonthlyReport')
    .addToUi();
}

/** メイン処理: 集計 → CSV/PDF出力 → メール下書き作成 */
function buildMonthlyReport() {
  const ss = SpreadsheetApp.getActive();
  const input = ss.getSheetByName(CONFIG.inputSheet);
  if (!input || input.getLastRow() < 2) {
    throw new Error('入力シートにデータがありません。');
  }

  // 1) 明細を読み込み、日付と金額が正しい行だけを対象にする
  const data = input
    .getRange(2, 1, input.getLastRow() - 1, 5)
    .getValues()
    .filter((r) => r[0] instanceof Date && Number(r[4]) > 0);

  // 2) 当月分だけ抽出して売上・経費を集計する
  const month = Utilities.formatDate(new Date(), CONFIG.timezone, 'yyyy-MM');
  const selected = data.filter(
    (r) => Utilities.formatDate(r[0], CONFIG.timezone, 'yyyy-MM') === month
  );
  const totals = selected.reduce(
    (acc, r) => {
      if (r[1] === '売上') acc.sales += Number(r[4]);
      if (r[1] === '経費') acc.expense += Number(r[4]);
      return acc;
    },
    { sales: 0, expense: 0 }
  );

  // 3) 「月次集計」シートに結果を書き出す
  const summary = ss.getSheetByName(CONFIG.summarySheet) || ss.insertSheet(CONFIG.summarySheet);
  summary.clear();
  summary.getRange(1, 1, 1, 4).setValues([['月', '売上', '経費', '収支']]);
  summary
    .getRange(2, 1, 1, 4)
    .setValues([[month, totals.sales, totals.expense, totals.sales - totals.expense]]);
  summary.getRange('B2:D2').setNumberFormat('¥#,##0;[Red]-¥#,##0');

  // 4) CSV（Excel文字化け防止のBOM付き）とPDFをDriveに保存する
  const folder = DriveApp.getFolderById(CONFIG.outputFolderId);
  const csvRows = [
    ['日付', '種別', 'カテゴリ', '内容', '金額'],
    ...selected.map((r) => [
      Utilities.formatDate(r[0], CONFIG.timezone, 'yyyy-MM-dd'),
      ...r.slice(1),
    ]),
  ];
  const csv = csvRows.map((r) => r.map(csvEscape).join(',')).join('\r\n');
  const stamp = month.replace('-', '');
  folder.createFile(Utilities.newBlob('\uFEFF' + csv, 'text/csv', '月次_' + stamp + '.csv'));
  folder.createFile(
    DriveApp.getFileById(ss.getId()).getAs(MimeType.PDF).setName('月次_' + stamp + '.pdf')
  );

  // 5) 自分宛てのメール下書きを作る（送信はしない）
  GmailApp.createDraft(
    Session.getActiveUser().getEmail(),
    '月次レポート ' + month,
    '月次集計を作成しました。売上: ' + totals.sales + '円 / 経費: ' + totals.expense + '円'
  );
}

/** CSV用エスケープ（RFC4180: 全項目を"で囲み、"は""にする） */
function csvEscape(v) {
  const s =
    v instanceof Date
      ? Utilities.formatDate(v, CONFIG.timezone, 'yyyy-MM-dd')
      : String(v == null ? '' : v);
  return '"' + s.replace(/"/g, '""') + '"';
}
