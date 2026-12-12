const CATS = [
  "店頭販売",
  "EC・通販",
  "制作・受託",
  "仕入",
  "家賃・光熱費",
  "広告宣伝費",
  "外注費",
  "通信・ソフト費",
  "その他",
];
const DATA = [
  ["2026-10-03", "income", "店頭販売", "豆・ドリンク店頭売上", 128000],
  ["2026-10-08", "expense", "仕入", "コーヒー生豆仕入れ", 54000],
  ["2026-10-15", "income", "EC・通販", "オンラインショップ売上", 86400],
  ["2026-10-22", "expense", "家賃・光熱費", "店舗家賃 10月", 80000],
  [
    "2026-10-28",
    "income",
    "制作・受託",
    "ロゴ制作（架空クライアントA）",
    120000,
  ],
  ["2026-11-02", "expense", "広告宣伝費", "SNS広告費", 12500],
  ["2026-11-09", "income", "店頭販売", "豆・ドリンク店頭売上", 135500],
  ["2026-11-14", "expense", "仕入", 'パッケージ資材 "限定", ギフト用', 31800],
  ["2026-11-20", "income", "EC・通販", "オンラインショップ売上", 92300],
  ["2026-11-25", "expense", "外注費", "デザイン外注費", 45000],
  ["2026-12-01", "income", "制作・受託", "LP制作（架空クライアントB）", 180000],
  ["2026-12-05", "expense", "家賃・光熱費", "店舗家賃 12月", 80000],
  ["2026-12-09", "income", "店頭販売", "年末ギフト販売", 152000],
  ["2026-12-11", "expense", "通信・ソフト費", "会計ソフト年額", 9800],
];
let rows = DATA.map((r, i) => ({
  id: "seed-" + i,
  date: r[0],
  type: r[1],
  category: r[2],
  description: r[3],
  amount: r[4],
}));
const $ = (id) => document.getElementById(id),
  money = (n) => "¥" + Math.abs(n).toLocaleString("ja-JP"),
  esc = (s) =>
    String(s).replace(
      /[&<>"']/g,
      (c) =>
        ({
          "&": "&amp;",
          "<": "&lt;",
          ">": "&gt;",
          '"': "&quot;",
          "'": "&#39;",
        })[c],
    );
let nextId = 1;
function localDate() {
  const d = new Date();
  return [
    d.getFullYear(),
    String(d.getMonth() + 1).padStart(2, "0"),
    String(d.getDate()).padStart(2, "0"),
  ].join("-");
}
const GAS = String.raw`/**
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
}`;
function filtered() {
  let m = $("filter-month").value,
    t = $("filter-type").value,
    c = $("filter-category").value,
    k = $("filter-keyword").value.trim().toLocaleLowerCase("ja");
  return rows
    .filter(
      (r) =>
        (!m || r.date.startsWith(m)) &&
        (!t || r.type === t) &&
        (!c || r.category === c) &&
        (!k ||
          (r.description + " " + r.category)
            .toLocaleLowerCase("ja")
            .includes(k)),
    )
    .sort((a, b) => b.date.localeCompare(a.date));
}
function opts() {
  let cats = [...new Set([...CATS, ...rows.map((r) => r.category)])];
  let old = $("filter-category").value;
  $("filter-category").innerHTML =
    '<option value="">すべて</option>' +
    cats.map((c) => "<option>" + esc(c) + "</option>").join("");
  $("filter-category").value = old;
  $("f-category").innerHTML = cats
    .map((c) => "<option>" + esc(c) + "</option>")
    .join("");
}
function compactMoney(n) {
  return n >= 10000 ? "¥" + (n / 10000).toFixed(1).replace(/\.0$/, "") + "万" : money(n);
}
function render() {
  opts();
  let a = filtered(),
    sales = a
      .filter((r) => r.type === "income")
      .reduce((s, r) => s + r.amount, 0),
    exp = a
      .filter((r) => r.type === "expense")
      .reduce((s, r) => s + r.amount, 0),
    profit = sales - exp;
  $("kpi-sales").textContent = money(sales);
  $("kpi-expense").textContent = money(exp);
  $("kpi-profit").textContent = (profit < 0 ? "−" : "") + money(profit);
  $("kpi-profit").classList.toggle("negative", profit < 0);
  $("kpi-margin").textContent = sales
    ? ((profit / sales) * 100).toFixed(1) + "%"
    : "—";
  $("kpi-margin").classList.toggle("negative", sales > 0 && profit < 0);
  $("kpi-count").innerHTML = a.length + '<span class="unit">件</span>';
  let m = $("filter-month").value;
  $("period-label").textContent = m ? m.replace("-", "年") + "月" : "全期間";
  $("ledger-count").textContent = a.length + "件";
  $("ledger-body").innerHTML = a
    .map(
      (r) =>
        '<tr class="ledger-row"><td class="date-cell">' +
        esc(r.date) +
        '</td><td><span class="type-pill ' +
        (r.type === "expense" ? "expense" : "") +
        '">' +
        (r.type === "income" ? "売上" : "経費") +
        '</span></td><td><span class="category-pill">' +
        esc(r.category) +
        '</span></td><td class="desc-cell">' +
        esc(r.description) +
        '</td><td class="amount-cell">' +
        money(r.amount) +
        '</td><td class="row-actions"><button class="btn-delete" data-id="' +
        esc(r.id) +
        '" type="button" aria-label="' +
        esc(r.date + " " + r.description + " を削除") +
        '">×</button></td></tr>',
    )
    .join("");
  $("empty-state").hidden = !!a.length;
  $("btn-csv").disabled = !a.length;
  let months = [
      ...new Set([
        "2026-10",
        "2026-11",
        "2026-12",
        ...rows.map((r) => r.date.slice(0, 7)),
      ]),
    ].sort(),
    monthSelect = $("filter-month"),
    selectedMonth = monthSelect.value;
  monthSelect.innerHTML =
    '<option value="">全期間</option>' +
    months
      .map(
        (k) =>
          '<option value="' +
          k +
          '">' +
          k.slice(0, 4) +
          "年" +
          Number(k.slice(5)) +
          "月</option>",
      )
      .join("");
  monthSelect.value = selectedMonth;
  let mv = months.map((k) => [
      k,
      ...["income", "expense"].map((t) =>
        a
          .filter((r) => r.date.startsWith(k) && r.type === t)
          .reduce((s, r) => s + r.amount, 0),
      ),
    ]),
    max = Math.max(1, ...mv.flatMap((x) => x.slice(1)));
  $("chart-monthly").innerHTML = mv.every((x) => !x[1] && !x[2])
    ? '<div class="chart-empty">表示できる取引がありません</div>'
    : mv
        .map(
          (x) =>
            '<div class="month-column"><div class="month-bars"><span class="bar-wrap"><b class="bar-value">' + compactMoney(x[1]) + '</b><i class="bar sales-bar" style="height:' +
            Math.max(x[1] ? 4 : 0, (x[1] / max) * 100) +
            '%"></i></span><span class="bar-wrap"><b class="bar-value">' + compactMoney(x[2]) + '</b><i class="bar expense-bar" style="height:' +
            Math.max(x[2] ? 4 : 0, (x[2] / max) * 100) +
            '%"></i></span></div><div class="month-label">' +
            x[0].slice(5) +
            "月</div></div>",
        )
        .join("");
  $("chart-monthly").setAttribute(
    "aria-label",
    "月別売上・経費の概要。" +
      mv
        .map((x) => x[0] + " 売上 " + x[1] + "円、経費 " + x[2] + "円")
        .join("。"),
  );
  let totals = {};
  a.forEach((r) => (totals[r.category] = (totals[r.category] || 0) + r.amount));
  let ent = Object.entries(totals).sort((x, y) => y[1] - x[1]),
    cm = Math.max(1, ...ent.map((x) => x[1]));
  $("chart-category").innerHTML = ent.length
    ? ent
        .map(
          ([n, v]) =>
            '<div class="category-row"><span class="category-name">' +
            esc(n) +
            '</span><div class="category-track"><div class="category-fill" style="width:' +
            (v / cm) * 100 +
            '%"></div></div><span class="category-value">' +
            money(v) +
            "</span></div>",
        )
        .join("")
    : '<div class="chart-empty">表示できる取引がありません</div>';
  $("chart-category").setAttribute(
    "aria-label",
    "カテゴリ別取引金額の概要。" +
      ent.map(([n, v]) => n + " " + v + "円").join("。"),
  );
}
$("add-form").addEventListener("submit", (e) => {
  e.preventDefault();
  let date = $("f-date").value,
    type = $("f-type").value,
    category = $("f-category").value,
    description = $("f-desc").value.trim(),
    amount = Number($("f-amount").value),
    err = $("form-error");
  if (
    !date ||
    !/^\d{4}-\d{2}-\d{2}$/.test(date) ||
    !Number.isFinite(Date.parse(date + "T00:00:00Z")) ||
    new Date(date + "T00:00:00Z").toISOString().slice(0, 10) !== date
  ) {
    err.textContent = "有効な日付を入力してください。";
    return;
  }
  if (
    !["income", "expense"].includes(type) ||
    !category ||
    !description ||
    !Number.isSafeInteger(amount) ||
    amount <= 0
  ) {
    err.textContent =
      "種別・カテゴリ・内容を入力し、金額は正の整数にしてください。";
    return;
  }
  rows.push({
    id: "new-" + nextId++,
    date,
    type,
    category,
    description,
    amount,
  });
  err.textContent = "";
  e.target.reset();
  $("f-date").value = localDate();
  render();
});
$("ledger-body").addEventListener("click", (e) => {
  let b = e.target.closest(".btn-delete");
  if (b) {
    rows = rows.filter((r) => r.id !== b.dataset.id);
    render();
  }
});
["filter-month", "filter-type", "filter-category"].forEach((id) =>
  $(id).addEventListener("change", render),
);
$("filter-keyword").addEventListener("input", render);
$("btn-reset").addEventListener("click", () => {
  rows = DATA.map((r, i) => ({
    id: "seed-" + i,
    date: r[0],
    type: r[1],
    category: r[2],
    description: r[3],
    amount: r[4],
  }));
  ["filter-month", "filter-type", "filter-category", "filter-keyword"].forEach(
    (id) => ($(id).value = ""),
  );
  $("form-error").textContent = "";
  $("add-form").reset();
  $("f-date").value = localDate();
  render();
});
const csv = (v, safe = false) => {
  let x = String(v ?? "");
  if (safe && /^[=+@-]/.test(x)) x = "'" + x;
  return '"' + x.replace(/"/g, '""') + '"';
};
$("btn-csv").addEventListener("click", () => {
  let result = filtered();
  if (!result.length) return;
  let content = [
      ["日付", "種別", "カテゴリ", "内容", "金額"],
      ...result.map((r) => [
        r.date,
        r.type === "income" ? "売上" : "経費",
        r.category,
        r.description,
        r.amount,
      ]),
    ]
      .map((r) => r.map((v, i) => csv(v, i < 4)).join(","))
      .join("\r\n"),
    url = URL.createObjectURL(
      new Blob(["\uFEFF", content], { type: "text/csv;charset=utf-8" }),
    ),
    a = document.createElement("a");
  a.href = url;
  a.download = "取引台帳.csv";
  a.click();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
});
$("gas-code").textContent = GAS;
$("btn-copy-gas").addEventListener("click", async () => {
  let f = $("copy-feedback");
  try {
    if (!navigator.clipboard?.writeText) throw 0;
    await navigator.clipboard.writeText(GAS);
    f.textContent = "コピーしました";
  } catch (_) {
    let t = document.createElement("textarea");
    t.value = GAS;
    t.style.position = "fixed";
    t.style.opacity = "0";
    document.body.appendChild(t);
    t.select();
    try {
      document.execCommand("copy");
      f.textContent = "コピーしました";
    } catch (e) {
      f.textContent = "コピーできませんでした";
    }
    t.remove();
  }
  setTimeout(() => (f.textContent = ""), 2500);
});
$("f-date").value = localDate();
render();
