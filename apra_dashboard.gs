/**
 * ============================================================
 *  apra Inc. / 信販ファネル ダッシュボード 集計スクリプト
 * ============================================================
 *  目的:rawdata_kintone シートから集計を行い、
 *       dashboard_metrics シートに結果を書き出す
 *
 *  実行頻度:平日 9〜21時、毎時0分(トリガーで設定)
 *  保守担当:財務経理ユニット長
 *
 *  ============================================================
 *  シート構成
 *  ============================================================
 *  - rawdata_kintone   : kintoneから自動連携されるrawdata
 *  - dashboard_metrics : このスクリプトが書き出す集計結果(新規作成)
 *
 *  ============================================================
 *  集計の前提
 *  ============================================================
 *  ストック(累積残高):
 *    凍結プール = 信販非承認 × 決済方法に「信販会社」を含む × 面談結果が「契約」 × 信販着金額=0
 *    1社凍結 / 2社凍結 / 全凍結 の3カテゴリで分解
 *
 *  フロー(月次の流量):
 *    本来ベース = 信販承認は「信販承認日」、自社ローン締結は「契約予定日」、信販試行は「二次審査開始日時」
 *    コホートベース = その月に二次審査開始したレコードを集団とし、現ステータスで分解
 *
 *  自社ローン締結の定義:
 *    決済方法に「自社ローン」を含む × 面談結果が「契約」or「プロジェクト進行」
 *
 *  ============================================================
 */

// ============================================================
// 設定値(変更が必要な場合はここを修正)
// ============================================================

const RAW_SHEET_NAME = 'rawdata_kintone';      // raw データのシート名
const OUT_SHEET_NAME = 'dashboard_metrics';    // 集計結果の出力先シート名

// rawdata の列名(spreadsheetの1行目に対応する必要あり)
const COL = {
  recordId:       'レコードID',
  meetingResult:  '面談結果',         // 「契約」「プロジェクト進行」など
  paymentMethod:  '決済方法',         // 「現金」「クレジットカード」「信販会社」「自社ローン」など複合可
  contractDate:   '契約予定日',
  shinpanStatus:  '信販支払い状況',   // 「信販承認」「信販1社非承認」「信販2社非承認」「信販全非承認」など
  shinpanApprovalDate: '信販承認日',
  shinpanArrival: '信販着金額',
  reviewStartDate: '二次審査開始日時',
  shinpan1Status: '審査状況_1社目',
};

// 進行中とみなすステータス(コホート集計で「進行中」に振り分ける)
const IN_PROGRESS_STATUSES = [
  '信販本人確認待ち',
  '信販1社目案内中',
  '信販1社目審査中',
  '信販2社目案内中',
  '信販2社目審査中',
  '信販3社目審査中',
];

// ============================================================
// メイン処理
// ============================================================

/**
 * メインエントリポイント
 * トリガーから呼ばれる
 */
function updateDashboard() {
  const startTime = new Date();
  Logger.log('=== ダッシュボード更新開始: ' + startTime + ' ===');

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const rawSheet = ss.getSheetByName(RAW_SHEET_NAME);
    if (!rawSheet) {
      throw new Error('rawdataシート「' + RAW_SHEET_NAME + '」が見つかりません');
    }

    // rawdata を全件読み込み
    const rawData = readRawData(rawSheet);
    Logger.log('rawdata 読み込み完了: ' + rawData.length + '件');

    // 集計実行
    const metrics = computeAllMetrics(rawData);
    Logger.log('集計完了: ' + metrics.length + '指標');

    // 出力シートに書き出し
    writeMetricsSheet(ss, metrics);
    Logger.log('シート書き出し完了');

    const elapsed = (new Date() - startTime) / 1000;
    Logger.log('=== 更新完了: ' + elapsed + '秒 ===');

  } catch (e) {
    Logger.log('エラー: ' + e.message);
    Logger.log(e.stack);
    // エラー時は通知しても良い(任意で MailApp.sendEmail などを追加)
    throw e;
  }
}

// ============================================================
// rawdata 読み込み
// ============================================================

/**
 * rawdata シートを読み込み、各行をオブジェクト化した配列を返す
 * 例: [{レコードID: "abc", 面談結果: "契約", ...}, ...]
 */
function readRawData(sheet) {
  const values = sheet.getDataRange().getValues();
  if (values.length < 2) return [];

  const headers = values[0];
  const rows = values.slice(1);

  return rows.map(row => {
    const obj = {};
    headers.forEach((h, i) => obj[h] = row[i]);
    return obj;
  });
}

// ============================================================
// ヘルパー関数
// ============================================================

/**
 * 値が「契約」or「プロジェクト進行」のとき true
 */
function isSignedDeal(record) {
  const r = record[COL.meetingResult];
  return r === '契約' || r === 'プロジェクト進行';
}

/**
 * 決済方法に指定キーワードを含むか
 * 例: "信販会社" / "自社ローン" / "信販会社, RM対応中" など
 */
function paymentIncludes(record, keyword) {
  const p = record[COL.paymentMethod];
  if (!p) return false;
  return String(p).indexOf(keyword) !== -1;
}

/**
 * 信販着金額がゼロか(凍結判定で使用)
 * スプシ上では文字列「"0"」または数値0で扱われる可能性があるので、両対応
 */
function isShinpanArrivalZero(record) {
  const v = record[COL.shinpanArrival];
  if (v === 0) return true;
  if (v === '0') return true;
  if (v === null || v === undefined || v === '') return false;
  return Number(v) === 0;
}

/**
 * Date を 'YYYY-MM' に変換(集計キー用)
 * スプシの日付セルは Date オブジェクト or 文字列の可能性あり、両対応
 */
function toYearMonth(value) {
  if (!value) return null;
  let d;
  if (value instanceof Date) {
    d = value;
  } else {
    d = new Date(value);
    if (isNaN(d.getTime())) return null;
  }
  const y = d.getFullYear();
  const m = String(d.getMonth() + 1).padStart(2, '0');
  return y + '-' + m;
}

/**
 * 直近の月キー(2026-04 など)と直近3ヶ月の月キー配列
 * 「現在から1ヶ月前」を直近完結月として扱う
 *  例: 今が 2026-05-04 → 直近完結月は 2026-04
 */
function getRecentMonths() {
  const now = new Date();
  // 直近完結月 = 当月 - 1
  const last = new Date(now.getFullYear(), now.getMonth() - 1, 1);
  const last1 = toYearMonth(last);
  const last2 = toYearMonth(new Date(last.getFullYear(), last.getMonth() - 1, 1));
  const last3 = toYearMonth(new Date(last.getFullYear(), last.getMonth() - 2, 1));
  return { last1: last1, threeMonths: [last3, last2, last1] };
}

// ============================================================
// 集計本体
// ============================================================

/**
 * すべての指標を計算して、key-value 配列で返す
 *
 * 戻り値の形式: [{key, label, category, value, sub_info}, ...]
 */
function computeAllMetrics(rawData) {
  const months = getRecentMonths();
  const out = [];

  // ============================================================
  // ストック(累積残高)
  // ============================================================

  // ① 凍結プール 3カテゴリ
  // 信販非承認 × 決済方法に「信販会社」を含む × 面談結果=契約 × 着金0
  const f1 = rawData.filter(r =>
    r[COL.shinpanStatus] === '信販1社非承認' &&
    paymentIncludes(r, '信販会社') &&
    r[COL.meetingResult] === '契約' &&
    isShinpanArrivalZero(r)
  );
  const f2 = rawData.filter(r =>
    r[COL.shinpanStatus] === '信販2社非承認' &&
    paymentIncludes(r, '信販会社') &&
    r[COL.meetingResult] === '契約' &&
    isShinpanArrivalZero(r)
  );
  const f3 = rawData.filter(r =>
    r[COL.shinpanStatus] === '信販全非承認' &&
    paymentIncludes(r, '信販会社') &&
    r[COL.meetingResult] === '契約' &&
    isShinpanArrivalZero(r)
  );

  // 凍結プールの月次流入(契約予定月で集計)
  const inflowF1 = countByMonthForGroup(f1, months);
  const inflowF2 = countByMonthForGroup(f2, months);
  const inflowF3 = countByMonthForGroup(f3, months);

  out.push({
    key: 'frozen_1', label: '信販1社凍結', category: 'stock',
    value: f1.length,
    sub_info: '流入1M:+' + inflowF1.last1 + ' / 3M AVG:+' + inflowF1.avg3.toFixed(1)
  });
  out.push({
    key: 'frozen_2', label: '信販2社凍結', category: 'stock',
    value: f2.length,
    sub_info: '流入1M:+' + inflowF2.last1 + ' / 3M AVG:+' + inflowF2.avg3.toFixed(1)
  });
  out.push({
    key: 'frozen_3', label: '全凍結', category: 'stock',
    value: f3.length,
    sub_info: '流入1M:+' + inflowF3.last1 + ' / 3M AVG:+' + inflowF3.avg3.toFixed(1)
  });

  // ② 自社ローン候補(母数) = 1社/2社/全 非承認 全部
  const ng1 = rawData.filter(r => r[COL.shinpanStatus] === '信販1社非承認').length;
  const ng2 = rawData.filter(r => r[COL.shinpanStatus] === '信販2社非承認').length;
  const ngAll = rawData.filter(r => r[COL.shinpanStatus] === '信販全非承認').length;
  out.push({
    key: 'pool_total', label: '自社ローン候補(母数)', category: 'stock',
    value: ng1 + ng2 + ngAll,
    sub_info: '1社' + ng1 + ' + 2社' + ng2 + ' + 全' + ngAll +
              ' / うち凍結' + (f1.length+f2.length+f3.length)
  });

  // ③ 自社ローン締結(累計)
  const loanSigned = rawData.filter(r =>
    paymentIncludes(r, '自社ローン') && isSignedDeal(r)
  );
  // 内訳: 信販NG経由 / 直接(信販なし) / その他
  const loanViaNg = loanSigned.filter(r =>
    ['信販1社非承認', '信販2社非承認', '信販全非承認'].indexOf(r[COL.shinpanStatus]) !== -1
  ).length;
  const loanDirect = loanSigned.filter(r =>
    !r[COL.shinpanStatus] || r[COL.shinpanStatus] === ''
  ).length;
  const loanOther = loanSigned.length - loanViaNg - loanDirect;
  out.push({
    key: 'signed_total', label: '自社ローン締結(累計)', category: 'stock',
    value: loanSigned.length,
    sub_info: 'NG経由' + loanViaNg + ' + 直接' + loanDirect + ' + 他' + loanOther
  });

  // ④ 信販プロセス進行中(現時点の在庫)
  const inProgress = rawData.filter(r =>
    IN_PROGRESS_STATUSES.indexOf(r[COL.shinpanStatus]) !== -1
  );
  out.push({
    key: 'in_progress', label: '信販プロセス進行中', category: 'stock',
    value: inProgress.length,
    sub_info: '案内中・審査中・本人確認の合算'
  });

  // ⑤ 信販承認(累計)
  const approvedTotal = rawData.filter(r => r[COL.shinpanStatus] === '信販承認').length;
  const totalTried = rawData.filter(r => r[COL.shinpan1Status]).length;
  const ratio = totalTried > 0 ? Math.round(approvedTotal / totalTried * 100) : 0;
  out.push({
    key: 'approved_total', label: '信販承認(累計)', category: 'stock',
    value: approvedTotal,
    sub_info: '主動脈チャネル / 全試行' + totalTried + 'の' + ratio + '%'
  });

  // ============================================================
  // フロー(月次の流量)
  // ============================================================

  // ⑥ 信販試行(本来ベース = 二次審査月)
  const trialByMonth = countByDateField(rawData,
    r => r[COL.shinpan1Status] ? r[COL.reviewStartDate] : null,
    months
  );
  out.push({
    key: 'trial_native', label: '信販試行(本来)', category: 'flow_native',
    value: trialByMonth.last1, sub_info: '3M:' + trialByMonth.avg3.toFixed(1)
  });
  // コホートも同じ値(信販試行はもともと二次審査月で定義)
  out.push({
    key: 'trial_cohort', label: '信販試行(コホート)', category: 'flow_cohort',
    value: trialByMonth.last1, sub_info: '3M:' + trialByMonth.avg3.toFixed(1)
  });

  // ⑦ 信販承認(本来ベース = 信販承認日)
  const approvedNative = countByDateField(rawData,
    r => r[COL.shinpanApprovalDate],
    months
  );
  out.push({
    key: 'approved_native', label: '信販承認(本来)', category: 'flow_native',
    value: approvedNative.last1, sub_info: '3M:' + approvedNative.avg3.toFixed(1)
  });

  // ⑧ 信販承認(コホート = その月の二次審査月コホートのうち現在「信販承認」)
  const approvedCohort = cohortMetric(rawData, months,
    r => r[COL.shinpanStatus] === '信販承認'
  );
  out.push({
    key: 'approved_cohort', label: '信販承認(コホート)', category: 'flow_cohort',
    value: approvedCohort.last1, sub_info: '3M:' + approvedCohort.avg3.toFixed(1)
  });

  // ⑨ 1社/2社/全 非承認(コホート)
  const ng1Cohort = cohortMetric(rawData, months,
    r => r[COL.shinpanStatus] === '信販1社非承認'
  );
  out.push({
    key: 'ng1_cohort', label: '1社非承認(コホート)', category: 'flow_cohort',
    value: ng1Cohort.last1, sub_info: '3M:' + ng1Cohort.avg3.toFixed(1)
  });
  const ng2Cohort = cohortMetric(rawData, months,
    r => r[COL.shinpanStatus] === '信販2社非承認'
  );
  out.push({
    key: 'ng2_cohort', label: '2社非承認(コホート)', category: 'flow_cohort',
    value: ng2Cohort.last1, sub_info: '3M:' + ng2Cohort.avg3.toFixed(1)
  });
  const ngAllCohort = cohortMetric(rawData, months,
    r => r[COL.shinpanStatus] === '信販全非承認'
  );
  out.push({
    key: 'ng_all_cohort', label: '全非承認(コホート)', category: 'flow_cohort',
    value: ngAllCohort.last1, sub_info: '3M:' + ngAllCohort.avg3.toFixed(1)
  });

  // ⑩ 自社ローン締結(本来ベース = 契約予定月)
  const loanNative = countByDateField(rawData,
    r => (paymentIncludes(r, '自社ローン') && isSignedDeal(r)) ? r[COL.contractDate] : null,
    months
  );
  out.push({
    key: 'signed_native', label: '自社ローン締結(本来)', category: 'flow_native',
    value: loanNative.last1, sub_info: '3M:' + loanNative.avg3.toFixed(1)
  });

  // ⑪ 自社ローン締結(コホート)
  const loanCohort = cohortMetric(rawData, months,
    r => paymentIncludes(r, '自社ローン') && isSignedDeal(r)
  );
  out.push({
    key: 'signed_cohort', label: '自社ローン締結(コホート)', category: 'flow_cohort',
    value: loanCohort.last1, sub_info: '3M:' + loanCohort.avg3.toFixed(1)
  });

  // ⑫ 進行中・キャンセル(コホート)
  const inProgCohort = cohortMetric(rawData, months,
    r => IN_PROGRESS_STATUSES.indexOf(r[COL.shinpanStatus]) !== -1 ||
         r[COL.shinpanStatus] === 'キャンセル済み'
  );
  out.push({
    key: 'in_progress_cohort', label: '進行中・キャンセル(コホート)', category: 'flow_cohort',
    value: inProgCohort.last1, sub_info: '3M:' + inProgCohort.avg3.toFixed(1)
  });

  return out;
}

// ============================================================
// 集計補助関数
// ============================================================

/**
 * 指定の日付フィールド(関数で取得)で月別件数を集計し、直近1ヶ月と3M AVGを返す
 * @param {Array} rows
 * @param {Function} dateGetter - 行から日付を取り出す関数
 * @param {Object} months - {last1, threeMonths}
 */
function countByDateField(rows, dateGetter, months) {
  const counts = {};
  rows.forEach(r => {
    const d = dateGetter(r);
    if (!d) return;
    const ym = toYearMonth(d);
    if (!ym) return;
    counts[ym] = (counts[ym] || 0) + 1;
  });
  const last1 = counts[months.last1] || 0;
  const sum3 = months.threeMonths.reduce((s, m) => s + (counts[m] || 0), 0);
  return { last1: last1, avg3: sum3 / 3 };
}

/**
 * コホート集計
 * 「その月に二次審査開始したレコードのうち、predicateがtrueのもの」をカウント
 * @param {Function} predicate - 行を判定する関数
 */
function cohortMetric(rows, months, predicate) {
  const counts = {};
  rows.forEach(r => {
    const ym = toYearMonth(r[COL.reviewStartDate]);
    if (!ym) return;
    if (!predicate(r)) return;
    counts[ym] = (counts[ym] || 0) + 1;
  });
  const last1 = counts[months.last1] || 0;
  const sum3 = months.threeMonths.reduce((s, m) => s + (counts[m] || 0), 0);
  return { last1: last1, avg3: sum3 / 3 };
}

/**
 * 凍結プール(または任意のグループ)の「契約予定月」流入を集計
 */
function countByMonthForGroup(rows, months) {
  return countByDateField(rows, r => r[COL.contractDate], months);
}

// ============================================================
// 出力シート書き込み
// ============================================================

/**
 * dashboard_metrics シートに集計結果を書き出す
 * 既存シートがあれば内容クリア、なければ新規作成
 */
function writeMetricsSheet(ss, metrics) {
  let sheet = ss.getSheetByName(OUT_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(OUT_SHEET_NAME);
  } else {
    sheet.clearContents();
  }

  // ヘッダー行
  const updatedAt = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd HH:mm');
  const headers = ['key', 'label', 'category', 'value', 'sub_info', 'updated_at'];

  // データ行
  const rows = metrics.map(m => [
    m.key, m.label, m.category, m.value, m.sub_info, updatedAt
  ]);

  // 一括書き込み(高速)
  const allValues = [headers].concat(rows);
  sheet.getRange(1, 1, allValues.length, headers.length).setValues(allValues);

  // ヘッダー行のフォーマット
  const headerRange = sheet.getRange(1, 1, 1, headers.length);
  headerRange.setFontWeight('bold');
  headerRange.setBackground('#1a1d2e');
  headerRange.setFontColor('#e2e8f0');

  // 列幅を自動調整
  for (let i = 1; i <= headers.length; i++) {
    sheet.autoResizeColumn(i);
  }

  Logger.log('シート書き出し: ' + metrics.length + '行 × ' + headers.length + '列');
}

// ============================================================
// 手動実行用ヘルパー(任意)
// ============================================================

/**
 * メニューから手動実行できるようにする
 * スプシを開いた時に「ダッシュボード」メニューが追加される
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('ダッシュボード')
    .addItem('今すぐ更新', 'updateDashboard')
    .addToUi();
}

// ============================================================
// Web App エンドポイント
// ============================================================

/**
 * HTMLから fetch されるエンドポイント
 *
 * デプロイ手順:
 *   1. このスクリプトを保存
 *   2. 「デプロイ」→「新しいデプロイ」
 *   3. 種類:「ウェブアプリ」を選択
 *   4. 設定:
 *      - 次のユーザーとして実行: 自分(財務経理ユニット長のアカウント)
 *      - アクセスできるユーザー: 「[ドメイン名] 内の全員」(Workspaceドメイン)
 *   5. デプロイ → URLが発行される
 *   6. このURLをHTMLのfetch先に設定する
 *
 * 戻り値: dashboard_metrics シートの内容を JSON で返す
 */
function doGet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(OUT_SHEET_NAME);

  if (!sheet) {
    return ContentService
      .createTextOutput(JSON.stringify({ error: 'dashboard_metrics シートが見つかりません。先に updateDashboard() を実行してください。' }))
      .setMimeType(ContentService.MimeType.JSON);
  }

  const values = sheet.getDataRange().getValues();
  if (values.length < 2) {
    return ContentService
      .createTextOutput(JSON.stringify({ error: 'データがありません' }))
      .setMimeType(ContentService.MimeType.JSON);
  }

  const headers = values[0];
  const rows = values.slice(1);
  const metrics = {};

  rows.forEach(row => {
    const obj = {};
    headers.forEach((h, i) => obj[h] = row[i]);
    metrics[obj.key] = obj;
  });

  return ContentService
    .createTextOutput(JSON.stringify({
      metrics: metrics,
      updated_at: rows.length > 0 ? rows[0][headers.indexOf('updated_at')] : null
    }))
    .setMimeType(ContentService.MimeType.JSON);
}

// ============================================================
// トリガー設定の手順(初回のみ)
// ============================================================
/*
  1. このスクリプトを保存
  2. 左メニュー「トリガー」(時計アイコン)を開く
  3. 「トリガーを追加」を押す
  4. 設定:
     - 実行する関数: updateDashboard
     - イベントのソース: 時間主導型
     - 時間ベースのトリガーのタイプ: 時間ベースのタイマー
     - 時間の間隔: 1時間おき
  5. 保存
  6. 初回は権限の許可が必要(自分のGoogleアカウントを選択して許可)

  ※平日9〜21時に限定したい場合は、時間ベースのトリガーで
   「9〜10時、10〜11時、…、20〜21時」を別々に追加するか、
   関数内で曜日・時刻チェックを入れるかになります。
   とりあえず「1時間おき」で動かして、運用しながら調整するのが楽です。
*/
