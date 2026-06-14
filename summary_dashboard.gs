/**
 * summary_dashboard.gs
 * 売上データを月ごとに集計し、サマリーシートへ書き込んで棒グラフを生成する
 */

// ===== 定数 =====
var SALES_SHEET_NAME    = '売上データ';
var SUMMARY_SHEET_NAME  = '月次サマリー';
var CHART_TITLE         = '月次売上推移';

// ===== メイン処理 =====

/**
 * 売上データを集計してサマリーシートを更新し、棒グラフを作成する
 * 毎朝9時のトリガーから呼び出される
 */
function updateSummaryDashboard() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  // 売上データシートを取得
  var salesSheet = ss.getSheetByName(SALES_SHEET_NAME);
  if (!salesSheet) {
    throw new Error('「' + SALES_SHEET_NAME + '」シートが見つかりません。');
  }

  // データ行（2行目以降）を取得
  var lastRow = salesSheet.getLastRow();
  if (lastRow < 2) {
    Logger.log('売上データが存在しません。');
    return;
  }
  var data = salesSheet.getRange(2, 1, lastRow - 1, 4).getValues();

  // 月ごとに合計金額と件数を集計する
  var monthMap = {}; // { '2026年1月': { total: 0, count: 0 } }

  data.forEach(function(row) {
    var dateVal = row[0]; // A列：日付
    var amount  = row[3]; // D列：金額

    // 日付が空またはアンマウントが数値でない行はスキップ
    if (!dateVal || typeof amount !== 'number') return;

    var date = new Date(dateVal);
    if (isNaN(date.getTime())) return;

    // 集計キーを「YYYY年M月」形式で生成
    var key = date.getFullYear() + '年' + (date.getMonth() + 1) + '月';

    // ソート用に数値キーも保持
    if (!monthMap[key]) {
      monthMap[key] = {
        total: 0,
        count: 0,
        sortKey: date.getFullYear() * 100 + (date.getMonth() + 1) // YYYYMM
      };
    }
    monthMap[key].total += amount;
    monthMap[key].count += 1;
  });

  // 月を昇順に並べる
  var sortedKeys = Object.keys(monthMap).sort(function(a, b) {
    return monthMap[a].sortKey - monthMap[b].sortKey;
  });

  // ===== サマリーシートを作成または取得して書き直す =====
  var summarySheet = ss.getSheetByName(SUMMARY_SHEET_NAME);
  if (!summarySheet) {
    summarySheet = ss.insertSheet(SUMMARY_SHEET_NAME);
  } else {
    summarySheet.clearContents(); // 既存データを全消去
  }

  // 既存のチャートを削除（再描画のため）
  summarySheet.getCharts().forEach(function(chart) {
    summarySheet.removeChart(chart);
  });

  // ヘッダー行を書き込む
  summarySheet.appendRow(['月', '合計売上', '件数']);

  // 集計結果を書き込む
  sortedKeys.forEach(function(key) {
    var rec = monthMap[key];
    summarySheet.appendRow([key, rec.total, rec.count]);
  });

  // ヘッダーを太字にして見やすくする
  summarySheet.getRange(1, 1, 1, 3).setFontWeight('bold');

  // 合計売上列を通貨フォーマットに設定
  if (sortedKeys.length > 0) {
    summarySheet.getRange(2, 2, sortedKeys.length, 1)
      .setNumberFormat('¥#,##0');
  }

  Logger.log('サマリーシートを更新しました。集計月数: ' + sortedKeys.length);

  // ===== 棒グラフを作成する =====
  if (sortedKeys.length > 0) {
    createBarChart(summarySheet, sortedKeys.length);
  }
}

/**
 * 月次サマリーシートに棒グラフを作成する
 * @param {Sheet} sheet - グラフを挿入するシート
 * @param {number} dataRowCount - データ行数（ヘッダー除く）
 */
function createBarChart(sheet, dataRowCount) {
  // グラフのデータ範囲：A列（月）とB列（合計売上）を使用
  var dataRange = sheet.getRange(1, 1, dataRowCount + 1, 2);

  var chartBuilder = sheet.newChart()
    .setChartType(Charts.ChartType.COLUMN) // 縦棒グラフ
    .addRange(dataRange)
    .setOption('title', CHART_TITLE)
    .setOption('legend', { position: 'none' })
    .setOption('hAxis', { title: '月' })
    .setOption('vAxis', { title: '合計売上（円）', format: '¥#,##0' })
    .setOption('colors', ['#4285F4'])
    .setPosition(2, 5, 0, 0) // E2 付近に配置
    .setNumHeaders(1);

  sheet.insertChart(chartBuilder.build());
  Logger.log('棒グラフを作成しました。');
}

// ===== トリガー設定 =====

/**
 * 毎朝9時に updateSummaryDashboard を実行するトリガーを登録する
 * GASエディタで一度だけ手動実行してください
 */
function createDailyTrigger() {
  // 同名トリガーが重複登録されないよう、既存のものを削除する
  var triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(function(trigger) {
    if (trigger.getHandlerFunction() === 'updateSummaryDashboard') {
      ScriptApp.deleteTrigger(trigger);
    }
  });

  // 毎朝9時（JST）のタイムベーストリガーを新規登録
  ScriptApp.newTrigger('updateSummaryDashboard')
    .timeBased()
    .everyDays(1)
    .atHour(9)
    .inTimezone('Asia/Tokyo')
    .create();

  Logger.log('毎朝9時のトリガーを登録しました。');
}
