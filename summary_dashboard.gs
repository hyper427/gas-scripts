/**
 * summary_dashboard.gs
 * 売上データを月ごとに集計し、月次サマリーシートへ書き込み、棒グラフを生成する
 */

// シート名定数
var SHEET_DATA    = '売上データ';
var SHEET_SUMMARY = '月次サマリー';
var CHART_TITLE   = '月次売上推移';

/**
 * メイン処理：集計・サマリー書き込み・グラフ生成を一括実行する
 */
function updateSummaryDashboard() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  // 月ごとの集計を実行
  var monthlyData = aggregateSalesByMonth(ss);

  // 月次サマリーシートに書き込む
  writeSummarySheet(ss, monthlyData);

  // 棒グラフを作成・更新する
  createBarChart(ss);

  Logger.log('サマリー更新完了：' + new Date());
}

/**
 * 「売上データ」シートを読み込み、月ごとに合計売上と件数を集計する
 * @param {Spreadsheet} ss - 対象スプレッドシート
 * @returns {Array} 月ごとの集計結果（{label, total, count} の配列、月昇順）
 */
function aggregateSalesByMonth(ss) {
  var sheet = ss.getSheetByName(SHEET_DATA);
  if (!sheet) {
    throw new Error('シート「' + SHEET_DATA + '」が見つかりません。');
  }

  var lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    // ヘッダーのみ or データ無し
    return [];
  }

  // A〜D列の全データを一括取得（1行目はヘッダーのためスキップ）
  var data = sheet.getRange(2, 1, lastRow - 1, 4).getValues();

  // 月ごとの集計マップ（キー: "YYYY/M"）
  var map = {};

  data.forEach(function(row) {
    var dateVal = row[0]; // A列：日付
    var amount  = row[3]; // D列：金額

    // 日付と金額が有効な行のみ処理する
    if (!dateVal || amount === '' || isNaN(Number(amount))) return;

    var date = new Date(dateVal);
    if (isNaN(date.getTime())) return;

    // 集計キーを "YYYY/M" 形式で生成
    var key = date.getFullYear() + '/' + (date.getMonth() + 1);

    if (!map[key]) {
      map[key] = { year: date.getFullYear(), month: date.getMonth() + 1, total: 0, count: 0 };
    }
    map[key].total += Number(amount);
    map[key].count += 1;
  });

  // 月昇順にソートして配列化
  var result = Object.keys(map)
    .sort(function(a, b) {
      var ma = map[a], mb = map[b];
      return ma.year !== mb.year ? ma.year - mb.year : ma.month - mb.month;
    })
    .map(function(key) {
      var m = map[key];
      return {
        label: m.year + '年' + m.month + '月', // 表示用ラベル
        total: m.total,
        count: m.count
      };
    });

  return result;
}

/**
 * 「月次サマリー」シートをクリアしてヘッダーと集計データを書き込む
 * @param {Spreadsheet} ss          - 対象スプレッドシート
 * @param {Array}       monthlyData - aggregateSalesByMonth の戻り値
 */
function writeSummarySheet(ss, monthlyData) {
  var sheet = ss.getSheetByName(SHEET_SUMMARY);

  // シートが存在しない場合は新規作成する
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_SUMMARY);
  }

  // 既存データを全消去
  sheet.clearContents();

  // ヘッダー行を書き込む
  sheet.getRange(1, 1, 1, 3).setValues([['月', '合計売上', '件数']]);

  if (monthlyData.length === 0) {
    Logger.log('集計対象のデータがありませんでした。');
    return;
  }

  // 集計データを一括書き込み
  var rows = monthlyData.map(function(d) {
    return [d.label, d.total, d.count];
  });
  sheet.getRange(2, 1, rows.length, 3).setValues(rows);

  // 合計売上列に通貨書式を適用する
  sheet.getRange(2, 2, rows.length, 1).setNumberFormat('¥#,##0');

  Logger.log('月次サマリー書き込み完了：' + rows.length + '件');
}

/**
 * 「月次サマリー」シートのデータをもとに棒グラフを作成する
 * 既存の同タイトルグラフがあれば削除してから再作成する
 * @param {Spreadsheet} ss - 対象スプレッドシート
 */
function createBarChart(ss) {
  var sheet = ss.getSheetByName(SHEET_SUMMARY);
  if (!sheet) return;

  var lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    Logger.log('グラフ作成をスキップ：サマリーにデータがありません。');
    return;
  }

  // 既存の月次推移グラフを削除する
  var charts = sheet.getCharts();
  charts.forEach(function(chart) {
    if (chart.getOptions().get('title') === CHART_TITLE) {
      sheet.removeChart(chart);
    }
  });

  // グラフのデータ範囲（月ラベル＋合計売上列）
  var dataRange = sheet.getRange(1, 1, lastRow, 2);

  // 棒グラフを構築して挿入する
  var chart = sheet.newChart()
    .setChartType(Charts.ChartType.COLUMN)
    .addRange(dataRange)
    .setPosition(2, 5, 0, 0)        // E2セルを起点に配置
    .setNumHeaders(1)               // 1行目をヘッダーとして扱う
    .setOption('title', CHART_TITLE)
    .setOption('hAxis.title', '月')
    .setOption('vAxis.title', '売上（円）')
    .setOption('legend.position', 'none')
    .setOption('width', 600)
    .setOption('height', 350)
    .build();

  sheet.insertChart(chart);
  Logger.log('棒グラフを作成しました。');
}

/**
 * 毎朝9時に updateSummaryDashboard を自動実行するトリガーを登録する
 * 既に同名のトリガーが存在する場合は重複登録しない
 */
function setDailyTrigger() {
  var funcName = 'updateSummaryDashboard';

  // 既存トリガーを確認し、重複があればスキップする
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === funcName) {
      Logger.log('トリガーは既に登録済みです。');
      return;
    }
  }

  // 毎日9時に実行するトリガーを作成する
  ScriptApp.newTrigger(funcName)
    .timeBased()
    .everyDays(1)
    .atHour(9)
    .create();

  Logger.log('トリガーを登録しました：毎朝9時に ' + funcName + ' を実行');
}
