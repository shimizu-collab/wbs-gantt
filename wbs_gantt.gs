/**
 * WBS + ガントチャート（Googleスプレッドシート タイムライン対応）
 *
 * setupWBS() を実行するとシートが作成されます。
 * その後「表示」→「タイムライン」でガントチャートを表示してください。
 */

var SPREADSHEET_ID = '1DOkwXA3aGPxzbIABbZJWs1QU5Eq8goNKAT0Qx-SHlm0';

function setupWBS() {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);

  // --- シート準備 ---
  var sheet = ss.getSheetByName('WBS');
  if (sheet) ss.deleteSheet(sheet);
  sheet = ss.insertSheet('WBS');

  // --- ヘッダー定義 ---
  var headers = [
    'WBS番号',
    'レベル',
    'タスク名',
    '担当者',
    '開始日',
    '終了日',
    '工数(日)',
    '進捗%',
    '前タスク',
    '備考',
  ];

  // --- サンプルデータ（フェーズ→機能→タスクの3階層WBS）---
  var today = new Date();
  function d(offset) {
    var dt = new Date(today);
    dt.setDate(dt.getDate() + offset);
    return dt;
  }

  var data = [
    // フェーズ1
    ['1',     1, 'フェーズ1：要件定義',        '',       d(0),   d(13),  14, 0,  '',        ''],
    ['1.1',   2, '要件ヒアリング',              '田中',   d(0),   d(2),   3,  0,  '',        '初回MTG含む'],
    ['1.1.1', 3, 'ステークホルダーMTG',         '田中',   d(0),   d(0),   1,  0,  '',        ''],
    ['1.1.2', 3, 'ヒアリングシート作成',        '田中',   d(1),   d(2),   2,  0,  '1.1.1',   ''],
    ['1.2',   2, '要件定義書作成',              '山田',   d(3),   d(8),   6,  0,  '1.1',     ''],
    ['1.2.1', 3, '機能要件まとめ',              '山田',   d(3),   d(5),   3,  0,  '1.1',     ''],
    ['1.2.2', 3, '非機能要件まとめ',            '山田',   d(6),   d(8),   3,  0,  '1.2.1',   ''],
    ['1.3',   2, '要件レビュー・承認',          '鈴木',   d(9),   d(13),  5,  0,  '1.2',     ''],

    // フェーズ2
    ['2',     1, 'フェーズ2：設計',             '',       d(14),  d(27),  14, 0,  '1',       ''],
    ['2.1',   2, 'システム設計',                '山田',   d(14),  d(20),  7,  0,  '1.3',     ''],
    ['2.1.1', 3, 'アーキテクチャ設計',          '山田',   d(14),  d(16),  3,  0,  '1.3',     ''],
    ['2.1.2', 3, 'DB設計',                      '山田',   d(17),  d(20),  4,  0,  '2.1.1',   ''],
    ['2.2',   2, 'UI/UXデザイン',               '佐藤',   d(14),  d(24),  11, 0,  '1.3',     ''],
    ['2.2.1', 3, 'ワイヤーフレーム作成',        '佐藤',   d(14),  d(18),  5,  0,  '1.3',     ''],
    ['2.2.2', 3, 'UIデザイン（画面設計）',      '佐藤',   d(19),  d(24),  6,  0,  '2.2.1',   ''],
    ['2.3',   2, '設計レビュー・承認',          '鈴木',   d(25),  d(27),  3,  0,  '2.1,2.2', ''],

    // フェーズ3
    ['3',     1, 'フェーズ3：開発',             '',       d(28),  d(55),  28, 0,  '2',       ''],
    ['3.1',   2, 'フロントエンド開発',          '伊藤',   d(28),  d(45),  18, 0,  '2.3',     ''],
    ['3.1.1', 3, '画面実装（共通部品）',        '伊藤',   d(28),  d(34),  7,  0,  '2.3',     ''],
    ['3.1.2', 3, '画面実装（機能A）',           '伊藤',   d(35),  d(40),  6,  0,  '3.1.1',   ''],
    ['3.1.3', 3, '画面実装（機能B）',           '伊藤',   d(41),  d(45),  5,  0,  '3.1.1',   ''],
    ['3.2',   2, 'バックエンド開発',            '山田',   d(28),  d(48),  21, 0,  '2.3',     ''],
    ['3.2.1', 3, 'API設計・実装（認証）',       '山田',   d(28),  d(33),  6,  0,  '2.3',     ''],
    ['3.2.2', 3, 'API実装（機能A）',            '山田',   d(34),  d(40),  7,  0,  '3.2.1',   ''],
    ['3.2.3', 3, 'API実装（機能B）',            '山田',   d(41),  d(48),  8,  0,  '3.2.1',   ''],
    ['3.3',   2, '結合・単体テスト',            '田中',   d(49),  d(55),  7,  0,  '3.1,3.2', ''],

    // フェーズ4
    ['4',     1, 'フェーズ4：テスト',           '',       d(56),  d(69),  14, 0,  '3',       ''],
    ['4.1',   2, 'システムテスト',              '田中',   d(56),  d(62),  7,  0,  '3.3',     ''],
    ['4.2',   2, '受入テスト（UAT）',           '鈴木',   d(63),  d(69),  7,  0,  '4.1',     ''],

    // フェーズ5
    ['5',     1, 'フェーズ5：リリース',         '',       d(70),  d(76),  7,  0,  '4',       ''],
    ['5.1',   2, 'リリース準備',                '山田',   d(70),  d(72),  3,  0,  '4.2',     ''],
    ['5.2',   2, '本番リリース',                '山田',   d(73),  d(73),  1,  0,  '5.1',     ''],
    ['5.3',   2, 'リリース後確認',              '田中',   d(74),  d(76),  3,  0,  '5.2',     ''],
  ];

  // --- ヘッダー書き込み ---
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);

  // --- データ書き込み ---
  var indentChars = ['', '', '　', '　　', '　　　'];
  var rows = data.map(function(row) {
    var level = row[1];
    var indent = indentChars[level] || '';
    return [
      row[0],              // WBS番号
      row[1],              // レベル
      indent + row[2],     // タスク名（インデント付き）
      row[3],              // 担当者
      row[4],              // 開始日
      row[5],              // 終了日
      row[6],              // 工数
      row[7],              // 進捗%
      row[8],              // 前タスク
      row[9],              // 備考
    ];
  });

  sheet.getRange(2, 1, rows.length, headers.length).setValues(rows);

  // --- 書式設定 ---
  applyFormatting(sheet, rows.length, data);

  Logger.log('WBSシートの作成が完了しました。スプレッドシートを開いて「表示」→「タイムライン」を選択してください。');
}

/**
 * 書式・スタイルを適用する
 */
function applyFormatting(sheet, rowCount, data) {
  var lastRow = rowCount + 1;
  var lastCol = 10;

  // --- 列幅 ---
  sheet.setColumnWidth(1, 80);
  sheet.setColumnWidth(2, 55);
  sheet.setColumnWidth(3, 220);
  sheet.setColumnWidth(4, 75);
  sheet.setColumnWidth(5, 105);
  sheet.setColumnWidth(6, 105);
  sheet.setColumnWidth(7, 75);
  sheet.setColumnWidth(8, 65);
  sheet.setColumnWidth(9, 110);
  sheet.setColumnWidth(10, 160);

  // --- ヘッダー行 ---
  sheet.getRange(1, 1, 1, lastCol)
    .setBackground('#1a1a2e')
    .setFontColor('#ffffff')
    .setFontWeight('bold')
    .setFontSize(11)
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle');
  sheet.setRowHeight(1, 36);

  // --- 行の色分け（レベル別）---
  var levelStyles = {
    1: { bg: '#e8eaf6', font: '#1a237e', bold: true,  size: 11, height: 30 },
    2: { bg: '#f3f8ff', font: '#1565c0', bold: true,  size: 10, height: 26 },
    3: { bg: '#ffffff', font: '#333333', bold: false, size: 10, height: 26 },
  };

  for (var i = 0; i < data.length; i++) {
    var level = data[i][1];
    var rowNum = i + 2;
    var style = levelStyles[level] || levelStyles[3];
    sheet.getRange(rowNum, 1, 1, lastCol)
      .setBackground(style.bg)
      .setFontColor(style.font)
      .setFontWeight(style.bold ? 'bold' : 'normal')
      .setFontSize(style.size)
      .setVerticalAlignment('middle');
    sheet.setRowHeight(rowNum, style.height);
  }

  // --- 日付列のフォーマット ---
  sheet.getRange(2, 5, rowCount, 1).setNumberFormat('yyyy/mm/dd');
  sheet.getRange(2, 6, rowCount, 1).setNumberFormat('yyyy/mm/dd');

  // --- 進捗%のフォーマット ---
  sheet.getRange(2, 8, rowCount, 1).setNumberFormat('0"%"');

  // --- 枠線 ---
  sheet.getRange(1, 1, lastRow, lastCol)
    .setBorder(true, true, true, true, true, true,
      '#cccccc', SpreadsheetApp.BorderStyle.SOLID);

  // --- 行1を固定 ---
  sheet.setFrozenRows(1);

  // --- レベル列を非表示 ---
  sheet.hideColumns(2);

  // --- 条件付き書式：進捗100%の行をグレーアウト ---
  var rule = SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=$H2=100')
    .setBackground('#eeeeee')
    .setFontColor('#aaaaaa')
    .setRanges([sheet.getRange(2, 1, rowCount, lastCol)])
    .build();
  sheet.setConditionalFormatRules([rule]);
}

/**
 * 進捗%を更新するユーティリティ
 * 例: updateProgress('1.1.1', 100)
 */
function updateProgress(wbsId, progress) {
  var sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName('WBS');
  if (!sheet) { Logger.log('WBSシートが見つかりません'); return; }

  var data = sheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (data[i][0] === wbsId) {
      sheet.getRange(i + 1, 8).setValue(progress);
      Logger.log('WBS ' + wbsId + ' の進捗を ' + progress + '% に更新しました');
      return;
    }
  }
  Logger.log('WBS番号 "' + wbsId + '" が見つかりませんでした');
}
