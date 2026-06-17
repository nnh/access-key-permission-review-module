// 「ISO印刷用」シートのデータ範囲に罫線をセットする
function setRangeBorders() {
  const targetSheet = getTargetSheet_();
  if (!targetSheet) {
    return;
  }
  const targetRange = getTargetRange_(targetSheet);
  if (!targetRange) {
    return;
  }
  targetRange.setBorder(true, true, true, true, true, true, '#000000', SpreadsheetApp.BorderStyle.SOLID);
}

// 「ISO印刷用」シートを取得する
function getTargetSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheetByName(SHEET_NAME.PRINT);
}

// 「ISO印刷用」シートの8行目からデータがある範囲（A〜G列）を返す
// データが1件もない場合は null を返す
function getTargetRange_(targetSheet) {
  const startRow = 8;
  // A列をまとめて取得してJSで最終行を判定する
  const values = targetSheet.getRange(startRow, 1, targetSheet.getLastRow() - startRow + 1, 1).getValues();
  let rowCount = 0;
  for (let i = 0; i < values.length; i++) {
    if (values[i][0] === '') {
      break;
    }
    rowCount = i + 1;
  }
  if (rowCount === 0) {
    return null;
  }
  return targetSheet.getRange(startRow, 1, rowCount, 7);
}

// 「ISO印刷用」シートのA8:G1000に条件付き書式をセットする
// C列またはD列が今年度（4月〜翌3月）内の行を青字、それ以外を黒字にする
function setCondFormatRule() {
  const targetSheet = getTargetSheet_();
  if (!targetSheet) {
    return;
  }
  const targetRange = targetSheet.getRange('A8:G1000');

  // 今年度の開始年をJSで計算する（4月始まり）
  const today = new Date();
  const fiscalYearStart = today.getMonth() < 3
    ? today.getFullYear() - 1
    : today.getFullYear();
  const fiscalStartDate = `date(${fiscalYearStart}, 4, 1)`;
  const fiscalEndDate = `date(${fiscalYearStart + 1}, 3, 31)`;
  // 指定列の値が今年度の範囲内かを判定するフォーミュラを生成する
  const inFiscalYear = col =>
    `and(${fiscalStartDate} <= ${col}8, ${col}8 <= ${fiscalEndDate})`;
  const condition = `=or(${inFiscalYear('$C')}, ${inFiscalYear('$D')})`;

  // C列またはD列が今年度内 → 青字
  const newRule = SpreadsheetApp.newConditionalFormatRule()
    .setRanges([targetRange])
    .setFontColor('#4A86E8')
    .whenFormulaSatisfied(condition)
    .build();
  // C列・D列ともに今年度外 → 黒字
  const newRule2 = SpreadsheetApp.newConditionalFormatRule()
    .setRanges([targetRange])
    .setFontColor('black')
    .whenFormulaSatisfied(`=not(${condition.slice(1)})`)
    .build();

  // 既存ルールをクリアして再セットすることで繰り返し実行時のルール蓄積を防ぐ
  targetSheet.setConditionalFormatRules([newRule, newRule2]);
}
