function extractAccessReviewInfo() {
  const spreadsheetId =
    PropertiesService.getScriptProperties().getProperty(PROPERTY_KEY.SPREADSHEET_ID);
  const userListSheetNameList = [
    SHEET_NAME.TARGET_GROUP_ADDRESSES,
    SHEET_NAME.COOPERATION_PARTNERS,
  ];

  // DC Card Key 電子錠カード管理スプレッドシートを開く
  const groupUsersSpreadsheetId = PropertiesService.getScriptProperties().getProperty(PROPERTY_KEY.GROUP_USERS_SPREADSHEET_ID);
  const spreadsheet = SpreadsheetApp.openById(spreadsheetId);

  // GroupUsersシートからB列が対象部署かつC列が「×」でない行のA列を抽出
  const groupUsersValues = SpreadsheetApp.openById(groupUsersSpreadsheetId).getSheetByName(SHEET_NAME.GROUP_USERS).getDataRange().getValues();
  const targetDepartments = PropertiesService.getScriptProperties().getProperty(PROPERTY_KEY.TARGET_DEPARTMENTS).split(',');
  const targetUsers = groupUsersValues
    .slice(1)
    .filter(row => targetDepartments.includes(row[1]) && row[2] !== '×')
    .map(row => [row[0]]);

  // 抽出結果を「対象のグループアドレスリスト」シートに書き出す
  const targetUsersSheet = createSheet_(spreadsheet, userListSheetNameList[0]);
  if (targetUsers.length > 0) {
    targetUsersSheet.getRange(1, 1, targetUsers.length, 1).setValues(targetUsers);
  }

  // 「対象のグループアドレスリスト」と「協力先リスト」を結合したリストを「入室可能者リスト」シートに作成
  const userListSheet = createSheet_(spreadsheet, SHEET_NAME.USER_LIST);
  const tempFormulaText = userListSheetNameList
    .map(sheetName => `'${sheetName}'!A:A`)
    .join('; ');
  const userListFormula = `=QUERY({${tempFormulaText}}, "SELECT * WHERE Col1 IS NOT NULL")`;
  userListSheet.getRange('A1').setValue(userListFormula);

  // 作業用シートを非表示にし、「協力先リスト」シートを表示する
  targetUsersSheet.hideSheet();
  userListSheet.hideSheet();
  const cooperationPartnersListSheet = createSheet_(
    spreadsheet,
    userListSheetNameList[1]
  );
  cooperationPartnersListSheet.showSheet();

  // 「ISO印刷用」シートにレビュー用フォーミュラをセットしてH列を表示する
  const printSheet = spreadsheet.getSheetByName(SHEET_NAME.PRINT);
  printSheet
    .getRange('H8')
    .setValue(
      PropertiesService.getScriptProperties().getProperty(PROPERTY_KEY.FORMULA_FOR_REVIEW)
    );
  printSheet.showColumns(8);
  SpreadsheetApp.flush();
}

function checkDateValue_(dateValue) {
  // Get today's date
  const today = new Date();
  today.setHours(0, 0, 0, 0); // Set hours, minutes, seconds, and milliseconds to zero
  return !dateValue || (dateValue instanceof Date && dateValue > today);
}

function createSheet_(spreadsheet, newSheetName) {
  const sheet = spreadsheet.getSheetByName(newSheetName);
  if (sheet) {
    sheet.clear();
    return sheet;
  }
  const newSheet = spreadsheet.insertSheet(newSheetName);
  newSheet.setName(newSheetName);
  return newSheet;
}
