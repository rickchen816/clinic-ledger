function doGet(e) {
  const callback = e.parameter.callback;
  let result;
  if (e.parameter.action === 'getStats') {
    result = getStats(e.parameter.clinic);
  } else if (e.parameter.action === 'deleteRow') {
    result = deleteRow(e.parameter.clinic, parseInt(e.parameter.rowIndex));
  } else {
    result = handleRequest({
      clinic: e.parameter.clinic,
      type: e.parameter.type,
      amount: parseFloat(e.parameter.amount) || 0,
      note: e.parameter.note || '',
      date: e.parameter.date || '',
      time: e.parameter.time || ''
    });
  }
  const output = ContentService.createTextOutput(
    callback ? callback + '(' + result + ')' : result
  );
  output.setMimeType(callback ? ContentService.MimeType.JAVASCRIPT : ContentService.MimeType.JSON);
  return output;
}

function deleteRow(clinicName, rowIndex) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheetMap = {
      '泰山植德現金(金庫)': '泰山植德現金(金庫)',
      '泰山植德帳戶(玉山)': '泰山植德帳戶(玉山)',
      '南崁植德現金(金庫)': '南崁植德現金(金庫)',
      '南崁植德帳戶(台新)': '南崁植德帳戶(台新)',
      '板橋尚美現金(金庫)': '板橋尚美現金(金庫)',
      '板橋植德現金(金庫)': '板橋植德現金(金庫)',
      '板橋植德帳戶': '板橋植德帳戶'
    };
    const sheetName = sheetMap[clinicName];
    if (!sheetName) return JSON.stringify({ success: false, error: '找不到工作表' });

    const sheet = ss.getSheetByName(sheetName);
    if (!sheet) return JSON.stringify({ success: false, error: '工作表不存在' });

    const lastRow = sheet.getLastRow();
    const rowNum = parseInt(rowIndex);

    if (isNaN(rowNum)) return JSON.stringify({ success: false, error: 'rowIndex 不是數字：' + rowIndex });
    if (rowNum < 3) return JSON.stringify({ success: false, error: '不能刪除標題列或合計列' });
    if (rowNum > lastRow) return JSON.stringify({ success: false, error: '列號 ' + rowNum + ' 超出範圍，最大列號為 ' + lastRow });

    sheet.deleteRow(rowNum);
    return JSON.stringify({ success: true, message: '已刪除第 ' + rowNum + ' 列' });
  } catch(err) {
    return JSON.stringify({ success: false, error: 'exception:' + err.toString() });
  }
}

function doPost(e) {
  const data = JSON.parse(e.postData.contents);
  return ContentService.createTextOutput(handleRequest(data))
    .setMimeType(ContentService.MimeType.JSON);
}

function handleRequest(data) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheetMap = {
      '泰山植德現金(金庫)': '泰山植德現金(金庫)',
      '泰山植德帳戶(玉山)': '泰山植德帳戶(玉山)',
      '南崁植德現金(金庫)': '南崁植德現金(金庫)',
      '南崁植德帳戶(台新)': '南崁植德帳戶(台新)',
      '板橋尚美現金(金庫)': '板橋尚美現金(金庫)',
      '板橋植德現金(金庫)': '板橋植德現金(金庫)',
      '板橋植德帳戶': '板橋植德帳戶'
    };
    const sheetName = sheetMap[data.clinic];
    if (!sheetName) return JSON.stringify({ success: false, error: '找不到工作表：' + data.clinic });

    let sheet = ss.getSheetByName(sheetName);
    if (!sheet) { sheet = ss.insertSheet(sheetName); setupSheet(sheet); }
    if (sheet.getLastRow() < 2) setupSheet(sheet);

    const now = new Date();
    const tz = 'Asia/Taipei';
    const date = data.date || Utilities.formatDate(now, tz, 'yyyy/MM/dd');
    const time = data.time || Utilities.formatDate(now, tz, 'HH:mm');
    const isIncome = data.type === 'income';
    const amount = data.amount || 0;
    const newRow = sheet.getLastRow() + 1;

    const balanceFormula = `=IFERROR(SUM(D$3:D${newRow})-SUM(E$3:E${newRow}),0)`;

    sheet.appendRow([
      date, time,
      data.note || '',
      isIncome ? amount : '',
      !isIncome ? amount : '',
      balanceFormula
    ]);

    if (isIncome) sheet.getRange(newRow, 4).setNumberFormat('#,##0');
    else sheet.getRange(newRow, 5).setNumberFormat('#,##0');
    sheet.getRange(newRow, 6).setNumberFormat('#,##0');

    sheet.getRange(2, 4).setFormula('=IFERROR(SUM(D3:D1000),0)');
    sheet.getRange(2, 5).setFormula('=IFERROR(SUM(E3:E1000),0)');
    sheet.getRange(2, 6).setFormula('=D2-E2');

    return JSON.stringify({ success: true, message: '已寫入 ' + sheetName });
  } catch(err) {
    return JSON.stringify({ success: false, error: err.toString() });
  }
}

function getStats(clinicName) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheetMap = {
      '泰山植德現金(金庫)': '泰山植德現金(金庫)',
      '泰山植德帳戶(玉山)': '泰山植德帳戶(玉山)',
      '南崁植德現金(金庫)': '南崁植德現金(金庫)',
      '南崁植德帳戶(台新)': '南崁植德帳戶(台新)',
      '板橋尚美現金(金庫)': '板橋尚美現金(金庫)',
      '板橋植德現金(金庫)': '板橋植德現金(金庫)',
      '板橋植德帳戶': '板橋植德帳戶'
    };
    const sheetName = sheetMap[clinicName];
    if (!sheetName) return JSON.stringify({ success: false, error: '找不到工作表' });

    const sheet = ss.getSheetByName(sheetName);
    if (!sheet || sheet.getLastRow() < 3)
      return JSON.stringify({ success: true, records: [], months: [] });

    const lastRow = sheet.getLastRow();
    const data = sheet.getRange(3, 1, lastRow - 2, 5).getValues();

    const records = [], monthSet = new Set();

    data.forEach((row, idx) => {
      const rowIndex = idx + 3;

      let date = '';
      if (row[0] instanceof Date) {
        const d = row[0];
        date = d.getFullYear() + '/' +
          String(d.getMonth()+1).padStart(2,'0') + '/' +
          String(d.getDate()).padStart(2,'0');
      } else {
        date = String(row[0] || '').trim();
      }
      if (!date) return;

      const month = date.length >= 7 ? date.substring(0, 7) : '';
      if (month) monthSet.add(month);

      const note = String(row[2] || '').trim();
      const income = parseFloat(row[3]) || 0;
      const expense = parseFloat(row[4]) || 0;

      if (income > 0) {
        records.push({ date, type: 'income', amount: income, note, rowIndex });
      } else if (expense > 0) {
        records.push({ date, type: 'expense', amount: expense, note, rowIndex });
      }
    });

    return JSON.stringify({
      success: true,
      records,
      months: Array.from(monthSet),
      lastRow
    });
  } catch(err) {
    return JSON.stringify({ success: false, error: err.toString() });
  }
}

function setupSheet(sheet) {
  const header = sheet.getRange(1, 1, 1, 6);
  header.setValues([['日期', '時間', '說明', '收入', '支出', '結餘']]);
  header.setBackground('#1a1a2e');
  header.setFontColor('white');
  header.setFontWeight('bold');
  header.setFontSize(12);

  const total = sheet.getRange(2, 1, 1, 6);
  total.setValues([['', '', '合計',
    '=IFERROR(SUM(D3:D1000),0)',
    '=IFERROR(SUM(E3:E1000),0)',
    '=D2-E2']]);
  total.setBackground('#ede9fe');
  total.setFontWeight('bold');
  total.setFontSize(12);

  sheet.setColumnWidth(1, 110);
  sheet.setColumnWidth(2, 75);
  sheet.setColumnWidth(3, 200);
  sheet.setColumnWidth(4, 110);
  sheet.setColumnWidth(5, 110);
  sheet.setColumnWidth(6, 110);
  sheet.setFrozenRows(2);
}

function writeRecord(data) {
  return JSON.parse(handleRequest(data));
}

function fixBalanceFormulas() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheets = [
    '泰山植德現金(金庫)', '泰山植德帳戶(玉山)',
    '南崁植德現金(金庫)', '南崁植德帳戶(台新)',
    '板橋尚美現金(金庫)', '板橋植德現金(金庫)', '板橋植德帳戶'
  ];

  sheets.forEach(name => {
    const sheet = ss.getSheetByName(name);
    if (!sheet || sheet.getLastRow() < 3) return;

    const lastRow = sheet.getLastRow();
    for (let row = 3; row <= lastRow; row++) {
      sheet.getRange(row, 6).setFormula(`=IFERROR(SUM(D$3:D${row})-SUM(E$3:E${row}),0)`);
      sheet.getRange(row, 6).setNumberFormat('#,##0');
    }
  });

  Logger.log('修正完成！');
}
