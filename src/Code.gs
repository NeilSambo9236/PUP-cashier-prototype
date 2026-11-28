
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Cashier System')
    .addItem('New Transaction', 'showTransactionForm')
    .addToUi();
}


// Open the transaction interface.
function showTransactionForm() {
  const html = HtmlService.createTemplateFromFile('TransactionForm')
    .evaluate()
    .setWidth(600)
    .setHeight(500);

  SpreadsheetApp.getUi().showModalDialog(html, 'New transaction');
}


// Include HTML files such as Styles and JavaScript.
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}


// Save multiple transaction rows.
function saveTransactions(rows) {

  if (!rows || rows.length === 0) {
    throw new Error('No transactions were provided.');
  }

  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = spreadsheet.getSheetByName('Transactions');

  // Create the Transactions sheet if it does not exist.
  if (!sheet) {
    sheet = spreadsheet.insertSheet('Transactions');
  }

  // Add headers if the sheet is empty.
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(['Date', 'Name', 'Amount']);
  }

  // Validate and prepare transaction rows.
  const preparedRows = rows.map(function(row) {

    const date = row.date;
    const name = String(row.name || '').trim();
    const amount = Number(row.amount);

    if (!date || !name || !Number.isFinite(amount) || amount <= 0) {
      throw new Error('One or more transactions contain invalid data.');
    }

    return [date, name, amount];

  });

  // Append all transactions at once.
  const startRow = sheet.getLastRow() + 1;

  sheet.getRange(
    startRow,
    1,
    preparedRows.length,
    3
  ).setValues(preparedRows);

  return preparedRows.length + ' transaction(s) saved successfully.';
}
