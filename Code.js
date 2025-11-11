function sendEmployeeReportTable() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const lastRow = sheet.getLastRow();
  const lastColumn = sheet.getLastColumn();

  if (lastRow < 2 || lastColumn < 1) {
    Logger.log("No data found. Exiting.");
    return;
  }

  // Get all data including headers
  const data = sheet.getRange(1, 1, lastRow, lastColumn).getValues();

  // Build HTML table
  let htmlBody = '<h2>Employee Monthly Report</h2>';
  htmlBody += '<table border="1" cellpadding="5" cellspacing="0" style="border-collapse:collapse;">';

  // Add header row
  htmlBody += '<tr>';
  data[0].forEach(header => {
    htmlBody += `<th>${header}</th>`;
  });
  htmlBody += '</tr>';

  // Add data rows
  for (let i = 1; i < data.length; i++) {
    htmlBody += '<tr>';
    data[i].forEach(cell => {
      htmlBody += `<td>${cell}</td>`;
    });
    htmlBody += '</tr>';
  }

  htmlBody += '</table>';

  const recipient = "jedworkg@gmail.com"; 
  const subject = "Employee Monthly Report";

  // Send email 
  MailApp.sendEmail({
    to: recipient,
    subject: subject,
    htmlBody: htmlBody
  });

  Logger.log("Employee report sent in a Table format!");
}
