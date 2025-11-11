function sendWeeklyTaskSummary() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return; // No data
  
  // Read data (skip header row)
  const dataRange = sheet.getRange(2, 1, lastRow-1, 6);
  const data = dataRange.getValues();

  // Group tasks by assignee
  const tasksByPerson = {};
  data.forEach(row => {
    const [taskId, taskName, assignedTo, dueDate, status, numberOfPeople] = row;
    if (!tasksByPerson[assignedTo]) tasksByPerson[assignedTo] = [];
    tasksByPerson[assignedTo].push({taskId, taskName, assignedTo, dueDate, status, numberOfPeople});
  });

  // Send an email to each person
  for (const person in tasksByPerson) {
    const tasks = tasksByPerson[person];
    let htmlBody = "<h3>Your Weekly Task Summary</h3><table border='1' style='border-collapse:collapse'><tr><th>Task</th><th>Status</th><th>Due Date</th><th>Number of people</th></tr>";
    tasks.forEach(t => {
      htmlBody += `<tr><td>${t.taskName}</td><td>${t.status}</td><td>${t.dueDate}</td><td>${t.numberOfPeople}</td></tr>`;
    });
    htmlBody += "</table>";

    MailApp.sendEmail({
      to: person,
      subject: "Weekly Task Summary",
      htmlBody: htmlBody
    });
  }

  Logger.log("Weekly task summaries sent!");
}
