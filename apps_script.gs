function sendDeadlineReminders() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const data = sheet.getDataRange().getValues();
  const today = new Date();

  for (let i = 1; i < data.length; i++) {
    const task = data[i][0];
    const dueDate = new Date(data[i][2]);
    const status = data[i][3];
    const email = data[i][4];

    if (status !== "Completed") {
      const diffDays = Math.ceil((dueDate - today) / (1000 * 60 * 60 * 24));

      if (diffDays <= 1) {
        MailApp.sendEmail(
          email,
          "Task Reminder: " + task,
          `Reminder: Your task "${task}" is due on ${dueDate.toDateString()}.`
        );
      }

      if (diffDays < 0) {
        sheet.getRange(i + 1, 4).setValue("Overdue");
      }
    }
  }
}
