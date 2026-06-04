
const CONFIG = {
  SHEET_NAME: "Feedback Responses",
  REPORT_RECIPIENT: "trainingteam@example.com"
};

function generateFeedbackReport() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.SHEET_NAME);
  const data = sheet.getDataRange().getValues();

  if (data.length < 2) return;

  let totalRating = 0;
  let recommendYes = 0;

  for (let i = 1; i < data.length; i++) {
    totalRating += Number(data[i][2]); // Instructor Rating
    if (String(data[i][4]).toLowerCase() === "yes") recommendYes++;
  }

  const responses = data.length - 1;
  const avgRating = (totalRating / responses).toFixed(2);
  const recommendRate = ((recommendYes / responses) * 100).toFixed(2);

  const doc = DocumentApp.create("Training Feedback Report");
  const body = doc.getBody();

  body.appendParagraph("Training Feedback Analytics Report");
  body.appendParagraph("Total Responses: " + responses);
  body.appendParagraph("Average Instructor Rating: " + avgRating);
  body.appendParagraph("Recommendation Rate: " + recommendRate + "%");

  doc.saveAndClose();

  const pdf = DriveApp.getFileById(doc.getId()).getBlob().getAs(MimeType.PDF);

  GmailApp.sendEmail(
    CONFIG.REPORT_RECIPIENT,
    "Monthly Training Feedback Report",
    "Attached is the latest training feedback report.",
    {attachments:[pdf]}
  );
}
