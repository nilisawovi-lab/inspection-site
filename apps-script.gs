** @OnlyCurrentDoc */
const MY_EMAIL = "you@example.com";

function doPost(e) {
  const data = e.parameter;
  if (data.website) return page("Thank you.");

  const fields = ["name", "email", "phone", "country", "site",
                  "stage", "first", "second", "hazards"];
  const row = fields.map(field => safe(data[field]));

  SpreadsheetApp.getActiveSpreadsheet()
    .getSheetByName("Bookings")
    .appendRow([new Date(), "Pending", ...row]);

  MailApp.sendEmail(MY_EMAIL, "New booking received",
                    "Open your bookings sheet to view it.");
  return page("Request received. Your date is not confirmed yet.");
}

function safe(value) {
  value = value || "";
  return /^[=+\-@]/.test(value) ? "'" + value : value;
}

function page(message) {
  return HtmlService.createHtmlOutput("<p>" + message + "</p>");
}