/** @OnlyCurrentDoc */
const MY_EMAIL = "you@example.com";
const DAILY_LIMIT = 20;

const CHECKLIST = `Thank you for your request. Your date is not confirmed yet.

Please prepare:
1. Your ID and contact details
2. Proof of ownership or interest in the land
3. Signed authorisation for us and our named inspector (we will send the form)
4. Signed service agreement and privacy consent (we will send these)
5. GhanaPost GPS address and map pin
6. Builder's name and contact, and confirmation they have been told
7. Drawings, building permit, builder's contract, materials list and payment records, where available
8. Any disputes, occupants, land guards, dogs or other hazards

Please do NOT email ID or land documents yet. We will tell you how to send them.

Nilanie Inspections`;

function doPost(e) {
  const data = e.parameter;
  if (data.website) return page("Thank you.");
  if (data.consent !== "yes") return page("Please tick the consent box.");

  const email = (data.email || "").trim();
  if (!/^[^\s@,;]+@[^\s@,;]+\.[^\s@,;]+$/.test(email)) {
    return page("Please go back and check your email address.");
  }
  if (!underLimit()) return page("Please try again tomorrow.");

  const fields = ["name", "email", "phone", "country", "site",
                  "stage", "first", "second", "hazards", "consent"];
  const row = fields.map(field => safe(data[field]));

  SpreadsheetApp.getActiveSpreadsheet()
    .getSheetByName("Bookings")
    .appendRow([new Date(), "Pending", ...row]);

  MailApp.sendEmail(MY_EMAIL, "New booking received",
                    "Open your bookings sheet to view it.");
  MailApp.sendEmail(email, "Your inspection request: documents needed",
                    CHECKLIST);

  return page("Request received. Check your email for the document list.");
}

function underLimit() {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  const today = Utilities.formatDate(new Date(), "Africa/Accra", "yyyy-MM-dd");
  const store = PropertiesService.getScriptProperties();
  const count = Number(store.getProperty(today) || 0);
  if (count < DAILY_LIMIT) store.setProperty(today, String(count + 1));
  lock.releaseLock();
  return count < DAILY_LIMIT;
}

function safe(value) {
  value = value || "";
  return /^[=+\-@]/.test(value) ? "'" + value : value;
}

function page(message) {
  return HtmlService.createHtmlOutput("<p>" + message + "</p>");
}