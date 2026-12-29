/** @OnlyCurrentDoc */
const MY_EMAIL = "nilisawovi@gmail.com";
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
    if (Object.values(data).some(value => value.length > 1000)) {
    return page("Please shorten your answers.");
  }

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
  MailApp.sendEmail(email, "Nilanie Inspections: we received your request",
                    CHECKLIST,
                    {name: "Nilanie Inspections", htmlBody: emailHtml()});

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
  return ContentService.createTextOutput(message);
}

function emailHtml() {
  const items = [
    "Your ID and contact details",
    "Proof of ownership or interest in the land",
    "Signed authorisation for us and our named inspector (we will send the form)",
    "Signed service agreement and privacy consent (we will send these)",
    "GhanaPost GPS address and map pin",
    "Builder's name and contact, and confirmation they have been told",
    "Drawings, building permit, builder's contract, materials list and payment records, where available",
    "Any disputes, occupants, land guards, dogs or other hazards"
  ];
  const list = items.map(item => `<li style="margin-bottom:8px">${item}</li>`).join("");

  return `
  <div style="max-width:600px;margin:auto;border:2px solid #132a38;border-radius:10px;overflow:hidden;font-family:Arial,sans-serif;color:#132a38">
    <table width="100%" cellpadding="16" style="background:#132a38;border-bottom:6px solid #ffb000">
      <tr>
        <td width="56">
          <div style="width:56px;height:56px;line-height:56px;text-align:center;font-size:30px;background:#ffb000;border-radius:50%">&#128119;</div>
        </td>
        <td style="color:#ffffff;font-size:24px;font-weight:bold">
          Nilanie Inspections
          <div style="font-size:13px;font-weight:normal;color:#ffb000">Your eyes on site in Ghana</div>
        </td>
      </tr>
    </table>
    <div style="padding:24px;line-height:1.5">
      <p style="font-size:20px"><b>Thank you for your request.</b></p>
      <p>Your date is <b>not confirmed yet</b>. Please prepare:</p>
      <ol>${list}</ol>
      <p style="background:#fff3cd;padding:12px;border-left:5px solid #ffb000">
        Please do <b>not</b> email ID or land documents yet. We will tell you how to send them.
      </p>
      <p>Kind regards,<br><b>Nilanie Inspections</b></p>
    </div>
    <div style="background:#f4f6f7;padding:12px;text-align:center;font-size:12px">
      Independent site inspections in Accra and nearby areas
    </div>
  </div>`;
}