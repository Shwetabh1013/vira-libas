/**
 * Vira Libas — lead logger for Google Sheets
 *
 * Setup (5 minutes):
 * 1. Create a Google Sheet. Extensions > Apps Script. Paste this whole file. Save.
 * 2. Deploy > New deployment > type "Web app".
 *    Execute as: Me.  Who has access: Anyone.  Deploy, then authorise.
 * 3. Copy the Web App URL (ends in /exec) into CONFIG.sheetWebhook in index.html.
 *
 * Tabs "B2B Leads" and "D2C Leads" are created automatically on the first lead.
 * The Status column has a dropdown: New Lead / Catalogue Sent / Follow-Up / Converted.
 */
const HEADERS = {
  B2B: ["Timestamp", "Name", "Business", "City", "State", "WhatsApp", "Quantity", "Category",
        "UTM Source", "UTM Campaign", "Status", "Notes"],
  D2C: ["Timestamp", "Name", "City", "Pincode", "WhatsApp", "Design", "Size",
        "UTM Source", "UTM Campaign", "Status", "Notes"]
};
const STATUSES = ["New Lead", "Catalogue Sent", "Follow-Up", "Converted"];

function doPost(e) {
  const d = JSON.parse(e.postData.contents);
  const type = d.type === "B2B" ? "B2B" : "D2C";
  const sheet = getSheet_(type);
  const row = type === "B2B"
    ? [new Date(), d.name, d.business, d.city, d.state, "'" + d.phone, d.qty, d.category,
       d.utm_source, d.utm_campaign, "New Lead", ""]
    : [new Date(), d.name, d.city, "'" + d.pincode, "'" + d.phone, d.product, d.size,
       d.utm_source, d.utm_campaign, "New Lead", ""];
  sheet.appendRow(row);
  return ContentService.createTextOutput("ok");
}

function getSheet_(type) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const name = type + " Leads";
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    const h = HEADERS[type];
    sh.getRange(1, 1, 1, h.length).setValues([h])
      .setFontWeight("bold").setBackground("#063B27").setFontColor("#FAF6EE");
    sh.setFrozenRows(1);
    const statusCol = h.indexOf("Status") + 1;
    const rule = SpreadsheetApp.newDataValidation().requireValueInList(STATUSES, true).build();
    sh.getRange(2, statusCol, 1000, 1).setDataValidation(rule);
  }
  return sh;
}
