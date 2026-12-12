/**
 * Yummy Delicacies: saves website enquiries into this Google Sheet.
 *
 * How it works: the website sends each enquiry here a moment before it opens WhatsApp.
 * This script checks it, cleans it, and adds one row. If anything goes wrong here,
 * the customer still reaches WhatsApp, so nothing is ever lost on their side.
 *
 * Setup is in the guide: "Yummy enquiries setup guide".
 */

// ---- Settings you may change --------------------------------------------------------
const SHEET_NAME = "Enquiries";     // the tab the rows are added to (made for you on first use)
const NOTIFY_EMAIL = "";            // REPLACE (optional): an email address to be told about each enquiry
const MAX_PER_MINUTE = 40;          // safety limit: more than this in one minute is ignored
const LIMITS = {                    // longest allowed text for each column
  type: 20, name: 60, area: 60, date: 40, qty: 20, estimate: 40, details: 1500
};
const MAX_BODY = 8000;              // anything bigger than this is ignored
// -------------------------------------------------------------------------------------

const HEADERS = ["Received (Lagos time)", "Type", "Name", "Area", "Date needed", "Quantity", "Estimate", "Details"];

// The website calls this.
function doPost(e) {
  try {
    const raw = e && e.postData && e.postData.contents ? e.postData.contents : "";
    if (!raw || raw.length > MAX_BODY) return reply_("ignored");

    const data = JSON.parse(raw);
    if (!data || typeof data !== "object") return reply_("ignored");
    if (data.hp) return reply_("ignored");            // a bot filled the hidden field
    if (!underLimit_()) return reply_("busy");

    const row = [
      Utilities.formatDate(new Date(), "Africa/Lagos", "yyyy-MM-dd HH:mm"),
      clean_(data.type, LIMITS.type),
      clean_(data.name, LIMITS.name),
      clean_(data.area, LIMITS.area),
      clean_(data.date, LIMITS.date),
      clean_(data.qty, LIMITS.qty),
      clean_(data.estimate, LIMITS.estimate),
      clean_(data.details, LIMITS.details)
    ];

    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      sheet_().appendRow(row);
    } finally {
      lock.releaseLock();
    }

    if (NOTIFY_EMAIL) {
      MailApp.sendEmail(NOTIFY_EMAIL, "New website enquiry: " + row[1], row.join("\n"));
    }
    return reply_("ok");
  } catch (err) {
    return reply_("error");
  }
}

// Opening the address in a browser only shows that it is alive.
function doGet() {
  return reply_("Yummy Delicacies enquiries are running.");
}

// Text only, trimmed, no hidden control characters, and never a formula.
function clean_(value, max) {
  let text = String(value == null ? "" : value)
    .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, "")
    .trim()
    .slice(0, max);
  // A leading = + - @ would be read by Sheets as a formula, so a quote mark is put in front.
  if (/^[=+\-@\t\r]/.test(text)) text = "'" + text;
  return text;
}

function sheet_() {
  const book = SpreadsheetApp.getActiveSpreadsheet();
  let tab = book.getSheetByName(SHEET_NAME);
  if (!tab) {
    tab = book.insertSheet(SHEET_NAME);
    tab.appendRow(HEADERS);
    tab.setFrozenRows(1);
    tab.getRange(1, 1, 1, HEADERS.length).setFontWeight("bold");
  }
  return tab;
}

// A simple brake: counts enquiries per minute for the whole sheet.
function underLimit_() {
  const cache = CacheService.getScriptCache();
  const key = "min_" + Math.floor(Date.now() / 60000);
  const count = Number(cache.get(key) || 0) + 1;
  cache.put(key, String(count), 120);
  return count <= MAX_PER_MINUTE;
}

function reply_(text) {
  return ContentService.createTextOutput(text);
}
