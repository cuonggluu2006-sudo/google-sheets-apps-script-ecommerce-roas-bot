/**
 * Free Google Apps Script — Daily Ad Spend & Break-Even ROAS Alert ($0/mo SaaS)
 * Paste into Extensions -> Apps Script in any Google Sheet with a tab named "Daily_Ads".
 * Columns: Date (A) | Channel (B) | Spend (C) | Revenue (D) | Orders (E)
 */
function sendDailyRoasAlert() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("Daily_Ads");
  if (!sheet) throw new Error("Missing 'Daily_Ads' sheet tab.");

  var rows = sheet.getDataRange().getValues();
  if (rows.length < 2) return;

  var totalSpend = 0;
  var totalRev = 0;
  var totalOrders = 0;

  for (var i = 1; i < rows.length; i++) {
    totalSpend += Number(rows[i][2]) || 0;
    totalRev += Number(rows[i][3]) || 0;
    totalOrders += Number(rows[i][4]) || 0;
  }

  var roas = totalSpend > 0 ? (totalRev / totalSpend).toFixed(2) : "0.00";
  var cpa = totalOrders > 0 ? (totalSpend / totalOrders).toFixed(2) : "N/A";
  var recipient = Session.getActiveUser().getEmail();

  var subject = "[Daily ROAS Bot] Spend: $" + totalSpend.toFixed(2) + " | ROAS: " + roas + "x";
  var body = [
    "Daily E-Commerce ROAS & Spend Summary",
    "-------------------------------------",
    "Total Ad Spend: $" + totalSpend.toFixed(2),
    "Total Revenue:  $" + totalRev.toFixed(2),
    "Total Orders:   " + totalOrders,
    "Blended ROAS:   " + roas + "x",
    "Blended CPA:    $" + cpa,
    "",
    "Need the full 3-Tab Net Profit + MER/ROAS Google Sheets Blueprint? -> https://cuongluu6.gumroad.com/l/ecom-profit-roas-sheets-bot"
  ].join("\n");

  MailApp.sendEmail(recipient, subject, body);
}
