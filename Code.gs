/**
 * MSME Cluster Visit Link — Apps Script web app
 * Serves the MSME Cluster Visit Report form (doGet) and appends one row per visit
 * to the "MSME Cluster Responses" tab of the spreadsheet below.
 * Branch list is read live from the "MSME Cluster Mapping" tab.
 */
var SHEET_ID = '1XJ8i3zWWB_7eX3L5zncFb_u5OnuHoJjJMpdZNx2kqN4';
var RESP = 'MSME Cluster Responses';
var MAP = 'MSME Cluster Mapping';
var HEADERS = ['Reported On','Visit Date','Zone','Region','Branch Code','Branch Name','Mapped Cluster','Sub Cluster',
  'Cluster Reported','Visited By','Designation',
  'Q1 On Scheduled Cluster Day','Q2 MSME Units Visited','Q3 Met Industry/Trade Association','Q4 Met Existing Borrowers',
  'Q5 New Leads (No.)','Q6 Lead Amount (Rs lakh)','Q7 Schemes Explained','Q8 Applications/Documents Collected',
  'Q9 Sanction/In-principle Given','Q10 Brief Outcome','Zone (Other)','Region (Other)','Branch (Other)'];

function sheet_() {
  var ss = SpreadsheetApp.openById(SHEET_ID);
  var sh = ss.getSheetByName(RESP);
  if (!sh) sh = ss.insertSheet(RESP);
  if (sh.getLastRow() === 0) {
    sh.appendRow(HEADERS);
    sh.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold').setBackground('#0B2E59').setFontColor('#FFFFFF');
    sh.setFrozenRows(1);
  }
  return sh;
}

function fmtDate_(iso) {
  var p = String(iso || '').split('-');
  return p.length === 3 ? p[2] + '.' + p[1] + '.' + p[0] : String(iso || '');
}

function num_(x) {
  var n = Number(x);
  return isNaN(n) ? '' : n;
}

function row_(f) {
  var now = Utilities.formatDate(new Date(), 'Asia/Kolkata', 'dd.MM.yyyy HH:mm');
  return [now, fmtDate_(f.vdate), f.zone, f.region, f.branchCode ? "'" + f.branchCode : '', f.branch,
    f.mappedCluster, f.subCluster, f.cluster, f.vname, f.desig,
    f.q1, num_(f.q2), f.q3, f.q4, num_(f.q5), num_(f.q6), f.q7, num_(f.q8), num_(f.q9),
    f.outcome || '', f.zoneOther || '', f.regionOther || '', f.branchOther || ''];
}

function save_(f) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    sheet_().appendRow(row_(f));
  } finally {
    lock.releaseLock();
  }
}

/** Called by the form page (google.script.run). */
function submitVisit(f) {
  if (!f || !f.vdate || !f.zone || !f.vname) throw new Error('Required fields missing');
  save_(f);
  return { ok: true };
}

/** Branch list for the form: [zone, region, code, branch, cluster, subCluster, clusterDay] */
function getMapping() {
  var sh = SpreadsheetApp.openById(SHEET_ID).getSheetByName(MAP);
  var v = sh.getDataRange().getDisplayValues();
  v.shift();
  return v.filter(function (r) { return r[0] && r[2]; }).map(function (r) {
    return r.slice(0, 7).map(function (c) { return String(c).trim(); });
  });
}

/** For a page hosted elsewhere (e.g. GitHub Pages) that posts JSON. */
function doPost(e) {
  try {
    save_(JSON.parse(e.postData.contents));
    return ContentService.createTextOutput(JSON.stringify({ ok: true })).setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ ok: false, error: String(err) })).setMimeType(ContentService.MimeType.JSON);
  }
}

/** Opening the web app link shows the form. */
function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('MSME Cluster Visit Report | Central Bank of India')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/** Run once from the editor to give the script access to the sheet. */
function setup() {
  sheet_();
  Logger.log('Mapping rows: ' + getMapping().length);
}
