// @ts-nocheck
/*******************************************************
 * Mail Merge for Batch Email (v10.0.0)
 * Maintained by Charlotte Lau
 * Last Update: 2026-11-29 (template editor, {{Field}} placeholders, shared email builder)
 * GitHub: https://github.com/charlotte-lau-hk/MailMergeForBatchEmail
 * Features: Rich-text, inline images, QR codes, attachments, multiple templates,
 *   auto-rerun, AI template suggestions, dynamic email preview
 *******************************************************/
// Mail limit: 
//     100/day for consumer Google account
//    1500/day for an Google Apps for Education account
// source: https://developers.google.com/apps-script/guides/services/quotas

function onOpen(e) {
  let ss = SpreadsheetApp.getActiveSpreadsheet();
  // [2026-11-28] Menu first, so Initialize Sheets is available even if sheets are missing
  SpreadsheetApp.getUi().createMenu("Mail Merge for Batch Email")
      .addItem('📑 Initialize Sheets', 'initializeSheets_')
      .addItem('📁 Pick Folder for Attachment', 'launchFolderPicker_')
      .addSeparator()
      .addItem('✏️ Edit Template', 'showTemplateEditor_')
      .addItem('🔍 Preview Merged Emails', 'previewMergedEmails_')
      .addItem('📧 Send Emails Now!', 'preSendEmails_')
      .addSeparator()
      .addItem('📬 Check Mail Quota', 'checkMailQuota_')
      .addToUi();

  updateDashboard_(ss, {"status": "Initializing..."});
  let dashboard = ss.getSheetByName("Dashboard");
  if (dashboard) dashboard.activate();

  const documentProperties = PropertiesService.getDocumentProperties();
  documentProperties.setProperty("SpreadsheetId", ss.getId()); // store doc id for time-driven trigger
  let triggerRecord = documentProperties.getProperty("triggerId");
  if (triggerRecord) {
    updateDashboard_(ss, {"status": "Trigger exists.", "trigger": triggerRecord});
  } else {
    updateDashboard_(ss, {"status": "Clean start.", "trigger": "---"});
  }

  protectSheets_(ss, ["Dashboard", "Usage"]);
  updateDashboard_(ss, {"quota": "(Run Check Mail Quota to update)"})
}

function onInstall(e) {
  onOpen(e);
}

// Validate settings before sending or previewing emails
function validateSettings_() {
  // first run, do checking first
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  updateDashboard_(ss, {"status": "Validating Settings"});
  SpreadsheetApp.flush(); // show now

  const documentProperties = PropertiesService.getDocumentProperties();
  var err = 0;
  
  // Check existence of necessary worksheets
  if (!ss.getSheetByName("Dashboard")) err++;
  if (!ss.getSheetByName("Datasheet")) err++;
  if (!ss.getSheetByName("Settings")) err++;
  if (!ss.getSheetByName("Template1")) err++;
  if (err) {
    var response = ui.alert("Fatal Error",
                          "Necessary worksheets are missing! Cannot proceed!"
                          +'\nRun "Initialize Sheets" in the menu to rebuild.',
                          ui.ButtonSet.OK);
    return false;
  }

  // [2026-11-30] Required Datasheet columns, found by header
  try {
    getControlColumns_(ss.getSheetByName("Datasheet"));
  } catch (e) {
    ui.alert("Datasheet Column Missing", e.message, ui.ButtonSet.OK);
    return false;
  }

  var settingsSheet = ss.getSheetByName("Settings");
  // [2026-12-01] Settings are found by their label in column A, not by fixed cells
  const missing = SETTINGS_LABELS_.filter(label => !settingCell_(settingsSheet, label));
  if (missing.length) {
    ui.alert("Settings Row Missing",
             "These rows are missing from the Settings sheet: " + missing.join(", ")
             + "\nRestore them, or run Initialize Sheets to recreate the Settings sheet.",
             ui.ButtonSet.OK);
    return false;
  }
  var ccList = String(settingCell_(settingsSheet, "Cc").getValue());
  var bccList = String(settingCell_(settingsSheet, "Bcc").getValue());
  // Validate Cc and Bcc lists
  if (ccList.length>0) {
    let ccArray = ccList.split(",").map(s => s.trim());
    let err = 0;
    ccArray.forEach((addr) => {
      if (!isValidEmail_(addr)) err++;
    })
    if (err) {
      Logger.log("Invalid email in Cc list! Check it please.");
      var response = ui.alert("Email Address Error in Cc List",
                    "There is an error in the Cc list."
                    +"\nPlease check email addresses in the list.",
                    ui.ButtonSet.OK);
      return false;              
    }
  }
  if (bccList.length>0) {
    let bccArray = bccList.split(",").map(s => s.trim());
    let err = 0;
    bccArray.forEach((addr) => {
      if (!isValidEmail_(addr)) err++;
    })
    if (err) {
      Logger.log("Invalid email in Bcc list! Check it please.");
      var response = ui.alert("Email Address Error in Bcc List",
                    "There is an error in the Bcc list."
                    +"\nPlease check email addresses in the list.",
                    ui.ButtonSet.OK);
      return false;
    }
  }

  // Check folder existence before sending
  var folderId = String(settingCell_(settingsSheet, "Folder ID").getValue()).trim();
  if (folderId.length==0) folderId = null;

  // Check folder existence
  if (folderId != null) {
    try {
      const folder = DriveApp.getFolderById(folderId);
      try { showFolderName_(settingCell_(settingsSheet, "Folder ID"), folder); } catch (err) { Logger.log(err.message); }
    } catch(e) {
      var response = ui.alert("Folder Error",
                          "The folder does not exist or you don't have permission to access it!"
                          +"\nClear or correct the Folder ID!",
                          ui.ButtonSet.OK);
      return false;
    }
  }

  documentProperties.setProperties({
    "ccList": ccList,
    "bccList": bccList,
    "folderId": folderId || "",
    "sendAs":  settingCell_(settingsSheet, "Send as").getValue(),
    "replyTo": settingCell_(settingsSheet, "Reply to").getValue(),
    "noReply": settingCell_(settingsSheet, "No reply").getValue()
  });
  // clear status on dashboard
  updateDashboard_(ss, {"status": "Validation done."});

  return true;
}

// [2026-11-27] Single rule for "To Send": TRUE (checkbox) or "Y"/"Yes" (any case)
function isMarkedToSend_(value) {
  if (typeof value == "boolean") return value;
  if (typeof value == "string") return ["y", "yes"].indexOf(value.trim().toLowerCase()) != -1;
  return false;
}

// Email address validation
function isValidEmail_(email) {
  return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email);
}

// Protect Sheets
function protectSheets_(ss, sheets) {
  sheets.forEach(sname => {
    let sheet = ss.getSheetByName(sname);
    if (sheet) {
      sheet.protect().setDescription("Read-only. Take care to edit.").setWarningOnly(true);
    }
  });
}

// Update Dashboard
// - ss: SpreadSheet object
// - quota: Mail Quota Remaining
// - lastRun: Last Run Time
// - status: Current Status
// - trigger: Trigger Status
function updateDashboard_(ss, opts = null) {
  let {quota, lastRun, status, trigger} = opts;
  let sheet = ss.getSheetByName("Dashboard");
  if (sheet) {
    if (quota) sheet.getRange("B5").setValue(quota);
    if (lastRun) sheet.getRange("B6").setValue(lastRun);
    if (status) sheet.getRange("B7").setValue(status);
    if (trigger) sheet.getRange("B8").setValue("{"+trigger+"}");
    sheet.autoResizeColumn(2);
    sheet.setColumnWidth(2, sheet.getColumnWidth(2) * 1.1);
  }
  SpreadsheetApp.flush(); // show now
}

// List rows to send
function listRowsToSend_() {
  let ss = SpreadsheetApp.getActiveSpreadsheet();
  let dataSheet = ss.getSheetByName("Datasheet");
  let numRows = dataSheet.getMaxRows() - 1;
  if (numRows < 1) return [];
  // [2026-11-30] Columns found by header, as in sending
  const cols = getControlColumns_(dataSheet);
  let toSendValues = dataSheet.getRange(2, cols.toSend, numRows, 1).getValues();
  let doneValues = dataSheet.getRange(2, cols.done, numRows, 1).getValues();
  // rows marked to send and not yet sent (numbers are relative: sheet row = number + 1)
  let toSendList = [];
  for (let i = 0; i < numRows; i++) {
    if (!isMarkedToSend_(toSendValues[i][0])) continue;
    if (String(doneValues[i][0]) == "Done") continue;
    toSendList.push(i + 1);
  }
  return toSendList;
}

// Prepare to send emails
function preSendEmails_() {
  ensureCheckboxTrigger_();
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!validateSettings_()) {
    Logger.log("Settings invalid. Stop.");
    updateDashboard_(ss, {"status": "Settings invalid. Stop."});
    return;
  }

  // [2026-11-29] Pre-send check: find problems before any email is sent
  updateDashboard_(ss, {"status": "Checking rows to send..."});
  SpreadsheetApp.flush();
  let check = preSendCheck_(ss, PropertiesService.getDocumentProperties().getProperties());
  let problems = check.errors.length + check.warnings.length;
  if (check.rows == 0 && problems == 0) {
    updateDashboard_(ss, {"status": "Nothing to send"});
    ui.alert("Nothing to Send", "No rows are marked to send (or all are already Done).", ui.ButtonSet.OK);
    return;
  }
  let proceed;
  if (problems > 0 || check.incomplete) {
    updateDashboard_(ss, {"status": "Pre-send check: " + check.errors.length + " error(s), "
                                    + check.warnings.length + " warning(s)"});
    proceed = (ui.alert("Problems Found", preSendCheckMessage_(check), ui.ButtonSet.YES_NO) == ui.Button.YES);
  } else {
    updateDashboard_(ss, {"status": "Pre-send check: no problems found"});
    // Ref: https://developers.google.com/apps-script/reference/base/ui#alerttitle-prompt-buttons
    proceed = (ui.alert('Confirm Sending Emails',
                        "Pre-send check found no problems in " + check.rows + " row(s)."
                        + "\nYou are about to send batch emails. Proceed?"
                        + "\nNote: Any time-based triggers will be cleared.",
                        ui.ButtonSet.OK_CANCEL) == ui.Button.OK);
  }
  if (!proceed) {
    updateDashboard_(ss, {"status": "Sending cancelled"});
    return;
  }

  // check remaining quota before proceed
  // [2026-11-30] Quota counts every recipient (To + Cc + Bcc), plus 1 for the log email
  let emailQuotaRemaining = MailApp.getRemainingDailyQuota();
  let settings = PropertiesService.getDocumentProperties().getProperties();
  let needed = check.rows * recipientsPerEmail_(settings.ccList, settings.bccList) + 1;
  if (needed > emailQuotaRemaining) {
    var response = ui.alert('Mail Quota Not Enough',
                            "Sending " + check.rows + " email(s) needs " + needed + " recipient(s) of quota "
                            + "(To, Cc and Bcc each count, plus 1 for the log email), "
                            + "but your remaining quota is " + emailQuotaRemaining + "."
                            + "\nSending will stop when the quota runs out. Proceed anyway?",
                            ui.ButtonSet.OK_CANCEL);
    if (response != ui.Button.OK) { // Cancel or closed with X
      updateDashboard_(ss, {"status": "Sending cancelled"});
      return;
    }
  }

  sendEmails_({ fresh: true });
}

// handler for File Picker functions
function setAttachmentFolderId_(folderId) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Settings");
  const cell = settingCell_(sheet, "Folder ID");
  if (!cell) throw new Error("The Settings sheet has no Folder ID row. Run Initialize Sheets to recreate it.");
  cell.setValue(folderId);
  showFolderName_(cell, DriveApp.getFolderById(folderId));
}

// [2026-12-01] Settings rows, found by the label in column A
const SETTINGS_LABELS_ = ["Cc", "Bcc", "Folder ID", "Send as", "Reply to", "No reply"];
const FOLDER_PICK_LABEL_ = "Choose folder";

function settingCell_(sheet, label) {
  if (!sheet) return null;
  const labels = sheet.getRange(1, 1, sheet.getLastRow() || 1, 1).getValues();
  const want = label.toLowerCase();
  for (let i = 0; i < labels.length; i++) {
    if (String(labels[i][0]).trim().toLowerCase() == want) return sheet.getRange(i + 1, 2);
  }
  return null;
}

// Folder name, linked to the folder, in the Remarks cell next to the Folder ID
function showFolderName_(idCell, folder) {
  const name = "📁 " + folder.getName();
  const remark = idCell.offset(0, 1);
  if (remark.getValue() == name) return;
  remark.setRichTextValue(SpreadsheetApp.newRichTextValue().setText(name).setLinkUrl(folder.getUrl()).build());
}

// to call Folder Picker
function launchFolderPicker_() {
  ensureCheckboxTrigger_();
  FP_showFolderPicker(setAttachmentFolderId_);
}

// Check and show mail quota
function checkMailQuota_() {
  ensureCheckboxTrigger_();
  let ss = SpreadsheetApp.getActiveSpreadsheet();
  let emailQuotaRemaining = MailApp.getRemainingDailyQuota();
  updateDashboard_(ss, {"quota": emailQuotaRemaining});
  var ui = SpreadsheetApp.getUi();
  ui.alert("Remaining Daily Quota",
           "Your remaining mail quota is: " + emailQuotaRemaining,
           ui.ButtonSet.OK);
}

// [2026-11-28] v9.3.0: One sending run may span several executions (rerun trigger).
// A run started from the menu passes {fresh: true}; the rerun trigger passes its event object.
function sendEmails_(e) {
  const fresh = (e && e.fresh === true);
  let ss = SpreadsheetApp.getActiveSpreadsheet();
  if (ss == null) {
    // get id from properties in case of time-driven trigger
    let id = PropertiesService.getDocumentProperties().getProperty("SpreadsheetId");
    ss = SpreadsheetApp.openById(id);
  }

  // Refuse to start while another run is sending
  const lock = LockService.getDocumentLock() || LockService.getScriptLock();
  if (!lock.tryLock(1000)) {
    showAlert_("Sending in Progress", "Another sending run is in progress. Please wait for it to finish.");
    return;
  }

  RUN_ENDED_ = false;
  if (fresh) clearRunLog_();
  try {
    sendBatch_(ss, fresh);
  } catch (err) {
    // Any unexpected error: record it, stop, and still send the log
    log_("ERROR: " + err.message);
    console.error(err);
    try { clearTriggers_(); } catch (e2) { log_("Clearing triggers failed: " + e2.message); }
    const status = isQuotaError_(err)
      ? "Stopped: daily email quota reached. Run again tomorrow to continue."
      : "Stopped with error: " + err.message + " (see log email)";
    try {
      updateDashboard_(ss, {"status": status, "quota": MailApp.getRemainingDailyQuota()});
    } catch (e4) { console.error(e4); }
    try { endRun_(); } catch (e3) { console.error(e3); }
  } finally {
    if (!RUN_ENDED_) appendRunLog_(); // keep this part of the log for the next execution
    lock.releaseLock();
  }
}

function sendBatch_(ss, fresh) {
  let status = fresh ? "Start running" : "Continue running (from trigger)";
  let timeRun = Utilities.formatDate(new Date(EXEC_START_), "GMT+8", "yyyy-MM-dd HH:mm:ss");
  updateDashboard_(ss, {"status": status, "lastRun": timeRun, "trigger": "---"});
  log_(status);
  clearTriggers_();

  var dataSheet = ss.getSheetByName("Datasheet");
  // [2026-11-30] "To Send" and "Done?" are found by their headers (throws if missing)
  const cols = getControlColumns_(dataSheet);
  if (dataSheet.getMaxRows() < 2) throw new Error("The Datasheet has no data rows");
  var dataRange = dataSheet.getRange(2, 1, dataSheet.getMaxRows() - 1, dataSheet.getMaxColumns());
  const setStatus = (rowNum, text) => dataSheet.getRange(rowNum, cols.done).setValue(text);

  // Get settings configurations
  const documentProperties = PropertiesService.getDocumentProperties();
  let settings = documentProperties.getProperties(); // at this stage, property must exist
  let {ccList, bccList, folderId, sendAs, replyTo, noReply} = settings;
  if (!folderId) folderId = null;

  var folder = null;
  if (folderId != null) {
    folder = DriveApp.getFolderById(folderId);
  } else {
    log_("Attachment folder is NULL. Emails with attachments will not be sent!");
  }

  // Each email uses one quota unit per recipient (To + Cc + Bcc); keep 1 for the log email
  let emailQuotaRemaining = MailApp.getRemainingDailyQuota();
  const unitsPerEmail = recipientsPerEmail_(ccList, bccList);

  // [2026-11-30] Templates, folders, files and images are looked up once per execution
  const ctx = { ss: ss, folder: folder, converter: makeConverter_(), cache: newBuildCache_() };

  // One object per row; merge fields use the values as displayed in the sheet
  var objects = getRowsData_(dataSheet, dataRange, 1, true);
  let slowestRowMs = 0;

  for (var i=0; i<objects.length; ++i) {
    var rowData = objects[i];
    // [2026-11-27] Actual sheet row of this record (empty rows are skipped by getRowsData_)
    var rowNum = dataRange.getRow() + rowData.__rowIndex;

    if (!isMarkedToSend_(rowData.toSend)) continue;
    var done = (rowData.done === undefined) ? "" : String(rowData.done);
    if (done == "Done") continue;
    // [2026-11-30] Rows that failed in this run are not retried by the automatic re-run
    if (!fresh && done.indexOf("Error") == 0) continue;

    // [2026-11-30] Check time before every row, with room for the slowest row so far
    if (timeLeftMs_() < Math.max(20000, slowestRowMs * 1.5)) {
      log_("Execution time limit near. Continuing in 30 seconds.");
      updateDashboard_(ss, {"quota": emailQuotaRemaining});
      setRerunTrigger_();
      return;
    }
    const rowStart = Date.now();

    var sent = false;
    // [2026-11-28] An unexpected error in one row marks that row and the run continues
    try {
      if (!isValidEmail_(rowData.emailAddressToSend)) {
        log_("Row " + rowNum + ": invalid email: " + rowData.emailAddressToSend);
        setStatus(rowNum, "Error: Invalid email");
        continue;
      }

      // [2026-11-29] v10: the shared builder prepares template, attachments and images
      var built = buildEmail_(rowData, ctx);
      if (built.error) {
        log_("Row " + rowNum + ": skipped (" + built.error + "): " + rowData.emailAddressToSend);
        setStatus(rowNum, "Error and Skipped (" + built.error + ")");
        continue;
      }

      // [2026-11-28] Stop cleanly before the daily quota runs out
      if (emailQuotaRemaining - unitsPerEmail < 1) {
        log_("Daily email quota reached. Stopped before row " + rowNum + ". Run again tomorrow to continue.");
        clearTriggers_();
        updateDashboard_(ss, {"status": "Stopped: daily email quota reached. Run again tomorrow to continue.",
                              "quota": emailQuotaRemaining});
        endRun_();
        return;
      }

      // Send out now
      var opts = { htmlBody: built.htmlBody };
      if (built.attachments.length > 0) opts['attachments'] = built.attachments;
      if (ccList != "") opts['cc'] = ccList;
      if (bccList != "") opts['bcc'] = bccList;
      if (sendAs != "") opts['name'] = sendAs;
      if (replyTo != "") opts['replyTo'] = replyTo;
      if (noReply == true || String(noReply).toLowerCase() == "true") opts['noReply'] = true;
      if (Object.keys(built.inlineImages).length > 0) opts['inlineImages'] = built.inlineImages;

      // Ref: https://developers.google.com/apps-script/reference/mail/mail-app#sendEmail(String,String,String,Object)
      MailApp.sendEmail(rowData.emailAddressToSend, built.subject, built.plainBody, opts);
      sent = true;
      emailQuotaRemaining -= unitsPerEmail;
      log_("Row " + rowNum + ": sent to " + rowData.emailAddressToSend + " (" + built.attachments.length + " attachment(s))");

      // Mark "Done" and save it now, so a sent email is never sent again
      setStatus(rowNum, "Done");
      SpreadsheetApp.flush();
    } catch (err) {
      if (isQuotaError_(err)) throw err; // daily quota exhausted: stop the whole run
      log_("Row " + rowNum + ": " + (sent ? "sent, but then error: " : "skipped (error: ") + err.message + (sent ? "" : ")"));
      try {
        setStatus(rowNum, sent ? "Done" : "Error and Skipped (" + err.message + ")");
      } catch (e2) {
        log_("Row " + rowNum + ": could not write status: " + e2.message);
      }
    } finally {
      slowestRowMs = Math.max(slowestRowMs, Date.now() - rowStart);
    }
  }

  // Up to this point, all records processed
  log_("All rows processed. Email quota remaining: " + (emailQuotaRemaining - 1));
  updateDashboard_(ss, {"status": "Completed", "quota": emailQuotaRemaining - 1});
  clearTriggers_();
  endRun_();
}

// [2026-11-30] Start of this execution (global code runs once at the start of every execution)
var EXEC_START_ = Date.now();
const EXEC_BUDGET_MS_ = 340 * 1000; // Apps Script stops an execution at 6 minutes (360 s)

function timeLeftMs_() {
  return EXEC_BUDGET_MS_ - (Date.now() - EXEC_START_);
}

// Recipients counted per email (To + Cc + Bcc)
function recipientsPerEmail_(ccList, bccList) {
  const count = (list) => (list ? String(list).split(",").filter(s => s.trim() != "").length : 0);
  return 1 + count(ccList) + count(bccList);
}

// [2026-11-30] Columns of "To Send" and "Done?" (1-based), found by header; throws if missing
function getControlColumns_(dataSheet) {
  const headers = dataSheet.getRange(1, 1, 1, dataSheet.getMaxColumns()).getValues()[0];
  const keys = headers.map(h => (String(h).trim() == "" ? "" : normalizeHeader_(h)));
  const find = (key) => keys.indexOf(key) + 1;
  const cols = { toSend: find("toSend"), done: find("done"), email: find("emailAddressToSend"), template: find("template") };
  const missing = [];
  if (!cols.toSend) missing.push("To Send");
  if (!cols.done) missing.push("Done?");
  if (!cols.email) missing.push("Email Address to Send");
  if (!cols.template) missing.push("Template");
  if (missing.length > 0) {
    throw new Error("Datasheet column(s) not found: " + missing.join(", ")
                    + ". Check the header row or run Initialize Sheets.");
  }
  return cols;
}

// ---------- Run log (kept across executions of one run) [2026-11-28] ----------
var RUN_LOG_ = [];        // lines from this execution
var RUN_ENDED_ = false;   // true once the log email has been sent and the stored log cleared
const RUN_LOG_CHUNK_ = 3000;    // characters per property (max 9 KB per value, up to 3 bytes per character)
const RUN_LOG_MAX_ = 90000;     // keep the stored log well under the 500 KB property limit

function log_(message) {
  Logger.log(message);
  RUN_LOG_.push(Utilities.formatDate(new Date(), "GMT+8", "HH:mm:ss") + "  " + message);
}

function loadRunLog_() {
  const props = PropertiesService.getDocumentProperties();
  const count = parseInt(props.getProperty("runLogChunks") || "0", 10);
  let text = "";
  for (let i = 0; i < count; i++) text += props.getProperty("runLog_" + i) || "";
  return text;
}

function clearRunLog_() {
  const props = PropertiesService.getDocumentProperties();
  const count = parseInt(props.getProperty("runLogChunks") || "0", 10);
  for (let i = 0; i < count; i++) props.deleteProperty("runLog_" + i);
  props.deleteProperty("runLogChunks");
}

function appendRunLog_() {
  if (RUN_LOG_.length == 0) return;
  let text = loadRunLog_() + RUN_LOG_.join("\n") + "\n";
  RUN_LOG_ = [];
  if (text.length > RUN_LOG_MAX_) {
    text = "(earlier lines omitted)\n" + text.substring(text.length - RUN_LOG_MAX_);
  }
  clearRunLog_();
  const props = PropertiesService.getDocumentProperties();
  const chunks = {};
  let n = 0;
  for (let i = 0; i < text.length; i += RUN_LOG_CHUNK_) {
    chunks["runLog_" + n] = text.substring(i, i + RUN_LOG_CHUNK_);
    n++;
  }
  chunks["runLogChunks"] = String(n);
  props.setProperties(chunks);
}

// Send the whole run's log to the account running the script, then clear it
function endRun_() {
  appendRunLog_();
  const body = loadRunLog_();
  const recipient = Session.getEffectiveUser().getEmail();
  const timeStr = Utilities.formatDate(new Date(), "GMT+8", "yyyy-MM-dd HH:mm:ss");
  const subject = "** Mail Merge Log ** (" + timeStr + ")";
  const html = body.split("\n").join("<br>");
  MailApp.sendEmail(recipient, subject, body, { htmlBody: html, noReply: true });
  clearRunLog_();
  RUN_ENDED_ = true;
}

// Errors from MailApp when the daily quota is used up
function isQuotaError_(err) {
  // [2026-11-30] Only the daily limit; per-message limits (attachment or body size) are row errors
  return /too many times for one day|daily quota/i.test(String(err && err.message));
}

// Alert only when a user interface exists (not in trigger runs)
function showAlert_(title, message) {
  Logger.log(title + ": " + message);
  try {
    let ui = SpreadsheetApp.getUi();
    ui.alert(title, message, ui.ButtonSet.OK);
  } catch (e) {
    // no UI available
  }
}

// [2026-11-28] Convert the HTML body to readable plain text
function htmlToPlainText_(html) {
  return String(html)
    .replace(/<img[^>]*>/gi, "[image]")
    .replace(/<a [^>]*href=["']([^"']+)["'][^>]*>([\s\S]*?)<\/a>/gi,
             (m, url, text) => (text == url ? url : text + " (" + url + ")"))
    .replace(/<br\s*\/?>/gi, "\n")
    .replace(/<li[^>]*>/gi, "- ")
    .replace(/<\/li>/gi, "\n")
    .replace(/<\/(p|div|h[1-6]|tr|ul|ol|table|blockquote)>/gi, "\n\n")
    .replace(/<\/t[dh]>/gi, "\t")
    .replace(/<[^>]+>/g, "")
    .replace(/&nbsp;/g, " ")
    .replace(/&lt;/g, "<").replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"').replace(/&#39;/g, "'")
    .replace(/&#(\d+);/g, (m, n) => String.fromCharCode(parseInt(n, 10)))
    .replace(/&amp;/g, "&")
    .replace(/[ \t]+\n/g, "\n")
    .replace(/\n{3,}/g, "\n\n")
    .trim();
}

// [2025-03-25] New feature for v9
// Initialize sheets 
function initializeSheets_() {
  let currentUser = Session.getActiveUser().getEmail();
  let ui = SpreadsheetApp.getUi();
  let ss = SpreadsheetApp.getActiveSpreadsheet();
  ensureCheckboxTrigger_();

  // To setup dashboard with default content
  const defaults = {
    "Dashboard": {
      data: [
          [ "Total Emails", '=countif(Datasheet!A:A,"Yes")+countif(Datasheet!A:A,"Y")+countif(Datasheet!A:A,TRUE)' ],
          [ "Emails Done", '=countif(Datasheet!B:B,"Done")' ],
          [ "Emails Remaining", "=B1-B2" ],
          [ "Progress", "=TO_PERCENT(B2/B1)" ],
          [ "Remaining Quota", "(Run Check Mail Quota in menu to update)" ],
          [ "Last Run Time", "---" ],
          [ "Status", "Idle (Job not started yet)" ],
          [ "Trigger ID", "---" ]
      ],
      format: {
        "border": true,
        "firstColumnBold": true
      }
    },
    "Template1": {
      data: [
        [ "Subject",
          'Result for {{UserName}} ({{UserID}})'],
        [ "Body (Markdown)",
          'Dear {{UserName}} ({{UserID}}),\n\n' +
          'Your **elective subject** results:\n\n' +
          '- X1: {{X1}}\n' +
          '- X2: {{X2}}\n' +
          '- X3: {{X3}}\n\n' +
          '**Image file**\n' +
          '{{imgfile1}}\n\n' +
          '**Image link**\n' +
          '{{imglink1}}\n\n' +
          '**QR code**\n' +
          '{{qrdata1}}\n\n' +
          'Administrator'
        ],
        [ "Use Template Editor", false ]
      ],
      format: {
        "border": true,
        "firstColumnBold": true
      }
    },
    "Datasheet": {
      data: [
        [ "To Send", "Done?", "Email Address to Send", "Template", "Attachment List", "Subfolder", "UserID", "UserName", "X1", "X2", "X3", "imgfile1", "qrdata1", "imglink1"],
        [ "Yes", "", "user@example.com", "Template1", "", "", "1001", "Alice Chan", "Physics", "Chemistry", "Biology", "sunset1.jpg", "https://github.com/charlotte-lau-hk", "https://raw.githubusercontent.com/charlotte-lau-hk/MailMergeForBatchEmail/main/test-data/sunset2.jpg"],
        [ "", "", "user@example.com", "Template1", "ABC.pdf,PQR.pdf", "", "1002", "Bob Wong", "Geography", "History", "Economics", "", "", ""],
        [ "", "", "user@example.com", "Template1", "XYZ.pdf", "subfolder1", "1003", "Cathy Lee", "Literature", "Visual Arts", "Music", "", "", ""]
      ],
      format: {
        "firstRowBold": true
      }
    },
    "Settings": {
      data: [
        [ "Settings", "Values", "Remarks" ],
        [ "Cc", "", "comma-separated list of email addresses" ],
        [ "Bcc", "", "comma-separated list of email addresses" ],
        [ "Folder ID", "1TLhS8KsSIBbmR9rTYQ-dCeB-hFTQm9da", "Folder with attachments and image files" ],
        [ "Choose folder", false, "" ],
        [ "Send as", "", "The name to show as sender" ],
        [ "Reply to", "", "Email address to receive user reply" ],
        [ "No reply", false, "Tick to send from a no-reply address (Google Workspace only)" ]
      ],
      format: {
        "border": true,
        "firstRowBold": true,
        "firstColumnBold": true
      }
    },
    "Usage": {
      data: [
        [ "Mail Merge for Batch Email (v10.0)" ],
        [ "Maintained by: Charlotte Lau" ],
        [ "GitHub: https://github.com/charlotte-lau-hk/MailMergeForBatchEmail" ],
        [ "Guide: https://www.syclau.hk/mail-merge-for-batch-email" ],
        [ "To use: Make a copy of this file" ],
        [ "** Reference **" ],
        [ "Markdown Cheatsheet: https://github.com/adam-p/markdown-here/wiki/Markdown-Cheatsheet" ],
        [ "Online Markdown Editor: https://jbt.github.io/markdown-editor/" ],
        [ "QR Code Generator: qrcode-generator by Kazuhiko Arase (https://github.com/kazuhikoarase/qrcode-generator)" ]
      ],
      format: {
        "firstRowBold": true
      }
    }
  }

  // To setup datasheet with sample content (3 rows)
  const setupSheet = (sheet, sheetName, data, format) => {
    Logger.log("Setting up: " + sheetName);
    let range = sheet.getRange(1, 1, data.length, data[0].length);
    range.setValues(data);
    if (format["border"]) {
      range.setBorder(true, true, true, true, true, true);
    }
    if (format["firstRowBold"]) {
      sheet.getRange(1, 1, 1, data[0].length).setFontWeight('bold');
    }
    if (format["firstColumnBold"]) {
      sheet.getRange(1, 1, data.length, 1).setFontWeight('bold');
    }
    if (sheetName == "Dashboard") {
      Logger.log("setHorizontalAlignment");
      sheet.getRange(1, 2, data.length, 1).setHorizontalAlignment("center");
    } else if (sheetName == "Datasheet") {
      sheet.getRange("A:F").setBackground("#fffdd0");
    } else if (sheetName == "Settings") {
      settingCell_(sheet, FOLDER_PICK_LABEL_).insertCheckboxes(); // ticking it opens the folder picker
      settingCell_(sheet, "No reply").insertCheckboxes();
    } else if (sheetName == "Template1") {
      sheet.getRange("B3").insertCheckboxes(); // ticking it opens the template editor
    }
    range.setVerticalAlignment('top');
    sheet.autoResizeRows(1, data.length);
    for (let i = 1; i <= data[0].length; i++) {
      sheet.autoResizeColumn(i);
      sheet.setColumnWidth(i, sheet.getColumnWidth(i) * 1.1);
    }
  }

  Object.keys(defaults).forEach((sheetName) => {
    let sheet = ss.getSheetByName(sheetName);
    if (sheet) {
      // If exist, ask if to replace content
      let response = ui.alert("⚠️ Replace " + sheetName + "?",
                              "The " + sheetName + " sheet exists. Replace it with default content?\n" +
                              "Note: All current data will be lost.",
                              ui.ButtonSet.YES_NO);
      if (response == ui.Button.NO) {
        return;
      }
    } else {
      // Create if not exist
      Logger.log("Create sheet: " + sheetName)
      sheet = ss.insertSheet(sheetName, 0);
    }
    sheet.clear();
    setupSheet(sheet, sheetName, defaults[sheetName].data, defaults[sheetName].format);
  });

  // final setup
  let emailQuotaRemaining = MailApp.getRemainingDailyQuota();
  updateDashboard_(ss, {"quota": emailQuotaRemaining});
  protectSheets_(ss, ["Dashboard", "Usage"]);
  SpreadsheetApp.flush();
}

// [2025-04-04] New timeout handleing mechanism
// [2025-04-09] Update to use BigInt

// Set re-run trigger
function setRerunTrigger_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  // Clear existing triggers to avoid overlap
  clearTriggers_();
  // Create one-time trigger for re-run
  let triggerId = ScriptApp.newTrigger("sendEmails_")
                      .timeBased()
                      .after(30000)
                      .create()
                      .getUniqueId()
                      .toString();
  updateDashboard_(ss, {"status": "Trigger set for re-run (wait 30s)", "trigger": triggerId});
  PropertiesService.getDocumentProperties().setProperty("triggerId", triggerId);
  Logger.log("Trigger set: "+ triggerId);
}

// Clear triggers
function clearTriggers_() {
  // [2026-11-30] Only this script's re-run triggers; other triggers the user added are kept
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() == "sendEmails_")
    .forEach(t => {
      Logger.log("Deleting trigger: " + t.getUniqueId());
      ScriptApp.deleteTrigger(t);
    });
  PropertiesService.getDocumentProperties().deleteProperty("triggerId");
}

// make QR blob
function makeQrBlob_(text, key, cellPx = 13) {
  const qr = qrcode(0, 'M');
  qr.addData(text);
  qr.make();
  const url = qr.createDataURL(cellPx, cellPx * 2); // margin is in pixels
  return Utilities.newBlob(Utilities.base64Decode(url.split(',')[1]), 'image/gif', key + '.gif');
}
