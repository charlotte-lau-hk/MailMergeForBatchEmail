/**
 * Template editor (v10.0.0, 2026-11-29)
 * Rich-text editing of a template's subject (B1) and body (B2).
 * The body is still saved as Markdown, so templates stay compatible with
 * sending, preview and editing by hand.
 */

const TE_SYSTEM_SHEETS_ = ["Dashboard", "Usage", "Settings", "Datasheet"];
const TE_CONTROL_COLUMNS_ = ["toSend", "done", "template", "attachmentList", "subfolder"];

function showTemplateEditor_() {
  ensureCheckboxTrigger_();
  const html = HtmlService.createHtmlOutputFromFile("TemplateEditor")
    .setWidth(1100)
    .setHeight(720);
  SpreadsheetApp.getUi().showModalDialog(html, "✏️ Edit Template");
}

// Template sheets and merge fields for the editor
function TE_getSetup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const templates = ss.getSheets().filter(isTemplateSheet_).map(sh => sh.getName());

  const fields = [];
  const dataSheet = ss.getSheetByName("Datasheet");
  if (dataSheet) {
    const headers = dataSheet.getRange(1, 1, 1, dataSheet.getMaxColumns()).getValues()[0];
    headers.forEach(h => {
      const label = String(h).trim();
      if (label == "") return;
      const key = normalizeHeader_(label);
      if (TE_CONTROL_COLUMNS_.indexOf(key) != -1) return;
      fields.push({ label: label, image: isImageField_(key) });
    });
  }

  // Start with the active sheet if it is a template
  const active = ss.getActiveSheet().getName();
  const current = templates.indexOf(active) != -1 ? active : (templates[0] || null);
  return { templates: templates, fields: fields, current: current };
}

// [2026-11-30] A template sheet has "Subject" in A1 (as made by Initialize Sheets);
// other sheets are never listed or overwritten.
function isTemplateSheet_(sheet) {
  if (!sheet || TE_SYSTEM_SHEETS_.indexOf(sheet.getName()) != -1) return false;
  return String(sheet.getRange("A1").getValue()).trim().toLowerCase() == "subject";
}

function TE_load(name) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  if (!isTemplateSheet_(sheet)) throw new Error("\"" + name + "\" is not a template sheet (A1 must be \"Subject\")");
  return {
    name: name,
    subject: String(sheet.getRange("B1").getValue()),
    body: String(sheet.getRange("B2").getValue())
  };
}

// Save subject and body; returns warnings about placeholders that match no column
function TE_save(name, subject, body) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(name);
  if (!isTemplateSheet_(sheet)) throw new Error("\"" + name + "\" is not a template sheet (A1 must be \"Subject\")");
  // [2026-11-30] Plain text, so Sheets never turns the text into a number, date or formula
  const range = sheet.getRange("B1:B2");
  range.setNumberFormat("@");
  range.setValues([[String(subject)], [String(body)]]);

  const keys = {};
  const dataSheet = ss.getSheetByName("Datasheet");
  if (dataSheet) {
    normalizeHeaders_(dataSheet.getRange(1, 1, 1, dataSheet.getMaxColumns()).getValues()[0])
      .forEach(k => keys[k] = true);
  }
  const unknown = [];
  findPlaceholders_(subject + "\n" + body).forEach(p => {
    if (!keys[p.key] && unknown.indexOf(p.token) == -1) unknown.push(p.token);
  });
  return { saved: true, unknown: unknown };
}

// Open the preview from the editor (replaces the editor dialog)
function TE_openPreview() {
  previewMergedEmails_();
}


// [2026-12-01] Checkboxes that open a dialog:
//   B3 of a template sheet       -> template editor
//   "Choose folder" in Settings  -> folder picker
// A simple onEdit trigger cannot open a dialog, so an installable trigger is added
// for the user the first time they use the menu (it needs their authorization).
const CHECKBOX_HANDLER_ = "onCheckboxEdit_";
const OLD_CHECKBOX_HANDLERS_ = ["onTemplateCheckbox_"]; // from earlier dev builds

function ensureCheckboxTrigger_() {
  try {
    const triggers = ScriptApp.getProjectTriggers();
    triggers.filter(t => OLD_CHECKBOX_HANDLERS_.indexOf(t.getHandlerFunction()) != -1)
      .forEach(t => ScriptApp.deleteTrigger(t));
    const exists = triggers.some(t =>
      t.getHandlerFunction() == CHECKBOX_HANDLER_ && t.getEventType() == ScriptApp.EventType.ON_EDIT);
    if (!exists) {
      ScriptApp.newTrigger(CHECKBOX_HANDLER_).forSpreadsheet(SpreadsheetApp.getActiveSpreadsheet()).onEdit().create();
    }
  } catch (err) {
    Logger.log("Checkbox trigger not set: " + err.message);
  }
}

// Which dialog a ticked checkbox opens, or null
function checkboxAction_(e) {
  if (!e || !e.range || String(e.value).toUpperCase() != "TRUE") return null;
  const sheet = e.range.getSheet();
  const a1 = e.range.getA1Notation();
  if (a1 == "B3" && isTemplateSheet_(sheet)) return "editor";
  if (sheet.getName() == "Settings") {
    const pick = settingCell_(sheet, FOLDER_PICK_LABEL_);
    if (pick && pick.getA1Notation() == a1) return "folder";
  }
  return null;
}

// Installable trigger: clear the checkbox at once (so it works like a button), then open the dialog
function onCheckboxEdit_(e) {
  const action = checkboxAction_(e);
  if (!action) return;
  e.range.setValue(false);
  if (action == "editor") {
    e.range.getSheet().activate();
    showTemplateEditor_();
  } else {
    launchFolderPicker_();
  }
}

// Simple trigger: if the box is still ticked a few seconds later, the installable trigger
// is not set up for this user yet, so explain how to turn it on.
function onEdit(e) {
  if (!checkboxAction_(e)) return;
  Utilities.sleep(5000);
  if (e.range.getValue() === true) {
    e.range.setValue(false);
    e.source.toast("Use any item in the Mail Merge menu once. After that, this checkbox opens its window.", "Checkbox not ready", 10);
  }
}
