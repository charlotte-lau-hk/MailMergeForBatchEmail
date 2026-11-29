/**
 * Template editor (v10.0.0, 2026-11-29)
 * Rich-text editing of a template's subject (B1) and body (B2).
 * The body is still saved as Markdown, so templates stay compatible with
 * sending, preview and editing by hand.
 */

const TE_SYSTEM_SHEETS_ = ["Dashboard", "Usage", "Settings", "Datasheet"];
const TE_CONTROL_COLUMNS_ = ["toSend", "done", "template", "attachmentList", "subfolder"];

function showTemplateEditor_() {
  const html = HtmlService.createHtmlOutputFromFile("TemplateEditor")
    .setWidth(1100)
    .setHeight(720);
  SpreadsheetApp.getUi().showModalDialog(html, "✏️ Edit Template");
}

// Template sheets and merge fields for the editor
function TE_getSetup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const templates = ss.getSheets().map(sh => sh.getName())
    .filter(name => TE_SYSTEM_SHEETS_.indexOf(name) == -1);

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

function TE_load(name) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  if (!sheet || TE_SYSTEM_SHEETS_.indexOf(name) != -1) throw new Error("Template \"" + name + "\" not found");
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
  if (!sheet || TE_SYSTEM_SHEETS_.indexOf(name) != -1) throw new Error("Template \"" + name + "\" not found");
  sheet.getRange("A1:B2").setValues([["Subject", String(subject)], ["Body (Markdown)", String(body)]]);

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
