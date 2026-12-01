/**
 * Pre-send check (v9.4.0, 2026-11-29)
 * Finds problems in the rows to send before any email is sent.
 *  - errors:   the row will be skipped when sending
 *  - warnings: the row will still be sent, but probably not as intended
 */

const CHECK_MAX_LISTED_ = 15;          // problems shown in the dialog
const CHECK_TIME_LIMIT_MS_ = 180000;   // stop checking after 3 minutes
const CHECK_MAX_RECIPIENTS_ = 50;      // Gmail limit per message (To + Cc + Bcc)

function preSendCheck_(ss, settings) {
  const started = Date.now();
  const result = { errors: [], warnings: [], rows: 0, incomplete: false };
  const addError = (where, text) => result.errors.push(where + ": " + text);
  const addWarning = (where, text) => result.warnings.push(where + ": " + text);

  const dataSheet = ss.getSheetByName("Datasheet");
  if (dataSheet.getMaxRows() < 2) return result; // header only: nothing to check
  const dataRange = dataSheet.getRange(2, 1, dataSheet.getMaxRows() - 1, dataSheet.getMaxColumns());
  const headers = dataSheet.getRange(1, 1, 1, dataSheet.getMaxColumns()).getValues()[0];
  const columnKeys = {};
  const keyHeader = {};
  normalizeHeaders_(headers).forEach((k, i) => {
    if (k.indexOf("_blank") == 0) return;
    if (keyHeader[k] !== undefined) {
      addWarning("Datasheet", "columns \"" + keyHeader[k] + "\" and \"" + headers[i]
                 + "\" have the same field name; the column on the right is used");
    } else {
      keyHeader[k] = String(headers[i]);
    }
    columnKeys[k] = true;
  });
  const objects = getRowsData_(dataSheet, dataRange, 1, true);

  // Recipients per message
  const countAddresses = (list) => (list ? String(list).split(",").filter(s => s.trim() != "").length : 0);
  const recipientsPerEmail = 1 + countAddresses(settings.ccList) + countAddresses(settings.bccList);
  if (recipientsPerEmail > CHECK_MAX_RECIPIENTS_) {
    addError("Settings", "To + Cc + Bcc is " + recipientsPerEmail + " recipients; Gmail allows at most "
             + CHECK_MAX_RECIPIENTS_ + " per message");
  }

  // Folder (and subfolders) are read once; file names are counted to find duplicates
  let folder = null;
  if (settings.folderId) {
    try {
      folder = DriveApp.getFolderById(settings.folderId);
    } catch (e) {
      addError("Settings", "attachment folder cannot be opened");
    }
  }
  const fileCounts = {};   // folderId -> { fileName: count }
  const countFiles = (f) => {
    const id = f.getId();
    if (!fileCounts[id]) {
      const counts = {};
      const it = f.getFiles();
      while (it.hasNext()) {
        const name = it.next().getName();
        counts[name] = (counts[name] || 0) + 1;
      }
      fileCounts[id] = counts;
    }
    return fileCounts[id];
  };
  const subfolderCache = {};
  const getSubfolder = (name) => {
    if (!(name in subfolderCache)) {
      const it = folder.getFoldersByName(name);
      subfolderCache[name] = it.hasNext() ? it.next() : null;
    }
    return subfolderCache[name];
  };

  // Templates are checked once each
  const templateChecked = {};
  const templateImageKeys = {};   // template name -> { imageKey: true } used in the body
  const checkTemplate = (name) => {
    if (name in templateChecked) return templateChecked[name];
    const sheet = ss.getSheetByName(name);
    if (!sheet) {
      templateChecked[name] = false;
      return false;
    }
    const subject = sheet.getRange("B1").getValue();
    const body = sheet.getRange("B2").getValue();
    let ok = true;
    if (typeof body != "string") {
      addError("Template " + name, "body (B2) is not text");
      ok = false;
    }
    if (typeof subject != "string") {
      addError("Template " + name, "subject (B1) is not text");
      ok = false;
    }
    const unknown = [];
    [subject, body].forEach(text => {
      // {{Field}} and ${"Field"} (v10)
      findPlaceholders_(text).forEach(p => {
        if (!columnKeys[p.key] && unknown.indexOf(p.token) == -1) unknown.push(p.token);
      });
    });
    templateImageKeys[name] = {};
    findPlaceholders_(String(body)).forEach(p => { if (isImageField_(p.key)) templateImageKeys[name][p.key] = true; });
    if (unknown.length > 0) {
      addWarning("Template " + name, (unknown.length == 1 ? "placeholder " : "placeholders ") + unknown.join(", ")
                 + (unknown.length == 1 ? " matches" : " match") + " no Datasheet column and will be left empty");
    }
    templateChecked[name] = ok;
    return ok;
  };

  // Image links are fetched once each, with the same rules as sending (must be an image)
  const linkCtx = { cache: newBuildCache_() };

  for (let i = 0; i < objects.length; i++) {
    const row = objects[i];
    if (!isMarkedToSend_(row.toSend)) continue;
    if ((typeof row.done == "string") && (row.done == "Done")) continue;

    // Stop early to leave time for sending in the same execution
    if (Date.now() - started > CHECK_TIME_LIMIT_MS_ || timeLeftMs_() < 120000) {
      result.incomplete = true;
      break;
    }
    result.rows++;
    const where = "Row " + (dataRange.getRow() + row.__rowIndex);

    if (!isValidEmail_(row.emailAddressToSend)) {
      addError(where, "invalid email address \"" + (row.emailAddressToSend || "") + "\"");
    }

    if (!row.template || !ss.getSheetByName(row.template)) {
      addError(where, "template \"" + (row.template || "") + "\" not found");
    } else {
      checkTemplate(row.template); // template problems are listed once, not for every row
    }

    // Folder for this row
    let rowFolder = folder;
    let subfolderMissing = false;
    if (row.subfolder !== undefined && row.subfolder !== "") {
      const sub = folder ? getSubfolder(String(row.subfolder)) : null;
      if (sub) {
        rowFolder = sub;
      } else {
        addError(where, "subfolder \"" + row.subfolder + "\"" + (folder ? " not found" : " needs a Folder ID in Settings"));
        rowFolder = null;
        subfolderMissing = true;
      }
    }

    // Image fields used by this row's template (the same ones sending will use)
    const usedImages = templateImageKeys[row.template] || {};

    // Attachments and image files
    const fileNames = [];
    if (row.attachmentList !== undefined && row.attachmentList !== "") {
      String(row.attachmentList).split(",").map(s => s.trim()).filter(s => s != "")
        .forEach(n => fileNames.push({ name: n, label: "attachment" }));
    }
    for (const [key, value] of Object.entries(row)) {
      if (usedImages[key] && key.toLowerCase().substring(0, 7) == "imgfile" && value !== "") {
        fileNames.push({ name: String(value), label: key });
      }
    }
    if (fileNames.length > 0 && !subfolderMissing) {
      if (!rowFolder) {
        addError(where, fileNames[0].label + " \"" + fileNames[0].name + "\" needs a Folder ID in Settings");
      } else {
        const counts = countFiles(rowFolder);
        fileNames.forEach(f => {
          const n = counts[f.name] || 0;
          if (n == 0) addError(where, f.label + " \"" + f.name + "\" not found");
          else if (n > 1) addWarning(where, n + " files named \"" + f.name + "\"; one of them will be used");
        });
      }
    }

    // Image links (fetched once each; must return an image)
    for (const [key, value] of Object.entries(row)) {
      if (usedImages[key] && key.toLowerCase().substring(0, 7) == "imglink" && value !== "") {
        const img = cachedLinkImage_(linkCtx, String(value));
        if (img.error) addError(where, key + " " + img.error);
      }
    }
  }
  return result;
}

// Text for the alert shown when problems are found
function preSendCheckMessage_(result) {
  const lines = [];
  const list = (title, items) => {
    if (items.length == 0) return;
    lines.push(title + " (" + items.length + "):");
    items.slice(0, CHECK_MAX_LISTED_).forEach(s => lines.push("• " + s));
    if (items.length > CHECK_MAX_LISTED_) lines.push("• … and " + (items.length - CHECK_MAX_LISTED_) + " more");
    lines.push("");
  };
  list("Errors — these rows will be skipped", result.errors);
  list("Warnings — these rows will still be sent", result.warnings);
  if (result.incomplete) {
    lines.push("Only the first " + result.rows + " rows were checked (time limit).");
    lines.push("");
  }
  lines.push("Send anyway?");
  return lines.join("\n");
}
