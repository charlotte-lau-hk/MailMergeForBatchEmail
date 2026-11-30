/**
 * Pre-send check (v9.4.0, 2026-11-29)
 * Finds problems in the rows to send before any email is sent.
 *  - errors:   the row will be skipped when sending
 *  - warnings: the row will still be sent, but probably not as intended
 */

const CHECK_MAX_LISTED_ = 15;          // problems shown in the dialog
const CHECK_TIME_LIMIT_MS_ = 240000;   // stop checking after 4 minutes
const CHECK_MAX_RECIPIENTS_ = 50;      // Gmail limit per message (To + Cc + Bcc)

function preSendCheck_(ss, settings) {
  const started = Date.now();
  const result = { errors: [], warnings: [], rows: 0, incomplete: false };
  const addError = (where, text) => result.errors.push(where + ": " + text);
  const addWarning = (where, text) => result.warnings.push(where + ": " + text);

  const dataSheet = ss.getSheetByName("Datasheet");
  const dataRange = dataSheet.getRange(2, 1, dataSheet.getMaxRows() - 1, dataSheet.getMaxColumns());
  const headers = dataSheet.getRange(1, 1, 1, dataSheet.getMaxColumns()).getValues()[0];
  const columnKeys = {};
  normalizeHeaders_(headers).forEach(k => columnKeys[k] = true);
  const objects = getRowsData_(dataSheet, dataRange);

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
      const vars = String(text).match(/\$\{\"[^\"]+\"\}/g) || [];
      vars.forEach(v => {
        if (!columnKeys[normalizeHeader_(v)] && unknown.indexOf(v) == -1) unknown.push(v);
      });
    });
    if (unknown.length > 0) {
      addWarning("Template " + name, (unknown.length == 1 ? "placeholder " : "placeholders ") + unknown.join(", ")
                 + (unknown.length == 1 ? " matches" : " match") + " no Datasheet column and will be left empty");
    }
    templateChecked[name] = ok;
    return ok;
  };

  // Image links are fetched once each
  const linkChecked = {};
  const checkLink = (url) => {
    if (!(url in linkChecked)) {
      try {
        const response = UrlFetchApp.fetch(url, { muteHttpExceptions: true, followRedirects: true });
        linkChecked[url] = (response.getResponseCode() == 200);
      } catch (e) {
        linkChecked[url] = false;
      }
    }
    return linkChecked[url];
  };

  for (let i = 0; i < objects.length; i++) {
    const row = objects[i];
    if (!isMarkedToSend_(row.toSend)) continue;
    if ((typeof row.done == "string") && (row.done == "Done")) continue;

    if (Date.now() - started > CHECK_TIME_LIMIT_MS_) {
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
    if (folder && row.subfolder !== undefined && row.subfolder !== "") {
      const sub = getSubfolder(String(row.subfolder));
      if (sub) {
        rowFolder = sub;
      } else {
        addWarning(where, "subfolder \"" + row.subfolder + "\" not found; the main folder will be used");
      }
    }

    // Attachments and image files
    const fileNames = [];
    if (row.attachmentList !== undefined && row.attachmentList !== "") {
      String(row.attachmentList).split(",").map(s => s.trim()).filter(s => s != "")
        .forEach(n => fileNames.push({ name: n, label: "attachment" }));
    }
    for (const [key, value] of Object.entries(row)) {
      if (key.substring(0, 7) == "imgfile" && value !== "") fileNames.push({ name: String(value), label: key });
    }
    if (fileNames.length > 0) {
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

    // Image links
    for (const [key, value] of Object.entries(row)) {
      if (key.substring(0, 7) == "imglink" && value !== "" && !checkLink(String(value))) {
        addError(where, key + " cannot be fetched");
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
