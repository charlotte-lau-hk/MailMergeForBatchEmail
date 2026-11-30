/**
 * Shared email builder (v10.0.0, 2026-11-29)
 * Sending and preview both build an email with buildEmail_(), so a row is
 * always treated the same way. The pre-send check uses the same placeholder rules.
 */

// Placeholders: {{Field}} (v10 and later) and ${"Field"} (older templates)
const PLACEHOLDER_RE_ = /\{\{\s*([^{}]+?)\s*\}\}|\$\{"([^"]+)"\}/g;

// All placeholders in a text: [{ token: "{{User Name}}", key: "userName" }, ...]
function findPlaceholders_(text) {
  const found = [];
  String(text).replace(PLACEHOLDER_RE_, (match, a, b) => {
    found.push({ token: match, key: normalizeHeader_(a !== undefined ? a : b) });
    return match;
  });
  return found;
}

// Markdown to HTML. simpleLineBreaks: a single line break in the template is a line break
// in the email (the template editor saves line breaks this way).
function makeConverter_() {
  return new showdown.Converter({ tables: true, underline: true, simpleLineBreaks: true });
}

function isImageField_(key) {
  return key.substring(0, 7) == "imglink" || key.substring(0, 7) == "imgfile" || key.substring(0, 6) == "qrdata";
}

// Fill all placeholders in one pass, so text inside inserted values is never replaced again.
// imageTags: image fields become <img src='cid:field'> (used in the body only).
function fillTemplate_(template, data, imageTags) {
  return String(template).replace(PLACEHOLDER_RE_, (match, a, b) => {
    const key = normalizeHeader_(a !== undefined ? a : b);
    let value = data[key];
    value = (value === undefined) ? "" : value; // zero stays "0"
    if (imageTags && isImageField_(key) && value !== "") {
      return "<img src='cid:" + key + "'>";
    }
    return String(value);
  });
}

/**
 * Build the email for one row.
 * ctx: { ss, folder (main attachment folder or null), converter (Showdown converter) }
 * Returns { error, subject, markdown, htmlBody, plainBody, attachments, attachmentInfo,
 *           inlineImages, rowFolder, subfolderName }.
 * error is null when the email can be sent; otherwise a short reason. The email is still
 * built as far as possible, so the preview can show it.
 */
function buildEmail_(rowData, ctx) {
  const out = {
    error: null, subject: "", markdown: "", htmlBody: "", plainBody: "",
    attachments: [], attachmentInfo: [], inlineImages: {},
    rowFolder: ctx.folder, subfolderName: null
  };
  const setError = (msg) => { if (!out.error) out.error = msg; };

  // Template
  const templateName = (rowData.template === undefined) ? "" : String(rowData.template);
  const templateSheet = templateName ? ctx.ss.getSheetByName(templateName) : null;
  if (!templateSheet) {
    out.error = "template not found";
    return out;
  }
  const subjTemplate = templateSheet.getRange("B1").getValue();
  const bodyTemplate = templateSheet.getRange("B2").getValue();
  if (typeof subjTemplate != "string") setError("template subject is not text");
  if (typeof bodyTemplate != "string") setError("template body is not text");

  // Folder for this row
  if (ctx.folder && rowData.subfolder !== undefined && rowData.subfolder !== "") {
    const subfolders = ctx.folder.getFoldersByName(String(rowData.subfolder));
    if (subfolders.hasNext()) {
      out.rowFolder = subfolders.next();
      out.subfolderName = String(rowData.subfolder);
    }
  }

  // Attachments
  const fileList = (rowData.attachmentList !== undefined && rowData.attachmentList !== "")
    ? String(rowData.attachmentList).split(",").map(s => s.trim()).filter(s => s != "")
    : [];
  const missing = [];
  fileList.forEach(name => {
    if (!out.rowFolder) {
      missing.push(name);
      out.attachmentInfo.push({ id: null, name: name, problem: "no Folder ID" });
      return;
    }
    const files = out.rowFolder.getFilesByName(name);
    if (files.hasNext()) {
      const file = files.next(); // assume only one file with the same name
      out.attachments.push(file);
      out.attachmentInfo.push({ id: file.getId(), name: name });
    } else {
      missing.push(name);
      out.attachmentInfo.push({ id: null, name: name, problem: "not found" });
    }
  });
  if (missing.length > 0) {
    setError("attachment error: " + missing.join(", ") + (out.rowFolder ? " not found" : " needs a Folder ID"));
  }

  // Inline images
  for (const [key, value] of Object.entries(rowData)) {
    if (value === "" || value === undefined || !isImageField_(key)) continue;
    if (key.substring(0, 7) == "imglink") {
      try {
        out.inlineImages[key] = UrlFetchApp.fetch(String(value)).getBlob().setName(key);
      } catch (e) {
        setError("image error: " + key + " cannot be fetched");
      }
    } else if (key.substring(0, 7) == "imgfile") {
      if (!out.rowFolder) {
        setError("image error: " + key + " needs a Folder ID");
        continue;
      }
      const files = out.rowFolder.getFilesByName(String(value));
      if (files.hasNext()) {
        out.inlineImages[key] = files.next().getBlob().setName(key);
      } else {
        setError("image error: " + key + " file not found");
      }
    } else { // qrdata
      try {
        out.inlineImages[key] = makeQrBlob_(String(value), key);
      } catch (e) {
        setError("image error: " + key + " QR code cannot be generated");
      }
    }
  }

  // Subject and body
  if (typeof subjTemplate == "string") out.subject = fillTemplate_(subjTemplate, rowData, false);
  if (typeof bodyTemplate == "string") out.markdown = fillTemplate_(bodyTemplate, rowData, true);
  if (ctx.converter) {
    out.htmlBody = ctx.converter.makeHtml(out.markdown);
    out.plainBody = htmlToPlainText_(out.htmlBody);
  }
  return out;
}

// For the preview: replace cid: images with embedded data
function embedInlineImages_(text, inlineImages) {
  return String(text).replace(/<img src='cid:([^']+)'>/g, (match, key) => {
    const blob = inlineImages[key];
    if (!blob) return match;
    return "<img src='data:" + blob.getContentType() + ";base64," + Utilities.base64Encode(blob.getBytes()) + "'>";
  });
}
