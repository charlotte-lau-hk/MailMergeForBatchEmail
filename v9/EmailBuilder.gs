/**
 * Shared email builder (v10.0.0)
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

// Markdown to HTML.
//  - simpleLineBreaks: a single line break in the template is a line break in the email
//    (the template editor saves line breaks this way)
//  - strikethrough: ~~text~~ (the editor's Strike button)
function makeConverter_() {
  return new showdown.Converter({ tables: true, underline: true, simpleLineBreaks: true, strikethrough: true });
}

// [2026-11-30] Case-insensitive, so "Img Link 1" (key imgLink1) also counts
function isImageField_(key) {
  const k = String(key).toLowerCase();
  return k.substring(0, 7) == "imglink" || k.substring(0, 7) == "imgfile" || k.substring(0, 6) == "qrdata";
}

// [2026-11-30] Values go into Markdown, so characters that Markdown or HTML would
// interpret are written as entities and appear exactly as in the sheet.
function escapeForBody_(value) {
  return String(value).replace(/[&<>"'*_~`\[\]\\#|]/g, c => "&#" + c.charCodeAt(0) + ";");
}

// Fill all placeholders in one pass, so text inside inserted values is never replaced again.
// forBody: values are escaped and image fields become <img src='cid:field'>.
function fillTemplate_(template, data, forBody) {
  return String(template).replace(PLACEHOLDER_RE_, (match, a, b) => {
    const key = normalizeHeader_(a !== undefined ? a : b);
    let value = data[key];
    value = (value === undefined) ? "" : value; // zero stays "0"
    if (!forBody) return String(value);
    if (isImageField_(key)) return value !== "" ? "<img src='cid:" + key + "'>" : "";
    return escapeForBody_(value);
  });
}

// Caches for one execution: templates, subfolders, files and images are looked up once
function newBuildCache_() {
  return { templates: {}, subfolders: {}, files: {}, links: {}, qr: {} };
}

function cachedTemplate_(ctx, name) {
  const cache = ctx.cache ? ctx.cache.templates : {};
  if (!(name in cache)) {
    const sheet = name ? ctx.ss.getSheetByName(name) : null;
    cache[name] = sheet ? { subject: sheet.getRange("B1").getValue(), body: sheet.getRange("B2").getValue() } : null;
  }
  return cache[name];
}

function cachedSubfolder_(ctx, name) {
  const cache = ctx.cache ? ctx.cache.subfolders : {};
  if (!(name in cache)) {
    const it = ctx.folder.getFoldersByName(name);
    cache[name] = it.hasNext() ? it.next() : null;
  }
  return cache[name];
}

function cachedFile_(ctx, folder, name) {
  const cache = ctx.cache ? ctx.cache.files : {};
  const id = folder.getId() + "/" + name;
  if (!(id in cache)) {
    const it = folder.getFilesByName(name);
    cache[id] = it.hasNext() ? it.next() : null; // assume only one file with the same name
  }
  return cache[id];
}

// Image from a link: { blob } or { error } when it cannot be used as an image
function cachedLinkImage_(ctx, url) {
  const cache = ctx.cache ? ctx.cache.links : {};
  if (!(url in cache)) {
    try {
      const response = UrlFetchApp.fetch(url, { muteHttpExceptions: true, followRedirects: true });
      const headers = response.getHeaders();
      const type = String(headers["Content-Type"] || headers["content-type"] || "");
      if (response.getResponseCode() != 200) {
        cache[url] = { error: "cannot be fetched (HTTP " + response.getResponseCode() + ")" };
      } else if (type.indexOf("image/") != 0) {
        cache[url] = { error: "is not an image (" + (type.split(";")[0] || "unknown type") + ")" };
      } else {
        cache[url] = { blob: response.getBlob() };
      }
    } catch (e) {
      cache[url] = { error: "cannot be fetched" };
    }
  }
  return cache[url];
}

/**
 * Build the email for one row.
 * ctx: { ss, folder (main attachment folder or null), converter (Showdown converter), cache (newBuildCache_()) }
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
  const template = cachedTemplate_(ctx, templateName);
  if (!template) {
    out.error = "template not found";
    return out;
  }
  if (typeof template.subject != "string") setError("template subject is not text");
  if (typeof template.body != "string") setError("template body is not text");

  // Folder for this row. [2026-11-30] A subfolder that is named but not found is an error,
  // so a file with the same name in the main folder is never attached by mistake.
  if (rowData.subfolder !== undefined && rowData.subfolder !== "") {
    const name = String(rowData.subfolder);
    out.rowFolder = null;
    if (!ctx.folder) {
      setError("subfolder \"" + name + "\" needs a Folder ID");
    } else {
      const sub = cachedSubfolder_(ctx, name);
      if (sub) {
        out.rowFolder = sub;
        out.subfolderName = name;
      } else {
        setError("subfolder \"" + name + "\" not found");
      }
    }
  }

  // Attachments
  const fileList = (rowData.attachmentList !== undefined && rowData.attachmentList !== "")
    ? String(rowData.attachmentList).split(",").map(s => s.trim()).filter(s => s != "")
    : [];
  const missing = [];
  fileList.forEach(name => {
    const file = out.rowFolder ? cachedFile_(ctx, out.rowFolder, name) : null;
    if (file) {
      out.attachments.push(file);
      out.attachmentInfo.push({ id: file.getId(), name: name });
    } else {
      missing.push(name);
      out.attachmentInfo.push({ id: null, name: name, problem: out.rowFolder ? "not found" : "no folder" });
    }
  });
  if (missing.length > 0) {
    setError("attachment error: " + missing.join(", ") + (out.rowFolder ? " not found" : " (no folder)"));
  }

  // Inline images: [2026-11-30] only the image fields the body actually uses
  const bodyText = (typeof template.body == "string") ? template.body : "";
  const usedKeys = {};
  findPlaceholders_(bodyText).forEach(p => { if (isImageField_(p.key)) usedKeys[p.key] = true; });
  for (const key of Object.keys(usedKeys)) {
    const value = rowData[key];
    if (value === undefined || value === "") continue;
    const k = key.toLowerCase();
    if (k.substring(0, 7) == "imglink") {
      const img = cachedLinkImage_(ctx, String(value));
      if (img.blob) out.inlineImages[key] = img.blob.copyBlob().setName(key);
      else setError("image error: " + key + " " + img.error);
    } else if (k.substring(0, 7) == "imgfile") {
      const file = out.rowFolder ? cachedFile_(ctx, out.rowFolder, String(value)) : null;
      if (file) out.inlineImages[key] = file.getBlob().setName(key);
      else setError("image error: " + key + (out.rowFolder ? " file not found" : " needs a folder"));
    } else { // qrdata
      try {
        const cache = ctx.cache ? ctx.cache.qr : {};
        const text = String(value);
        if (!(text in cache)) cache[text] = makeQrBlob_(text, key);
        out.inlineImages[key] = cache[text].copyBlob().setName(key);
      } catch (e) {
        setError("image error: " + key + " QR code cannot be generated");
      }
    }
  }

  // Subject and body
  if (typeof template.subject == "string") out.subject = fillTemplate_(template.subject, rowData, false);
  if (typeof template.body == "string") out.markdown = fillTemplate_(template.body, rowData, true);
  if (ctx.converter) {
    out.htmlBody = styleTables_(ctx.converter.makeHtml(emptyLinesToParagraphs_(out.markdown)));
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

// [2026-12-01] Tables get inline borders: email clients show a bare <table> without lines,
// and only inline styles are kept reliably by Gmail and Outlook.
const TABLE_STYLES_ = {
  table: "border-collapse: collapse; margin: 6px 0;",
  th: "border: 1px solid #b0bec5; padding: 4px 10px; background: #eceff1;",
  td: "border: 1px solid #b0bec5; padding: 4px 10px;"
};
function styleTables_(html) {
  return html.replace(/<(table|th|td)\b([^>]*)>/g, (tag, name, attrs) => {
    const style = TABLE_STYLES_[name];
    // Keep Showdown's own style (column alignment) after ours, so alignment still applies
    if (/\sstyle="/.test(attrs)) return "<" + name + attrs.replace(/\sstyle="/, ' style="' + style + " ") + ">";
    return "<" + name + attrs + ' style="' + style + '">';
  });
}

// [2026-12-01] The template editor saves an empty line as a line containing only <br>.
// With simpleLineBreaks that line would give two breaks, so it becomes one empty paragraph,
// matching what the editor shows.
function emptyLinesToParagraphs_(markdown) {
  return String(markdown).replace(/^[ \t]*<br\s*\/?>[ \t]*$/gim, "\n&nbsp;\n");
}
