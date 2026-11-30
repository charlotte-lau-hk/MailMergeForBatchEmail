// [2025-03-26] New feature for v9
// Preview merged emails
function previewMergedEmails_() {
  let ui = SpreadsheetApp.getUi();
  if (!validateSettings_()) {
    ui.alert("⚠️ Settings Invalid",
             "Recheck the Settings please",
             ui.ButtonSet.OK);
    return;
  }

  let html = HtmlService.createTemplateFromFile("PreviewMerged")
      .evaluate()
      .setWidth(960)
      .setSandboxMode(HtmlService.SandboxMode.IFRAME)
      .setHeight(640);
  ui.showModalDialog(html, "🔍 Preview Merged Emails");
}

function setupPreview() {
  const documentProperties = PropertiesService.getDocumentProperties();
  let settings = documentProperties.getProperties(); // at this stage, property must exist
  let { ccList, bccList, folderId } = settings;

  let ss = SpreadsheetApp.getActiveSpreadsheet();

  let folderName = "N/A";
  let folder = null;
  if (folderId != "") {
    try {
      folder = DriveApp.getFolderById(folderId);
      folderName = folder.getName();
    } catch(e) {
      folderId = "⚠️"+folderId+" (Error: "+e.message+")";
    }
  }
  let dataSheet = ss.getSheetByName("Datasheet");
  let numRows = dataSheet.getMaxRows() - 1;
  let rangeData = dataSheet.getRange(2, 1, numRows, 2).getValues();
  let setupInfo = {
    "ccList": ccList,
    "bccList": bccList,
    "folderInfo": { "id": folderId, "name": folderName },
    "list": []
  }
  // check rows to send and not yet send
  setupInfo["list"] = listRowsToSend_();

  // [2026-11-28] Send the first record with the setup data, saving one round trip
  if (setupInfo["list"].length > 0) {
    try {
      setupInfo["first"] = previewRow(setupInfo["list"][0]);
    } catch (e) {
      Logger.log("Preview of first record failed: " + e.message); // the dialog will request it again
    }
  }
  /*
  for (let i=0; i<numRows; i++) {
    let toSend = rangeData[i][0];
    let done = rangeData[i][1];
    // only those marked to send but not yet sent
    let yesTxt = new Array("y", "yes");
    if ((typeof toSend == "undefined") || 
        ((typeof toSend == "string") && (yesTxt.indexOf(toSend.toLowerCase()) == -1)) ||
        ((typeof toSend == "boolean" && (!toSend)))
       ){
      continue;
    }
    if ((typeof done == "string") && (done == "Done")) {
      continue;
    }
    setupInfo["list"].push(i+1);
  };
  */

  return setupInfo;
}

function previewRow(rowNum) {
  const documentProperties = PropertiesService.getDocumentProperties();
  let settings = documentProperties.getProperties(); // at this stage, property must exist
  let { folderId } = settings;

  let ss = SpreadsheetApp.getActiveSpreadsheet();
  let dataSheet = ss.getSheetByName("Datasheet");
  let dataRange = dataSheet.getRange(rowNum+1, 1, 1, dataSheet.getMaxColumns());

  // Create one JavaScript object per row of data.
  let objects = getRowsData_(dataSheet, dataRange, 1, true); // headers in row 1; displayed values
  let rowData = objects[0];

  let folder = null;
  if (folderId) {
    try {
      folder = DriveApp.getFolderById(folderId);
    } catch(e) {
      Logger.log("Cannot get folder: " + folderId);
    }
  }

  // [2026-11-30] v10: same builder and Markdown converter as sending; HTML is made here
  let built = buildEmail_(rowData, { ss: ss, folder: folder, converter: makeConverter_() });
  let row = {
    "row": rowNum,
    "to": rowData.emailAddressToSend,
    "template": rowData.template,
    "subfolderInfo": { "id": null, "name": "N/A" },
    "attachments": built.attachmentInfo.map(a => ({
      "id": a.id,
      "name": a.problem ? a.name + " (⚠️ " + (a.problem == "not found" ? "File not found" : "Folder not set") + ")" : a.name
    })),
    "subject": built.subject,
    "body": embedInlineImages_(built.htmlBody, built.inlineImages),
    "problem": built.error
  };
  // [2026-11-30] Same check as sending: an invalid address is skipped
  if (!isValidEmail_(rowData.emailAddressToSend)) {
    row["problem"] = "invalid email address \"" + (rowData.emailAddressToSend || "") + "\"";
  }
  if (built.subfolderName) {
    row["subfolderInfo"] = { "id": built.rowFolder.getId(), "name": built.subfolderName };
  }
  if (built.error == "template not found") {
    row["template"] = "⚠️ Not found: " + rowData.template;
    row["subject"] = "N/A";
    row["body"] = "N/A";
  }
  return row;
}

