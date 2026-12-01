function FP_showFolderPicker(handler) {
  var html = HtmlService.createTemplateFromFile('FolderPicker')
      .evaluate()
      .setWidth(480)
      .setSandboxMode(HtmlService.SandboxMode.IFRAME)
      .setHeight(480);
  SpreadsheetApp.getUi()
      .showModalDialog(html, "📁 Folder Picker");
  // saving the handler function name in user properties
  PropertiesService.getUserProperties().setProperty("FP_handler", handler.name);
}

// get list of subfolders and list of files
function FP_getFolderContents(folderId) {
  try {
    var location = DriveApp.getFolderById(folderId);
    var folders = location.getFolders();
    var files = location.getFiles();
    var folderList = [];
    var fileList = [];
    while (folders.hasNext()) {
      var folder = folders.next();
      folderList.push([folder.getId(), folder.getName()]);
    }
    while (files.hasNext()) {
      var file = files.next();
      // [2026-12-01] A shortcut to a folder is listed with the folders and opens its target
      if (file.getMimeType() == MimeType.SHORTCUT) {
        if (file.getTargetMimeType() == MimeType.FOLDER) {
          folderList.push([file.getTargetId(), file.getName(), true]);
        } else {
          fileList.push(file.getName() + " (shortcut)");
        }
        continue;
      }
      fileList.push(file.getName() + " (" + (file.getSize() / 1024).toFixed(1) + " KB)");
    }
    folderList.sort((a, b) => a[1].localeCompare(b[1]));
    fileList.sort();
    return { folders: folderList, files: fileList };
  } catch (e) {
    // [2026-11-30] Report the problem instead of showing an empty folder
    Logger.log("Fetch error: " + e.message);
    throw new Error("This folder cannot be opened: " + e.message);
  }
}

// [2026-11-28] Functions the folder picker may call (replaces eval)
const FP_HANDLERS_ = {
  "setAttachmentFolderId_": (folderId) => setAttachmentFolderId_(folderId)
};

// return here
function FP_returnFolderId(folderId) {
  var handlerName = PropertiesService.getUserProperties().getProperty("FP_handler");
  var handlerFunc = FP_HANDLERS_[handlerName];
  if (!handlerFunc) {
    Logger.log("Invalid handler: " + handlerName);
    throw new Error("The folder could not be saved. Close this window and open the folder picker again from the menu.");
  }
  handlerFunc(folderId);
  PropertiesService.getUserProperties().deleteProperty("FP_handler"); // clear after use
}
