# Mail Merge for Batch Email

A Google Apps Script to send batch emails with rich-text, inline images, QR codes, attachments, and dynamic previews, integrated with Google Sheets and Drive.  
**(Click [this direct link](https://syclau.hk/mailmerge) to make a copy of the pre-configured Google Sheets file with the scripts)**

[![Version](https://img.shields.io/badge/version-10.0.1-F1C40F)](https://syclau.hk/mailmerge)  
[![LinkedIn](https://img.shields.io/badge/LinkedIn-Charlotte%20Lau-0288D1?logo=linkedin)](https://www.linkedin.com/in/charlotte-lau-hk/)  
[![Website](https://img.shields.io/badge/Website-syclau.hk-D81B60)](https://www.syclau.hk)  
*Last Updated: 2026-12-01 (v10.0.1)*

## Overview

`MailMergeForBatchEmail` is a powerful tool for sending personalized batch emails using Google Sheets as a data source and Google Drive for attachments. It supports rich-text email bodies (via Markdown), inline images, QR codes, and attachments from a selected folder. The script includes a dynamic folder picker, email preview with navigation, and automatic rerun for large batches, making it ideal for educators, administrators, or anyone needing to send customized emails in bulk.

## Screenshots

| Template editor | Preview |
|---|---|
| ![Template editor with merge fields listed on the right](docs/images/template-editor.png) | ![Preview of a merged email with a table, a QR code and attachments](docs/images/preview.png) |

| Folder picker |
|---|
| ![Folder picker with folders and files](docs/images/folder-picker.png) |

## What’s New in v10.0.1

- **Dialogs Fit the Window**: The template editor and folder picker fill the dialog, so the message bar stays visible and there is no empty space under the lists.
- **Empty Lines Kept**: An empty line added in the editor (also after a table, and when switching to the Markdown tab) is kept and gives one empty line in the email.
- **Table Borders**: Tables in emails and in the preview have borders.
- **Folder Shortcuts in the Picker**: Shortcuts to folders are listed with the folders and can be opened.
- **Clearer Preview Position**: The preview shows the sheet row and the position in the list, for example "Row 3 · #2 of 2".
- **Button Icon**: The sheet buttons show a click icon; buttons in existing copies are updated when the file is opened.

## What’s New in v10.0

v10 is a new file with its own link. Copies made from v9 keep working; to use v10, make a new copy and move your data and templates into it.

- **Template Editor**: Edit a template's subject and body in a rich-text editor (Toast UI Editor). Merge fields are listed on the side; click one to insert it, and click a field in the template to remove it. Open it with the **Edit Template** button on each template sheet or from the menu. The template is still saved as Markdown in the sheet.
- **Simpler Placeholders**: Write fields as `{{Field}}`. Templates in the older `${"Field"}` style still work without changes; opening and saving one in the template editor converts it to `{{Field}}`.
- **Sheet Buttons**: **Edit Template** (cell B3 of each template sheet) and **Choose Folder** (next to Folder ID in Settings). Buttons that are moved or deleted are put back the next time the file is opened.
- **Folder Name Shown**: After a folder is chosen, or when emails are previewed or sent, the Remarks cell next to Folder ID shows the folder's name as a link.
- **Preview and Dialogs**: A loading indicator while data loads, sheet row numbers in the preview, and the v9 look in all dialogs, without jQuery. Email content in the preview runs in a sandbox.
- **Pre-Send Check Improvements**: Image links must point to an image (a Drive page link is reported), a missing subfolder is an error, and duplicate column names are reported.
- **More Reliable Long Runs**: Each row checks the time left before starting, so a run stops cleanly before the time limit and continues automatically.
- **Settings and Columns Found by Name**: Settings rows are found by their label and the Datasheet control columns by their header, so they can be moved. Column names in any language (for example Chinese) work as fields.

**Behavior changes from v9**
- A single line break in a template is now a line break in the email (two trailing spaces or `<br>` are no longer needed).
- Merge fields use the value as shown in the sheet, so dates, percentages and currency keep their formatting.
- A subfolder named in a row that does not exist is now an error, and the row is skipped.
- Characters such as `*`, `_` and `#` in data are shown as written instead of being read as Markdown.
- `__underline__` is not supported by the template editor; saving a template in the editor turns it into bold. `~~strikethrough~~` is supported.
- **No reply** in Settings is a checkbox.

## What’s New in v9.4

- **Pre-Send Check**: "Send Emails Now!" first checks every row marked to send and lists any problems in one dialog before anything is sent.
  - **Errors** (row will be skipped): invalid email address, template not found, template subject or body not text, attachment or image file not found, a file with no Folder ID, an image link that cannot be loaded, more than 50 recipients per message.
  - **Warnings** (row is still sent): a placeholder that matches no Datasheet column, duplicate file names in the folder, a subfolder that was not found.
- Choose **Yes** to send anyway or **No** to cancel. When no problems are found, the usual confirmation shows how many rows were checked.

## What’s New in v9.3

- **Errors Are Written to the Row**: An unexpected error in one row is written to that row's "Done?" cell and sending continues with the next row. Only a used-up daily quota stops the run.
- **No Double Runs**: Clicking Send while a run is in progress shows a message instead of starting a second run.
- **One Log for the Whole Run**: When a long run continues through the automatic re-run, the log email covers all of it.
- **Quota Handling**: Each recipient (To, Cc, Bcc) is counted. The run stops with a clear message before the daily quota runs out, and the Dashboard shows the remaining quota after each run.
- **Readable Plain-Text Version**: Emails include a plain-text version without Markdown symbols or image tags.
- **Data Inserted as Written**: Values containing `$&`, `` $` `` or `$'` are no longer altered.
- **Preview Shows Errors Clearly**: A record that cannot be previewed shows the reason in the email area.
- The log email goes to the account running the script, the sample image link uses the `main` branch, and the folder picker no longer uses `eval`.

## What’s New in v9.2

- **Correct Status After Empty Rows**: "Done" and error messages are now written to the right row when the Datasheet contains empty rows.
- **Subfolders Apply to One Row Only**: A subfolder no longer carries over to the rows after it.
- **QR Codes in Preview**: The preview now shows QR codes, using the same library as sending.
- **"To Send" Accepts TRUE, "Y" or "Yes"**: The same rule now applies to sending, preview and the quota check, in any capitalization.
- **Image Errors Skip the Row**: A bad image link or a missing image file marks that row "Error and Skipped (image error: …)" instead of stopping the run. Previously, a missing `imgfile` image was sent without the image.
- **Menu Always Available**: The menu now appears even when sheets are missing, so Initialize Sheets can be run on a new spreadsheet.
- **Faster Preview**: The first record loads with the dialog, and the next records are loaded in the background.

## What’s New in v9.1

- **QR Codes Generated Within the Script**: QR codes are now created by the bundled [qrcode-generator](https://github.com/kazuhikoarase/qrcode-generator) library instead of an external web API. The "QR API URL" setting has been removed.
- **Faster Sending**: Per-email Dashboard updates have been removed to speed up batch processing.
- **v9.1.1 Bug Fix**: Fixed an error that stopped sending after the first email.

## What’s New in v9.0

Version 9.0 introduces several enhancements to improve functionality and user experience:

- **Added "Preview Merged Emails" Feature**: Users can now preview emails before sending, with a user-friendly interface that includes navigation to review each recipient’s email, ensuring accuracy and confidence in the batch email process.
- **Enhanced UI for Menu and Folder Picker**: The custom menu now includes emoji icons for better visual clarity, and the Folder Picker has been redesigned with a tree-like hierarchy using ideographic spaces, improving readability and navigation of folder structures.
- **Improved Auto-Rerun Mechanism**: The auto-rerun feature has been upgraded to set a trigger that resumes execution after a 6-minute timeout (applicable to all users), ensuring reliable completion of large email batches.
- **Introduced "Initialize Sheets" Feature**: A new menu option allows users to set up all required worksheets (`Dashboard`, `Datasheet`, `Settings`, `Template1`, `Usage`) with default content and sample data, simplifying the initial setup process.

## Setup

1. **Make a Copy of the Google Sheet**: Click [this link](https://syclau.hk/mailmerge) to make a copy of the pre-configured Google Sheet, which includes all necessary scripts and templates.
2. **Run "Check Mail Quota" to Authorize**:
Open the copied Google Sheet, then go to the menu "Mail Merge for Batch Email" > "📬 Check Mail Quota" to activate the authorization process and grant the necessary permissions (e.g., access to Google Drive, Gmail, and Sheets).
3. **Initialize Sheets (optional)**:
The copy already contains sample sheets. To rebuild them, select "Mail Merge for Batch Email" > "📑 Initialize Sheets" (`Dashboard`, `Datasheet`, `Settings`, `Template1`, `Usage`). The `Datasheet` sample rows can be removed; keep the control columns (To Send, Done?, Email Address to Send, Template, Attachment List, Subfolder).
4. **Configure Settings**:
Edit the `Settings` sheet (see [Settings](#settings) below).
5. **Send Emails**:
Use the menu options to pick a folder, preview emails, and send them.

## Menu Options

The script adds a custom menu to your Google Sheet:

- **📑 Initialize Sheets**: Sets up the required worksheets with default content.
- **📁 Pick Folder for Attachment**: Opens a folder picker to select a Google Drive folder for attachments, and the folder ID is automatically filled on the `Settings` sheet. The **Choose Folder** button in `Settings` does the same.
- **✏️ Edit Template**: Opens the template editor. The **Edit Template** button on each template sheet does the same.
- **🔍 Preview Merged Emails**: Displays a preview of emails to be sent, with navigation to review each email.
- **📧 Send Emails Now!**: Sends emails to recipients marked in the `Datasheet`, with confirmation prompts and quota checks.
- **📬 Check Mail Quota**: Shows the remaining daily email quota.

## Settings

Edit these in the `Settings` sheet:
- **Cc**: Comma-separated list of email addresses to Cc (e.g., `alice@example.com,bob@example.com`); leave blank to disable.
- **Bcc**: Comma-separated list of email addresses to Bcc; leave blank to disable.
- **Folder ID**: ID of the Google Drive folder containing attachments and image files; set via the **Choose Folder** button, the menu, or manually. The folder name is shown in Remarks.
- **Send as**: The name to display as the sender (e.g., `School Admin`); leave blank to use your default name.
- **Reply to**: Email address for replies (e.g., `admin@example.com`); leave blank to use your email.
- **No reply**: Tick to send from a no-reply address (Google Workspace accounts only).

**Example `Settings` Sheet:**
| Settings   | Values                          | Remarks                              |
|------------|---------------------------------|--------------------------------------|
| Cc         |                                 | comma-separated list of email addresses |
| Bcc        |                                 | comma-separated list of email addresses |
| Folder ID  | 1TLhS8KsSIBbmR9rTYQ-dCeB-hFTQm9da | 📁 Demo Attachment Folder (link)    |
| Send as    | School Admin                    | The name to show as sender           |
| Reply to   | admin@example.com               | Email address to receive user reply  |
| No reply   | ☐ (checkbox)                    | Tick to send from a no-reply address (Google Workspace only) |

### Special Note for Datasheet

When editing the `Datasheet`:
- **Keep Required Columns**: The control columns (To Send, Done?, Email Address to Send, Template, Attachment List, Subfolder) are required. They are found by their headers, so they can be moved, but do not rename them.
- **Field Names Must Be Unique**: Ensure all column headers (field names) are unique to avoid data conflicts.
- **Inline Images and QR Codes**: To activate inline images or QR code generation, field names must start with:
  - `imglink` for images from a URL (e.g., `imglink1`, `imglink2`).
  - `imgfile` for images from the attachment folder (e.g., `imgfile1`, `imgfile2`).
  - `qrdata` for QR code generation (e.g., `qrdata1`, `qrdata2`).

## Features
- **Rich-Text Emails**: Write email bodies in Markdown (e.g., bold, tables), or use the template editor.
- **Merge Fields**: `{{Field}}` placeholders in the subject and body (the older `${"Field"}` style also works).
- **Inline Images and QR Codes**: Embed images from URLs (`imglink`), Drive files (`imgfile`), or generate QR codes (`qrdata`).
- **Attachments**: Attach files from a selected Google Drive folder, with support for subfolders.
- **Dynamic Folder Picker**: Select attachment folders with a tree-like hierarchy display using ideographic spaces and symbols.
- **Email Preview**: Preview emails before sending, with navigation to review each recipient’s email.
- **Automatic Rerun**: Handles large batches by setting triggers for rerun after timeouts.
- **Quota Management**: Checks email quotas before sending and updates the `Dashboard` with remaining quota.
- **Detailed Logging**: Sends a completion email with logs in HTML format.

## Limitations
- **Email Quotas**: Limited to 100 emails/day for consumer accounts, 1500/day for Google Workspace Education accounts.
- **Timeout**: Limited to 6 minutes for all users as of today, but the auto-rerun feature will complete the job automatically.
- **Quotas and Runtime Reference**: See [Google’s Quotas Page](https://developers.google.com/apps-script/guides/services/quotas) for details on mail quotas and script runtime limits.
- **Attachments**: Files must exist in the selected folder; missing files are skipped with an error logged.
- **Markdown Support**: Limited to features supported by Showdown v2.1.0 (e.g., tables, strikethrough).
- **Template Editor**: Needs internet access to load Toast UI Editor; pasted images are not kept (use an `imgfile` or `imglink` field instead). Fields in the Subject box and inside tables are shown as `{{Field}}` text rather than chips; they are merged the same way.
- **Shortcuts**: The folder picker follows shortcuts to folders, but shortcuts inside the attachment folder are not followed when sending; put the actual files and subfolders there.

## Troubleshooting
- **A dialog stays empty or shows "PERMISSION_DENIED"**: This happens when the browser is signed in to more than one Google account and the file is opened with an account that is not the browser's first (default) account. Open the file in a window signed in to one Google account only, for example an incognito window.

## Usage Scenarios
- Send personalized exam results to students with attached PDFs and QR codes for verification.
- Distribute newsletters with inline images and attachments to a mailing list.
- Notify staff of events with rich-text emails and links to shared Drive folders.

## Credits
- Uses [Showdown v2.1.0](https://github.com/showdownjs/showdown) for Markdown-to-HTML conversion, licensed under [MIT](https://opensource.org/licenses/MIT).
- Uses [qrcode-generator](https://github.com/kazuhikoarase/qrcode-generator) by Kazuhiko Arase for QR code generation, licensed under [MIT](https://opensource.org/licenses/MIT).
- Uses [Toast UI Editor](https://github.com/nhn/tui.editor) for the template editor, licensed under [MIT](https://opensource.org/licenses/MIT).
- Folder picker inspired by Google Apps Script tutorials on Drive integration.
- *Note*: The email merge logic was originally adapted from Google's "Mail Merge Tutorial" in 2016, but the reference (`https://developers.google.com/apps-script/articles/mail_merge`) is no longer available (404 error as of 2025).

## License
This project is licensed under [MIT](LICENSE).

## Contributing
Suggestions and bug reports are welcome! Please open an [issue](https://github.com/charlotte-lau-hk/MailMergeForBatchEmail/issues) or submit a pull request.

