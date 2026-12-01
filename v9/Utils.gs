//////////////////////////////////////////////////////////////////////////////////////////
// The code below is from the 'Reading Spreadsheet data using JavaScript Objects'
// tutorial (2016-08-16) with modifications later on.
// Ref: https://developers.google.com/apps-script/articles/mail_merge
//////////////////////////////////////////////////////////////////////////////////////////

// [2026-11-29] v10: template filling moved to EmailBuilder.gs (fillTemplate_, buildEmail_)

// getRowsData iterates row by row in the input range and returns an array of objects.
// Each object contains all the data for a given row, indexed by its normalized column name.
// Arguments:
//   - sheet: the sheet object that contains the data to be processed
//   - range: the exact range of cells where the data is stored
//   - columnHeadersRowIndex: specifies the row number where the column names are stored.
//       This argument is optional and it defaults to the row immediately above range;
// Returns an Array of objects.
// [2026-11-30] useDisplayValues: merge fields get the values as displayed in the sheet
// (dates, percentages, number formats); To Send and Done? keep their real values.
function getRowsData_(sheet, range, columnHeadersRowIndex, useDisplayValues) {
  columnHeadersRowIndex = columnHeadersRowIndex || range.getRowIndex() - 1;
  var numColumns = range.getEndColumn() - range.getColumn() + 1;
  var headersRange = sheet.getRange(columnHeadersRowIndex, range.getColumn(), 1, numColumns);
  var headers = headersRange.getValues()[0];
  var display = useDisplayValues ? range.getDisplayValues() : null;
  return getObjects_(range.getValues(), normalizeHeaders_(headers), display);
}

// For every row of data in data, generates an object that contains the data. Names of
// object fields are defined in keys.
// Arguments:
//   - data: JavaScript 2d array
//   - keys: Array of Strings that define the property names for the objects to create
const RAW_VALUE_KEYS_ = { toSend: true, done: true };

function getObjects_(data, keys, display) {
  var objects = [];
  for (var i = 0; i < data.length; ++i) {
    var object = {};
    var hasData = false;
    for (var j = 0; j < data[i].length; ++j) {
      var cellData = data[i][j];
      if (isCellEmpty_(cellData)) {
        continue;
      }
      object[keys[j]] = (display && !RAW_VALUE_KEYS_[keys[j]]) ? display[i][j] : cellData;
      hasData = true;
    }
    if (hasData) {
      object.__rowIndex = i; // [2026-11-27] position in the range, used to write status to the right row
      objects.push(object);
    }
  }
  return objects;
}

// Returns an Array of normalized Strings.
// Arguments:
//   - headers: Array of Strings to normalize
// [2026-11-30] One key per column (blank headers get "_blankN"), so keys stay aligned with columns
function normalizeHeaders_(headers) {
  var keys = [];
  for (var i = 0; i < headers.length; ++i) {
    keys.push(String(headers[i]).trim() == "" ? "_blank" + (i + 1) : normalizeHeader_(headers[i]));
  }
  return keys;
}

// Normalizes a string, by removing all alphanumeric characters and using mixed case
// to separate words. The output will always start with a lower case letter.
// This function is designed to produce JavaScript object property names.
// Arguments:
//   - header: string to normalize
// Examples:
//   "First Name" -> "firstName"
//   "Market Cap (millions) -> "marketCapMillions
//   "1 number at the beginning is ignored" -> "numberAtTheBeginningIsIgnored"
function normalizeHeader_(header) {
  var key = "";
  var upperCase = false;

  // [2026-11-30] Unicode letters (e.g. Chinese) are kept; characters are read as code points
  for (var letter of String(header)) {
    if (letter == " " && key.length > 0) {
      upperCase = true;
      continue;
    }
    if (!isAlnum_(letter)) {
      continue;
    }
    if (key.length == 0 && isDigit_(letter)) {
      continue; // first character must be a letter
    }
    if (upperCase) {
      upperCase = false;
      key += letter.toUpperCase();
    } else {
      key += letter.toLowerCase();
    }
  }
  // [2026-11-30] No letters at all: a fixed key from the characters, the same on every call
  if (key.length == 0) {
    key = "_h" + Array.from(String(header)).map(c => c.codePointAt(0).toString(36)).join("_");
  }
  return key;
}

// Returns true if the cell where cellData was read from is empty.
// Arguments:
//   - cellData: string
function isCellEmpty_(cellData) {
  return typeof(cellData) == "string" && cellData == "";
}

// Returns true if the character char is alphabetical, false otherwise.
function isAlnum_(char) {
  return /^[\p{L}\p{N}]$/u.test(char);
}

// Returns true if the character char is a digit, false otherwise.
function isDigit_(char) {
  return char >= '0' && char <= '9';
}
