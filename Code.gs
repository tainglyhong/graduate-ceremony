/**
 * Graduation receipt fix — install this entire file in the spreadsheet's Apps Script.
 * 1. Save, select setupReceipts (NOT doPost), click Run, and authorize access.
 * 2. Deploy > Manage deployments > Edit > New version > Deploy.
 * 3. Open the /exec URL: it must report status ready and this APP_VERSION.
 * Column M stores a private Google Drive receipt link, not an inline image.
 * Column N stores the phone number as text, preserving leading zeroes and +.
 */
const APP_VERSION = "graduation-receipts-phone-v3";
const SHEET_NAME = "Registrations";
const RECEIPT_FOLDER_NAME = "Graduation Receipts";
const HEADERS = [
  "Timestamp", "Full Name", "Gender", "Major", "Promotion", "Degree",
  "Attending Ceremony", "Attending Rehearsal", "Expected Guests",
  "Cap & Gown Size", "Fee & Refund Terms", "Payment Reference", "Receipt Image",
  "Phone Number"
];

// Run this from the editor opened through Extensions > Apps Script in your sheet.
function setupReceipts() {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    if (!ss) throw new Error("Open Apps Script from the target spreadsheet using Extensions > Apps Script, then run setupReceipts.");
    const properties = PropertiesService.getScriptProperties();
    const savedFolderId = properties.getProperty("GRADUATION_RECEIPT_FOLDER_ID");
    let folder;
    if (savedFolderId) {
      folder = DriveApp.getFolderById(savedFolderId);
    } else {
      const folders = DriveApp.getFoldersByName(RECEIPT_FOLDER_NAME);
      folder = folders.hasNext() ? folders.next() : DriveApp.createFolder(RECEIPT_FOLDER_NAME);
    }
    ensureSheet_(ss);
    properties.setProperties({
      GRADUATION_SPREADSHEET_ID: ss.getId(),
      GRADUATION_RECEIPT_FOLDER_ID: folder.getId()
    });
    console.log("Receipt setup complete. Version: " + APP_VERSION);
    console.log("Spreadsheet: " + ss.getUrl());
    console.log("Receipt folder: " + folder.getUrl());
    return "Receipt setup complete. Now deploy a NEW VERSION of the existing web app.";
  } finally {
    lock.releaseLock();
  }
}

// Safe read-only check: opening /exec verifies the version actually deployed.
function doGet() {
  const properties = PropertiesService.getScriptProperties();
  const ready = Boolean(properties.getProperty("GRADUATION_SPREADSHEET_ID") &&
    properties.getProperty("GRADUATION_RECEIPT_FOLDER_ID"));
  return json_({
    status: ready ? "ready" : "needs_setup",
    version: APP_VERSION,
    receiptSupport: true,
    phoneNumberSupport: true,
    message: ready ? "Receipt service is configured." : "Run setupReceipts in the Apps Script editor first."
  });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  let locked = false;
  let stage = "request";
  let receiptFile = null;
  let rowWritten = false;
  try {
    if (!e || !e.postData || !e.postData.contents) {
      throw new Error("No website POST data received. Do not run doPost manually. Run setupReceipts, then submit through the website.");
    }
    const data = JSON.parse(e.postData.contents);
    if (!data || typeof data !== "object" || Array.isArray(data)) throw new Error("Invalid registration payload.");
    if (typeof data.fullName !== "string" || !data.fullName.trim()) throw new Error("Full name is required.");
    const phoneNumber = typeof data.phoneNumber === "string" ? data.phoneNumber.trim() : "";
    if (!/^\+?[0-9 ()-]{7,20}$/.test(phoneNumber) || (phoneNumber.match(/\d/g) || []).length < 7) {
      throw new Error("A valid phone number with at least 7 digits is required.");
    }
    const guests = Number(data.expectedGuests);
    if (!Number.isInteger(guests) || guests < 0 || guests > 10) throw new Error("Expected guests must be between 0 and 10.");
    const receipt = decodeReceipt_(data);

    stage = "lock";
    locked = lock.tryLock(30000);
    if (!locked) throw new Error("The registration service is busy. Please try again shortly.");

    stage = "configuration";
    const properties = PropertiesService.getScriptProperties();
    const spreadsheetId = properties.getProperty("GRADUATION_SPREADSHEET_ID");
    const folderId = properties.getProperty("GRADUATION_RECEIPT_FOLDER_ID");
    if (!spreadsheetId || !folderId) throw new Error("Run setupReceipts in the Apps Script editor first.");
    const sheet = ensureSheet_(SpreadsheetApp.openById(spreadsheetId));

    stage = "save_receipt";
    const folder = DriveApp.getFolderById(folderId);
    const stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyyMMdd-HHmmss");
    const safeName = data.fullName.replace(/[\\/:*?"<>|\x00-\x1F]/g, "").trim().slice(0, 80) || "student";
    const filename = stamp + "_" + safeName + "_" + Utilities.getUuid().slice(0, 8) + receipt.extension;
    receiptFile = folder.createFile(Utilities.newBlob(receipt.bytes, receipt.mimeType, filename));
    const receiptUrl = receiptFile.getUrl();
    if (!receiptUrl) throw new Error("Drive did not return a receipt file link.");

    stage = "write_row";
    const row = [
      new Date(), text_(data.fullName), text_(data.gender), text_(data.major),
      text_(data.promotion), text_(data.degree), text_(data.attendingCeremony),
      text_(data.attendingRehearsal), guests, text_(data.gownSize),
      "$70 Paid ($10 refund upon gown return)", text_(data.paymentRef || "N/A"),
      receiptUrl, phoneNumber
    ];
    const rowNumber = sheet.getLastRow() + 1;
    // A plain Drive URL avoids spreadsheet formula/locale issues in column M.
    sheet.getRange(rowNumber, 14).setNumberFormat("@");
    sheet.getRange(rowNumber, 1, 1, HEADERS.length).setValues([row]);
    rowWritten = true;
    SpreadsheetApp.flush();
    stage = "verify_receipt_cell";
    if (String(sheet.getRange(rowNumber, 13).getValue()) !== receiptUrl) {
      throw new Error("The registration was written, but column M could not be verified. Contact the university before submitting again.");
    }
    stage = "verify_phone_cell";
    if (String(sheet.getRange(rowNumber, 14).getValue()) !== phoneNumber) {
      throw new Error("The registration was written, but column N could not be verified. Contact the university before submitting again.");
    }
    console.log(JSON.stringify({version: APP_VERSION, stage: "complete", row: rowNumber, receiptSaved: true, phoneNumberSaved: true}));
    return json_({
      status: "success", version: APP_VERSION, registrationSaved: true,
      receiptSaved: true, phoneNumberSaved: true, receiptUrl: receiptUrl, row: rowNumber,
      message: "Application and receipt recorded."
    });
  } catch (error) {
    console.error(JSON.stringify({version: APP_VERSION, stage: stage, message: String(error.message || error)}));
    return json_({
      status: "error", version: APP_VERSION, stage: stage,
      registrationSaved: rowWritten, receiptSaved: Boolean(receiptFile),
      message: String(error.message || error)
    });
  } finally {
    if (locked) lock.releaseLock();
  }
}

function ensureSheet_(ss) {
  const sheet = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
  if (sheet.getMaxColumns() < HEADERS.length) {
    sheet.insertColumnsAfter(sheet.getMaxColumns(), HEADERS.length - sheet.getMaxColumns());
  }
  const range = sheet.getRange(1, 1, 1, HEADERS.length);
  const current = range.getValues()[0];
  for (let i = 0; i < HEADERS.length; i++) {
    if (current[i] !== "" && String(current[i]).trim() !== HEADERS[i]) {
      throw new Error("Unexpected header in column " + (i + 1) + ". Expected: " + HEADERS[i]);
    }
  }
  range.setValues([HEADERS]).setFontWeight("bold");
  sheet.setFrozenRows(1);
  if (sheet.getMaxRows() > 1) {
    sheet.getRange(2, 14, sheet.getMaxRows() - 1, 1).setNumberFormat("@");
  }
  return sheet;
}

function decodeReceipt_(data) {
  if (typeof data.receiptImage !== "string" || !data.receiptImage.trim()) throw new Error("Receipt image is missing from the website request.");
  const b64 = data.receiptImage.replace(/^data:image\/(?:jpeg|png);base64,/i, "").replace(/\s/g, "");
  if (!b64 || b64.length > 7000000 || !/^[A-Za-z0-9+/]*={0,2}$/.test(b64)) throw new Error("Invalid receipt data or receipt too large.");
  const bytes = Utilities.base64Decode(b64);
  if (bytes.length > 5 * 1024 * 1024) throw new Error("The compressed receipt must be under 5 MB.");
  const u = bytes.slice(0, 8).map(b => (b + 256) % 256);
  if (u[0] === 255 && u[1] === 216 && u[2] === 255) return {bytes: bytes, mimeType: "image/jpeg", extension: ".jpg"};
  const png = [137, 80, 78, 71, 13, 10, 26, 10];
  if (png.every((b, i) => u[i] === b)) return {bytes: bytes, mimeType: "image/png", extension: ".png"};
  throw new Error("Receipt must be a valid JPG or PNG image.");
}

function text_(value) {
  const text = String(value == null ? "" : value).trim();
  return text.charAt(0) === "=" ? "'" + text : text;
}

function json_(value) {
  return ContentService.createTextOutput(JSON.stringify(value)).setMimeType(ContentService.MimeType.JSON);
}
