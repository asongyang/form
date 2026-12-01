const SHEET_NAME = "ชีต1";
const HEADERS = [
  "Timestamp",
  "Company",
  "Company check",
  "Contact person",
  "Contact check",
  "Phone",
  "Phone check",
  "Email",
  "Email check",
  "Address",
  "Address check",
  "Application details",
  "Details check"
];

function doGet() {
  return HtmlService.createHtmlOutputFromFile("index")
    .setTitle("ຟອມຄໍາຮ້ອງຂອງບໍລິສັດ");
}

function doPost(e) {
  if (!e || !e.postData || typeof e.postData.contents !== "string") {
    throw new Error("ບໍ່ພົບຂໍ້ມູນຟອມທີ່ສົ່ງມາ.");
  }

  const data = JSON.parse(e.postData.contents);
  const result = submitApplication(data);

  return ContentService.createTextOutput(JSON.stringify(result))
    .setMimeType(ContentService.MimeType.JSON);
}

function submitApplication(data) {
  const fields = ["company", "contact", "phone", "email", "address", "details"];
  if (!data || typeof data !== "object") {
    throw new Error("ຂໍ້ມູນຟອມບໍ່ຖືກຕ້ອງ.");
  }

  const application = {};
  fields.forEach(function (field) {
    const value = data[field];
    if (typeof value !== "string" || !value.trim()) {
      throw new Error("ກະລຸນາປ້ອນຂໍ້ມູນໃຫ້ຄົບຖ້ວນ.");
    }
    application[field] = value.trim();
  });

  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(application.email)) {
    throw new Error("ຮູບແບບອີເມວບໍ່ຖືກຕ້ອງ.");
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = getTargetSheet_();
    addHeadersIfEmpty_(sheet);
    const row = sheet.getLastRow() + 1;
    sheet.appendRow([
      new Date(),
      application.company,
      "✓",
      application.contact,
      "✓",
      application.phone,
      "✓",
      application.email,
      "✓",
      application.address,
      "✓",
      application.details,
      "✓"
    ]);
    [3, 5, 7, 9, 11, 13].forEach(function (column) {
      sheet.getRange(row, column).setHorizontalAlignment("center");
    });
  } finally {
    lock.releaseLock();
  }

  return { success: true };
}

function testWriteToSheet() {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = getTargetSheet_();
    addHeadersIfEmpty_(sheet);
    sheet.appendRow([
      new Date(),
      "TEST - remove this row",
      "✓",
      "Apps Script connection test",
      "✓",
      "",
      "",
      "",
      "",
      "",
      "",
      "Delete this test row after checking the sheet.",
      "✓"
    ]);
    console.log("Test row written to sheet: " + sheet.getName());
  } finally {
    lock.releaseLock();
  }
}

function getTargetSheet_() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  if (!spreadsheet) {
    throw new Error("ໃຫ້ເປີດ Apps Script ຜ່ານ Extensions > Apps Script ຂອງ Google Sheet.");
  }

  const sheet = spreadsheet.getSheetByName(SHEET_NAME);
  if (!sheet) {
    throw new Error('ບໍ່ພົບແຖບ "' + SHEET_NAME + '" ໃນ Google Sheet.');
  }
  return sheet;
}

function addHeadersIfEmpty_(sheet) {
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
    return;
  }

  if (sheet.getRange(1, 1).getValue() !== "Timestamp") {
    throw new Error("ແຖວທໍາອິດຂອງ Sheet ຕ້ອງມີຫົວຂໍ້ Timestamp.");
  }

  sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
}
