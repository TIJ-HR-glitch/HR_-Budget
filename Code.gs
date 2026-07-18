const SHEET_NAME = "BudgetData";
const HEADERS = [
  "ID", "Category", "ItemName", "Department", "Month", "Year",
  "Budget", "Actual", "Expected", "Status", "Note", "UpdatedAt"
];

const ENTRY_ACCESS = [
  "phenpassorn.c@tijthailand.org",
  "atcharapran.t@tijthailand.org",
  "hr@tijthailand.org",
  "wanutchanan.p@tijthailand.org"
].map(function (e) { return e.toLowerCase(); });

const DASHBOARD_ACCESS = [
  "phenpassorn.c@tijthailand.org",
  "atcharapran.t@tijthailand.org",
  "wanutchanan.p@tijthailand.org",
  "hr@tijthailand.org",
  "phiset.s@tijthailand.org",
  "anuwan.v@tijthailand.org",
  "mutita.l@tijthailand.org"
].map(function (e) { return e.toLowerCase(); });

function getCurrentUserEmail_() {
  try {
    const email = Session.getActiveUser().getEmail();
    return email ? email.toLowerCase() : "";
  } catch (e) { return ""; }
}

function getPermissions_() {
  const email = getCurrentUserEmail_();
  return {
    email: email,
    canEntry: ENTRY_ACCESS.indexOf(email) !== -1,
    canDashboard: DASHBOARD_ACCESS.indexOf(email) !== -1
  };
}

function doGet() {
  const perm = getPermissions_();
  if (!perm.canEntry && !perm.canDashboard) {
    return HtmlService.createHtmlOutput(
      '<div style="font-family:Tahoma,sans-serif;padding:60px 24px;text-align:center;color:#1B2A4A;">' +
      '<h2>ไม่มีสิทธิ์เข้าถึงระบบนี้</h2><p>กรุณาติดต่อผู้ดูแลระบบ</p></div>'
    ).setTitle("ไม่มีสิทธิ์เข้าถึง");
  }
  const template = HtmlService.createTemplateFromFile("Index");
  template.canEntry = perm.canEntry;
  template.canDashboard = perm.canDashboard;
  template.userEmail = perm.email;
  return template.evaluate()
    .setTitle("ข้อมูลงบประมาณงานบริหารทรัพยากรบุคคล (TIJ)")
    .addMetaTag("viewport", "width=device-width, initial-scale=1")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function getSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.appendRow(HEADERS);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function getBudgetData() {
  const perm = getPermissions_();
  if (!perm.canEntry && !perm.canDashboard) throw new Error("ไม่มีสิทธิ์");
  
  const sheet = getSheet_();
  const range = sheet.getDataRange().getValues();
  if (range.length < 2) return [];
  return range.slice(1).map((row) => ({
    id: String(row[0]),
    category: row[1],
    itemName: row[2],
    department: row[3],
    month: row[4],
    year: Number(row[5]),
    budget: Number(row[6]) || 0,
    actual: Number(row[7]) || 0,
    expected: Number(row[8]) || 0,
    status: row[9],
    note: row[10]
  }));
}

function saveBudgetItem(item) {
  const perm = getPermissions_();
  if (!perm.canEntry) throw new Error("ไม่มีสิทธิ์บันทึกข้อมูล");

  const sheet = getSheet_();
  const data = sheet.getDataRange().getValues();

  if (item.id) {
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]) === String(item.id)) {
        sheet.getRange(i + 1, 1, 1, HEADERS.length).setValues([[
          item.id, item.category, item.itemName, item.department,
          item.month, item.year, item.budget, item.actual, item.expected,
          item.status, item.note || "", new Date()
        ]]);
        return { success: true, id: item.id };
      }
    }
  }

  const newId = Utilities.getUuid();
  sheet.appendRow([
    newId, item.category, item.itemName, item.department,
    item.month, item.year, item.budget, item.actual, item.expected,
    item.status, item.note || "", new Date()
  ]);
  return { success: true, id: newId };
}

function deleteBudgetItem(id) {
  const perm = getPermissions_();
  if (!perm.canEntry) throw new Error("ไม่มีสิทธิ์ลบข้อมูล");
  const sheet = getSheet_();
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(id)) {
      sheet.deleteRow(i + 1);
      return { success: true };
    }
  }
  return { success: false, message: "ไม่พบรายการนี้" };
}

function exportDashboardPdf(payload) {
  const perm = getPermissions_();
  if (!perm.canDashboard) throw new Error("ไม่มีสิทธิ์ export");

  const doc = DocumentApp.create("HR_Budget_Report_" + payload.year + "_" + new Date().getTime());
  const body = doc.getBody();
  body.setMarginTop(40).setMarginBottom(40).setMarginLeft(40).setMarginRight(40);

  body.appendParagraph("รายงานสรุปข้อมูลงบประมาณงานบริหารทรัพยากรบุคคล ปีงบประมาณ " + payload.year)
    .setHeading(DocumentApp.ParagraphHeading.HEADING1);
  
  body.appendParagraph("สรุปภาพรวมองค์กร").setHeading(DocumentApp.ParagraphHeading.HEADING2);
  const kpiTable = body.appendTable([
    ["งบประมาณที่ได้รับ (บาท)", numFmt_(payload.kpis.totalBudget)],
    ["ใช้จ่ายจริงสะสม (บาท)", numFmt_(payload.kpis.totalActual)],
    ["คงเหลือ (หักเฉพาะใช้จริง)", numFmt_(payload.kpis.remainingActual)],
    ["คาดว่าจะใช้ (บาท)", numFmt_(payload.kpis.totalExpected)],
    ["คงเหลือสุทธิ (หักใช้จริง + คาดว่าจะใช้)", numFmt_(payload.kpis.remainingNet)]
  ]);
  styleTable_(kpiTable, false);

  body.appendParagraph("สรุปแยกตามหมวดหมู่").setHeading(DocumentApp.ParagraphHeading.HEADING2);
  const catRows = [["หมวดงบประมาณ", "ได้รับ", "ใช้จริง", "คงเหลือ\n(หักใช้จริง)", "คาดว่า\nจะใช้", "คงเหลือ\nสุทธิ"]];
  (payload.byCategory || []).forEach(function (c) {
    const remActual = c.budget - c.actual;
    const remNet = c.budget - c.actual - c.expected;
    catRows.push([c.category, numFmt_(c.budget), numFmt_(c.actual), numFmt_(remActual), numFmt_(c.expected), numFmt_(remNet)]);
  });
  styleTable_(body.appendTable(catRows), true);

  doc.saveAndClose();
  const pdfBlob = DriveApp.getFileById(doc.getId()).getAs(MimeType.PDF);
  const base64 = Utilities.base64Encode(pdfBlob.getBytes());
  DriveApp.getFileById(doc.getId()).setTrashed(true);

  return { base64: base64, filename: "HR_Budget_" + payload.year + ".pdf" };
}

function numFmt_(n) { return Math.round(Number(n) || 0).toLocaleString("th-TH"); }
function styleTable_(table, boldHeader) {
  for (let r = 0; r < table.getNumRows(); r++) {
    for (let c = 0; c < table.getRow(r).getNumCells(); c++) {
      const cell = table.getRow(r).getCell(c);
      cell.setPaddingTop(4).setPaddingBottom(4).setPaddingLeft(6).setPaddingRight(6);
      if (boldHeader && r === 0) cell.editAsText().setBold(true);
    }
  }
}
