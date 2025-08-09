const SPREADSHEET_ID = '1ju_S8Qdy4u0E-geRU82ptU0Uy_e-HnO8LcI9dYCymCI';

// ===== الصفحة الرئيسية =====
function doGet(e) {
  const page = e?.parameter?.page || 'Index';
  return HtmlService.createHtmlOutputFromFile(page)
    .setTitle("منصة متابعة الطلاب")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// ===== دالة بحث عامة =====
function searchStudent({ type = 'id', value = '', sheetName = 'اسماء الطلاب', range = 'A2:D', sliceFrom, sliceTo }) {
  if (!value.trim()) return "❌ يرجى إدخال البيانات المطلوبة";

  const data = Sheets.Spreadsheets.Values.get(SPREADSHEET_ID, `${sheetName}!${range}`).values || [];
  let result = [];

  if (type === 'id') {
    result = data.filter(row => row[1]?.toString().trim() === value.trim());
  } else if (type === 'phone') {
    result = data.filter(row => row[3]?.toString().trim() === value.trim());
  }

  if (sliceFrom !== undefined && sliceTo !== undefined) {
    result = result.map(row => row.slice(sliceFrom, sliceTo));
  }

  return result.length ? result : `⚠️ لا توجد بيانات في "${sheetName}" لهذا الطالب`;
}

// ===== دوال خاصة للصفحات =====
function processForm(formObject) {
  return searchStudent({ type: 'id', value: formObject.الهويةالوطنية, sheetName: 'اسماء الطلاب', range: 'A2:D' });
}

function processForm2(formObject) {
  return searchStudent({ type: 'id', value: formObject.الهويةالوطنية, sheetName: 'التقييم', range: 'A2:Y', sliceFrom: 3, sliceTo: 10 });
}

function processForm3(formObject) {
  return searchStudent({ type: 'id', value: formObject.الهويةالوطنية, sheetName: 'الواجبات', range: 'A2:J', sliceFrom: 3, sliceTo: 10 });
}

function processPhoneForm(phone) {
  return searchStudent({ type: 'phone', value: phone, sheetName: 'اسماء الطلاب', range: 'A2:E' });
}
function processForm4(formObject) {
  return searchStudent({
    type: 'id',
    value: formObject.الهويةالوطنية,
    sheetName: 'المدفوعات',
    range: 'A2:F', // العمود A للكود، والباقي للشهر وتاريخ الدفع والمبلغ... إلخ
    sliceFrom: 1,  // نبدأ من العمود الثاني (الشهر)
    sliceTo: 6     // نهاية العمود السادس (ملاحظات)
  });
}
function processForm5(formObject) {
  return searchStudent({
    type: 'id',
    value: formObject.الهويةالوطنية,
    sheetName: 'الإعلامات',
    range: 'A2:F', // العمود A للكود، والباقي للشهر وتاريخ الدفع والمبلغ... إلخ
    sliceFrom: 1,  // نبدأ من العمود الثاني (الشهر)
    sliceTo: 6     // نهاية العمود السادس (ملاحظات)
  });
}
