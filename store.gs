const sheetName = 'المخزن';  // اسم الورقة في جوجل شيت

// دالة POST
function doPost(e) {
  const headers = {
    "Access-Control-Allow-Origin": "*", // السماح لجميع النطاقات
    "Access-Control-Allow-Methods": "POST, OPTIONS", // السماح بالطرق POST و OPTIONS
    "Access-Control-Allow-Headers": "Content-Type", // السماح برؤوس Content-Type
  };

  try {
    const data = JSON.parse(e.postData.contents);
    const operation = data.operation;
    const item = data.item;

    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
    let message = "";

    if (operation === "add") {
      sheet.appendRow([item["رقم المادة"], item["اسم المادة"], item["الوحدة"], item["الدفتري"], item["الفعلي"], 
                       item["العجز"], item["الزيادة"], item["القيمة التقديرية للوحدة"], item["القيمة الإجمالية"], 
                       item["تاريخ بدء الجرد"], item["تاريخ انتهاء الجرد"]]);
      message = "تمت الإضافة بنجاح";
      
    } else if (operation === "edit") {
      const materialNumber = item["رقم المادة"];
      const rows = sheet.getDataRange().getValues();
      for (let i = 0; i < rows.length; i++) {
        if (rows[i][0] == materialNumber) {  // تحقق من رقم المادة
          sheet.getRange(i + 1, 1, 1, 11).setValues([[ 
            item["رقم المادة"], item["اسم المادة"], item["الوحدة"], item["الدفتري"], item["الفعلي"], 
            item["العجز"], item["الزيادة"], item["القيمة التقديرية للوحدة"], item["القيمة الإجمالية"], 
            item["تاريخ بدء الجرد"], item["تاريخ انتهاء الجرد"]
          ]]);
          message = "تم التحديث بنجاح";
          break;
        }
      }
      if (!message) message = "المادة غير موجودة";
      
    } else if (operation === "delete") {
      const materialNumber = item["رقم المادة"];
      const rows = sheet.getDataRange().getValues();
      for (let i = 0; i < rows.length; i++) {
        if (rows[i][0] == materialNumber) {  // تحقق من رقم المادة
          sheet.deleteRow(i + 1);
          message = "تم الحذف بنجاح";
          break;
        }
      }
      if (!message) message = "المادة غير موجودة";
    }

    // إضافة رأس CORS
    return ContentService.createTextOutput(JSON.stringify({ message: message }))
                         .setMimeType(ContentService.MimeType.JSON)
                         .setHeaders(headers);

  } catch (e) {
    Logger.log("Error: " + e.message);  // تسجيل الأخطاء
    return ContentService.createTextOutput(JSON.stringify({ error: e.message }))
                         .setMimeType(ContentService.MimeType.JSON)
                         .setHeaders(headers);  // إضافة رأس CORS هنا
  }
}

// دالة GET
function doGet() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
  const data = sheet.getDataRange().getValues();
  const assets = [];
  for (let i = 1; i < data.length; i++) {
    assets.push({
      "رقم المادة": data[i][0],
      "اسم المادة": data[i][1],
      "الوحدة": data[i][2],
      "الدفتري": data[i][3],
      "الفعلي": data[i][4],
      "العجز": data[i][5],
      "الزيادة": data[i][6],
      "القيمة التقديرية للوحدة": data[i][7],
      "القيمة الإجمالية": data[i][8],
      "تاريخ بدء الجرد": data[i][9],
      "تاريخ انتهاء الجرد": data[i][10]
    });
  }

  const headers = {
    "Access-Control-Allow-Origin": "*", // السماح لجميع النطاقات
    "Access-Control-Allow-Methods": "GET, OPTIONS", // السماح بالطرق GET و OPTIONS
    "Access-Control-Allow-Headers": "Content-Type", // السماح برؤوس Content-Type
  };

  return ContentService.createTextOutput(JSON.stringify({ assets: assets }))
                        .setMimeType(ContentService.MimeType.JSON)
                        .setHeaders(headers);  // إضافة رأس CORS هنا
}

function doOptions(e) {
  const headers = {
    "Access-Control-Allow-Origin": "*", // السماح لجميع النطاقات
    "Access-Control-Allow-Methods": "POST, GET, OPTIONS", // السماح بالطرق POST و GET و OPTIONS
    "Access-Control-Allow-Headers": "Content-Type", // السماح برؤوس Content-Type
  };

  return ContentService.createTextOutput("")
                       .setMimeType(ContentService.MimeType.JSON)
                       .setHeaders(headers);  // إضافة رأس CORS هنا
}
