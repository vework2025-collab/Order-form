function doGet() {
  return HtmlService.createHtmlOutputFromFile("form")
    .setTitle("Order Form")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// Fetch dropdown values from "Dropdowns" sheet
function getDropdownValues() {
  var ss = SpreadsheetApp.openById("1r8swggWtG-8HBn2QQsbFmd2louZ08rBRX9NWLU-mxAs");
  var sheet = ss.getSheetByName("Dropdowns");
  var lastRow = sheet.getLastRow();

  var items     = sheet.getRange(2, 1, Math.max(0, lastRow - 1), 1).getValues().flat().filter(String);
  var branches  = sheet.getRange(2, 2, Math.max(0, lastRow - 1), 1).getValues().flat().filter(String);
  var salesmen  = sheet.getRange(2, 3, Math.max(0, lastRow - 1), 1).getValues().flat().filter(String);
  var units     = sheet.getRange(2, 4, Math.max(0, lastRow - 1), 1).getValues().flat().filter(String);
  var ordertype = sheet.getRange(2, 5, Math.max(0, lastRow - 1), 1).getValues().flat().filter(String);
  var deliverytype = sheet.getRange(2, 6, Math.max(0, lastRow - 1), 1).getValues().flat().filter(String);

  var userEmail = Session.getActiveUser().getEmail() || "";

  return { items, branches, salesmen, units, ordertype, deliverytype };
}

// Upload base64 image to Drive and return link
function uploadFile(base64, fileName) {
  if (!base64) return "";
  var folder = DriveApp.getFolderById("1xsDPQxQCWfb254xOifqU_JxwScy6eMH1");
  var ctMatch = base64.match(/data:(.*);base64/);
  var contentType = ctMatch ? ctMatch[1] : "image/jpeg";
  var bytes = Utilities.base64Decode(base64.split(',')[1]);
  var blob = Utilities.newBlob(bytes, contentType, fileName);
  var file = folder.createFile(blob);
  return file.getUrl();
}

// Handle form submission
function processForm(formData) {
  var ss = SpreadsheetApp.openById("1r8swggWtG-8HBn2QQsbFmd2louZ08rBRX9NWLU-mxAs");
  var branch = formData.branch ? formData.branch.trim().toLowerCase() : "";
  var orderType = formData.ordertype ? formData.ordertype.trim().toLowerCase() : "";
  var sheetName = "";

  // === Decide sheet based on rules ===
  if (orderType === "new order") {
    if (branch === "jaipur") {
      sheetName = "Jaipur Sales Order";
    } else if (branch === "exhibition") {
      sheetName = "Exhibition Sales Order";
    } else if (branch === "wholesale") {
      sheetName = "Wholesale Order";
    }else if (branch === "delhi","varuna","indore","ahmedabad") {
      sheetName = "Branch Sales Order";
    }
  } else if (orderType === "alteration") {
    if (branch === "jaipur") {
      sheetName = "Jaipur Alterations";
    } else if (["delhi","varuna","indore","ahmedabad","exhibition"].includes(branch)) {
      sheetName = "Branch Alterations";
    }
  }

  if (!sheetName) {
    throw new Error("❌ No matching sheet found for Order Type: " + orderType + ", Branch: " + branch);
  }

  var sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    // Create sheet if missing
    sheet = ss.insertSheet(sheetName);
    sheet.appendRow([
      "", // blank col A
      "Timestamp","Email","OrderType","OrderNo","OrderDate","CustomerName",
      "CustomerContact","DesignNo","DeliveryDate","Item","Branch","Salesman",
      "ProductImage","OrderFormPhoto","Remark","Kurti","Blouse","Chudi","Lehenga","Unit","DeliveryType"
    ]);
  }

  // Upload files
  var productImageUrl   = uploadFile(formData.productImage, "product_" + Date.now() + ".jpg");
  var orderFormPhotoUrl = uploadFile(formData.orderFormPhoto, "form_"    + Date.now() + ".jpg");

  // Measurements
  var kurti   = `L-${formData.kurti_L||""} C-${formData.kurti_C||""} W-${formData.kurti_W||""} H-${formData.kurti_H||""} SH-${formData.kurti_SH||""} SL-${formData.kurti_SL||""} AH-${formData.kurti_AH||""} LW-${formData.kurti_LW||""} UC-${formData.kurti_UC||""} DP-${formData.kurti_DP||""} FN-${formData.kurti_FN||""} BN-${formData.kurti_BN||""}`;
  var blouse  = `L-${formData.blouse_L||""} C-${formData.blouse_C||""} W-${formData.blouse_W||""} H-${formData.blouse_H||""} SH-${formData.blouse_SH||""} SL-${formData.blouse_SL||""} AH-${formData.blouse_AH||""} LW-${formData.blouse_LW||""} UC-${formData.blouse_UC||""} DP-${formData.blouse_DP||""} FN-${formData.blouse_FN||""} BN-${formData.blouse_BN||""}`;
  var chudi   = `L-${formData.chudi_L||""} M-${formData.chudi_M||""} TH-${formData.chudi_TH||""} NE-${formData.chudi_NE||""} KF-${formData.chudi_KF||""} W-${formData.chudi_W||""}`;
  var lehenga = `L-${formData.lehenga_L||""} W-${formData.lehenga_W||""} H-${formData.lehenga_H||""}`;

  // === Save row starting from Column B (A is blank) ===
  var rowData = [
    "", // blank column A
    new Date(),
    formData.email,
    formData.ordertype,
    formData.orderNo,
    formData.orderDate,
    formData.customerName,
    formData.customerContact,
    formData.designNo,
    formData.deliveryDate,
    formData.item,
    formData.branch,
    formData.salesman,
    productImageUrl,
    orderFormPhotoUrl,
    formData.remark || "",
    kurti,
    blouse,
    chudi,
    lehenga,
    formData.unit,
    formData.deliverytype
  ];

  sheet.appendRow(rowData);

  return "✅ Order saved successfully in sheet: " + sheetName;
}
