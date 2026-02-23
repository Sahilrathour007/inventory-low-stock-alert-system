function checkInventory() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return; // no data

  // read 1-column ranges as 2D arrays -> we will access [i][0]
  const productdata = sheet.getRange(2, 2, lastRow - 1, 1).getValues();  // column B
  const quantitydata = sheet.getRange(2, 4, lastRow - 1, 1).getValues(); // column D

  var thresholds = [200,50,100,70,90,150,100,90,100,60,80,70,40,70,65,85,90,75,90,110,120,40,60,50,130,40,65,55,70,89];
  var lowStockItems = [];

  // iterate only over available rows (and thresholds if shorter)
  const rowsToCheck = Math.min(productdata.length, quantitydata.length, thresholds.length);

  for (let i = 0; i < rowsToCheck; i++) {
    const product = productdata[i][0];
    const avilableQty = Number(quantitydata[i][0]) || 0;     // convert to number, fallback 0=
    const threshold = thresholds[i];

    // correct if syntax and compare quantity (not product)
    if (avilableQty <= threshold) {
      // use push() to add to JS array
      lowStockItems.push(product + " (Qty: " + avilableQty + ", Thresh: " + threshold + ")");
    }
  }
    if (lowStockItems.length > 0) {
    Logger.log("Low stock items: " + lowStockItems.join(", "));
  } else {
    Logger.log("All items are above threshold.");
  }

  if (lowStockItems.length > 0) {
    MailApp.sendEmail({
      to: "sumitrathour506@gmail.com",
      subject: "Low Inventory Alert 🚨",
      body: "The following items are below threshold:\n\n" + lowStockItems.join("\n")
    });
  }
}
