var PRODUCT_SHEET_ID = '1aZjwWWt1afECC9SCYSph2I9WR-vkqwqu8WzBqhhJP3I'; // Your Google Sheet ID
var ORDERS_FOLDER_ID = '1288Ji15bh0lI8LQ1Q3wW190i2s8iAt4L'; // Your Google Drive folder ID
var SHEET_NAME = 'Sheet1'; // Matches the spreadsheet sheet name

// Handle all HTTP requests (GET, POST, OPTIONS)
function doGet(e) {
  try {
    Logger.log('doGet called with parameters: ' + JSON.stringify(e.parameter));
    if (e.parameter.action === 'getProducts') {
      var products = getProducts();
      return ContentService.createTextOutput(JSON.stringify(products))
        .setMimeType(ContentService.MimeType.JSON)
        .addHeader('Access-Control-Allow-Origin', '*')
        .addHeader('Access-Control-Allow-Methods', 'GET, POST, OPTIONS')
        .addHeader('Access-Control-Allow-Headers', 'Content-Type');
    }
    // Serve index.html for ?page=index, admin.html otherwise
    var page = e.parameter.page || 'admin';
    var fileName = (page === 'index') ? 'index' : 'admin';
    return HtmlService.createHtmlOutputFromFile(fileName)
      .setTitle(page === 'index' ? 'E-Commerce App' : 'Admin Portal')
      .setSandboxMode(HtmlService.SandboxMode.IFRAME);
  } catch (error) {
    Logger.log('doGet error: ' + error.message);
    return ContentService.createTextOutput(JSON.stringify({ error: error.message }))
      .setMimeType(ContentService.MimeType.JSON)
      .addHeader('Access-Control-Allow-Origin', '*')
      .addHeader('Access-Control-Allow-Methods', 'GET, POST, OPTIONS')
      .addHeader('Access-Control-Allow-Headers', 'Content-Type');
  }
}

// Handle POST and OPTIONS requests
function doPost(e) {
  try {
    // Handle CORS preflight (OPTIONS) request
    if (e.parameter.method === 'OPTIONS' || (e.context && e.context.httpMethod === 'OPTIONS')) {
      Logger.log('Handling OPTIONS request');
      return ContentService.createTextOutput('')
        .setMimeType(ContentService.MimeType.JSON)
        .addHeader('Access-Control-Allow-Origin', '*')
        .addHeader('Access-Control-Allow-Methods', 'GET, POST, OPTIONS')
        .addHeader('Access-Control-Allow-Headers', 'Content-Type')
        .addHeader('Access-Control-Max-Age', '3600');
    }

    Logger.log('doPost called with parameters: ' + JSON.stringify(e.parameter));
    Logger.log('doPost payload: ' + (e.postData ? e.postData.contents : 'No payload'));
    var params = e.parameter.action ? e.parameter : JSON.parse(e.postData.contents || '{}');
    var action = params.action;

    if (action === 'getProducts') {
      var products = getProducts();
      return ContentService.createTextOutput(JSON.stringify(products))
        .setMimeType(ContentService.MimeType.JSON)
        .addHeader('Access-Control-Allow-Origin', '*')
        .addHeader('Access-Control-Allow-Methods', 'GET, POST, OPTIONS')
        .addHeader('Access-Control-Allow-Headers', 'Content-Type');
    } else if (action === 'placeOrder') {
      var orderData = params.data || JSON.parse(e.postData.contents);
      var result = placeOrder(orderData);
      return ContentService.createTextOutput(JSON.stringify(result))
        .setMimeType(ContentService.MimeType.JSON)
        .addHeader('Access-Control-Allow-Origin', '*')
        .addHeader('Access-Control-Allow-Methods', 'GET, POST, OPTIONS')
        .addHeader('Access-Control-Allow-Headers', 'Content-Type');
    } else if (action === 'addProduct') {
      var productData = params.data || JSON.parse(e.postData.contents).data;
      addProduct(productData);
      return ContentService.createTextOutput(JSON.stringify({ status: 'success' }))
        .setMimeType(ContentService.MimeType.JSON)
        .addHeader('Access-Control-Allow-Origin', '*')
        .addHeader('Access-Control-Allow-Methods', 'GET, POST, OPTIONS')
        .addHeader('Access-Control-Allow-Headers', 'Content-Type');
    } else if (action === 'updateProduct') {
      var data = params.data || JSON.parse(e.postData.contents);
      updateProduct(data.row, data.data);
      return ContentService.createTextOutput(JSON.stringify({ status: 'success' }))
        .setMimeType(ContentService.MimeType.JSON)
        .addHeader('Access-Control-Allow-Origin', '*')
        .addHeader('Access-Control-Allow-Methods', 'GET, POST, OPTIONS')
        .addHeader('Access-Control-Allow-Headers', 'Content-Type');
    } else if (action === 'deleteProduct') {
      var row = params.row || JSON.parse(e.postData.contents).row;
      deleteProduct(row);
      return ContentService.createTextOutput(JSON.stringify({ status: 'success' }))
        .setMimeType(ContentService.MimeType.JSON)
        .addHeader('Access-Control-Allow-Origin', '*')
        .addHeader('Access-Control-Allow-Methods', 'GET, POST, OPTIONS')
        .addHeader('Access-Control-Allow-Headers', 'Content-Type');
    }
    return ContentService.createTextOutput(JSON.stringify({ error: 'Invalid action' }))
      .setMimeType(ContentService.MimeType.JSON)
      .addHeader('Access-Control-Allow-Origin', '*')
      .addHeader('Access-Control-Allow-Methods', 'GET, POST, OPTIONS')
      .addHeader('Access-Control-Allow-Headers', 'Content-Type');
  } catch (error) {
    Logger.log('doPost error: ' + error.message);
    return ContentService.createTextOutput(JSON.stringify({ error: error.message }))
      .setMimeType(ContentService.MimeType.JSON)
      .addHeader('Access-Control-Allow-Origin', '*')
      .addHeader('Access-Control-Allow-Methods', 'GET, POST, OPTIONS')
      .addHeader('Access-Control-Allow-Headers', 'Content-Type');
  }
}

// Retrieve products for the main app
function getProducts() {
  try {
    var spreadsheet = SpreadsheetApp.openById(PRODUCT_SHEET_ID);
    var sheets = spreadsheet.getSheets();
    Logger.log('Available sheets: ' + sheets.map(s => s.getName()).join(', '));
    var sheet = spreadsheet.getSheetByName(SHEET_NAME);
    if (!sheet) {
      Logger.log('Error: Sheet "' + SHEET_NAME + '" not found in spreadsheet ' + PRODUCT_SHEET_ID);
      throw new Error('Sheet "' + SHEET_NAME + '" not found');
    }
    var data = sheet.getDataRange().getValues();
    Logger.log('Raw data from sheet: ' + JSON.stringify(data));
    var products = [];
    for (var i = 1; i < data.length; i++) {
      if (data[i][0]) { // Ensure the row has a name
        products.push({
          name: data[i][0] || '',
          photo: data[i][1] || '',
          category: data[i][2] || '',
          price: parseFloat(data[i][3]) || 0,
          qty: parseInt(data[i][4]) || 0
        });
      }
    }
    Logger.log('Processed products: ' + JSON.stringify(products));
    return products;
  } catch (error) {
    Logger.log('getProducts error: ' + error.message);
    throw error;
  }
}

// Retrieve products with row numbers for admin portal
function getProductsForAdmin() {
  try {
    var spreadsheet = SpreadsheetApp.openById(PRODUCT_SHEET_ID);
    var sheets = spreadsheet.getSheets();
    Logger.log('Admin: Available sheets: ' + sheets.map(s => s.getName()).join(', '));
    var sheet = spreadsheet.getSheetByName(SHEET_NAME);
    if (!sheet) throw new Error('Sheet "' + SHEET_NAME + '" not found');
    var data = sheet.getDataRange().getValues();
    Logger.log('Admin: Raw data from sheet: ' + JSON.stringify(data));
    var products = [];
    for (var i = 1; i < data.length; i++) {
      if (data[i][0]) {
        products.push({
          row: i + 1, // 1-based row number
          name: data[i][0] || '',
          photo: data[i][1] || '',
          category: data[i][2] || '',
          price: parseFloat(data[i][3]) || 0,
          qty: parseInt(data[i][4]) || 0
        });
      }
    }
    Logger.log('Admin: Processed products: ' + JSON.stringify(products));
    return products;
  } catch (error) {
    Logger.log('getProductsForAdmin error: ' + error.message);
    throw error;
  }
}

// Add a new product to the "Sheet1" sheet
function addProduct(productData) {
  try {
    var sheet = SpreadsheetApp.openById(PRODUCT_SHEET_ID).getSheetByName(SHEET_NAME);
    if (!sheet) throw new Error('Sheet "' + SHEET_NAME + '" not found');
    sheet.appendRow([productData.name, productData.photo, productData.category, productData.price, productData.qty]);
    Logger.log('Added product: ' + JSON.stringify(productData));
  } catch (error) {
    Logger.log('addProduct error: ' + error.message);
    throw error;
  }
}

// Update an existing product in the "Sheet1" sheet
function updateProduct(row, updatedData) {
  try {
    var sheet = SpreadsheetApp.openById(PRODUCT_SHEET_ID).getSheetByName(SHEET_NAME);
    if (!sheet) throw new Error('Sheet "' + SHEET_NAME + '" not found');
    sheet.getRange(row, 1).setValue(updatedData.name);
    sheet.getRange(row, 2).setValue(updatedData.photo);
    sheet.getRange(row, 3).setValue(updatedData.category);
    sheet.getRange(row, 4).setValue(updatedData.price);
    sheet.getRange(row, 5).setValue(updatedData.qty);
    Logger.log('Updated product at row ' + row + ': ' + JSON.stringify(updatedData));
  } catch (error) {
    Logger.log('updateProduct error: ' + error.message);
    throw error;
  }
}

// Delete a product from the "Sheet1" sheet
function deleteProduct(row) {
  try {
    var sheet = SpreadsheetApp.openById(PRODUCT_SHEET_ID).getSheetByName(SHEET_NAME);
    if (!sheet) throw new Error('Sheet "' + SHEET_NAME + '" not found');
    sheet.deleteRow(row);
    Logger.log('Deleted product at row ' + row);
  } catch (error) {
    Logger.log('deleteProduct error: ' + error.message);
    throw error;
  }
}

// Process an order: generate order ID, create order sheet, update stock, generate PDF, share sheet, send email
function placeOrder(orderData) {
  try {
    Logger.log('placeOrder called with data: ' + JSON.stringify(orderData));
    // Generate order ID in the format ORD-YYYYMMDD-XXX
    var today = new Date();
    var yyyy = today.getFullYear();
    var mm = String(today.getMonth() + 1).padStart(2, '0');
    var dd = String(today.getDate()).padStart(2, '0');
    var dateStr = yyyy + mm + dd;
    var folder = DriveApp.getFolderById(ORDERS_FOLDER_ID);
    var files = folder.getFiles();
    var maxNum = 0;
    while (files.hasNext()) {
      var file = files.next();
      var name = file.getName();
      if (name.startsWith('ORD-' + dateStr + '-')) {
        var numStr = name.substring(13);
        var num = parseInt(numStr);
        if (num > maxNum) maxNum = num;
      }
    }
    var orderNum = maxNum + 1;
    var orderId = 'ORD-' + dateStr + '-' + String(orderNum).padStart(3, '0');
    Logger.log('Generated order ID: ' + orderId);

    // Create new spreadsheet for the order
    var newSheet = SpreadsheetApp.create(orderId);
    var file = DriveApp.getFileById(newSheet.getId());
    file.moveTo(folder);
    var sheet = newSheet.getSheets()[0];
    sheet.setName('Order');
    Logger.log('Created new sheet: ' + newSheet.getId());

    // Write order details to the sheet
    sheet.getRange(1,1).setValue('Order ID');
    sheet.getRange(1,2).setValue(orderId);
    sheet.getRange(2,1).setValue('Customer Name');
    sheet.getRange(2,2).setValue(orderData.customerName);
    sheet.getRange(3,1).setValue('Customer Email');
    sheet.getRange(3,2).setValue(orderData.customerEmail);
    sheet.getRange(4,1).setValue('Date');
    sheet.getRange(4,2).setValue(today.toDateString());
    var totalAmount = 0;
    orderData.cartItems.forEach(item => {
      totalAmount += item.price * item.quantity;
    });
    sheet.getRange(5,1).setValue('Total Amount');
    sheet.getRange(5,2).setValue(totalAmount);

    // Write ordered items to the sheet
    sheet.getRange(7,1).setValue('Product Name');
    sheet.getRange(7,2).setValue('Quantity');
    sheet.getRange(7,3).setValue('Price');
    sheet.getRange(7,4).setValue('Subtotal');
    var row = 8;
    orderData.cartItems.forEach(item => {
      sheet.getRange(row,1).setValue(item.name);
      sheet.getRange(row,2).setValue(item.quantity);
      sheet.getRange(row,3).setValue(item.price);
      sheet.getRange(row,4).setValue(item.price * item.quantity);
      row++;
    });
    Logger.log('Wrote order details to sheet');

    // Update product quantities in the "Sheet1" sheet
    var productSheet = SpreadsheetApp.openById(PRODUCT_SHEET_ID).getSheetByName(SHEET_NAME);
    if (!productSheet) throw new Error('Sheet "' + SHEET_NAME + '" not found');
    var productsData = productSheet.getDataRange().getValues();
    orderData.cartItems.forEach(item => {
      for (var i = 1; i < productsData.length; i++) {
        if (productsData[i][0] == item.name) {
          var currentQty = parseInt(productsData[i][4]) || 0;
          var orderedQty = Math.min(item.quantity, currentQty); // Cap at available stock
          item.quantity = orderedQty; // Update order data
          if (orderedQty > 0) {
            productSheet.getRange(i + 1, 5).setValue(currentQty - orderedQty);
            Logger.log('Updated stock for ' + item.name + ': ' + (currentQty - orderedQty));
          } else {
            Logger.log('No stock available for ' + item.name);
          }
          break;
        }
      }
    });

    // Generate PDF invoice
    var url = 'https://docs.google.com/spreadsheets/d/' + newSheet.getId() + '/export?format=pdf';
    var response = UrlFetchApp.fetch(url, {
      headers: { 'Authorization': 'Bearer ' + ScriptApp.getOAuthToken() }
    });
    var pdfBlob = response.getBlob().setName(orderId + '.pdf');
    Logger.log('Generated PDF for order: ' + orderId);

    // Share the order sheet with the customer as view-only
    file.addViewer(orderData.customerEmail);
    Logger.log('Shared sheet with ' + orderData.customerEmail);

    // Send confirmation email with PDF attachment and order summary
    var summary = 'Order ID: ' + orderId + '\n';
    summary += 'Customer: ' + orderData.customerName + '\n';
    summary += 'Email: ' + orderData.customerEmail + '\n';
    summary += 'Total Amount: $' + totalAmount.toFixed(2) + '\n\n';
    summary += 'Items:\n';
    orderData.cartItems.forEach(item => {
      summary += item.name + ' x ' + item.quantity + ' @ $' + item.price + ' each\n';
    });
    MailApp.sendEmail({
      to: orderData.customerEmail,
      cc: 'itmanagerhatstrading@gmail.com',
      subject: 'Order Confirmation - ' + orderId,
      body: summary,
      attachments: [pdfBlob],
      htmlBody: '<p>' + summary.replace(/\n/g, '<br>') + '</p>' + '<p>View your order sheet: <a href="' + newSheet.getUrl() + '">here</a></p>'
    });
    Logger.log('Sent email to ' + orderData.customerEmail);

    return { status: 'success', orderId: orderId };
  } catch (error) {
    Logger.log('placeOrder error: ' + error.message);
    throw error;
  }
}