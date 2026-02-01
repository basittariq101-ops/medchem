function doGet() {
  // Yeh 'createTemplate' use kar raha hai taake hum doosri files (JS/CSS) ko include kar sakain
  return HtmlService.createTemplateFromFile('Index')
      .evaluate()
      .setTitle('MedChem Secure Portal')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// --- SYSTEM LOGIC & SECURITY ---

// 1. Connection Function (Yeh HTML, CSS, JS files ko apas mein jorta hai)
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

// 2. Security Gatekeeper (Server-Side Check)
function verifyAccess(pin) {
  const MASTER_PIN = "7860"; 
  if (pin === MASTER_PIN) {
    return true; // Access Granted
  }
  return false; // Access Denied
}

// --- 1. CRM: CUSTOMER MANAGEMENT ---
function getCustomerList() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Customers');
  if(!sheet) return [];
  const data = sheet.getDataRange().getValues();
  return data.slice(1).map(r => ({
    sr: r[0], name: r[1], dept: r[2], offAdd: r[3], facAdd: r[4], 
    zone: r[5], status: r[6], type: r[7], 
    imName: r[8], imMob: r[9], imEmail: r[10], 
    ownerName: r[11], ownerMob: r[12], ownerEmail: r[13]
  })).filter(c => c.name !== ""); 
}

function addNewCustomer(form) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName('Customers');
  if(!sheet) { 
    sheet = ss.insertSheet('Customers');
    sheet.appendRow(['SR', 'Name', 'Dept', 'Off Add', 'Fac Add', 'Zone', 'Status', 'Type', 'IM Name', 'IM Mob', 'IM Email', 'Owner', 'Owner Mob', 'Owner Email']);
  }
  const nextSr = sheet.getLastRow(); 
  const newRow = [ nextSr, form.name, "NP", "", "", form.region, "Active", "", form.contact, "", form.email, "", "", "" ];
  sheet.appendRow(newRow);
  return "Partner Added Successfully";
}

// --- 2. IDENTITY ---
function getUserIdentity() {
  const email = Session.getActiveUser().getEmail();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName('System_Users');
  if (!sheet) { sheet = ss.insertSheet('System_Users'); sheet.appendRow(['Email', 'Full Name', 'Role']); }
  const data = sheet.getDataRange().getValues();
  let userName = "Guest";
  let isProfileComplete = false;
  let rowIndex = -1;
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === email) {
      userName = data[i][1];
      isProfileComplete = (userName !== "" && userName !== "Pending");
      rowIndex = i + 1;
      break;
    }
  }
  if (rowIndex === -1) { sheet.appendRow([email, "", "User"]); isProfileComplete = false; }
  return { email: email, name: isProfileComplete ? userName : "Guest", needsSetup: !isProfileComplete };
}

function updateUserProfile(fullName) {
  const email = Session.getActiveUser().getEmail();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('System_Users');
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === email) { sheet.getRange(i + 1, 2).setValue(fullName); return "Profile Updated"; }
  }
  return "User not found";
}

// --- 3. ERP LOGS & DASHBOARD ---
function getDashboardData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('QUOTATION 2026') || ss.getSheets()[0];
  const data = sheet.getDataRange().getValues();
  const rows = data.slice(1);
  let stats = { total: rows.length, pending: 0, quoted: 0, indent: 0, recent: [] };
  rows.forEach(row => {
    const status = (row[9] || "").toString().toLowerCase();
    if(status.includes("pending")) stats.pending++;
    else if(status.includes("quoted")) stats.quoted++;
    else if(status.includes("indent")) stats.indent++;
  });
  stats.recent = rows.slice(-5).reverse().map(r => ({
    date: r[0] ? Utilities.formatDate(new Date(r[0]), Session.getScriptTimeZone(), "dd-MMM-yyyy") : "-",
    client: r[1], product: r[2], status: r[9]
  }));
  return stats;
}

function getAllLogs() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('QUOTATION 2026') || ss.getSheets()[0];
    const data = sheet.getDataRange().getValues();
    return data.slice(1).reverse().map((row, index) => {
      return {
        rowId: data.length - index,
        date: row[0] ? Utilities.formatDate(new Date(row[0]), Session.getScriptTimeZone(), "dd-MMM-yyyy") : "-",
        client: row[1] || '', product: row[2] || '', qtyStr: row[3] || '',
        quotation: row[4] || '', source: row[5] || '', origin: row[6] || '', status: row[9] || 'Pending'
      };
    });
  } catch (e) { return []; }
}

function updateRowData(payload) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('QUOTATION 2026');
  const rowIndex = parseInt(payload.rowId);
  
  // Jab hum 'View' popup se edit karte hain, yeh function update karta hai
  sheet.getRange(rowIndex, 4).setValue(`${payload.qty} ${payload.unit}`);       
  sheet.getRange(rowIndex, 5).setValue(`USD ${payload.price}, ${payload.payment}, ${payload.shipment}`);     
  sheet.getRange(rowIndex, 6).setValue(payload.source);    
  sheet.getRange(rowIndex, 7).setValue(payload.origin); 
  sheet.getRange(rowIndex, 10).setValue(payload.status);   
  return "System Updated";
}

// *** UPDATED FUNCTION: Handles Simplified Inquiry ***
function processForm(formObject) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('QUOTATION 2026');
  
  // Hum sirf Inquiry data save karenge, baqi sab khaali (empty) chhor denge
  sheet.appendRow([
    formObject.date,                     // Col 1: Date
    formObject.client,                   // Col 2: Client
    formObject.product,                  // Col 3: Product
    `${formObject.qty} ${formObject.unit}`, // Col 4: Qty
    "",                                  // Col 5: Quotation (Empty initially)
    "",                                  // Col 6: Source (Empty)
    "",                                  // Col 7: Origin (Empty)
    "",                                  // Col 8: Extra (Empty)
    "",                                  // Col 9: Extra (Empty)
    "Pending",                           // Col 10: Status
    formObject.remark                    // Col 11: Remark
  ]);
  
  return "Inquiry Submitted Successfully";
}
