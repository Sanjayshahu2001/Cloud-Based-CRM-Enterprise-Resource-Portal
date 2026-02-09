Login Credentials:
Employee Login:

ID: EMP5555

Password: Yuga@123

Action: Ye login karne par Emp.html open hoga.

Admin Login:

ID: Chandrakant

Password: Yuga@123

Action: Ye login karne par Adm.html open hoga.  

bhai appscrip.js ka code hai



// ==========================================
// 🌐 CONFIGURATION
// ==========================================
var SHEET_TAB_NAME = "Inquiries"; 

// ==========================================
// 🔴 GET LOGIC (Data Fetching)
// ==========================================
function doGet(e) {
  const action = e.parameter.action;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  
  // 1. Get Courses (For Admin/Course Panel)
  if (action === "getCourses") {
    const sheet = ss.getSheetByName("Settings") || ss.insertSheet("Settings");
    return getData(sheet);
  }

  // 2. Get Branches (For Admin/Branch Panel)
  if (action === "getBranches") {
    const sheet = ss.getSheetByName("Branches") || ss.insertSheet("Branches");
    return getBranchData(sheet);
  }
  
  // 3. Get Form Data (For Student Registration Form)
  if (action === "getFormData") {
    const branchSheet = ss.getSheetByName("Branches") || ss.insertSheet("Branches");
    const settingsSheet = ss.getSheetByName("Settings") || ss.insertSheet("Settings");
    const branchData = branchSheet.getDataRange().getValues();
    const courseData = settingsSheet.getDataRange().getValues();
    
    const branches = branchData.slice(1).filter(r => r[0]).map(r => ({ name: r[0] }));
    const courses = courseData.slice(1).filter(r => r[0]).map(r => ({ name: r[0] }));
    
    return jsonResponse({ branches, courses });
  }

  // 4. Default: Get All Inquiry Data (For Emp.html & Adm Dashboard)
  const sheet = ss.getSheetByName(SHEET_TAB_NAME);
  if (!sheet) return jsonResponse({ status: 'success', data: [] });
  
  const data = sheet.getDataRange().getValues();
  const rows = data.length > 1 ? data.slice(1) : []; 
  return jsonResponse({ status: 'success', data: rows });
}

// ==========================================
// 🔵 POST LOGIC (Handling Submissions & Updates)
// ==========================================
function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.tryLock(10000); 

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let params;
    
    // Check if data is coming from URL parameters or JSON body
    if (e.postData && e.postData.contents) {
      params = JSON.parse(e.postData.contents);
    } else {
      params = e.parameter;
    }

    // --- CASE 1: Admin Course Management ---
    if (params.action === "manageCourse") {
      const sheet = ss.getSheetByName("Settings") || ss.insertSheet("Settings");
      return handleData(sheet, params.courseAction, params.courseName, params.oldName, params.brochureLink, null);
    }

    // --- CASE 2: Admin Branch Management ---
    if (params.action === "manageBranch") {
      const sheet = ss.getSheetByName("Branches") || ss.insertSheet("Branches");
      return handleData(sheet, params.branchAction, params.branchName, params.oldBranchName, params.branchAddress, params.branchLocation);
    }

    // --- CASE 3: Update Remark & Call Count (From Emp.html) ---
    if (params.action === 'update') {
      const sheet = ss.getSheetByName(SHEET_TAB_NAME);
      const data = sheet.getDataRange().getValues();
      const targetPhone = String(params.phone);

      for (var i = 1; i < data.length; i++) {
        var sheetPhone = String(data[i][2]); // Col C
        var sheetWhatsapp = String(data[i][3]); // Col D

        if (sheetPhone == targetPhone || sheetWhatsapp == targetPhone) { 
          var currentCount = parseInt(data[i][14]) || 0; 
          
          sheet.getRange(i + 1, 14).setValue(params.remark); // Update Remark (Col N)
          sheet.getRange(i + 1, 15).setValue(currentCount + 1); // Update Count (Col O)
          sheet.getRange(i + 1, 16).setValue(new Date()); // Last Action Time (Col P)
          
          return jsonResponse({ result: 'success', message: 'Updated Successfully' });
        }
      }
      return jsonResponse({ result: 'error', message: 'Number not found!' });
    }

    // --- CASE 4: New Student Inquiry Submission ---
    if (!params.action || params.action === "submitInquiry") {
        return handleNewInquiry(ss, params);
    }

  } catch (err) {
    return jsonResponse({ status: "error", message: err.toString() });
  } finally {
    lock.releaseLock();
  }
}

// ==========================================
// 🛠️ HELPER FUNCTIONS
// ==========================================

function jsonResponse(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function getData(sheet) {
  if (sheet.getLastRow() < 2) return jsonResponse([]);
  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 2).getValues();
  return jsonResponse(rows.map(r => ({ name: r[0], link: r[1] })));
}

function getBranchData(sheet) {
  if (sheet.getLastRow() < 2) return jsonResponse([]);
  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 3).getValues(); 
  return jsonResponse(rows.map(r => ({ name: r[0], address: r[1], location: r[2] })));
}

function handleData(sheet, type, name, oldName, col2, col3) {
  const lastRow = sheet.getLastRow();
  const values = lastRow > 1 ? sheet.getRange(2, 1, lastRow - 1, 1).getValues().flat() : [];

  if (type === "ADD") {
    sheet.appendRow([name, col2, col3]); 
  } else if (type === "UPDATE") {
    const index = values.indexOf(oldName);
    if (index > -1) sheet.getRange(index + 2, 1, 1, 3).setValues([[name, col2, col3]]); 
  } else if (type === "DELETE") {
    const index = values.indexOf(name);
    if (index > -1) sheet.deleteRow(index + 2);
  }
  return ContentService.createTextOutput("Success");
}

function handleNewInquiry(ss, data) {
  const branchSheet = ss.getSheetByName("Branches");
  const branchRows = branchSheet ? branchSheet.getDataRange().getValues() : [];
  let branchAddress = "Contact Center", branchMap = "";

  for(let i = 1; i < branchRows.length; i++) {
    if(branchRows[i][0] === data.branch) {
      branchAddress = branchRows[i][1] || "Contact Center";
      branchMap = branchRows[i][2] || "";
      break;
    }
  }
  
  const settingsSheet = ss.getSheetByName("Settings");
  const settingsData = settingsSheet ? settingsSheet.getDataRange().getValues() : [];
  let fileUrl = "Link Not Available";

  for (let i = 1; i < settingsData.length; i++) {
    if (settingsData[i][0] === data.course) {
      fileUrl = settingsData[i][1] || "Link Not Available";
      break;
    }
  }

  // Email Notification
  if(data.email) {
    try {
      MailApp.sendEmail({
        to: data.email, 
        subject: `Codeline Course Details: ${data.course}`,
        body: `Hi ${data.name},\n\nThank you for inquiring at Codeline.AI.\n\n📄 Brochure: ${fileUrl}\n📍 Center: ${branchAddress}\n\nTeam Codeline.AI`
      });
    } catch(e) {}
  }

  const inquirySheet = ss.getSheetByName(SHEET_TAB_NAME) || ss.insertSheet(SHEET_TAB_NAME);
  inquirySheet.appendRow([
    new Date(), data.name, data.mobile || "", data.whatsapp, data.email, 
    data.city, data.branch, data.qualification, data.stream, 
    data.passingYear, data.course, "Redirected", "Sent", "", 0, new Date()
  ]);

  return jsonResponse({ status: "success", pdfUrl: fileUrl, address: branchAddress, mapLink: branchMap });
}