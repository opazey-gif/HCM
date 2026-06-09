/**
 * TIJ HCM HUB - Final Master Version (v2.6)
 * Architect: OCTO_IT (Senior Digital Justice Architect)
 * Status: Production Ready
 * Update: Enhanced Training Categories (Language, Finance, Safety, Environment)
 */

const CONFIG = {
  // Auto-detect Spreadsheet ID
  SPREADSHEET_ID: SpreadsheetApp.getActiveSpreadsheet().getId(),
  SHEETS: {
    MASTER: "Employees",
    PERMS: "App_Permissions",
    EDU: "HC_Education",
    TRAIN: "HC_Training",
    SKILLS: "HC_Skills",
    ADMINS: "System_Admins",
    LOGS: "Audit_Logs",
    RPT_TRAIN: "View_Training_Analytics",
    RPT_SKILLS: "View_Skills_Matrix",
    SYS_CONFIG: "System_Config"
  },
  DEFAULT_API_KEY: "TIJ-SECRET-KEY-2024"
};

/**
 * 1. INITIALIZATION & MENU
 */
function onOpen() {
  try {
    const ui = SpreadsheetApp.getUi();
    if (ui) {
      ui.createMenu('🚀 TIJ HCM Menu')
          .addItem('Setup/Initialize System', 'initializeSystem')
          .addSeparator()
          .addItem('📊 Update Analytics Reports', 'refreshAnalyticsViews')
          .addSeparator()
          .addItem('Open HCM Hub Console', 'showWebAppUrl')
          .addToUi();
    }
  } catch (e) {
    console.warn("UI Menu skipped: " + e.toString());
  }
}

/**
 * สร้าง/อัปเดตโครงสร้าง Database ทั้งหมด
 */
function initializeSystem() {
  const ss = getSpreadsheet();
  let ui; try { ui = SpreadsheetApp.getUi(); } catch(e) {}
  
  const schema = [
    { 
      name: CONFIG.SHEETS.MASTER, 
      headers: ["emp_id", "email", "name_th", "nickname", "name_en", "mobile_tel", "position_th", "position_en", "dept_th", "dept_en", "status", "hobbies", "other_info", "updated_at"] 
    },
    { name: CONFIG.SHEETS.PERMS, headers: ["emp_id", "car_booking", "meeting_room", "finance", "stock"] },
    { name: CONFIG.SHEETS.EDU, headers: ["emp_id", "degree", "major", "university", "year_graduated"] },
    { name: CONFIG.SHEETS.TRAIN, headers: ["emp_id", "course_name", "organizer", "category", "hours", "cost", "date"] },
    { name: CONFIG.SHEETS.SKILLS, headers: ["emp_id", "skill_name", "level"] },
    { name: CONFIG.SHEETS.ADMINS, headers: ["admin_email"] },
    { name: CONFIG.SHEETS.LOGS, headers: ["timestamp", "admin_email", "action", "target_id"] },
    { name: CONFIG.SHEETS.SYS_CONFIG, headers: ["setting_group", "setting_key", "setting_value", "description"] }
  ];

  try {
    schema.forEach(s => {
      let sheet = ss.getSheetByName(s.name) || ss.insertSheet(s.name);
      sheet.getRange(1, 1, 1, s.headers.length).setValues([s.headers]).setFontWeight("bold").setBackground("#f8fafc");
      sheet.setFrozenRows(1);
      
      // Seed Default Config Data (ถ้ายังไม่มีข้อมูล)
      if (s.name === CONFIG.SHEETS.SYS_CONFIG && sheet.getLastRow() < 2) {
        const defaults = [
          // Core Competencies
          ["Training_Category", "Digital", "Digital & Tech", "ทักษะด้านดิจิทัลและเทคโนโลยี"],
          ["Training_Category", "Leadership", "Leadership & Management", "ทักษะความเป็นผู้นำและการจัดการ"],
          ["Training_Category", "SoftSkill", "Soft Skills", "ทักษะทางสังคมและการสื่อสาร"],
          ["Training_Category", "Functional", "Functional/Technical", "ทักษะเฉพาะสายงาน"],
          ["Training_Category", "Legal", "Legal & Justice", "กฎหมายและกระบวนการยุติธรรม"],
          
          // Extended Competencies (New Request)
          ["Training_Category", "Language", "Foreign Languages", "ภาษาต่างประเทศ"],
          ["Training_Category", "Finance", "Finance & Procurement", "การเงิน บัญชี และพัสดุ"],
          ["Training_Category", "Sustainability", "Energy & Environment", "พลังงานและสิ่งแวดล้อม (ESG)"],
          ["Training_Category", "Safety", "Occupational Health & Safety", "ความปลอดภัยและอาชีวอนามัย"],
          
          // Skill Levels
          ["Skill_Level", "1", "Beginner", "ระดับเริ่มต้น"],
          ["Skill_Level", "2", "Intermediate", "ระดับกลาง"],
          ["Skill_Level", "3", "Advanced", "ระดับสูง"],
          ["Skill_Level", "4", "Expert", "ผู้เชี่ยวชาญ"],
          
          // System Links
          ["External_Link", "Assets", "https://assets.tijthailand.org/login", "ลิงก์ระบบพัสดุ"]
        ];
        sheet.getRange(2, 1, defaults.length, 4).setValues(defaults);
      }
    });

    // Add Current User as Admin
    const currentUser = Session.getActiveUser().getEmail();
    const adminSheet = ss.getSheetByName(CONFIG.SHEETS.ADMINS);
    const adminData = adminSheet.getDataRange().getValues().flat();
    if (!adminData.includes(currentUser)) adminSheet.appendRow([currentUser]);

    if(ui) ui.alert('✅ System Initialized Successfully!');
  } catch (e) {
    const msg = 'Setup Error: ' + e.toString();
    if(ui) ui.alert('❌ ' + msg); else console.error(msg);
  }
}

/**
 * 2. CORE FUNCTIONS & DATA ENGINE
 */
function doGet(e) {
  // Security Check for Web App Access
  const userEmail = Session.getActiveUser().getEmail();
  const isAdminUser = isAdmin(userEmail);
  const isTIJUser = userEmail.endsWith('@tijthailand.org');

  if (!isAdminUser && !isTIJUser) {
    return HtmlService.createHtmlOutput('<div style="font-family:sans-serif;text-align:center;padding:50px;"><h2>Access Denied</h2><p>Restricted to TIJ Personnel only.</p></div>')
        .setTitle('TIJ HCM HUB');
  }

  return HtmlService.createTemplateFromFile('Index').evaluate()
      .setTitle('TIJ HCM HUB')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function getInitialData() {
  const userEmail = Session.getActiveUser().getEmail();
  try {
    const employees = fetchAllEmployeeData();
    const apps = getAppMetadata();
    const systemConfig = fetchSystemConfig();
    
    return {
      status: "success", 
      employees: recursiveSanitize(employees), 
      apps: apps, 
      systemConfig: systemConfig,
      currentUserEmail: userEmail, 
      isAdmin: isAdmin(userEmail)
    };
  } catch (e) { return { status: "error", message: e.toString() }; }
}

function fetchAllEmployeeData() {
  const ss = getSpreadsheet();
  const master = getSheetData(ss.getSheetByName(CONFIG.SHEETS.MASTER));
  const perms = getSheetData(ss.getSheetByName(CONFIG.SHEETS.PERMS));
  const edu = getSheetData(ss.getSheetByName(CONFIG.SHEETS.EDU));
  const train = getSheetData(ss.getSheetByName(CONFIG.SHEETS.TRAIN));
  const skills = getSheetData(ss.getSheetByName(CONFIG.SHEETS.SKILLS));
  
  const permSheet = ss.getSheetByName(CONFIG.SHEETS.PERMS);
  const permHeaders = permSheet.getLastColumn() > 1 ? permSheet.getRange(1, 2, 1, permSheet.getLastColumn()-1).getValues()[0] : [];

  return master.map(emp => {
    const id = emp.emp_id;
    const p = perms.find(x => x.emp_id === id) || {};
    const roles = {};
    permHeaders.forEach(h => roles[h] = p[h] || "None");
    return { 
      ...emp, roles, 
      education: edu.filter(x => x.emp_id === id),
      training: train.filter(x => x.emp_id === id),
      skills: skills.filter(x => x.emp_id === id)
    };
  });
}

function saveEmployee(data) {
  const sessionEmail = Session.getActiveUser().getEmail();
  const isAdminUser = isAdmin(sessionEmail);
  
  // Security: Check ownership
  if (!isAdminUser && sessionEmail !== data.email) {
    throw new Error("Unauthorized: Cannot edit other user's data.");
  }

  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    const ss = getSpreadsheet();
    const sheet = ss.getSheetByName(CONFIG.SHEETS.MASTER);
    const headers = sheet.getDataRange().getValues()[0];
    const rawData = sheet.getDataRange().getValues();
    
    let rowIndex = -1;
    for (let i = 1; i < rawData.length; i++) {
      if (rawData[i][headers.indexOf("emp_id")] === data.emp_id) { rowIndex = i + 1; break; }
    }

    // Security: Lock critical fields if not Admin
    if (!isAdminUser && rowIndex > 0) {
      const current = sheet.getRange(rowIndex, 1, 1, headers.length).getValues()[0];
      data.emp_id = current[headers.indexOf("emp_id")];
      data.status = current[headers.indexOf("status")];
      data.email = current[headers.indexOf("email")];
    }

    const row = headers.map(h => (h === "updated_at") ? new Date() : (data[h] || ""));
    
    if (rowIndex > 0) sheet.getRange(rowIndex, 1, 1, headers.length).setValues([row]);
    else if (isAdminUser) sheet.appendRow(row); // Only Admin creates new

    // Update Related Data
    if (isAdminUser) updatePermissions(ss.getSheetByName(CONFIG.SHEETS.PERMS), data);
    
    if (isAdminUser || sessionEmail === data.email) {
      updateSubTable(ss.getSheetByName(CONFIG.SHEETS.EDU), data.emp_id, data.education, ["emp_id", "degree", "major", "university", "year_graduated"]);
      updateSubTable(ss.getSheetByName(CONFIG.SHEETS.TRAIN), data.emp_id, data.training, ["emp_id", "course_name", "organizer", "category", "hours", "cost", "date"]);
      updateSubTable(ss.getSheetByName(CONFIG.SHEETS.SKILLS), data.emp_id, data.skills, ["emp_id", "skill_name", "level"]);
    }
    
    logAction(sessionEmail, rowIndex > 0 ? "UPDATE" : "CREATE", data.emp_id);
    return { status: "success" };
  } catch (e) { return { status: "error", message: e.toString() }; }
  finally { lock.releaseLock(); }
}

/**
 * 3. ANALYTICS ENGINE
 */
function refreshAnalyticsViews() {
  const ss = getSpreadsheet(); // Use robust getter
  let ui; try { ui = SpreadsheetApp.getUi(); } catch(e) {}

  if (!ss) {
    const msg = "Error: Could not access Spreadsheet. Please check permissions.";
    if (ui) ui.alert(msg); else console.error(msg);
    return;
  }

  const masterData = getSheetData(ss.getSheetByName(CONFIG.SHEETS.MASTER));
  const trainData = getSheetData(ss.getSheetByName(CONFIG.SHEETS.TRAIN));
  const skillData = getSheetData(ss.getSheetByName(CONFIG.SHEETS.SKILLS));

  const empMap = {};
  masterData.forEach(emp => {
    empMap[emp.emp_id] = { name: emp.name_th, dept: emp.dept_th, status: emp.status };
  });

  const trainReport = trainData.map(t => {
    const emp = empMap[t.emp_id] || { name: 'Unknown', dept: '-', status: 'Unknown' };
    return [t.emp_id, emp.name, emp.dept, emp.status, t.course_name, t.category, t.hours, t.cost || 0, t.date, t.organizer];
  });
  
  updateReportSheet(ss, CONFIG.SHEETS.RPT_TRAIN, ["Emp ID", "Name", "Dept", "Status", "Course", "Category", "Hours", "Cost", "Year", "Organizer"], trainReport);

  const skillReport = skillData.map(s => {
    const emp = empMap[s.emp_id] || { name: 'Unknown', dept: '-', status: 'Unknown' };
    return [s.emp_id, emp.name, emp.dept, emp.status, s.skill_name, s.level];
  });

  updateReportSheet(ss, CONFIG.SHEETS.RPT_SKILLS, ["Emp ID", "Name", "Dept", "Status", "Skill", "Level"], skillReport);

  if(ui) ui.alert(`✅ Analytics Updated!\nTraining Records: ${trainReport.length}\nSkills Records: ${skillReport.length}`);
}

// --- HELPER FUNCTIONS ---

function updateSubTable(sheet, empId, items, headers) {
  if (!sheet) return;
  const data = sheet.getDataRange().getValues();
  // Delete old rows for this employee
  for (let i = data.length - 1; i >= 1; i--) {
    if (data[i][0] === empId) sheet.deleteRow(i + 1);
  }
  // Insert new rows
  if (items && items.length > 0) {
    const newRows = items.map(item => headers.map(h => h === "emp_id" ? empId : (item[h] || "")));
    sheet.getRange(sheet.getLastRow() + 1, 1, newRows.length, headers.length).setValues(newRows);
  }
}

function updatePermissions(sheet, data) {
  const headers = sheet.getDataRange().getValues()[0];
  const rows = sheet.getDataRange().getValues();
  let rIdx = -1;
  for (let i = 1; i < rows.length; i++) if (rows[i][0] === data.emp_id) { rIdx = i + 1; break; }
  const row = headers.map(h => (h === "emp_id") ? data.emp_id : (data.roles[h] || "None"));
  if (rIdx > 0) sheet.getRange(rIdx, 1, 1, headers.length).setValues([row]);
  else sheet.appendRow(row);
}

function fetchSystemConfig() {
  const ss = getSpreadsheet();
  const sheet = ss.getSheetByName(CONFIG.SHEETS.SYS_CONFIG);
  if (!sheet || sheet.getLastRow() < 2) return {};
  const data = getSheetData(sheet);
  const config = {};
  data.forEach(row => {
    const group = row.setting_group;
    if (!config[group]) config[group] = [];
    config[group].push({ key: row.setting_key, value: row.setting_value });
  });
  return config;
}

function updateReportSheet(ss, sheetName, headers, data) {
  if (!ss) return;
  let sheet = ss.getSheetByName(sheetName);
  if (sheet) sheet.clear(); else sheet = ss.insertSheet(sheetName);
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight("bold").setBackground("#ffe0b2").setFontColor("#e65100");
  if (data.length > 0) sheet.getRange(2, 1, data.length, data[0].length).setValues(data);
}

function getSpreadsheet() {
  try { return SpreadsheetApp.getActiveSpreadsheet(); } 
  catch (e) { return SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID); }
}

function getSheetData(sheet) {
  if (!sheet || sheet.getLastRow() < 2) return [];
  const vals = sheet.getDataRange().getValues();
  const headers = vals[0];
  return vals.slice(1).map(row => {
    let obj = {};
    headers.forEach((h, i) => obj[h] = row[i]);
    return obj;
  });
}

function getAppMetadata() {
  const ss = getSpreadsheet();
  const sheet = ss.getSheetByName(CONFIG.SHEETS.PERMS);
  if (!sheet || sheet.getLastColumn() < 2) return [];
  return sheet.getRange(1, 2, 1, sheet.getLastColumn() - 1).getValues()[0];
}

function isAdmin(email) {
  const ss = getSpreadsheet();
  const sheet = ss.getSheetByName(CONFIG.SHEETS.ADMINS);
  if (!sheet || sheet.getLastRow() < 2) return false;
  return sheet.getDataRange().getValues().flat().includes(email);
}

function recursiveSanitize(data) {
  if (data instanceof Date) return data.toLocaleString('th-TH');
  if (Array.isArray(data)) return data.map(recursiveSanitize);
  if (typeof data === 'object' && data !== null) {
    const res = {};
    for (const key in data) res[key] = recursiveSanitize(data[key]);
    return res;
  }
  return data === undefined || data === null ? "" : data;
}

function logAction(admin, action, targetId) {
  const ss = getSpreadsheet();
  const sheet = ss.getSheetByName(CONFIG.SHEETS.LOGS);
  if (sheet) sheet.appendRow([new Date(), admin, action, targetId]);
}

function showWebAppUrl() {
  let ui; try { ui = SpreadsheetApp.getUi(); } catch(e) {}
  const url = ScriptApp.getService().getUrl();
  const html = `<div style="font-family:sans-serif;padding:20px;"><p>HCM Console:</p><input type="text" value="${url}" style="width:100%;padding:10px;" readonly></div>`;
  if(ui) ui.showModalDialog(HtmlService.createHtmlOutput(html).setWidth(400).setHeight(200), 'HCM HUB');
}

function handleApiRequest(params) {
  const { email, apiKey } = params;
  if (apiKey !== CONFIG.DEFAULT_API_KEY) return ContentService.createTextOutput(JSON.stringify({status: "error", message: "Invalid API Key"})).setMimeType(ContentService.MimeType.JSON);
  const data = fetchAllEmployeeData();
  const user = data.find(u => u.email === email);
  if (!user || user.status === "Resigned") return ContentService.createTextOutput(JSON.stringify({status: "error", message: "User not found"})).setMimeType(ContentService.MimeType.JSON);
  return ContentService.createTextOutput(JSON.stringify({status: "success", data: recursiveSanitize(user)})).setMimeType(ContentService.MimeType.JSON);
}
