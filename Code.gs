// ==================== إعدادات التطبيق ====================
const SHEET_ID = "1-MaVGVL02fAshtXiCVqf6I5PXG_qbxzY3XFh0DvGsaM";
const VERSION = "2.5.0";
const CACHE_DURATION = 600; // 10 minutes in seconds

// أسماء الشيتات
const USERS_SHEET = "Users";
const PENDING_SHEET = "Pending_Users";
const INVENTORY_SHEET = "Inventory";
const EMPLOYEES_SHEET = "Employees";
const ASSIGNMENTS_SHEET = "Assignments";
const TRANSACTIONS_SHEET = "Transactions";
const CATEGORIES_SHEET = "Categories";
const AUDIT_LOG_SHEET = "Audit_Log";
const NOTIFICATIONS_SHEET = "Notifications";
const SIM_CARDS_SHEET = "SIM_Cards";
const TEMP_CUSTODY_SHEET = "Temp_Custody";
const DOCUMENTS_SHEET = "Documents";
const BRANCHES_SHEET = "Branches";
const CACHE_SHEET = "Cache";

// ==================== Cache Service Helpers ====================
/**
 * Get cached data or execute function and cache result
 * @param {string} key - Cache key
 * @param {function} fetchFn - Function to fetch data if not cached
 * @param {number} ttl - Time to live in seconds (default: CACHE_DURATION)
 * @returns {any} - Cached or fresh data
 */
function getCachedOrFetch(key, fetchFn, ttl) {
  ttl = ttl || CACHE_DURATION;
  const cache = CacheService.getScriptCache();
  
  try {
    const cached = cache.get(key);
    if (cached) {
      return JSON.parse(cached);
    }
  } catch (e) {
    console.log('Cache read error:', e.message);
  }
  
  const data = fetchFn();
  
  try {
    // CacheService has 100KB limit per item
    const jsonData = JSON.stringify(data);
    if (jsonData.length < 100000) {
      cache.put(key, jsonData, ttl);
    }
  } catch (e) {
    console.log('Cache write error:', e.message);
  }
  
  return data;
}

/**
 * Invalidate cache for specific key or all keys matching a pattern
 * @param {string} key - Cache key to invalidate
 */
function invalidateCache(key) {
  const cache = CacheService.getScriptCache();
  cache.remove(key);
}

/**
 * Invalidate multiple cache keys
 * @param {string[]} keys - Array of cache keys to invalidate
 */
function invalidateCacheKeys(keys) {
  const cache = CacheService.getScriptCache();
  cache.removeAll(keys);
}

// Cache keys constants
const CACHE_KEYS = {
  CATEGORIES: 'categories',
  INVENTORY: 'inventory',
  EMPLOYEES: 'employees',
  BRANCHES: 'branches',
  SIM_CARDS: 'simcards',
  DASHBOARD_STATS: 'dashboard_stats'
};

// ==================== Web App Entry ====================
function doGet() {
  buildMissingSheets();
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('IT Asset Manager - نظام إدارة العُهد')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// ==================== Helper Functions ====================
function getDB() {
  try {
    return SpreadsheetApp.openById(SHEET_ID);
  } catch (e) {
    throw new Error("لا يمكن الوصول للشيت. تأكد من SHEET_ID");
  }
}

function generateId() {
  return Utilities.getUuid();
}

function hashPassword(password, salt) {
  if (!password) return "";
  salt = salt || generateSalt();
  const raw = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    password + salt,
    Utilities.Charset.UTF_8
  );
  return raw.map(byte => ('0' + (byte & 0xFF).toString(16)).slice(-2)).join('');
}

function generateSalt() {
  // استخدام UUID عشوائي + timestamp لإنشاء salt قوي
  return "SALT_" + Utilities.getUuid() + "_" + new Date().getTime();
}

function sanitizeText(text) {
  if (typeof text !== 'string') return text;
  return text.replace(/&/g, "&amp;")
             .replace(/</g, "&lt;")
             .replace(/>/g, "&gt;")
             .replace(/"/g, "&quot;")
             .replace(/'/g, "&#039;")
             .trim();
}

function validateEmail(email) {
  const regex = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;
  return regex.test(String(email).toLowerCase());
}

function validatePhoneNumber(phone) {
  const digits = String(phone).replace(/[^0-9]/g, '');
  return digits.length >= 10 && digits.length <= 13;
}

function formatDate(date) {
  if (!date) return "";
  const d = new Date(date);
  return Utilities.formatDate(d, Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm");
}

function formatDateOnly(date) {
  if (!date) return "";
  const d = new Date(date);
  return Utilities.formatDate(d, Session.getScriptTimeZone(), "yyyy-MM-dd");
}

function logAudit(action, userEmail, details, itemId) {
  try {
    const ss = getDB();
    let sheet = ss.getSheetByName(AUDIT_LOG_SHEET);
    if (!sheet) {
      sheet = ss.insertSheet(AUDIT_LOG_SHEET);
      sheet.appendRow(["Timestamp", "User Email", "Action", "Item ID", "Details"]);
    }
    sheet.appendRow([new Date(), userEmail, action, itemId || '', details]);
  } catch (e) {
    console.error("Audit log error:", e);
  }
}

// ==================== Authorization Helper ====================
function isAdmin(userEmail) {
  try {
    if (!userEmail) return false;
    const cleanEmail = String(userEmail).toLowerCase().trim();
    const ss = getDB();
    const sheet = ss.getSheetByName(USERS_SHEET);
    const data = sheet.getDataRange().getValues();
    
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]).toLowerCase().trim() === cleanEmail) {
        const role = String(data[i][2] || "").trim();
        return role === "Admin";
      }
    }
    return false;
  } catch (e) {
    console.error("isAdmin error:", e);
    return false;
  }
}

// ==================== Build Missing Sheets ====================
function buildMissingSheets() {
  const ss = getDB();
  
  const ensureSheet = (name, headers) => {
    let sheet = ss.getSheetByName(name);
    if (!sheet) {
      sheet = ss.insertSheet(name);
      sheet.appendRow(headers);
      sheet.getRange(1, 1, 1, headers.length)
           .setBackground("#0E2A63")
           .setFontColor("#FFFFFF")
           .setFontWeight("bold");
      sheet.setFrozenRows(1);
    }
    return sheet;
  };

  // Users
  ensureSheet(USERS_SHEET, ["Email", "Name", "Role", "PasswordHash", "Salt", "CreatedAt", "Status"]);
  
  // Pending Users
  ensureSheet(PENDING_SHEET, ["Timestamp", "Name", "Email", "Requested Role", "PasswordHash", "Salt", "Status"]);
  
  // Inventory
  ensureSheet(INVENTORY_SHEET, ["ItemID", "Name", "Category", "Brand", "Model", "SerialPrefix", "TotalQty", "AvailableQty", "MinQty", "Notes", "CreatedAt", "CreatedBy"]);
  
  // Employees
  ensureSheet(EMPLOYEES_SHEET, ["EmpID", "Name", "NationalID", "Email", "Phone", "Department", "Position", "JoinDate", "Status", "CreatedAt", "CreatedBy"]);
  
  // Assignments
  ensureSheet(ASSIGNMENTS_SHEET, ["AssignID", "EmpID", "ItemID", "ItemName", "Quantity", "SerialNumbers", "AssignDate", "ReturnDate", "DueDate", "Status", "Notes", "AssignedBy", "HasMouse", "MouseSigned", "ConditionPhotos", "CustodyFormURL", "SignedFormURL"]);
  
  // Transactions
  ensureSheet(TRANSACTIONS_SHEET, ["TxID", "Type", "ItemID", "EmpID", "Quantity", "Date", "Notes", "PerformedBy"]);
  
  // Categories
  ensureSheet(CATEGORIES_SHEET, ["CatID", "Name", "Icon", "Color", "CreatedAt"]);
  
  // Notifications
  ensureSheet(NOTIFICATIONS_SHEET, ["NotifID", "Timestamp", "ToEmail", "Title", "Message", "IsRead", "Type"]);
  
  // Audit Log
  ensureSheet(AUDIT_LOG_SHEET, ["Timestamp", "User Email", "Action", "Item ID", "Details"]);
  
  // SIM Cards
  ensureSheet(SIM_CARDS_SHEET, ["SimID", "SimNumber", "Operator", "SerialNumber", "Status", "EmpID", "AssignDate", "Notes", "CreatedAt", "LineStatus", "BranchID"]);
  
  // Temp Custody
  ensureSheet(TEMP_CUSTODY_SHEET, ["TempID", "AssignID", "EmpID", "DueDate", "ExtendedDate", "AlertSent", "Returned", "Notes", "CreatedAt"]);
  
  // Documents
  ensureSheet(DOCUMENTS_SHEET, ["DocID", "Type", "RelatedID", "FileName", "FileURL", "UploadedAt", "UploadedBy"]);
  
  // Branches
  ensureSheet(BRANCHES_SHEET, ["BranchID", "Name", "Location", "Phone", "Manager", "Status", "CreatedAt", "CreatedBy"]);
  
  initDefaultBranch();
  initTeamsSheet();
  initDefaultCategories();
  initDefaultAdmin();
}

function initDefaultCategories() {
  const ss = getDB();
  const sheet = ss.getSheetByName(CATEGORIES_SHEET);
  const data = sheet.getDataRange().getValues();
  
  if (data.length <= 1) {
    const defaultCats = [
      { name: "لابتوب", icon: "fa-laptop", color: "#3B82F6" },
      { name: "كمبيوتر", icon: "fa-desktop", color: "#8B5CF6" },
      { name: "موبايل", icon: "fa-mobile-screen", color: "#10B981" },
      { name: "شاشة", icon: "fa-display", color: "#F59E0B" },
      { name: "طابعة", icon: "fa-print", color: "#EF4444" },
      { name: "ماوس", icon: "fa-mouse", color: "#6366F1" },
      { name: "أكسسوارات", icon: "fa-keyboard", color: "#14B8A6" }
    ];
    defaultCats.forEach(cat => {
      sheet.appendRow([generateId(), cat.name, cat.icon, cat.color, new Date()]);
    });
  }
}

function initDefaultAdmin() {
  const ss = getDB();
  const sheet = ss.getSheetByName(USERS_SHEET);
  const data = sheet.getDataRange().getValues();
  
  if (data.length <= 1) {
    const salt = "IT_ERP_SALT_2025";
    const hash = hashPassword("admin123", salt);
    sheet.appendRow(["admin@company.com", "مدير النظام", "Admin", hash, salt, new Date(), "Active"]);
  }
}

function initDefaultBranch() {
  const ss = getDB();
  const sheet = ss.getSheetByName(BRANCHES_SHEET);
  const data = sheet.getDataRange().getValues();
  
  if (data.length <= 1) {
    sheet.appendRow([generateId(), "الفرع الرئيسي", "القاهرة", "", "", "Active", new Date(), "system"]);
  }
}

// ==================== Auto-detect Operator ====================
function detectOperator(phoneNumber) {
  if (!phoneNumber) return "غير محدد";
  const cleaned = String(phoneNumber).replace(/[^0-9]/g, '');
  
  // Egyptian operators
  if (cleaned.startsWith('010')) return 'فودافون';
  if (cleaned.startsWith('011')) return 'اتصالات';
  if (cleaned.startsWith('012')) return 'أورانج';
  if (cleaned.startsWith('015')) return 'وي';
  
  // Saudi operators
  if (cleaned.startsWith('050') || cleaned.startsWith('053') || cleaned.startsWith('054') || cleaned.startsWith('055') || cleaned.startsWith('056') || cleaned.startsWith('057') || cleaned.startsWith('058') || cleaned.startsWith('059')) return 'STC';
  if (cleaned.startsWith('051') || cleaned.startsWith('052')) return 'موبايلي';
  if (cleaned.startsWith('056') || cleaned.startsWith('057') || cleaned.startsWith('058') || cleaned.startsWith('059')) return 'زين';
  
  return "غير محدد";
}

// ==================== Branch Management ====================
function getBranches() {
  try {
    const ss = getDB();
    const sheet = ss.getSheetByName(BRANCHES_SHEET);
    const data = sheet.getDataRange().getValues();
    
    const branches = [];
    for (let i = 1; i < data.length; i++) {
      branches.push({
        id: data[i][0],
        name: data[i][1],
        location: data[i][2],
        phone: data[i][3],
        manager: data[i][4],
        status: data[i][5],
        createdAt: formatDate(data[i][6]),
        createdBy: data[i][7],
        rowIdx: i + 1
      });
    }
    return branches;
  } catch (e) {
    return { error: e.message };
  }
}

function addBranch(branchData, userEmail) {
  try {
    if (!userEmail || !isAdmin(userEmail)) {
      return { error: "غير مصرح. يتطلب صلاحيات مدير." };
    }
    // التحقق من المدخلات
    if (!branchData.name || branchData.name.length < 2) {
      return { error: "اسم الفرع لا يمكن أن يكون أقل من حرفين" };
    }
    if (branchData.phone && !validatePhoneNumber(branchData.phone)) {
      return { error: "رقم الهاتف يجب أن يكون 10-13 أرقام" };
    }
    
    const ss = getDB();
    const sheet = ss.getSheetByName(BRANCHES_SHEET);
    const branchId = generateId();
    
    sheet.appendRow([
      branchId,
      sanitizeText(branchData.name),
      sanitizeText(branchData.location || ""),
      sanitizeText(branchData.phone || ""),
      sanitizeText(branchData.manager || ""),
      "Active",
      new Date(),
      userEmail
    ]);
    
    logAudit("ADD_BRANCH", userEmail, "إضافة فرع: " + branchData.name, branchId);
    return { success: true, branchId: branchId };
  } catch (e) {
    return { error: e.message };
  }
}

function updateBranch(rowIdx, branchData, userEmail) {
  try {
    if (!userEmail || !isAdmin(userEmail)) {
      return { error: "غير مصرح. يتطلب صلاحيات مدير." };
    }
    // التحقق من المدخلات
    if (!branchData.name || branchData.name.length < 2) {
      return { error: "اسم الفرع لا يمكن أن يكون أقل من حرفين" };
    }
    if (branchData.phone && !validatePhoneNumber(branchData.phone)) {
      return { error: "رقم الهاتف يجب أن يكون 10-13 أرقام" };
    }
    
    const ss = getDB();
    const sheet = ss.getSheetByName(BRANCHES_SHEET);
    
    sheet.getRange(rowIdx, 2).setValue(sanitizeText(branchData.name));
    sheet.getRange(rowIdx, 3).setValue(sanitizeText(branchData.location || ""));
    sheet.getRange(rowIdx, 4).setValue(sanitizeText(branchData.phone || ""));
    sheet.getRange(rowIdx, 5).setValue(sanitizeText(branchData.manager || ""));
    sheet.getRange(rowIdx, 6).setValue(branchData.status || "Active");
    const branchId = sheet.getRange(rowIdx, 1).getValue();
    
    logAudit("UPDATE_BRANCH", userEmail, "تعديل فرع: " + branchData.name, branchId);
    return { success: true };
  } catch (e) {
    return { error: e.message };
  }
}

function deleteBranch(rowIdx, userEmail) {
  try {
    if (!userEmail || !isAdmin(userEmail)) {
      return { error: "غير مصرح. يتطلب صلاحيات مدير." };
    }
    const ss = getDB();
    const sheet = ss.getSheetByName(BRANCHES_SHEET);
    const branchId = sheet.getRange(rowIdx, 1).getValue();
    const name = sheet.getRange(rowIdx, 2).getValue();
    sheet.deleteRow(rowIdx);
    logAudit("DELETE_BRANCH", userEmail, "حذف فرع: " + name, branchId);
    return { success: true };
  } catch (e) {
    return { error: e.message };
  }
}

// دالة لإعادة تعيين كلمة مرور المدير - شغلها مرة واحدة من المحرر
function resetAdminPassword() {
  const ss = getDB();
  const sheet = ss.getSheetByName(USERS_SHEET);
  const data = sheet.getDataRange().getValues();
  
  const salt = "IT_ERP_SALT_2025";
  const newHash = hashPassword("admin123", salt);
  
  // البحث عن المدير وتحديث كلمة المرور
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]).toLowerCase().trim() === "admin@company.com") {
      sheet.getRange(i + 1, 4).setValue(newHash); // تحديث الهاش
      sheet.getRange(i + 1, 5).setValue(salt);    // تحديث السولت
      sheet.getRange(i + 1, 7).setValue("Active"); // تأكيد الحالة
      return "تم إعادة تعيين كلمة المرور بنجاح! كلمة المرور الجديدة: admin123";
    }
  }
  
  // إذا لم يوجد حساب المدير، أنشئه
  sheet.appendRow(["admin@company.com", "مدير النظام", "Admin", newHash, salt, new Date(), "Active"]);
  return "تم إنشاء حساب المدير! البريد: admin@company.com | كلمة المرور: admin123";
}

// ==================== Authentication ====================
function loginUser(email, password) {
  try {
    buildMissingSheets();
    const cleanEmail = String(email).toLowerCase().trim();
    const ss = getDB();
    const sheet = ss.getSheetByName(USERS_SHEET);
    const data = sheet.getDataRange().getValues();
    
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]).toLowerCase().trim() === cleanEmail) {
        const storedHash = String(data[i][3] || "").trim();
        const salt = String(data[i][4] || "IT_ERP_SALT_2025").trim();
        const status = String(data[i][6] || "Active").trim();
        
        if (status !== "Active") {
          return { error: "الحساب موقوف. تواصل مع المدير." };
        }
        
        const inputHash = hashPassword(password, salt);
        
        if (inputHash !== storedHash && password !== storedHash) {
          return { error: "كلمة المرور غير صحيحة." };
        }
        
        if (password === storedHash) {
          sheet.getRange(i + 1, 4).setValue(inputHash);
        }
        
        logAudit("LOGIN", cleanEmail, "تسجيل دخول ناجح", "");
        
        return {
          success: true,
          email: cleanEmail,
          name: data[i][1],
          role: data[i][2]
        };
      }
    }
    return { error: "البريد الإلكتروني غير مسجل." };
  } catch (e) {
    return { error: e.message };
  }
}

function registerUser(name, email, role, password) {
  try {
    buildMissingSheets();
    
    // التحقق من صيغة البريد
    if (!validateEmail(email)) {
      return { error: "صيغة البريد الإلكتروني غير صحيحة" };
    }
    
    const cleanEmail = String(email).toLowerCase().trim();
    const safeName = sanitizeText(name);
    const ss = getDB();
    
    const usersSheet = ss.getSheetByName(USERS_SHEET);
    const usersData = usersSheet.getDataRange().getValues();
    
    for (let i = 1; i < usersData.length; i++) {
      if (String(usersData[i][0]).toLowerCase().trim() === cleanEmail) {
        return { error: "البريد الإلكتروني مسجل بالفعل." };
      }
    }
    
    const pendingSheet = ss.getSheetByName(PENDING_SHEET);
    const pendingData = pendingSheet.getDataRange().getValues();
    
    for (let i = 1; i < pendingData.length; i++) {
      if (String(pendingData[i][2]).toLowerCase().trim() === cleanEmail && pendingData[i][6] === "Pending") {
        return { error: "لديك طلب قيد المراجعة بالفعل." };
      }
    }
    
    const salt = "IT_ERP_SALT_" + new Date().getTime();
    const hash = hashPassword(password, salt);
    
    pendingSheet.appendRow([new Date(), safeName, cleanEmail, role, hash, salt, "Pending"]);
    logAudit("REGISTER_REQUEST", cleanEmail, "طلب تسجيل جديد: " + role, cleanEmail);
    
    return { success: "تم إرسال طلبك للمراجعة. سيتم إخطارك عند الموافقة." };
  } catch (e) {
    return { error: e.message };
  }
}

// ==================== Pending Requests ====================
function getPendingRequests() {
  try {
    const ss = getDB();
    const sheet = ss.getSheetByName(PENDING_SHEET);
    const data = sheet.getDataRange().getValues();
    
    let requests = [];
    for (let i = 1; i < data.length; i++) {
      if (data[i][6] === "Pending") {
        requests.push({
          rowIdx: i + 1,
          date: formatDate(data[i][0]),
          name: data[i][1],
          email: data[i][2],
          role: data[i][3]
        });
      }
    }
    return requests;
  } catch (e) {
    return { error: e.message };
  }
}

function processRequest(rowIdx, action, adminEmail) {
  try {
    if (!adminEmail || !isAdmin(adminEmail)) {
      return { error: "غير مصرح. يتطلب صلاحيات مدير." };
    }
    const ss = getDB();
    const pendingSheet = ss.getSheetByName(PENDING_SHEET);
    const row = pendingSheet.getRange(rowIdx, 1, 1, 7).getValues()[0];
    
    const name = row[1];
    const email = row[2];
    const role = row[3];
    const hash = row[4];
    const salt = row[5];
    
    if (action === "Accept") {
      const usersSheet = ss.getSheetByName(USERS_SHEET);
      usersSheet.appendRow([email, name, role, hash, salt, new Date(), "Active"]);
      pendingSheet.getRange(rowIdx, 7).setValue("Accepted");
      addNotification(email, "تم قبول طلبك", "مرحباً " + name + "! تم قبول طلب انضمامك. يمكنك الآن تسجيل الدخول.", "success");
      logAudit("ACCEPT_USER", adminEmail, "قبول: " + email + " كـ " + role, email);
      return { success: "تم قبول الطلب بنجاح" };
    } else if (action === "Reject") {
      pendingSheet.getRange(rowIdx, 7).setValue("Rejected");
      logAudit("REJECT_USER", adminEmail, "رفض: " + email, email);
      return { success: "تم رفض الطلب" };
    }
    return { error: "إجراء غير صالح" };
  } catch (e) {
    return { error: e.message };
  }
}

// ==================== Users Management ====================
function getSystemUsers() {
  try {
    const ss = getDB();
    const sheet = ss.getSheetByName(USERS_SHEET);
    const data = sheet.getDataRange().getValues();
    
    let users = [];
    for (let i = 1; i < data.length; i++) {
      users.push({
        rowIdx: i + 1,
        email: data[i][0],
        name: data[i][1],
        role: data[i][2],
        createdAt: formatDate(data[i][5]),
        status: data[i][6] || "Active"
      });
    }
    return users;
  } catch (e) {
    return { error: e.message };
  }
}

function deleteUser(rowIdx, adminEmail) {
  try {
    if (!adminEmail || !isAdmin(adminEmail)) {
      return { error: "غير مصرح. يتطلب صلاحيات مدير." };
    }
    const ss = getDB();
    const sheet = ss.getSheetByName(USERS_SHEET);
    const email = sheet.getRange(rowIdx, 1).getValue();
    sheet.deleteRow(rowIdx);
    logAudit("DELETE_USER", adminEmail, "حذف: " + email, email);
    return { success: "تم الحذف بنجاح" };
  } catch (e) {
    return { error: e.message };
  }
}

// ==================== Categories ====================
function getCategories() {
  return getCachedOrFetch(CACHE_KEYS.CATEGORIES, () => {
    try {
      const ss = getDB();
      const sheet = ss.getSheetByName(CATEGORIES_SHEET);
      const data = sheet.getDataRange().getValues();
      
      let categories = [];
      for (let i = 1; i < data.length; i++) {
        categories.push({
          id: data[i][0],
          name: data[i][1],
          icon: data[i][2],
          color: data[i][3],
          rowIdx: i + 1
        });
      }
      return categories;
    } catch (e) {
      return [];
    }
  });
}

function addCategory(name, icon, color, userEmail) {
  try {
    if (!userEmail || !isAdmin(userEmail)) {
      return { error: "غير مصرح. يتطلب صلاحيات مدير." };
    }
    const ss = getDB();
    const sheet = ss.getSheetByName(CATEGORIES_SHEET);
    const id = generateId();
    sheet.appendRow([id, sanitizeText(name), icon, color, new Date()]);
    logAudit("ADD_CATEGORY", userEmail, "إضافة فئة: " + name, id);
    
    // Invalidate categories cache
    invalidateCache(CACHE_KEYS.CATEGORIES);
    
    return { success: "تمت الإضافة", id: id };
  } catch (e) {
    return { error: e.message };
  }
}

function deleteCategory(rowIdx, userEmail) {
  try {
    if (!userEmail || !isAdmin(userEmail)) {
      return { error: "غير مصرح. يتطلب صلاحيات مدير." };
    }
    const ss = getDB();
    const sheet = ss.getSheetByName(CATEGORIES_SHEET);
    const catId = sheet.getRange(rowIdx, 1).getValue();
    const name = sheet.getRange(rowIdx, 2).getValue();
    sheet.deleteRow(rowIdx);
    logAudit("DELETE_CATEGORY", userEmail, "حذف فئة: " + name, catId);
    
    // Invalidate categories cache
    invalidateCache(CACHE_KEYS.CATEGORIES);
    
    return { success: "تم الحذف" };
  } catch (e) {
    return { error: e.message };
  }
}

// ==================== Inventory ====================
function getInventory() {
  try {
    const ss = getDB();
    const sheet = ss.getSheetByName(INVENTORY_SHEET);
    const data = sheet.getDataRange().getValues();
    
    const categories = getCategories();
    const catMap = {};
    categories.forEach(c => { catMap[c.id] = c; });
    
    let items = [];
    for (let i = 1; i < data.length; i++) {
      const catId = data[i][2];
      const cat = catMap[catId] || { name: "غير محدد", icon: "fa-box", color: "#6B7280" };
      
      items.push({
        id: data[i][0],
        name: data[i][1],
        categoryId: catId,
        categoryName: cat.name,
        categoryIcon: cat.icon,
        categoryColor: cat.color,
        brand: data[i][3] || "",
        model: data[i][4] || "",
        serialPrefix: data[i][5] || "",
        totalQty: Number(data[i][6]) || 0,
        availableQty: Number(data[i][7]) || 0,
        minQty: Number(data[i][8]) || 0,
        notes: data[i][9] || "",
        createdAt: formatDate(data[i][10]),
        createdBy: data[i][11],
        rowIdx: i + 1
      });
    }
    return items;
  } catch (e) {
    return { error: e.message };
  }
}

function addInventoryItem(itemData, userEmail) {
  try {
    if (!userEmail || !isAdmin(userEmail)) {
      return { error: "غير مصرح. يتطلب صلاحيات مدير." };
    }
    const ss = getDB();
    const sheet = ss.getSheetByName(INVENTORY_SHEET);
    const id = generateId();
    const qty = Number(itemData.totalQty) || 0;
    
    sheet.appendRow([
      id,
      sanitizeText(itemData.name),
      itemData.categoryId,
      sanitizeText(itemData.brand || ""),
      sanitizeText(itemData.model || ""),
      sanitizeText(itemData.serialPrefix || ""),
      qty,
      qty,
      Number(itemData.minQty) || 0,
      sanitizeText(itemData.notes || ""),
      new Date(),
      userEmail
    ]);
    
    addTransaction("ADD_STOCK", id, "", qty, "إضافة صنف جديد", userEmail);
    logAudit("ADD_INVENTORY", userEmail, "إضافة صنف: " + itemData.name, id);
    
    return { success: "تمت الإضافة بنجاح", id: id };
  } catch (e) {
    return { error: e.message };
  }
}

function updateInventoryItem(rowIdx, itemData, userEmail) {
  try {
    if (!userEmail || !isAdmin(userEmail)) {
      return { error: "غير مصرح. يتطلب صلاحيات مدير." };
    }
    const ss = getDB();
    const sheet = ss.getSheetByName(INVENTORY_SHEET);
    
    const oldData = sheet.getRange(rowIdx, 1, 1, 12).getValues()[0];
    const itemId = oldData[0];
    const oldTotal = Number(oldData[6]) || 0;
    const oldAvailable = Number(oldData[7]) || 0;
    const newTotal = Number(itemData.totalQty) || 0;
    
    const assignedQty = oldTotal - oldAvailable;
    const newAvailable = Math.max(0, newTotal - assignedQty);
    
    sheet.getRange(rowIdx, 2).setValue(sanitizeText(itemData.name));
    sheet.getRange(rowIdx, 3).setValue(itemData.categoryId);
    sheet.getRange(rowIdx, 4).setValue(sanitizeText(itemData.brand || ""));
    sheet.getRange(rowIdx, 5).setValue(sanitizeText(itemData.model || ""));
    sheet.getRange(rowIdx, 6).setValue(sanitizeText(itemData.serialPrefix || ""));
    sheet.getRange(rowIdx, 7).setValue(newTotal);
    sheet.getRange(rowIdx, 8).setValue(newAvailable);
    sheet.getRange(rowIdx, 9).setValue(Number(itemData.minQty) || 0);
    sheet.getRange(rowIdx, 10).setValue(sanitizeText(itemData.notes || ""));
    
    if (newTotal !== oldTotal) {
      const diff = newTotal - oldTotal;
      addTransaction(diff > 0 ? "ADD_STOCK" : "REMOVE_STOCK", itemId, "", Math.abs(diff), "تعديل الكمية", userEmail);
    }
    
    logAudit("UPDATE_INVENTORY", userEmail, "تعديل صنف: " + itemData.name, itemId);
    return { success: "تم التحديث بنجاح" };
  } catch (e) {
    return { error: e.message };
  }
}

function deleteInventoryItem(rowIdx, userEmail) {
  try {
    const ss = getDB();
    const sheet = ss.getSheetByName(INVENTORY_SHEET);
    
    const data = sheet.getRange(rowIdx, 1, 1, 8).getValues()[0];
    const itemId = data[0];
    const name = data[1];
    const availableQty = Number(data[7]) || 0;
    const totalQty = Number(data[6]) || 0;
    
    if (availableQty < totalQty) {
      return { error: "لا يمكن حذف صنف عليه عُهد. استرجع العُهد أولاً." };
    }
    
    sheet.deleteRow(rowIdx);
    logAudit("DELETE_INVENTORY", userEmail, "حذف صنف: " + name, itemId);
    return { success: "تم الحذف بنجاح" };
  } catch (e) {
    return { error: e.message };
  }
}

function getInventoryItemDetails(itemId) {
  try {
    const ss = getDB();
    const invSheet = ss.getSheetByName(INVENTORY_SHEET);
    const invData = invSheet.getDataRange().getValues();
    let item = null;
    
    for (let i = 1; i < invData.length; i++) {
      if (invData[i][0] === itemId) {
        item = {
          id: invData[i][0],
          name: invData[i][1],
          categoryId: invData[i][2],
          brand: invData[i][3],
          model: invData[i][4],
          totalQty: Number(invData[i][6]) || 0,
          availableQty: Number(invData[i][7]) || 0,
          rowIdx: i + 1
        };
        break;
      }
    }
    
    if (!item) return { error: "الصنف غير موجود" };
    
    const assignSheet = ss.getSheetByName(ASSIGNMENTS_SHEET);
    const assignData = assignSheet.getDataRange().getValues();
    const empSheet = ss.getSheetByName(EMPLOYEES_SHEET);
    const empData = empSheet.getDataRange().getValues();
    
    const empMap = {};
    for (let i = 1; i < empData.length; i++) {
      empMap[empData[i][0]] = { name: empData[i][1], department: empData[i][5] };
    }
    
    let holders = [];
    for (let i = 1; i < assignData.length; i++) {
      if (assignData[i][2] === itemId && assignData[i][9] === "Active") {
        const empId = assignData[i][1];
        const emp = empMap[empId] || { name: "غير معروف", department: "" };
        holders.push({
          empId: empId,
          empName: emp.name,
          department: emp.department,
          quantity: Number(assignData[i][4]) || 1,
          serialNumber: assignData[i][5],
          assignDate: formatDate(assignData[i][6])
        });
      }
    }
    
    const txSheet = ss.getSheetByName(TRANSACTIONS_SHEET);
    const txData = txSheet.getDataRange().getValues();
    let transactions = [];
    
    for (let i = 1; i < txData.length; i++) {
      if (txData[i][2] === itemId) {
        transactions.push({
          type: txData[i][1],
          quantity: Number(txData[i][4]) || 0,
          date: formatDate(txData[i][5]),
          notes: txData[i][6],
          by: txData[i][7]
        });
      }
    }
    
    return {
      item: item,
      holders: holders,
      transactions: transactions.reverse().slice(0, 20)
    };
  } catch (e) {
    return { error: e.message };
  }
}

// ==================== Employees ====================
function getEmployees() {
  try {
    const ss = getDB();
    const sheet = ss.getSheetByName(EMPLOYEES_SHEET);
    const data = sheet.getDataRange().getValues();
    
    const assignSheet = ss.getSheetByName(ASSIGNMENTS_SHEET);
    const assignData = assignSheet.getDataRange().getValues();
    
    const empAssignments = {};
    for (let i = 1; i < assignData.length; i++) {
      if (assignData[i][9] === "Active") {
        const empId = assignData[i][1];
        if (!empAssignments[empId]) empAssignments[empId] = 0;
        empAssignments[empId] += Number(assignData[i][4]) || 1;
      }
    }
    
    let employees = [];
    for (let i = 1; i < data.length; i++) {
      const empId = data[i][0];
      employees.push({
        id: empId,
        name: data[i][1],
        nationalId: data[i][2] || "",
        email: data[i][3] || "",
        phone: data[i][4] || "",
        department: data[i][5] || "",
        position: data[i][6] || "",
        title: data[i][6] || "",
        joinDate: formatDateOnly(data[i][7]),
        status: data[i][8] || "Active",
        createdAt: formatDate(data[i][9]),
        createdBy: data[i][10],
        address: data[i][11] || "",
        teamId: data[i][12] || "",
        assignmentsCount: empAssignments[empId] || 0,
        rowIdx: i + 1
      });
    }
    return employees;
  } catch (e) {
    return { error: e.message };
  }
}

function addEmployee(empData, userEmail) {
  try {
    // التحقق من صحة البيانات
    if (!empData.email || !validateEmail(empData.email)) {
      return { error: "صيغة البريد الإلكتروني غير صحيحة" };
    }
    if (!empData.phone || !validatePhoneNumber(empData.phone)) {
      return { error: "رقم الهاتف يجب أن يكون 10-13 أرقام" };
    }
    
    const ss = getDB();
    const sheet = ss.getSheetByName(EMPLOYEES_SHEET);
    const id = generateId();
    
    sheet.appendRow([
      id,
      sanitizeText(empData.name),
      sanitizeText(empData.nationalId || ""),
      sanitizeText(empData.email || ""),
      sanitizeText(empData.phone || ""),
      sanitizeText(empData.department || ""),
      sanitizeText(empData.position || ""),
      empData.joinDate ? new Date(empData.joinDate) : new Date(),
      "Active",
      new Date(),
      userEmail
    ]);
    
    logAudit("ADD_EMPLOYEE", userEmail, "إضافة موظف: " + empData.name, id);
    return { success: "تمت الإضافة بنجاح", id: id };
  } catch (e) {
    return { error: e.message };
  }
}

function updateEmployee(rowIdx, empData, userEmail) {
  try {
    if (!userEmail || !isAdmin(userEmail)) {
      return { error: "غير مصرح. يتطلب صلاحيات مدير." };
    }
    
    // Input validation
    if (empData.email && !validateEmail(empData.email)) {
      return { error: "صيغة البريد الإلكتروني غير صحيحة" };
    }
    if (empData.phone && !validatePhoneNumber(empData.phone)) {
      return { error: "رقم الهاتف يجب أن يكون 10-13 أرقام" };
    }
    if (!empData.name || empData.name.trim().length < 2) {
      return { error: "اسم الموظف يجب أن يكون 2 حرف على الأقل" };
    }
    
    const ss = getDB();
    const sheet = ss.getSheetByName(EMPLOYEES_SHEET);
    const empId = sheet.getRange(rowIdx, 1).getValue();
    
    sheet.getRange(rowIdx, 2).setValue(sanitizeText(empData.name));
    sheet.getRange(rowIdx, 3).setValue(sanitizeText(empData.nationalId || ""));
    sheet.getRange(rowIdx, 4).setValue(sanitizeText(empData.email || ""));
    sheet.getRange(rowIdx, 5).setValue(sanitizeText(empData.phone || ""));
    sheet.getRange(rowIdx, 6).setValue(sanitizeText(empData.department || ""));
    sheet.getRange(rowIdx, 7).setValue(sanitizeText(empData.position || ""));
    sheet.getRange(rowIdx, 8).setValue(empData.joinDate ? new Date(empData.joinDate) : "");
    sheet.getRange(rowIdx, 9).setValue(empData.status || "Active");
    
    logAudit("UPDATE_EMPLOYEE", userEmail, "تعديل موظف: " + empData.name, empId);
    return { success: "تم التحديث بنجاح" };
  } catch (e) {
    return { error: e.message };
  }
}

function deleteEmployee(rowIdx, userEmail) {
  try {
    if (!userEmail || !isAdmin(userEmail)) {
      return { error: "غير مصرح. يتطلب صلاحيات مدير." };
    }
    const ss = getDB();
    const empSheet = ss.getSheetByName(EMPLOYEES_SHEET);
    
    const empData = empSheet.getRange(rowIdx, 1, 1, 2).getValues()[0];
    const empId = empData[0];
    const empName = empData[1];
    
    const result = returnAllEmployeeAssignments(empId, userEmail);
    if (result.error) return result;
    
    empSheet.deleteRow(rowIdx);
    logAudit("DELETE_EMPLOYEE", userEmail, "حذف موظف: " + empName + " (تم استرجاع " + result.returned + " عُهدة)", empId);
    
    return { success: "تم حذف الموظف واسترجاع " + result.returned + " عُهدة" };
  } catch (e) {
    return { error: e.message };
  }
}

function markAsNotReturnedAndLeft(empId, userEmail) {
  try {
    const ss = getDB();
    const assignSheet = ss.getSheetByName(ASSIGNMENTS_SHEET);
    const empSheet = ss.getSheetByName(EMPLOYEES_SHEET);
    const assignData = assignSheet.getDataRange().getValues();
    const empData = empSheet.getDataRange().getValues();
    
    let empName = "";
    let empRow = -1;
    
    for (let i = 1; i < empData.length; i++) {
      if (empData[i][0] === empId) {
        empName = empData[i][1];
        empRow = i + 1;
        empSheet.getRange(empRow, 9).setValue("Left - Not Returned");
        break;
      }
    }
    
    let count = 0;
    for (let i = 1; i < assignData.length; i++) {
      if (assignData[i][1] === empId && assignData[i][9] === "Active") {
        assignSheet.getRange(i + 1, 10).setValue("Not Returned - Left");
        count++;
      }
    }
    
    addNotification("admin@company.com", "موظف غادر دون تسليم", "الموظف " + empName + " غادر الشركة ولم يسلم " + count + " عُهدة", "warning");
    logAudit("MARK_NOT_RETURNED", userEmail, empName + " - " + count + " عُهدة", empId);
    
    return { success: true, count: count };
  } catch (e) {
    return { error: e.message };
  }
}

function getEmployeeDetails(empId) {
  try {
    const ss = getDB();
    const empSheet = ss.getSheetByName(EMPLOYEES_SHEET);
    const empData = empSheet.getDataRange().getValues();
    let employee = null;
    
    for (let i = 1; i < empData.length; i++) {
      if (empData[i][0] === empId) {
        employee = {
          id: empData[i][0],
          name: empData[i][1],
          nationalId: empData[i][2] || "",
          email: empData[i][3] || "",
          phone: empData[i][4] || "",
          department: empData[i][5] || "",
          position: empData[i][6] || "",
          joinDate: formatDateOnly(empData[i][7]),
          status: empData[i][8],
          rowIdx: i + 1
        };
        break;
      }
    }
    
    if (!employee) return { error: "الموظف غير موجود" };
    
    const assignSheet = ss.getSheetByName(ASSIGNMENTS_SHEET);
    const assignData = assignSheet.getDataRange().getValues();
    const invSheet = ss.getSheetByName(INVENTORY_SHEET);
    const invData = invSheet.getDataRange().getValues();
    
    const itemMap = {};
    for (let i = 1; i < invData.length; i++) {
      itemMap[invData[i][0]] = { name: invData[i][1], brand: invData[i][3], model: invData[i][4] };
    }
    
    let assignments = [];
    for (let i = 1; i < assignData.length; i++) {
      if (assignData[i][1] === empId && assignData[i][9] === "Active") {
        const itemId = assignData[i][2];
        const item = itemMap[itemId] || { name: assignData[i][3] || "غير معروف", brand: "", model: "" };
        assignments.push({
          assignId: assignData[i][0],
          itemId: itemId,
          itemName: item.name,
          brand: item.brand,
          model: item.model,
          quantity: Number(assignData[i][4]) || 1,
          serialNumber: assignData[i][5] || "",
          assignDate: formatDate(assignData[i][6]),
          dueDate: assignData[i][8] ? formatDateOnly(assignData[i][8]) : "",
          notes: assignData[i][10] || "",
          hasMouse: assignData[i][12] || false,
          rowIdx: i + 1
        });
      }
    }
    
    // Get SIM cards
    const simSheet = ss.getSheetByName(SIM_CARDS_SHEET);
    const simData = simSheet.getDataRange().getValues();
    let simCards = [];
    
    for (let i = 1; i < simData.length; i++) {
      if (simData[i][5] === empId) {
        simCards.push({
          id: simData[i][0],
          simNumber: simData[i][1],
          operator: simData[i][2],
          serialNumber: simData[i][3],
          assignDate: formatDate(simData[i][6])
        });
      }
    }
    
    const txSheet = ss.getSheetByName(TRANSACTIONS_SHEET);
    const txData = txSheet.getDataRange().getValues();
    let transactions = [];
    
    for (let i = 1; i < txData.length; i++) {
      if (txData[i][3] === empId) {
        const itemId = txData[i][2];
        const item = itemMap[itemId] || { name: "غير معروف" };
        transactions.push({
          type: txData[i][1],
          itemName: item.name,
          quantity: Number(txData[i][4]) || 0,
          date: formatDate(txData[i][5]),
          notes: txData[i][6],
          by: txData[i][7]
        });
      }
    }
    
    return {
      employee: employee,
      assignments: assignments,
      simCards: simCards,
      transactions: transactions.reverse().slice(0, 20)
    };
  } catch (e) {
    return { error: e.message };
  }
}

// ==================== Assignments ====================
function assignAsset(empId, itemId, quantity, serialNumber, notes, dueDate, userEmail) {
  try {
    if (!userEmail || !isAdmin(userEmail)) {
      return { error: "غير مصرح. يتطلب صلاحيات مدير." };
    }
    
    if (!empId || empId.length === 0) {
      return { error: "يجب تحديد الموظف" };
    }
    if (!itemId || itemId.length === 0) {
      return { error: "يجب تحديد الصنف" };
    }
    
    const ss = getDB();
    quantity = Number(quantity) || 1;
    
    if (quantity <= 0) {
      return { error: "الكمية يجب أن تكون أكبر من 0" };
    }
    
    const invSheet = ss.getSheetByName(INVENTORY_SHEET);
    const invData = invSheet.getDataRange().getValues();
    let itemRowIdx = -1;
    let itemName = "";
    let availableQty = 0;
    
    for (let i = 1; i < invData.length; i++) {
      if (invData[i][0] === itemId) {
        itemRowIdx = i + 1;
        itemName = invData[i][1];
        availableQty = Number(invData[i][7]) || 0;
        break;
      }
    }
    
    if (itemRowIdx === -1) return { error: "الصنف غير موجود" };
    if (availableQty < quantity) return { error: "الكمية المتاحة (" + availableQty + ") غير كافية" };
    
    const empSheet = ss.getSheetByName(EMPLOYEES_SHEET);
    const empData = empSheet.getDataRange().getValues();
    let empName = "";
    
    for (let i = 1; i < empData.length; i++) {
      if (empData[i][0] === empId) {
        empName = empData[i][1];
        break;
      }
    }
    
    const assignSheet = ss.getSheetByName(ASSIGNMENTS_SHEET);
    const assignId = generateId();
    
    assignSheet.appendRow([
      assignId,
      empId,
      itemId,
      itemName,
      quantity,
      sanitizeText(serialNumber || ""),
      new Date(),
      "",
      dueDate ? new Date(dueDate) : "",
      "Active",
      sanitizeText(notes || ""),
      userEmail,
      false,
      false,
      "",
      "",
      ""
    ]);
    
    invSheet.getRange(itemRowIdx, 8).setValue(availableQty - quantity);
    
    // Create temp custody if due date
    if (dueDate) {
      createTempCustody(assignId, empId, dueDate, notes, userEmail);
    }
    
    addTransaction("ASSIGN", itemId, empId, quantity, "تسليم إلى " + empName, userEmail);
    logAudit("ASSIGN_ASSET", userEmail, "تسليم " + quantity + " × " + itemName + " إلى " + empName, assignId);
    
    return { success: "تم التسليم بنجاح", assignId: assignId };
  } catch (e) {
    return { error: e.message };
  }
}

function returnAsset(assignId, notes, userEmail) {
  try {
    if (!userEmail || !isAdmin(userEmail)) {
      return { error: "غير مصرح. يتطلب صلاحيات مدير." };
    }
    
    if (!assignId || assignId.length === 0) {
      return { error: "يجب تحديد العُهدة" };
    }
    
    const ss = getDB();
    const assignSheet = ss.getSheetByName(ASSIGNMENTS_SHEET);
    const assignData = assignSheet.getDataRange().getValues();
    
    let assignRowIdx = -1;
    let assignment = null;
    
    for (let i = 1; i < assignData.length; i++) {
      if (assignData[i][0] === assignId) {
        assignRowIdx = i + 1;
        assignment = assignData[i];
        break;
      }
    }
    
    if (!assignment) return { error: "العُهدة غير موجودة" };
    if (assignment[9] !== "Active") return { error: "هذه العُهدة مُرجعة بالفعل" };
    
    const empId = assignment[1];
    const itemId = assignment[2];
    const quantity = Number(assignment[4]) || 1;
    
    const invSheet = ss.getSheetByName(INVENTORY_SHEET);
    const invData = invSheet.getDataRange().getValues();
    let itemRowIdx = -1;
    let itemName = "";
    let availableQty = 0;
    
    for (let i = 1; i < invData.length; i++) {
      if (invData[i][0] === itemId) {
        itemRowIdx = i + 1;
        itemName = invData[i][1];
        availableQty = Number(invData[i][7]) || 0;
        break;
      }
    }
    
    const empSheet = ss.getSheetByName(EMPLOYEES_SHEET);
    const empData = empSheet.getDataRange().getValues();
    let empName = "";
    
    for (let i = 1; i < empData.length; i++) {
      if (empData[i][0] === empId) {
        empName = empData[i][1];
        break;
      }
    }
    
    assignSheet.getRange(assignRowIdx, 8).setValue(new Date());
    assignSheet.getRange(assignRowIdx, 10).setValue("Returned");
    if (notes) {
      const oldNotes = assignment[10] || "";
      assignSheet.getRange(assignRowIdx, 11).setValue(oldNotes + " | استرجاع: " + sanitizeText(notes));
    }
    
    if (itemRowIdx !== -1) {
      invSheet.getRange(itemRowIdx, 8).setValue(availableQty + quantity);
    }
    
    addTransaction("RETURN", itemId, empId, quantity, "استرجاع من " + empName, userEmail);
    logAudit("RETURN_ASSET", userEmail, "استرجاع " + quantity + " × " + itemName + " من " + empName, assignId);
    
    return { success: "تم الاسترجاع بنجاح" };
  } catch (e) {
    return { error: e.message };
  }
}

function returnAllEmployeeAssignments(empId, userEmail) {
  try {
    const ss = getDB();
    const assignSheet = ss.getSheetByName(ASSIGNMENTS_SHEET);
    const assignData = assignSheet.getDataRange().getValues();
    
    let returned = 0;
    
    for (let i = assignData.length - 1; i >= 1; i--) {
      if (assignData[i][1] === empId && assignData[i][9] === "Active") {
        const result = returnAsset(assignData[i][0], "استرجاع تلقائي - حذف الموظف", userEmail);
        if (result.success) returned++;
      }
    }
    
    return { success: true, returned: returned };
  } catch (e) {
    return { error: e.message };
  }
}

function getActiveAssignments() {
  try {
    const ss = getDB();
    const assignSheet = ss.getSheetByName(ASSIGNMENTS_SHEET);
    const assignData = assignSheet.getDataRange().getValues();
    
    const invSheet = ss.getSheetByName(INVENTORY_SHEET);
    const invData = invSheet.getDataRange().getValues();
    const empSheet = ss.getSheetByName(EMPLOYEES_SHEET);
    const empData = empSheet.getDataRange().getValues();
    
    const itemMap = {};
    for (let i = 1; i < invData.length; i++) {
      itemMap[invData[i][0]] = { name: invData[i][1], brand: invData[i][3] };
    }
    
    const empMap = {};
    for (let i = 1; i < empData.length; i++) {
      empMap[empData[i][0]] = { name: empData[i][1], department: empData[i][5] };
    }
    
    let assignments = [];
    for (let i = 1; i < assignData.length; i++) {
      if (assignData[i][9] === "Active") {
        const itemId = assignData[i][2];
        const empId = assignData[i][1];
        const item = itemMap[itemId] || { name: assignData[i][3] || "غير معروف", brand: "" };
        const emp = empMap[empId] || { name: "غير معروف", department: "" };
        
        assignments.push({
          assignId: assignData[i][0],
          empId: empId,
          empName: emp.name,
          empDepartment: emp.department,
          itemId: itemId,
          itemName: item.name,
          itemBrand: item.brand,
          quantity: Number(assignData[i][4]) || 1,
          serialNumber: assignData[i][5] || "",
          assignDate: formatDate(assignData[i][6]),
          dueDate: assignData[i][8] ? formatDateOnly(assignData[i][8]) : "",
          notes: assignData[i][10] || "",
          assignedBy: assignData[i][11],
          rowIdx: i + 1
        });
      }
    }
    
    return assignments;
  } catch (e) {
    return { error: e.message };
  }
}

// ==================== Transactions ====================
function addTransaction(type, itemId, empId, quantity, notes, userEmail) {
  try {
    const ss = getDB();
    const sheet = ss.getSheetByName(TRANSACTIONS_SHEET);
    const txId = generateId();
    
    sheet.appendRow([
      txId,
      type,
      itemId,
      empId,
      quantity,
      new Date(),
      sanitizeText(notes || ""),
      userEmail
    ]);
    
    return { success: true, txId: txId };
  } catch (e) {
    return { error: e.message };
  }
}

function getTransactions(limit) {
  try {
    limit = limit || 100;
    const ss = getDB();
    const txSheet = ss.getSheetByName(TRANSACTIONS_SHEET);
    const txData = txSheet.getDataRange().getValues();
    
    const invSheet = ss.getSheetByName(INVENTORY_SHEET);
    const invData = invSheet.getDataRange().getValues();
    const empSheet = ss.getSheetByName(EMPLOYEES_SHEET);
    const empData = empSheet.getDataRange().getValues();
    
    const itemMap = {};
    for (let i = 1; i < invData.length; i++) {
      itemMap[invData[i][0]] = invData[i][1];
    }
    
    const empMap = {};
    for (let i = 1; i < empData.length; i++) {
      empMap[empData[i][0]] = empData[i][1];
    }
    
    let transactions = [];
    for (let i = 1; i < txData.length; i++) {
      transactions.push({
        id: txData[i][0],
        type: txData[i][1],
        itemId: txData[i][2],
        itemName: itemMap[txData[i][2]] || "غير معروف",
        empId: txData[i][3],
        empName: empMap[txData[i][3]] || "",
        quantity: Number(txData[i][4]) || 0,
        date: formatDate(txData[i][5]),
        notes: txData[i][6],
        by: txData[i][7]
      });
    }
    
    return transactions.reverse().slice(0, limit);
  } catch (e) {
    return { error: e.message };
  }
}

// ==================== SIM Cards ====================
function addSimCard(simNumber, operator, serialNumber, notes, userEmail, lineStatus, branchId) {
  try {
    if (!userEmail || !isAdmin(userEmail)) {
      return { error: "غير مصرح. يتطلب صلاحيات مدير." };
    }
    const ss = getDB();
    const sheet = ss.getSheetByName(SIM_CARDS_SHEET);
    const simId = generateId();
    
    // Auto-detect operator if not provided
    const detectedOperator = operator || detectOperator(simNumber);
    
    sheet.appendRow([
      simId,
      sanitizeText(simNumber),
      sanitizeText(detectedOperator),
      sanitizeText(serialNumber),
      "Available",
      "",
      "",
      sanitizeText(notes || ""),
      new Date(),
      lineStatus || "مفتوح",
      branchId || ""
    ]);
    
    logAudit("ADD_SIM", userEmail, "إضافة خط: " + simNumber + " (" + detectedOperator + ")", simId);
    return { success: true, simId: simId, operator: detectedOperator };
  } catch (e) {
    return { error: e.message };
  }
}

function updateSimStatus(simId, newStatus, userEmail) {
  try {
    if (!userEmail || !isAdmin(userEmail)) {
      return { error: "غير مصرح. يتطلب صلاحيات مدير." };
    }
    const ss = getDB();
    const sheet = ss.getSheetByName(SIM_CARDS_SHEET);
    const data = sheet.getDataRange().getValues();
    
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === simId) {
        sheet.getRange(i + 1, 10).setValue(newStatus);
        logAudit("UPDATE_SIM_STATUS", userEmail, "تغيير حالة الخط إلى: " + newStatus, simId);
        return { success: true };
      }
    }
    return { error: "الخط غير موجود" };
  } catch (e) {
    return { error: e.message };
  }
}

function updateSimCard(simId, simData, userEmail) {
  try {
    if (!userEmail || !isAdmin(userEmail)) {
      return { error: "غير مصرح. يتطلب صلاحيات مدير." };
    }
    const ss = getDB();
    const sheet = ss.getSheetByName(SIM_CARDS_SHEET);
    const data = sheet.getDataRange().getValues();
    
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === simId) {
        sheet.getRange(i + 1, 2).setValue(sanitizeText(simData.simNumber));
        sheet.getRange(i + 1, 3).setValue(sanitizeText(simData.operator || detectOperator(simData.simNumber)));
        sheet.getRange(i + 1, 4).setValue(sanitizeText(simData.serialNumber || ""));
        sheet.getRange(i + 1, 8).setValue(sanitizeText(simData.notes || ""));
        if (simData.lineStatus) sheet.getRange(i + 1, 10).setValue(simData.lineStatus);
        if (simData.branchId) sheet.getRange(i + 1, 11).setValue(simData.branchId);
        logAudit("UPDATE_SIM", userEmail, "تعديل خط: " + simData.simNumber, simId);
        return { success: true };
      }
    }
    return { error: "الخط غير موجود" };
  } catch (e) {
    return { error: e.message };
  }
}

function getSimCards() {
  try {
    const ss = getDB();
    const sheet = ss.getSheetByName(SIM_CARDS_SHEET);
    const data = sheet.getDataRange().getValues();
    const empSheet = ss.getSheetByName(EMPLOYEES_SHEET);
    const empData = empSheet.getDataRange().getValues();
    
    const empMap = {};
    for (let i = 1; i < empData.length; i++) {
      empMap[empData[i][0]] = empData[i][1];
    }
    
    // Get branches
    const branches = getBranches();
    const branchMap = {};
    if (Array.isArray(branches)) {
      branches.forEach(b => { branchMap[b.id] = b.name; });
    }
    
    const simCards = [];
    for (let i = 1; i < data.length; i++) {
      simCards.push({
        id: data[i][0],
        simNumber: data[i][1],
        operator: data[i][2],
        serialNumber: data[i][3],
        simSerial: data[i][3],
        status: data[i][4],
        empId: data[i][5] || "",
        empName: empMap[data[i][5]] || "",
        assignDate: data[i][6] ? formatDate(data[i][6]) : "",
        notes: data[i][7] || "",
        createdAt: formatDate(data[i][8]),
        subscriberName: data[i][9] || "",
        expiryDate: data[i][10] ? formatDateOnly(data[i][10]) : "",
        lineStatus: data[i][11] || "مفتوح",
        branchId: data[i][12] || "",
        branchName: branchMap[data[i][12]] || "",
        rowIdx: i + 1
      });
    }
    
    return simCards;
  } catch (e) {
    return { error: e.message };
  }
}

function assignSimToEmployee(simId, empId, userEmail) {
  try {
    if (!userEmail || !isAdmin(userEmail)) {
      return { error: "غير مصرح. يتطلب صلاحيات مدير." };
    }
    
    if (!simId || simId.length === 0) {
      return { error: "يجب تحديد الخط" };
    }
    if (!empId || empId.length === 0) {
      return { error: "يجب تحديد الموظف" };
    }
    
    const ss = getDB();
    const simSheet = ss.getSheetByName(SIM_CARDS_SHEET);
    const simData = simSheet.getDataRange().getValues();
    
    let simRow = -1;
    let simNumber = "";
    
    for (let i = 1; i < simData.length; i++) {
      if (simData[i][0] === simId) {
        if (simData[i][4] !== "Available") {
          return { error: "الخط مُسلم بالفعل!" };
        }
        simRow = i + 1;
        simNumber = simData[i][1];
        break;
      }
    }
    
    if (simRow === -1) return { error: "الخط غير موجود!" };
    
    simSheet.getRange(simRow, 5).setValue("Assigned");
    simSheet.getRange(simRow, 6).setValue(empId);
    simSheet.getRange(simRow, 7).setValue(new Date());
    
    logAudit("ASSIGN_SIM", userEmail, "تسليم خط " + simNumber, empId);
    return { success: true };
  } catch (e) {
    return { error: e.message };
  }
}

function returnSimFromEmployee(simId, userEmail) {
  try {
    if (!userEmail || !isAdmin(userEmail)) {
      return { error: "غير مصرح. يتطلب صلاحيات مدير." };
    }
    
    if (!simId || simId.length === 0) {
      return { error: "يجب تحديد الخط" };
    }
    
    const ss = getDB();
    const simSheet = ss.getSheetByName(SIM_CARDS_SHEET);
    const simData = simSheet.getDataRange().getValues();
    
    let simRow = -1;
    let simNumber = "";
    let empId = "";
    
    for (let i = 1; i < simData.length; i++) {
      if (simData[i][0] === simId) {
        if (simData[i][4] !== "Assigned") {
          return { error: "الخط غير مُسلم!" };
        }
        simRow = i + 1;
        simNumber = simData[i][1];
        empId = simData[i][5];
        break;
      }
    }
    
    if (simRow === -1) return { error: "الخط غير موجود!" };
    
    simSheet.getRange(simRow, 5).setValue("Available");
    simSheet.getRange(simRow, 6).setValue("");
    simSheet.getRange(simRow, 7).setValue("");
    
    logAudit("RETURN_SIM", userEmail, "استرجاع خط " + simNumber, empId);
    return { success: true };
  } catch (e) {
    return { error: e.message };
  }
}

function deleteSimCard(simId, userEmail) {
  try {
    if (!userEmail || !isAdmin(userEmail)) {
      return { error: "غير مصرح. يتطلب صلاحيات مدير." };
    }
    const ss = getDB();
    const sheet = ss.getSheetByName(SIM_CARDS_SHEET);
    const data = sheet.getDataRange().getValues();
    
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === simId) {
        if (data[i][4] === "Assigned") {
          return { error: "لا يمكن حذف خط مُسلم لموظف!" };
        }
        sheet.deleteRow(i + 1);
        logAudit("DELETE_SIM", userEmail, "حذف خط: " + data[i][1], simId);
        return { success: true };
      }
    }
    
    return { error: "الخط غير موجود!" };
  } catch (e) {
    return { error: e.message };
  }
}

// ==================== Temporary Custody ====================
function createTempCustody(assignId, empId, dueDate, notes, userEmail) {
  try {
    const ss = getDB();
    const sheet = ss.getSheetByName(TEMP_CUSTODY_SHEET);
    const tempId = generateId();
    
    sheet.appendRow([
      tempId,
      assignId,
      empId,
      new Date(dueDate),
      "",
      false,
      false,
      sanitizeText(notes || ""),
      new Date()
    ]);
    
    logAudit("CREATE_TEMP_CUSTODY", userEmail, "عُهدة مؤقتة حتى " + dueDate, assignId);
    return { success: true, tempId: tempId };
  } catch (e) {
    return { error: e.message };
  }
}

function getExpiredTempCustody() {
  try {
    const ss = getDB();
    const sheet = ss.getSheetByName(TEMP_CUSTODY_SHEET);
    const data = sheet.getDataRange().getValues();
    const now = new Date();
    
    let expired = [];
    
    for (let i = 1; i < data.length; i++) {
      if (data[i][6]) continue;
      
      const dueDate = new Date(data[i][3]);
      const extendedDate = data[i][4] ? new Date(data[i][4]) : null;
      const finalDue = extendedDate || dueDate;
      
      if (now >= finalDue) {
        expired.push({
          tempId: data[i][0],
          assignId: data[i][1],
          empId: data[i][2],
          dueDate: formatDate(finalDue),
          rowIdx: i + 1
        });
      }
    }
    
    return expired;
  } catch (e) {
    return [];
  }
}

function extendTempCustody(tempId, newDueDate, userEmail) {
  try {
    const ss = getDB();
    const sheet = ss.getSheetByName(TEMP_CUSTODY_SHEET);
    const data = sheet.getDataRange().getValues();
    
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === tempId) {
        sheet.getRange(i + 1, 5).setValue(new Date(newDueDate));
        sheet.getRange(i + 1, 6).setValue(false);
        logAudit("EXTEND_TEMP_CUSTODY", userEmail, "تمديد حتى " + newDueDate, tempId);
        return { success: true };
      }
    }
    
    return { error: "العُهدة غير موجودة!" };
  } catch (e) {
    return { error: e.message };
  }
}

// ==================== Notifications ====================
function addNotification(toEmail, title, message, type) {
  try {
    const ss = getDB();
    const sheet = ss.getSheetByName(NOTIFICATIONS_SHEET);
    const id = generateId();
    
    sheet.appendRow([
      id,
      new Date(),
      toEmail,
      sanitizeText(title),
      sanitizeText(message),
      false,
      type || "info"
    ]);
    
    return { success: true };
  } catch (e) {
    return { error: e.message };
  }
}

function getNotifications(email) {
  try {
    const ss = getDB();
    const sheet = ss.getSheetByName(NOTIFICATIONS_SHEET);
    const data = sheet.getDataRange().getValues();
    
    let notifications = [];
    for (let i = 1; i < data.length; i++) {
      if (data[i][2] === email || data[i][2] === "all") {
        notifications.push({
          id: data[i][0],
          date: formatDate(data[i][1]),
          title: data[i][3],
          message: data[i][4],
          isRead: data[i][5],
          type: data[i][6],
          rowIdx: i + 1
        });
      }
    }
    
    return notifications.reverse();
  } catch (e) {
    return [];
  }
}

// ==================== Dashboard Stats ====================
function getEnhancedDashboardStats() {
  try {
    const ss = getDB();
    
    const invSheet = ss.getSheetByName(INVENTORY_SHEET);
    const invData = invSheet.getDataRange().getValues();
    
    let totalItems = 0;
    let availableItems = 0;
    let lowStockCount = 0;
    const categoryStats = {};
    
    for (let i = 1; i < invData.length; i++) {
      const total = Number(invData[i][6]) || 0;
      const available = Number(invData[i][7]) || 0;
      const minQty = Number(invData[i][8]) || 0;
      const catId = invData[i][2];
      
      totalItems += total;
      availableItems += available;
      
      if (available <= minQty && minQty > 0) lowStockCount++;
      
      if (!categoryStats[catId]) categoryStats[catId] = 0;
      categoryStats[catId] += total;
    }
    
    const empSheet = ss.getSheetByName(EMPLOYEES_SHEET);
    const empData = empSheet.getDataRange().getValues();
    let activeEmployees = 0;
    
    for (let i = 1; i < empData.length; i++) {
      if (empData[i][8] === "Active") activeEmployees++;
    }
    
    const categories = getCategories();
    const catMap = {};
    categories.forEach(c => { catMap[c.id] = c.name; });
    
    const categoryData = [];
    Object.keys(categoryStats).forEach(catId => {
      categoryData.push({
        name: catMap[catId] || "غير محدد",
        count: categoryStats[catId]
      });
    });
    
    const assignSheet = ss.getSheetByName(ASSIGNMENTS_SHEET);
    const assignData = assignSheet.getDataRange().getValues();
    const empAssignments = {};
    
    for (let i = 1; i < assignData.length; i++) {
      if (assignData[i][9] === "Active") {
        const empId = assignData[i][1];
        if (!empAssignments[empId]) empAssignments[empId] = 0;
        empAssignments[empId] += Number(assignData[i][4]) || 1;
      }
    }
    
    const empMap = {};
    for (let i = 1; i < empData.length; i++) {
      empMap[empData[i][0]] = empData[i][1];
    }
    
    const topEmployees = Object.keys(empAssignments)
      .map(empId => ({ name: empMap[empId] || "غير معروف", count: empAssignments[empId] }))
      .sort((a, b) => b.count - a.count)
      .slice(0, 5);
    
    const simCards = getSimCards();
    const simStats = {
      total: simCards.length,
      available: simCards.filter(s => s.status === "Available").length,
      assigned: simCards.filter(s => s.status === "Assigned").length
    };
    
    const expired = getExpiredTempCustody();
    
    let notReturned = 0;
    for (let i = 1; i < assignData.length; i++) {
      if (assignData[i][9] === "Not Returned - Left") notReturned++;
    }
    
    const recentTx = getTransactions(5);
    
    return {
      totalItems: totalItems,
      availableItems: availableItems,
      assignedItems: totalItems - availableItems,
      activeEmployees: activeEmployees,
      lowStockCount: lowStockCount,
      categoryData: categoryData,
      topEmployees: topEmployees,
      simCards: simStats,
      expiredTempCustody: expired.length,
      notReturnedAndLeft: notReturned,
      recentTransactions: recentTx
    };
  } catch (e) {
    return { error: e.message };
  }
}

function getDashboardData() {
  try {
    const ss = getDB();
    const invSheet = ss.getSheetByName(INVENTORY_SHEET);
    const invData = invSheet.getDataRange().getValues();
    const empSheet = ss.getSheetByName(EMPLOYEES_SHEET);
    const empData = empSheet.getDataRange().getValues();
    const assignSheet = ss.getSheetByName(ASSIGNMENTS_SHEET);
    const assignData = assignSheet.getDataRange().getValues();
    const simSheet = ss.getSheetByName(SIM_CARDS_SHEET);
    const simData = simSheet.getDataRange().getValues();
    const txSheet = ss.getSheetByName(TRANSACTIONS_SHEET);
    const txData = txSheet.getDataRange().getValues();
    
    let availableLaptops = 0;
    let assignedLaptops = 0;
    let availablePhones = 0;
    let assignedPhones = 0;
    
    for (let i = 1; i < invData.length; i++) {
      const name = String(invData[i][1] || '').toLowerCase();
      const available = Number(invData[i][7]) || 0;
      const total = Number(invData[i][6]) || 0;
      const assigned = total - available;
      
      if (name.includes('laptop')) {
        availableLaptops += available;
        assignedLaptops += assigned;
      } else if (name.includes('phone') || name.includes('mobile')) {
        availablePhones += available;
        assignedPhones += assigned;
      }
    }
    
    let availableSims = 0;
    let assignedSims = 0;
    
    for (let i = 1; i < simData.length; i++) {
      if (simData[i][4] === 'Available') {
        availableSims++;
      } else if (simData[i][4] === 'Assigned') {
        assignedSims++;
      }
    }
    
    let totalEmployees = 0;
    let employeesWithDevices = 0;
    let employeesWithSims = 0;
    const empWithDevice = new Set();
    const empWithSim = new Set();
    
    for (let i = 1; i < empData.length; i++) {
      if (empData[i][8] === 'Active') {
        totalEmployees++;
      }
    }
    
    for (let i = 1; i < assignData.length; i++) {
      if (assignData[i][9] === 'Active') {
        empWithDevice.add(assignData[i][1]);
      }
    }
    
    for (let i = 1; i < simData.length; i++) {
      if (simData[i][4] === 'Assigned' && simData[i][5]) {
        empWithSim.add(simData[i][5]);
      }
    }
    
    employeesWithDevices = empWithDevice.size;
    employeesWithSims = empWithSim.size;
    
    const activities = [];
    for (let i = txData.length - 1; i >= 1 && activities.length < 10; i--) {
      const tx = txData[i];
      if (tx[0]) {
        activities.push({
          date: formatDate(tx[5]),
          type: tx[1],
          itemName: tx[3] || '',
          empName: '',
          notes: tx[6] || ''
        });
      }
    }
    
    return {
      devices: {
        laptops: { available: availableLaptops, assigned: assignedLaptops },
        phones: { available: availablePhones, assigned: assignedPhones }
      },
      simCards: {
        available: availableSims,
        assigned: assignedSims
      },
      employees: {
        total: totalEmployees,
        withDevices: employeesWithDevices,
        withSims: employeesWithSims
      },
      activities: activities
    };
  } catch (e) {
    return { error: e.message };
  }
}

function getInventorySilent() {
  return getInventory();
}

function getEmployeesSilent() {
  return getEmployees();
}

// ==================== Reports ====================
function getDepartmentReport() {
  try {
    const ss = getDB();
    const empSheet = ss.getSheetByName(EMPLOYEES_SHEET);
    const empData = empSheet.getDataRange().getValues();
    const assignSheet = ss.getSheetByName(ASSIGNMENTS_SHEET);
    const assignData = assignSheet.getDataRange().getValues();
    
    const empDept = {};
    for (let i = 1; i < empData.length; i++) {
      empDept[empData[i][0]] = empData[i][5];
    }
    
    const deptStats = {};
    for (let i = 1; i < assignData.length; i++) {
      if (assignData[i][9] === "Active") {
        const empId = assignData[i][1];
        const dept = empDept[empId] || "غير محدد";
        if (!deptStats[dept]) deptStats[dept] = 0;
        deptStats[dept] += Number(assignData[i][4]) || 1;
      }
    }
    
    return Object.keys(deptStats).map(d => ({
      department: d,
      count: deptStats[d]
    }));
  } catch (e) {
    return [];
  }
}

function getAdvancedReports() {
  try {
    const ss = getDB();
    
    // Get all data
    const invSheet = ss.getSheetByName(INVENTORY_SHEET);
    const invData = invSheet.getDataRange().getValues();
    const empSheet = ss.getSheetByName(EMPLOYEES_SHEET);
    const empData = empSheet.getDataRange().getValues();
    const assignSheet = ss.getSheetByName(ASSIGNMENTS_SHEET);
    const assignData = assignSheet.getDataRange().getValues();
    const simSheet = ss.getSheetByName(SIM_CARDS_SHEET);
    const simData = simSheet.getDataRange().getValues();
    const txSheet = ss.getSheetByName(TRANSACTIONS_SHEET);
    const txData = txSheet.getDataRange().getValues();
    
    // 1. Inventory Summary
    let totalInventoryValue = 0;
    let totalItems = 0;
    let availableItems = 0;
    let assignedItems = 0;
    const categoryBreakdown = {};
    const brandBreakdown = {};
    
    for (let i = 1; i < invData.length; i++) {
      const total = Number(invData[i][6]) || 0;
      const available = Number(invData[i][7]) || 0;
      const catId = invData[i][2];
      const brand = invData[i][3] || "غير محدد";
      
      totalItems += total;
      availableItems += available;
      assignedItems += (total - available);
      
      if (!categoryBreakdown[catId]) categoryBreakdown[catId] = { total: 0, available: 0 };
      categoryBreakdown[catId].total += total;
      categoryBreakdown[catId].available += available;
      
      if (!brandBreakdown[brand]) brandBreakdown[brand] = 0;
      brandBreakdown[brand] += total;
    }
    
    // 2. Employee Stats
    const activeEmployees = empData.filter((e, i) => i > 0 && e[8] === "Active").length;
    const leftNotReturned = empData.filter((e, i) => i > 0 && e[8] === "Left - Not Returned").length;
    
    // 3. Assignment Stats
    const activeAssignments = assignData.filter((a, i) => i > 0 && a[9] === "Active").length;
    const notReturnedAssignments = assignData.filter((a, i) => i > 0 && a[9] === "Not Returned - Left").length;
    const tempCustodyCount = assignData.filter((a, i) => i > 0 && a[9] === "Active" && a[8]).length;
    
    // 4. SIM Stats
    const totalSims = simData.length - 1;
    const availableSims = simData.filter((s, i) => i > 0 && s[4] === "Available").length;
    const assignedSims = totalSims - availableSims;
    const simByOperator = {};
    const simByStatus = {};
    
    for (let i = 1; i < simData.length; i++) {
      const op = simData[i][2] || "غير محدد";
      const status = simData[i][9] || "مفتوح";
      if (!simByOperator[op]) simByOperator[op] = 0;
      simByOperator[op]++;
      if (!simByStatus[status]) simByStatus[status] = 0;
      simByStatus[status]++;
    }
    
    // 5. Monthly Trends
    const monthlyTrends = {};
    for (let i = 1; i < txData.length; i++) {
      const date = txData[i][5];
      if (!date) continue;
      const month = Utilities.formatDate(new Date(date), Session.getScriptTimeZone(), "yyyy-MM");
      const type = txData[i][1];
      const qty = Number(txData[i][4]) || 0;
      
      if (!monthlyTrends[month]) monthlyTrends[month] = { assign: 0, return: 0 };
      if (type === "ASSIGN") monthlyTrends[month].assign += qty;
      else if (type === "RETURN") monthlyTrends[month].return += qty;
    }
    
    // 6. Top Holders
    const holderStats = {};
    for (let i = 1; i < assignData.length; i++) {
      if (assignData[i][9] === "Active") {
        const empId = assignData[i][1];
        if (!holderStats[empId]) holderStats[empId] = 0;
        holderStats[empId] += Number(assignData[i][4]) || 1;
      }
    }
    
    const empMap = {};
    for (let i = 1; i < empData.length; i++) {
      empMap[empData[i][0]] = { name: empData[i][1], dept: empData[i][5] };
    }
    
    const topHolders = Object.keys(holderStats)
      .map(id => ({ empId: id, name: empMap[id]?.name || "غير معروف", dept: empMap[id]?.dept || "", count: holderStats[id] }))
      .sort((a, b) => b.count - a.count)
      .slice(0, 10);
    
    return {
      inventory: {
        total: totalItems,
        available: availableItems,
        assigned: assignedItems,
        utilizationRate: totalItems > 0 ? ((assignedItems / totalItems) * 100).toFixed(1) : 0
      },
      employees: {
        active: activeEmployees,
        leftNotReturned: leftNotReturned
      },
      assignments: {
        active: activeAssignments,
        notReturned: notReturnedAssignments,
        temporary: tempCustodyCount
      },
      simCards: {
        total: totalSims,
        available: availableSims,
        assigned: assignedSims,
        byOperator: Object.keys(simByOperator).map(k => ({ name: k, count: simByOperator[k] })),
        byStatus: Object.keys(simByStatus).map(k => ({ name: k, count: simByStatus[k] }))
      },
      monthlyTrends: Object.keys(monthlyTrends).sort().map(m => ({
        month: m,
        assign: monthlyTrends[m].assign,
        return: monthlyTrends[m].return
      })),
      topHolders: topHolders,
      brandBreakdown: Object.keys(brandBreakdown).map(k => ({ name: k, count: brandBreakdown[k] }))
    };
  } catch (e) {
    return { error: e.message };
  }
}

// ==================== Quick Search for Assignment ====================
function searchForAssignment(searchTerm, type) {
  try {
    const term = (searchTerm || "").toLowerCase().trim();
    if (!term) return [];
    
    if (type === "employee") {
      const employees = getEmployees();
      if (employees.error) return [];
      return employees.filter(e => 
        e.status === "Active" && (
          e.name.toLowerCase().includes(term) ||
          (e.nationalId && e.nationalId.includes(term)) ||
          (e.department && e.department.toLowerCase().includes(term))
        )
      ).slice(0, 10);
    } else if (type === "item") {
      const inventory = getInventory();
      if (inventory.error) return [];
      return inventory.filter(i => 
        i.availableQty > 0 && (
          i.name.toLowerCase().includes(term) ||
          (i.categoryName && i.categoryName.toLowerCase().includes(term)) ||
          (i.brand && i.brand.toLowerCase().includes(term)) ||
          (i.serialPrefix && i.serialPrefix.includes(term))
        )
      ).slice(0, 10);
    }
    return [];
  } catch (e) {
    return [];
  }
}

// ==================== Expired Custody Alerts ====================
function getTempCustodyAlerts() {
  try {
    const ss = getDB();
    const tempSheet = ss.getSheetByName(TEMP_CUSTODY_SHEET);
    const tempData = tempSheet.getDataRange().getValues();
    const assignSheet = ss.getSheetByName(ASSIGNMENTS_SHEET);
    const assignData = assignSheet.getDataRange().getValues();
    const empSheet = ss.getSheetByName(EMPLOYEES_SHEET);
    const empData = empSheet.getDataRange().getValues();
    const invSheet = ss.getSheetByName(INVENTORY_SHEET);
    const invData = invSheet.getDataRange().getValues();
    
    const now = new Date();
    const alerts = [];
    
    // Build maps
    const empMap = {};
    for (let i = 1; i < empData.length; i++) {
      empMap[empData[i][0]] = empData[i][1];
    }
    
    const itemMap = {};
    for (let i = 1; i < invData.length; i++) {
      itemMap[invData[i][0]] = invData[i][1];
    }
    
    const assignMap = {};
    for (let i = 1; i < assignData.length; i++) {
      assignMap[assignData[i][0]] = {
        empId: assignData[i][1],
        itemId: assignData[i][2],
        itemName: assignData[i][3],
        status: assignData[i][9]
      };
    }
    
    for (let i = 1; i < tempData.length; i++) {
      if (tempData[i][6]) continue; // Already returned
      
      const tempId = tempData[i][0];
      const assignId = tempData[i][1];
      const empId = tempData[i][2];
      const dueDate = new Date(tempData[i][3]);
      const extendedDate = tempData[i][4] ? new Date(tempData[i][4]) : null;
      const finalDue = extendedDate || dueDate;
      
      const assignment = assignMap[assignId];
      if (!assignment || assignment.status !== "Active") continue;
      
      const daysRemaining = Math.ceil((finalDue - now) / (1000 * 60 * 60 * 24));
      
      alerts.push({
        tempId: tempId,
        assignId: assignId,
        empId: empId,
        empName: empMap[empId] || "غير معروف",
        itemName: assignment.itemName || itemMap[assignment.itemId] || "غير معروف",
        dueDate: formatDateOnly(finalDue),
        daysRemaining: daysRemaining,
        isExpired: daysRemaining < 0,
        isExpiringSoon: daysRemaining >= 0 && daysRemaining <= 3,
        rowIdx: i + 1
      });
    }
    
    return alerts.sort((a, b) => a.daysRemaining - b.daysRemaining);
  } catch (e) {
    return { error: e.message };
  }
}

function markTempCustodyReturned(tempId, userEmail) {
  try {
    const ss = getDB();
    const sheet = ss.getSheetByName(TEMP_CUSTODY_SHEET);
    const data = sheet.getDataRange().getValues();
    
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === tempId) {
        const assignId = data[i][1];
        sheet.getRange(i + 1, 7).setValue(true); // Mark as returned
        
        // Also return the actual assignment
        const result = returnAsset(assignId, "انتهاء العُهدة المؤقتة", userEmail);
        if (result.error) return result;
        
        logAudit("TEMP_CUSTODY_RETURNED", userEmail, "إرجاع عُهدة مؤقتة", tempId);
        return { success: true };
      }
    }
    return { error: "العُهدة غير موجودة" };
  } catch (e) {
    return { error: e.message };
  }
}

// ==================== Bulk SIM Add ====================
function addMultipleSimCards(simList, userEmail) {
  try {
    if (!userEmail || !isAdmin(userEmail)) {
      return { error: "غير مصرح. يتطلب صلاحيات مدير." };
    }
    const ss = getDB();
    const sheet = ss.getSheetByName(SIM_CARDS_SHEET);
    let count = 0;
    const results = [];
    
    simList.forEach(sim => {
      const simId = generateId();
      const operator = sim.operator || detectOperator(sim.simNumber);
      
      sheet.appendRow([
        simId,
        sanitizeText(sim.simNumber),
        sanitizeText(operator),
        sanitizeText(sim.serialNumber || ""),
        "Available",
        "",
        "",
        sanitizeText(sim.notes || ""),
        new Date(),
        sim.lineStatus || "مفتوح",
        sim.branchId || ""
      ]);
      count++;
      results.push({ simNumber: sim.simNumber, operator: operator });
    });
    
    logAudit("BULK_ADD_SIM", userEmail, "إضافة " + count + " خط دفعة واحدة", "");
    return { success: true, count: count, results: results };
  } catch (e) {
    return { error: e.message };
  }
}

// ==================== Update Assignment Condition ====================
function updateAssignmentCondition(assignId, condition, userEmail) {
  try {
    if (!userEmail || !isAdmin(userEmail)) {
      return { error: "غير مصرح. يتطلب صلاحيات مدير." };
    }
    const ss = getDB();
    const sheet = ss.getSheetByName(ASSIGNMENTS_SHEET);
    const data = sheet.getDataRange().getValues();
    
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === assignId) {
        const existingNotes = data[i][10] || "";
        const condNote = "حالة الجهاز: " + condition;
        sheet.getRange(i + 1, 11).setValue(existingNotes ? existingNotes + " | " + condNote : condNote);
        logAudit("UPDATE_CONDITION", userEmail, "تحديث حالة: " + condition, assignId);
        return { success: true };
      }
    }
    return { error: "العُهدة غير موجودة" };
  } catch (e) {
    return { error: e.message };
  }
}

// ==================== Notification Count ====================
function getNotificationCount(email) {
  try {
    const notifications = getNotifications(email);
    const unread = notifications.filter(n => !n.isRead).length;
    const expired = getExpiredTempCustody().length;
    return { unread: unread, expired: expired, total: unread + expired };
  } catch (e) {
    return { unread: 0, expired: 0, total: 0 };
  }
}

// ==================== Mark Notification Read ====================
function markNotificationRead(rowIdx) {
  try {
    const ss = getDB();
    const sheet = ss.getSheetByName(NOTIFICATIONS_SHEET);
    sheet.getRange(rowIdx, 6).setValue(true);
    return { success: true };
  } catch (e) {
    return { error: e.message };
  }
}

// Mark all notifications as read for a user (single batch call)
function markAllNotificationsRead(email) {
  try {
    const ss = getDB();
    const sheet = ss.getSheetByName(NOTIFICATIONS_SHEET);
    const data = sheet.getDataRange().getValues();
    
    let markedCount = 0;
    for (let i = 1; i < data.length; i++) {
      // Check if notification belongs to user and is unread
      if ((data[i][2] === email || data[i][2] === "all") && data[i][5] === false) {
        sheet.getRange(i + 1, 6).setValue(true);
        markedCount++;
      }
    }
    
    return { success: true, markedCount: markedCount };
  } catch (e) {
    return { error: e.message };
  }
}

// ==================== Export Functions ====================
function getExportData(type) {
  try {
    if (type === "inventory") return getInventory();
    if (type === "employees") return getEmployees();
    if (type === "assignments") return getActiveAssignments();
    if (type === "transactions") return getTransactions(500);
    return [];
  } catch (e) {
    return { error: e.message };
  }
}

// ==================== Custody Form Template ====================
function generateCustodyFormData(empId) {
  try {
    const details = getEmployeeDetails(empId);
    if (details.error) return details;
    
    const today = formatDateOnly(new Date());
    
    return {
      success: true,
      employee: details.employee,
      assignments: details.assignments,
      simCards: details.simCards,
      date: today
    };
  } catch (e) {
    return { error: e.message };
  }
}

// ==================== Document Upload (Base64) ====================
function uploadDocumentBase64(type, relatedId, fileName, base64Data, userEmail) {
  try {
    const ss = getDB();
    const sheet = ss.getSheetByName(DOCUMENTS_SHEET);
    const docId = generateId();
    
    // Create file in Drive
    let fileUrl = "";
    try {
      const folder = DriveApp.getRootFolder();
      const contentType = base64Data.split(';')[0].split(':')[1];
      const base64Content = base64Data.split(',')[1];
      const blob = Utilities.newBlob(Utilities.base64Decode(base64Content), contentType, fileName);
      const file = folder.createFile(blob);
      fileUrl = file.getUrl();
    } catch (driveError) {
      fileUrl = "data_stored_in_sheet";
    }
    
    sheet.appendRow([
      docId,
      sanitizeText(type),
      relatedId,
      sanitizeText(fileName),
      fileUrl,
      new Date(),
      userEmail
    ]);
    
    logAudit("UPLOAD_DOCUMENT", userEmail, "رفع " + type + ": " + fileName, relatedId);
    return { success: true, docId: docId, fileUrl: fileUrl };
  } catch (e) {
    return { error: e.message };
  }
}

function getDocuments(relatedId) {
  try {
    const ss = getDB();
    const sheet = ss.getSheetByName(DOCUMENTS_SHEET);
    const data = sheet.getDataRange().getValues();
    
    const docs = [];
    for (let i = 1; i < data.length; i++) {
      if (data[i][2] === relatedId) {
        docs.push({
          id: data[i][0],
          type: data[i][1],
          fileName: data[i][3],
          fileUrl: data[i][4],
          uploadedAt: formatDate(data[i][5]),
          uploadedBy: data[i][6]
        });
      }
    }
    
    return docs;
  } catch (e) {
    return { error: e.message };
  }
}

// ==================== Daily Check Trigger ====================
function dailyCheck() {
  const expired = getExpiredTempCustody();
  
  expired.forEach(item => {
    addNotification(
      item.empId,
      "انتهت مدة العُهدة المؤقتة",
      "يجب إرجاع العُهدة التي انتهت بتاريخ " + item.dueDate,
      "warning"
    );
  });
  
  // Check for low stock
  checkLowStockItems();
}

// ==================== Enhanced Features - v2.5+ ====================

// Low Stock Notifications
function checkLowStockItems() {
  try {
    const ss = getDB();
    const sheet = ss.getSheetByName(INVENTORY_SHEET);
    const data = sheet.getDataRange().getValues();
    
    for (let i = 1; i < data.length; i++) {
      const availableQty = Number(data[i][7]) || 0;
      const minQty = Number(data[i][8]) || 0;
      const itemName = data[i][1];
      
      if (availableQty <= minQty && minQty > 0) {
        addNotification(
          "admin@company.com",
          "تنبيه المخزون منخفض",
          `الصنف "${itemName}" وصل لـ ${availableQty} وحدة (الحد الأدنى: ${minQty})`,
          "warning"
        );
      }
    }
  } catch (e) {
    console.error("Low stock check error:", e);
  }
}

// System Health Check
function getSystemHealthStatus() {
  try {
    const ss = getDB();
    const status = {
      timestamp: new Date(),
      version: VERSION,
      sheets: []
    };
    
    const sheetNames = [
      USERS_SHEET, INVENTORY_SHEET, EMPLOYEES_SHEET, 
      ASSIGNMENTS_SHEET, AUDIT_LOG_SHEET, SIM_CARDS_SHEET
    ];
    
    sheetNames.forEach(name => {
      const sheet = ss.getSheetByName(name);
      const lastRow = sheet ? sheet.getLastRow() : 0;
      status.sheets.push({
        name: name,
        rowCount: Math.max(0, lastRow - 1),
        status: lastRow > 0 ? "OK" : "WARNING"
      });
    });
    
    return status;
  } catch (e) {
    return { error: e.message };
  }
}

// Advanced Search
function advancedSearch(searchTerm, searchIn = ['inventory', 'employees', 'assignments']) {
  try {
    const ss = getDB();
    const results = {
      inventory: [],
      employees: [],
      assignments: [],
      simCards: []
    };
    
    const lowerSearch = String(searchTerm).toLowerCase().trim();
    if (lowerSearch.length < 2) return results;
    
    if (searchIn.includes('inventory')) {
      const sheet = ss.getSheetByName(INVENTORY_SHEET);
      const data = sheet.getDataRange().getValues();
      for (let i = 1; i < data.length; i++) {
        if (String(data[i][1]).toLowerCase().includes(lowerSearch) ||
            String(data[i][3]).toLowerCase().includes(lowerSearch) ||
            String(data[i][4]).toLowerCase().includes(lowerSearch)) {
          results.inventory.push({
            id: data[i][0],
            name: data[i][1],
            brand: data[i][3],
            model: data[i][4],
            available: data[i][7]
          });
        }
      }
    }
    
    if (searchIn.includes('employees')) {
      const sheet = ss.getSheetByName(EMPLOYEES_SHEET);
      const data = sheet.getDataRange().getValues();
      for (let i = 1; i < data.length; i++) {
        if (String(data[i][1]).toLowerCase().includes(lowerSearch) ||
            String(data[i][3]).toLowerCase().includes(lowerSearch) ||
            String(data[i][5]).toLowerCase().includes(lowerSearch)) {
          results.employees.push({
            id: data[i][0],
            name: data[i][1],
            email: data[i][3],
            department: data[i][5]
          });
        }
      }
    }
    
    return results;
  } catch (e) {
    return { error: e.message };
  }
}

// Bulk Import SIM Cards
function bulkAddSimCards(simNumbers, lineStatus, branchId, userEmail) {
  try {
    if (!userEmail || !isAdmin(userEmail)) {
      return { error: "غير مصرح. يتطلب صلاحيات مدير." };
    }
    if (!Array.isArray(simNumbers) || simNumbers.length === 0) {
      return { error: "لا يوجد أرقام للإضافة" };
    }
    
    const ss = getDB();
    const sheet = ss.getSheetByName(SIM_CARDS_SHEET);
    let addedCount = 0;
    let errors = [];
    
    simNumbers.forEach((number, index) => {
      try {
        const cleaned = String(number).trim();
        if (!cleaned || cleaned.length < 10) {
          errors.push(`سطر ${index + 1}: رقم غير صالح`);
          return;
        }
        
        const operator = detectOperator(cleaned);
        const simId = generateId();
        
        sheet.appendRow([
          simId,
          cleaned,
          operator,
          "",
          "Available",
          "",
          "",
          "",
          new Date(),
          lineStatus || "مفتوح",
          branchId || ""
        ]);
        
        addedCount++;
      } catch (e) {
        errors.push(`سطر ${index + 1}: ${e.message}`);
      }
    });
    
    logAudit("BULK_ADD_SIM", userEmail, `إضافة ${addedCount} خط`, "");
    
    return {
      success: true,
      addedCount: addedCount,
      totalAttempted: simNumbers.length,
      errors: errors.length > 0 ? errors : null
    };
  } catch (e) {
    return { error: e.message };
  }
}

// Data Export Functions
function exportInventoryToCSV() {
  try {
    const items = getInventory();
    let csv = "الصنف,الفئة,الماركة,الموديل,الكمية الإجمالية,المتاح,الحد الأدنى,الملاحظات,تاريخ الإنشاء\n";
    
    items.forEach(item => {
      csv += `"${item.name}","${item.categoryName}","${item.brand}","${item.model}",${item.totalQty},${item.availableQty},${item.minQty},"${item.notes}","${item.createdAt}"\n`;
    });
    
    return { csv: csv, filename: "inventory_" + new Date().getTime() + ".csv" };
  } catch (e) {
    return { error: e.message };
  }
}

function exportEmployeesToCSV() {
  try {
    const employees = getEmployees();
    let csv = "الاسم,الرقم القومي,البريد,الهاتف,القسم,المسمى الوظيفي,تاريخ الالتحاق,عدد العُهد,الحالة\n";
    
    employees.forEach(emp => {
      csv += `"${emp.name}","${emp.nationalId}","${emp.email}","${emp.phone}","${emp.department}","${emp.position}","${emp.joinDate}",${emp.assignmentsCount},"${emp.status}"\n`;
    });
    
    return { csv: csv, filename: "employees_" + new Date().getTime() + ".csv" };
  } catch (e) {
    return { error: e.message };
  }
}

// Data Validation & Integrity Check
function validateDataIntegrity() {
  try {
    const ss = getDB();
    const issues = [];
    
    // Check for orphaned assignments
    const assignSheet = ss.getSheetByName(ASSIGNMENTS_SHEET);
    const assignData = assignSheet.getDataRange().getValues();
    const empSheet = ss.getSheetByName(EMPLOYEES_SHEET);
    const empData = empSheet.getDataRange().getValues();
    const empIds = empData.map(e => e[0]).filter((v, i) => i > 0);
    
    for (let i = 1; i < assignData.length; i++) {
      if (!empIds.includes(assignData[i][1])) {
        issues.push(`عُهدة بدون موظف في الصف ${i + 1}`);
      }
    }
    
    // Check for negative stock
    const invSheet = ss.getSheetByName(INVENTORY_SHEET);
    const invData = invSheet.getDataRange().getValues();
    for (let i = 1; i < invData.length; i++) {
      const availableQty = Number(invData[i][7]) || 0;
      if (availableQty < 0) {
        issues.push(`مخزون سالب للصنف "${invData[i][1]}"`);
      }
    }
    
    return {
      isValid: issues.length === 0,
      issueCount: issues.length,
      issues: issues
    };
  } catch (e) {
    return { error: e.message };
  }
}

// Performance Metrics
function getPerformanceMetrics() {
  try {
    const ss = getDB();
    
    const inventory = getInventory();
    const employees = getEmployees();
    const assignments = getActiveAssignments();
    const simCards = getSimCards();
    
    const totalAssets = inventory.length;
    const availableAssets = inventory.filter(i => i.availableQty > 0).length;
    const utilizationRate = totalAssets > 0 ? ((totalAssets - availableAssets) / totalAssets * 100).toFixed(2) : 0;
    
    return {
      totalAssets: totalAssets,
      availableAssets: availableAssets,
      assignedAssets: assignments.length,
      utilizationRate: utilizationRate + "%",
      totalEmployees: employees.length,
      activeEmployees: employees.filter(e => e.status === 'Active').length,
      totalSimCards: simCards.length,
      assignedSimCards: simCards.filter(s => s.status === 'Assigned').length,
      timestamp: new Date()
    };
  } catch (e) {
    return { error: e.message };
  }
}

// Generate Comprehensive Report
function generateComprehensiveReport() {
  try {
    const timestamp = new Date();
    const report = {
      timestamp: timestamp,
      version: VERSION,
      summary: getPerformanceMetrics(),
      inventory: {
        total: getInventory(),
        lowStock: getLowStockItems()
      },
      employees: {
        total: getEmployees(),
        withAssignments: getEmployeesWithAssignments()
      },
      assignments: getActiveAssignments(),
      simCards: getSimCards(),
      dataIntegrity: validateDataIntegrity()
    };
    
    return report;
  } catch (e) {
    return { error: e.message };
  }
}

function getLowStockItems() {
  try {
    const inventory = getInventory();
    return inventory.filter(i => i.minQty > 0 && i.availableQty <= i.minQty);
  } catch (e) {
    return [];
  }
}

function getEmployeesWithAssignments() {
  try {
    const employees = getEmployees();
    return employees.filter(e => e.assignmentsCount > 0);
  } catch (e) {
    return [];
  }
}

// Clear Old Audit Logs (Admin only)
function clearOldAuditLogs(daysToKeep = 90, adminEmail) {
  try {
    if (!adminEmail || !isAdmin(adminEmail)) {
      return { error: "غير مصرح. يتطلب صلاحيات مدير." };
    }
    const ss = getDB();
    const sheet = ss.getSheetByName(AUDIT_LOG_SHEET);
    const data = sheet.getDataRange().getValues();
    const cutoffDate = new Date();
    cutoffDate.setDate(cutoffDate.getDate() - daysToKeep);
    
    let deletedCount = 0;
    for (let i = data.length - 1; i > 0; i--) {
      const logDate = new Date(data[i][0]);
      if (logDate < cutoffDate) {
        sheet.deleteRow(i + 1);
        deletedCount++;
      }
    }
    
    logAudit("CLEANUP_AUDIT_LOG", adminEmail, `حذف ${deletedCount} سجل قديم`, "");
    return { success: true, deletedCount: deletedCount };
  } catch (e) {
    return { error: e.message };
  }
}

// Backup System Data
function createSystemBackup(adminEmail) {
  try {
    if (!adminEmail || !isAdmin(adminEmail)) {
      return { error: "غير مصرح. يتطلب صلاحيات مدير." };
    }
    const ss = getDB();
    const backup = {
      timestamp: new Date(),
      version: VERSION,
      data: {}
    };
    
    const sheets = [
      INVENTORY_SHEET, EMPLOYEES_SHEET, ASSIGNMENTS_SHEET,
      TRANSACTIONS_SHEET, SIM_CARDS_SHEET, AUDIT_LOG_SHEET
    ];
    
    sheets.forEach(sheetName => {
      const sheet = ss.getSheetByName(sheetName);
      backup.data[sheetName] = sheet.getDataRange().getValues();
    });
    
    logAudit("CREATE_BACKUP", adminEmail, "نسخة احتياطية شاملة", "");
    return { success: true, backupSize: JSON.stringify(backup).length };
  } catch (e) {
    return { error: e.message };
  }
}

// ==================== دوال محسّنة للنماذج الجديدة ====================

function addEmployeeEnhanced(empData, userEmail) {
  try {
    if (!userEmail || !isAdmin(userEmail)) {
      return { error: "غير مصرح. يتطلب صلاحيات مدير." };
    }
    // التحقق من صحة البيانات
    if (!empData.email || !validateEmail(empData.email)) {
      return { error: "صيغة البريد الإلكتروني غير صحيحة" };
    }
    if (!empData.phone || !validatePhoneNumber(empData.phone)) {
      return { error: "رقم الهاتف يجب أن يكون 10-13 أرقام" };
    }
    
    const ss = getDB();
    const sheet = ss.getSheetByName(EMPLOYEES_SHEET);
    const empId = generateId();
    
    sheet.appendRow([
      empId,                                    // EmpID
      sanitizeText(empData.name),              // Name
      sanitizeText(empData.nationalId),        // NationalID
      sanitizeText(empData.email),             // Email
      sanitizeText(empData.phone),             // Phone
      sanitizeText(empData.department),        // Department
      sanitizeText(empData.title || ""),       // Position
      new Date(),                              // JoinDate
      "Active",                                // Status
      new Date(),                              // CreatedAt
      userEmail,                               // CreatedBy
      sanitizeText(empData.address || ""),     // Address
      empData.teamId || ""                     // TeamID
    ]);
    
    logAudit("ADD_EMPLOYEE_ENHANCED", userEmail, `موظف جديد: ${empData.name}`, empId);
    return { success: true, id: empId };
  } catch (e) {
    return { error: e.message };
  }
}

function checkSerialDuplicate(serialNumbers) {
  try {
    const ss = getDB();
    const sheet = ss.getSheetByName(INVENTORY_SHEET);
    const data = sheet.getDataRange().getValues();
    
    const existingSerials = new Set();
    for (let i = 1; i < data.length; i++) {
      const serial = String(data[i][5] || '').trim().toUpperCase();
      if (serial) existingSerials.add(serial);
    }
    
    const duplicates = [];
    const inputSerials = Array.isArray(serialNumbers) ? serialNumbers : [serialNumbers];
    
    inputSerials.forEach(serial => {
      const cleanSerial = String(serial || '').trim().toUpperCase();
      if (cleanSerial && existingSerials.has(cleanSerial)) {
        duplicates.push(cleanSerial);
      }
    });
    
    return {
      hasDuplicates: duplicates.length > 0,
      duplicates: duplicates
    };
  } catch (e) {
    return { error: e.message };
  }
}

function validateSerialFormat(serial) {
  if (!serial || typeof serial !== 'string') return false;
  const cleaned = serial.trim();
  if (cleaned.length < 3 || cleaned.length > 50) return false;
  const validPattern = /^[A-Za-z0-9\-_]+$/;
  return validPattern.test(cleaned);
}

function addDeviceEnhanced(deviceData, userEmail) {
  try {
    if (!userEmail || !isAdmin(userEmail)) {
      return { error: "غير مصرح. يتطلب صلاحيات مدير." };
    }
    
    const ss = getDB();
    const sheet = ss.getSheetByName(INVENTORY_SHEET);
    
    let serialNumbers = deviceData.serialNumbers || [];
    if (typeof serialNumbers === 'string') {
      serialNumbers = serialNumbers.split(',').map(s => s.trim()).filter(s => s);
    }
    
    const qty = serialNumbers.length || deviceData.qty || 1;
    
    if (serialNumbers.length > 0) {
      for (const serial of serialNumbers) {
        if (!validateSerialFormat(serial)) {
          return { error: `الرقم التسلسلي "${serial}" غير صالح. يجب أن يكون 3-50 حرف (أحرف، أرقام، - أو _)` };
        }
      }
      
      const dupCheck = checkSerialDuplicate(serialNumbers);
      if (dupCheck.hasDuplicates) {
        return { error: `الأرقام التسلسلية التالية موجودة مسبقاً: ${dupCheck.duplicates.join(', ')}` };
      }
      
      const inputSet = new Set(serialNumbers.map(s => s.toUpperCase()));
      if (inputSet.size !== serialNumbers.length) {
        return { error: "يوجد تكرار في الأرقام التسلسلية المدخلة" };
      }
    }
    
    const addedIds = [];
    
    for (let i = 0; i < qty; i++) {
      const itemId = generateId();
      const serial = serialNumbers[i] || (deviceData.serial ? `${deviceData.serial}-${i+1}` : `AUTO-${Date.now()}-${i+1}`);
      const deviceName = `${deviceData.category} - ${serial}`;
      
      sheet.appendRow([
        itemId,
        deviceName,
        deviceData.categoryId || "",
        deviceData.brand || "",
        deviceData.modelId || "",
        serial,
        1,
        1,
        0,
        `RAM: ${deviceData.ram || 'N/A'} | Storage: ${deviceData.storage || 'N/A'} | WH: ${deviceData.warehouseId || 'N/A'} | Status: ${deviceData.status || 'Good'} | ${deviceData.notes || ''}`,
        new Date(),
        userEmail
      ]);
      
      addedIds.push(itemId);
    }
    
    invalidateCache(CACHE_KEYS.INVENTORY);
    logAudit("ADD_DEVICE_ENHANCED", userEmail, `${qty} جهاز جديد: ${deviceData.category}`, addedIds.join(','));
    return { success: true, count: qty, ids: addedIds };
  } catch (e) {
    return { error: e.message };
  }
}

function editDeviceEnhanced(itemId, deviceData, userEmail) {
  try {
    if (!userEmail || !isAdmin(userEmail)) {
      return { error: "غير مصرح. يتطلب صلاحيات مدير." };
    }
    
    const ss = getDB();
    const sheet = ss.getSheetByName(INVENTORY_SHEET);
    const data = sheet.getDataRange().getValues();
    
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === itemId) {
        const deviceName = `${deviceData.category} - ${deviceData.serial}`;
        const notesStr = `RAM: ${deviceData.ram || 'N/A'} | Storage: ${deviceData.storage || 'N/A'} | WH: ${deviceData.warehouseId || 'N/A'} | Status: ${deviceData.status || 'Good'} | ${deviceData.notes || ''}`;
        
        sheet.getRange(i + 1, 2).setValue(deviceName);
        sheet.getRange(i + 1, 5).setValue(deviceData.modelId || "");
        sheet.getRange(i + 1, 6).setValue(deviceData.serial);
        sheet.getRange(i + 1, 10).setValue(notesStr);
        
        logAudit("EDIT_DEVICE_ENHANCED", userEmail, `تعديل جهاز: ${deviceName}`, itemId);
        return { success: true };
      }
    }
    
    return { error: "الجهاز غير موجود" };
  } catch (e) {
    return { error: e.message };
  }
}

function addSIMEnhanced(simData, userEmail) {
  try {
    if (!userEmail || !isAdmin(userEmail)) {
      return { error: "غير مصرح. يتطلب صلاحيات مدير." };
    }
    const ss = getDB();
    const sheet = ss.getSheetByName(SIM_CARDS_SHEET);
    const simId = generateId();
    
    const rowData = [
      simId,
      sanitizeText(simData.simNumber),
      sanitizeText(simData.operator),
      sanitizeText(simData.simSerial),
      "Available",                  // status: دائماً متاح عند الإنشاء
      "",                           // EmpID
      new Date(),                   // AssignDate
      sanitizeText(simData.notes || ""),
      new Date(),                   // CreatedAt
      sanitizeText(simData.subscriberName || ""),
      simData.expiryDate || "",
      simData.status || "مفتوح",      // lineStatus: الحالة الإدارية
      ""                            // BranchID
    ];
    
    sheet.appendRow(rowData);
    
    logAudit("ADD_SIM_ENHANCED", userEmail, `خط جديد: ${simData.simNumber}`, simId);
    return { success: true, id: simId };
  } catch (e) {
    return { error: e.message };
  }
}

// ==================== نظام الفرق والأقسام ====================

function getDepartments() {
  return [
    "IT",
    "Sales", 
    "Operation",
    "Quality",
    "HR",
    "Finance",
    "Marketing",
    "Reception",
    "Officeboy"
  ];
}

function initTeamsSheet() {
  const ss = getDB();
  
  // Teams Sheet
  let teamsSheet = ss.getSheetByName("Teams");
  if (!teamsSheet) {
    teamsSheet = ss.insertSheet("Teams", ss.getSheets().length);
    teamsSheet.appendRow(["TeamID", "TeamName", "ManagerEmail", "TeamLeaderEmail", "Description", "CreatedAt", "Status"]);
    teamsSheet.getRange(1, 1, 1, 7).setBackground("#0E2A63").setFontColor("#FFFFFF").setFontWeight("bold");
    teamsSheet.setFrozenRows(1);
  }
  
  // Departments Sheet
  let deptSheet = ss.getSheetByName("Departments");
  if (!deptSheet) {
    deptSheet = ss.insertSheet("Departments", ss.getSheets().length);
    deptSheet.appendRow(["DeptID", "DeptName", "HeadCount", "CreatedAt"]);
    deptSheet.getRange(1, 1, 1, 4).setBackground("#0E2A63").setFontColor("#FFFFFF").setFontWeight("bold");
    deptSheet.setFrozenRows(1);
    
    getDepartments().forEach(dept => {
      deptSheet.appendRow([generateId(), dept, 0, new Date()]);
    });
  }
}

function getTeams() {
  try {
    initTeamsSheet();
    const ss = getDB();
    const sheet = ss.getSheetByName("Teams");
    const data = sheet.getDataRange().getValues();
    
    const teams = [];
    for (let i = 1; i < data.length; i++) {
      if (data[i][0]) {
        teams.push({
          id: data[i][0],
          name: data[i][1],
          manager: data[i][2],
          teamLeader: data[i][3],
          description: data[i][4],
          rowIdx: i + 1
        });
      }
    }
    return teams;
  } catch (e) {
    return [];
  }
}

function addTeam(teamData, userEmail) {
  try {
    initTeamsSheet();
    const ss = getDB();
    const sheet = ss.getSheetByName("Teams");
    const teamId = generateId();
    
    sheet.appendRow([
      teamId,
      sanitizeText(teamData.name),
      teamData.manager || "",
      teamData.teamLeader || "",
      sanitizeText(teamData.description || ""),
      new Date(),
      "Active"
    ]);
    
    logAudit("ADD_TEAM", userEmail, `فريق جديد: ${teamData.name}`, teamId);
    return { success: true, id: teamId };
  } catch (e) {
    return { error: e.message };
  }
}

function updateTeam(teamId, teamData, userEmail) {
  try {
    if (!userEmail || !isAdmin(userEmail)) {
      return { error: "غير مصرح. يتطلب صلاحيات مدير." };
    }
    
    if (!teamData.name || teamData.name.trim().length < 2) {
      return { error: "اسم الفريق يجب أن يكون 2 حرف على الأقل" };
    }
    
    initTeamsSheet();
    const ss = getDB();
    const sheet = ss.getSheetByName("Teams");
    const data = sheet.getDataRange().getValues();
    
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === teamId) {
        sheet.getRange(i + 1, 2).setValue(sanitizeText(teamData.name));
        sheet.getRange(i + 1, 3).setValue(sanitizeText(teamData.manager || ""));
        sheet.getRange(i + 1, 4).setValue(sanitizeText(teamData.teamLeader || ""));
        sheet.getRange(i + 1, 5).setValue(sanitizeText(teamData.description || ""));
        logAudit("UPDATE_TEAM", userEmail, `تعديل فريق: ${teamData.name}`, teamId);
        return { success: true };
      }
    }
    return { error: "الفريق غير موجود" };
  } catch (e) {
    return { error: e.message };
  }
}

function deleteTeam(teamId, userEmail) {
  try {
    if (!userEmail || !isAdmin(userEmail)) {
      return { error: "غير مصرح. يتطلب صلاحيات مدير." };
    }
    
    if (!teamId || teamId.length === 0) {
      return { error: "يجب تحديد الفريق" };
    }
    
    initTeamsSheet();
    const ss = getDB();
    const sheet = ss.getSheetByName("Teams");
    const data = sheet.getDataRange().getValues();
    
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === teamId) {
        sheet.deleteRow(i + 1);
        logAudit("DELETE_TEAM", userEmail, "حذف فريق");
        return { success: true };
      }
    }
    return { error: "الفريق غير موجود" };
  } catch (e) {
    return { error: e.message };
  }
}