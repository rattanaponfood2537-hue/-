/**
 * UTILITY FUNCTIONS
 * ฟังก์ชันช่วย/ยูทิลิตี้
 */

// ===========================
// ACTIVITY LOGGING
// ===========================

/**
 * บันทึก Activity Log
 */
function logActivity(userId, action, detail) {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName(SHEET_NAMES.ACTIVITY_LOGS);
    
    const logId = generateID('LOG');
    const now = new Date().toISOString();
    
    // ดึงชื่อผู้ใช้
    const user = getUserById(userId);
    const username = user ? user.Username : 'Unknown';
    
    const newRow = [
      logId,
      now,
      userId,
      username,
      action,
      detail,
      '', // IP Address (future use)
      now
    ];
    
    sheet.appendRow(newRow);
    
  } catch (error) {
    Logger.log('⚠️ Error logging activity: ' + error.toString());
    // Don't throw - logging shouldn't break app
  }
}

/**
 * ดึง Activity Logs
 */
function getActivityLogs(limit = 100) {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName(SHEET_NAMES.ACTIVITY_LOGS);
    const data = sheet.getDataRange().getValues();
    
    const headers = data[0];
    const logs = [];
    
    for (let i = data.length - 1; i >= 1; i--) {
      const log = {};
      for (let j = 0; j < headers.length; j++) {
        log[headers[j]] = data[i][j];
      }
      logs.push(log);
      
      if (logs.length >= limit) {
        break;
      }
    }
    
    return logs;
    
  } catch (error) {
    Logger.log('❌ Error getting activity logs: ' + error.toString());
    return [];
  }
}

// ===========================
// SETTINGS MANAGEMENT
// ===========================

/**
 * ดึง Settings ทั้งหมด
 */
function getAllSettings() {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName(SHEET_NAMES.SETTINGS);
    const data = sheet.getDataRange().getValues();
    
    const headers = data[0];
    const settings = {};
    
    for (let i = 1; i < data.length; i++) {
      const key = data[i][0];
      const value = data[i][1];
      settings[key] = value;
    }
    
    return settings;
    
  } catch (error) {
    Logger.log('❌ Error getting settings: ' + error.toString());
    return {};
  }
}

/**
 * อัปเดต Settings
 */
function updateSettings(settings) {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName(SHEET_NAMES.SETTINGS);
    const range = sheet.getDataRange();
    const data = range.getValues();
    
    const headers = data[0];
    const keyIndex = 0;
    const valueIndex = 1;
    const updatedDateIndex = 4;
    
    for (const [key, value] of Object.entries(settings)) {
      let found = false;
      
      for (let i = 1; i < data.length; i++) {
        if (data[i][keyIndex] === key) {
          data[i][valueIndex] = value;
          data[i][updatedDateIndex] = new Date().toISOString();
          found = true;
          break;
        }
      }
      
      if (!found) {
        // เพิ่ม Setting ใหม่
        const newRow = [
          key,
          value,
          'Custom setting',
          'string',
          new Date().toISOString()
        ];
        sheet.appendRow(newRow);
      }
    }
    
    if (Object.keys(settings).length > 0) {
      range.setValues(data);
    }
    
    return { success: true };
    
  } catch (error) {
    Logger.log('❌ Error updating settings: ' + error.toString());
    throw error;
  }
}

/**
 * ดึง Setting เดี่ยว
 */
function getSetting(key, defaultValue = null) {
  try {
    const settings = getAllSettings();
    return settings[key] || defaultValue;
    
  } catch (error) {
    Logger.log('❌ Error getting setting: ' + error.toString());
    return defaultValue;
  }
}

// ===========================
// BRANCH MANAGEMENT
// ===========================

/**
 * ดึง Branch ทั้งหมด
 */
function getAllBranches() {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName(SHEET_NAMES.BRANCHES);
    const data = sheet.getDataRange().getValues();
    
    const headers = data[0];
    const branches = [];
    
    for (let i = 1; i < data.length; i++) {
      const branch = {};
      for (let j = 0; j < headers.length; j++) {
        branch[headers[j]] = data[i][j];
      }
      
      if (branch.Status === 'ACTIVE') {
        branches.push(branch);
      }
    }
    
    return branches;
    
  } catch (error) {
    Logger.log('❌ Error getting branches: ' + error.toString());
    return [];
  }
}

/**
 * เพิ่ม Branch ใหม่
 */
function addBranch(data) {
  try {
    if (!data.branchName) {
      throw new Error(ERROR_MESSAGES.MISSING_REQUIRED_FIELD);
    }
    
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName(SHEET_NAMES.BRANCHES);
    
    const branchId = generateID('BRC');
    const now = new Date().toISOString();
    
    const newRow = [
      branchId,
      data.branchName,
      data.address || '',
      data.phone || '',
      data.email || '',
      data.manager || '',
      'ACTIVE',
      now,
      now
    ];
    
    sheet.appendRow(newRow);
    
    // บันทึก Activity Log
    const session = getSessionData();
    logActivity(session.userId, 'ADD_BRANCH', 'Branch: ' + data.branchName);
    
    return {
      success: true,
      branchId: branchId
    };
    
  } catch (error) {
    Logger.log('❌ Error adding branch: ' + error.toString());
    throw error;
  }
}

// ===========================
// BACKUP & RESTORE
// ===========================

/**
 * Backup Database
 */
function backupDatabase() {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const backupFolderId = createBackupFolder();
    
    // สร้าง Backup File
    const backupName = 'Cooperative_POS_Backup_' + new Date().toISOString().replace(/[:.]/g, '-');
    const backupFile = DriveApp.getFileById(ss.getId()).makeCopy(backupName);
    
    // ย้าย File ไปที่ Backup Folder
    const folder = DriveApp.getFolderById(backupFolderId);
    backupFile.moveTo(folder);
    
    // บันทึก Activity Log
    const session = getSessionData();
    logActivity(session.userId, 'BACKUP_DATABASE', 'Backup: ' + backupName);
    
    return {
      success: true,
      backupName: backupName,
      backupUrl: backupFile.getUrl()
    };
    
  } catch (error) {
    Logger.log('❌ Error backing up database: ' + error.toString());
    throw error;
  }
}

/**
 * สร้าง Backup Folder
 */
function createBackupFolder() {
  try {
    const folderName = SYSTEM_CONFIG.BACKUP.BACKUP_FOLDER_NAME;
    
    // ค้นหา Folder ที่มีอยู่
    const folders = DriveApp.getFoldersByName(folderName);
    
    if (folders.hasNext()) {
      return folders.next().getId();
    }
    
    // สร้าง Folder ใหม่
    const folder = DriveApp.createFolder(folderName);
    return folder.getId();
    
  } catch (error) {
    Logger.log('❌ Error creating backup folder: ' + error.toString());
    return null;
  }
}

// ===========================
// SYSTEM INFO
// ===========================

/**
 * ดึง System Information
 */
function getSystemInfo() {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    
    return {
      version: API_VERSION,
      scriptId: ScriptApp.getScriptId(),
      spreadsheetId: SPREADSHEET_ID,
      spreadsheetUrl: ss.getUrl(),
      lastSync: new Date().toISOString(),
      timezone: Session.getScriptTimeZone(),
      quotaUsage: {
        serviceRunTime: 'Usage available',
        spreadsheetAccess: 'Available'
      }
    };
    
  } catch (error) {
    Logger.log('❌ Error getting system info: ' + error.toString());
    return null;
  }
}