/**
 * ============================================
 * SCHOOL FEES MANAGEMENT SYSTEM - ENHANCED VERSION
 * ============================================
 * Backend: Google Apps Script
 * Database: Google Sheets
 * Currency: ₹ INR
 * Timezone: IST
 * 
 * NEW FEATURES ADDED (v2.0):
 * 1. Pending Fees WhatsApp Reminder (Individual/Family/Class/Bulk)
 * 2. Notice/Announcement WhatsApp Broadcast
 * 3. Family Paid Month Green Tick (Session-wise)
 * 4. Enhanced UI/UX with new sidebar menus
 * 5. Security & Data Safety Rules
 * ============================================
 */

// ============================================
// CONFIGURATION
// ============================================
const CONFIG = {
  SHEET_ID: '12vBu0YmYi-BBkEqhKToxDKkkmBSj8XMAOUx9MVEjr3M',
  CURRENCY: '₹',
  TIMEZONE: 'Asia/Kolkata',
  DATE_FORMAT: 'dd-MM-yyyy',
  RECEIPT_PREFIX: '',
  STARTING_RECEIPT_NO: 2601,
  SESSION: '2025-26'
};

// ============================================
// SHEET NAMES AND COLUMNS
// ============================================
const SHEETS = {
  STUDENTS: {
    name: 'Students',
    columns: ['Register No', 'Student Name', 'Father Name', 'Father Mobile', 'Mother Mobile', 'Village', 'Family ID', 'Old Balance', 'Net Amount', 'Balance', 'Class', 'Status']
  },
  FEES_STRUCTURE: {
    name: 'Fees Structure',
    columns: ['Class', 'Monthly Tuition Fee', 'Admission Fee', 'Development Fee']
  },
  TRANSPORT_FEES: {
    name: 'Transport Fees',
    columns: ['Village', 'Monthly Transport Fee']
  },
  FEE_TRANSACTIONS: {
    name: 'Fee Transactions',
    columns: ['Receipt No', 'Register No', 'Student Name', 'Class', 'Month', 'Tuition Fee', 'Transport Fee', 'Tuition Discount %', 'Tuition Discount Amount', 'Net Payable', 'Amount Paid', 'Balance After Payment', 'Payment Mode', 'Paid Date', 'Collected By', 'Session', 'Family ID', 'Is Family Payment']
  },
  FAMILY_PAYMENTS: {
    name: 'Family Payments',
    columns: ['Family Receipt No', 'Family ID', 'Total Amount', 'Payment Date', 'Payment Mode', 'Collected By', 'Session', 'Student Count']
  },
  USERS: {
    name: 'Users',
    columns: ['Username', 'Password', 'Role', 'Register No']
  },
  SESSIONS: {
    name: 'Sessions',
    columns: ['Session Name', 'Active']
  },
  MONTHLY_STATUS: {
    name: 'Monthly Status',
    columns: ['Register No', 'Session', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December', 'January', 'February', 'March']
  },
  // NEW SHEETS FOR WHATSAPP FEATURES
  WHATSAPP_LOGS: {
    name: 'WhatsAppLogs',
    columns: ['Timestamp', 'Register No', 'Student Name', 'Mobile', 'Message', 'Sent By', 'Mode']
  },
  WHATSAPP_NOTICE_LOGS: {
    name: 'WhatsAppNoticeLogs',
    columns: ['Timestamp', 'Target', 'Target Value', 'Message', 'Total Numbers', 'Sent By']
  }
};

// ============================================
// WEB APP ENTRY POINT
// ============================================
function doGet(e) {
  // Initialize sheets on first run
  initializeSheets();
  
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('School Fees Management System')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0');
}

// ============================================
// SHEET INITIALIZATION
// ============================================
function initializeSheets() {
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
    
    // Check and create each sheet
    Object.keys(SHEETS).forEach(key => {
      const sheetConfig = SHEETS[key];
      let sheet = ss.getSheetByName(sheetConfig.name);
      
      if (!sheet) {
        sheet = ss.insertSheet(sheetConfig.name);
        // Add headers
        sheet.getRange(1, 1, 1, sheetConfig.columns.length)
          .setValues([sheetConfig.columns])
          .setFontWeight('bold')
          .setBackground('#4285f4')
          .setFontColor('white');
        
        // Freeze header row
        sheet.setFrozenRows(1);
        
        // Add default data for certain sheets
        if (key === 'SESSIONS') {
          sheet.getRange(2, 1, 1, 2).setValues([['2025-26', 'Yes']]);
          sheet.getRange(3, 1, 1, 2).setValues([['2026-27', 'No']]);
        }
        
        if (key === 'USERS') {
          // Create default admin user (password: admin123)
          const hashedPassword = hashPassword('admin123');
          sheet.getRange(2, 1, 1, 4).setValues([['admin', hashedPassword, 'Admin', '']]);
        }
        
        // Initialize Monthly Status sheet with default values
        if (key === 'MONTHLY_STATUS') {
          // Headers already set, no default data needed
        }
        
        // Initialize default fee structures for all classes
        if (key === 'FEES_STRUCTURE') {
          initializeDefaultFeeStructures(sheet);
        }
        
        Logger.log(`Created sheet: ${sheetConfig.name}`);
      }
    });
    
    // Always ensure default fee structures exist (even if sheet already existed)
    ensureDefaultFeeStructures();
    
    return { success: true, message: 'Sheets initialized successfully' };
  } catch (error) {
    Logger.log('Error initializing sheets: ' + error.toString());
    return { success: false, error: error.toString() };
  }
}

// ============================================
// DEFAULT FEE STRUCTURE INITIALIZATION
// ============================================

// Default fee values for all classes
const DEFAULT_FEE_STRUCTURE = {
  'Nursery': 1200,
  'LKG': 1200,
  'UKG': 1250,
  '1': 1300,
  '2': 1350,
  '3': 1400,
  '4': 1450,
  '5': 1500,
  '6': 1550,
  '7': 1600,
  '8': 1650,
  '9': 1700,
  '10': 1750,
  '11': 1800,
  '12': 1900
};

function initializeDefaultFeeStructures(sheet) {
  try {
    // Add all default fee structures
    const defaultFees = Object.keys(DEFAULT_FEE_STRUCTURE).map(className => {
      return [className, DEFAULT_FEE_STRUCTURE[className], 0, 0];
    });
    
    for (let i = 0; i < defaultFees.length; i++) {
      sheet.getRange(i + 2, 1, 1, 4).setValues([defaultFees[i]]);
    }
    
    Logger.log('Default fee structures initialized for all classes');
  } catch (error) {
    Logger.log('Error initializing default fee structures: ' + error.toString());
  }
}

/**
 * Check and add missing fee structures - can be called anytime
 */
function ensureDefaultFeeStructures() {
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
    let sheet = ss.getSheetByName(SHEETS.FEES_STRUCTURE.name);
    
    // Create sheet if it doesn't exist
    if (!sheet) {
      sheet = ss.insertSheet(SHEETS.FEES_STRUCTURE.name);
      sheet.getRange(1, 1, 1, 4)
        .setValues([['Class', 'Monthly Tuition Fee', 'Admission Fee', 'Development Fee']])
        .setFontWeight('bold')
        .setBackground('#4285f4')
        .setFontColor('white');
      sheet.setFrozenRows(1);
    }
    
    // Get existing classes
    const data = sheet.getDataRange().getValues();
    const existingClasses = [];
    for (let i = 1; i < data.length; i++) {
      if (data[i][0]) {
        existingClasses.push(data[i][0].toString());
      }
    }
    
    // Add missing fee structures
    let addedCount = 0;
    Object.keys(DEFAULT_FEE_STRUCTURE).forEach(className => {
      if (!existingClasses.includes(className)) {
        sheet.appendRow([className, DEFAULT_FEE_STRUCTURE[className], 0, 0]);
        addedCount++;
      }
    });
    
    if (addedCount > 0) {
      Logger.log(`Added ${addedCount} missing fee structures`);
    }
    
    return { success: true, addedCount: addedCount };
  } catch (error) {
    Logger.log('Error ensuring default fee structures: ' + error.toString());
    return { success: false, error: error.toString() };
  }
}

/**
 * Get or create fee structure for a class - auto-creates if not found
 */
function getOrCreateFeeStructure(className) {
  try {
    // First try to get existing
    let feeData = getFeesStructure(className);
    
    if (feeData) {
      return feeData;
    }
    
    // If not found, create default
    if (DEFAULT_FEE_STRUCTURE[className] !== undefined) {
      const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
      const sheet = ss.getSheetByName(SHEETS.FEES_STRUCTURE.name);
      
      if (sheet) {
        sheet.appendRow([className, DEFAULT_FEE_STRUCTURE[className], 0, 0]);
        Logger.log(`Auto-created fee structure for class ${className}`);
        
        return {
          class: className,
          monthlyTuitionFee: DEFAULT_FEE_STRUCTURE[className],
          admissionFee: 0,
          developmentFee: 0
        };
      }
    }
    
    return null;
  } catch (error) {
    Logger.log('Error in getOrCreateFeeStructure: ' + error.toString());
    return null;
  }
}

/**
 * PUBLIC: Initialize all missing fee structures - can be called from frontend
 */
function initializeMissingFeeStructures() {
  return ensureDefaultFeeStructures();
}

// ============================================
// AUTHENTICATION FUNCTIONS
// ============================================
function login(username, password) {
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
    const sheet = ss.getSheetByName(SHEETS.USERS.name);
    const data = sheet.getDataRange().getValues();
    
    // Skip header row
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === username) {
        const storedHash = data[i][1];
        const inputHash = hashPassword(password);
        
        if (storedHash === inputHash) {
          const user = {
            username: data[i][0],
            role: data[i][2],
            registerNo: data[i][3] || '',
            loginTime: new Date().toISOString()
          };
          
          // Create session
          const sessionToken = Utilities.getUuid();
          CacheService.getScriptCache().put(sessionToken, JSON.stringify(user), 21600); // 6 hours
          
          return { 
            success: true, 
            user: user,
            sessionToken: sessionToken
          };
        }
      }
    }
    
    return { success: false, message: 'Invalid username or password' };
  } catch (error) {
    return { success: false, error: error.toString() };
  }
}

function logout(sessionToken) {
  CacheService.getScriptCache().remove(sessionToken);
  return { success: true };
}

function validateSession(sessionToken) {
  const cached = CacheService.getScriptCache().get(sessionToken);
  if (cached) {
    return { valid: true, user: JSON.parse(cached) };
  }
  return { valid: false };
}

function hashPassword(password) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, password)
    .map(function(byte) {
      return (byte < 0 ? byte + 256 : byte).toString(16).padStart(2, '0');
    })
    .join('');
}

// ============================================
// USER MANAGEMENT
// ============================================
function createUser(username, password, role, registerNo) {
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
    const sheet = ss.getSheetByName(SHEETS.USERS.name);
    
    // Check if username exists
    const data = sheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === username) {
        return { success: false, message: 'Username already exists' };
      }
    }
    
    const hashedPassword = hashPassword(password);
    sheet.appendRow([username, hashedPassword, role, registerNo || '']);
    
    return { success: true, message: 'User created successfully' };
  } catch (error) {
    return { success: false, error: error.toString() };
  }
}

function getUsers() {
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
    const sheet = ss.getSheetByName(SHEETS.USERS.name);
    const data = sheet.getDataRange().getValues();
    
    const users = [];
    for (let i = 1; i < data.length; i++) {
      users.push({
        username: data[i][0],
        role: data[i][2],
        registerNo: data[i][3] || ''
      });
    }
    
    return { success: true, users: users };
  } catch (error) {
    return { success: false, error: error.toString() };
  }
}

function deleteUser(username) {
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
    const sheet = ss.getSheetByName(SHEETS.USERS.name);
    const data = sheet.getDataRange().getValues();
    
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === username) {
        sheet.deleteRow(i + 1);
        return { success: true, message: 'User deleted successfully' };
      }
    }
    
    return { success: false, message: 'User not found' };
  } catch (error) {
    return { success: false, error: error.toString() };
  }
}

// ============================================
// STUDENT MANAGEMENT - FIXED
// ============================================

/**
 * FIXED: Added server-side validation for fee calculation
 * Now properly validates class exists in fee structure before calculating
 */
function addStudent(studentData) {
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
    const sheet = ss.getSheetByName(SHEETS.STUDENTS.name);
    
    // Validate required fields
    if (!studentData.registerNo || !studentData.studentName || !studentData.class) {
      return { success: false, message: 'Register No, Student Name and Class are required' };
    }
    
    // Validate mobile numbers (must start with +91 or be 10 digits)
    if (studentData.fatherMobile) {
      const mobileValid = validateMobileNumber(studentData.fatherMobile);
      if (!mobileValid.valid) {
        return { success: false, message: 'Father Mobile: ' + mobileValid.message };
      }
      studentData.fatherMobile = mobileValid.formatted;
    }
    
    if (studentData.motherMobile) {
      const mobileValid = validateMobileNumber(studentData.motherMobile);
      if (!mobileValid.valid) {
        return { success: false, message: 'Mother Mobile: ' + mobileValid.message };
      }
      studentData.motherMobile = mobileValid.formatted;
    }
    
    // Check if register no already exists
    const data = sheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] == studentData.registerNo) {
        return { success: false, message: 'Register No already exists' };
      }
    }
    
    // FIXED: Calculate net amount with proper validation
    const feeCalculation = calculateStudentNetAmount(studentData.class, studentData.village, studentData.oldBalance || 0);
    
    if (!feeCalculation.valid) {
      return { success: false, message: feeCalculation.message };
    }
    
    sheet.appendRow([
      studentData.registerNo,
      studentData.studentName,
      studentData.fatherName || '',
      studentData.fatherMobile || '',
      studentData.motherMobile || '',
      studentData.village || '',
      studentData.familyId || '',
      feeCalculation.oldBalance,
      feeCalculation.netAmount,
      feeCalculation.totalBalance,
      studentData.class,
      studentData.status || 'Active'
    ]);
    
    // Initialize monthly status for the student
    initializeMonthlyStatus(studentData.registerNo, CONFIG.SESSION);
    
    return { success: true, message: 'Student added successfully', feeDetails: feeCalculation };
  } catch (error) {
    return { success: false, error: error.toString() };
  }
}

/**
 * NEW: Server-side fee calculation with validation
 * Prevents UI tampering and ensures accurate calculations
 * AUTO-CREATES missing fee structures using default values
 */
function calculateStudentNetAmount(className, village, oldBalance) {
  try {
    // Get or auto-create fee structure for the class
    const feesData = getOrCreateFeeStructure(className);
    
    if (!feesData) {
      return { 
        valid: false, 
        message: `Fee structure not found for class "${className}" and no default available.` 
      };
    }
    
    const monthlyTuition = feesData.monthlyTuitionFee || 0;
    
    // Get transport fee (optional - may be 0 if no transport)
    const transportData = getTransportFee(village);
    const monthlyTransport = transportData ? (transportData.monthlyTransportFee || 0) : 0;
    
    // Calculate annual amounts
    const annualTuition = monthlyTuition * 12;
    const annualTransport = monthlyTransport * 12;
    
    // Net amount = Tuition + Transport (annual)
    const netAmount = annualTuition + annualTransport;
    const parsedOldBalance = parseFloat(oldBalance) || 0;
    const totalBalance = netAmount + parsedOldBalance;
    
    return {
      valid: true,
      monthlyTuition: monthlyTuition,
      monthlyTransport: monthlyTransport,
      annualTuition: annualTuition,
      annualTransport: annualTransport,
      netAmount: netAmount,
      oldBalance: parsedOldBalance,
      totalBalance: totalBalance
    };
  } catch (error) {
    return { valid: false, message: 'Error calculating fees: ' + error.toString() };
  }
}

/**
 * NEW: Mobile number validation for +91 format
 */
function validateMobileNumber(mobile) {
  if (!mobile) return { valid: true, formatted: '' };
  
  // Remove all non-digit characters
  let digits = mobile.toString().replace(/\D/g, '');
  
  // If starts with 91 and has 12 digits, it's already formatted
  if (digits.startsWith('91') && digits.length === 12) {
    return { valid: true, formatted: '+91' + digits.substring(2) };
  }
  
  // If has 10 digits, add +91
  if (digits.length === 10) {
    return { valid: true, formatted: '+91' + digits };
  }
  
  // If has more than 10 digits but doesn't start with 91
  if (digits.length > 10 && !digits.startsWith('91')) {
    return { valid: false, message: 'Invalid mobile number format. Please enter 10 digit number.' };
  }
  
  return { valid: false, message: 'Mobile number must be 10 digits.' };
}

/**
 * NEW: Initialize monthly status tracking for a student
 */
function initializeMonthlyStatus(registerNo, session) {
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
    const sheet = ss.getSheetByName(SHEETS.MONTHLY_STATUS.name);
    
    // Check if already exists
    const data = sheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] == registerNo && data[i][1] === session) {
        return; // Already exists
      }
    }
    
    // Add new row with all months set to 'Unpaid'
    const row = [registerNo, session, 'Unpaid', 'Unpaid', 'Unpaid', 'Unpaid', 'Unpaid', 'Unpaid', 'Unpaid', 'Unpaid', 'Unpaid', 'Unpaid', 'Unpaid', 'Unpaid'];
    sheet.appendRow(row);
  } catch (error) {
    Logger.log('Error initializing monthly status: ' + error.toString());
  }
}

function updateStudent(registerNo, studentData) {
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
    const sheet = ss.getSheetByName(SHEETS.STUDENTS.name);
    const data = sheet.getDataRange().getValues();
    
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] == registerNo) {
        // Update row
        const row = i + 1;
        
        // FIXED: Recalculate fees with validation
        const feeCalculation = calculateStudentNetAmount(studentData.class, studentData.village, studentData.oldBalance || 0);
        
        if (!feeCalculation.valid) {
          return { success: false, message: feeCalculation.message };
        }
        
        // Get current balance to calculate new balance
        const currentBalance = parseFloat(data[i][9]) || 0;
        const currentNetAmount = parseFloat(data[i][8]) || 0;
        const paymentsMade = currentNetAmount - currentBalance; // Amount already paid
        
        // New balance = New Net Amount - Payments Made + Old Balance
        const newBalance = feeCalculation.netAmount - paymentsMade + feeCalculation.oldBalance;
        
        sheet.getRange(row, 2).setValue(studentData.studentName);
        sheet.getRange(row, 3).setValue(studentData.fatherName || '');
        sheet.getRange(row, 4).setValue(studentData.fatherMobile || '');
        sheet.getRange(row, 5).setValue(studentData.motherMobile || '');
        sheet.getRange(row, 6).setValue(studentData.village || '');
        sheet.getRange(row, 7).setValue(studentData.familyId || '');
        sheet.getRange(row, 8).setValue(feeCalculation.oldBalance);
        sheet.getRange(row, 9).setValue(feeCalculation.netAmount);
        sheet.getRange(row, 10).setValue(newBalance);
        sheet.getRange(row, 11).setValue(studentData.class);
        sheet.getRange(row, 12).setValue(studentData.status || 'Active');
        
        return { success: true, message: 'Student updated successfully' };
      }
    }
    
    return { success: false, message: 'Student not found' };
  } catch (error) {
    return { success: false, error: error.toString() };
  }
}

function deleteStudent(registerNo) {
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
    const sheet = ss.getSheetByName(SHEETS.STUDENTS.name);
    const data = sheet.getDataRange().getValues();
    
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] == registerNo) {
        sheet.deleteRow(i + 1);
        return { success: true, message: 'Student deleted successfully' };
      }
    }
    
    return { success: false, message: 'Student not found' };
  } catch (error) {
    return { success: false, error: error.toString() };
  }
}

function getStudents(filters) {
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
    const sheet = ss.getSheetByName(SHEETS.STUDENTS.name);
    const data = sheet.getDataRange().getValues();
    
    const students = [];
    for (let i = 1; i < data.length; i++) {
      let include = true;
      
      // Apply filters
      if (filters) {
        if (filters.class && data[i][10] !== filters.class) include = false;
        if (filters.status && data[i][11] !== filters.status) include = false;
        if (filters.village && data[i][5] !== filters.village) include = false;
        if (filters.familyId && data[i][6] !== filters.familyId) include = false;
        if (filters.search) {
          const searchLower = filters.search.toLowerCase();
          const searchable = [
            data[i][0].toString(), // Register No
            data[i][1].toString().toLowerCase(), // Student Name
            data[i][2].toString().toLowerCase(), // Father Name
            data[i][5].toString().toLowerCase() // Village
          ];
          if (!searchable.some(s => s.includes(searchLower))) include = false;
        }
      }
      
      if (include) {
        students.push({
          registerNo: data[i][0],
          studentName: data[i][1],
          fatherName: data[i][2],
          fatherMobile: data[i][3],
          motherMobile: data[i][4],
          village: data[i][5],
          familyId: data[i][6],
          oldBalance: data[i][7],
          netAmount: data[i][8],
          balance: data[i][9],
          class: data[i][10],
          status: data[i][11]
        });
      }
    }
    
    return { success: true, students: students };
  } catch (error) {
    return { success: false, error: error.toString() };
  }
}

function getStudentByRegisterNo(registerNo) {
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
    const sheet = ss.getSheetByName(SHEETS.STUDENTS.name);
    const data = sheet.getDataRange().getValues();
    
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] == registerNo) {
        return {
          success: true,
          student: {
            registerNo: data[i][0],
            studentName: data[i][1],
            fatherName: data[i][2],
            fatherMobile: data[i][3],
            motherMobile: data[i][4],
            village: data[i][5],
            familyId: data[i][6],
            oldBalance: data[i][7],
            netAmount: data[i][8],
            balance: data[i][9],
            class: data[i][10],
            status: data[i][11]
          }
        };
      }
    }
    
    return { success: false, message: 'Student not found' };
  } catch (error) {
    return { success: false, error: error.toString() };
  }
}

// ============================================
// FAMILY MANAGEMENT - FIXED
// ============================================

/**
 * FIXED: Get family details with all members and aggregated balance
 */
function getFamilyDetails(familyId) {
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
    const studentsSheet = ss.getSheetByName(SHEETS.STUDENTS.name);
    const studentsData = studentsSheet.getDataRange().getValues();
    
    const familyMembers = [];
    let totalBalance = 0;
    let totalNetAmount = 0;
    
    for (let i = 1; i < studentsData.length; i++) {
      if (studentsData[i][6] === familyId) {
        const member = {
          registerNo: studentsData[i][0],
          studentName: studentsData[i][1],
          fatherName: studentsData[i][2],
          fatherMobile: studentsData[i][3],
          motherMobile: studentsData[i][4],
          village: studentsData[i][5],
          class: studentsData[i][10],
          status: studentsData[i][11],
          netAmount: parseFloat(studentsData[i][8]) || 0,
          balance: parseFloat(studentsData[i][9]) || 0,
          oldBalance: parseFloat(studentsData[i][7]) || 0
        };
        familyMembers.push(member);
        totalBalance += member.balance;
        totalNetAmount += member.netAmount;
      }
    }
    
    if (familyMembers.length === 0) {
      return { success: false, message: 'No students found with this Family ID' };
    }
    
    return {
      success: true,
      family: {
        familyId: familyId,
        members: familyMembers,
        memberCount: familyMembers.length,
        totalBalance: totalBalance,
        totalNetAmount: totalNetAmount,
        totalPaid: totalNetAmount - totalBalance,
        primaryContact: familyMembers[0].fatherMobile || familyMembers[0].motherMobile
      }
    };
  } catch (error) {
    Logger.log('Error in getFamilyDetails: ' + error.toString());
    return { success: false, error: error.toString() };
  }
}

/**
 * FIXED: Get all families with aggregated data
 */
function getAllFamilies() {
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
    const studentsSheet = ss.getSheetByName(SHEETS.STUDENTS.name);
    const studentsData = studentsSheet.getDataRange().getValues();
    
    const families = {};
    
    for (let i = 1; i < studentsData.length; i++) {
      const familyId = studentsData[i][6];
      if (familyId) {
        if (!families[familyId]) {
          families[familyId] = {
            familyId: familyId,
            members: [],
            totalBalance: 0,
            totalNetAmount: 0,
            primaryContact: studentsData[i][3] || studentsData[i][4]
          };
        }
        
        const member = {
          registerNo: studentsData[i][0],
          studentName: studentsData[i][1],
          class: studentsData[i][10],
          balance: parseFloat(studentsData[i][9]) || 0,
          netAmount: parseFloat(studentsData[i][8]) || 0
        };
        
        families[familyId].members.push(member);
        families[familyId].totalBalance += member.balance;
        families[familyId].totalNetAmount += member.netAmount;
      }
    }
    
    return { 
      success: true, 
      families: Object.values(families).sort((a, b) => a.familyId.localeCompare(b.familyId))
    };
  } catch (error) {
    return { success: false, error: error.toString() };
  }
}

// ============================================
// BULK IMPORT/EXPORT
// ============================================
function bulkImportStudents(studentsData) {
  try {
    let successCount = 0;
    let errorCount = 0;
    const errors = [];
    
    for (const student of studentsData) {
      const result = addStudent(student);
      if (result.success) {
        successCount++;
      } else {
        errorCount++;
        errors.push(`${student.registerNo}: ${result.message || result.error}`);
      }
    }
    
    return {
      success: true,
      message: `Import completed. Success: ${successCount}, Failed: ${errorCount}`,
      details: errors
    };
  } catch (error) {
    return { success: false, error: error.toString() };
  }
}

function exportStudentsToCSV() {
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
    const sheet = ss.getSheetByName(SHEETS.STUDENTS.name);
    const data = sheet.getDataRange().getValues();
    
    let csv = '';
    for (let i = 0; i < data.length; i++) {
      csv += data[i].join(',') + '\n';
    }
    
    return { success: true, csv: csv };
  } catch (error) {
    return { success: false, error: error.toString() };
  }
}

// ============================================
// FEES STRUCTURE
// ============================================
function addFeesStructure(className, monthlyTuitionFee) {
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
    const sheet = ss.getSheetByName(SHEETS.FEES_STRUCTURE.name);
    
    // Check if class already exists
    const data = sheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === className) {
        // Update existing
        sheet.getRange(i + 1, 2).setValue(monthlyTuitionFee);
        return { success: true, message: 'Fees structure updated' };
      }
    }
    
    sheet.appendRow([className, monthlyTuitionFee, 0, 0]);
    return { success: true, message: 'Fees structure added' };
  } catch (error) {
    return { success: false, error: error.toString() };
  }
}

function getFeesStructure(className) {
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
    const sheet = ss.getSheetByName(SHEETS.FEES_STRUCTURE.name);
    const data = sheet.getDataRange().getValues();
    
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === className) {
        return {
          class: data[i][0],
          monthlyTuitionFee: parseFloat(data[i][1]) || 0,
          admissionFee: parseFloat(data[i][2]) || 0,
          developmentFee: parseFloat(data[i][3]) || 0
        };
      }
    }
    
    return null;
  } catch (error) {
    return null;
  }
}

function getAllFeesStructure() {
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
    const sheet = ss.getSheetByName(SHEETS.FEES_STRUCTURE.name);
    const data = sheet.getDataRange().getValues();
    
    const fees = [];
    for (let i = 1; i < data.length; i++) {
      fees.push({
        class: data[i][0],
        monthlyTuitionFee: parseFloat(data[i][1]) || 0,
        admissionFee: parseFloat(data[i][2]) || 0,
        developmentFee: parseFloat(data[i][3]) || 0
      });
    }
    
    return { success: true, fees: fees };
  } catch (error) {
    return { success: false, error: error.toString() };
  }
}

// ============================================
// TRANSPORT FEES
// ============================================
function addTransportFee(village, monthlyTransportFee) {
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
    const sheet = ss.getSheetByName(SHEETS.TRANSPORT_FEES.name);
    
    // Check if village already exists
    const data = sheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === village) {
        sheet.getRange(i + 1, 2).setValue(monthlyTransportFee);
        return { success: true, message: 'Transport fee updated' };
      }
    }
    
    sheet.appendRow([village, monthlyTransportFee]);
    return { success: true, message: 'Transport fee added' };
  } catch (error) {
    return { success: false, error: error.toString() };
  }
}

function getTransportFee(village) {
  try {
    if (!village) return null;
    
    const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
    const sheet = ss.getSheetByName(SHEETS.TRANSPORT_FEES.name);
    const data = sheet.getDataRange().getValues();
    
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === village) {
        return {
          village: data[i][0],
          monthlyTransportFee: parseFloat(data[i][1]) || 0
        };
      }
    }
    
    return null;
  } catch (error) {
    return null;
  }
}

function getAllTransportFees() {
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
    const sheet = ss.getSheetByName(SHEETS.TRANSPORT_FEES.name);
    const data = sheet.getDataRange().getValues();
    
    const fees = [];
    for (let i = 1; i < data.length; i++) {
      fees.push({
        village: data[i][0],
        monthlyTransportFee: parseFloat(data[i][1]) || 0
      });
    }
    
    return { success: true, fees: fees };
  } catch (error) {
    return { success: false, error: error.toString() };
  }
}

// ============================================
// FEE COLLECTION - FIXED
// ============================================

/**
 * FIXED: Enhanced fee collection with proper month tracking
 */
function collectFee(feeData) {
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
    const transactionsSheet = ss.getSheetByName(SHEETS.FEE_TRANSACTIONS.name);
    const studentsSheet = ss.getSheetByName(SHEETS.STUDENTS.name);
    
    // Get student details first
    const studentResult = getStudentByRegisterNo(feeData.registerNo);
    if (!studentResult.success) {
      return { success: false, message: 'Student not found' };
    }
    const student = studentResult.student;
    
    // Check if this is a multiple month fee collection
    const months = feeData.months || [feeData.month];
    const isMultipleMonths = months && months.length > 1;
    
    // Calculate amounts - FIXED: Proper calculation with validation
    const monthlyTuition = parseFloat(feeData.tuitionFee) || 0;
    const monthlyTransport = parseFloat(feeData.transportFee) || 0;
    const monthCount = isMultipleMonths ? months.length : 1;
    
    const tuitionFee = monthlyTuition * monthCount;
    const transportFee = monthlyTransport * monthCount;
    const tuitionDiscountPercent = parseFloat(feeData.tuitionDiscountPercent) || 0;
    const tuitionDiscountAmount = (tuitionFee * tuitionDiscountPercent / 100);
    const netPayable = tuitionFee + transportFee - tuitionDiscountAmount;
    const amountPaid = parseFloat(feeData.amountPaid) || 0;
    
    // Calculate new balance
    const currentBalance = parseFloat(student.balance) || 0;
    const balanceAfterPayment = currentBalance - amountPaid;
    
    // Get next receipt number
    const receiptNo = getNextReceiptNo();
    
    // Format month display
    const monthDisplay = isMultipleMonths ? months.join(', ') : (feeData.month || '');
    
    // Add transaction - FIXED: Added Family ID and Is Family Payment columns
    const paidDate = feeData.paidDate || Utilities.formatDate(new Date(), CONFIG.TIMEZONE, CONFIG.DATE_FORMAT);
    const session = feeData.session || CONFIG.SESSION;
    
    transactionsSheet.appendRow([
      receiptNo,
      feeData.registerNo,
      student.studentName,
      student.class,
      monthDisplay,
      tuitionFee,
      transportFee,
      tuitionDiscountPercent,
      tuitionDiscountAmount,
      netPayable,
      amountPaid,
      balanceAfterPayment,
      feeData.paymentMode || 'Cash',
      paidDate,
      feeData.collectedBy || '',
      session,
      student.familyId || '',  // Family ID column
      feeData.isFamilyPayment ? 'Yes' : 'No'  // Is Family Payment column
    ]);
    
    // FIXED: Update monthly status for each paid month
    for (const month of months) {
      updateMonthlyStatus(feeData.registerNo, session, month, 'Paid');
    }
    
    // Update student balance
    const studentData = studentsSheet.getDataRange().getValues();
    for (let i = 1; i < studentData.length; i++) {
      if (studentData[i][0] == feeData.registerNo) {
        studentsSheet.getRange(i + 1, 10).setValue(balanceAfterPayment);
        break;
      }
    }
    
    return {
      success: true,
      message: 'Fee collected successfully',
      receiptNo: receiptNo,
      transaction: {
        receiptNo: receiptNo,
        registerNo: feeData.registerNo,
        studentName: student.studentName,
        class: student.class,
        month: monthDisplay,
        months: months,
        tuitionFee: tuitionFee,
        transportFee: transportFee,
        tuitionDiscountPercent: tuitionDiscountPercent,
        tuitionDiscountAmount: tuitionDiscountAmount,
        netPayable: netPayable,
        amountPaid: amountPaid,
        balanceAfterPayment: balanceAfterPayment,
        paymentMode: feeData.paymentMode,
        paidDate: paidDate,
        collectedBy: feeData.collectedBy,
        session: session,
        familyId: student.familyId
      }
    };
  } catch (error) {
    Logger.log('Error in collectFee: ' + error.toString());
    return { success: false, error: error.toString() };
  }
}

/**
 * NEW: Update monthly payment status
 */
function updateMonthlyStatus(registerNo, session, month, status) {
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
    const sheet = ss.getSheetByName(SHEETS.MONTHLY_STATUS.name);
    const data = sheet.getDataRange().getValues();
    
    const monthColumns = {
      'April': 2, 'May': 3, 'June': 4, 'July': 5, 'August': 6, 'September': 7,
      'October': 8, 'November': 9, 'December': 10, 'January': 11, 'February': 12, 'March': 13
    };
    
    const colIndex = monthColumns[month];
    if (!colIndex) return;
    
    // Find and update the row
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] == registerNo && data[i][1] === session) {
        sheet.getRange(i + 1, colIndex + 1).setValue(status);
        return;
      }
    }
    
    // If not found, create new entry
    const newRow = [registerNo, session, 'Unpaid', 'Unpaid', 'Unpaid', 'Unpaid', 'Unpaid', 'Unpaid', 'Unpaid', 'Unpaid', 'Unpaid', 'Unpaid', 'Unpaid', 'Unpaid'];
    newRow[colIndex] = status;
    sheet.appendRow(newRow);
  } catch (error) {
    Logger.log('Error updating monthly status: ' + error.toString());
  }
}

function getNextReceiptNo() {
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
    const sheet = ss.getSheetByName(SHEETS.FEE_TRANSACTIONS.name);
    const data = sheet.getDataRange().getValues();
    
    let maxReceiptNo = CONFIG.STARTING_RECEIPT_NO - 1;
    
    for (let i = 1; i < data.length; i++) {
      const receiptNo = parseInt(data[i][0]);
      if (!isNaN(receiptNo) && receiptNo > maxReceiptNo) {
        maxReceiptNo = receiptNo;
      }
    }
    
    return maxReceiptNo + 1;
  } catch (error) {
    return CONFIG.STARTING_RECEIPT_NO;
  }
}

function getTransactions(filters) {
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
    const sheet = ss.getSheetByName(SHEETS.FEE_TRANSACTIONS.name);
    const data = sheet.getDataRange().getValues();
    
    const transactions = [];
    for (let i = 1; i < data.length; i++) {
      let include = true;
      
      if (filters && Object.keys(filters).length > 0) {
        if (filters.registerNo && data[i][1] != filters.registerNo) include = false;
        if (filters.session && data[i][15] !== filters.session) include = false;
        if (filters.familyId && data[i][16] !== filters.familyId) include = false;
        
        // Date filtering with proper parsing
        if (filters.fromDate && data[i][13]) {
          const rowDate = parseDate(data[i][13]);
          const fromDate = new Date(filters.fromDate);
          if (rowDate && rowDate < fromDate) include = false;
        }
        if (filters.toDate && data[i][13]) {
          const rowDate = parseDate(data[i][13]);
          const toDate = new Date(filters.toDate);
          toDate.setHours(23, 59, 59, 999); // End of day
          if (rowDate && rowDate > toDate) include = false;
        }
      }
      
      if (include) {
        transactions.push({
          receiptNo: data[i][0],
          registerNo: data[i][1],
          studentName: data[i][2],
          class: data[i][3],
          month: data[i][4],
          tuitionFee: parseFloat(data[i][5]) || 0,
          transportFee: parseFloat(data[i][6]) || 0,
          tuitionDiscountPercent: parseFloat(data[i][7]) || 0,
          tuitionDiscountAmount: parseFloat(data[i][8]) || 0,
          netPayable: parseFloat(data[i][9]) || 0,
          amountPaid: parseFloat(data[i][10]) || 0,
          balanceAfterPayment: parseFloat(data[i][11]) || 0,
          paymentMode: data[i][12],
          paidDate: formatDateForDisplay(data[i][13]),
          collectedBy: data[i][14],
          session: data[i][15],
          familyId: data[i][16] || '',
          isFamilyPayment: data[i][17] === 'Yes'
        });
      }
    }
    
    // Sort by receipt number descending (newest first)
    transactions.sort((a, b) => b.receiptNo - a.receiptNo);
    
    return { success: true, transactions: transactions };
  } catch (error) {
    Logger.log('Error in getTransactions: ' + error.toString());
    return { success: false, error: error.toString() };
  }
}

// Helper function to parse dates from various formats
function parseDate(dateValue) {
  if (!dateValue) return null;
  if (dateValue instanceof Date) return dateValue;
  
  // Try parsing dd-MM-yyyy format
  const parts = dateValue.toString().split('-');
  if (parts.length === 3) {
    const day = parseInt(parts[0]);
    const month = parseInt(parts[1]) - 1;
    const year = parseInt(parts[2]);
    if (!isNaN(day) && !isNaN(month) && !isNaN(year)) {
      return new Date(year, month, day);
    }
  }
  
  // Fallback to standard parsing
  const parsed = new Date(dateValue);
  return isNaN(parsed.getTime()) ? null : parsed;
}

// Helper function to format date for display
function formatDateForDisplay(dateValue) {
  if (!dateValue) return '';
  if (dateValue instanceof Date) {
    return Utilities.formatDate(dateValue, CONFIG.TIMEZONE, CONFIG.DATE_FORMAT);
  }
  return dateValue.toString();
}

function getReceipt(receiptNo) {
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
    const sheet = ss.getSheetByName(SHEETS.FEE_TRANSACTIONS.name);
    const data = sheet.getDataRange().getValues();
    
    Logger.log('Looking for receipt: ' + receiptNo);
    
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] == receiptNo) {
        Logger.log('Receipt found at row: ' + i);
        
        // Get student details for mobile numbers
        const studentResult = getStudentByRegisterNo(data[i][1]);
        const student = studentResult.success ? studentResult.student : {};
        
        return {
          success: true,
          receipt: {
            receiptNo: parseInt(data[i][0]) || data[i][0],
            registerNo: data[i][1],
            studentName: data[i][2],
            class: data[i][3],
            month: data[i][4],
            tuitionFee: parseFloat(data[i][5]) || 0,
            transportFee: parseFloat(data[i][6]) || 0,
            tuitionDiscountPercent: parseFloat(data[i][7]) || 0,
            tuitionDiscountAmount: parseFloat(data[i][8]) || 0,
            netPayable: parseFloat(data[i][9]) || 0,
            amountPaid: parseFloat(data[i][10]) || 0,
            balanceAfterPayment: parseFloat(data[i][11]) || 0,
            paymentMode: data[i][12],
            paidDate: formatDateForDisplay(data[i][13]),
            collectedBy: data[i][14],
            session: data[i][15],
            familyId: data[i][16] || '',
            isFamilyPayment: data[i][17] === 'Yes',
            fatherMobile: student.fatherMobile || '',
            motherMobile: student.motherMobile || ''
          }
        };
      }
    }
    
    Logger.log('Receipt not found: ' + receiptNo);
    return { success: false, message: 'Receipt not found' };
  } catch (error) {
    Logger.log('Error in getReceipt: ' + error.toString());
    return { success: false, error: error.toString() };
  }
}

// ============================================
// FAMILY FEE COLLECTION - ENHANCED WITH ALL SINGLE STUDENT FEATURES
// ============================================

/**
 * ENHANCED: Family fee collection with ALL features from single student account:
 * - Month selection with paid status tracking
 * - Tuition fee, transport fee, discount support
 * - Net payable calculation
 * - Balance after payment tracking
 * - Detailed receipt with all fee breakdown
 */
function collectFamilyFee(familyId, feeData) {
  try {
    Logger.log('Starting family fee collection for family: ' + familyId);
    
    // Get family details
    const familyResult = getFamilyDetails(familyId);
    if (!familyResult.success) {
      return familyResult;
    }
    
    const family = familyResult.family;
    const totalAmountPaid = parseFloat(feeData.amountPaid) || 0;
    
    if (totalAmountPaid <= 0) {
      return { success: false, message: 'Amount paid must be greater than 0' };
    }
    
    // Get months array
    const months = feeData.months || [feeData.month];
    const monthCount = months.length;
    
    // Calculate family-level fee breakdown (same as single student)
    const monthlyTuition = parseFloat(feeData.tuitionFee) || 0;
    const monthlyTransport = parseFloat(feeData.transportFee) || 0;
    const tuitionDiscountPercent = parseFloat(feeData.tuitionDiscountPercent) || 0;
    
    // Calculate totals for all months
    const totalTuitionFee = monthlyTuition * monthCount;
    const totalTransportFee = monthlyTransport * monthCount;
    const tuitionDiscountAmount = (totalTuitionFee * tuitionDiscountPercent / 100);
    const netPayable = totalTuitionFee + totalTransportFee - tuitionDiscountAmount;
    
    // Validate amount paid doesn't exceed net payable (optional check)
    if (totalAmountPaid > netPayable) {
      Logger.log('Warning: Amount paid exceeds net payable for family');
    }
    
    // Calculate distribution
    const members = family.members.filter(m => m.balance > 0); // Only members with balance due
    
    if (members.length === 0) {
      return { success: false, message: 'No family members have outstanding balance' };
    }
    
    // Distribute amount proportionally or sequentially
    let remainingAmount = totalAmountPaid;
    const memberPayments = [];
    const receiptNos = [];
    let totalTuitionDistributed = 0;
    let totalTransportDistributed = 0;
    let totalDiscountDistributed = 0;
    
    // Sort members by balance (highest first) for fair distribution
    members.sort((a, b) => b.balance - a.balance);
    
    for (const member of members) {
      if (remainingAmount <= 0) break;
      
      const memberBalance = member.balance;
      const amountForMember = Math.min(memberBalance, remainingAmount);
      
      if (amountForMember > 0) {
        // Calculate proportional fees for this member based on their contribution
        const memberRatio = amountForMember / totalAmountPaid;
        const memberTuition = totalTuitionFee * memberRatio;
        const memberTransport = totalTransportFee * memberRatio;
        const memberDiscount = tuitionDiscountAmount * memberRatio;
        
        totalTuitionDistributed += memberTuition;
        totalTransportDistributed += memberTransport;
        totalDiscountDistributed += memberDiscount;
        
        const memberFeeData = {
          registerNo: member.registerNo,
          month: feeData.month,
          months: months,
          session: feeData.session || CONFIG.SESSION,
          tuitionFee: memberTuition / monthCount, // Monthly amount for storage
          transportFee: memberTransport / monthCount, // Monthly amount for storage
          tuitionDiscountPercent: tuitionDiscountPercent,
          amountPaid: amountForMember,
          paymentMode: feeData.paymentMode,
          paidDate: feeData.paidDate,
          collectedBy: feeData.collectedBy,
          isFamilyPayment: true
        };
        
        const result = collectFee(memberFeeData);
        if (result.success) {
          memberPayments.push({
            registerNo: member.registerNo,
            studentName: member.studentName,
            class: member.class,
            amountPaid: amountForMember,
            balanceAfterPayment: result.transaction.balanceAfterPayment,
            receiptNo: result.receiptNo,
            tuitionFee: memberTuition,
            transportFee: memberTransport,
            discountAmount: memberDiscount
          });
          receiptNos.push(result.receiptNo);
          remainingAmount -= amountForMember;
        }
      }
    }
    
    // Generate family receipt number
    const familyReceiptNo = 'F' + getNextReceiptNo();
    
    // Record family payment
    const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
    const familySheet = ss.getSheetByName(SHEETS.FAMILY_PAYMENTS.name);
    
    familySheet.appendRow([
      familyReceiptNo,
      familyId,
      totalAmountPaid,
      feeData.paidDate || Utilities.formatDate(new Date(), CONFIG.TIMEZONE, CONFIG.DATE_FORMAT),
      feeData.paymentMode || 'Cash',
      feeData.collectedBy || '',
      feeData.session || CONFIG.SESSION,
      memberPayments.length
    ]);
    
    // Calculate final family-level summary (same format as single student receipt)
    const monthDisplay = months.join(', ');
    const totalBalanceAfterPayment = family.totalBalance - totalAmountPaid;
    
    return {
      success: true,
      message: `Family fee collected successfully. Payment distributed across ${memberPayments.length} member(s).`,
      familyReceiptNo: familyReceiptNo,
      individualReceipts: receiptNos,
      memberPayments: memberPayments,
      totalAmountPaid: totalAmountPaid,
      familyId: familyId,
      remainingBalance: totalBalanceAfterPayment,
      // All fee breakdown details (same as single student)
      transaction: {
        receiptNo: familyReceiptNo,
        familyId: familyId,
        month: monthDisplay,
        months: months,
        tuitionFee: totalTuitionDistributed,
        transportFee: totalTransportDistributed,
        tuitionDiscountPercent: tuitionDiscountPercent,
        tuitionDiscountAmount: tuitionDiscountAmount,
        netPayable: netPayable,
        amountPaid: totalAmountPaid,
        balanceAfterPayment: totalBalanceAfterPayment,
        paymentMode: feeData.paymentMode,
        paidDate: feeData.paidDate || Utilities.formatDate(new Date(), CONFIG.TIMEZONE, CONFIG.DATE_FORMAT),
        collectedBy: feeData.collectedBy,
        session: feeData.session || CONFIG.SESSION,
        memberCount: memberPayments.length,
        isFamilyPayment: true
      }
    };
  } catch (error) {
    Logger.log('Error in collectFamilyFee: ' + error.toString());
    return { success: false, error: error.toString() };
  }
}

/**
 * NEW: Get family payment history
 */
function getFamilyPaymentHistory(familyId) {
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
    const sheet = ss.getSheetByName(SHEETS.FAMILY_PAYMENTS.name);
    const data = sheet.getDataRange().getValues();
    
    const payments = [];
    for (let i = 1; i < data.length; i++) {
      if (data[i][1] === familyId) {
        payments.push({
          familyReceiptNo: data[i][0],
          familyId: data[i][1],
          totalAmount: parseFloat(data[i][2]) || 0,
          paymentDate: formatDateForDisplay(data[i][3]),
          paymentMode: data[i][4],
          collectedBy: data[i][5],
          session: data[i][6],
          studentCount: parseInt(data[i][7]) || 0
        });
      }
    }
    
    return { success: true, payments: payments };
  } catch (error) {
    return { success: false, error: error.toString() };
  }
}

// ============================================
// PDF RECEIPT GENERATION
// ============================================
function generatePDFReceipt(receiptNo) {
  try {
    const receiptResult = getReceipt(receiptNo);
    if (!receiptResult.success) {
      return receiptResult;
    }
    
    const receipt = receiptResult.receipt;
    
    // Create HTML for PDF
    const html = `
      <!DOCTYPE html>
      <html>
      <head>
        <style>
          body { font-family: Arial, sans-serif; margin: 20px; }
          .receipt { border: 2px solid #333; padding: 20px; max-width: 600px; margin: 0 auto; }
          .header { text-align: center; border-bottom: 2px solid #333; padding-bottom: 10px; margin-bottom: 20px; }
          .school-name { font-size: 24px; font-weight: bold; }
          .receipt-title { font-size: 18px; margin-top: 10px; }
          .receipt-no { color: #d32f2f; font-weight: bold; }
          .details { margin: 20px 0; }
          .row { display: flex; justify-content: space-between; margin: 8px 0; }
          .label { font-weight: bold; }
          .amount { font-size: 18px; font-weight: bold; color: #2e7d32; }
          .footer { margin-top: 30px; text-align: center; font-size: 12px; }
          .signature { margin-top: 50px; display: flex; justify-content: space-between; }
          .signature-line { border-top: 1px solid #333; width: 150px; text-align: center; padding-top: 5px; }
          table { width: 100%; border-collapse: collapse; margin: 15px 0; }
          th, td { border: 1px solid #333; padding: 8px; text-align: left; }
          th { background-color: #f5f5f5; }
          .total-row { font-weight: bold; background-color: #e3f2fd; }
        </style>
      </head>
      <body>
        <div class="receipt">
          <div class="header">
            <div class="school-name">AARYAVART SR. SEC SCHOOL</div>
            <div>DEOBAN,KHERI SHERU (KAITHAL-HR)</div>
            <div>Phone: +91 7404374274</div>
            <div class="receipt-title">FEE RECEIPT</div>
            <div class="receipt-no">Receipt No: ${receipt.receiptNo}</div>
          </div>
          
          <div class="details">
            <div class="row">
              <span><span class="label">Date:</span> ${receipt.paidDate}</span>
              <span><span class="label">Session:</span> ${receipt.session}</span>
            </div>
            <div class="row">
              <span><span class="label">Register No:</span> ${receipt.registerNo}</span>
              <span><span class="label">Class:</span> ${receipt.class}</span>
            </div>
            <div class="row">
              <span class="label">Student Name:</span>
              <span>${receipt.studentName}</span>
            </div>
            <div class="row">
              <span class="label">Month:</span>
              <span>${receipt.month || 'N/A'}</span>
            </div>
            ${receipt.familyId ? `
            <div class="row">
              <span class="label">Family ID:</span>
              <span>${receipt.familyId}</span>
            </div>
            ` : ''}
          </div>
          
          <table>
            <tr>
              <th>Description</th>
              <th>Amount (₹)</th>
            </tr>
            <tr>
              <td>Tuition Fee</td>
              <td>${receipt.tuitionFee.toFixed(2)}</td>
            </tr>
            <tr>
              <td>Transport Fee</td>
              <td>${receipt.transportFee.toFixed(2)}</td>
            </tr>
            ${receipt.tuitionDiscountAmount > 0 ? `
            <tr>
              <td>Discount (${receipt.tuitionDiscountPercent}%)</td>
              <td>-${receipt.tuitionDiscountAmount.toFixed(2)}</td>
            </tr>
            ` : ''}
            <tr class="total-row">
              <td>Net Payable</td>
              <td>₹${receipt.netPayable.toFixed(2)}</td>
            </tr>
            <tr class="total-row" style="background-color: #c8e6c9;">
              <td>Amount Paid</td>
              <td>₹${receipt.amountPaid.toFixed(2)}</td>
            </tr>
            <tr>
              <td>Balance</td>
              <td>₹${receipt.balanceAfterPayment.toFixed(2)}</td>
            </tr>
          </table>
          
          <div class="row">
            <span><span class="label">Payment Mode:</span> ${receipt.paymentMode}</span>
          </div>
          
          <div class="signature">
            <div>
              <div class="signature-line">Parent/Guardian</div>
            </div>
            <div>
              <div class="signature-line">Authorized Signatory</div>
            </div>
          </div>
          
          <div class="footer">
            <p>This is a computer generated receipt.</p>
            <p>Thank you for your payment!</p>
          </div>
        </div>
      </body>
      </html>
    `;
    
    // Convert to PDF
    const blob = Utilities.newBlob(html, 'text/html', 'receipt.html');
    const pdf = blob.getAs('application/pdf');
    
    // Save to Drive and get URL
    const fileName = `Receipt_${receiptNo}_${receipt.registerNo}.pdf`;
    const file = DriveApp.createFile(pdf.setName(fileName));
    
    return {
      success: true,
      pdfUrl: file.getUrl(),
      pdfId: file.getId(),
      downloadUrl: file.getDownloadUrl()
    };
  } catch (error) {
    return { success: false, error: error.toString() };
  }
}

// ============================================
// SESSION MANAGEMENT
// ============================================
function getSessions() {
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
    const sheet = ss.getSheetByName(SHEETS.SESSIONS.name);
    const data = sheet.getDataRange().getValues();
    
    const sessions = [];
    for (let i = 1; i < data.length; i++) {
      sessions.push({
        sessionName: data[i][0],
        active: data[i][1] === 'Yes'
      });
    }
    
    return { success: true, sessions: sessions };
  } catch (error) {
    return { success: false, error: error.toString() };
  }
}

function addSession(sessionName) {
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
    const sheet = ss.getSheetByName(SHEETS.SESSIONS.name);
    
    sheet.appendRow([sessionName, 'No']);
    return { success: true, message: 'Session added' };
  } catch (error) {
    return { success: false, error: error.toString() };
  }
}

function setActiveSession(sessionName) {
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
    const sheet = ss.getSheetByName(SHEETS.SESSIONS.name);
    const data = sheet.getDataRange().getValues();
    
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === sessionName) {
        sheet.getRange(i + 1, 2).setValue('Yes');
      } else {
        sheet.getRange(i + 1, 2).setValue('No');
      }
    }
    
    return { success: true, message: 'Active session updated' };
  } catch (error) {
    return { success: false, error: error.toString() };
  }
}

// ============================================
// SESSION UPGRADE (PROMOTE STUDENTS) - FIXED
// ============================================

/**
 * FIXED: Session upgrade now properly handles:
 * - Carrying forward unpaid balances
 * - Creating new monthly status records for new session
 * - Preserving payment history
 * - Resetting month status for new session
 */
function upgradeSession(newSession) {
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
    const studentsSheet = ss.getSheetByName(SHEETS.STUDENTS.name);
    const data = studentsSheet.getDataRange().getValues();
    
    const classOrder = ['Nursery', 'LKG', 'UKG', '1', '2', '3', '4', '5', '6', '7', '8', '9', '10', '11', '12'];
    
    let promotedCount = 0;
    let errors = [];
    
    for (let i = 1; i < data.length; i++) {
      try {
        const currentClass = data[i][10];
        const currentBalance = parseFloat(data[i][9]) || 0;
        const currentNetAmount = parseFloat(data[i][8]) || 0;
        const currentIndex = classOrder.indexOf(currentClass);
        
        if (currentIndex >= 0 && currentIndex < classOrder.length - 1) {
          const nextClass = classOrder[currentIndex + 1];
          
          // Get new class fees
          const newFeesData = getFeesStructure(nextClass);
          if (!newFeesData) {
            errors.push(`Row ${i}: Fee structure not found for class ${nextClass}`);
            continue;
          }
          
          const transportData = getTransportFee(data[i][5]); // Village
          
          const newMonthlyTuition = newFeesData.monthlyTuitionFee || 0;
          const newMonthlyTransport = transportData ? (transportData.monthlyTransportFee || 0) : 0;
          
          // Calculate new annual fee for new class
          const newNetAmount = (newMonthlyTuition + newMonthlyTransport) * 12;
          
          // FIXED: Carry forward pending balance + add new session fees
          // Unpaid amount from previous session becomes old balance
          const unpaidAmount = Math.max(0, currentBalance);
          const newBalance = unpaidAmount + newNetAmount;
          
          // Update student record
          studentsSheet.getRange(i + 1, 9).setValue(newNetAmount);  // Net Amount (new session)
          studentsSheet.getRange(i + 1, 10).setValue(newBalance);   // Balance (old unpaid + new)
          studentsSheet.getRange(i + 1, 11).setValue(nextClass);    // Class
          studentsSheet.getRange(i + 1, 8).setValue(unpaidAmount);  // Old Balance (carried forward)
          
          // FIXED: Initialize monthly status for new session
          initializeMonthlyStatus(data[i][0], newSession);
          
          promotedCount++;
        }
      } catch (studentError) {
        errors.push(`Row ${i}: ${studentError.toString()}`);
        Logger.log('Error processing student row ' + i + ': ' + studentError.toString());
      }
    }
    
    // Update active session
    setActiveSession(newSession);
    
    // Update CONFIG session
    CONFIG.SESSION = newSession;
    
    return {
      success: true,
      message: `Session upgraded to ${newSession}. ${promotedCount} students promoted to next class with new fees added.`,
      errors: errors.length > 0 ? errors : null,
      newSession: newSession
    };
  } catch (error) {
    Logger.log('Error in upgradeSession: ' + error.toString());
    return { success: false, error: error.toString() };
  }
}

// ============================================
// DASHBOARD STATS
// ============================================
function getDashboardStats() {
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
    
    // Get student stats
    const studentsSheet = ss.getSheetByName(SHEETS.STUDENTS.name);
    const studentsData = studentsSheet.getDataRange().getValues();
    
    let totalStudents = 0;
    let activeStudents = 0;
    let inactiveStudents = 0;
    let totalBalance = 0;
    
    for (let i = 1; i < studentsData.length; i++) {
      totalStudents++;
      if (studentsData[i][11] === 'Active') {
        activeStudents++;
      } else {
        inactiveStudents++;
      }
      totalBalance += parseFloat(studentsData[i][9]) || 0;
    }
    
    // Get transaction stats
    const transactionsSheet = ss.getSheetByName(SHEETS.FEE_TRANSACTIONS.name);
    const transactionsData = transactionsSheet.getDataRange().getValues();
    
    let totalTransactions = 0;
    let totalCollected = 0;
    const today = Utilities.formatDate(new Date(), CONFIG.TIMEZONE, CONFIG.DATE_FORMAT);
    let todayCollection = 0;
    
    for (let i = 1; i < transactionsData.length; i++) {
      totalTransactions++;
      totalCollected += parseFloat(transactionsData[i][10]) || 0;
      if (transactionsData[i][13] === today) {
        todayCollection += parseFloat(transactionsData[i][10]) || 0;
      }
    }
    
    return {
      success: true,
      stats: {
        totalStudents: totalStudents,
        activeStudents: activeStudents,
        inactiveStudents: inactiveStudents,
        totalBalance: totalBalance,
        totalTransactions: totalTransactions,
        totalCollected: totalCollected,
        todayCollection: todayCollection
      }
    };
  } catch (error) {
    return { success: false, error: error.toString() };
  }
}

// ============================================
// UTILITY FUNCTIONS
// ============================================
function getUniqueValues(sheetName, columnIndex) {
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
    const sheet = ss.getSheetByName(sheetName);
    const data = sheet.getDataRange().getValues();
    
    const values = new Set();
    for (let i = 1; i < data.length; i++) {
      if (data[i][columnIndex]) {
        values.add(data[i][columnIndex]);
      }
    }
    
    return { success: true, values: Array.from(values) };
  } catch (error) {
    return { success: false, error: error.toString() };
  }
}

function getClasses() {
  return getUniqueValues(SHEETS.STUDENTS.name, 10);
}

function getVillages() {
  return getUniqueValues(SHEETS.STUDENTS.name, 5);
}

function getFamilyIds() {
  return getUniqueValues(SHEETS.STUDENTS.name, 6);
}

// ============================================
// MONTH-WISE FEE TRACKING - FIXED
// ============================================

/**
 * FIXED: Now properly returns paid months for the specified session
 * Also checks Monthly Status sheet for accurate tracking
 */
function getStudentPaidMonths(registerNo, session) {
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
    
    // First check the Monthly Status sheet (most accurate)
    const statusSheet = ss.getSheetByName(SHEETS.MONTHLY_STATUS.name);
    const statusData = statusSheet.getDataRange().getValues();
    
    const paidMonths = [];
    const monthColumns = ['April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December', 'January', 'February', 'March'];
    
    for (let i = 1; i < statusData.length; i++) {
      if (statusData[i][0] == registerNo && statusData[i][1] === session) {
        // Check each month column
        for (let j = 0; j < monthColumns.length; j++) {
          if (statusData[i][j + 2] === 'Paid') {
            paidMonths.push(monthColumns[j]);
          }
        }
        break;
      }
    }
    
    // Also check transactions as fallback/additional source
    const transSheet = ss.getSheetByName(SHEETS.FEE_TRANSACTIONS.name);
    const transData = transSheet.getDataRange().getValues();
    
    for (let i = 1; i < transData.length; i++) {
      if (transData[i][1] == registerNo && transData[i][15] === session) {
        const monthData = transData[i][4]; // Month column
        if (monthData) {
          // Handle multiple months in one payment (comma separated)
          const months = monthData.toString().split(',').map(m => m.trim());
          months.forEach(m => {
            if (monthColumns.includes(m) && !paidMonths.includes(m)) {
              paidMonths.push(m);
            }
          });
        }
      }
    }
    
    return { success: true, paidMonths: paidMonths };
  } catch (error) {
    Logger.log('Error in getStudentPaidMonths: ' + error.toString());
    return { success: false, error: error.toString() };
  }
}

/**
 * NEW: Get complete monthly status for a student
 */
function getStudentMonthlyStatus(registerNo, session) {
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
    const sheet = ss.getSheetByName(SHEETS.MONTHLY_STATUS.name);
    const data = sheet.getDataRange().getValues();
    
    const months = ['April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December', 'January', 'February', 'March'];
    
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] == registerNo && data[i][1] === session) {
        const status = {};
        months.forEach((month, index) => {
          status[month] = data[i][index + 2] || 'Unpaid';
        });
        return { success: true, status: status };
      }
    }
    
    // Return default status if not found
    const defaultStatus = {};
    months.forEach(month => {
      defaultStatus[month] = 'Unpaid';
    });
    return { success: true, status: defaultStatus };
  } catch (error) {
    return { success: false, error: error.toString() };
  }
}

// ============================================
// REPORTS
// ============================================
function generateReport(reportType, filters) {
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
    
    switch(reportType) {
      case 'collection':
        return generateCollectionReport(filters);
      case 'outstanding':
        return generateOutstandingReport(filters);
      case 'classwise':
        return generateClasswiseReport(filters);
      default:
        return generateCollectionReport(filters);
    }
  } catch (error) {
    Logger.log('Error in generateReport: ' + error.toString());
    return { success: false, error: error.toString() };
  }
}

function generateCollectionReport(filters) {
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
    const transactionsSheet = ss.getSheetByName(SHEETS.FEE_TRANSACTIONS.name);
    const data = transactionsSheet.getDataRange().getValues();
    
    let totalCollection = 0;
    let cashCollection = 0;
    let upiCollection = 0;
    let bankCollection = 0;
    let chequeCollection = 0;
    let transactionCount = 0;
    
    const fromDate = filters.fromDate ? new Date(filters.fromDate) : null;
    const toDate = filters.toDate ? new Date(filters.toDate) : null;
    if (toDate) toDate.setHours(23, 59, 59, 999);
    
    for (let i = 1; i < data.length; i++) {
      const rowDate = parseDate(data[i][13]);
      let include = true;
      
      if (fromDate && rowDate && rowDate < fromDate) include = false;
      if (toDate && rowDate && rowDate > toDate) include = false;
      if (filters.class && data[i][3] !== filters.class) include = false;
      if (filters.session && data[i][15] !== filters.session) include = false;
      
      if (include) {
        const amount = parseFloat(data[i][10]) || 0;
        const mode = data[i][12];
        
        totalCollection += amount;
        transactionCount++;
        
        switch(mode) {
          case 'Cash': cashCollection += amount; break;
          case 'UPI': upiCollection += amount; break;
          case 'Bank': bankCollection += amount; break;
          case 'Cheque': chequeCollection += amount; break;
        }
      }
    }
    
    return {
      success: true,
      report: {
        totalCollection: totalCollection,
        cashCollection: cashCollection,
        upiCollection: upiCollection,
        bankCollection: bankCollection,
        chequeCollection: chequeCollection,
        transactionCount: transactionCount
      }
    };
  } catch (error) {
    Logger.log('Error in generateCollectionReport: ' + error.toString());
    return { success: false, error: error.toString() };
  }
}

function generateOutstandingReport(filters) {
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
    const studentsSheet = ss.getSheetByName(SHEETS.STUDENTS.name);
    const data = studentsSheet.getDataRange().getValues();
    
    let totalOutstanding = 0;
    const outstandingStudents = [];
    
    for (let i = 1; i < data.length; i++) {
      const balance = parseFloat(data[i][9]) || 0;
      const status = data[i][11];
      
      if (balance > 0 && status === 'Active') {
        if (!filters.class || data[i][10] === filters.class) {
          totalOutstanding += balance;
          outstandingStudents.push({
            registerNo: data[i][0],
            studentName: data[i][1],
            class: data[i][10],
            fatherMobile: data[i][3],
            balance: balance
          });
        }
      }
    }
    
    // Sort by balance (highest first)
    outstandingStudents.sort((a, b) => b.balance - a.balance);
    
    return {
      success: true,
      report: {
        totalOutstanding: totalOutstanding,
        studentCount: outstandingStudents.length,
        students: outstandingStudents
      }
    };
  } catch (error) {
    Logger.log('Error in generateOutstandingReport: ' + error.toString());
    return { success: false, error: error.toString() };
  }
}

function generateClasswiseReport(filters) {
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
    const studentsSheet = ss.getSheetByName(SHEETS.STUDENTS.name);
    const data = studentsSheet.getDataRange().getValues();
    
    const classStats = {};
    
    for (let i = 1; i < data.length; i++) {
      const className = data[i][10];
      const balance = parseFloat(data[i][9]) || 0;
      const netAmount = parseFloat(data[i][8]) || 0;
      const status = data[i][11];
      
      if (!classStats[className]) {
        classStats[className] = {
          class: className,
          totalStudents: 0,
          totalFees: 0,
          totalOutstanding: 0,
          activeStudents: 0
        };
      }
      
      classStats[className].totalStudents++;
      classStats[className].totalFees += netAmount;
      classStats[className].totalOutstanding += balance;
      if (status === 'Active') {
        classStats[className].activeStudents++;
      }
    }
    
    return {
      success: true,
      report: {
        classes: Object.values(classStats).sort((a, b) => a.class.localeCompare(b.class))
      }
    };
  } catch (error) {
    Logger.log('Error in generateClasswiseReport: ' + error.toString());
    return { success: false, error: error.toString() };
  }
}

// ============================================
// WHATSAPP INTEGRATION
// ============================================
function generateWhatsAppLink(mobile, message) {
  // Clean mobile number
  let cleanMobile = mobile.toString().replace(/\D/g, '');
  
  // Add 91 if not present
  if (!cleanMobile.startsWith('91') && cleanMobile.length === 10) {
    cleanMobile = '91' + cleanMobile;
  }
  
  const encodedMessage = encodeURIComponent(message);
  return `https://wa.me/${cleanMobile}?text=${encodedMessage}`;
}

function sendReceiptWhatsApp(receiptNo, mobile) {
  try {
    const receiptResult = getReceipt(receiptNo);
    if (!receiptResult.success) {
      return receiptResult;
    }
    
    const receipt = receiptResult.receipt;
    
    const message = `*Fee Receipt - ${receipt.receiptNo}*

Dear Parent,

Fee payment received for *${receipt.studentName}*

*Details:*
Register No: ${receipt.registerNo}
Class: ${receipt.class}
Month: ${receipt.month || 'N/A'}

*Amount Paid:* ₹${receipt.amountPaid.toFixed(2)}
*Payment Mode:* ${receipt.paymentMode}
*Date:* ${receipt.paidDate}

*Balance:* ₹${receipt.balanceAfterPayment.toFixed(2)}

Thank you for your payment!

School Management`;
    
    const whatsappLink = generateWhatsAppLink(mobile, message);
    
    return {
      success: true,
      whatsappLink: whatsappLink,
      message: message
    };
  } catch (error) {
    return { success: false, error: error.toString() };
  }
}

// ============================================
// NEW FEATURE 1: PENDING FEES WHATSAPP REMINDER
// ============================================

/**
 * Get all students with pending fees (balance > 0) for current session
 * @param {Object} filters - Optional filters (class, familyId)
 * @returns {Object} List of defaulters with mobile numbers
 */
function getPendingFeeDefaulters(filters) {
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
    const studentsSheet = ss.getSheetByName(SHEETS.STUDENTS.name);
    const data = studentsSheet.getDataRange().getValues();
    
    const defaulters = [];
    
    for (let i = 1; i < data.length; i++) {
      const balance = parseFloat(data[i][9]) || 0;
      const status = data[i][11];
      
      // Only include active students with pending balance
      if (balance > 0 && status === 'Active') {
        const studentClass = data[i][10];
        const familyId = data[i][6];
        
        // Apply filters
        if (filters) {
          if (filters.class && studentClass !== filters.class) continue;
          if (filters.familyId && familyId !== filters.familyId) continue;
        }
        
        // Get mobile number (Father first, then Mother)
        let mobile = data[i][3] || data[i][4]; // Father Mobile or Mother Mobile
        
        if (mobile) {
          // Format mobile number
          const mobileValid = validateMobileNumber(mobile);
          if (mobileValid.valid) {
            mobile = mobileValid.formatted;
          }
        }
        
        defaulters.push({
          registerNo: data[i][0],
          studentName: data[i][1],
          fatherName: data[i][2],
          mobile: mobile,
          class: studentClass,
          familyId: familyId,
          balance: balance
        });
      }
    }
    
    return { success: true, defaulters: defaulters, count: defaulters.length };
  } catch (error) {
    Logger.log('Error in getPendingFeeDefaulters: ' + error.toString());
    return { success: false, error: error.toString() };
  }
}

/**
 * Generate WhatsApp reminder message for a student
 * @param {Object} student - Student data
 * @param {String} customMessage - Custom message template
 * @returns {Object} WhatsApp link and formatted message
 */
function generateReminderMessage(student, customMessage) {
  try {
    // Default template if no custom message provided
    const defaultTemplate = `Dear {Father Name}, 
आपके बच्चे {Student Name} (Class {Class}) की फीस ₹{Balance} बकाया है। 
कृपया जल्द से जल्द फीस जमा करें। 
– School Office`;
    
    const template = customMessage || defaultTemplate;
    
    // Replace placeholders
    let message = template
      .replace(/{Father Name}/g, student.fatherName || 'Parent')
      .replace(/{Student Name}/g, student.studentName)
      .replace(/{Class}/g, student.class)
      .replace(/{Balance}/g, student.balance.toLocaleString('en-IN'));
    
    // Generate WhatsApp link
    const whatsappLink = generateWhatsAppLink(student.mobile, message);
    
    return {
      success: true,
      whatsappLink: whatsappLink,
      message: message,
      mobile: student.mobile
    };
  } catch (error) {
    Logger.log('Error in generateReminderMessage: ' + error.toString());
    return { success: false, error: error.toString() };
  }
}

/**
 * Log WhatsApp reminder to sheet
 * @param {Object} logData - Log entry data
 */
function logWhatsAppReminder(logData) {
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
    const sheet = ss.getSheetByName(SHEETS.WHATSAPP_LOGS.name);
    
    const timestamp = Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'dd-MM-yyyy HH:mm:ss');
    
    sheet.appendRow([
      timestamp,
      logData.registerNo || '',
      logData.studentName || '',
      logData.mobile || '',
      logData.message || '',
      logData.sentBy || '',
      logData.mode || 'Individual'
    ]);
    
    return { success: true };
  } catch (error) {
    Logger.log('Error logging WhatsApp reminder: ' + error.toString());
    return { success: false, error: error.toString() };
  }
}

/**
 * Send WhatsApp reminder to individual student
 * @param {String} registerNo - Student register number
 * @param {String} customMessage - Custom message template
 * @param {String} sentBy - Username of sender
 */
function sendIndividualReminder(registerNo, customMessage, sentBy) {
  try {
    // Get student details
    const studentResult = getStudentByRegisterNo(registerNo);
    if (!studentResult.success) {
      return studentResult;
    }
    
    const student = studentResult.student;
    
    // Check if student has pending fees
    if (student.balance <= 0) {
      return { success: false, message: 'Student has no pending fees' };
    }
    
    // Get mobile number (Father first, then Mother)
    let mobile = student.fatherMobile || student.motherMobile;
    if (!mobile) {
      return { success: false, message: 'No mobile number available for this student' };
    }
    
    // Prepare student data for message generation
    const studentData = {
      registerNo: student.registerNo,
      studentName: student.studentName,
      fatherName: student.fatherName,
      mobile: mobile,
      class: student.class,
      balance: student.balance
    };
    
    // Generate message
    const messageResult = generateReminderMessage(studentData, customMessage);
    if (!messageResult.success) {
      return messageResult;
    }
    
    // Log the reminder
    logWhatsAppReminder({
      registerNo: student.registerNo,
      studentName: student.studentName,
      mobile: messageResult.mobile,
      message: messageResult.message,
      sentBy: sentBy,
      mode: 'Individual'
    });
    
    return {
      success: true,
      whatsappLink: messageResult.whatsappLink,
      message: messageResult.message,
      studentName: student.studentName
    };
  } catch (error) {
    Logger.log('Error in sendIndividualReminder: ' + error.toString());
    return { success: false, error: error.toString() };
  }
}

/**
 * Send WhatsApp reminder to family
 * @param {String} familyId - Family ID
 * @param {String} customMessage - Custom message template
 * @param {String} sentBy - Username of sender
 */
function sendFamilyReminder(familyId, customMessage, sentBy) {
  try {
    // Get family details
    const familyResult = getFamilyDetails(familyId);
    if (!familyResult.success) {
      return familyResult;
    }
    
    const family = familyResult.family;
    
    // Check if family has pending fees
    if (family.totalBalance <= 0) {
      return { success: false, message: 'Family has no pending fees' };
    }
    
    // Get primary contact mobile
    const mobile = family.primaryContact;
    if (!mobile) {
      return { success: false, message: 'No mobile number available for this family' };
    }
    
    // Get first member details for message
    const firstMember = family.members[0];
    
    // Default template for family
    const defaultTemplate = `Dear {Father Name}, 
आपके परिवार (Family ID: {Family ID}) की कुल फीस ₹{Balance} बकाया है। 
कृपया जल्द से जल्द फीस जमा करें। 
– School Office`;
    
    const template = customMessage || defaultTemplate;
    
    // Replace placeholders
    let message = template
      .replace(/{Father Name}/g, firstMember.fatherName || 'Parent')
      .replace(/{Family ID}/g, familyId)
      .replace(/{Balance}/g, family.totalBalance.toLocaleString('en-IN'));
    
    // Generate WhatsApp link
    const whatsappLink = generateWhatsAppLink(mobile, message);
    
    // Log for each member
    family.members.forEach(member => {
      logWhatsAppReminder({
        registerNo: member.registerNo,
        studentName: member.studentName,
        mobile: mobile,
        message: message,
        sentBy: sentBy,
        mode: 'Family'
      });
    });
    
    return {
      success: true,
      whatsappLink: whatsappLink,
      message: message,
      familyId: familyId,
      memberCount: family.members.length
    };
  } catch (error) {
    Logger.log('Error in sendFamilyReminder: ' + error.toString());
    return { success: false, error: error.toString() };
  }
}

/**
 * Send WhatsApp reminders to class-wise defaulters
 * @param {String} className - Class name
 * @param {String} customMessage - Custom message template
 * @param {String} sentBy - Username of sender
 */
function sendClassReminder(className, customMessage, sentBy) {
  try {
    // Get defaulters for the class
    const defaultersResult = getPendingFeeDefaulters({ class: className });
    if (!defaultersResult.success) {
      return defaultersResult;
    }
    
    const defaulters = defaultersResult.defaulters;
    if (defaulters.length === 0) {
      return { success: false, message: 'No pending fees for this class' };
    }
    
    const results = [];
    
    defaulters.forEach(student => {
      const messageResult = generateReminderMessage(student, customMessage);
      if (messageResult.success) {
        // Log the reminder
        logWhatsAppReminder({
          registerNo: student.registerNo,
          studentName: student.studentName,
          mobile: messageResult.mobile,
          message: messageResult.message,
          sentBy: sentBy,
          mode: 'Class'
        });
        
        results.push({
          registerNo: student.registerNo,
          studentName: student.studentName,
          whatsappLink: messageResult.whatsappLink
        });
      }
    });
    
    return {
      success: true,
      message: `Generated ${results.length} reminders for Class ${className}`,
      count: results.length,
      results: results
    };
  } catch (error) {
    Logger.log('Error in sendClassReminder: ' + error.toString());
    return { success: false, error: error.toString() };
  }
}

/**
 * Send WhatsApp reminders to all defaulters (Bulk)
 * @param {String} customMessage - Custom message template
 * @param {String} sentBy - Username of sender
 */
function sendBulkReminder(customMessage, sentBy) {
  try {
    // Get all defaulters
    const defaultersResult = getPendingFeeDefaulters({});
    if (!defaultersResult.success) {
      return defaultersResult;
    }
    
    const defaulters = defaultersResult.defaulters;
    if (defaulters.length === 0) {
      return { success: false, message: 'No pending fees found' };
    }
    
    const results = [];
    
    defaulters.forEach(student => {
      const messageResult = generateReminderMessage(student, customMessage);
      if (messageResult.success) {
        // Log the reminder
        logWhatsAppReminder({
          registerNo: student.registerNo,
          studentName: student.studentName,
          mobile: messageResult.mobile,
          message: messageResult.message,
          sentBy: sentBy,
          mode: 'Bulk'
        });
        
        results.push({
          registerNo: student.registerNo,
          studentName: student.studentName,
          whatsappLink: messageResult.whatsappLink
        });
      }
    });
    
    return {
      success: true,
      message: `Generated ${results.length} bulk reminders`,
      count: results.length,
      results: results
    };
  } catch (error) {
    Logger.log('Error in sendBulkReminder: ' + error.toString());
    return { success: false, error: error.toString() };
  }
}

// ============================================
// NEW FEATURE 2: NOTICE BROADCAST
// ============================================

/**
 * Log notice broadcast to sheet
 * @param {Object} logData - Log entry data
 */
function logNoticeBroadcast(logData) {
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
    const sheet = ss.getSheetByName(SHEETS.WHATSAPP_NOTICE_LOGS.name);
    
    const timestamp = Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'dd-MM-yyyy HH:mm:ss');
    
    sheet.appendRow([
      timestamp,
      logData.target || '',
      logData.targetValue || '',
      logData.message || '',
      logData.totalNumbers || 0,
      logData.sentBy || ''
    ]);
    
    return { success: true };
  } catch (error) {
    Logger.log('Error logging notice broadcast: ' + error.toString());
    return { success: false, error: error.toString() };
  }
}

/**
 * Send notice to all students
 * @param {String} message - Notice message
 * @param {String} sentBy - Username of sender
 */
function broadcastNoticeAll(message, sentBy) {
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
    const studentsSheet = ss.getSheetByName(SHEETS.STUDENTS.name);
    const data = studentsSheet.getDataRange().getValues();
    
    const results = [];
    const processedMobiles = new Set(); // Avoid duplicates
    
    for (let i = 1; i < data.length; i++) {
      const status = data[i][11];
      if (status !== 'Active') continue;
      
      // Get mobile (Father first, then Mother)
      let mobile = data[i][3] || data[i][4];
      if (!mobile) continue;
      
      // Format mobile
      const mobileValid = validateMobileNumber(mobile);
      if (!mobileValid.valid) continue;
      mobile = mobileValid.formatted;
      
      // Skip if already processed
      if (processedMobiles.has(mobile)) continue;
      processedMobiles.add(mobile);
      
      const whatsappLink = generateWhatsAppLink(mobile, message);
      
      results.push({
        registerNo: data[i][0],
        studentName: data[i][1],
        whatsappLink: whatsappLink
      });
    }
    
    // Log the broadcast
    logNoticeBroadcast({
      target: 'All',
      targetValue: 'All Students',
      message: message,
      totalNumbers: results.length,
      sentBy: sentBy
    });
    
    return {
      success: true,
      message: `Broadcast prepared for ${results.length} recipients`,
      count: results.length,
      results: results
    };
  } catch (error) {
    Logger.log('Error in broadcastNoticeAll: ' + error.toString());
    return { success: false, error: error.toString() };
  }
}

/**
 * Send notice to class-wise students
 * @param {String} className - Class name
 * @param {String} message - Notice message
 * @param {String} sentBy - Username of sender
 */
function broadcastNoticeClass(className, message, sentBy) {
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
    const studentsSheet = ss.getSheetByName(SHEETS.STUDENTS.name);
    const data = studentsSheet.getDataRange().getValues();
    
    const results = [];
    const processedMobiles = new Set();
    
    for (let i = 1; i < data.length; i++) {
      const status = data[i][11];
      const studentClass = data[i][10];
      
      if (status !== 'Active' || studentClass !== className) continue;
      
      let mobile = data[i][3] || data[i][4];
      if (!mobile) continue;
      
      const mobileValid = validateMobileNumber(mobile);
      if (!mobileValid.valid) continue;
      mobile = mobileValid.formatted;
      
      if (processedMobiles.has(mobile)) continue;
      processedMobiles.add(mobile);
      
      const whatsappLink = generateWhatsAppLink(mobile, message);
      
      results.push({
        registerNo: data[i][0],
        studentName: data[i][1],
        whatsappLink: whatsappLink
      });
    }
    
    // Log the broadcast
    logNoticeBroadcast({
      target: 'Class',
      targetValue: className,
      message: message,
      totalNumbers: results.length,
      sentBy: sentBy
    });
    
    return {
      success: true,
      message: `Broadcast prepared for Class ${className}: ${results.length} recipients`,
      count: results.length,
      results: results
    };
  } catch (error) {
    Logger.log('Error in broadcastNoticeClass: ' + error.toString());
    return { success: false, error: error.toString() };
  }
}

/**
 * Send notice to family
 * @param {String} familyId - Family ID
 * @param {String} message - Notice message
 * @param {String} sentBy - Username of sender
 */
function broadcastNoticeFamily(familyId, message, sentBy) {
  try {
    const familyResult = getFamilyDetails(familyId);
    if (!familyResult.success) {
      return familyResult;
    }
    
    const family = familyResult.family;
    const mobile = family.primaryContact;
    
    if (!mobile) {
      return { success: false, message: 'No mobile number available for this family' };
    }
    
    const whatsappLink = generateWhatsAppLink(mobile, message);
    
    // Log the broadcast
    logNoticeBroadcast({
      target: 'Family',
      targetValue: familyId,
      message: message,
      totalNumbers: 1,
      sentBy: sentBy
    });
    
    return {
      success: true,
      message: `Broadcast prepared for Family ${familyId}`,
      count: 1,
      whatsappLink: whatsappLink
    };
  } catch (error) {
    Logger.log('Error in broadcastNoticeFamily: ' + error.toString());
    return { success: false, error: error.toString() };
  }
}

/**
 * Send notice to individual student
 * @param {String} registerNo - Student register number
 * @param {String} message - Notice message
 * @param {String} sentBy - Username of sender
 */
function broadcastNoticeIndividual(registerNo, message, sentBy) {
  try {
    const studentResult = getStudentByRegisterNo(registerNo);
    if (!studentResult.success) {
      return studentResult;
    }
    
    const student = studentResult.student;
    const mobile = student.fatherMobile || student.motherMobile;
    
    if (!mobile) {
      return { success: false, message: 'No mobile number available for this student' };
    }
    
    const whatsappLink = generateWhatsAppLink(mobile, message);
    
    // Log the broadcast
    logNoticeBroadcast({
      target: 'Individual',
      targetValue: registerNo,
      message: message,
      totalNumbers: 1,
      sentBy: sentBy
    });
    
    return {
      success: true,
      message: `Broadcast prepared for ${student.studentName}`,
      studentName: student.studentName,
      whatsappLink: whatsappLink
    };
  } catch (error) {
    Logger.log('Error in broadcastNoticeIndividual: ' + error.toString());
    return { success: false, error: error.toString() };
  }
}

// ============================================
// NEW FEATURE 3: FAMILY PAID MONTH GREEN TICK
// ============================================

/**
 * Get paid months for a family (session-wise)
 * Returns months where ANY family member has paid
 * @param {String} familyId - Family ID
 * @param {String} session - Session (e.g., '2025-26')
 * @returns {Object} Array of paid months
 */
function getFamilyPaidMonths(familyId, session) {
  try {
    // Get family details
    const familyResult = getFamilyDetails(familyId);
    if (!familyResult.success) {
      return familyResult;
    }
    
    const family = familyResult.family;
    const allPaidMonths = new Set();
    
    // Get paid months for each family member
    family.members.forEach(member => {
      const paidMonthsResult = getStudentPaidMonths(member.registerNo, session);
      if (paidMonthsResult.success && paidMonthsResult.paidMonths) {
        paidMonthsResult.paidMonths.forEach(month => {
          allPaidMonths.add(month);
        });
      }
    });
    
    const paidMonthsArray = Array.from(allPaidMonths).sort((a, b) => {
      const monthOrder = ['April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December', 'January', 'February', 'March'];
      return monthOrder.indexOf(a) - monthOrder.indexOf(b);
    });
    
    return {
      success: true,
      familyId: familyId,
      session: session,
      paidMonths: paidMonthsArray,
      memberCount: family.members.length
    };
  } catch (error) {
    Logger.log('Error in getFamilyPaidMonths: ' + error.toString());
    return { success: false, error: error.toString() };
  }
}

// ============================================
// TEST FUNCTION
// ============================================
function testSetup() {
  const result = initializeSheets();
  Logger.log(result);
  return result;
}
