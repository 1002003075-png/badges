// ==========================================
// 1. הגדרות בסיס, מאגר משתמשים וטעינת האפליקציה
// ==========================================
var DIRECTORY_SPREADSHEET_PROPERTY_KEY = 'DIRECTORY_SPREADSHEET_ID';
var DEFAULT_DIRECTORY_SPREADSHEET_ID = '1jwvYeFue8qcSf4soxw5nWpZ97bBqeVAFmMhs8AuxveA';
var STUDENT_SHEET_NAME = 'Students';
var TEACHER_SHEET_NAME = 'Teachers';
var AWARD_LOG_SHEET_NAME = 'מעקב_הענקות_תגים';
var AWARD_LOG_HEADERS = [
  'מזהה רשומה',
  'תאריך הענקה',
  'תאריך הקרנה',
  'מזהה תלמיד',
  'שם תלמיד',
  'כיתה',
  'מספר תג',
  'שם תג',
  'תחום',
  'רמה',
  'מקור',
  'נוצר בתאריך'
];

function getDirectorySpreadsheetId() {
  var props = PropertiesService.getScriptProperties();
  var configuredId = props.getProperty(DIRECTORY_SPREADSHEET_PROPERTY_KEY);
  if (configuredId) return configuredId;
  props.setProperty(DIRECTORY_SPREADSHEET_PROPERTY_KEY, DEFAULT_DIRECTORY_SPREADSHEET_ID);
  return DEFAULT_DIRECTORY_SPREADSHEET_ID;
}

function installScriptProperties() {
  PropertiesService.getScriptProperties().setProperty(DIRECTORY_SPREADSHEET_PROPERTY_KEY, DEFAULT_DIRECTORY_SPREADSHEET_ID);
  return {
    success: true,
    key: DIRECTORY_SPREADSHEET_PROPERTY_KEY,
    value: DEFAULT_DIRECTORY_SPREADSHEET_ID
  };
}

function doGet(e) {
  return HtmlService.createTemplateFromFile('login')
      .evaluate()
      .setTitle('אלבום התגים שלי')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function verifyLogin(userType, fullName, secret) {
  try {
    if (!fullName || !secret) {
      return { success: false, message: 'נא להזין שם מלא וקוד/תעודת זהות.' };
    }

    var user = findDirectoryUser(userType, fullName, secret);
    if (!user) {
      return { success: false, message: 'שם המשתמש או הקוד אינם תואמים למאגר.' };
    }

    upsertLocalUser(userType, user);

    var htmlFile = userType === 'teacher' ? 'teacher' : 'student';
    return {
      success: true,
      role: userType,
      name: user.name,
      id: user.id,
      html: HtmlService.createTemplateFromFile(htmlFile).evaluate().getContent()
    };
  } catch (e) { return { success: false, message: 'שגיאת שרת: ' + e.toString() }; }
}

function syncDirectoryUsers() {
  try {
    var students = readDirectoryUsers('student');
    var teachers = readDirectoryUsers('teacher');
    var studentCount = 0;
    var teacherCount = 0;

    students.forEach(function(user) {
      if (upsertLocalUser('student', user)) studentCount++;
    });
    teachers.forEach(function(user) {
      if (upsertLocalUser('teacher', user)) teacherCount++;
    });

    return { success: true, students: studentCount, teachers: teacherCount };
  } catch (e) {
    return { success: false, message: e.toString() };
  }
}

function findDirectoryUser(userType, fullName, secret) {
  var targetName = nameKey(fullName);
  var targetSecret = normalizeCredential(secret);
  var users = readDirectoryUsers(userType);

  for (var i = 0; i < users.length; i++) {
    var user = users[i];
    if (nameKey(user.name) !== targetName) continue;
    if (targetSecret && (credentialMatches(targetSecret, user.code, true) || credentialMatches(targetSecret, user.id, false))) {
      return user;
    }
  }

  return null;
}

function readDirectoryUsers(userType) {
  var directoryId = getDirectorySpreadsheetId();
  var directorySs = SpreadsheetApp.openById(directoryId);
  var sheet = findDirectorySheet(directorySs, userType);
  if (!sheet) throw new Error('לא נמצא גיליון מאגר מתאים עבור ' + (userType === 'teacher' ? 'מורים' : 'תלמידים') + '.');

  var data = sheet.getDataRange().getValues();
  var headerInfo = detectHeader(data);
  if (!headerInfo) throw new Error('לא נמצאו כותרות שם/ת.ז/קוד במאגר.');

  var users = [];
  for (var r = headerInfo.row + 1; r < data.length; r++) {
    var row = data[r];
    var role = getByIndex(row, headerInfo.role);
    if (role && !roleMatches(userType, role)) continue;

    var id = normalizeCredential(getByIndex(row, headerInfo.id));
    var code = normalizeCredential(getByIndex(row, headerInfo.code));
    var name = normalizeNameValue(getByIndex(row, headerInfo.name));
    var firstName = normalizeNameValue(getByIndex(row, headerInfo.firstName));
    var lastName = normalizeNameValue(getByIndex(row, headerInfo.lastName));
    var className = normalizeNameValue(getByIndex(row, headerInfo.className));
    var isActive = getByIndex(row, headerInfo.isActive);

    if (headerInfo.isActive !== -1 && !isTruthy(isActive)) continue;

    if (!name) name = [firstName, lastName].filter(Boolean).join(' ').trim();
    if (!id || !name) continue;
    if (userType === 'student' && role && !roleMatches('student', role)) continue;
    if (userType === 'teacher' && role && !roleMatches('teacher', role)) continue;

    users.push({
      id: id,
      name: name,
      className: className,
      code: code,
      allowedClasses: normalizeNameValue(getByIndex(row, headerInfo.allowedClasses)),
      sourceSheet: sheet.getName()
    });
  }

  return users;
}

function findDirectorySheet(spreadsheet, userType) {
  var names = userType === 'teacher'
    ? ['Teachers', 'מורים', 'צוות', 'צוות הוראה', 'מאגר מורים', 'משתמשים', 'מאגר שמות']
    : ['Students', 'תלמידים', 'מאגר תלמידים', 'משתמשים', 'מאגר שמות'];

  for (var i = 0; i < names.length; i++) {
    var byName = spreadsheet.getSheetByName(names[i]);
    if (byName && detectHeader(byName.getDataRange().getValues())) return byName;
  }

  var sheets = spreadsheet.getSheets();
  for (var s = 0; s < sheets.length; s++) {
    var data = sheets[s].getDataRange().getValues();
    var header = detectHeader(data);
    if (!header) continue;
    if (header.role !== -1) return sheets[s];

    var sheetName = sheets[s].getName();
    if (userType === 'teacher' && /מורים|צוות|teacher/i.test(sheetName)) return sheets[s];
    if (userType === 'student' && /תלמיד|student/i.test(sheetName)) return sheets[s];
  }

  return null;
}

function detectHeader(data) {
  var best = null;
  var limit = Math.min(data.length, 12);
  for (var r = 0; r < limit; r++) {
    var row = data[r];
    var header = {
      row: r,
      id: findHeaderIndex(row, ['תעודת זהות', 'ת.ז', 'תז', 'מספר זהות', 'id', 'student id', 'idNumber', 'id number']),
      name: findHeaderIndex(row, ['שם מלא', 'שם', 'full name', 'fullName', 'name']),
      firstName: findHeaderIndex(row, ['שם פרטי', 'first name', 'firstName']),
      lastName: findHeaderIndex(row, ['שם משפחה', 'last name', 'lastName']),
      className: findHeaderIndex(row, ['כיתה', 'שכבה', 'class', 'className', 'class name']),
      code: findHeaderIndex(row, ['קוד', 'קוד אישי', 'קוד כניסה', 'pin', 'password', 'סיסמה', 'passcode4', 'passcode', 'pass code']),
      role: findHeaderIndex(row, ['סוג', 'תפקיד', 'role', 'user type', 'userType']),
      isActive: findHeaderIndex(row, ['פעיל', 'פעילה', 'isActive', 'is active', 'active']),
      allowedClasses: findHeaderIndex(row, ['כיתות מורשות', 'כיתות', 'allowedClasses', 'allowed classes'])
    };

    var hasName = header.name !== -1 || (header.firstName !== -1 && header.lastName !== -1);
    var score = (header.id !== -1 ? 2 : 0) + (hasName ? 2 : 0) + (header.code !== -1 ? 1 : 0) + (header.role !== -1 ? 1 : 0);
    if (score >= 4 && (!best || score > best.score)) {
      best = header;
      best.score = score;
    }
  }
  return best;
}

function findHeaderIndex(row, aliases) {
  for (var c = 0; c < row.length; c++) {
    var cell = normalizeHeader(row[c]);
    if (!cell) continue;
    for (var a = 0; a < aliases.length; a++) {
      if (cell === normalizeHeader(aliases[a])) return c;
    }
  }
  return -1;
}

function findColumnIndex(headerRow, aliases, fallbackIndex) {
  var idx = findHeaderIndex(headerRow, aliases);
  if (idx !== -1) return idx;
  return fallbackIndex;
}

function upsertLocalUser(userType, user) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheetName = userType === 'teacher' ? TEACHER_SHEET_NAME : STUDENT_SHEET_NAME;
  var sheet = ss.getSheetByName(sheetName);
  if (!sheet) throw new Error('הגיליון ' + sheetName + ' לא נמצא במערכת.');

  if (userType === 'teacher') {
    ensureTeacherHeader(sheet);
    return upsertSimpleUserRow(sheet, 2, user, false);
  }

  return upsertStudentRow(sheet, user);
}

function upsertSimpleUserRow(sheet, startRow, user, includeClass) {
  var lastRow = Math.max(sheet.getLastRow(), startRow - 1);
  var data = lastRow >= startRow ? sheet.getRange(startRow, 1, lastRow - startRow + 1, includeClass ? 3 : 2).getValues() : [];
  for (var i = 0; i < data.length; i++) {
    if (normalizeCredential(data[i][0]) === user.id) {
      sheet.getRange(startRow + i, 2).setValue(user.name);
      if (includeClass) sheet.getRange(startRow + i, 3).setValue(user.className || '');
      return true;
    }
  }

  var targetRow = lastRow + 1;
  sheet.getRange(targetRow, 1).setValue(user.id);
  sheet.getRange(targetRow, 2).setValue(user.name);
  if (includeClass) sheet.getRange(targetRow, 3).setValue(user.className || '');
  return true;
}

function upsertStudentRow(sheet, user) {
  var data = sheet.getDataRange().getValues();
  for (var i = 3; i < data.length; i++) {
    if (normalizeCredential(data[i][0]) === user.id) {
      sheet.getRange(i + 1, 2).setValue(user.name);
      sheet.getRange(i + 1, 3).setValue(user.className || '');
      return true;
    }
  }

  var targetRow = findNextStudentRow(sheet, data);
  sheet.getRange(targetRow, 1).setValue(user.id);
  sheet.getRange(targetRow, 2).setValue(user.name);
  sheet.getRange(targetRow, 3).setValue(user.className || '');
  return true;
}

function findNextStudentRow(sheet, data) {
  var lastStudentRow = 4;
  for (var i = 3; i < data.length; i++) {
    if (isStudentId(data[i][0])) lastStudentRow = i + 1;
  }
  return Math.max(lastStudentRow + 1, sheet.getLastRow() + 1);
}

function ensureTeacherHeader(sheet) {
  var headers = sheet.getRange(1, 1, 1, 2).getValues()[0];
  if (!headers[0]) sheet.getRange(1, 1).setValue('תעודת זהות');
  if (!headers[1]) sheet.getRange(1, 2).setValue('שם מלא');
}

function getByIndex(row, index) {
  return index === -1 || index === undefined ? '' : row[index];
}

function roleMatches(userType, value) {
  var text = normalizeHeader(value);
  if (!text) return true;
  if (userType === 'teacher') return /teacher|מורה|מורים|צוות|הוראה/.test(text);
  return /student|תלמיד|תלמידים/.test(text);
}

function normalizeCredential(value) {
  if (value === null || value === undefined) return '';
  var text = value.toString().trim();
  if (/^\d+(\.0+)?$/.test(text)) text = text.replace(/\.0+$/, '');
  return text.replace(/\s+/g, '');
}

function credentialMatches(input, stored, allowShortNumericPadding) {
  var left = normalizeCredential(input);
  var right = normalizeCredential(stored);
  if (!left || !right) return false;
  if (left === right) return true;
  if (!allowShortNumericPadding) return false;
  if (/^\d{1,4}$/.test(left) && /^\d{1,4}$/.test(right)) {
    return parseInt(left, 10) === parseInt(right, 10);
  }
  return false;
}

function normalizeNameValue(value) {
  if (value === null || value === undefined) return '';
  return value.toString().replace(/\s+/g, ' ').trim();
}

function normalizeHeader(value) {
  return normalizeNameValue(value).toLowerCase().replace(/[״"׳']/g, '').replace(/\s+/g, ' ');
}

function isTruthy(value) {
  if (value === true) return true;
  if (value === false || value === null || value === undefined) return false;
  var text = normalizeNameValue(value).toLowerCase();
  return ['true', '1', 'yes', 'y', 'כן', 'פעיל', 'פעילה'].indexOf(text) !== -1;
}

function nameKey(value) {
  var text = normalizeNameValue(value)
    .toLowerCase()
    .replace(/[\u0591-\u05C7]/g, '')
    .replace(/[״"׳'.,;:()\-_/\\]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
  if (!text) return '';
  return text.split(' ').filter(Boolean).sort().join(' ');
}

function isStudentId(value) {
  return /^\d{5,10}$/.test(normalizeCredential(value));
}

function normalizeFilterList(values) {
  if (!values || !values.length) return [];
  var list = [];
  for (var i = 0; i < values.length; i++) {
    var normalized = normalizeNameValue(values[i]);
    if (normalized) list.push(normalized);
  }
  return list;
}

function extractLayerFromClassName(className) {
  var text = normalizeNameValue(className);
  if (!text) return '';
  var digitMatch = text.match(/כיתה\s*(\d{1,2})/);
  if (digitMatch) return 'כיתה ' + digitMatch[1];
  var letterMatch = text.match(/כיתה\s*([א-ת]{1,2})/);
  if (!letterMatch) return '';
  var layer = letterMatch[1];
  if (layer.length === 1) return "כיתה " + layer + "'";
  return 'כיתה ' + layer;
}

function getBadgeMetaById(badgesSheet, badgeId) {
  var data = badgesSheet.getDataRange().getValues();
  if (!data.length) return null;
  var headers = data[0];
  var badgeIdCol = findColumnIndex(headers, ['מזהה', 'id', 'badge id'], 0);
  var badgeNameCol = findColumnIndex(headers, ['ערך', 'שם', 'name', 'badge name'], 1);
  var badgeLevelCol = findColumnIndex(headers, ['רמה', 'level', 'badge level'], 3);
  var currentCategory = 'כללי';
  var normalizedBadgeId = normalizeCredential(badgeId);

  for (var i = 1; i < data.length; i++) {
    var row = data[i];
    var rowId = row[badgeIdCol];
    var rowName = row[badgeNameCol];
    if (!rowId && rowName && rowName.toString().indexOf('***') !== -1) {
      currentCategory = rowName.toString().replace(/\*/g, '').trim() || 'כללי';
      continue;
    }
    if (rowId && normalizeCredential(rowId) === normalizedBadgeId) {
      return {
        id: normalizedBadgeId,
        name: normalizeNameValue(rowName),
        category: currentCategory,
        level: normalizeNameValue(row[badgeLevelCol])
      };
    }
  }

  return null;
}

function getBadgeCoverageReport(badgeId, selectedLayers, selectedClasses) {
  try {
    var normalizedBadgeId = normalizeCredential(badgeId);
    if (!normalizedBadgeId) return { success: false, message: 'נא לבחור תג.' };

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var studentsSheet = ss.getSheetByName('Students');
    var badgesSheet = ss.getSheetByName('Badges');
    if (!studentsSheet || !badgesSheet) return { success: false, message: 'חסר גיליון Students או Badges.' };

    var studentsData = studentsSheet.getDataRange().getValues();
    if (studentsData.length < 4) {
      return { success: true, badge: getBadgeMetaById(badgesSheet, normalizedBadgeId), counts: { total: 0, earned: 0, pending: 0, notEarned: 0 }, rows: [] };
    }

    var demoRow = studentsData[2];
    var badgeCol = -1;
    for (var col = 3; col < demoRow.length; col++) {
      if (normalizeCredential(demoRow[col]) === normalizedBadgeId) {
        badgeCol = col;
        break;
      }
    }
    if (badgeCol === -1) return { success: false, message: 'התג שנבחר לא קיים במיפוי תגים של Students.' };

    var allowedLayers = normalizeFilterList(selectedLayers);
    var allowedClasses = normalizeFilterList(selectedClasses);
    var rows = [];
    var counts = { total: 0, earned: 0, pending: 0, notEarned: 0 };

    for (var i = 3; i < studentsData.length; i++) {
      var row = studentsData[i];
      var id = normalizeCredential(row[0]);
      if (!isStudentId(id)) continue;

      var name = normalizeNameValue(row[1]);
      var className = normalizeNameValue(row[2]);
      var layer = extractLayerFromClassName(className);
      if (allowedLayers.length && allowedLayers.indexOf(layer) === -1) continue;
      if (allowedClasses.length && allowedClasses.indexOf(className) === -1) continue;

      var cellValue = row[badgeCol];
      var normalizedCellValue = normalizeCredential(cellValue);
      var textCellValue = normalizeNameValue(cellValue);
      var status = 'not_earned';
      if (textCellValue === 'המתנה') status = 'pending';
      else if (normalizedCellValue && normalizedCellValue === normalizedBadgeId) status = 'earned';

      rows.push({
        id: id,
        name: name,
        className: className,
        layer: layer,
        status: status
      });

      counts.total++;
      if (status === 'earned') counts.earned++;
      else if (status === 'pending') counts.pending++;
      else counts.notEarned++;
    }

    var statusOrder = { earned: 0, pending: 1, not_earned: 2 };
    rows.sort(function(a, b) {
      if (statusOrder[a.status] !== statusOrder[b.status]) return statusOrder[a.status] - statusOrder[b.status];
      if (a.className !== b.className) return a.className < b.className ? -1 : 1;
      return a.name < b.name ? -1 : (a.name > b.name ? 1 : 0);
    });

    return {
      success: true,
      badge: getBadgeMetaById(badgesSheet, normalizedBadgeId),
      counts: counts,
      rows: rows
    };
  } catch (e) {
    return { success: false, message: e.toString() };
  }
}

// ==========================================
// 2. משיכת נתונים לדשבורדים
// ==========================================
function getFullDashboardData(studentId) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var studentsSheet = ss.getSheetByName('Students');
  var badgesSheet = ss.getSheetByName('Badges'); 
  var studentsData = studentsSheet.getDataRange().getValues();
  var studentsList = [];
  for (var i = 3; i < studentsData.length; i++) {
    if (isStudentId(studentsData[i][0])) {
      studentsList.push({ id: normalizeCredential(studentsData[i][0]), name: studentsData[i][1], className: studentsData[i][2] });
    }
  }
  var badgesData = badgesSheet.getDataRange().getValues();
  var badgesList = [];
  var mainImageUrl = '';
  var currentCategory = 'כללי';
  var badgeHeaders = badgesData.length ? badgesData[0] : [];
  var badgeIdCol = findColumnIndex(badgeHeaders, ['מזהה', 'id', 'badge id'], 0);
  var badgeNameCol = findColumnIndex(badgeHeaders, ['ערך', 'שם', 'name', 'badge name'], 1);
  var badgeImageCol = findColumnIndex(badgeHeaders, ['תמונה', 'image', 'img', 'image url'], 2);
  var badgeLevelCol = findColumnIndex(badgeHeaders, ['רמה', 'level', 'badge level'], 3);
  for (var j = 1; j < badgesData.length; j++) {
    var idCol = badgesData[j][badgeIdCol];
    var nameCol = badgesData[j][badgeNameCol];
    var imgCol = badgesData[j][badgeImageCol];
    var cleanNameCol = normalizeNameValue(nameCol);
    var levelCol = normalizeNameValue(badgesData[j][badgeLevelCol]);
    if (!idCol && nameCol === 'תמונה של תגי הלמידה במדעים') { mainImageUrl = imgCol; continue; }
    if (!idCol && nameCol && nameCol.toString().indexOf('***') !== -1) { currentCategory = nameCol.replace(/\*/g, '').trim(); continue; }
    if (idCol && !isNaN(idCol) && cleanNameCol) { badgesList.push({ id: idCol.toString(), name: cleanNameCol, imgUrl: imgCol, category: currentCategory, level: levelCol }); }
  }
  var earnedIds = [];
  var pendingIds = []; 
  var studentName = '';
  var studentClass = '';
  if (studentId) {
    var demoRow = studentsData[2]; 
    for (var i = 1; i < studentsData.length; i++) {
      if (normalizeCredential(studentsData[i][0]) === normalizeCredential(studentId)) {
        studentName = studentsData[i][1];
        studentClass = studentsData[i][2];
        for (var col = 3; col < demoRow.length; col++) {
          if (studentsData[i][col] !== "") {
            if (studentsData[i][col] === "המתנה") { pendingIds.push(demoRow[col].toString()); }
            else { earnedIds.push(demoRow[col].toString()); }
          }
        }
        break;
      }
    }
  }
  return { students: studentsList, badges: badgesList, mainImage: mainImageUrl, earnedIds: earnedIds, pendingIds: pendingIds, studentName: studentName, studentClass: studentClass };
}

// ==========================================
// 3. סריקת מבחנים חכמה (כולל שמות תגים)
// ==========================================
function getPendingBadgeApprovals() {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var configSheet = ss.getSheetByName('הגדרות_מבחנים');
    var badgesSheet = ss.getSheetByName('Badges');
    if (!configSheet || !badgesSheet) return { success: false, message: 'חסר גיליון הגדרות או תגים.' };
    
    // יצירת מפה של שמות תגים לפי ID
    var badgesData = badgesSheet.getDataRange().getValues();
    var badgeNamesMap = {};
    for (var i = 1; i < badgesData.length; i++) {
      if (badgesData[i][0]) badgeNamesMap[badgesData[i][0].toString()] = badgesData[i][1];
    }

    var configData = configSheet.getDataRange().getValues();
    var studentsSheet = ss.getSheetByName('Students');
    var studentsData = studentsSheet.getDataRange().getValues();
    var demoRow = studentsData[2]; 
    var recommendations = [];
    
    for (var c = 1; c < configData.length; c++) {
      var testId = configData[c][0];
      var testSheetName = configData[c][1];
      var targetBadgeId = configData[c][2] ? configData[c][2].toString() : null;
      var passGrade = configData[c][3];
      if (!testId || !testSheetName || !targetBadgeId) continue; 

      var targetBadgeCol = -1;
      for (var col = 3; col < demoRow.length; col++) {
        if (demoRow[col].toString() === targetBadgeId) { targetBadgeCol = col; break; }
      }
      if (targetBadgeCol === -1) continue;

      try {
        var testSs = SpreadsheetApp.openById(testId.toString().trim());
        var testSheet = testSs.getSheetByName(testSheetName.toString().trim());
        if(!testSheet) continue;
        var testData = testSheet.getDataRange().getValues();
        var bestScores = {}; 
        for (var i = 1; i < testData.length; i++) {
          var sId = testData[i][3]; 
          var grade = parseFloat(testData[i][4]);     
          if (!sId || isNaN(grade)) continue;
          sId = sId.toString().trim();
          if (!bestScores[sId] || grade > bestScores[sId].grade) {
            bestScores[sId] = { name: testData[i][1], grade: grade };
          }
        }
        for (var sId in bestScores) {
          if (bestScores[sId].grade >= passGrade) {
            var foundRow = -1;
            for (var s = 3; s < studentsData.length; s++) {
              if (studentsData[s][0].toString().trim() === sId) { foundRow = s; break; }
            }
            if (foundRow !== -1 && studentsData[foundRow][targetBadgeCol] === "") {
              recommendations.push({
                id: sId, name: bestScores[sId].name, grade: bestScores[sId].grade, 
                badgeIdToAward: targetBadgeId, 
                badgeName: badgeNamesMap[targetBadgeId] || ("תג " + targetBadgeId),
                testName: testSheetName 
              });
            }
          }
        }
      } catch(err) { Logger.log("שגיאה בסריקה: " + err); }
    }
    return { success: true, recommendations: recommendations };
  } catch (e) { return { success: false, message: e.toString() }; }
}

function getAwardLogSheet_(ss) {
  ss = ss || SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(AWARD_LOG_SHEET_NAME);
  if (!sheet) sheet = ss.insertSheet(AWARD_LOG_SHEET_NAME);
  ensureAwardLogHeader_(sheet);
  return sheet;
}

function ensureAwardLogHeader_(sheet) {
  var lastColumn = Math.max(sheet.getLastColumn(), AWARD_LOG_HEADERS.length);
  var existing = sheet.getRange(1, 1, 1, lastColumn).getValues()[0];
  var hasHeader = false;
  for (var i = 0; i < existing.length; i++) {
    if (normalizeNameValue(existing[i])) {
      hasHeader = true;
      break;
    }
  }
  if (!hasHeader) {
    sheet.getRange(1, 1, 1, AWARD_LOG_HEADERS.length).setValues([AWARD_LOG_HEADERS]);
    sheet.setFrozenRows(1);
    return;
  }

  var changed = false;
  for (var h = 0; h < AWARD_LOG_HEADERS.length; h++) {
    if (!normalizeNameValue(existing[h])) {
      existing[h] = AWARD_LOG_HEADERS[h];
      changed = true;
    }
  }
  if (changed) sheet.getRange(1, 1, 1, AWARD_LOG_HEADERS.length).setValues([existing.slice(0, AWARD_LOG_HEADERS.length)]);
  sheet.setFrozenRows(1);
}

function buildBadgeMetaMap_(badgesSheet) {
  var data = badgesSheet.getDataRange().getValues();
  var map = {};
  if (!data.length) return map;

  var headers = data[0];
  var badgeIdCol = findColumnIndex(headers, ['מזהה', 'id', 'badge id'], 0);
  var badgeNameCol = findColumnIndex(headers, ['ערך', 'שם', 'name', 'badge name'], 1);
  var badgeLevelCol = findColumnIndex(headers, ['רמה', 'level', 'badge level'], 3);
  var currentCategory = 'כללי';

  for (var i = 1; i < data.length; i++) {
    var row = data[i];
    var rowId = normalizeCredential(row[badgeIdCol]);
    var rowName = row[badgeNameCol];
    if (!rowId && rowName && rowName.toString().indexOf('***') !== -1) {
      currentCategory = rowName.toString().replace(/\*/g, '').trim() || 'כללי';
      continue;
    }
    if (!rowId) continue;
    map[rowId] = {
      id: rowId,
      name: normalizeNameValue(rowName),
      category: currentCategory,
      level: normalizeNameValue(row[badgeLevelCol])
    };
  }

  return map;
}

function makeAwardLogKey_(studentId, badgeId) {
  return normalizeCredential(studentId) + '|' + normalizeCredential(badgeId);
}

function makeAwardRecordId_(studentId, badgeId) {
  return 'award-' + normalizeCredential(studentId) + '-' + normalizeCredential(badgeId);
}

function getExistingAwardLogKeys_(logSheet) {
  var data = logSheet.getDataRange().getValues();
  var keys = {};
  if (data.length < 2) return keys;

  var headers = data[0];
  var studentIdCol = findColumnIndex(headers, ['מזהה תלמיד', 'student id'], 3);
  var badgeIdCol = findColumnIndex(headers, ['מספר תג', 'badge id'], 6);

  for (var i = 1; i < data.length; i++) {
    var studentId = normalizeCredential(data[i][studentIdCol]);
    var badgeId = normalizeCredential(data[i][badgeIdCol]);
    if (studentId && badgeId) keys[makeAwardLogKey_(studentId, badgeId)] = true;
  }

  return keys;
}

function isPendingBadgeCell_(value) {
  return normalizeNameValue(value) === 'המתנה';
}

function addBadgeAwardLogEntries_(ss, awards, source, awardedAt) {
  if (!awards || !awards.length) return { added: 0, skipped: 0 };

  var logSheet = getAwardLogSheet_(ss);
  var existingKeys = getExistingAwardLogKeys_(logSheet);
  var badgesSheet = ss.getSheetByName('Badges');
  var badgeMetaMap = badgesSheet ? buildBadgeMetaMap_(badgesSheet) : {};
  var createdAt = new Date();
  var rows = [];
  var skipped = 0;

  for (var i = 0; i < awards.length; i++) {
    var award = awards[i];
    var studentId = normalizeCredential(award.studentId);
    var badgeId = normalizeCredential(award.badgeId);
    if (!studentId || !badgeId) {
      skipped++;
      continue;
    }

    var key = makeAwardLogKey_(studentId, badgeId);
    if (existingKeys[key]) {
      skipped++;
      continue;
    }

    var meta = award.badgeMeta || badgeMetaMap[badgeId] || {};
    rows.push([
      makeAwardRecordId_(studentId, badgeId),
      awardedAt || createdAt,
      '',
      studentId,
      normalizeNameValue(award.studentName),
      normalizeNameValue(award.className),
      badgeId,
      normalizeNameValue(meta.name),
      normalizeNameValue(meta.category),
      normalizeNameValue(meta.level),
      source || 'הענקה',
      createdAt
    ]);
    existingKeys[key] = true;
  }

  if (rows.length) {
    logSheet.getRange(logSheet.getLastRow() + 1, 1, rows.length, AWARD_LOG_HEADERS.length).setValues(rows);
  }

  return { added: rows.length, skipped: skipped };
}

function backfillBadgeAwardLogOnce() {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var studentsSheet = ss.getSheetByName('Students');
    var badgesSheet = ss.getSheetByName('Badges');
    if (!studentsSheet || !badgesSheet) return { success: false, message: 'חסר גיליון Students או Badges.' };

    var data = studentsSheet.getDataRange().getValues();
    if (data.length < 4) return { success: true, message: 'לא נמצאו תלמידים למעבר.', added: 0, skipped: 0, pending: 0 };

    var demoRow = data[2];
    var badgeMetaMap = buildBadgeMetaMap_(badgesSheet);
    var awards = [];
    var pending = 0;
    var scannedStudents = 0;

    for (var r = 3; r < data.length; r++) {
      var row = data[r];
      var studentId = normalizeCredential(row[0]);
      if (!isStudentId(studentId)) continue;
      scannedStudents++;

      var studentName = normalizeNameValue(row[1]);
      var className = normalizeNameValue(row[2]);
      for (var c = 3; c < demoRow.length; c++) {
        var badgeId = normalizeCredential(demoRow[c]);
        if (!badgeId) continue;

        var cellValue = row[c];
        if (normalizeNameValue(cellValue) === '') continue;
        if (isPendingBadgeCell_(cellValue)) {
          pending++;
          continue;
        }

        awards.push({
          studentId: studentId,
          studentName: studentName,
          className: className,
          badgeId: badgeId,
          badgeMeta: badgeMetaMap[badgeId]
        });
      }
    }

    var result = addBadgeAwardLogEntries_(ss, awards, 'מעבר היסטורי', new Date());
    return {
      success: true,
      message: 'מעבר יומן ההענקות הסתיים.',
      scannedStudents: scannedStudents,
      awardsFound: awards.length,
      added: result.added,
      skipped: result.skipped,
      pending: pending
    };
  } catch (e) {
    return { success: false, message: e.toString() };
  }
}

// ==========================================
// 4. פעולות כתיבה לגיליון
// ==========================================
function processRecommendations(actionType, badgeId, studentIds) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var studentsSheet = ss.getSheetByName('Students');
    var data = studentsSheet.getDataRange().getValues();
    var demoRow = data[2]; 
    var badgeCol = -1;
    for (var c = 3; c < demoRow.length; c++) {
      if (demoRow[c].toString() === badgeId.toString()) { badgeCol = c + 1; break; }
    }
    if (badgeCol === -1) return { success: false, message: 'התג לא נמצא.' };
    var valueToWrite = actionType === 'approve' ? badgeId : 'המתנה';
    var selectedIds = {};
    for (var s = 0; s < studentIds.length; s++) {
      selectedIds[normalizeCredential(studentIds[s])] = true;
    }
    var awardsToLog = [];
    for (var i = 1; i < data.length; i++) {
      var studentId = normalizeCredential(data[i][0]);
      if (selectedIds[studentId]) {
         studentsSheet.getRange(i + 1, badgeCol).setValue(valueToWrite);
         if (actionType === 'approve') {
           awardsToLog.push({
             studentId: studentId,
             studentName: normalizeNameValue(data[i][1]),
             className: normalizeNameValue(data[i][2]),
             badgeId: badgeId
           });
         }
      }
    }
    if (actionType === 'approve') addBadgeAwardLogEntries_(ss, awardsToLog, 'סריקת מבחנים', new Date());
    return { success: true, message: 'הפעולה בוצעה בהצלחה!' };
  } catch (e) { return { success: false, message: e.toString() }; }
}

function assignMultipleBadgesToStudent(studentId, badgeIds) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var studentsSheet = ss.getSheetByName('Students');
    var data = studentsSheet.getDataRange().getValues();
    var studentRow = -1;
    for (var i = 1; i < data.length; i++) {
      if (data[i][0].toString() === studentId.toString()) { studentRow = i + 1; break; }
    }
    if (studentRow === -1) return { success: false, message: 'התלמיד לא נמצא.' };
    var demoRow = data[2]; 
    var awardsToLog = [];
    for (var b = 0; b < badgeIds.length; b++) {
      for (var col = 3; col < demoRow.length; col++) {
        if (demoRow[col].toString() === badgeIds[b].toString()) {
          studentsSheet.getRange(studentRow, col + 1).setValue(badgeIds[b]); 
          awardsToLog.push({
            studentId: normalizeCredential(data[studentRow - 1][0]),
            studentName: normalizeNameValue(data[studentRow - 1][1]),
            className: normalizeNameValue(data[studentRow - 1][2]),
            badgeId: badgeIds[b]
          });
          break;
        }
      }
    }
    addBadgeAwardLogEntries_(ss, awardsToLog, 'הענקה ידנית', new Date());
    return { success: true, message: 'התגים הוענקו!' };
  } catch (e) { return { success: false, message: e.toString() }; }
}
