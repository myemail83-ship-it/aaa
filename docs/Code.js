/**
 * ==========================================================================
 * 吉曜工程｜行動端工作日誌、現場照片與 PDF 查驗報告 - Google Apps Script 完整版
 * ==========================================================================
 * 支援四大核心工作表（完全相容原有舊版資料，絕不影響歷史紀錄）：
 * 1. 📗 工作日誌明細 (工作日誌明細)
 * 2. 📙 人員出勤薪資結算 (人員出勤薪資結算)
 * 3. 📘 協力廠商名冊 (協力廠商名冊)
 * 4. 📷 現場照片與PDF紀錄 (現場照片與PDF紀錄) ← 新增，供日報表顯示照片與 PDF
 * ==========================================================================
 */

var SHEET_LOGS_NAME = '工作日誌明細';
var SHEET_PAYROLL_NAME = '人員出勤薪資結算';
var SHEET_PARTNERS_NAME = '協力廠商名冊';
var SHEET_PHOTOS_NAME = '現場照片與PDF紀錄';
var SHEET_EXPENSES_NAME = '現場其他支出';

function formatDateString(val) {
  if (!val) return '';
  if (val instanceof Date) {
    return Utilities.formatDate(val, 'Asia/Taipei', 'yyyy-MM-dd');
  }
  var str = String(val).trim();
  if (str.indexOf('T') !== -1 || str.indexOf('GMT') !== -1 || str.indexOf('標準時間') !== -1) {
    try {
      var d = new Date(str);
      if (!isNaN(d.getTime())) {
        return Utilities.formatDate(d, 'Asia/Taipei', 'yyyy-MM-dd');
      }
    } catch (e) {}
  }
  str = str.replace(/\//g, '-').replace(/\./g, '-');
  var parts = str.split('-');
  if (parts.length === 3) {
    var y = parts[0].trim();
    var m = parts[1].trim();
    var d = parts[2].trim().split(' ')[0];
    if (y.length <= 3 && Number(y) < 1900) {
      y = String(Number(y) + 1911);
    }
    if (m.length === 1) m = '0' + m;
    if (d.length === 1) d = '0' + d;
    return y + '-' + m + '-' + d;
  }
  return str;
}

function formatTimeString(val) {
  if (!val) return '';
  if (val instanceof Date) {
    return Utilities.formatDate(val, 'Asia/Taipei', 'HH:mm');
  }
  var str = String(val).trim();
  if (str.indexOf('1899') !== -1 || str.indexOf('GMT') !== -1 || str.indexOf('標準時間') !== -1) {
    try {
      var d = new Date(str);
      if (!isNaN(d.getTime())) {
        return Utilities.formatDate(d, 'Asia/Taipei', 'HH:mm');
      }
    } catch (e) {}
  }
  var match = str.match(/\b(\d{1,2}):(\d{2})\b/);
  if (match) {
    var h = match[1].length === 1 ? ('0' + match[1]) : match[1];
    return h + ':' + match[2];
  }
  return str;
}

function findTargetSheet(ss, sheetName) {
  var sheet = ss.getSheetByName(sheetName);
  if (sheet) return sheet;

  var allSheets = ss.getSheets();
  for (var i = 0; i < allSheets.length; i++) {
    var s = allSheets[i];
    var sName = s.getName().trim();
    if (sheetName === SHEET_PARTNERS_NAME) {
      if (sName.indexOf('協力廠商') !== -1 || sName.indexOf('廠商') !== -1 || sName.toLowerCase().indexOf('partner') !== -1) {
        return s;
      }
    } else if (sheetName === SHEET_LOGS_NAME) {
      if (sName.indexOf('工作日誌') !== -1 || sName.indexOf('日誌') !== -1 || sName === '工作表1' || sName === 'Sheet1') {
        return s;
      }
    } else if (sheetName === SHEET_PAYROLL_NAME) {
      if (sName.indexOf('薪資') !== -1 || sName.indexOf('出勤') !== -1 || sName.toLowerCase().indexOf('payroll') !== -1) {
        return s;
      }
    } else if (sheetName === SHEET_PHOTOS_NAME) {
      if (sName.indexOf('現場照片') !== -1 || sName.toLowerCase() === 'photos') {
        return s;
      }
    } else if (sheetName === SHEET_EXPENSES_NAME) {
      if (sName.indexOf('支出') !== -1 || sName.toLowerCase() === 'expenses') {
        return s;
      }
    }
  }
  return null;
}

function readExpensesSheet(ss) {
  var sheetExp = findTargetSheet(ss, SHEET_EXPENSES_NAME);
  var expenses = [];
  if (!sheetExp) return expenses;
  var lastRow = sheetExp.getLastRow();
  if (lastRow <= 1) return expenses;

  var values = sheetExp.getRange(2, 1, lastRow - 1, 8).getValues();
  for (var i = 0; i < values.length; i++) {
    var row = values[i];
    if (!row[0] && !row[3]) continue;
    expenses.push({
      id: String(row[0] || ('exp_' + (i + 1))),
      date: formatDateString(row[1]),
      category: String(row[2] || '其他支出').trim(),
      item: String(row[3] || '').trim(),
      amount: Number(row[4]) || 0,
      payer: String(row[5] || '').trim(),
      receiptNo: String(row[6] || '').trim(),
      notes: String(row[7] || '').trim()
    });
  }
  return expenses;
}

function readPhotosSheet(ss) {
  var sheetPhotos = findTargetSheet(ss, SHEET_PHOTOS_NAME);
  var photos = [];
  if (!sheetPhotos) return photos;
  var lastRow = sheetPhotos.getLastRow();
  if (lastRow <= 1) return photos;

  var values = sheetPhotos.getRange(2, 1, lastRow - 1, 10).getValues();
  for (var i = 0; i < values.length; i++) {
    var row = values[i];
    if (!row[0] && !row[5]) continue;
    photos.push({
      id: String(row[0] || ('M_' + (i + 1))),
      date: formatDateString(row[1]),
      site: String(row[2] || '').trim(),
      type: String(row[3] || 'photo').trim().toLowerCase(),
      fileName: String(row[4] || '').trim(),
      fileUrl: String(row[5] || '').trim(),
      thumbUrl: String(row[6] || '').trim(),
      uploader: String(row[7] || '吉曜工程').trim(),
      memo: String(row[8] || '').trim(),
      uploadedAt: String(row[9] || '').trim()
    });
  }
  return photos;
}

function getOrCreateDriveFolder(parentFolder, folderName) {
  var it = parentFolder.getFoldersByName(folderName);
  if (it.hasNext()) return it.next();
  return parentFolder.createFolder(folderName);
}

function handleUploadMedia(ss, payload) {
  var sheetPhotos = findTargetSheet(ss, SHEET_PHOTOS_NAME) || ss.insertSheet(SHEET_PHOTOS_NAME);
  initSingleSheetHeader(sheetPhotos, SHEET_PHOTOS_NAME);

  var dateStr = formatDateString(payload.date) || Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy-MM-dd');
  var ymStr = dateStr.slice(0, 7);
  var siteName = String(payload.site || '未分類工地').trim() || '未分類工地';
  var mediaType = String(payload.type || 'photo').toLowerCase() === 'pdf' ? 'pdf' : 'photo';
  var fileName = String(payload.fileName || ('jiyao_' + Date.now() + (mediaType === 'pdf' ? '.pdf' : '.jpg')));
  var mimeType = String(payload.mimeType || (mediaType === 'pdf' ? 'application/pdf' : 'image/jpeg'));
  var uploader = String(payload.uploader || '吉曜工程').trim();
  var memo = String(payload.memo || '').trim();
  var base64Data = String(payload.base64Data || '');

  if (!base64Data) {
    return createJsonResponse({
      success: false,
      status: 'error',
      message: '缺少檔案內容 (base64Data)'
    });
  }

  // 自動在 Google Drive 建立：吉曜工程_現場紀錄 / <工地名稱> / <YYYY-MM>
  var rootFolder = getOrCreateDriveFolder(DriveApp.getRootFolder(), '吉曜工程_現場紀錄');
  var siteFolder = getOrCreateDriveFolder(rootFolder, siteName);
  var monthFolder = getOrCreateDriveFolder(siteFolder, ymStr);

  var bytes = Utilities.base64Decode(base64Data);
  var blob = Utilities.newBlob(bytes, mimeType, fileName);
  var file = monthFolder.createFile(blob);

  // 開放知道連結者可檢視，讓日報表網頁直接預覽縮圖與開啟 PDF
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

  var fileId = file.getId();
  var fileUrl = 'https://drive.google.com/file/d/' + fileId + '/view';
  var thumbUrl = mediaType === 'photo'
    ? ('https://drive.google.com/thumbnail?id=' + fileId + '&sz=w600')
    : '';
  var id = 'M_' + Date.now() + '_' + Math.floor(Math.random() * 1000);
  var uploadedAt = Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy-MM-dd HH:mm:ss');

  sheetPhotos.appendRow([
    id, dateStr, siteName, mediaType, fileName,
    fileUrl, thumbUrl, uploader, memo, uploadedAt
  ]);

  return createJsonResponse({
    success: true,
    status: 'ok',
    id: id,
    fileName: fileName,
    fileUrl: fileUrl,
    thumbUrl: thumbUrl,
    uploadedAt: uploadedAt
  });
}

function doGet(e) {
  var action = (e && e.parameter && e.parameter.action) ? e.parameter.action : 'fetch';

  if (action === 'ping') {
    return createJsonResponse({
      success: true,
      message: 'Google 試算表連線正常！系統已成功連線至雲端資料庫（含照片與 PDF 整合）。',
      timestamp: Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy-MM-dd HH:mm:ss')
    });
  }

  if (action === 'fetch' || action === 'getAll') {
    var ss = SpreadsheetApp.getActiveSpreadsheet();

    var sheetLogs = findTargetSheet(ss, SHEET_LOGS_NAME);
    var logs = [];
    if (sheetLogs) {
      var lastRow = sheetLogs.getLastRow();
      if (lastRow > 1) {
        var values = sheetLogs.getRange(2, 1, lastRow - 1, 15).getValues();
        for (var i = 0; i < values.length; i++) {
          var row = values[i];
          if (!row[0] && !row[1] && !row[2]) continue;

          logs.push({
            id: String(row[0] || ('log_' + (i + 1))),
            date: formatDateString(row[1]),
            empName: String(row[2] || ''),
            empId: String(row[3] || ''),
            dept: String(row[4] || ''),
            role: String(row[5] || ''),
            status: String(row[6] || '已簽到'),
            checkInTime: formatTimeString(row[7]),
            checkOutTime: formatTimeString(row[8]),
            hours: Number(row[9]) || 8.0,
            estimatedSalary: Number(row[10]) || 0,
            location: String(row[11] || ''),
            content: String(row[12] || ''),
            notes: String(row[13] || '')
          });
        }
      }
    }

    var sheetPartners = findTargetSheet(ss, SHEET_PARTNERS_NAME);
    var partners = [];
    if (sheetPartners) {
      var pLastRow = sheetPartners.getLastRow();
      if (pLastRow > 1) {
        var pValues = sheetPartners.getRange(2, 1, pLastRow - 1, 6).getValues();
        for (var j = 0; j < pValues.length; j++) {
          var pRow = pValues[j];
          if (!pRow[1] && !pRow[2]) continue;
          partners.push({
            id: String(pRow[0] || ('p_' + (j + 1))),
            name: String(pRow[1] || '').trim(),
            url: String(pRow[2] || '').trim(),
            category: String(pRow[3] || '協力合作').trim(),
            note: String(pRow[4] || '').trim(),
            icon: String(pRow[5] || 'external-link').trim()
          });
        }
      }
    }

    var photos = readPhotosSheet(ss);
    var expenses = readExpensesSheet(ss);

    return createJsonResponse({
      success: true,
      message: '成功讀取 Google 試算表資料庫',
      count: logs.length,
      logs: logs,
      partners: partners,
      expenses: expenses,
      photos: photos,
      timestamp: Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy-MM-dd HH:mm:ss')
    });
  }

  return createJsonResponse({
    success: false,
    message: '未知或不支援的請求動作: ' + action
  });
}

function doPost(e) {
  try {
    var bodyText = e.postData.contents;
    var payload = JSON.parse(bodyText);
    var action = payload.action || 'syncAll';

    var ss = SpreadsheetApp.getActiveSpreadsheet();

    // 新增：接收吉曜工程 APK 上傳的 PDF 查驗報告或壓縮現場照片
    if (action === 'uploadMedia') {
      return handleUploadMedia(ss, payload);
    }

    initSheetsIfNotExist(ss);

    if (action === 'syncAll') {
      var logs = payload.logs || [];
      var employees = payload.employees || [];
      var partners = payload.partners || [];
      var expenses = payload.expenses || [];
      var summaries = payload.summaries || [];
      var syncTime = Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy-MM-dd HH:mm:ss');

      // 1. 覆寫日誌明細
      var sheetLogs = findTargetSheet(ss, SHEET_LOGS_NAME) || ss.insertSheet(SHEET_LOGS_NAME);
      initSingleSheetHeader(sheetLogs, SHEET_LOGS_NAME);
      if (sheetLogs.getLastRow() > 1) {
        sheetLogs.getRange(2, 1, sheetLogs.getLastRow() - 1, 15).clearContent();
      }

      if (logs.length > 0) {
        var logRows = [];
        for (var i = 0; i < logs.length; i++) {
          var l = logs[i];
          var dateFormatted = formatDateString(l.date);
          logRows.push([
            l.id || ('log_' + (i + 1)),
            dateFormatted,
            l.empName || '',
            l.empId || '',
            l.dept || '',
            l.role || '',
            l.status || '已簽到',
            formatTimeString(l.checkInTime),
            formatTimeString(l.checkOutTime),
            Number(l.hours) || 8.0,
            Number(l.salary || l.estimatedSalary || l.wage || 0),
            l.location || '',
            l.content || '',
            l.notes || '',
            syncTime
          ]);
        }
        sheetLogs.getRange(2, 1, logRows.length, 15).setValues(logRows);
      }

      // 2. 覆寫薪資結算表
      var sheetPayroll = findTargetSheet(ss, SHEET_PAYROLL_NAME) || ss.insertSheet(SHEET_PAYROLL_NAME);
      initSingleSheetHeader(sheetPayroll, SHEET_PAYROLL_NAME);
      if (sheetPayroll.getLastRow() > 1) {
        sheetPayroll.getRange(2, 1, sheetPayroll.getLastRow() - 1, 11).clearContent();
      }

      if (summaries.length > 0) {
        var payrollRows = [];
        for (var k = 0; k < summaries.length; k++) {
          var s = summaries[k];
          payrollRows.push([
            s.empId || '',
            s.empName || '',
            s.dept || '',
            s.role || '',
            s.phone || '',
            s.salaryType === 'hourly' ? '按時計薪' : '按日計薪',
            Number(s.salaryRate) || 0,
            Number(s.daysWorked) || 0,
            Number(s.totalHours) || 0,
            Number(s.totalSalary) || 0,
            syncTime
          ]);
        }
        sheetPayroll.getRange(2, 1, payrollRows.length, 11).setValues(payrollRows);
      }

      // 3. 覆寫協力廠商名冊
      var sheetPartners = findTargetSheet(ss, SHEET_PARTNERS_NAME) || ss.insertSheet(SHEET_PARTNERS_NAME);
      initSingleSheetHeader(sheetPartners, SHEET_PARTNERS_NAME);
      if (sheetPartners.getLastRow() > 1) {
        sheetPartners.getRange(2, 1, sheetPartners.getLastRow() - 1, 7).clearContent();
      }

      if (partners.length > 0) {
        var partnerRows = [];
        for (var p = 0; p < partners.length; p++) {
          var item = partners[p];
          partnerRows.push([
            item.id || ('p_' + (p + 1)),
            item.name || '',
            item.url || '',
            item.category || '協力合作',
            item.note || '',
            item.icon || 'external-link',
            syncTime
          ]);
        }
        sheetPartners.getRange(2, 1, partnerRows.length, 7).setValues(partnerRows);
      }

      // 4. 覆寫現場其他支出
      var sheetExp = findTargetSheet(ss, SHEET_EXPENSES_NAME) || ss.insertSheet(SHEET_EXPENSES_NAME);
      initSingleSheetHeader(sheetExp, SHEET_EXPENSES_NAME);
      if (sheetExp.getLastRow() > 1) {
        sheetExp.getRange(2, 1, sheetExp.getLastRow() - 1, 9).clearContent();
      }

      if (expenses.length > 0) {
        var expRows = [];
        for (var x = 0; x < expenses.length; x++) {
          var ex = expenses[x];
          expRows.push([
            ex.id || ('exp_' + (x + 1)),
            formatDateString(ex.date),
            ex.category || '其他支出',
            ex.item || '',
            Number(ex.amount) || 0,
            ex.payer || '',
            ex.receiptNo || '',
            ex.notes || '',
            syncTime
          ]);
        }
        sheetExp.getRange(2, 1, expRows.length, 9).setValues(expRows);
      }

      return createJsonResponse({
        success: true,
        message: 'Google 試算表資料庫同步成功！',
        syncedLogsCount: logs.length,
        syncedPartnersCount: partners.length,
        syncedExpensesCount: expenses.length,
        syncTime: syncTime
      });
    }

    return createJsonResponse({
      success: false,
      message: '不支援的 POST 動作: ' + action
    });
  } catch (err) {
    return createJsonResponse({
      success: false,
      status: 'error',
      message: '處理同步請求失敗: ' + err.toString()
    });
  }
}

function initSingleSheetHeader(sheet, sheetType) {
  if (!sheet) return;
  if (sheetType === SHEET_LOGS_NAME) {
    var logsHeaders = [
      '日誌ID', '工作日期', '同仁姓名', '工號', '部門組別',
      '職稱角色', '出勤狀態', '簽到時間', '簽退時間', '工時(小時)',
      '估算薪資', '工作地點', '工作內容', '備註說明', '同步更新時間'
    ];
    if (sheet.getLastRow() === 0 || sheet.getRange(1, 1).getValue() !== logsHeaders[0]) {
      sheet.getRange(1, 1, 1, logsHeaders.length).setValues([logsHeaders]);
      sheet.getRange(1, 1, 1, logsHeaders.length)
        .setBackground('#10b981')
        .setFontColor('#ffffff')
        .setFontWeight('bold')
        .setHorizontalAlignment('center');
      sheet.setFrozenRows(1);
    }
  } else if (sheetType === SHEET_PAYROLL_NAME) {
    var payrollHeaders = [
      '工號', '員工姓名', '部門組別', '職稱角色', '聯絡電話',
      '計薪方式', '薪料金額標準', '當月出工天數', '當月累計工時', '應發薪水累計',
      '同步更新時間'
    ];
    if (sheet.getLastRow() === 0 || sheet.getRange(1, 1).getValue() !== payrollHeaders[0]) {
      sheet.getRange(1, 1, 1, payrollHeaders.length).setValues([payrollHeaders]);
      sheet.getRange(1, 1, 1, payrollHeaders.length)
        .setBackground('#f59e0b')
        .setFontColor('#ffffff')
        .setFontWeight('bold')
        .setHorizontalAlignment('center');
      sheet.setFrozenRows(1);
    }
  } else if (sheetType === SHEET_PARTNERS_NAME) {
    var partnerHeaders = [
      '廠商代碼', '協力廠商名稱', '網站系統網址', '類別分類',
      '備註說明', '圖示標籤', '同步更新時間'
    ];
    if (sheet.getLastRow() === 0 || sheet.getRange(1, 1).getValue() !== partnerHeaders[0]) {
      sheet.getRange(1, 1, 1, partnerHeaders.length).setValues([partnerHeaders]);
      sheet.getRange(1, 1, 1, partnerHeaders.length)
        .setBackground('#2563eb')
        .setFontColor('#ffffff')
        .setFontWeight('bold')
        .setHorizontalAlignment('center');
      sheet.setFrozenRows(1);
    }
  } else if (sheetType === SHEET_PHOTOS_NAME) {
    var photoHeaders = [
      '紀錄ID', '工作日期', '案場名稱', '檔案類型', '檔案名稱',
      '雲端檢視連結', '縮圖連結', '上傳人員', '備註說明', '上傳時間'
    ];
    if (sheet.getLastRow() === 0 || sheet.getRange(1, 1).getValue() !== photoHeaders[0]) {
      sheet.getRange(1, 1, 1, photoHeaders.length).setValues([photoHeaders]);
      sheet.getRange(1, 1, 1, photoHeaders.length)
        .setBackground('#7c3aed')
        .setFontColor('#ffffff')
        .setFontWeight('bold')
        .setHorizontalAlignment('center');
      sheet.setFrozenRows(1);
    }
  } else if (sheetType === SHEET_EXPENSES_NAME) {
    var expHeaders = [
      '支出ID', '支出日期', '費用類別', '項目說明', '金額(NT$)',
      '經手付款人', '發票/收據號碼', '備註/案場', '同步更新時間'
    ];
    if (sheet.getLastRow() === 0 || sheet.getRange(1, 1).getValue() !== expHeaders[0]) {
      sheet.getRange(1, 1, 1, expHeaders.length).setValues([expHeaders]);
      sheet.getRange(1, 1, 1, expHeaders.length)
        .setBackground('#ea580c')
        .setFontColor('#ffffff')
        .setFontWeight('bold')
        .setHorizontalAlignment('center');
      sheet.setFrozenRows(1);
    }
  }
}

function initSheetsIfNotExist(ss) {
  var sLogs = findTargetSheet(ss, SHEET_LOGS_NAME);
  if (!sLogs) {
    var defaultSheet = ss.getSheetByName('工作表1') || ss.getSheetByName('Sheet1');
    if (defaultSheet && defaultSheet.getLastRow() <= 1) {
      defaultSheet.setName(SHEET_LOGS_NAME);
      sLogs = defaultSheet;
    } else {
      sLogs = ss.insertSheet(SHEET_LOGS_NAME);
    }
  }
  initSingleSheetHeader(sLogs, SHEET_LOGS_NAME);

  var sPayroll = findTargetSheet(ss, SHEET_PAYROLL_NAME) || ss.insertSheet(SHEET_PAYROLL_NAME);
  initSingleSheetHeader(sPayroll, SHEET_PAYROLL_NAME);

  var sPartners = findTargetSheet(ss, SHEET_PARTNERS_NAME) || ss.insertSheet(SHEET_PARTNERS_NAME);
  initSingleSheetHeader(sPartners, SHEET_PARTNERS_NAME);

  var sPhotos = findTargetSheet(ss, SHEET_PHOTOS_NAME) || ss.insertSheet(SHEET_PHOTOS_NAME);
  initSingleSheetHeader(sPhotos, SHEET_PHOTOS_NAME);

  var sExpenses = findTargetSheet(ss, SHEET_EXPENSES_NAME) || ss.insertSheet(SHEET_EXPENSES_NAME);
  initSingleSheetHeader(sExpenses, SHEET_EXPENSES_NAME);
}

function createJsonResponse(data) {
  return ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}
