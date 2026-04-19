function doGet() {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('ระบบบันทึกข้อมูลตัวชี้วัดโรงพยาบาล')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function getKpiTypeMap_(ss) {
  const spreadsheet = ss || SpreadsheetApp.getActiveSpreadsheet();
  const sheet = spreadsheet.getSheetByName('KPI_Definition');
  const data = sheet.getDataRange().getValues();
  const typeMap = {};

  for (let i = 1; i < data.length; i++) {
    const kpiId = String(data[i][0] || '').trim();
    if (!kpiId) {
      continue;
    }

    typeMap[kpiId] = String(data[i][4] || 'Direct') === 'Direct' ? 'Direct' : 'Formula';
  }

  return typeMap;
}

function normalizeResultValue_(value, type) {
  if (value === null || value === undefined || value === '') {
    return '';
  }

  if (String(value).trim().toUpperCase() === 'NA') {
    return 'NA';
  }

  const numericValue = Number(value);
  if (isNaN(numericValue)) {
    return value;
  }

  return Number(numericValue.toFixed(2));
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

function checkLogin(username, password) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const userSheet = ss.getSheetByName('User_DB');
  const userData = userSheet.getDataRange().getValues();
  const settingsSheet = ss.getSheetByName('Settings');
  const settingsData = settingsSheet.getDataRange().getValues();
  let currentYear = 2026;

  for (let i = 1; i < settingsData.length; i++) {
    if (settingsData[i][0] === 'Current_Year') {
      currentYear = settingsData[i][1];
    }
  }

  for (let i = 1; i < userData.length; i++) {
    if (userData[i][2] === username && userData[i][3] === password) {
      const hospitalId = String(userData[i][0] || '').trim();
      return {
        status: 'success',
        hospitalName: userData[i][1],
        hospitalId: hospitalId,
        currentYear: currentYear,
        isAdmin: isAdminHospital_(hospitalId)
      };
    }
  }

  return { status: 'fail' };
}

function getKPIByCategory(category) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('KPI_Definition');
  const data = sheet.getDataRange().getValues();
  const categoryIndex = 2;

  return data.slice(1).filter(function(row) {
    const cellValue = String(row[categoryIndex] || '').trim();
    const searchValue = String(category || '').trim();
    return cellValue === searchValue;
  });
}

function getDashboardMetadata() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('KPI_Definition');
  const data = sheet.getDataRange().getValues();
  const categories = [];
  const seen = {};

  for (let i = 1; i < data.length; i++) {
    const category = String(data[i][2] || '').trim();
    if (category && !seen[category]) {
      seen[category] = true;
      categories.push(category);
    }
  }

  return { categories: categories };
}

function getDashboardData(hospId, year, category) {
  if (isAdminHospital_(hospId)) {
    return getAdminDashboardData_(year, category);
  }

  return getHospitalDashboardData_(hospId, year, category);
}

function getHospitalDashboardData_(hospId, year, category) {
  const definitions = getKPIByCategory(category);
  const existingData = getExistingData(hospId, year);
  let formulaCount = 0;
  let directCount = 0;

  const indicators = definitions.map(function(row) {
    const kpiId = String(row[0] || '');
    const type = String(row[4] || 'Direct') === 'Direct' ? 'Direct' : 'Formula';
    const targetInfo = parseTargetValue_(row[3], type);

    if (type === 'Direct') {
      directCount += 1;
    } else {
      formulaCount += 1;
    }

    return {
      id: kpiId,
      name: String(row[1] || ''),
      category: String(row[2] || ''),
      type: type,
      targetValue: targetInfo.value,
      targetLabel: targetInfo.label,
      months: buildDashboardMonthEntries_(kpiId, existingData)
    };
  });

  return {
    viewMode: 'hospital',
    category: category,
    dominantType: directCount > formulaCount ? 'Direct' : 'Formula',
    indicators: indicators
  };
}

function getAdminDashboardData_(year, category) {
  const definitions = getKPIByCategory(category);
  const allExistingData = getExistingDataAllHospitals_(year);
  const hospitals = getHospitalDirectory_(true);
  let formulaCount = 0;
  let directCount = 0;

  const indicators = definitions.map(function(row) {
    const kpiId = String(row[0] || '');
    const type = String(row[4] || 'Direct') === 'Direct' ? 'Direct' : 'Formula';
    const targetInfo = parseTargetValue_(row[3], type);

    if (type === 'Direct') {
      directCount += 1;
    } else {
      formulaCount += 1;
    }

    return {
      id: kpiId,
      name: String(row[1] || ''),
      category: String(row[2] || ''),
      type: type,
      targetValue: targetInfo.value,
      targetLabel: targetInfo.label,
      hospitals: hospitals.map(function(hospital) {
        return {
          hospitalId: hospital.id,
          hospitalName: hospital.name,
          months: buildHospitalMonthEntries_(hospital.id, kpiId, allExistingData)
        };
      })
    };
  });

  return {
    viewMode: 'admin',
    category: category,
    hospitals: hospitals,
    dominantType: directCount > formulaCount ? 'Direct' : 'Formula',
    indicators: indicators
  };
}

function buildDashboardMonthEntries_(kpiId, existingData) {
  const months = [];

  for (let month = 1; month <= 12; month++) {
    const key = kpiId + '_' + month;
    const savedData = existingData[key];
    const rawResult = savedData ? savedData.res : null;
    const isNA = savedData ? String(rawResult) === 'NA' : false;
    const numericResult = !isNA &&
      rawResult !== '' &&
      rawResult !== null &&
      rawResult !== undefined &&
      !isNaN(Number(rawResult))
        ? Number(rawResult)
        : null;

    months.push({
      month: month,
      num: savedData ? savedData.num : null,
      den: savedData ? savedData.den : null,
      result: numericResult,
      recorded: !!savedData,
      isNA: isNA,
      detail: savedData ? savedData.detail || '' : ''
    });
  }

  return months;
}

function buildHospitalMonthEntries_(hospId, kpiId, allExistingData) {
  const months = [];

  for (let month = 1; month <= 12; month++) {
    const key = hospId + '|' + kpiId + '_' + month;
    const savedData = allExistingData[key];
    const rawResult = savedData ? savedData.res : null;
    const isNA = savedData ? String(rawResult) === 'NA' : false;
    const numericResult = !isNA &&
      rawResult !== '' &&
      rawResult !== null &&
      rawResult !== undefined &&
      !isNaN(Number(rawResult))
        ? Number(rawResult)
        : null;

    months.push({
      month: month,
      num: savedData ? savedData.num : null,
      den: savedData ? savedData.den : null,
      result: numericResult,
      recorded: !!savedData,
      isNA: isNA,
      detail: savedData ? savedData.detail || '' : ''
    });
  }

  return months;
}

function parseTargetValue_(targetRaw, type) {
  if (targetRaw === null || targetRaw === undefined || targetRaw === '') {
    return { value: null, label: '-' };
  }

  if (type === 'Formula') {
    if (typeof targetRaw === 'number') {
      const value = targetRaw > 0 && targetRaw <= 1 ? targetRaw * 100 : targetRaw;
      return {
        value: Number(value),
        label: formatDashboardNumber_(value) + '%'
      };
    }

    const textValue = String(targetRaw).trim();
    const parsedValue = extractNumericTarget_(textValue);
    if (isNaN(parsedValue)) {
      return { value: null, label: textValue };
    }

    const normalizedValue = textValue.indexOf('%') > -1
      ? parsedValue
      : (parsedValue > 0 && parsedValue <= 1 ? parsedValue * 100 : parsedValue);

    return {
      value: normalizedValue,
      label: textValue.indexOf('%') > -1 ? textValue : formatDashboardNumber_(normalizedValue) + '%'
    };
  }

  if (typeof targetRaw === 'number') {
    return {
      value: Number(targetRaw),
      label: formatDashboardNumber_(targetRaw)
    };
  }

  const textValue = String(targetRaw).trim();
  const parsedValue = extractNumericTarget_(textValue);
  return isNaN(parsedValue)
    ? { value: null, label: textValue }
    : { value: parsedValue, label: textValue };
}

function formatDashboardNumber_(value) {
  return Number(Number(value).toFixed(2)).toString();
}

function extractNumericTarget_(textValue) {
  const match = String(textValue || '').match(/[-+]?\d[\d,]*(?:\.\d+)?/);
  if (!match) {
    return NaN;
  }

  return parseFloat(match[0].replace(/,/g, ''));
}

function getExistingData(hospId, year) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('KPI_Data_Entry');
  const data = sheet.getDataRange().getValues();
  const dataMap = {};

  for (let i = 1; i < data.length; i++) {
    if (String(data[i][1]) === String(hospId) && String(data[i][3]) === String(year)) {
      const key = data[i][2] + '_' + data[i][4];
      dataMap[key] = {
        num: data[i][5],
        den: data[i][6],
        res: data[i][7],
        detail: data[i][10]
      };
    }
  }

  return dataMap;
}

function getExistingDataAllHospitals_(year) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('KPI_Data_Entry');
  const data = sheet.getDataRange().getValues();
  const dataMap = {};

  for (let i = 1; i < data.length; i++) {
    if (String(data[i][3]) === String(year)) {
      const key = String(data[i][1]) + '|' + data[i][2] + '_' + data[i][4];
      dataMap[key] = {
        num: data[i][5],
        den: data[i][6],
        res: data[i][7],
        detail: data[i][10]
      };
    }
  }

  return dataMap;
}

function getHospitalDirectory_(excludeAdmin) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const userSheet = ss.getSheetByName('User_DB');
  const userData = userSheet.getDataRange().getValues();
  const hospitals = [];
  const seen = {};

  for (let i = 1; i < userData.length; i++) {
    const hospitalId = String(userData[i][0] || '').trim();
    const hospitalName = String(userData[i][1] || hospitalId).trim();

    if (!hospitalId || seen[hospitalId]) {
      continue;
    }

    if (excludeAdmin && isAdminHospital_(hospitalId)) {
      continue;
    }

    seen[hospitalId] = true;
    hospitals.push({
      id: hospitalId,
      name: hospitalName
    });
  }

  hospitals.sort(function(a, b) {
    return a.name > b.name ? 1 : -1;
  });

  return hospitals;
}

function isAdminHospital_(hospId) {
  return String(hospId || '').trim() === 'HMS001';
}

function saveAllData(payload, hospId, year) {
  try {
    const ss = SpreadsheetApp.openById('1cQzB_b7QWE-np1A5Hf2EHn4_0ckphiTl3JLry86RdJQ');
    const sheet = ss.getSheetByName('KPI_Data_Entry');
    const data = sheet.getDataRange().getValues();
    const idMap = {};
    const kpiTypeMap = getKpiTypeMap_(ss);

    for (let i = 1; i < data.length; i++) {
      if (data[i][0]) {
        idMap[String(data[i][0])] = i + 1;
      }
    }

    payload.forEach(function(item) {
      const recordId = hospId + '_' + item.kpiId + '_' + year + '_' + item.month;
      const kpiType = kpiTypeMap[String(item.kpiId)] === 'Formula' ? 'Formula' : 'Direct';
      const normalizedResult = normalizeResultValue_(item.res, kpiType);
      const rowData = [
        recordId,
        hospId,
        item.kpiId,
        year,
        item.month,
        item.num,
        item.den,
        normalizedResult,
        'Submitted',
        new Date(),
        item.detail
      ];
      let targetRow = idMap[recordId];

      if (!targetRow) {
        targetRow = sheet.getLastRow() + 1;
        idMap[recordId] = targetRow;
      }

      sheet.getRange(targetRow, 1, 1, 11).setValues([rowData]);
      sheet.getRange(targetRow, 8).setNumberFormat('0.00');
    });

    return 'บันทึกสำเร็จ ' + payload.length + ' รายการ';
  } catch (e) {
    return 'ผิดพลาด: ' + e.message;
  }
}
