const PERSONAL_RECORDS_CONFIG = {
  SPREADSHEET_ID: '1btiOINxw5LmBOU2pBT96Jw_FzELP_ynL6wqGPGKArvI',
  SHEET_NAME: 'PersonalRecords',
  EXISTING_CODE_VALIDATION_URL: 'https://script.google.com/macros/s/AKfycbz8b7EhcgalUrbUdZ2soJqUn5ruFl9RaFVhNtVJLCFxgQsOXBF-O2-Je3miyZAGIFJ4/exec'
};

function doPost(event) {
  try {
    const request = JSON.parse(event.postData.contents);
    const code = normalizeClientCode_(request.code);
    if (!code) return jsonResponse_({ ok: false, error: 'Enter a valid client code.' });
    if (!validateClientCode_(code)) {
      return jsonResponse_({ ok: false, error: 'Code not found. Please check it and try again.' });
    }

    const sheet = getRecordsSheet_();
    const clientKey = hashClientCode_(code);
    if (request.action === 'list') {
      return jsonResponse_({ ok: true, records: listRecords_(sheet, clientKey) });
    }
    if (request.action === 'save') {
      if (!Array.isArray(request.records)) {
        return jsonResponse_({ ok: false, error: 'The table data was invalid.' });
      }

      const records = request.records.map(function (item) {
        return {
          id: typeof item.id === 'string' ? item.id : '',
          exercise: normalizeText_(item.exercise),
          record: normalizeText_(item.record)
        };
      });

      for (let i = 0; i < records.length; i++) {
        if (!records[i].exercise || !records[i].record) {
          return jsonResponse_({ ok: false, error: 'Complete both columns for every row before saving.' });
        }
        if (records[i].exercise.length > 200) {
          return jsonResponse_({ ok: false, error: 'Exercise names must be 200 characters or fewer.' });
        }
        if (records[i].record.length > 50000) {
          return jsonResponse_({ ok: false, error: 'Records must be 50,000 characters or fewer because of the Google Sheets cell limit.' });
        }
      }

      syncRecords_(sheet, clientKey, records);
      return jsonResponse_({ ok: true });
    }
    if (request.action === 'add') {
      const exercise = normalizeText_(request.exercise);
      const record = normalizeText_(request.record);
      if (!exercise || !record) {
        return jsonResponse_({ ok: false, error: 'Enter both an exercise and a record.' });
      }
      if (exercise.length > 200) {
        return jsonResponse_({ ok: false, error: 'Exercise names must be 200 characters or fewer.' });
      }
      if (record.length > 50000) {
        return jsonResponse_({ ok: false, error: 'Records must be 50,000 characters or fewer because of the Google Sheets cell limit.' });
      }

      sheet.appendRow([
        Utilities.getUuid(),
        clientKey,
        safeSheetText_(exercise),
        safeSheetText_(record),
        new Date()
      ]);
      return jsonResponse_({ ok: true });
    }
    return jsonResponse_({ ok: false, error: 'Unknown request.' });
  } catch (error) {
    console.error(error);
    return jsonResponse_({ ok: false, error: 'The request could not be completed. Check the Apps Script setup and try again.' });
  }
}

function validateClientCode_(code) {
  const response = UrlFetchApp.fetch(PERSONAL_RECORDS_CONFIG.EXISTING_CODE_VALIDATION_URL, {
    method: 'post',
    contentType: 'text/plain;charset=UTF-8',
    payload: JSON.stringify({ action: 'checkClientCode', code: code }),
    muteHttpExceptions: true
  });
  if (response.getResponseCode() < 200 || response.getResponseCode() >= 300) {
    throw new Error('Existing client-code validation service returned an HTTP error.');
  }

  const result = JSON.parse(response.getContentText());
  return Boolean(result && result.valid === true);
}

function getRecordsSheet_() {
  const spreadsheetId = PERSONAL_RECORDS_CONFIG.SPREADSHEET_ID;
  if (!spreadsheetId || spreadsheetId === 'PASTE_YOUR_PRIVATE_SPREADSHEET_ID_HERE') {
    throw new Error('Configure PERSONAL_RECORDS_CONFIG.SPREADSHEET_ID before deployment.');
  }
  const spreadsheet = SpreadsheetApp.openById(spreadsheetId);
  let sheet = spreadsheet.getSheetByName(PERSONAL_RECORDS_CONFIG.SHEET_NAME);
  if (!sheet) {
    sheet = spreadsheet.insertSheet(PERSONAL_RECORDS_CONFIG.SHEET_NAME);
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(['Record ID', 'Client Key (HMAC-SHA-256)', 'Exercise', 'Record', 'Created At']);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function listRecords_(sheet, clientKey) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  return sheet.getRange(2, 1, lastRow - 1, 5).getDisplayValues()
    .filter(function (row) { return row[1] === clientKey; })
    .map(function (row) {
      return { id: row[0], exercise: row[2], record: row[3] };
    });
}

function syncRecords_(sheet, clientKey, records) {
  const lastRow = sheet.getLastRow();
  if (lastRow >= 2) {
    const existingRows = sheet.getRange(2, 1, lastRow - 1, 5).getDisplayValues();
    for (let i = existingRows.length - 1; i >= 0; i--) {
      if (existingRows[i][1] === clientKey) {
        sheet.deleteRow(i + 2);
      }
    }
  }

  records.forEach(function (item) {
    sheet.appendRow([
      item.id || Utilities.getUuid(),
      clientKey,
      safeSheetText_(item.exercise),
      safeSheetText_(item.record),
      new Date()
    ]);
  });
}

function normalizeClientCode_(value) {
  return typeof value === 'string' ? value.trim().toUpperCase() : '';
}

function normalizeText_(value) {
  return typeof value === 'string' ? value.trim() : '';
}

function hashClientCode_(code) {
  const properties = PropertiesService.getScriptProperties();
  let secret = properties.getProperty('CLIENT_KEY_SECRET');
  if (!secret) {
    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      secret = properties.getProperty('CLIENT_KEY_SECRET');
      if (!secret) {
        secret = Utilities.getUuid() + Utilities.getUuid();
        properties.setProperty('CLIENT_KEY_SECRET', secret);
      }
    } finally {
      lock.releaseLock();
    }
  }
  return Utilities.computeHmacSha256Signature(code, secret)
    .map(function (byte) {
      return ('0' + (byte & 0xff).toString(16)).slice(-2);
    })
    .join('');
}

function safeSheetText_(value) {
  return /^[=+\-@\t\r]/.test(value) ? "'" + value : value;
}

function jsonResponse_(value) {
  return ContentService.createTextOutput(JSON.stringify(value))
    .setMimeType(ContentService.MimeType.JSON);
}
