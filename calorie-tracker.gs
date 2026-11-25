const CALORIE_TRACKER_CONFIG = {
  SPREADSHEET_ID: '1LIdcjZ9feTvX9JN2j6yrmVvo3pliPuI41jlqsFN7MvatbznZYESFkQSn',
  SHEET_NAME: 'DailyCalories',
  EXISTING_CODE_VALIDATION_URL: 'https://script.google.com/macros/s/AKfycbz8b7EhcgalUrbUdZ2soJqUn5ruFl9RaFVhNtVJLCFxgQsOXBF-O2-Je3miyZAGIFJ4/exec',
  DEFAULT_GEMINI_MODEL: 'gemini-flash-latest'
};

function doPost(event) {
  try {
    const request = JSON.parse(event.postData.contents);
    const code = normalizeClientCode_(request.code);
    if (!code) return jsonResponse_({ ok: false, error: 'Enter a valid client code.' });
    if (!validateClientCode_(code)) {
      return jsonResponse_({ ok: false, error: 'Code not found. Please check it and try again.' });
    }

    if (request.action === 'estimate') {
      return jsonResponse_({ ok: true, estimate: estimateFoodCalories_(request.food) });
    }

    const year = Number(request.year);
    if (!isValidYear_(year)) {
      return jsonResponse_({ ok: false, error: 'Choose a year within the next 100 calendar years.' });
    }

    const sheet = getCaloriesSheet_();
    const clientKey = hashClientCode_(code);
    if (request.action === 'load') {
      return jsonResponse_({ ok: true, days: listDays_(sheet, clientKey, year) });
    }
    if (request.action === 'saveDay') {
      const day = normalizeDay_(request.date, request.entries, year);
      saveDay_(sheet, clientKey, day.date, day.entries);
      return jsonResponse_({ ok: true });
    }
    return jsonResponse_({ ok: false, error: 'Unknown request.' });
  } catch (error) {
    console.error(error);
    return jsonResponse_({
      ok: false,
      error: error && error.message ? error.message : 'The request could not be completed.'
    });
  }
}

function validateClientCode_(code) {
  const response = UrlFetchApp.fetch(CALORIE_TRACKER_CONFIG.EXISTING_CODE_VALIDATION_URL, {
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

function getCaloriesSheet_() {
  const spreadsheetId = CALORIE_TRACKER_CONFIG.SPREADSHEET_ID;
  if (!spreadsheetId || spreadsheetId === 'PASTE_YOUR_PRIVATE_SPREADSHEET_ID_HERE') {
    throw new Error('Configure CALORIE_TRACKER_CONFIG.SPREADSHEET_ID before deployment.');
  }
  const spreadsheet = SpreadsheetApp.openById(spreadsheetId);
  let sheet = spreadsheet.getSheetByName(CALORIE_TRACKER_CONFIG.SHEET_NAME);
  if (!sheet) sheet = spreadsheet.insertSheet(CALORIE_TRACKER_CONFIG.SHEET_NAME);
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(['Client Key (HMAC-SHA-256)', 'Date', 'Entries JSON', 'Updated At']);
    sheet.setFrozenRows(1);
    sheet.getRange('B:B').setNumberFormat('@');
  }
  return sheet;
}

function listDays_(sheet, clientKey, year) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return {};
  const rows = sheet.getRange(2, 1, lastRow - 1, 4).getDisplayValues();
  const days = {};
  rows.forEach(function (row) {
    if (row[0] !== clientKey || !row[1].startsWith(year + '-')) return;
    try {
      const entries = JSON.parse(row[2]);
      if (Array.isArray(entries)) days[row[1]] = entries;
    } catch (error) {
      console.error('Skipping invalid calorie data for ' + row[1], error);
    }
  });
  return days;
}

function saveDay_(sheet, clientKey, date, entries) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const lastRow = sheet.getLastRow();
    if (lastRow >= 2) {
      const rows = sheet.getRange(2, 1, lastRow - 1, 4).getDisplayValues();
      for (let i = 0; i < rows.length; i++) {
        if (rows[i][0] === clientKey && rows[i][1] === date) {
          sheet.getRange(i + 2, 3, 1, 2).setValues([[JSON.stringify(entries), new Date()]]);
          return;
        }
      }
    }
    sheet.appendRow([clientKey, date, JSON.stringify(entries), new Date()]);
  } finally {
    lock.releaseLock();
  }
}

function normalizeDay_(date, entries, year) {
  if (typeof date !== 'string' || !/^\d{4}-\d{2}-\d{2}$/.test(date) ||
      Number(date.slice(0, 4)) !== year || !isRealDate_(date)) {
    throw new Error('The selected calendar date is invalid.');
  }
  if (!Array.isArray(entries) || entries.length > 100) {
    throw new Error('A day must contain no more than 100 food entries.');
  }
  const safeEntries = entries.map(function (entry) {
    const name = normalizeText_(entry && entry.name);
    const calories = Number(entry && entry.calories);
    if (!name || name.length > 200 || !Number.isFinite(calories) || calories < 0 || calories > 100000) {
      throw new Error('Each food needs a name (200 characters max) and calories from 0 to 100,000.');
    }
    return {
      id: typeof entry.id === 'string' ? entry.id.slice(0, 100) : '',
      name: name,
      calories: Math.round(calories),
      source: ['database', 'manual', 'google-estimate'].includes(entry.source) ? entry.source : 'manual'
    };
  });
  return { date: date, entries: safeEntries };
}

function estimateFoodCalories_(value) {
  const food = normalizeText_(value);
  if (!food || food.length > 200) throw new Error('Enter a food or brand (200 characters max).');
  const prompt = [
    'Use Google Search to find the calorie information for this exact branded food or product.',
    'Estimate calories for the named package/serving; if no exact match is available, make a clearly labeled reasonable estimate.',
    'Do not confuse calories per 100 g with calories per package. Return only one JSON object with keys:',
    '{"calories": integer, "serving": string, "confidence": "low"|"medium"|"high", "note": string}.',
    'Keep the note short and say when the result is an estimate.',
    'Food: ' + food
  ].join('\n');
  const interaction = requestGeminiInteraction_(prompt);
  const text = interaction.text;
  const jsonMatch = text.match(/\{[\s\S]*\}/);
  if (!jsonMatch) throw new Error('Google returned an estimate in an unexpected format. Try again or enter calories manually.');
  const estimate = JSON.parse(jsonMatch[0]);
  const calories = Number(estimate.calories);
  if (!Number.isFinite(calories) || calories < 0 || calories > 100000) {
    throw new Error('Google did not return a usable calorie estimate. Enter calories manually.');
  }
  return {
    calories: Math.round(calories),
    serving: normalizeText_(estimate.serving).slice(0, 120),
    confidence: ['low', 'medium', 'high'].includes(estimate.confidence) ? estimate.confidence : 'low',
    note: normalizeText_(estimate.note).slice(0, 300),
    sources: interaction.sources
  };
}

function getGeminiModel_() {
  const configuredModel = PropertiesService.getScriptProperties().getProperty('GEMINI_MODEL');
  return normalizeText_(configuredModel) || CALORIE_TRACKER_CONFIG.DEFAULT_GEMINI_MODEL;
}

function requestGeminiInteraction_(input) {
  const properties = PropertiesService.getScriptProperties();
  const apiKey = properties.getProperty('GEMINI_API_KEY');
  if (!apiKey) {
    throw new Error('AI estimates are not configured. Add GEMINI_API_KEY in this Apps Script project settings.');
  }

  const model = getGeminiModel_();
  let response;
  try {
    response = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/interactions', {
      method: 'post',
      contentType: 'application/json',
      headers: { 'x-goog-api-key': apiKey },
      payload: JSON.stringify({
        model: model,
        input: input,
        tools: [{ type: 'google_search' }],
        store: false
      }),
      muteHttpExceptions: true
    });
  } catch (error) {
    console.error('Gemini Interactions API request failed before returning an HTTP response.');
    throw new Error('Gemini request could not reach Google. Check Apps Script authorization and network access.');
  }

  const statusCode = response.getResponseCode();
  let result = {};
  try {
    result = JSON.parse(response.getContentText());
  } catch (error) {
    if (statusCode >= 200 && statusCode < 300) {
      throw new Error('Google returned a non-JSON response. Try again or enter calories manually.');
    }
  }

  if (statusCode < 200 || statusCode >= 300) {
    const providerError = result && result.error || {};
    const providerStatus = normalizeText_(providerError.status);
    const providerMessage = normalizeText_(providerError.message).slice(0, 300);
    throw new Error(
      'Gemini API returned HTTP ' + statusCode +
      (providerStatus ? ' (' + providerStatus + ')' : '') + '. ' +
      (providerMessage || 'Check the API key, model access, and usage quota.') +
      ' Model: ' + model + '. You can change the optional GEMINI_MODEL Script Property without changing code.'
    );
  }

  if (result.status !== 'completed') {
    const detail = normalizeText_(result.error && result.error.message).slice(0, 300);
    throw new Error(
      'Gemini interaction did not complete' +
      (result.status ? ' (status: ' + result.status + ')' : '') + '. ' +
      (detail || 'Try again or enter calories manually.')
    );
  }

  return {
    model: model,
    text: getInteractionOutputText_(result),
    sources: getInteractionSources_(result),
    steps: Array.isArray(result.steps) ? result.steps : []
  };
}

function getInteractionOutputText_(interaction) {
  const steps = Array.isArray(interaction.steps) ? interaction.steps : [];
  return steps.filter(function (step) {
    return step && step.type === 'model_output';
  }).reduce(function (texts, step) {
    const content = Array.isArray(step.content) ? step.content : [];
    content.forEach(function (item) {
      if (item && item.type === 'text' && typeof item.text === 'string') texts.push(item.text);
    });
    return texts;
  }, []).join('\n').trim();
}

function getInteractionSources_(interaction) {
  const steps = Array.isArray(interaction.steps) ? interaction.steps : [];
  const sourcesByUrl = {};
  steps.forEach(function (step) {
    if (!step || step.type !== 'model_output' || !Array.isArray(step.content)) return;
    step.content.forEach(function (item) {
      const annotations = item && Array.isArray(item.annotations) ? item.annotations : [];
      annotations.forEach(function (annotation) {
        const url = normalizeText_(annotation && annotation.url);
        if (annotation && annotation.type === 'url_citation' && /^https?:\/\//.test(url)) {
          sourcesByUrl[url] = {
            title: normalizeText_(annotation.title).slice(0, 160),
            url: url
          };
        }
      });
    });
  });
  return Object.keys(sourcesByUrl).slice(0, 5).map(function (url) {
    return sourcesByUrl[url];
  });
}

function testGeminiConnection() {
  const interaction = requestGeminiInteraction_(
    'Use Google Search to find the calories in one medium apple. Reply with a brief answer.'
  );
  if (!interaction.text) {
    throw new Error('Gemini completed the request but returned no text output.');
  }
  const usedSearch = interaction.steps.some(function (step) {
    return step && (step.type === 'google_search_call' || step.type === 'google_search_result');
  }) || interaction.sources.length > 0;
  console.log(
    'Gemini Interactions API succeeded. Model: ' + interaction.model +
    '. Google Search used: ' + usedSearch + '.'
  );
  if (!usedSearch) {
    throw new Error('Gemini responded, but Google Search was not used. Verify that the configured model supports Search grounding.');
  }
}

function isValidYear_(year) {
  const currentYear = new Date().getFullYear();
  return Number.isInteger(year) && year >= currentYear && year <= currentYear + 99;
}

function isRealDate_(date) {
  const parts = date.split('-').map(Number);
  const parsed = new Date(Date.UTC(parts[0], parts[1] - 1, parts[2]));
  return parsed.getUTCFullYear() === parts[0] &&
    parsed.getUTCMonth() === parts[1] - 1 &&
    parsed.getUTCDate() === parts[2];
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
    .map(function (byte) { return ('0' + (byte & 0xff).toString(16)).slice(-2); })
    .join('');
}

function jsonResponse_(value) {
  return ContentService.createTextOutput(JSON.stringify(value))
    .setMimeType(ContentService.MimeType.JSON);
}
