/**
 * LocationGrasper — Google Apps Script Backend
 *
 * Stores visitor analytics, duplicate visitor detection, and click events
 * in Google Sheets.
 *
 * Sheets auto-created:
 *   1. Visitors — Unique visitor registry (deduplicated by Visitor ID)
 *   2. Visits   — Full log of every page visit
 *   3. Clicks   — Full log of tracked click interactions
 */

const SHEET_NAMES = {
  VISITORS: 'Visitors',
  VISITS: 'Visits',
  CLICKS: 'Clicks',
};

const HEADERS = {
  [SHEET_NAMES.VISITORS]: [
    'Visitor ID',
    'First Seen',
    'Last Seen',
    'Visit Status',
    'Visit Count',
    'IP Address',
    'City',
    'State/Region',
    'Country',
    'Latitude',
    'Longitude',
    'Geo Permission',
    'ISP / Network',
    'Browser',
    'Browser Version',
    'OS',
    'Device Type',
    'Screen Resolution',
    'Language',
    'Timezone',
    'Referrer URL',
    'Page URL',
    'Consent Given',
  ],
  [SHEET_NAMES.VISITS]: [
    'Timestamp',
    'Visitor ID',
    'Session ID',
    'Visit Type',
    'IP Address',
    'City',
    'State/Region',
    'Country',
    'Latitude',
    'Longitude',
    'ISP / Network',
    'Browser',
    'OS',
    'Device Type',
    'Screen Resolution',
    'Language',
    'Timezone',
    'Referrer URL',
    'Page URL',
  ],
  [SHEET_NAMES.CLICKS]: [
    'Timestamp',
    'Visitor ID',
    'Session ID',
    'Element Tag',
    'Element Label',
    'Element ID',
    'Target URL',
    'Page URL',
  ],
};

/**
 * Run this once manually from the Apps Script editor (or let it auto-run
 * on the first request) to create and format all required sheets.
 */
function setupSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  Object.keys(HEADERS).forEach((name) => {
    ensureSheet_(ss, name, HEADERS[name]);
  });
}

function ensureSheet_(ss, name, headers) {
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(headers);
    const headerRange = sheet.getRange(1, 1, 1, headers.length);
    headerRange.setFontWeight('bold');
    headerRange.setBackground('#0f172a');
    headerRange.setFontColor('#f8fafc');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

/**
 * HTTP GET handler
 * Supports:
 *   ?action=ping       -> health check
 *   ?action=dashboard  -> returns summary metrics, visitors, and clicks
 */
function doGet(e) {
  try {
    const action = (e && e.parameter && e.parameter.action) || 'dashboard';

    if (action === 'ping') {
      return jsonResponse_({ ok: true, service: 'LocationGrasper GAS Backend', timestamp: new Date().toISOString() });
    }

    if (action === 'dashboard') {
      const ss = SpreadsheetApp.getActiveSpreadsheet();
      setupSheets();
      const visitors = sheetToObjects_(ss.getSheetByName(SHEET_NAMES.VISITORS));
      const visits = sheetToObjects_(ss.getSheetByName(SHEET_NAMES.VISITS));
      const clicks = sheetToObjects_(ss.getSheetByName(SHEET_NAMES.CLICKS));

      const uniqueVisitors = visitors.length;
      const totalVisits = visits.length;
      const returningVisitors = visitors.filter((v) => Number(v['Visit Count'] || 1) > 1).length;
      const totalClicks = clicks.length;
      const geoOptIns = visitors.filter((v) => v['Geo Permission'] === 'granted').length;

      return jsonResponse_({
        ok: true,
        summary: {
          uniqueVisitors,
          totalVisits,
          returningVisitors,
          totalClicks,
          geoOptIns,
        },
        visitors: visitors.slice(-200).reverse(),
        visits: visits.slice(-200).reverse(),
        clicks: clicks.slice(-200).reverse(),
      });
    }

    return jsonResponse_({ ok: false, error: 'Unknown action: ' + action });
  } catch (err) {
    return jsonResponse_({ ok: false, error: err.message });
  }
}

/**
 * HTTP POST handler
 * Expects text/plain JSON body to avoid CORS preflight in browsers:
 *   { action: 'visit' | 'geo_update' | 'click', payload: { ... } }
 */
function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);

  try {
    if (!e || !e.postData || !e.postData.contents) {
      return jsonResponse_({ ok: false, error: 'Empty request body' });
    }

    const body = JSON.parse(e.postData.contents);
    const action = body.action;
    const data = body.payload || {};

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    setupSheets();

    if (action === 'visit') {
      const result = handleVisit_(ss, data);
      return jsonResponse_({ ok: true, ...result });
    }

    if (action === 'geo_update') {
      const result = handleGeoUpdate_(ss, data);
      return jsonResponse_({ ok: true, ...result });
    }

    if (action === 'click') {
      handleClick_(ss, data);
      return jsonResponse_({ ok: true });
    }

    return jsonResponse_({ ok: false, error: 'Unsupported action: ' + action });
  } catch (err) {
    return jsonResponse_({ ok: false, error: err.message });
  } finally {
    lock.releaseLock();
  }
}

function handleVisit_(ss, d) {
  const visitorsSheet = ss.getSheetByName(SHEET_NAMES.VISITORS);
  const visitsSheet = ss.getSheetByName(SHEET_NAMES.VISITS);

  const visitorId = String(d.visitorId || '').trim();
  const timestamp = d.timestamp || new Date().toISOString();

  // Duplicate visitor detection by Visitor ID in column A
  const existingRowIndex = findVisitorRow_(visitorsSheet, visitorId);
  let isDuplicate = false;
  let visitCount = 1;
  let visitStatus = 'New';

  if (existingRowIndex > 1) {
    isDuplicate = true;
    visitStatus = 'Returning';
    const currentCount = Number(visitorsSheet.getRange(existingRowIndex, 5).getValue() || 1);
    visitCount = currentCount + 1;

    // Update Last Seen, Visit Status, Visit Count, and latest network/device metadata
    visitorsSheet.getRange(existingRowIndex, 3).setValue(timestamp);
    visitorsSheet.getRange(existingRowIndex, 4).setValue(visitStatus);
    visitorsSheet.getRange(existingRowIndex, 5).setValue(visitCount);
    if (d.ipAddress) visitorsSheet.getRange(existingRowIndex, 6).setValue(d.ipAddress);
    if (d.city) visitorsSheet.getRange(existingRowIndex, 7).setValue(d.city);
    if (d.state) visitorsSheet.getRange(existingRowIndex, 8).setValue(d.state);
    if (d.country) visitorsSheet.getRange(existingRowIndex, 9).setValue(d.country);
    if (d.latitude !== undefined && d.latitude !== '') visitorsSheet.getRange(existingRowIndex, 10).setValue(d.latitude);
    if (d.longitude !== undefined && d.longitude !== '') visitorsSheet.getRange(existingRowIndex, 11).setValue(d.longitude);
    if (d.geoPermission) visitorsSheet.getRange(existingRowIndex, 12).setValue(d.geoPermission);
    if (d.isp) visitorsSheet.getRange(existingRowIndex, 13).setValue(d.isp);
    visitorsSheet.getRange(existingRowIndex, 22).setValue(d.pageUrl || '');
  } else {
    visitorsSheet.appendRow([
      visitorId,
      timestamp,
      timestamp,
      visitStatus,
      visitCount,
      d.ipAddress || 'Unavailable',
      d.city || 'Unknown',
      d.state || 'Unknown',
      d.country || 'Unknown',
      d.latitude !== undefined ? d.latitude : '',
      d.longitude !== undefined ? d.longitude : '',
      d.geoPermission || 'not_requested',
      d.isp || 'Unavailable',
      d.browser || 'Unknown',
      d.browserVersion || '',
      d.os || 'Unknown',
      d.deviceType || 'Unknown',
      d.screenResolution || '',
      d.language || '',
      d.timezone || '',
      d.referrerUrl || 'Direct',
      d.pageUrl || '',
      d.consentGiven ? 'Yes' : 'No',
    ]);
  }

  // Always log the individual visit event
  visitsSheet.appendRow([
    timestamp,
    visitorId,
    d.sessionId || '',
    visitStatus,
    d.ipAddress || 'Unavailable',
    d.city || 'Unknown',
    d.state || 'Unknown',
    d.country || 'Unknown',
    d.latitude !== undefined ? d.latitude : '',
    d.longitude !== undefined ? d.longitude : '',
    d.isp || 'Unavailable',
    (d.browser || 'Unknown') + (d.browserVersion ? ' ' + d.browserVersion : ''),
    d.os || 'Unknown',
    d.deviceType || 'Unknown',
    d.screenResolution || '',
    d.language || '',
    d.timezone || '',
    d.referrerUrl || 'Direct',
    d.pageUrl || '',
  ]);

  return { isDuplicate, visitCount, visitStatus };
}

function handleGeoUpdate_(ss, d) {
  const visitorsSheet = ss.getSheetByName(SHEET_NAMES.VISITORS);
  const visitorId = String(d.visitorId || '').trim();
  const rowIndex = findVisitorRow_(visitorsSheet, visitorId);

  if (rowIndex > 1) {
    visitorsSheet.getRange(rowIndex, 3).setValue(d.timestamp || new Date().toISOString());
    visitorsSheet.getRange(rowIndex, 10).setValue(d.latitude !== undefined ? d.latitude : '');
    visitorsSheet.getRange(rowIndex, 11).setValue(d.longitude !== undefined ? d.longitude : '');
    visitorsSheet.getRange(rowIndex, 12).setValue(d.geoPermission || 'granted');
    return { updated: true };
  }
  return { updated: false };
}

function handleClick_(ss, d) {
  const clicksSheet = ss.getSheetByName(SHEET_NAMES.CLICKS);
  clicksSheet.appendRow([
    d.timestamp || new Date().toISOString(),
    d.visitorId || '',
    d.sessionId || '',
    d.elementTag || '',
    d.elementLabel || '',
    d.elementId || '',
    d.targetUrl || '',
    d.pageUrl || '',
  ]);
}

function findVisitorRow_(sheet, visitorId) {
  if (!visitorId) return -1;
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return -1;
  const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0]).trim() === visitorId) {
      return i + 2;
    }
  }
  return -1;
}

function sheetToObjects_(sheet) {
  if (!sheet) return [];
  const data = sheet.getDataRange().getValues();
  if (data.length < 2) return [];
  const headers = data[0];
  return data.slice(1).map((row) => {
    const obj = {};
    headers.forEach((h, idx) => {
      obj[h] = row[idx];
    });
    return obj;
  });
}

function jsonResponse_(payload) {
  return ContentService.createTextOutput(JSON.stringify(payload)).setMimeType(
    ContentService.MimeType.JSON
  );
}
