const SHEET_TABS = {
  RECORDS: 'Service Records',
  ISSUES: 'Issue Master',
  SPARES: 'Spare Master',
  LOCATIONS: 'Location Master',
  DASHBOARD: 'Dashboard Data',
};

const API_SECRET = 'EV91_SERVICE_PORTAL_2026';

function ensureSheetsInitialized() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const configs = [
    {
      name: SHEET_TABS.RECORDS,
      headers: [
        'S.No',
        'Date of Service',
        'City',
        'Vehicle Number',
        'Service Type',
        'Issue Details',
        'Spares Used',
        'ODO Meter',
        'Location',
      ],
    },
    { name: SHEET_TABS.ISSUES, headers: ['Issue Name', 'Status'] },
    { name: SHEET_TABS.SPARES, headers: ['Spare Name', 'Status'] },
    { name: SHEET_TABS.LOCATIONS, headers: ['City', 'Location Name', 'Status'] },
    { name: SHEET_TABS.DASHBOARD, headers: ['Metric', 'Value', 'Updated At'] },
  ];

  configs.forEach((cfg) => {
    let sheet = ss.getSheetByName(cfg.name);
    if (!sheet) {
      sheet = ss.insertSheet(cfg.name);
    }
    if (sheet.getLastRow() === 0) {
      sheet.appendRow(cfg.headers);
      sheet.getRange(1, 1, 1, cfg.headers.length).setFontWeight('bold').setBackground('#FFF7ED');
      sheet.setFrozenRows(1);
    }
  });

  return ss;
}

function jsonResponse(payload) {
  return ContentService.createTextOutput(JSON.stringify(payload)).setMimeType(
    ContentService.MimeType.JSON
  );
}

function doGet() {
  try {
    const ss = ensureSheetsInitialized();
    const recordsSheet = ss.getSheetByName(SHEET_TABS.RECORDS);
    const issuesSheet = ss.getSheetByName(SHEET_TABS.ISSUES);
    const sparesSheet = ss.getSheetByName(SHEET_TABS.SPARES);
    const locationsSheet = ss.getSheetByName(SHEET_TABS.LOCATIONS);

    const recordRows = recordsSheet.getDataRange().getValues();
    const records = recordRows
      .slice(1)
      .filter((r) => r[0] !== '' && r[3] !== '')
      .map((r) => ({
        sNo: Number(r[0]),
        dateOfService:
          r[1] instanceof Date
            ? Utilities.formatDate(r[1], Session.getScriptTimeZone(), 'yyyy-MM-dd')
            : String(r[1]).slice(0, 10),
        city: String(r[2] || 'Bangalore').trim(),
        vehicleNumber: String(r[3] || '').trim().toUpperCase(),
        serviceType:
          String(r[4] || 'Hub').trim() === 'On road' ? 'Onroad' : String(r[4] || 'Hub').trim(),
        issueDetails: String(r[5] || '').trim(),
        sparesUsed: String(r[6] || '').trim(),
        odoMeter: String(r[7] ?? '').trim(),
        location: String(r[8] || '').trim(),
      }));

    const issues = issuesSheet
      .getDataRange()
      .getValues()
      .slice(1)
      .filter((r) => r[0] && String(r[1] || 'Active') !== 'Inactive')
      .map((r) => String(r[0]).trim());

    const spares = sparesSheet
      .getDataRange()
      .getValues()
      .slice(1)
      .filter((r) => r[0] && String(r[1] || 'Active') !== 'Inactive')
      .map((r) => String(r[0]).trim());

    const locations = locationsSheet
      .getDataRange()
      .getValues()
      .slice(1)
      .filter((r) => r[0] && r[1] && String(r[2] || 'Active') !== 'Inactive')
      .map((r) => ({
        city: String(r[0]).trim(),
        location: String(r[1]).trim(),
      }));

    return jsonResponse({
      ok: true,
      records,
      issues,
      spares,
      locations,
    });
  } catch (err) {
    return jsonResponse({ ok: false, error: err.message });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);

  try {
    const body = JSON.parse(e.postData.contents || '{}');
    if (body.token && body.token !== API_SECRET) {
      return jsonResponse({ ok: false, error: 'Unauthorized request token.' });
    }

    const ss = ensureSheetsInitialized();
    const action = body.action;

    if (action === 'ADD_RECORD') {
      const sheet = ss.getSheetByName(SHEET_TABS.RECORDS);
      const data = sheet.getDataRange().getValues();
      const rec = body.record;

      const isDuplicate = data.slice(1).some((r) => {
        const dt =
          r[1] instanceof Date
            ? Utilities.formatDate(r[1], Session.getScriptTimeZone(), 'yyyy-MM-dd')
            : String(r[1]).slice(0, 10);
        return (
          dt === rec.dateOfService &&
          String(r[3]).trim().toUpperCase() === rec.vehicleNumber.toUpperCase() &&
          String(r[5]).trim() === rec.issueDetails &&
          String(r[6]).trim() === rec.sparesUsed &&
          String(r[7]).trim() === String(rec.odoMeter).trim()
        );
      });

      if (isDuplicate) {
        return jsonResponse({
          ok: false,
          error: 'Duplicate service record detected for this vehicle on the same date.',
        });
      }

      const maxSNo = data.slice(1).reduce((max, r) => Math.max(max, Number(r[0]) || 0), 0);
      const nextSNo = maxSNo + 1;

      sheet.appendRow([
        nextSNo,
        rec.dateOfService,
        rec.city,
        rec.vehicleNumber.toUpperCase(),
        rec.serviceType,
        rec.issueDetails,
        rec.sparesUsed,
        rec.odoMeter,
        rec.location,
      ]);

      refreshDashboardTab(ss);
      return jsonResponse({ ok: true, sNo: nextSNo });
    }

    if (action === 'UPDATE_RECORD') {
      const sheet = ss.getSheetByName(SHEET_TABS.RECORDS);
      const data = sheet.getDataRange().getValues();
      const rec = body.record;

      for (let i = 1; i < data.length; i++) {
        if (Number(data[i][0]) === Number(rec.sNo)) {
          sheet.getRange(i + 1, 1, 1, 9).setValues([
            [
              Number(rec.sNo),
              rec.dateOfService,
              rec.city,
              rec.vehicleNumber.toUpperCase(),
              rec.serviceType,
              rec.issueDetails,
              rec.sparesUsed,
              rec.odoMeter,
              rec.location,
            ],
          ]);
          refreshDashboardTab(ss);
          return jsonResponse({ ok: true });
        }
      }
      return jsonResponse({ ok: false, error: 'Record S.No not found.' });
    }

    if (action === 'DELETE_RECORD') {
      const sheet = ss.getSheetByName(SHEET_TABS.RECORDS);
      const data = sheet.getDataRange().getValues();
      const targetSNo = Number(body.sNo);

      for (let i = 1; i < data.length; i++) {
        if (Number(data[i][0]) === targetSNo) {
          sheet.deleteRow(i + 1);
          refreshDashboardTab(ss);
          return jsonResponse({ ok: true });
        }
      }
      return jsonResponse({ ok: false, error: 'Record S.No not found.' });
    }

    if (action === 'ADD_MASTER') {
      const { type, value, city } = body;
      if (type === 'issue') {
        const sheet = ss.getSheetByName(SHEET_TABS.ISSUES);
        const existing = sheet
          .getDataRange()
          .getValues()
          .slice(1)
          .map((r) => String(r[0]).toLowerCase());
        if (!existing.includes(value.trim().toLowerCase())) {
          sheet.appendRow([value.trim(), 'Active']);
        }
      } else if (type === 'spare') {
        const sheet = ss.getSheetByName(SHEET_TABS.SPARES);
        const existing = sheet
          .getDataRange()
          .getValues()
          .slice(1)
          .map((r) => String(r[0]).toLowerCase());
        if (!existing.includes(value.trim().toLowerCase())) {
          sheet.appendRow([value.trim(), 'Active']);
        }
      } else if (type === 'location') {
        const sheet = ss.getSheetByName(SHEET_TABS.LOCATIONS);
        const existing = sheet
          .getDataRange()
          .getValues()
          .slice(1)
          .map((r) => `${String(r[0]).toLowerCase()}::${String(r[1]).toLowerCase()}`);
        const key = `${(city || 'Bangalore').trim().toLowerCase()}::${value.trim().toLowerCase()}`;
        if (!existing.includes(key)) {
          sheet.appendRow([(city || 'Bangalore').trim(), value.trim(), 'Active']);
        }
      }
      return jsonResponse({ ok: true });
    }

    if (action === 'SEED_ALL') {
      const recordsSheet = ss.getSheetByName(SHEET_TABS.RECORDS);
      const issuesSheet = ss.getSheetByName(SHEET_TABS.ISSUES);
      const sparesSheet = ss.getSheetByName(SHEET_TABS.SPARES);
      const locationsSheet = ss.getSheetByName(SHEET_TABS.LOCATIONS);

      if (recordsSheet.getLastRow() <= 1 && Array.isArray(body.records)) {
        const rows = body.records.map((r) => [
          r.sNo,
          r.dateOfService,
          r.city,
          r.vehicleNumber,
          r.serviceType,
          r.issueDetails,
          r.sparesUsed,
          r.odoMeter,
          r.location,
        ]);
        recordsSheet.getRange(2, 1, rows.length, 9).setValues(rows);
      }

      if (issuesSheet.getLastRow() <= 1 && Array.isArray(body.issues)) {
        issuesSheet
          .getRange(2, 1, body.issues.length, 2)
          .setValues(body.issues.map((i) => [i, 'Active']));
      }

      if (sparesSheet.getLastRow() <= 1 && Array.isArray(body.spares)) {
        sparesSheet
          .getRange(2, 1, body.spares.length, 2)
          .setValues(body.spares.map((s) => [s, 'Active']));
      }

      if (locationsSheet.getLastRow() <= 1 && Array.isArray(body.locations)) {
        locationsSheet
          .getRange(2, 1, body.locations.length, 3)
          .setValues(body.locations.map((l) => [l.city, l.location, 'Active']));
      }

      refreshDashboardTab(ss);
      return jsonResponse({ ok: true });
    }

    return jsonResponse({ ok: false, error: 'Unsupported action.' });
  } catch (err) {
    return jsonResponse({ ok: false, error: err.message });
  } finally {
    lock.releaseLock();
  }
}

function refreshDashboardTab(ss) {
  const recordsSheet = ss.getSheetByName(SHEET_TABS.RECORDS);
  const dashSheet = ss.getSheetByName(SHEET_TABS.DASHBOARD);
  const rows = recordsSheet
    .getDataRange()
    .getValues()
    .slice(1)
    .filter((r) => r[0] !== '');

  const total = rows.length;
  const blr = rows.filter((r) => String(r[2]).trim() === 'Bangalore').length;
  const chn = rows.filter((r) => String(r[2]).trim() === 'Chennai').length;
  const hyd = rows.filter((r) => String(r[2]).trim() === 'Hyderabad').length;
  const hub = rows.filter((r) => String(r[4]).trim() === 'Hub').length;
  const onroad = rows.filter((r) => String(r[4]).trim().replace(/\s+/g, '') === 'Onroad').length;

  const now = new Date().toISOString();
  dashSheet.clearContents();
  dashSheet.getRange(1, 1, 7, 3).setValues([
    ['Metric', 'Value', 'Updated At'],
    ['Total Service Records', total, now],
    ['Bangalore Service Count', blr, now],
    ['Chennai Service Count', chn, now],
    ['Hyderabad Service Count', hyd, now],
    ['Hub Service Count', hub, now],
    ['Onroad Service Count', onroad, now],
  ]);
  dashSheet.getRange(1, 1, 1, 3).setFontWeight('bold').setBackground('#FFF7ED');
}