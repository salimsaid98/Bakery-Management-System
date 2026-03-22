// ══════════════════════════════════════════════════════
// BAKERY MANAGER — Google Apps Script Backend
// ══════════════════════════════════════════════════════
// HATUA ZA KUWEKA:
// 1. Fungua Google Sheets mpya
// 2. Extensions → Apps Script
// 3. Futa code yote iliyopo, weka code hii yote
// 4. Bonyeza Deploy → New Deployment
// 5. Type: Web App
// 6. Execute as: Me
// 7. Who has access: Anyone
// 8. Deploy → Copy Web App URL
// 9. Weka URL hiyo kwenye app yako (SCRIPT_URL)
// ══════════════════════════════════════════════════════

const SHEET_ID = SpreadsheetApp.getActiveSpreadsheet().getId();

// Majina ya sheets zote
const SHEETS = {
  users:      'Users',
  products:   'Products',
  batches:    'Batches',
  mauzo:      'Mauzo',
  wateja:     'Wateja',
  payments:   'Payments',
  handovers:  'Handovers',
  gharama:    'Gharama',
  ob:         'OpeningBalance',
};

// ── ENTRY POINT ──────────────────────────────────────
function doGet(e) {
  return handleRequest(e);
}
function doPost(e) {
  return handleRequest(e);
}

function handleRequest(e) {
  try {
    // Support both GET params and POST body
    const params = e.parameter || {};
    let body = {};
    if (e.postData && e.postData.contents) {
      try { body = JSON.parse(e.postData.contents); } catch(_) {}
    }
    // GET params override body for action/table/id
    const action = params.action || body.action;
    const table  = params.table  || body.table;
    const data   = body.data;
    const id     = params.id     || body.id;

    let result;
    switch(action) {
      case 'getAll':    result = getAll(table); break;
      case 'upsert':    result = upsert(table, data); break;
      case 'delete':    result = deleteRow(table, id); break;
      case 'bulkSet':   result = bulkSet(table, data); break;
      case 'getObj':    result = getObj(table); break;
      case 'setObj':    result = setObj(table, data); break;
      case 'init':      result = initSheets(); break;
      default:          result = {error: 'Unknown action: ' + action};
    }

    const output = ContentService
      .createTextOutput(JSON.stringify({ok: true, data: result}))
      .setMimeType(ContentService.MimeType.JSON);
    return output;

  } catch(err) {
    return ContentService
      .createTextOutput(JSON.stringify({ok: false, error: err.toString()}))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

// ── CORS wrapper (OPTIONS) ────────────────────────────
function doOptions(e) {
  return ContentService.createTextOutput('')
    .setMimeType(ContentService.MimeType.TEXT);
}

// ── GET ALL rows from a sheet ─────────────────────────
function getAll(sheetName) {
  const sheet = getOrCreate(sheetName);
  const rows  = sheet.getDataRange().getValues();
  if (rows.length <= 1) return [];
  const headers = rows[0];
  return rows.slice(1).map(row => {
    const obj = {};
    headers.forEach((h, i) => {
      obj[h] = cleanValue(h, row[i]);
    });
    return obj;
  }).filter(r => r.id !== '' && r.id !== null && r.id !== undefined);
}

// Convert any Sheets value to a clean JS primitive
function cleanValue(key, v) {
  // Empty
  if (v === '' || v === null || v === undefined) {
    // return sensible defaults per field type
    if (key === 'active' || key === 'mkopo' || key === 'confirmed' || key === 'rejected') return false;
    if (key === 'deni_kwa_seller' || key === 'items') return {};
    if (key === 'historia') return [];
    return '';
  }

  // Date object from Sheets
  if (v instanceof Date) {
    // Check if it's a pure date (time = midnight) or pure time (date = 1899-12-30)
    const y = v.getFullYear();
    const isTimeOnly = (y === 1899 || y === 1900);
    if (isTimeOnly) {
      // Format as HH:MM
      const h = String(v.getHours()).padStart(2,'0');
      const m = String(v.getMinutes()).padStart(2,'0');
      return h + ':' + m;
    } else {
      // Format as YYYY-MM-DD
      const mm = String(v.getMonth()+1).padStart(2,'0');
      const dd = String(v.getDate()).padStart(2,'0');
      return v.getFullYear() + '-' + mm + '-' + dd;
    }
  }

  // Boolean from Sheets (TRUE/FALSE)
  if (v === true || v === false) return v;
  if (v === 'TRUE') return true;
  if (v === 'FALSE') return false;

  // JSON strings (objects/arrays stored as text)
  if (typeof v === 'string' && (v.startsWith('{') || v.startsWith('['))) {
    try { return JSON.parse(v); } catch(_) { return v; }
  }

  // Numbers
  if (typeof v === 'number') {
    // Could be a Sheets date serial — only for date/time fields
    if ((key === 'date' || key === 'confirmed_date') && v > 40000 && v < 60000) {
      const d = new Date((v - 25569) * 86400 * 1000);
      const mm = String(d.getUTCMonth()+1).padStart(2,'0');
      const dd = String(d.getUTCDate()).padStart(2,'0');
      return d.getUTCFullYear() + '-' + mm + '-' + dd;
    }
    if (key === 'time' || key === 'confirmed_at') {
      const totalMin = Math.round(v * 24 * 60);
      const h = Math.floor(totalMin / 60) % 24;
      const m = totalMin % 60;
      return String(h).padStart(2,'0') + ':' + String(m).padStart(2,'0');
    }
    return v;
  }

  return v;
}

// ── UPSERT — insert or update by id ──────────────────
function upsert(sheetName, data) {
  const sheet   = getOrCreate(sheetName);
  ensureColumns(sheet, sheet.getRange(1,1,1,Math.max(sheet.getLastColumn(),1)).getValues()[0], Object.keys(data));
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];

  // Force plain text on date/time columns to prevent Sheets auto-conversion
  const textCols = ['date','time','confirmed_date','confirmed_at'];
  headers.forEach((h, i) => {
    if (textCols.includes(h)) {
      sheet.getRange(1, i+1, sheet.getMaxRows(), 1).setNumberFormat('@STRING@');
    }
  });

  const rowData = headers.map(h => {
    let v = data[h] !== undefined ? data[h] : '';
    if (typeof v === 'object' && v !== null) v = JSON.stringify(v);
    // Prefix date/time with apostrophe trick — forces Sheets to treat as text
    if (textCols.includes(h) && v !== '') v = String(v);
    return v;
  });

  const allRows = sheet.getDataRange().getValues();
  const idCol   = headers.indexOf('id');
  let found     = -1;
  for (let i = 1; i < allRows.length; i++) {
    if (String(allRows[i][idCol]) === String(data.id)) { found = i + 1; break; }
  }

  if (found > 0) {
    const range = sheet.getRange(found, 1, 1, rowData.length);
    range.setNumberFormat('@STRING@');
    range.setValues([rowData]);
  } else {
    const lastRow = sheet.getLastRow() + 1;
    const range = sheet.getRange(lastRow, 1, 1, rowData.length);
    range.setNumberFormat('@STRING@');
    range.setValues([rowData]);
  }
  return {id: data.id};
}

// ── DELETE row by id ──────────────────────────────────
function deleteRow(sheetName, id) {
  const sheet   = getOrCreate(sheetName);
  const rows    = sheet.getDataRange().getValues();
  const headers = rows[0];
  const idCol   = headers.indexOf('id');
  for (let i = rows.length - 1; i >= 1; i--) {
    if (String(rows[i][idCol]) === String(id)) {
      sheet.deleteRow(i + 1);
      return {deleted: id};
    }
  }
  return {error: 'Not found'};
}

// ── BULK SET — replace all rows (for simple lists) ────
function bulkSet(sheetName, dataArr) {
  const sheet = getOrCreate(sheetName);
  if (!dataArr || !dataArr.length) return {count: 0};

  // collect all keys
  const allKeys = [...new Set(dataArr.flatMap(d => Object.keys(d)))];
  ensureColumns(sheet, sheet.getRange(1,1,1,Math.max(sheet.getLastColumn(),1)).getValues()[0], allKeys);
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];

  // clear old data (keep header)
  if (sheet.getLastRow() > 1) {
    sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).clearContent();
  }

  const rowsData = dataArr.map(d =>
    headers.map(h => {
      let v = d[h] !== undefined ? d[h] : '';
      if (typeof v === 'object' && v !== null) v = JSON.stringify(v);
      return v;
    })
  );
  if (rowsData.length) {
    const range = sheet.getRange(2, 1, rowsData.length, headers.length);
    range.setNumberFormat('@');  // force plain text — prevents date auto-conversion
    range.setValues(rowsData);
  }
  return {count: dataArr.length};
}

// ── GET/SET simple key-value object (1 row, 2 cols) ───
function getObj(sheetName) {
  const sheet = getOrCreate(sheetName);
  const rows  = sheet.getDataRange().getValues();
  const obj   = {};
  rows.forEach(row => { if (row[0]) obj[row[0]] = row[1]; });
  return obj;
}

function setObj(sheetName, data) {
  const sheet = getOrCreate(sheetName);
  sheet.clearContents();
  const rows = Object.entries(data).map(([k, v]) => [k, typeof v === 'object' ? JSON.stringify(v) : v]);
  if (rows.length) sheet.getRange(1, 1, rows.length, 2).setValues(rows);
  return {ok: true};
}

// ── HELPERS ───────────────────────────────────────────
function getOrCreate(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheetByName(name) || ss.insertSheet(name);
}

function ensureColumns(sheet, currentHeaders, neededKeys) {
  neededKeys.forEach(key => {
    if (!currentHeaders.includes(key)) {
      const col = sheet.getLastColumn() + 1;
      sheet.getRange(1, col).setValue(key);
      currentHeaders.push(key);
    }
  });
}

// ── INIT — create all sheets with headers ─────────────
function initSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const schemas = {
    Users:          ['id','name','username','password','role','active'],
    Products:       ['id','name','bei','bei_jumla','rangi'],
    Batches:        ['id','date','time','pid','name','pkt','waste','note','counter_id','counter_name'],
    Mauzo:          ['id','saleId','date','time','pid','name','pkt','bei','jumla','seller_id','seller_name','mtejaId','mteja','mkopo','mkopo_kiasi','lililoLipwa'],
    Wateja:         ['id','jina','simu','deni_kwa_seller','historia'],
    Payments:       ['id','date','wid','jina','kiasi','seller_id','seller_name','received_by','received_by_name'],
    Handovers:      ['id','date','time','left_by','left_by_name','items','note','confirmed','rejected','confirmed_by','confirmed_by_name','confirmed_at'],
    Gharama:        ['id','date','aina','kiasi','maelezo'],
    OpeningBalance: ['key','value'],
  };

  // Default users
  const defaultUsers = [
    {id:'admin1',name:'Admin',username:'admin',password:'admin123',role:'admin',active:true},
    {id:'sel1',name:'Amina',username:'amina',password:'seller1',role:'seller',active:true},
    {id:'ctr1',name:'John',username:'john',password:'counter1',role:'counter',active:true},
  ];

  // Default products
  const defaultProducts = [
    {id:'maandazi',name:'Maandazi',bei:800,bei_jumla:700,rangi:'#92400E'},
    {id:'slesi',name:'Slesi',bei:600,bei_jumla:550,rangi:'#1A4F7A'},
    {id:'choco',name:'Chocolate',bei:650,bei_jumla:600,rangi:'#4C1D95'},
    {id:'mini',name:'Mini',bei:600,bei_jumla:550,rangi:'#2D6A4F'},
    {id:'tosi',name:'Tosi',bei:600,bei_jumla:550,rangi:'#2D6A4F'},
    {id:'nana',name:'Nana',bei:600,bei_jumla:550,rangi:'#2D6A4F'},
  ];

  Object.entries(schemas).forEach(([name, headers]) => {
    let sheet = ss.getSheetByName(name);
    if (!sheet) {
      sheet = ss.insertSheet(name);
    }
    // Always ensure header row
    if (sheet.getLastRow() === 0) {
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    }
    // Style header
    sheet.getRange(1, 1, 1, sheet.getLastColumn())
      .setBackground('#1C1410').setFontColor('#ffffff').setFontWeight('bold');
    sheet.setFrozenRows(1);
    // Force plain text on date/time columns — CRITICAL to prevent auto-conversion
    const textCols = ['date','time','confirmed_date','confirmed_at'];
    headers.forEach((h, i) => {
      if (textCols.includes(h)) {
        sheet.getRange(1, i+1, sheet.getMaxRows(), 1).setNumberFormat('@STRING@');
      }
    });
  });

  // Seed default data if Users sheet is empty
  const usersSheet = ss.getSheetByName('Users');
  if (usersSheet.getLastRow() <= 1) {
    defaultUsers.forEach(u => upsert('Users', u));
  }
  const prodsSheet = ss.getSheetByName('Products');
  if (prodsSheet.getLastRow() <= 1) {
    defaultProducts.forEach(p => upsert('Products', p));
  }

  return {ok: true, sheets: Object.keys(schemas)};
}
// ── FIX FORMATS — run this once to fix existing date columns ──
function fixFormats() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const textCols = ['date','time','confirmed_date','confirmed_at'];
  Object.values(SHEETS).forEach(name => {
    const sheet = ss.getSheetByName(name);
    if (!sheet || sheet.getLastRow() < 2) return;
    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    headers.forEach((h, i) => {
      if (!textCols.includes(h)) return;
      const col = i + 1;
      const lastRow = sheet.getLastRow();
      const range = sheet.getRange(2, col, lastRow - 1, 1);
      range.setNumberFormat('@STRING@');
      const vals = range.getValues();
      const fixed = vals.map(([v]) => {
        if (!v) return [''];
        if (v instanceof Date) {
          const y = v.getFullYear();
          if (y <= 1900) {
            return [String(v.getHours()).padStart(2,'0')+':'+String(v.getMinutes()).padStart(2,'0')];
          }
          return [v.getFullYear()+'-'+String(v.getMonth()+1).padStart(2,'0')+'-'+String(v.getDate()).padStart(2,'0')];
        }
        return [String(v)];
      });
      range.setValues(fixed);
    });
    Logger.log('Fixed: ' + name);
  });
  return {ok: true, message: 'All date/time columns fixed'};
}
