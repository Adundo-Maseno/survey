// ============================================================
//  AgriSurvey — Google Apps Script  (v4)
//  Questionnaire Groups:
//    1. seed_producer    → 'Seed Producers'
//    2. farmer_group     → 'Farmers & Farmer Groups'
//    3. seed_distributor → 'Seed Distributors'
//    4. seed_association → 'Seed Associations & Cooperatives'
//    5. digital_provider → 'Data & Digital Service Providers'
//
//  Endpoints:
//    GET ?action=ping          — health check
//    GET ?action=users         — enumerator list (for offline login cache)
//    GET ?action=responses     — ALL responses from all sheets (cross-device sync)
//    GET ?action=responses&enumeratorCode=AGRA001  — filtered by enumerator
//    POST (body: response JSON) — save a submitted response
// ============================================================

const SHEET_NAMES = {
  seed_producer:    'Seed Producers',
  farmer_group:     'Farmers & Farmer Groups',
  seed_distributor: 'Seed Distributors',
  seed_association: 'Seed Associations & Cooperatives',
  digital_provider: 'Data & Digital Service Providers',
  log:              '_Sync Log',
  users:            'Users'
};

const HEADERS = {
  seed_producer: [
    'Response ID','Timestamp','Enumerator Code','Enumerator Name','Region',
    'Language','Latitude','Longitude','GPS Accuracy (m)','GPS Timestamp','Synced At',
    'Full Name','Phone','Village','District','Organisation Name',
    'Years in Operation','Seed Types','Certified Producer?',
    'Annual Production Volume (kg)','Adequate Storage?','Challenges'
  ],
  farmer_group: [
    'Response ID','Timestamp','Enumerator Code','Enumerator Name','Region',
    'Language','Latitude','Longitude','GPS Accuracy (m)','GPS Timestamp','Synced At',
    'Full Name','Phone','Village','District','Farm Size (acres)',
    'Main Crops','Member of Farmer Group?','Main Seed Source',
    'Irrigation','Challenges','Training Received'
  ],
  seed_distributor: [
    'Response ID','Timestamp','Enumerator Code','Enumerator Name','Region',
    'Language','Latitude','Longitude','GPS Accuracy (m)','GPS Timestamp','Synced At',
    'Full Name','Phone','Village','District','Business Name',
    'Years in Operation','Seed Types Sold','Farmers Served/Month',
    'Supply Challenges','Stocks Certified Seeds?'
  ],
  seed_association: [
    'Response ID','Timestamp','Enumerator Code','Enumerator Name','Region',
    'Language','Latitude','Longitude','GPS Accuracy (m)','GPS Timestamp','Synced At',
    'Full Name','Phone','Organisation Name','District',
    'Number of Members','Years in Operation','Services Offered',
    'Formally Registered?','Challenges'
  ],
  digital_provider: [
    'Response ID','Timestamp','Enumerator Code','Enumerator Name','Region',
    'Language','Latitude','Longitude','GPS Accuracy (m)','GPS Timestamp','Synced At',
    'Full Name','Phone','Organisation Name','District',
    'Type of Digital Service','Years in Operation','Active Users / Farmers Reached',
    'Reliable Connectivity?','Challenges'
  ]
};

const ANSWER_KEYS = {
  seed_producer:    ['respondent_name','phone','village','district','org_name','years','seed_types','cert_status','prod_volume','storage_capacity','challenges'],
  farmer_group:     ['respondent_name','phone','village','district','farm_size','main_crops','group_membership','seed_source','irrigation','challenges','training'],
  seed_distributor: ['respondent_name','phone','village','district','business_name','years','seed_types','farmers_served','supply_challenges','cert_stock'],
  seed_association: ['respondent_name','phone','org_name','district','member_count','years','services_offered','reg_status','challenges'],
  digital_provider: ['respondent_name','phone','org_name','district','service_type','years','users_count','connectivity','challenges']
};


// ============================================================
//  doGet
// ============================================================
function doGet(e) {
  const action = (e.parameter.action || '').trim();

  if (action === 'ping') {
    return jsonResponse({ status: 'ok', message: 'AgriSurvey GAS v4 ✅', ts: new Date().toISOString() });
  }

  if (action === 'users') {
    return jsonResponse({ status: 'ok', users: getUsers(), fetchedAt: new Date().toISOString() });
  }

  if (action === 'responses') {
    const filterCode = (e.parameter.enumeratorCode || '').trim().toUpperCase();
    try {
      const responses = getAllResponses(filterCode);
      return jsonResponse({ status: 'ok', responses, count: responses.length, fetchedAt: new Date().toISOString() });
    } catch(err) {
      return jsonResponse({ status: 'error', message: err.message });
    }
  }

  return ContentService
    .createTextOutput('AgriSurvey GAS v4')
    .setMimeType(ContentService.MimeType.TEXT);
}


// ============================================================
//  doPost — save a submitted response
// ============================================================
function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents);

    if (responseExists(data.id, data.respondentType)) {
      return jsonResponse({ status: 'ok', id: data.id, duplicate: true });
    }

    const type  = data.respondentType;
    const sheet = getOrCreateSheet(type);
    const now   = new Date().toISOString();
    const loc   = data.location || {};

    const meta = [
      data.id,
      data.timestamp,
      data.enumeratorCode,
      data.enumeratorName,
      data.enumeratorRegion || '',
      data.language,
      (loc && loc.lat != null && loc.lat !== '') ? Number(loc.lat) : '',
      (loc && loc.lng != null && loc.lng !== '') ? Number(loc.lng) : '',
      (loc && loc.accuracy != null) ? Number(loc.accuracy) : '',
      (loc && loc.timestamp) ? loc.timestamp : '',
      now
    ];

    const answerKeys = ANSWER_KEYS[type] || [];
    const answerVals = answerKeys.map(k => {
      const v = data.answers?.[k];
      return Array.isArray(v) ? v.join(', ') : (v ?? '');
    });

    sheet.appendRow([...meta, ...answerVals]);
    logSync(data.id, type, 'success', now);

    return jsonResponse({ status: 'ok', id: data.id });

  } catch(err) {
    logSync('?', '?', 'error: ' + err.message, new Date().toISOString());
    return jsonResponse({ status: 'error', message: err.message });
  }
}


// ============================================================
//  getAllResponses — read all 5 sheets, return PWA-shaped objects
// ============================================================
function getAllResponses(filterCode) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const results = [];

  const usersMap = {};
  getUsers().forEach(u => { usersMap[u.code] = u.id; });

  Object.keys(ANSWER_KEYS).forEach(type => {
    const answerKeys = ANSWER_KEYS[type];
    const sheetName  = SHEET_NAMES[type];
    const sheet = ss.getSheetByName(sheetName);
    if (!sheet) return;

    const rows = sheet.getDataRange().getValues();
    if (rows.length < 2) return;

    const headers = rows[0].map(h => String(h).trim());
    const col = name => headers.indexOf(name);

    rows.slice(1).forEach(row => {
      const enumCode = String(row[col('Enumerator Code')] || '').trim().toUpperCase();
      if (filterCode && enumCode !== filterCode) return;

      const id = String(row[col('Response ID')] || '').trim();
      if (!id) return;

      const answers = {};
      answerKeys.forEach((key, i) => {
        const val = row[11 + i] !== undefined ? row[11 + i] : '';
        answers[key] = String(val);
      });

      results.push({
        id,
        enumeratorId:     usersMap[enumCode] || enumCode,
        enumeratorCode:   enumCode,
        enumeratorName:   String(row[col('Enumerator Name')] || '').trim(),
        enumeratorRegion: String(row[col('Region')] || '').trim(),
        respondentType:   type,
        timestamp:        String(row[col('Timestamp')] || '').trim(),
        language:         String(row[col('Language')] || '').trim(),
        location: {
          lat:       row[col('Latitude')]         || '',
          lng:       row[col('Longitude')]        || '',
          accuracy:  row[col('GPS Accuracy (m)')] || '',
          timestamp: row[col('GPS Timestamp')]    || ''
        },
        answers,
        synced: true
      });
    });
  });

  results.sort((a, b) => new Date(b.timestamp) - new Date(a.timestamp));
  return results;
}


// ============================================================
//  responseExists — duplicate guard
// ============================================================
function responseExists(id, type) {
  if (!id || !type) return false;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAMES[type]);
  if (!sheet) return false;
  const ids = sheet.getRange(2, 1, Math.max(sheet.getLastRow() - 1, 1), 1).getValues().flat().map(String);
  return ids.includes(String(id));
}


// ============================================================
//  USERS — read / seed the Users sheet
// ============================================================
function getUsers() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAMES.users);

  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAMES.users);
    const headers = ['id','code','name','pin','isAdmin','region','active'];
    sheet.getRange(1,1,1,headers.length).setValues([headers])
      .setFontWeight('bold').setBackground('#163a24').setFontColor('#ffffff');
    sheet.setFrozenRows(1);
    const seed = [
      [1,'AGRA001','Enumerator 1','1234', false,'Region A',true],
      [2,'AGRA002','Enumerator 2','1234', false,'Region B',true],
      [3,'AGRA003','Enumerator 3','1234', false,'Region C',true],
      [4,'AGRA004','Enumerator 4','1234', false,'Region D',true],
      [5,'ADMIN001','Admin User',  'admin',true, 'HQ',      true]
    ];
    sheet.getRange(2,1,seed.length,headers.length).setValues(seed);
    sheet.autoResizeColumns(1, headers.length);
  }

  const data    = sheet.getDataRange().getValues();
  const headers = data[0].map(h => String(h).trim().toLowerCase());
  const idx     = key => headers.indexOf(key);

  return data.slice(1)
    .filter(row => row[idx('active')] === true || String(row[idx('active')]).toLowerCase() === 'true')
    .map(row => ({
      id:      row[idx('id')],
      code:    String(row[idx('code')]).trim().toUpperCase(),
      name:    String(row[idx('name')]).trim(),
      pin:     String(row[idx('pin')]).trim(),
      isAdmin: row[idx('isadmin')] === true || String(row[idx('isadmin')]).toLowerCase() === 'true',
      region:  String(row[idx('region')]).trim()
    }));
}


// ============================================================
//  HELPERS
// ============================================================
function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function getOrCreateSheet(type) {
  const ss        = SpreadsheetApp.getActiveSpreadsheet();
  const sheetName = SHEET_NAMES[type] || type;
  let sheet       = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
    const headers = HEADERS[type] || [];
    if (headers.length > 0) {
      const r = sheet.getRange(1, 1, 1, headers.length);
      r.setValues([headers]).setFontWeight('bold').setBackground('#163a24').setFontColor('#ffffff');
      sheet.setFrozenRows(1);
      sheet.autoResizeColumns(1, headers.length);
    }
  }
  return sheet;
}

function logSync(id, type, status, timestamp) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let log  = ss.getSheetByName(SHEET_NAMES.log);
  if (!log) {
    log = ss.insertSheet(SHEET_NAMES.log);
    log.getRange(1,1,1,4).setValues([['Response ID','Type','Status','Synced At']]).setFontWeight('bold');
  }
  log.appendRow([id, type, status, timestamp]);
}


// ============================================================
//  UTILITIES — run manually from the Apps Script editor
// ============================================================

/**
 * initSheets()
 * Run this ONCE after pasting this script and deploying.
 * Creates all 5 data sheets, the Users sheet, and the Sync Log.
 */
function initSheets() {
  ['seed_producer','farmer_group','seed_distributor','seed_association','digital_provider']
    .forEach(type => getOrCreateSheet(type));
  getUsers();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss.getSheetByName(SHEET_NAMES.log)) {
    const log = ss.insertSheet(SHEET_NAMES.log);
    log.getRange(1,1,1,4).setValues([['Response ID','Type','Status','Synced At']]).setFontWeight('bold');
  }
  SpreadsheetApp.getUi().alert('✅ All 5 survey sheets initialized!');
}

/**
 * testPullResponses()
 * Reads all responses across all 5 sheets and logs the count.
 */
function testPullResponses() {
  const responses = getAllResponses('');
  Logger.log('Total responses: ' + responses.length);
  if (responses.length > 0) Logger.log(JSON.stringify(responses[0], null, 2));
  SpreadsheetApp.getUi().alert('✅ ' + responses.length + ' responses read. Check Logs.');
}

/**
 * testInsert()
 * Inserts a dummy Seed Producer row to verify doPost logic works.
 */
function testInsert() {
  const dummy = {
    id: 'test_' + Date.now(),
    timestamp: new Date().toISOString(),
    enumeratorCode: 'AGRA001',
    enumeratorName: 'Test User',
    enumeratorRegion: 'Region A',
    language: 'en',
    respondentType: 'seed_producer',
    location: { lat: 0, lng: 0, accuracy: 10, timestamp: new Date().toISOString() },
    answers: {
      respondent_name: 'Test Producer', phone: '+000 000 0000',
      village: 'Test Village', district: 'Test District',
      org_name: 'Test Seed Co.', years: '5',
      seed_types: ['cereals','legumes'], cert_status: 'yes',
      prod_volume: '2000', storage_capacity: 'yes',
      challenges: 'Access to markets'
    }
  };

  const sheet = getOrCreateSheet('seed_producer');
  const loc   = dummy.location;
  const meta  = [
    dummy.id, dummy.timestamp, dummy.enumeratorCode, dummy.enumeratorName,
    dummy.enumeratorRegion, dummy.language,
    loc.lat, loc.lng, loc.accuracy, loc.timestamp, new Date().toISOString()
  ];
  const vals = ANSWER_KEYS.seed_producer.map(k => {
    const v = dummy.answers[k];
    return Array.isArray(v) ? v.join(', ') : (v ?? '');
  });
  sheet.appendRow([...meta, ...vals]);
  SpreadsheetApp.getUi().alert('✅ Test row inserted in "Seed Producers" sheet!');
}
