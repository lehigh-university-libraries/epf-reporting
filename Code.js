const BASE_URL = 'https://eds-api.ebscohost.com';
const AUTH_URL = BASE_URL + '/authservice/rest/uidauth';
const SESSION_URL = BASE_URL + '/edsapi/rest/createsession';
const RETRIEVE_URL = BASE_URL + '/edsapi/publication/retrieve';

const PUBLICATION_ID_PREFIX = 'edp';

const STR_NO_EMBARGO = 'n/a';
const STR_MULTIPLE = 'Multiple';
const STR_YES = 'Y';

const ROWS_BATCH = 100;

const COLUMN_KBID = 1;

let authToken;
let sessionToken;
let sheet;
let vendorIds;
let dataLoadedColumn;

function onOpen() {
  var ui = SpreadsheetApp.getUi();
  ui.createMenu('EBSCO PubFinder')
    .addItem('Load Coverage', 'loadCoverage')
    .addToUi();
}

function loadCoverage() {
  authenticate();
  processSheet();
}

function authenticate() {
  authToken = auth_getToken();
  sessionToken = auth_createSession(authToken);
}

function auth_getToken() {
  const username = PropertiesService.getScriptProperties().getProperty("epf_username");
  const password = Utilities.newBlob(Utilities.base64Decode(
      PropertiesService.getScriptProperties().getProperty("epf_password")))
      .getDataAsString();
  const payload = JSON.stringify({
      UserId: username,
      Password: password,
    });
  const response = UrlFetchApp.fetch(AUTH_URL, {
    method: 'post',
    contentType: 'application/json',
    payload: payload,
    headers: {
      Accept: 'application/json'
    },
  })
  // console.log(response.getResponseCode() + ": " + response.getContentText());
  const responseData = JSON.parse(response.getContentText());
  const authToken = responseData['AuthToken'];
  return authToken;
}

function auth_createSession(authToken) {
  const url = SESSION_URL + '?profile=wsapi';
  const response = UrlFetchApp.fetch(url, {
    headers: {
      Accept: 'application/json',
      'x-authenticationToken': authToken,
    },
  })
  // console.log(response.getResponseCode() + ": " + response.getContentText());
  const responseData = JSON.parse(response.getContentText());
  const sessionToken = responseData['SessionToken'];
  return sessionToken;
}

function processSheet() {
  sheet = SpreadsheetApp.getActiveSheet();
  vendorIds = initVendorIds();
  dataLoadedColumn = initDataLoadedColumn();
  const startRow = determineStartRow();
  if (!startRow) {
    console.log('No rows left to process');
  }
  const endRow = Math.min(startRow + ROWS_BATCH, sheet.getLastRow());
  for (let row = startRow; row <= endRow; row++) {
    processRow(row);
  }
  console.log('Done with all rows');
}

function initVendorIds() {
  const headerRange = sheet.getRange(1, 1, 1, sheet.getLastColumn());
  const headerValues = headerRange.getValues()[0];
  const integerRegex = /^\d+$/;
  const ids = headerValues
    .filter((value) => value.includes("Coverage"))
    .map((value) => value.substring(0, value.indexOf(' ')))
    .filter((value) => integerRegex.test(value));
  return ids;
}

function initDataLoadedColumn() {
  const headerRange = sheet.getRange(1, 1, 1, sheet.getLastColumn());
  const textFinder = headerRange.createTextFinder('Data Loaded');
  const cell = textFinder.findNext();
  return cell.getColumn();
}

function determineStartRow() {
  const columnRange = sheet.getRange(1, dataLoadedColumn, sheet.getLastRow(), 1);
  const columnValues = columnRange.getValues();
  for (let i=0; i < columnValues.length; i++) {
    if (columnValues[i][0] == '') {
      return i + 1;
    }
  }
  return false;
}

function processRow(row) {
  const kbid = sheet.getRange(row, COLUMN_KBID).getValue();
  const record = getEpfRecord(kbid);
  const holdingsList = record['FullTextHoldings'];
  const [vendorCoverage, vendorEmbargo] = parseHoldingsList(holdingsList);
  writeToSheet(row, vendorCoverage, vendorEmbargo);
}

function parseHoldingsList(holdingsList) {
  const vendorCoverage = {};
  const vendorEmbargo = {};
  holdingsList.forEach((holdingsRecord) => {
    const facts = holdingsRecord['Facts'];
    const vendorFact = facts.filter((fact) => fact['Key'] == 'vendorid');
    const vendorId = vendorFact[0]['Value'];
    if (vendorIds.includes(vendorId)) {
      const coverage = parseCoverage(holdingsRecord);
      const lastCoverage = vendorCoverage[vendorId] ?? false;
      if (!lastCoverage) {
        vendorCoverage[vendorId] = coverage;
      }
      else if (coverage != lastCoverage) {
        vendorCoverage[vendorId] = STR_MULTIPLE;
      }

      const embargo = parseEmbargo(holdingsRecord);
      const lastEmbargo = vendorEmbargo[vendorId] ?? false;
      if (STR_NO_EMBARGO != lastEmbargo) {
        vendorEmbargo[vendorId] = embargo;
      }
    }
  });
  return [vendorCoverage, vendorEmbargo];
}

function getEpfRecord(kbid) {
  const url = RETRIEVE_URL + '?id=' + PUBLICATION_ID_PREFIX + kbid;
  const response = UrlFetchApp.fetch(url, {
    headers: {
      Accept: 'application/json',
      'x-authenticationToken': authToken,
      'x-sessionToken': sessionToken,
    },
  })
  // console.log(response.getResponseCode() + ": " + response.getContentText());
  const responseData = JSON.parse(response.getContentText());
  const record = responseData['Record'];
  return record;
}

function parseCoverage(holdingsRecord) {
  return holdingsRecord['CoverageStatement'];
}

function parseEmbargo(holdingsRecord) {
  const embargo = holdingsRecord['Embargo'] ?? false;
  if (!embargo) {
    return STR_NO_EMBARGO;
  }
  const embargoUnit = holdingsRecord['EmbargoUnit'];
  return embargo + ' ' + embargoUnit;
}

function writeToSheet(row, vendorCoverage, vendorEmbargo) {
  vendorIds.forEach((vendorId) => {
    const coverageColumn = findCoverageColumn(vendorId);
    if (vendorCoverage[vendorId] ?? false) {
      sheet.getRange(row, coverageColumn, 1, 2).setValues([[vendorCoverage[vendorId], vendorEmbargo[vendorId]]]);
    }
  });
  sheet.getRange(row, dataLoadedColumn).setValue(STR_YES);
}

function findCoverageColumn(vendorId) {
  const headerRange = sheet.getRange(1, 1, 1, sheet.getLastColumn());
  const textFinder = headerRange.createTextFinder(vendorId + ' Coverage');
  const cell = textFinder.findNext();
  return cell.getColumn();
}
