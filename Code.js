const BASE_URL = 'https://eds-api.ebscohost.com';
const AUTH_URL = BASE_URL + '/authservice/rest/uidauth';
const SESSION_URL = BASE_URL + '/edsapi/rest/createsession';
const RETRIEVE_URL = BASE_URL + '/edsapi/publication/retrieve';

const PUBLICATION_ID_PREFIX = 'edp';

const COLUMN_KBID = 1;

let authToken;
let sessionToken;
let sheet;
let vendorIds;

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
  console.log(response.getResponseCode() + ": " + response.getContentText());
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
  console.log(response.getResponseCode() + ": " + response.getContentText());
  const responseData = JSON.parse(response.getContentText());
  const sessionToken = responseData['SessionToken'];
  return sessionToken;
}

function processSheet() {
  sheet = SpreadsheetApp.getActiveSheet();
  vendorIds = initVendorIds();
  const startRow = 2;
  // const endRow = sheet.getLastRow();
  const endRow = 5;
  for (let row = startRow; row <= endRow; row++) {
    processRow(row);
  }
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

function processRow(row) {
  const kbid = sheet.getRange(row, COLUMN_KBID).getValue();
  const record = getEpfRecord(kbid);
  const holdingsList = record['FullTextHoldings'];
  holdingsList.forEach((holdingsRecord) => {
    const facts = holdingsRecord['Facts'];
    const vendorFact = facts.filter((fact) => fact['Key'] == 'vendorid');
    const vendorId = vendorFact[0]['Value'];
    if (vendorIds.includes(vendorId)) {
      const coverage = parseCoverage(holdingsRecord);
      const embargo = parseEmbargo(holdingsRecord);
      const coverageColumn = findCoverageColumn(vendorId);
      sheet.getRange(row, coverageColumn, 1, 2).setValues([[coverage, embargo]]);
    }
  });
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
  console.log(response.getResponseCode() + ": " + response.getContentText());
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
    return 'n/a';
  }
  const embargoUnit = holdingsRecord['EmbargoUnit'];
  return embargo + ' ' + embargoUnit;
}

function findCoverageColumn(vendorId) {
  const headerRange = sheet.getRange(1, 1, 1, sheet.getLastColumn());
  const textFinder = headerRange.createTextFinder(vendorId + ' Coverage');
  const cell = textFinder.findNext();
  return cell.getColumn();
}
