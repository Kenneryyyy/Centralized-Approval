/**
 * ============================================================================
 *  APPROVAL PORTAL — Server-side logic (Code.gs)
 *  Google Apps Script + AppSheet REST API + Google Sign-In fallback
 * ============================================================================
 *
 *  NEW IN THIS REVISION — 2026 UPDATE (see the 7 requirements that produced
 *  this revision)
 *    1. Audit / staging sync — unchanged on the backend (sendStatusToExternal
 *       App / syncApprovalToStaging already carried al_comment/al_attachment
 *       correctly). The actual gap was on the CLIENT: it never called
 *       syncApprovalToStaging() at all. That's fixed in JavaScript.html, not
 *       here — see that file's header comment.
 *    2. Button state / perceived speed — pure frontend change.
 *    3. Real-time sync / blacklist — pure frontend change, PLUS a short
 *       server-side cache on fetchApprovalData() (below) so rapid client
 *       calls (manual Sync clicks, the poll) don't hammer AppSheet.
 *    4. Conditional upload visibility — pure frontend change.
 *    5. Hover nav sidebar — NEW getQuickLinks() below feeds it (app IDs
 *       only, never API keys) + pure frontend markup/CSS/JS.
 *    6. Font sizing — pure frontend (Styles.html) change.
 *    7. Backend performance — this app has no direct SpreadsheetApp/Sheets
 *       access anywhere (everything goes through AppSheet's REST API), so
 *       "batch getValues/setValues" doesn't literally apply here — that note
 *       from the prior revision still stands. What DOES apply and is NEW
 *       this revision:
 *         a. fetchApprovalData() is now backed by a short (8s) CacheService
 *            entry per approver email, so bursts of client calls within
 *            that window (Sync double-clicks, the 30s poll landing right
 *            after a manual sync, etc.) are served from cache instead of
 *            re-hitting AppSheet. Callers can pass forceRefresh=true to
 *            always bypass it (the client does this on initial load and on
 *            manual "Sync now" clicks).
 *         b. updateApprovalStatus() now busts that same cache entry for the
 *            acting approver right after its write succeeds, so a forced
 *            refresh immediately after a decision is guaranteed fresh. This
 *            is defense-in-depth — the primary "don't show me my own
 *            just-actioned request again" job is done client-side by the
 *            blacklist described in JavaScript.html.
 *       Nothing about what any function returns has changed — only how much
 *       AppSheet traffic it costs to get there.
 *
 *  (Prior revision notes retained below.)
 *
 *  PERFORMANCE (prior revision):
 *      1. updateApprovalStatus() used to call sendStatusToExternalApp()
 *         SYNCHRONOUSLY before returning, meaning the client waited on a
 *         second, cross-app AppSheet call it didn't actually need to block
 *         on. That sync is now split into its own function —
 *         syncApprovalToStaging() — which the client fires asynchronously
 *         right after updateApprovalStatus() confirms success. This
 *         function itself is now unchanged in every other way and returns
 *         as soon as the ONE write that matters (CentralizedApproval) is
 *         confirmed.
 *      2. handleApprovalAction() (a single-call convenience wrapper — not
 *         the primary UI path) used to trigger TWO separate row lookups
 *         for the same record: one inside updateApprovalStatus(), and
 *         another of its own before calling sendStatusToExternalApp()
 *         (which would then do a THIRD, internally). sendStatusToExternal-
 *         App() now accepts an optional pre-resolved row so that redundant
 *         third lookup is skipped whenever the caller already has it.
 *      3. resolveManagerAuth_() called appSheetFind_(managers) on every
 *         single auth check — which, for session-based (non-token)
 *         deployments, means EVERY server call re-fetches the managers
 *         table. It's now cached via CacheService for 5 minutes
 *         (getManagersCached_ / bustManagersCache).
 *      4. fetchApprovalData() used to pull every CentralizedApproval row
 *         and filter by AprEmail in Apps Script. It now asks AppSheet to
 *         pre-filter server-side via a Selector (case-insensitively, via
 *         LOWER(...)), with the original Apps-Script-side filter KEPT as a
 *         correctness safety net — if the Selector ever fails to match for
 *         any reason, results are identical to before, just slower for
 *         that one call. Behavior/correctness is unchanged either way.
 *
 *  al_comment / al_attachment ON STAGING TABLES (prior revision, unchanged):
 *    Exactly ONE function builds the row sent to StagingAllReq /
 *    StagingEntries / StagingXC — sendStatusToExternalApp() — and both
 *    fields live in that one shared rowData object, so all three tables get
 *    them identically. See the ★★★ marked block inside
 *    sendStatusToExternalApp() below.
 *
 *  UID-BASED ROW RESOLUTION: resolveApprovalRow_(requestId, uid) tries the
 *    unique `uid` column first, falls back to RequestID. Needed because
 *    XCLB (and potentially XCSB) can produce multiple rows sharing a
 *    RequestID. KNOWN LIMITATION: auditLogs has no uid column, so
 *    fetchAuditTrail()/logAuditEntry() remain RequestID-keyed.
 *  ATTACHMENTS: updateApprovalStatus() accepts an optional attachmentData
 *    for the pre-decision file picker (Drive upload, best-effort).
 * ============================================================================
 */

// ---------------------------------------------------------------------------
// CONFIGURATION
// ---------------------------------------------------------------------------

/** Reads a secret from Project Settings → Script Properties. */
function cfg_(name) {
  return (PropertiesService.getScriptProperties().getProperty(name) || '').trim();   // pasted keys often carry a stray space/newline
}

const TABLES = {
  APPROVALS: 'CentralizedApproval',
  MANAGERS: 'managers',
  AUDIT_LOGS: 'auditLogs',
  STAGINGALLREQ: 'StagingAllReq',
  STAGINGENTRIES: 'StagingEntries',
  STAGINGXC: 'StagingXC'
};

const SESSION_TTL_SECONDS = 6 * 60 * 60; // 6 hours
const SESSION_CACHE_PREFIX = 'auth_session_';

const ROW_KEY_CANDIDATES = ['Row ID', 'RowID', 'uid', 'Uid', 'UID', 'Key'];

const DECISION_ATTACHMENTS_FOLDER_ID = '1FtxMfvW5k45zpCx-TCu7RKR96EyLsqsN';

// managers-table cache — see resolveManagerAuth_ / getManagersCached_.
const MANAGERS_CACHE_KEY = 'managers_directory_cache_v1';
const MANAGERS_CACHE_TTL_SECONDS = 3600; // 1 hour; freshness comes from warmManagersCache every 5 min

// NEW (7. Performance): short-lived per-approver cache for fetchApprovalData.
const APPROVAL_DATA_CACHE_PREFIX = 'approval_data_v1_';
const APPROVAL_DATA_CACHE_TTL_SECONDS = 8;

// Durable outbox for post-decision work (audit log + staging sync).
const OUTBOX_PREFIX = 'outbox_v1_';
const OUTBOX_CLAIM_SECONDS = 120;   // a job claimed within this window is skipped by other runners
const OUTBOX_MAX_ATTEMPTS = 20;     // after this, the job stays in storage for manual inspection
const OUTBOX_MAX_COMMENT_CHARS = 2500; // Script Properties values max ~9KB

// ---------------------------------------------------------------------------
// STAGING DESTINATION ROUTING
//   HR Request app  (StagingAllReq table)  ← JOB, OSR, AR, PRF
//   HR Connect app  (StagingEntries table) ← LEAVE, TRAF, OBOT
//   XC app          (StagingXC table)      ← XCLB, XCSB
// ---------------------------------------------------------------------------

const STAGING_APP_ID = 'ccba5fbc-1904-44ee-8706-222a618df974';
const STAGING_API_KEY = cfg_('STAGING_API_KEY');

const HRCONNECT_APP_ID = '21a28128-1649-41bd-9828-d1db01ea53ef'; 
const HRCONNECT_API_KEY = cfg_('HRCONNECT_API_KEY');

//XC PROD
const XC_APP_ID = 'd133ff70-94a4-4fc9-8ea9-5fcbe8f81f4f';
const XC_API_KEY = cfg_('XC_API_KEY');


const MASTERLIST_APP_ID = XC_APP_ID;
const MASTERLIST_API_KEY = XC_API_KEY;
const MASTERLIST_TABLE = 'MASTERLIST';
const MASTERLIST_IMAGE_CACHE_PREFIX = 'emp_img_v10_';
const MASTERLIST_IMAGE_CACHE_TTL_SECONDS = 300; // 5 minutes

const STAGING_DESTINATIONS = {
  'JOB':   { appId: STAGING_APP_ID,   apiKey: STAGING_API_KEY,   tableName: TABLES.STAGINGALLREQ },
  'OSR':   { appId: STAGING_APP_ID,   apiKey: STAGING_API_KEY,   tableName: TABLES.STAGINGALLREQ },
  'AR':    { appId: STAGING_APP_ID,   apiKey: STAGING_API_KEY,   tableName: TABLES.STAGINGALLREQ },
  'PRF':   { appId: STAGING_APP_ID,   apiKey: STAGING_API_KEY,   tableName: TABLES.STAGINGALLREQ },
  'LEAVE': { appId: HRCONNECT_APP_ID, apiKey: HRCONNECT_API_KEY, tableName: TABLES.STAGINGENTRIES },
  'TRAF':  { appId: HRCONNECT_APP_ID, apiKey: HRCONNECT_API_KEY, tableName: TABLES.STAGINGENTRIES },
  'OBOT':  { appId: HRCONNECT_APP_ID, apiKey: HRCONNECT_API_KEY, tableName: TABLES.STAGINGENTRIES },
  'XCLB':  { appId: XC_APP_ID,        apiKey: XC_API_KEY,        tableName: TABLES.STAGINGXC },
  'XCSB':  { appId: XC_APP_ID,        apiKey: XC_API_KEY,        tableName: TABLES.STAGINGXC }
};

/**
 * Checks the `managers` table (via the existing 5-minute cache) rather than
 * a separate hardcoded list — managers IS the whitelist.
 */
function isUserAuthorized(email) {
  if (!email) return false;
  return resolveManagerAuth_(email).authorized === true;
}

function resolveStagingDestination_(appSource) {
  const key = (appSource || '').toString().trim().toUpperCase();
  return STAGING_DESTINATIONS[key] || null;
}

function getAppSheetConfig_() {
  const props = PropertiesService.getScriptProperties();
  const appId = props.getProperty('APPSHEET_APP_ID');
  const apiKey = props.getProperty('APPSHEET_API_KEY');

  if (!appId || !apiKey) {
    throw new Error(
      'AppSheet credentials are not configured. Set APPSHEET_APP_ID and ' +
      'APPSHEET_API_KEY in Project Settings → Script Properties.'
    );
  }
  return { appId: appId, apiKey: apiKey };
}

function getOAuthClientId() {
  return PropertiesService.getScriptProperties().getProperty('GOOGLE_OAUTH_CLIENT_ID') || '';
}

function getAppSheetUrl_(tableName) {
  const config = getAppSheetConfig_();
  return 'https://api.appsheet.com/api/v2/apps/' + config.appId +
    '/tables/' + encodeURIComponent(tableName) + '/Action';
}

function buildAttachmentUrl_(relativePath) {
  if (!relativePath) return '';
  if (/^https?:\/\//i.test(relativePath)) return relativePath;

  const config = getAppSheetConfig_();
  return 'https://www.appsheet.com/template/gettablefileurl' +
    '?appName=' + encodeURIComponent(config.appId) +
    '&tableName=' + encodeURIComponent(TABLES.APPROVALS) +
    '&fileName=' + encodeURIComponent(relativePath);
}

// ---------------------------------------------------------------------------
// LOW-LEVEL APPSHEET REQUEST HELPERS
// ---------------------------------------------------------------------------

function appSheetRequest_(tableName, action, rows, properties) {
  const config = getAppSheetConfig_();
  return appSheetRequestToApp_(config.appId, config.apiKey, tableName, action, rows, properties);
}

function appSheetFind_(tableName, selector) {
  const props = selector ? { Selector: selector } : {};
  return appSheetRequest_(tableName, 'Find', [], props);
}

function appSheetAdd_(tableName, rows) {
  return appSheetRequest_(tableName, 'Add', rows);
}

function appSheetEdit_(tableName, rows) {
  return appSheetRequest_(tableName, 'Edit', rows);
}

/** Finds a single CentralizedApproval row by RequestID via a server-side Selector. */
function findApprovalRowByRequestId_(requestId) {
  const safeId = String(requestId).replace(/"/g, '\\"');
  const selector = 'Filter(' + TABLES.APPROVALS + ', [RequestID]="' + safeId + '")';
  const rows = appSheetFind_(TABLES.APPROVALS, selector);
  return (rows && rows.length) ? rows[0] : null;
}

/** Finds a single CentralizedApproval row by its unique `uid` column. */
function findApprovalRowByUid_(uid) {
  const safeUid = String(uid).replace(/"/g, '\\"');
  const selector = 'Filter(' + TABLES.APPROVALS + ', [uid]="' + safeUid + '")';
  const rows = appSheetFind_(TABLES.APPROVALS, selector);
  return (rows && rows.length) ? rows[0] : null;
}

/** Resolves the exact CentralizedApproval row a caller means, preferring uid over RequestID. */
function resolveApprovalRow_(requestId, uid) {
  if (uid) {
    const byUid = findApprovalRowByUid_(uid);
    if (byUid) return byUid;
    Logger.log('resolveApprovalRow_: uid "%s" did not match any row — falling back to RequestID "%s".', uid, requestId);
  }
  return findApprovalRowByRequestId_(requestId);
}

/** Picks whichever key column is actually present on a fetched row. */
function detectRowKeyField_(row) {
  for (let i = 0; i < ROW_KEY_CANDIDATES.length; i++) {
    if (Object.prototype.hasOwnProperty.call(row, ROW_KEY_CANDIDATES[i])) {
      return ROW_KEY_CANDIDATES[i];
    }
  }
  return null;
}

/** Like appSheetRequest_, but targets a specific app/key instead of the Script Properties config. */
function appSheetRequestToApp_(appId, apiKey, tableName, action, rows, properties) {
  const url = 'https://api.appsheet.com/api/v2/apps/' + appId +
    '/tables/' + encodeURIComponent(tableName) + '/Action';

  const payload = {
    Action: action,
    Properties: Object.assign({ Locale: 'en-US', Timezone: 'Asia/Manila' }, properties || {}),
    Rows: rows || []
  };

  const options = {
    method: 'post',
    contentType: 'application/json',
    headers: { 'ApplicationAccessKey': apiKey },
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  };

  const response = UrlFetchApp.fetch(url, options);
  const code = response.getResponseCode();
  const text = response.getContentText();

  if (code < 200 || code >= 300) {
    throw new Error('AppSheet API error (' + code + ') on table "' + tableName + '": ' + text);
  }

  if (!text) return [];
  try {
    const parsed = JSON.parse(text);
    return Array.isArray(parsed) ? parsed : (parsed.Rows || []);
  } catch (err) {
    throw new Error('Failed to parse AppSheet response for "' + tableName + '": ' + err.message);
  }
}

function appSheetFindInApp_(appId, apiKey, tableName, selector) {
  const props = selector ? { Selector: selector } : {};
  return appSheetRequestToApp_(appId, apiKey, tableName, 'Find', [], props);
}

function buildMasterlistFileUrl_(relativePath) {
  if (!relativePath) return '';
  if (/^https?:\/\//i.test(relativePath)) return relativePath;
  return 'https://www.appsheet.com/template/gettablefileurl' +
    '?appName=' + encodeURIComponent(MASTERLIST_APP_ID) +
    '&tableName=' + encodeURIComponent(MASTERLIST_TABLE) +
    '&fileName=' + encodeURIComponent(relativePath);
}

function findEmployeeImagePath_(employeeNo) {
  const safeEmpNo = String(employeeNo).replace(/"/g, '\\"');
  const selector = 'Filter(' + MASTERLIST_TABLE + ', [Emp No]="' + safeEmpNo + '")';
  const rows = appSheetFindInApp_(MASTERLIST_APP_ID, MASTERLIST_API_KEY, MASTERLIST_TABLE, selector);
  return (rows && rows.length) ? (rows[0].emp_img || '') : '';
}

function findEmployeeImagePathByEmail_(email) {
  const safeEmail = String(email).trim().replace(/"/g, '\\"');
  const selector = 'Filter(' + MASTERLIST_TABLE + ', LOWER([Email])=LOWER("' + safeEmail + '"))';
  const rows = appSheetFindInApp_(MASTERLIST_APP_ID, MASTERLIST_API_KEY, MASTERLIST_TABLE, selector);
  return (rows && rows.length) ? (rows[0].emp_img || '') : '';
}

const MASTERLIST_FILEID_CACHE_PREFIX = 'emp_fileid_v1_';
const MASTERLIST_FOLDERID_CACHE_PREFIX = 'emp_folderid_v1_';
const MASTERLIST_ID_CACHE_TTL_SECONDS = 21600; // 6 hours — file/folder ids rarely change

function getCachedFolderIdByName_(folderName) {
  const cache = CacheService.getScriptCache();
  const key = MASTERLIST_FOLDERID_CACHE_PREFIX + Utilities.base64EncodeWebSafe(folderName);
  const cached = cache.get(key);
  if (cached) return cached;

  const folders = DriveApp.getFoldersByName(folderName);
  if (!folders.hasNext()) return null;
  const id = folders.next().getId();
  try { cache.put(key, id, MASTERLIST_ID_CACHE_TTL_SECONDS); } catch (err) { /* non-fatal */ }
  return id;
}

function findEmployeeImageBlobFromDrive_(relativePath) {
  if (!relativePath) return null;

  const parts = String(relativePath).split('/').filter(function (p) { return p; });
  if (!parts.length) return null;
  const fileName = parts[parts.length - 1];

  const cache = CacheService.getScriptCache();
  const fileIdKey = MASTERLIST_FILEID_CACHE_PREFIX + Utilities.base64EncodeWebSafe(fileName);
  const cachedFileId = cache.get(fileIdKey);
  if (cachedFileId) {
    try {
      return DriveApp.getFileById(cachedFileId).getBlob();
    } catch (err) {
      cache.remove(fileIdKey);
    }
  }

  function hit_(file) {
    try { cache.put(fileIdKey, file.getId(), MASTERLIST_ID_CACHE_TTL_SECONDS); } catch (e) {}
    return file.getBlob();
  }

  // 1) FIRST: any folder named MASTERLIST_Images
  const mlFolders = DriveApp.getFoldersByName('MASTERLIST_Images');
  while (mlFolders.hasNext()) {
    const files = mlFolders.next().getFilesByName(fileName);
    if (files.hasNext()) return hit_(files.next());
  }

  // 2) SECOND: any folder named LTO-PROD (works even if only LTO-PROD is shared)
  const ltoFolders = DriveApp.getFoldersByName('LTO-PROD');
  while (ltoFolders.hasNext()) {
    const files = ltoFolders.next().getFilesByName(fileName);
    if (files.hasNext()) return hit_(files.next());
  }

  Logger.log('Image "' + fileName + '" not found in MASTERLIST_Images or appsheet/LTO-PROD (stored path: ' + relativePath + ').');
  return null;
}

function employeeImageCacheKey_(keyType, keyValue) {
  return MASTERLIST_IMAGE_CACHE_PREFIX + keyType + '_' + Utilities.base64EncodeWebSafe(String(keyValue).trim().toLowerCase());
}

function resolveEmployeeImageDataUrl_(path) {
  if (!path) return '';
  const blob = findEmployeeImageBlobFromDrive_(path);
  if (!blob) return '';
  const contentType = blob.getContentType() || 'image/png';
  return 'data:' + contentType + ';base64,' + Utilities.base64Encode(blob.getBytes());
}

/** Looks up an employee's photo from MASTERLIST (via Drive) by Employee No., cached 5 min. */
function getEmployeeImageUrl(employeeNo, sessionToken) {
  const auth = resolveAuth_(sessionToken);
  if (!auth.authorized) throw new Error(auth.reason || 'Unauthorized');
  if (!employeeNo) return '';

  const cache = CacheService.getScriptCache();
  const cacheKey = employeeImageCacheKey_('empno', employeeNo);
  const cached = cache.get(cacheKey);
    if (cached) return cached;

  let dataUrl = '';
  try {
    dataUrl = resolveEmployeeImageDataUrl_(findEmployeeImagePath_(employeeNo));
  } catch (err) {
    Logger.log('getEmployeeImageUrl failed for "%s": %s', employeeNo, err.message);
  }

  try {
    if (dataUrl) cache.put(cacheKey, dataUrl, MASTERLIST_IMAGE_CACHE_TTL_SECONDS);
  } catch (err) {
    // Large photos may exceed CacheService's ~100KB/key limit — caching is
    // skipped then; correctness unaffected, just no 5-minute speed-up.
  }
  return dataUrl;
}

function getEmployeeImageUrlByEmail(email, sessionToken) {
  const auth = resolveAuth_(sessionToken);
  if (!auth.authorized) throw new Error(auth.reason || 'Unauthorized');
  if (!email) return '';

  const cache = CacheService.getScriptCache();
  const cacheKey = employeeImageCacheKey_('email', email);
  const cached = cache.get(cacheKey);
  if (cached) return cached;

  let dataUrl = '';
  try {
    dataUrl = resolveEmployeeImageDataUrl_(findEmployeeImagePathByEmail_(email));
  } catch (err) {
    Logger.log('getEmployeeImageUrlByEmail failed for "%s": %s', email, err.message);
  }

  try {
    if (dataUrl) cache.put(cacheKey, dataUrl, MASTERLIST_IMAGE_CACHE_TTL_SECONDS);
  } catch (err) {
    // non-fatal, see note above.
  }
  return dataUrl;
}

// ---------------------------------------------------------------------------
// WEB APP ENTRY POINT
// ---------------------------------------------------------------------------

function doGet(e) {
  const mode = e && e.parameter ? e.parameter.pwa : null;

  // PWA manifest/service-worker routes are not gated — they carry no data.
  if (mode === 'manifest') {
    return ContentService
      .createTextOutput(JSON.stringify(getPwaManifest_()))
      .setMimeType(ContentService.MimeType.JSON);
  }
  if (mode === 'sw') {
    return ContentService
      .createTextOutput(getServiceWorkerScript_())
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }

  // ---- Whitelist gate ----
  let activeEmail = '';
  try {
    activeEmail = Session.getActiveUser().getEmail();
  } catch (err) {
    activeEmail = '';
  }

  // Resolve the manager record ONCE: use it for the gate and hand it to the page,
  // so the browser doesn't need another google.script.run call to learn who it is.
  let bootAuth = null;
  if (activeEmail) {
    const auth = resolveManagerAuth_(activeEmail);
    if (!auth.authorized) {
      return HtmlService.createTemplateFromFile('AccessDenied')
        .evaluate()
        .setTitle('Access Denied')
        .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover')
        .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
    }
    bootAuth = auth;
  }

  const indexTpl = HtmlService.createTemplateFromFile('Index');
  // '<' is escaped so a value containing "</script>" can't break out of the inline script.
  indexTpl.bootAuth = bootAuth ? JSON.stringify(bootAuth).replace(/</g, '\\u003c') : 'null';

  return indexTpl
    .evaluate()
    .setTitle('Approval Dashboard')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .setFaviconUrl('https://www.gstatic.com/images/branding/product/1x/apps_script_48dp.png');
}

function getWebAppBaseUrl_() {
  return ScriptApp.getService().getUrl();
}

function getPwaManifest_() {
  const base = getWebAppBaseUrl_();
  return {
    name: 'Approval Dashboard',
    short_name: 'Approvals',
    start_url: base,
    scope: base,
    display: 'standalone',
    background_color: '#f4f5f7',
    theme_color: '#2f5cf0',
    icons: [
      { src: 'https://www.gstatic.com/images/branding/product/2x/apps_script_96dp.png', sizes: '96x96', type: 'image/png' },
      { src: 'https://www.gstatic.com/images/branding/product/2x/apps_script_192dp.png', sizes: '192x192', type: 'image/png' }
    ]
  };
}

function getServiceWorkerScript_() {
  return [
    "self.addEventListener('install', function (e) { self.skipWaiting(); });",
    "self.addEventListener('activate', function (e) { self.clients.claim(); });",
    "self.addEventListener('fetch', function (e) {",
    "  e.respondWith(fetch(e.request).catch(function () { return new Response('Offline — please reconnect.', { status: 503 }); }));",
    "});"
  ].join('\n');
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

// ---------------------------------------------------------------------------
// AUTH — session path
// ---------------------------------------------------------------------------

function getUserAuthStatus() {
  let email = '';
  try {
    email = Session.getActiveUser().getEmail();
  } catch (err) {
    email = '';
  }

  if (!email) {
    return { authorized: false, reason: 'No active Google session was found.', needsSignIn: true };
  }
  return resolveManagerAuth_(email);
}

/**
 * The managers directory rarely changes, but this lookup used to hit
 * AppSheet on every single auth check — which, for session-based
 * (non-token) deployments, is EVERY server call. It's cached for
 * MANAGERS_CACHE_TTL_SECONDS via CacheService. Call bustManagersCache()
 * manually if you edit the managers table and don't want to wait out the
 * TTL.
 */
function getManagersCached_() {
  const cache = CacheService.getScriptCache();
  const cached = cache.get(MANAGERS_CACHE_KEY);
  if (cached) {
    try {
      return JSON.parse(cached);
    } catch (err) {
      // Corrupt cache entry — fall through to a fresh fetch below.
    }
  }

  return refreshManagersCache_();
}

/** Run manually (▶ in the editor) after editing the managers table if you don't want to wait out the 5-minute cache TTL. */
function bustManagersCache() {
  CacheService.getScriptCache().remove(MANAGERS_CACHE_KEY);
}

/** Fetches managers from AppSheet and caches ONLY the fields auth uses. */
function refreshManagersCache_() {
  const rows = appSheetFind_(TABLES.MANAGERS);
  const slim = rows.map(function (m) {
    return {
      Email: (m.Email || m.email || '').toString().trim(),
      Name: m.Name || m.name || '',
      Role: m.Role || m.role || '',
      Department: m.Department || m.department || ''
    };
  });
  try {
    CacheService.getScriptCache().put(MANAGERS_CACHE_KEY, JSON.stringify(slim), MANAGERS_CACHE_TTL_SECONDS);
  } catch (err) {
    Logger.log('Could not cache managers directory (non-fatal): ' + err.message);
  }
  return slim;
}

/** Trigger target: keeps the cache warm so no user ever pays for the AppSheet call. */
function warmManagersCache() { refreshManagersCache_(); }

/** RUN ONCE manually from the editor (▶). Safe to re-run. */
function installManagersWarmTrigger() {
  ScriptApp.getProjectTriggers()
    .filter(function (t) { return t.getHandlerFunction() === 'warmManagersCache'; })
    .forEach(function (t) { ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('warmManagersCache').timeBased().everyMinutes(5).create();
}

/** Shared lookup: is this email in the `managers` table? */
function resolveManagerAuth_(email) {
  let managers;
  try {
    managers = getManagersCached_();
  } catch (err) {
    return { authorized: false, reason: 'Unable to reach the manager directory: ' + err.message, email: email };
  }

  const match = managers.find(function (m) {
    const managerEmail = (m.Email || m.email || '').toString().trim().toLowerCase();
    return managerEmail === email.trim().toLowerCase();
  });

  if (!match) {
    return { authorized: false, reason: 'Unauthorized User', email: email };
  }

  return {
    authorized: true,
    email: email,
    name: match.Name || match.name || email,
    role: match.Role || match.role || 'Approver',
    department: match.Department || match.department || ''
  };
}

// ---------------------------------------------------------------------------
// AUTH — Google Sign-In (token) path
// ---------------------------------------------------------------------------

function authenticateWithIdToken(idToken) {
  const clientId = getOAuthClientId();
  if (!clientId) {
    return { authorized: false, reason: 'Google Sign-In is not configured for this app.' };
  }
  if (!idToken) {
    return { authorized: false, reason: 'Missing sign-in token.' };
  }

  const url = 'https://oauth2.googleapis.com/tokeninfo?id_token=' + encodeURIComponent(idToken);
  const response = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
  if (response.getResponseCode() !== 200) {
    return { authorized: false, reason: 'Could not verify your Google sign-in. Please try again.' };
  }

  const info = JSON.parse(response.getContentText());
  if (info.aud !== clientId) {
    return { authorized: false, reason: 'This sign-in token was not issued for this app.' };
  }
  if (info.email_verified !== 'true' && info.email_verified !== true) {
    return { authorized: false, reason: 'Your Google email address is not verified.' };
  }

  const auth = resolveManagerAuth_(info.email);
  if (!auth.authorized) return auth;

  const sessionToken = Utilities.getUuid();
  CacheService.getScriptCache().put(SESSION_CACHE_PREFIX + sessionToken, JSON.stringify(auth), SESSION_TTL_SECONDS);

  return Object.assign({ sessionToken: sessionToken }, auth);
}

/** Resolves auth from either a cached token session or the active Google session. */
function resolveAuth_(sessionToken) {
  if (sessionToken) {
    const cached = CacheService.getScriptCache().get(SESSION_CACHE_PREFIX + sessionToken);
    if (!cached) {
      return { authorized: false, reason: 'Your session has expired. Please sign in again.', needsSignIn: true };
    }
    return JSON.parse(cached);
  }
  return getUserAuthStatus();
}

/** Ends a token-based session. No-op (but harmless) for session-based auth. */
function signOut(sessionToken) {
  if (sessionToken) {
    CacheService.getScriptCache().remove(SESSION_CACHE_PREFIX + sessionToken);
  }
  return { success: true };
}

// ---------------------------------------------------------------------------
// APPROVAL DATA
// ---------------------------------------------------------------------------

// ---------------------------------------------------------------------------
// VIEW AS (support / testing) — READ-ONLY impersonation
//
// Lets an allow-listed person see the requests assigned to another approver.
//   * Enable by listing emails in Script Properties -> IMPERSONATOR_EMAILS
//     (comma-separated). Empty / missing = feature OFF for everyone.
//   * The caller must ALSO be a normal authorized manager (resolveAuth_).
//   * fetchApprovalData / fetchNotifications / updateApprovalStatus /
//     submitDecisionsBatch accept an optional viewAsEmail; each re-checks the
//     allow-list on every call.
//   * ACTIONS ARE ALLOWED by default. Set Script Property
//     IMPERSONATION_READ_ONLY=true to make View as strictly read-only
//     (enforced here on the server, not just hidden in the UI).
//   * Decisions made while impersonating are audited as
//     "<your name> on behalf of <their name>" with YOUR email as ActorEmail.
// ---------------------------------------------------------------------------

const VIEW_AS_EMAIL_RE_ = /^[^\s@"'\\<>,;]+@[^\s@"'\\<>,;]+\.[^\s@"'\\<>,;]+$/;

function getImpersonators_() {
  return cfg_('IMPERSONATOR_EMAILS').split(/[,;\s]+/)
    .map(function (s) { return s.trim().toLowerCase(); })
    .filter(Boolean);
}

function canImpersonate_(auth) {
  return !!(auth && auth.authorized && auth.email &&
            getImpersonators_().indexOf(auth.email.trim().toLowerCase()) !== -1);
}

/**
 * Returns { email, viewAs } — the email whose queue should be read.
 * No viewAsEmail (or your own email) => normal behaviour, zero extra checks.
 */
function resolveEffectiveEmail_(auth, viewAsEmail) {
  const own = auth.email.trim().toLowerCase();
  const raw = (viewAsEmail || '').toString().trim().toLowerCase();
  if (!raw || raw === own) return { email: own, viewAs: false };
  if (!canImpersonate_(auth)) throw new Error('View as is not enabled for your account.');
  if (raw.length > 254 || !VIEW_AS_EMAIL_RE_.test(raw)) throw new Error('Enter a valid email address.');
  return { email: raw, viewAs: true };
}

function isImpersonationReadOnly_() {
  return ['true', '1', 'yes'].indexOf(cfg_('IMPERSONATION_READ_ONLY').trim().toLowerCase()) !== -1;
}

function managerNameByEmail_(email) {
  try {
    const target = (email || '').toString().trim().toLowerCase();
    const m = getManagersCached_().find(function (x) {
      return (x.Email || x.email || '').toString().trim().toLowerCase() === target;
    });
    return m ? (m.Name || m.name || '') : '';
  } catch (err) { return ''; }
}

/** Client calls this once after sign-in to decide whether to show the View as button. */
function getViewAsOptions(sessionToken) {
  const auth = resolveAuth_(sessionToken);
  if (!auth.authorized || !canImpersonate_(auth)) return { allowed: false };
  let targets = [];
  try {
    targets = getManagersCached_().map(function (m) {
      return {
        email: (m.Email || m.email || '').toString().trim().toLowerCase(),
        name: (m.Name || m.name || '').toString(),
        role: (m.Role || m.role || '').toString()
      };
    }).filter(function (t) { return t.email; });
  } catch (err) {
    Logger.log('getViewAsOptions: manager list unavailable (typed emails still work): ' + err.message);
  }
  return { allowed: true, readOnly: isImpersonationReadOnly_(), targets: targets };
}

/** Builds the CacheService key for one approver's fetchApprovalData() result. */
function approvalDataCacheKey_(emailLower) {
  return APPROVAL_DATA_CACHE_PREFIX + Utilities.base64EncodeWebSafe(emailLower);
}

/**
 * NEW (7. Performance): busts the fetchApprovalData cache entry for one
 * approver. Called by updateApprovalStatus() right after its write succeeds
 * so a forced refresh immediately afterward is guaranteed fresh, even
 * though the client's own blacklist already hides the just-actioned request
 * regardless of what this returns.
 */
function invalidateApprovalDataCache_(email) {
  try {
    CacheService.getScriptCache().remove(approvalDataCacheKey_(email.trim().toLowerCase()));
  } catch (err) {
    Logger.log('Could not invalidate approval data cache (non-fatal): ' + err.message);
  }
}

/**
 * CHANGED (7. Performance): asks AppSheet to pre-filter by AprEmail
 * server-side via a Selector (case-insensitive, via LOWER(...)) instead of
 * always pulling every CentralizedApproval row. The original Apps-Script-
 * side filter is KEPT AS-IS below as a correctness safety net — if the
 * Selector ever fails to match for any reason, the fallback branch
 * (unfiltered Find + the untouched filter) produces byte-identical results
 * to the pre-optimization behavior.
 *
 * NEW (7. Performance): also backed by a short (APPROVAL_DATA_CACHE_TTL_
 * SECONDS) per-approver CacheService entry, to absorb bursts of client
 * calls (rapid Sync clicks, a poll landing right after a manual sync) that
 * would otherwise all hit AppSheet independently. Pass forceRefresh=true to
 * always bypass the cache (the client does this on initial load and on the
 * manual "Sync now" button).
 *
 * Nothing about what this function RETURNS has changed — only how much
 * data/traffic it costs to get there.
 *
 * @param {string} sessionToken
 * @param {boolean} [forceRefresh]
 */
function fetchApprovalData(sessionToken, forceRefresh, viewAsEmail) {
  const auth = resolveAuth_(sessionToken);
  if (!auth.authorized) throw new Error(auth.reason || 'Unauthorized');

  // NEW: optional read-only "view as". Without viewAsEmail this is exactly the old behaviour.
  const eff = resolveEffectiveEmail_(auth, viewAsEmail);
  if (eff.viewAs && forceRefresh) {
    Logger.log('[VIEW_AS] ' + auth.email + ' viewing queue of ' + eff.email);
  }
  const emailLower = eff.email;
  const safeEmail = eff.email.replace(/"/g, '\\"');
  const cache = CacheService.getScriptCache();
  const cacheKey = approvalDataCacheKey_(emailLower);

  if (!forceRefresh) {
    const cached = cache.get(cacheKey);
    if (cached) {
      try {
        return JSON.parse(cached);
      } catch (err) {
        // Corrupt cache entry — fall through to a fresh fetch below.
      }
    }
  }

  let rows;
  try {
    const selector = 'Filter(' + TABLES.APPROVALS + ', LOWER([AprEmail])=LOWER("' + safeEmail + '"))';
    rows = appSheetFind_(TABLES.APPROVALS, selector);
  } catch (err) {
    Logger.log('Selector-based fetchApprovalData failed, falling back to unfiltered Find: ' + err.message);
    rows = appSheetFind_(TABLES.APPROVALS);
  }

  const normalized = rows
    .map(normalizeApprovalRow_)
    .filter(function (row) {
      return (row.AprEmail || '').trim().toLowerCase() === emailLower;
    });

  normalized.sort(function (a, b) {
    return new Date(b.CreatedAt).getTime() - new Date(a.CreatedAt).getTime();
  });

  try {
    cache.put(cacheKey, JSON.stringify(normalized), APPROVAL_DATA_CACHE_TTL_SECONDS);
  } catch (err) {
    // CacheService has a ~100KB per-key limit / value size cap. If a given
    // approver's queue is large enough to exceed it, caching is simply
    // skipped for that call — correctness is unaffected, just no speed-up.
    Logger.log('Could not cache approval data (non-fatal): ' + err.message);
  }

  return normalized;
}

function normalizeApprovalRow_(row) {
  const attachment = row.attachment || '';
  return {
    uid: row.uid || row.Uid || '',
    RequestID: row.RequestID || '',
    AppSource: row.AppSource || 'General',
    Title: row.Title || '(Untitled request)',
    RequesterName: row.RequesterName || 'Unknown',
    RequesterEmail: row.RequesterEmail || '',
    Status: row.Status || 'Pending',
    CreatedAt: row.CreatedAt || '',
    Description: row.Description || '',
    DetailsJSON: row.DetailsJSON || '',
    AprEmail: row.AprEmail || '',
    ExeEmail: row.ExeEmail || '',
    dept: row.dept || row.Department || '',
    section: row.section || '',
    attachment: attachment,
    attachmentUrl: buildAttachmentUrl_(attachment),
    sickUrl: row.sickUrl || '',
    company: row.company || ''
  };
}

/** Uploads a base64-encoded file (from the pre-decision attachment picker) to Drive. Best-effort. */
function saveDecisionAttachment_(attachmentData) {
  if (!attachmentData || !attachmentData.base64) return '';

  const bytes = Utilities.base64Decode(attachmentData.base64);
  if (bytes.length > 5 * 1024 * 1024) {
    throw new Error('Attachment exceeds 5 MB.');
  }
  const blob = Utilities.newBlob(
    bytes,
    attachmentData.mimeType || 'application/octet-stream',
    attachmentData.name || ('decision-attachment-' + Date.now())
  );

  let file;
  if (DECISION_ATTACHMENTS_FOLDER_ID) {
    file = DriveApp.getFolderById(DECISION_ATTACHMENTS_FOLDER_ID).createFile(blob);
  } else {
    file = DriveApp.createFile(blob);
  }

  try {
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  } catch (err) {
    // Sharing can be blocked by domain policy; the file still exists.
  }

  return file.getUrl();
}

/**
 * Approves or rejects a request. Writes CentralizedApproval and returns
 * immediately — see the top-of-file performance note: the staging-table
 * sync is a SEPARATE call (syncApprovalToStaging, below) that the client
 * fires right after this succeeds, so this function no longer waits on a
 * second, cross-app network call before returning.
 *
 * @param {string} requestId
 * @param {string} action  'Approved' or 'Rejected'
 * @param {{name:string, mimeType:string, base64:string}|null} attachmentData
 * @param {string} sessionToken
 * @param {string} [uid] Unique row identifier — see UID-BASED ROW RESOLUTION.
 * @param {string} [comment] The reviewer's decision comment — no longer
 *        used inside this function (see syncApprovalToStaging), kept as a
 *        parameter here purely so the client can pass everything it has in
 *        one place; omitting it is harmless.
 */
function updateApprovalStatus(requestId, action, attachmentData, sessionToken, uid, comment, viewAsEmail) {
  const auth = resolveAuth_(sessionToken);
  if (!auth.authorized) throw new Error(auth.reason || 'Unauthorized');

  // NEW: optional "View as" - act on behalf of another approver (allow-listed users only).
  const eff = resolveEffectiveEmail_(auth, viewAsEmail);
  if (eff.viewAs && isImpersonationReadOnly_()) {
    throw new Error('View as is read-only. Exit View as to take action.');
  }
  const actorName = eff.viewAs
    ? (auth.name + ' on behalf of ' + (managerNameByEmail_(eff.email) || eff.email))
    : auth.name;
  if (eff.viewAs) Logger.log('[VIEW_AS] ' + auth.email + ' ' + action + ' ' + requestId + ' on behalf of ' + eff.email);

  if (action !== 'Approved' && action !== 'Rejected') {
    throw new Error('Unsupported action: ' + action);
  }

  const row = resolveApprovalRow_(requestId, uid);
  if (!row) throw new Error('Request ' + requestId + ' was not found.');

  const rowApprover = (row.AprEmail || '').toString().trim().toLowerCase();
  if (rowApprover !== eff.email) {
    throw new Error('You are not the assigned approver for this request.');
  }

  const jobUid = uid || row.uid || row.Uid || '';
  const jobKey = outboxKey_(jobUid, requestId, action);

  // ---- NEW: status guard (idempotent retries, no silent flips) ----
  const current = String(row.Status || 'Pending').trim().toLowerCase();
  if (current === action.toLowerCase()) {
    // A retry of a decision that already landed. Do NOT re-write, re-upload or
    // re-queue: if the outbox job still exists the client will process it,
    // otherwise audit + staging already completed.
    const stillQueued = !!PropertiesService.getScriptProperties().getProperty(jobKey);
    invalidateApprovalDataCache_(eff.email);
    if (eff.viewAs) invalidateApprovalDataCache_(auth.email);
    return {
      success: true, requestId: requestId, status: action,
      actorName: actorName, actorEmail: auth.email,
      uid: row.uid || row.Uid || uid || '',
      decisionAttachmentUrl: '', attachmentError: '',
      jobKey: stillQueued ? jobKey : '', alreadyApplied: true
    };
  }
  if (current !== 'pending') {
    throw new Error('This request is already ' + row.Status + ' and can no longer be changed.');
  }

  const keyField = detectRowKeyField_(row);
  if (!keyField) {
    throw new Error(
      'Could not find a key column on "' + TABLES.APPROVALS + '" (checked: ' +
      ROW_KEY_CANDIDATES.join(', ') + '). Add your table\'s real key column ' +
      'name to ROW_KEY_CANDIDATES in Code.gs.'
    );
  }

  const updatePayload = {};
  updatePayload[keyField] = row[keyField];
  updatePayload['RequestID'] = requestId;
  updatePayload['Status'] = action;

  // ---- Attachment (best effort, but NOT silent any more) ----
  let decisionAttachmentUrl = '';
  let attachmentError = '';
  if (attachmentData && attachmentData.base64) {
    try {
      decisionAttachmentUrl = saveDecisionAttachment_(attachmentData) || '';
    } catch (err) {
      attachmentError = String((err && err.message) || err);
      Logger.log('Decision attachment upload FAILED: ' + attachmentError);
    }
  }

  appSheetEdit_(TABLES.APPROVALS, [updatePayload]);
  invalidateApprovalDataCache_(eff.email);
    if (eff.viewAs) invalidateApprovalDataCache_(auth.email);

  enqueueOutboxJob_({
    requestId: requestId,
    action: action,
    comment: String(comment || '').substring(0, OUTBOX_MAX_COMMENT_CHARS),
    uid: jobUid,
    actorName: actorName,
    actorEmail: auth.email,
    attachmentUrl: decisionAttachmentUrl,
    appSource: row.AppSource || '',
    queuedAt: new Date().toISOString(),
    auditDone: false,
    syncDone: false,
    attempts: 0,
    claimedAt: 0,
    lastError: ''
  });

  return {
    success: true,
    requestId: requestId,
    status: action,
    actorName: actorName,
    actorEmail: auth.email,
    uid: row.uid || row.Uid || uid || '',
    decisionAttachmentUrl: decisionAttachmentUrl,
    attachmentError: attachmentError,
    jobKey: jobKey
  };
}

/** Writes one auditLogs row. */
function logAuditEntry(requestId, action, comment, sessionToken, uid, attachmentUrl) {
  const auth = resolveAuth_(sessionToken);
  if (!auth.authorized) throw new Error(auth.reason || 'Unauthorized');

  const auditRow = {
    RequestID: requestId,
    ActorName: auth.name,
    ActorEmail: auth.email,
    Action: action,
    Timestamp: Utilities.formatDate(new Date(), "GMT+8", "yyyy-MM-dd'T'HH:mm:ss.SSS'Z'"),
    Comment: comment || '',
    Attachment: attachmentUrl || ''
  };
  // if (uid) auditRow['uid'] = uid; // ← uncomment once auditLogs has a uid column

  Logger.log('Writing auditLogs row: ' + JSON.stringify(auditRow));
  const addResult = appSheetAdd_(TABLES.AUDIT_LOGS, [auditRow]);
  Logger.log('AppSheet Add result: ' + JSON.stringify(addResult));

  return { success: true };
}

/**
 * Pushes the approved/rejected request into the correct staging app/table
 * via AppSheet's Add action, so any Data Change bots scoped to that
 * destination fire normally.
 *
 * ★★★ STAGING TABLE FIELD MAPPING — StagingAllReq / StagingEntries / StagingXC ★★★
 * `rowData` below is the single object sent to whichever table
 * resolveStagingDestination_() resolves the AppSource to — al_comment and
 * al_attachment are populated HERE, ONCE, so all three tables get both
 * fields identically. (1. Audit Logs & Staging Tables Sync — the frontend
 * now always calls syncApprovalToStaging() with the SAME comment that was
 * just written to auditLogs, so al_comment on every staging table matches
 * the audit log entry exactly, and al_attachment continues to be derived
 * from the CentralizedApproval row's own attachment column, unchanged.)
 *
 * @param {string} [uid] Preferred row identifier for resolveApprovalRow_.
 * @param {Object} [preResolvedRow] If the caller already fetched this exact
 *        row (e.g. handleApprovalAction, which needs it anyway for its own
 *        AppSource lookup), pass it here to skip this function's internal
 *        row lookup entirely. Omit it and this behaves exactly as before
 *        (resolves the row itself).
 */
function sendStatusToExternalApp(appSource, requestId, action, comment, actorEmail, uid, preResolvedRow, decisionAttachmentUrl) {
  const row = preResolvedRow || resolveApprovalRow_(requestId, uid);
  if (!row) {
    throw new Error('Could not find CentralizedApproval row for ' + requestId + ' while syncing to staging.');
  }

  const resolvedSource = appSource || row.AppSource || '';
  const destination = resolveStagingDestination_(resolvedSource);

  if (!destination) {
    Logger.log(
      'No staging destination configured for AppSource "%s" (request %s) — skipping external sync.',
      resolvedSource, requestId
    );
    return null;
  }

  // ★★★ StagingAllReq / StagingEntries / StagingXC field mapping 
  const rowData = {
    uid: row.uid || row.Uid || '',
    RequestID: requestId,
    AppSource: resolvedSource,
    Status: action,
    requesterEmail: row.RequesterEmail || '',
    aprEmail: row.AprEmail || '',
    exeEmail: row.ExeEmail || '',
    al_comment: comment || '',
    al_attachment: decisionAttachmentUrl || buildAttachmentUrl_(row.attachment) || ''
  };

  const added = appSheetRequestToApp_(destination.appId, destination.apiKey, destination.tableName, 'Add', [rowData]);
  Logger.log('[STAGING] Add -> ' + destination.tableName + ' RequestID=' + requestId + ' Status=' + action +
    ' | response rows: ' + (added ? added.length : 0) + ' ' + JSON.stringify(added).substring(0, 400));
  return added;
}

/**
 * The external staging-table sync, split out of updateApprovalStatus() so
 * the client can fire it asynchronously — call this immediately AFTER
 * updateApprovalStatus() succeeds, without waiting on it, so the UI is
 * never blocked by a cross-app network call it doesn't actually need for
 * its own state. A failure here can never look like a failed approve/reject
 * to the caller — the decision is already safely written to
 * CentralizedApproval by the time this runs. This is also the function
 * that carries al_comment/al_attachment through (via
 * sendStatusToExternalApp).
 *
 * NEW (1. Audit Logs & Staging Tables Sync): this was already correct on
 * the backend, but the frontend never actually called it. JavaScript.html's
 * proceedWithDecision() now fires this right after updateApprovalStatus()
 * succeeds, passing through the SAME comment the user typed (and that goes
 * into auditLogs via logAuditEntry), so StagingAllReq / StagingEntries /
 * StagingXC's al_comment always matches the audit trail.
 */
function syncApprovalToStaging(requestId, action, comment, sessionToken, uid, decisionAttachmentUrl) {
  const auth = resolveAuth_(sessionToken);
  if (!auth.authorized) throw new Error(auth.reason || 'Unauthorized');

  const row = resolveApprovalRow_(requestId, uid);
  const appSource = row ? row.AppSource : null;

  return sendStatusToExternalApp(appSource, requestId, action, comment, auth.email, row ? (row.uid || row.Uid) : uid, row, decisionAttachmentUrl);
}

/**
 * Fast path: the client calls this right after updateApprovalStatus() so the
 * audit timeline/staging row appear immediately. It simply processes the
 * outbox job that updateApprovalStatus() already queued. If the client never
 * gets here (tab closed), sweepOutbox() finishes the job within ~1 minute.
 * Always returns normally.
 */

function finalizeApprovalDecision(requestId, action, comment, sessionToken, uid, decisionAttachmentUrl) {
  const auth = resolveAuth_(sessionToken);
  if (!auth.authorized) throw new Error(auth.reason || 'Unauthorized');

  let out = { audit: { ok: true, error: '' }, sync: { ok: true, error: '' } };
  try {
    const result = processOutboxJob_(outboxKey_(uid, requestId, action));
    if (result) out = result; // null = already done by the sweeper, or claimed elsewhere
  } catch (err) {
    out.sync = { ok: false, error: String((err && err.message) || err) };
    Logger.log('finalizeApprovalDecision failed (sweeper will retry): ' + out.sync.error);
  }
  return out;
}
/**
 * Convenience wrapper for any caller that wants EVERYTHING in one blocking
 * round trip (status write + audit log + staging sync). Unlike the primary
 * UI flow (updateApprovalStatus + async syncApprovalToStaging), this stays
 * fully synchronous/self-contained for any other caller relying on it —
 * only the redundant row re-fetch inside it was eliminated (see
 * sendStatusToExternalApp's preResolvedRow parameter).
 */
function handleApprovalAction(requestId, action, comment, attachmentData, sessionToken, uid) {
  const statusResult = updateApprovalStatus(requestId, action, attachmentData, sessionToken, uid, comment);

  // Fetched once, reused for both the AppSource lookup below and passed
  // directly into sendStatusToExternalApp() to avoid a third redundant
  // fetch of the same row.
  const row = resolveApprovalRow_(requestId, uid);
  const appSource = row ? row.AppSource : null;

  logAuditEntry(requestId, action, comment, sessionToken, uid);

  try {
    const auth = resolveAuth_(sessionToken);
    sendStatusToExternalApp(appSource, requestId, action, comment, auth.email, row ? (row.uid || row.Uid) : uid, row);
  } catch (err) {
    Logger.log('External sync failed in handleApprovalAction (non-fatal, decision already saved): ' + err.message);
  }

  return statusResult;
}

// ===========================================================================
// DURABLE OUTBOX  (audit log + staging sync that must never be lost)
// ===========================================================================

function outboxKey_(uid, requestId, action) {
  return OUTBOX_PREFIX + (uid || requestId) + '__' + action;
}

/** Saves a job. If one already exists for this decision, returns its key without overwriting. */
function enqueueOutboxJob_(job) {
  const props = PropertiesService.getScriptProperties();
  const key = outboxKey_(job.uid, job.requestId, job.action);
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (!props.getProperty(key)) {
      props.setProperty(key, JSON.stringify(job));
    }
  } finally {
    lock.releaseLock();
  }
  return key;
}

/** Atomically takes ownership of a job so the client fast-path and the sweeper never double-process it. */
function claimOutboxJob_(key) {
  const props = PropertiesService.getScriptProperties();
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const raw = props.getProperty(key);
    if (!raw) return null;
    const job = JSON.parse(raw);
    const now = Date.now();
    if (job.claimedAt && (now - job.claimedAt) < OUTBOX_CLAIM_SECONDS * 1000) return null;
    if ((job.attempts || 0) >= OUTBOX_MAX_ATTEMPTS) {
      Logger.log('Outbox job exceeded max attempts, needs manual review: ' + key + ' | ' + job.lastError);
      return null;
    }
    job.claimedAt = now;
    job.attempts = (job.attempts || 0) + 1;
    props.setProperty(key, JSON.stringify(job));
    return job;
  } finally {
    lock.releaseLock();
  }
}

/** Writes one auditLogs row without needing a user session (used by the outbox). */
function writeAuditRow_(job) {
  const auditRow = {
    RequestID: job.requestId,
    ActorName: job.actorName,
    ActorEmail: job.actorEmail,
    Action: job.action,
    // Use the time the decision was MADE, not the time the sweeper ran.
    Timestamp: Utilities.formatDate(new Date(job.queuedAt), 'GMT+8', "yyyy-MM-dd'T'HH:mm:ss.SSS'Z'"),
    Comment: job.comment || '',
    Attachment: job.attachmentUrl || ''
  };
  appSheetAdd_(TABLES.AUDIT_LOGS, [auditRow]);
}

/**
 * Runs the not-yet-done steps of one job. Each step is tracked separately
 * (auditDone / syncDone) so a retry never repeats a step that already succeeded.
 * Returns {audit, sync} or null if the job is gone/claimed by someone else.
 */
function processOutboxJob_(key) {
  const job = claimOutboxJob_(key);
  if (!job) return null;

  const props = PropertiesService.getScriptProperties();
  const out = { audit: { ok: true, error: '' }, sync: { ok: true, error: '' } };
  const errors = [];

  if (!job.auditDone) {
    try {
      writeAuditRow_(job);
      job.auditDone = true;
    } catch (err) {
      out.audit = { ok: false, error: String((err && err.message) || err) };
      errors.push('audit: ' + out.audit.error);
    }
  }

  if (!job.syncDone) {
    try {
      const row = resolveApprovalRow_(job.requestId, job.uid);
      if (!row) throw new Error('CentralizedApproval row not found for ' + job.requestId);
      // Returns null (and logs) if no staging destination exists for the AppSource; treated as done.
      sendStatusToExternalApp(
        job.appSource || row.AppSource, job.requestId, job.action,
        job.comment, job.actorEmail, row.uid || row.Uid || job.uid, row, job.attachmentUrl
      );
      job.syncDone = true;
    } catch (err) {
      out.sync = { ok: false, error: String((err && err.message) || err) };
      errors.push('sync: ' + out.sync.error);
    }
  }

  if (job.auditDone && job.syncDone) {
    props.deleteProperty(key);          // finished: remove from the outbox
  } else {
    job.claimedAt = 0;                  // release so the sweeper can retry
    job.lastError = errors.join(' | ');
    props.setProperty(key, JSON.stringify(job));
    Logger.log('Outbox job incomplete, will retry: ' + key + ' | ' + job.lastError);
  }
  return out;
}

/** Time-driven safety net: finishes any job the browser never completed. */
function sweepOutbox() {
  const all = PropertiesService.getScriptProperties().getProperties();
  const keys = Object.keys(all).filter(function (k) { return k.indexOf(OUTBOX_PREFIX) === 0; });
  const started = Date.now();
  for (let i = 0; i < keys.length; i++) {
    if (Date.now() - started > 4 * 60 * 1000) break; // stay under the 6-min limit; next run continues
    try {
      processOutboxJob_(keys[i]);
    } catch (err) {
      Logger.log('sweepOutbox error on ' + keys[i] + ': ' + err.message);
    }
  }
}

/** RUN ONCE manually from the editor (▶) to install the 1-minute sweeper. Safe to re-run. */
function installOutboxSweeper() {
  ScriptApp.getProjectTriggers()
    .filter(function (t) { return t.getHandlerFunction() === 'sweepOutbox'; })
    .forEach(function (t) { ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('sweepOutbox').timeBased().everyMinutes(1).create();
}

/**
 * RUN FROM THE EDITOR (select checkConfig -> Run -> View > Logs / Execution log).
 * Shows which Script Properties are set (never prints a key), tests every
 * AppSheet destination with a harmless read, and reports the outbox + sweeper state.
 * Use it when decisions save but do not show up in a destination AppSheet app.
 */
function checkConfig() {
  const out = [];
  ['APPSHEET_APP_ID', 'APPSHEET_API_KEY', 'STAGING_API_KEY', 'HRCONNECT_API_KEY', 'XC_API_KEY'].forEach(function (n) {
    const v = cfg_(n);
    out.push((v ? 'OK       ' : 'MISSING  ') + n + (v ? '  (length ' + v.length + ')' : '  <- add it in Project Settings > Script Properties, exact spelling'));
  });

  try {
    appSheetFind_(TABLES.APPROVALS, 'Filter(' + TABLES.APPROVALS + ', FALSE)');
    out.push('OK       main app, table ' + TABLES.APPROVALS);
  } catch (err) { out.push('FAIL     main app, table ' + TABLES.APPROVALS + ': ' + String(err.message).substring(0, 300)); }

  const seen = {};
  Object.keys(STAGING_DESTINATIONS).forEach(function (src) {
    const d = STAGING_DESTINATIONS[src];
    const k = d.appId + '|' + d.tableName;
    if (seen[k]) { seen[k].push(src); return; }
    seen[k] = [src];
    try {
      appSheetRequestToApp_(d.appId, d.apiKey, d.tableName, 'Find', [], { Selector: 'Filter(' + d.tableName + ', FALSE)' });
      out.push('OK       ' + d.tableName + '  (app ' + d.appId.substring(0, 8) + '...)');
    } catch (err) {
      out.push('FAIL     ' + d.tableName + '  (app ' + d.appId.substring(0, 8) + '...): ' + String(err.message).substring(0, 300));
    }
  });

  const props = PropertiesService.getScriptProperties().getProperties();
  const jobs = Object.keys(props).filter(function (k) { return k.indexOf(OUTBOX_PREFIX) === 0; });
  out.push('');
  out.push('Outbox jobs waiting: ' + jobs.length + (jobs.length ? '  (run inspectOutbox to see each lastError)' : ''));
  const sweeper = ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'sweepOutbox'; });
  out.push(sweeper ? 'OK       1-minute sweeper trigger is installed'
                   : 'MISSING  sweeper trigger -> run installOutboxSweeper once, otherwise failed syncs are never retried');
  const text = out.join('\n');
  Logger.log(text);
  return text;
}

/**
 * RUN FROM THE EDITOR after you approve/reject a request:
 *   edit the line below to a real RequestID, or run traceDecision('XC2611030081') from a wrapper.
 * Shows, for that request: its CentralizedApproval row(s), which staging table it routes to
 * (or that none is configured), whether the staging row exists, and its auditLogs rows.
 */
function traceDecisionDemo() { return traceDecision('LV2612048467'); }

function traceDecision(requestId) {
  const out = [];
  const safe = String(requestId || '').replace(/"/g, '\\"');
  const clip = function (v) { return String(v === undefined || v === null ? '' : v).substring(0, 60); };
  try {
    const rows = appSheetFind_(TABLES.APPROVALS, 'Filter(' + TABLES.APPROVALS + ', [RequestID]="' + safe + '")');
    out.push('CentralizedApproval rows for ' + requestId + ': ' + rows.length);
    rows.forEach(function (r) {
      const src = r.AppSource || '';
      const dest = resolveStagingDestination_(src);
      out.push('  uid=' + clip(r.uid || r.Uid) + '  AppSource="' + src + '"  Status=' + clip(r.Status) + '  AprEmail=' + clip(r.AprEmail));
      if (!dest) {
        out.push('  -> NO staging destination for AppSource "' + src + '": the copy is SKIPPED by design (add it to STAGING_DESTINATIONS if it should sync).');
        return;
      }
      out.push('  -> routes to ' + dest.tableName + ' (app ' + dest.appId.substring(0, 8) + '...)');
      try {
        const st = appSheetRequestToApp_(dest.appId, dest.apiKey, dest.tableName, 'Find', [],
          { Selector: 'Filter(' + dest.tableName + ', [RequestID]="' + safe + '")' });
        out.push('  -> rows in ' + dest.tableName + ': ' + st.length);
        st.forEach(function (s) { out.push('       Status=' + clip(s.Status) + '  al_comment="' + clip(s.al_comment) + '"  aprEmail=' + clip(s.aprEmail)); });
      } catch (err) { out.push('  -> could not read ' + dest.tableName + ': ' + String(err.message).substring(0, 250)); }
    });
  } catch (err) { out.push('Could not read CentralizedApproval: ' + String(err.message).substring(0, 250)); }
  try {
    const logs = appSheetFind_(TABLES.AUDIT_LOGS, 'Filter(' + TABLES.AUDIT_LOGS + ', [RequestID]="' + safe + '")');
    out.push('auditLogs rows: ' + logs.length);
    logs.forEach(function (l) { out.push('  ' + clip(l.Action) + ' by ' + clip(l.ActorName) + ' <' + clip(l.ActorEmail) + '> at ' + clip(l.Timestamp)); });
  } catch (err) { out.push('Could not read auditLogs: ' + String(err.message).substring(0, 250)); }
  const text = out.join('\n');
  Logger.log(text);
  return text;
}

/**
 * RUN FROM THE EDITOR: edit probeRequestDemo with a RequestID.
 * Prints the CentralizedApproval row (all columns), the key column the script edits by,
 * and the destination staging table's columns, total rows and latest rows.
 */
function probeRequestDemo() { return probeRequest('JO2612071764'); }

function probeRequest(requestId) {
  const out = [];
  const safe = String(requestId || '').replace(/"/g, '\\"');
  const clip = function (v) { return String(v === undefined || v === null ? '' : v).substring(0, 50); };
  const rows = appSheetFind_(TABLES.APPROVALS, 'Filter(' + TABLES.APPROVALS + ', [RequestID]="' + safe + '")');
  rows.forEach(function (r) {
    out.push('CentralizedApproval row  (key column the script edits by: ' + detectRowKeyField_(r) + ')');
    Object.keys(r).forEach(function (k) { out.push('   ' + k + ' = ' + clip(r[k])); });
    const dest = resolveStagingDestination_(r.AppSource || '');
    if (!dest) { out.push('No staging destination for AppSource ' + r.AppSource); return; }
    try {
      const all = appSheetRequestToApp_(dest.appId, dest.apiKey, dest.tableName, 'Find', [], { Selector: 'Filter(' + dest.tableName + ', TRUE)' });
      out.push('');
      out.push(dest.tableName + ': ' + all.length + ' rows in total');
      if (all.length) {
        out.push('   columns: ' + Object.keys(all[0]).join(', '));
        all.slice(-3).forEach(function (s) { out.push('   latest: uid=' + clip(s.uid) + ' RequestID=' + clip(s.RequestID) + ' Status=' + clip(s.Status) + ' AppSource=' + clip(s.AppSource)); });
      } else {
        out.push('   (table is empty: either nothing is arriving, or a bot deletes rows after processing)');
      }
    } catch (err) { out.push('Could not read ' + dest.tableName + ': ' + String(err.message).substring(0, 250)); }
  });
  const text = out.join('\n');
  Logger.log(text);
  return text;
}

/** Diagnostic: run from the editor to see anything stuck. */
function inspectOutbox() {
  const all = PropertiesService.getScriptProperties().getProperties();
  const keys = Object.keys(all).filter(function (k) { return k.indexOf(OUTBOX_PREFIX) === 0; });
  Logger.log('Pending outbox jobs: ' + keys.length);
  keys.forEach(function (k) { Logger.log(k + ' => ' + all[k]); });
}

/**
 * ONE-CALL batch endpoint. The client sends every pending decision in a single
 * google.script.run request, so there is one request to dispatch before the tab
 * closes instead of 10-20 competing ones. Each item succeeds or fails independently.
 *
 * decisions: [{requestId, uid, action, comment, attachmentData}]
 */
function submitDecisionsBatch(decisions, sessionToken, viewAsEmail) {
  const auth = resolveAuth_(sessionToken);
  if (!auth.authorized) throw new Error(auth.reason || 'Unauthorized');
  if (!Array.isArray(decisions) || !decisions.length) return [];

  const results = [];
  decisions.forEach(function (d) {
    try {
      const r = updateApprovalStatus(
        d.requestId, d.action, d.attachmentData || null, sessionToken, d.uid, d.comment, viewAsEmail
      );
      results.push({ ok: true, requestId: d.requestId, uid: r.uid, status: r.status,
                     decisionAttachmentUrl: r.decisionAttachmentUrl, jobKey: r.jobKey,
                     attachmentError: r.attachmentError || '', alreadyApplied: !!r.alreadyApplied });
    } catch (err) {
      results.push({ ok: false, requestId: d.requestId, uid: d.uid || '',
                     error: String((err && err.message) || err) });
    }
  });

  // Return right away: the decisions are already durable. Audit + staging are
  // finished by processOutboxJobs() (client fast path) or sweepOutbox() (safety net).
  return results;
}

/**
 * Fast path called by the client AFTER the batch is acknowledged. Not critical:
 * if the tab is already closed, sweepOutbox() completes these jobs within ~1 minute.
 */
function processOutboxJobs(jobKeys, sessionToken) {
  const auth = resolveAuth_(sessionToken);
  if (!auth.authorized) throw new Error(auth.reason || 'Unauthorized');

  const out = {};
  const started = Date.now();
  (jobKeys || []).forEach(function (k) {
    if (String(k).indexOf(OUTBOX_PREFIX) !== 0) return; // only touch outbox keys
    if (Date.now() - started > 4 * 60 * 1000) return;
    try {
      out[k] = processOutboxJob_(k) || { audit: { ok: true, error: '' }, sync: { ok: true, error: '' } };
    } catch (err) {
      out[k] = { audit: { ok: false, error: String((err && err.message) || err) }, sync: { ok: false, error: '' } };
    }
  });
  return out;
}

/**
 * Called by the Sync button. Runs the e-signature sync now instead of waiting for the
 * 5-minute trigger. Needs a signed-in approver, and runs at most once per 30 seconds
 * per user so repeated clicks don't hammer Gmail or AppSheet.
 */
function syncEsignNow(sessionToken) {
  const auth = resolveAuth_(sessionToken);
  if (!auth.authorized) throw new Error(auth.reason || 'Unauthorized');

  const cache = CacheService.getScriptCache();
  const key = 'esign_sync_now_' + Utilities.base64EncodeWebSafe(auth.email.trim().toLowerCase());
  if (cache.get(key)) return { ran: false, reason: 'throttled' };
  cache.put(key, '1', 30);

  try {
    syncEsignRequests();   // takes its own lock; skips quietly if the trigger is running
  } catch (err) {
    Logger.log('syncEsignNow failed: ' + err.message);
    return { ran: false, reason: 'error' };
  }
  invalidateApprovalDataCache_(auth.email);
  return { ran: true };
}

/** Requests created within the last 24h, or still Pending, for the notification bell. */
function fetchNotifications(sessionToken, viewAsEmail) {
  const auth = resolveAuth_(sessionToken);
  if (!auth.authorized) throw new Error(auth.reason || 'Unauthorized');

  const rows = fetchApprovalData(sessionToken, false, viewAsEmail);
  const cutoff = Date.now() - 24 * 60 * 60 * 1000;

  return rows
    .filter(function (row) {
      const created = new Date(row.CreatedAt).getTime();
      const isRecent = !isNaN(created) && created >= cutoff;
      const isPending = (row.Status || '').toLowerCase() === 'pending';
      return isRecent || isPending;
    })
    .slice(0, 20);
}

/** Chronological audit trail (approve/reject history) for a single request. Still RequestID-keyed. */
function fetchAuditTrail(requestId, sessionToken) {
  const auth = resolveAuth_(sessionToken);
  if (!auth.authorized) throw new Error(auth.reason || 'Unauthorized');
  if (!requestId) return [];

  let rows;
  try {
    const safeId = String(requestId).replace(/"/g, '\\"');
    rows = appSheetFind_(TABLES.AUDIT_LOGS,
      'Filter(' + TABLES.AUDIT_LOGS + ', [RequestID]="' + safeId + '")');
  } catch (err) {
    Logger.log('Selector-based fetchAuditTrail failed, falling back: ' + err.message);
    rows = appSheetFind_(TABLES.AUDIT_LOGS);
  }

  return rows
    .filter(function (r) { return (r.RequestID || '') === requestId; })
    .map(function (r) {
      return {
        ActorName: r.ActorName || '',
        ActorEmail: r.ActorEmail || '',
        Action: r.Action || '',
        Timestamp: r.Timestamp || '',
        Comment: r.Comment || '',
        Attachment: r.Attachment || ''
      };
    })
    .sort(function (a, b) { return new Date(b.Timestamp).getTime() - new Date(a.Timestamp).getTime(); });
}

/**
 * NEW (5. Hover Navigation Sidebar): feeds the hover nav's quick-links list.
 * Deliberately returns only labels + AppSheet "start" URLs (which just open
 * the app's own sign-in-gated UI) — NEVER the ApplicationAccessKey values,
 * which must stay server-side only. Edit this list to add/remove/rename the
 * links shown in the sidebar; nothing else needs to change.
 */
function getQuickLinks() {
  return [
    { label: 'HR Request', url: 'https://www.appsheet.com/start/' + STAGING_APP_ID, icon: 'hr' },
    { label: 'HR Connect', url: 'https://www.appsheet.com/start/' + HRCONNECT_APP_ID, icon: 'connect' },
    { label: 'XC Exit Clearance', url: 'https://www.appsheet.com/start/' + XC_APP_ID, icon: 'xc' }, 
    { label: 'Ticketing System', url: 'https://www.appsheet.com/start/e264e075-31b0-46f9-88b4-5555cffd33d0#view=VIEW_DASHBOARD_USER',  icon: 'ticket'}
  ];
}

function testSendStatusToExternalApp() {
  sendStatusToExternalApp('JOB', 'JO2608172110', 'Approved', 'Test comment', 'test@example.com');
}

function testSendStatusToExternalApp_HRConnect() {
  sendStatusToExternalApp('LEAVE', 'LV2608252177', 'Approved', 'Test comment', 'test@example.com');
}

function testSendStatusToExternalApp_XC_WithCommentsAndAttachment(sampleRequestId, sampleComment) {
  sendStatusToExternalApp('XCLB', sampleRequestId, 'Approved', sampleComment || 'Test comment with attachment', 'test@example.com');
}

function testResolveApprovalRow_ByUid(sampleUid) {
  const row = resolveApprovalRow_(null, sampleUid);
  Logger.log('Resolved row for uid "%s": %s', sampleUid, JSON.stringify(row));
}

function inspectCentralizedApprovalRows() {
  const rows = appSheetFind_(TABLES.APPROVALS);
  Logger.log('Total rows: ' + rows.length);
  Logger.log('First 3 rows: ' + JSON.stringify(rows.slice(0, 3), null, 2));
}

function inspectAuditLogsRows() {
  const rows = appSheetFind_(TABLES.AUDIT_LOGS);
  Logger.log('Total rows: ' + rows.length);
  if (rows.length) {
    Logger.log('Columns on first row: ' + JSON.stringify(Object.keys(rows[0])));
  } else {
    Logger.log('auditLogs table is empty — check the table directly in AppSheet\'s Data editor instead.');
  }
}


function testEmployeeImageLookup() {
  const employeeNo = 'RERI-1426'; // use a real Emp No from your table
  try {
    const rows = appSheetFindInApp_(MASTERLIST_APP_ID, MASTERLIST_API_KEY, MASTERLIST_TABLE,
      'Filter(' + MASTERLIST_TABLE + ', [Emp No]="' + employeeNo + '")');
    Logger.log('Rows found: ' + rows.length);
    Logger.log('First row: ' + JSON.stringify(rows[0]));
    if (rows.length) {
      const url = buildMasterlistFileUrl_(rows[0].emp_img);
      Logger.log('Built URL: ' + url);
    }
  } catch (err) {
    Logger.log('ERROR: ' + err.message);
  }
}

function testEmployeeImageDataUrl() {
  const path = 'MASTERLIST_Images/RERI-1426.emp_img.030242.png';
  const url = buildMasterlistFileUrl_(path);
  Logger.log('Fetching: ' + url);

  const response = UrlFetchApp.fetch(url, {
    headers: { 'ApplicationAccessKey': MASTERLIST_API_KEY },
    muteHttpExceptions: true
  });

  Logger.log('Response code: ' + response.getResponseCode());
  Logger.log('Response headers: ' + JSON.stringify(response.getHeaders()));
  Logger.log('Content-Type: ' + response.getBlob().getContentType());
  Logger.log('Byte length: ' + response.getBlob().getBytes().length);
  Logger.log('First 200 chars of body: ' + response.getContentText().substring(0, 200));
}

function testEmployeeImageFromDrive() {
  const path = 'MASTERLIST_Images/RERI-1426.emp_img.030242.png';
  const blob = findEmployeeImageBlobFromDrive_(path);
  if (!blob) { Logger.log('No blob returned — see log above for which step failed.'); return; }
  Logger.log('Got blob, content type: ' + blob.getContentType() + ', size: ' + blob.getBytes().length + ' bytes');
}

function diagnoseEmployeePhoto() {
  const employeeNo = 'RERI-0013'; // swap for a real Emp No you're testing with
  
  Logger.log('--- Step 1: Find row in MASTERLIST ---');
  try {
    const path = findEmployeeImagePath_(employeeNo);
    Logger.log('emp_img path: ' + path);
    
    if (!path) {
      Logger.log('No path returned — check Emp No exists / column name is still "Emp No" and "emp_img".');
      return;
    }
    
    Logger.log('--- Step 2: Fetch blob from Drive ---');
    const blob = findEmployeeImageBlobFromDrive_(path);
    if (!blob) {
      Logger.log('No blob returned — see log lines above for which step failed (folder not found / file not found).');
      return;
    }
    Logger.log('Got blob OK: ' + blob.getContentType() + ', ' + blob.getBytes().length + ' bytes');
    
    Logger.log('--- Step 3: Full getEmployeeImageUrl (requires a real session) ---');
    Logger.log('Skipping — this needs a sessionToken from an active browser session, test via the app itself.');
    
  } catch (err) {
    Logger.log('ERROR: ' + err.message);
    Logger.log('Stack: ' + err.stack);
  }
}

function findImageEverywhere() {
  const empNo = 'RERI-0013';
  Logger.log('Script runs as: ' + Session.getEffectiveUser().getEmail());

  // 1) Does the account see ANY folder named LTO-PROD or appsheet?
  ['LTO-PROD', 'appsheet', 'MASTERLIST_Images'].forEach(function (name) {
    const it = DriveApp.getFoldersByName(name);
    let c = 0;
    while (it.hasNext()) { const f = it.next(); c++; Logger.log('Folder "' + name + '" visible | id: ' + f.getId() + ' | owner: ' + f.getOwner().getEmail()); }
    if (!c) Logger.log('Folder "' + name + '": NOT visible to this account');
  });

  // 2) Any file for this employee, under any name
  const it = DriveApp.searchFiles('title contains "' + empNo + '"');
  let n = 0;
  while (it.hasNext() && n < 10) {
    const f = it.next();
    Logger.log('File: ' + f.getName() + ' | id: ' + f.getId());
    n++;
  }
  if (!n) Logger.log('No file containing "' + empNo + '" is visible to this account.');
}
