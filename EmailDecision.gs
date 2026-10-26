/**
 * ============================================================================
 *  EMAIL DECISION LINKS — add as a NEW file (EmailDecision.gs).
 *
 *  How it works
 *    1. The reminder email puts a signed link under each request:
 *         XCLB            -> [Sign Off]
 *         everything else -> [Approve] [Reject]
 *    2. Clicking opens a CONFIRMATION page in your web app (doGet route
 *       ?a=decide&t=<token>) — it does NOT act on the GET itself, so mail
 *       scanners / link previewers (Outlook SafeLinks, Gmail, antivirus)
 *       can't approve anything by "visiting" the link.
 *    3. The person optionally types a comment and presses Confirm, which
 *       calls submitEmailDecision(), which reuses updateApprovalStatus() and
 *       the durable outbox (audit log + staging sync) exactly like the
 *       dashboard does.
 *
 *  Security
 *    - Token = HMAC-SHA256-signed {requestId, uid, action, approverEmail, expiry}.
 *      Needs the secret created by setupEmailActionSecret() (run ONCE).
 *    - The page and the server both require that the signed-in Google account
 *      equals the approver the link was issued to, so a forwarded email is useless
 *      to anyone else.
 *    - Links stop working once the request is no longer Pending.
 *
 *  Requires the web app to run as "User accessing the web app" (as it does
 *  today), because identity comes from Session.getActiveUser().
 * ============================================================================
 */

const EMAIL_ACTION = {
  TTL_HOURS: 72,                       // raise (e.g. 200) if you only send WEEKLY reminders
  SIGN_OFF_APP_SOURCES: ['XCLB'],      // same rule as SIGN_OFF_APP_SOURCES in JavaScript.html
  SECRET_PROP: 'EMAIL_ACTION_SECRET',
  MAX_COMMENT_CHARS: 500
};

// ---------------------------------------------------------------------------
// SETUP
// ---------------------------------------------------------------------------

/** RUN ONCE from the editor (▶). Never overwrites an existing secret. */
function setupEmailActionSecret() {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty(EMAIL_ACTION.SECRET_PROP)) {
    Logger.log('Secret already exists — left unchanged (replacing it would invalidate every link already emailed).');
    return;
  }
  props.setProperty(EMAIL_ACTION.SECRET_PROP, Utilities.getUuid() + Utilities.getUuid() + Utilities.getUuid());
  Logger.log('EMAIL_ACTION_SECRET created.');
}

function getActionSecret_() {
  const s = PropertiesService.getScriptProperties().getProperty(EMAIL_ACTION.SECRET_PROP);
  if (!s) throw new Error('EMAIL_ACTION_SECRET is not set. Run setupEmailActionSecret() once.');
  return s;
}

/** Optional Script Property WEBAPP_URL overrides the auto-detected URL (use it if links ever point at /dev). */
function getEmailActionBaseUrl_() {
  const override = PropertiesService.getScriptProperties().getProperty('WEBAPP_URL');
  if (override) return override;
  try { return ScriptApp.getService().getUrl(); } catch (err) { return ''; }
}

function isSignOffSource_(appSource) {
  return EMAIL_ACTION.SIGN_OFF_APP_SOURCES.indexOf(String(appSource || '').trim().toUpperCase()) !== -1;
}

// ---------------------------------------------------------------------------
// TOKENS
// ---------------------------------------------------------------------------

function b64urlEncode_(str) {
  return Utilities.base64EncodeWebSafe(str, Utilities.Charset.UTF_8).replace(/=+$/, '');
}

function b64urlDecode_(s) {
  let padded = String(s);
  while (padded.length % 4) padded += '=';
  return Utilities.newBlob(Utilities.base64DecodeWebSafe(padded)).getDataAsString();
}

function signB64_(b64) {
  const sig = Utilities.computeHmacSha256Signature(b64, getActionSecret_());
  return Utilities.base64EncodeWebSafe(sig).replace(/=+$/, '');
}

function safeEquals_(a, b) {
  a = String(a); b = String(b);
  if (a.length !== b.length) return false;
  let diff = 0;
  for (let i = 0; i < a.length; i++) diff |= a.charCodeAt(i) ^ b.charCodeAt(i);
  return diff === 0;
}

/** @param {Object} row normalized approval row  @param {string} action 'Approved'|'Rejected' */
function createActionToken_(row, action, approverEmail) {
  const payload = {
    r: String(row.RequestID || ''),
    u: String(row.uid || ''),
    a: action,
    e: String(approverEmail || '').trim().toLowerCase(),
    x: Math.floor(Date.now() / 1000) + EMAIL_ACTION.TTL_HOURS * 3600
  };
  const b64 = b64urlEncode_(JSON.stringify(payload));
  return b64 + '.' + signB64_(b64);
}

/** Returns the claim or throws an Error with a user-safe message. */
function verifyActionToken_(token) {
  const parts = String(token || '').split('.');
  if (parts.length !== 2 || !parts[0] || !parts[1]) throw new Error('This link is not valid.');
  if (!safeEquals_(signB64_(parts[0]), parts[1])) throw new Error('This link is not valid.');

  let claim;
  try { claim = JSON.parse(b64urlDecode_(parts[0])); } catch (err) { throw new Error('This link is not valid.'); }

  if (!claim || !claim.r || !claim.e || (claim.a !== 'Approved' && claim.a !== 'Rejected')) {
    throw new Error('This link is not valid.');
  }
  if (Math.floor(Date.now() / 1000) > Number(claim.x || 0)) {
    throw new Error('This link has expired. Please open the dashboard to act on this request.');
  }
  return claim;
}

function buildActionUrl_(row, action, approverEmail) {
  const base = getEmailActionBaseUrl_();
  if (!base) return '';
  return base + '?a=decide&t=' + encodeURIComponent(createActionToken_(row, action, approverEmail));
}

// ---------------------------------------------------------------------------
// EMAIL PIECES (called from ReminderEmail.gs)
// ---------------------------------------------------------------------------

/** Button row for one request card. Returns '' (and logs) if links can't be built — the email still sends. */
function buildActionButtonsHtml_(row, approverEmail) {
  try {
    const btn = function (url, label, bg) {
      return '<a href="' + reminderEscape_(url) + '" style="display:block;background:' + bg +
        ';color:#ffffff;text-decoration:none;font-size:16px;font-weight:700;line-height:1.2;' +
        'text-align:center;padding:14px 12px;border-radius:8px;">' + label + '</a>';
    };

    if (isSignOffSource_(row.AppSource)) {
      const url = buildActionUrl_(row, 'Approved', approverEmail);
      if (!url) return '';
      return '<tr><td colspan="2" style="padding:4px 16px 16px;">' + btn(url, 'Sign Off', '#2f5cf0') + '</td></tr>';
    }

    const approveUrl = buildActionUrl_(row, 'Approved', approverEmail);
    const rejectUrl = buildActionUrl_(row, 'Rejected', approverEmail);
    if (!approveUrl || !rejectUrl) return '';

    return '<tr><td colspan="2" style="padding:4px 16px 16px;">' +
      '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0"><tr>' +
        '<td width="49%" valign="top">' + btn(approveUrl, 'Approve', '#16a34a') + '</td>' +
        '<td width="2%"></td>' +
        '<td width="49%" valign="top">' + btn(rejectUrl, 'Reject', '#e0393e') + '</td>' +
      '</tr></table></td></tr>';
  } catch (err) {
    Logger.log('Could not build action buttons for %s: %s', row && row.RequestID, err.message);
    return '';
  }
}

/** Plain-text equivalents for the text/plain part of the email. */
function buildActionLinksPlain_(row, approverEmail) {
  try {
    if (isSignOffSource_(row.AppSource)) {
      const url = buildActionUrl_(row, 'Approved', approverEmail);
      return url ? ['Sign Off: ' + url] : [];
    }
    const a = buildActionUrl_(row, 'Approved', approverEmail);
    const r = buildActionUrl_(row, 'Rejected', approverEmail);
    return (a && r) ? ['Approve: ' + a, 'Reject: ' + r] : [];
  } catch (err) {
    return [];
  }
}

// ---------------------------------------------------------------------------
// CONFIRMATION PAGE (served by doGet)
// ---------------------------------------------------------------------------

function renderEmailDecisionPage_(token, activeEmail) {
  let claim, request;
  try {
    claim = verifyActionToken_(token);

    if (!activeEmail) {
      throw new Error('We could not verify which Google account you are using. Please open the dashboard instead.');
    }
    if (String(activeEmail).trim().toLowerCase() !== claim.e) {
      throw new Error('This link was issued to a different Google account. You are signed in as ' + activeEmail + '.');
    }

    const row = resolveApprovalRow_(claim.r, claim.u);
    if (!row) throw new Error('This request could not be found.');

    request = normalizeApprovalRow_(row);
    if ((request.Status || '').toString().trim().toLowerCase() !== 'pending') {
      throw new Error('This request has already been marked ' + request.Status + '. No further action is needed.');
    }
  } catch (err) {
    return decisionPageOutput_({ error: err.message });
  }
  return decisionPageOutput_({ token: token, claim: claim, request: request });
}

function decisionPageOutput_(ctx) {
  const base = getEmailActionBaseUrl_();
  const dashboardLink = base
    ? '<a class="btn secondary" href="' + reminderEscape_(base) + '" target="_top">Open dashboard</a>'
    : '';

  const css =
    'body{margin:0;background:#f4f5f7;font-family:-apple-system,BlinkMacSystemFont,"Segoe UI",Roboto,Helvetica,Arial,sans-serif;color:#14161a;}' +
    '.wrap{min-height:100vh;display:flex;align-items:center;justify-content:center;padding:16px;box-sizing:border-box;}' +
    '.card{width:100%;max-width:520px;background:#fff;border:1px solid #e6e7eb;border-radius:12px;padding:28px 24px;box-shadow:0 8px 24px rgba(16,16,20,.08);}' +
    'h1{font-size:22px;margin:0 0 6px;} .sub{font-size:15px;color:#6b7079;margin:0 0 18px;}' +
    '.id{font-family:Consolas,Menlo,monospace;font-weight:700;}' +
    '.kv{display:flex;gap:12px;padding:8px 0;border-top:1px solid #e6e7eb;font-size:15px;line-height:1.5;}' +
    '.k{flex:0 0 38%;color:#6b7079;font-weight:600;} .v{flex:1;word-break:break-word;}' +
    'textarea{width:100%;box-sizing:border-box;margin-top:16px;padding:12px;font:inherit;font-size:16px;border:1px solid #d7d9df;border-radius:8px;resize:vertical;}' +
    '.btn{display:block;width:100%;box-sizing:border-box;margin-top:12px;padding:14px;border:0;border-radius:8px;font:inherit;font-size:16px;font-weight:700;color:#fff;text-align:center;text-decoration:none;cursor:pointer;}' +
    '.btn:disabled{opacity:.6;cursor:not-allowed;} .secondary{background:#fff;color:#2f5cf0;border:1px solid #d7d9df;}' +
    '.msg{font-size:16px;line-height:1.5;} .err{color:#e0393e;font-weight:600;} .ok{color:#16a34a;font-weight:700;}';

  let inner;
  if (ctx.error) {
    inner = '<h1>Unable to continue</h1><p class="msg err">' + reminderEscape_(ctx.error) + '</p>' + dashboardLink;
  } else {
    const req = ctx.request;
    const action = ctx.claim.a;
    const signOff = isSignOffSource_(req.AppSource);
    const verb = signOff ? 'Sign Off' : (action === 'Approved' ? 'Approve' : 'Reject');
    const color = action === 'Rejected' ? '#e0393e' : (signOff ? '#2f5cf0' : '#16a34a');

    const kv = function (k, v) {
      return '<div class="kv"><div class="k">' + reminderEscape_(k) + '</div><div class="v">' + reminderEscape_(v || '—') + '</div></div>';
    };
    let details = '';
    try {
      parseDetailsSafe_(req.DetailsJSON).forEach(function (p) { details += kv(p.k, p.v); });
    } catch (err) { /* details are optional on this page */ }

    inner =
      '<div id="form-area">' +
        '<h1>Confirm: ' + reminderEscape_(verb) + '</h1>' +
        '<p class="sub"><span class="id">' + reminderEscape_(req.RequestID) + '</span> &middot; ' + reminderEscape_(req.AppSource) + '</p>' +
        kv('Title', req.Title) + kv('Requester', req.RequesterName) + details + kv('Reason', req.Description) +
        '<textarea id="comment" rows="3" maxlength="' + EMAIL_ACTION.MAX_COMMENT_CHARS + '" placeholder="Add a comment (optional)"></textarea>' +
        '<p id="error" class="msg err" style="display:none"></p>' +
        '<button id="confirm-btn" type="button" class="btn" style="background:' + color + '">' + reminderEscape_(verb) + ' this request</button>' +
        dashboardLink +
      '</div>' +
      '<div id="done" style="display:none"><h1 class="ok">Done</h1><p class="msg" id="done-text"></p>' + dashboardLink + '</div>' +
      '<script>' +
        'var TOKEN=' + JSON.stringify(ctx.token).replace(/</g, '\\u003c') + ';' +
        'var LABEL=' + JSON.stringify(verb + ' this request').replace(/</g, '\\u003c') + ';' +
        'document.getElementById("confirm-btn").addEventListener("click",function(){' +
          'var b=this;b.disabled=true;b.textContent="Saving\\u2026";' +
          'document.getElementById("error").style.display="none";' +
          'google.script.run' +
            '.withSuccessHandler(function(res){' +
              'document.getElementById("form-area").style.display="none";' +
              'document.getElementById("done-text").textContent="Request "+res.requestId+" has been marked "+res.status.toLowerCase()+". You can close this tab.";' +
              'document.getElementById("done").style.display="block";' +
            '})' +
            '.withFailureHandler(function(err){' +
              'b.disabled=false;b.textContent=LABEL;' +
              'var e=document.getElementById("error");e.textContent=(err&&err.message)||String(err);e.style.display="block";' +
            '})' +
            '.submitEmailDecision(TOKEN,document.getElementById("comment").value);' +
        '});' +
      '</script>';
  }

  const html = '<!DOCTYPE html><html><head><base target="_top"><meta charset="utf-8">' +
    '<meta name="viewport" content="width=device-width, initial-scale=1">' +
    '<style>' + css + '</style></head><body><div class="wrap"><div class="card">' + inner + '</div></div></body></html>';

  return HtmlService.createHtmlOutput(html)
    .setTitle('Approval Dashboard')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// ---------------------------------------------------------------------------
// SERVER HANDLER (called by the confirmation page via google.script.run)
// ---------------------------------------------------------------------------

/**
 * Re-verifies EVERYTHING on the server (token, identity, still Pending) — never
 * trusts what the page showed. Safe against double-clicks: the CentralizedApproval
 * edit is idempotent and the outbox de-duplicates audit/staging work per decision.
 */
function submitEmailDecision(token, comment) {
  const claim = verifyActionToken_(token);

  const auth = resolveAuth_(null);   // ambient Google session of whoever clicked
  if (!auth.authorized) throw new Error(auth.reason || 'Unauthorized');
  if (auth.email.trim().toLowerCase() !== claim.e) {
    throw new Error('This link was issued to a different Google account.');
  }

  const row = resolveApprovalRow_(claim.r, claim.u);
  if (!row) throw new Error('This request could not be found.');
  const status = String(row.Status || '').trim();
  if (status.toLowerCase() !== 'pending') {
    throw new Error('This request has already been marked ' + status + '.');
  }

  const cleanComment = String(comment || '').substring(0, EMAIL_ACTION.MAX_COMMENT_CHARS);
  const result = updateApprovalStatus(claim.r, claim.a, null, null, claim.u, cleanComment);

  // Finish audit + staging now; if this fails the 1-minute sweeper completes it.
  try {
    if (result.jobKey) processOutboxJob_(result.jobKey);
  } catch (err) {
    Logger.log('Email decision saved; outbox will retry: ' + err.message);
  }

  Logger.log('Email decision: %s %s by %s', claim.r, claim.a, auth.email);
  return { success: true, requestId: claim.r, status: claim.a };
}

// ---------------------------------------------------------------------------
// TEST HELPER
// ---------------------------------------------------------------------------

/**
 * ▶ Run after setupEmailActionSecret(). Logs a real Approve link for the first
 * pending request so you can open the confirmation page without sending an email.
 */
function testEmailDecisionLink() {
  const rows = fetchAllPendingRows_();
  if (!rows.length) { Logger.log('No pending requests to build a link for.'); return; }
  const r = rows[0];
  const approver = r.AprEmail;
  const url = buildActionUrl_(r, 'Approved', approver);
  Logger.log('Request %s (%s), approver %s', r.RequestID, r.AppSource, approver);
  Logger.log('Link: %s', url);
  const token = decodeURIComponent(url.split('t=')[1]);
  Logger.log('Token verifies: %s', JSON.stringify(verifyActionToken_(token)));
}
