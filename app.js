//  STATE
var SVC=15,CPLX=9,active=31,clipboard={};
var activeProfileName=null,lastLoadedStates=null;
var pendingSigTarget=null,sigDrawing=false,sigCanvas=null,sigCtx=null;
var unsavedChanges=false;

//  AZURE FUNCTIONS API CONFIG
// From localhost, use the DEV backend (fake data); every deployed host uses production. Run locally on
// port 4281, a registered sign-in redirect (4280 is the Health CRM's): python3 -m http.server 4281
var _IS_LOCAL   = (location.hostname === 'localhost' || location.hostname === '127.0.0.1');
// The fixed staging URL is a sandbox on the DEV backend, so destructive testing there never touches a
// real client. Production's hostname never matches it.
var _IS_STAGING = (location.hostname === 'zealous-forest-01e406a10-2.centralus.7.azurestaticapps.net');
var API_BASE    = (_IS_LOCAL || _IS_STAGING)
  ? 'https://liberty-crm-api-dev.azurewebsites.net/api'
  : 'https://liberty-crm-api-cyb3dkhnd2e7a3cy.centralus-01.azurewebsites.net/api';
// All environments share one OneDrive backup folder, so tag non-production backups and prune each
// environment separately. see DECISIONS.md#backup-and-restore
var _BACKUP_ENV_TAG = (_IS_LOCAL ? '_local' : (_IS_STAGING ? '_staging' : ''));
var API_APP_ID  = '0c1627c1-c186-4e46-b919-e4a12f2f3952'; // Easy Auth app registration
var _apiToken   = null; // cached Bearer token, refreshed automatically
var _savesInFlight = 0; // count of in-flight entity saves (client + roster); blocks a background reload from clobbering them
// A load takes a ticket when it starts and drops its answer if, by the time it arrives, the user signed
// out (or in again) or any save started or finished. Checking only _savesInFlight missed a save that
// began and ended inside the load, and nothing stopped a late answer refilling storage after sign-out.
var _authGen = 0, _saveGen = 0;
var _taskSaveChain = Object.create(null);   // per-task save queue (saveTaskAPI)
var _docUploadedOnce = Object.create(null);   // document uploads that went through (_uploadDocsOneByOne)
function _loadTicket(){ return { a: _authGen, s: _saveGen }; }
function _loadStale(t){ return !t || t.a !== _authGen || t.s !== _saveGen || _savesInFlight > 0; }
// Successful loads per dataset, so a caller can tell a fresh load from a failed or dropped one.
var _loadOk = { caregivers: 0, supervisors: 0, tasks: 0, signatures: 0, notes: 0 };
var _databaseId = '';   // the database's own name (from /settings); '' on a server older than Release 9.5
var _apiTokenTimer = null; // handle for the self-rescheduling refresh; cleared on sign-out/idle

// Microsoft identity — kept for Sign In and Outlook email
var SP_CLIENT_ID = (window._SP_CLIENT_ID || '1be40fcb-4db4-45b0-8c12-99d945eb78e7');
var SP_TENANT_ID = (window._SP_TENANT_ID || '12be0d3c-3e63-429f-bf46-1a2f746aa25f');

// ── ALLOWED USERS — add/remove emails here to control access ──
// All addresses must be @mybellcare.com accounts you have added in Azure AD
var ALLOWED_USERS = [
  'tommy@mybellcare.com',
  'paul@mybellcare.com',
  'rob@mybellcare.com'
];
// Use current origin so it works across desktop and mobile (any URL the app is loaded from).
// The redirect URI must also be registered in the AAD app registration's "Single-page application" platform.
var REDIRECT_URI = window.location.origin;
var API_SCOPE    = 'api://' + API_APP_ID + '/user_impersonation';
var GRAPH_SCOPES = ['openid', 'profile', 'https://graph.microsoft.com/Mail.Send', 'https://graph.microsoft.com/Files.ReadWrite']; // Graph only — never mix with API_SCOPE
var msalInstance = null, spToken = null;

function apiHeaders() {
  var h = { 'Content-Type': 'application/json' };
  if (_apiToken) h['Authorization'] = 'Bearer ' + _apiToken;
  return h;
}
// For multipart/form-data uploads — no Content-Type (browser sets boundary automatically)
function authUploadHeaders() {
  return _apiToken ? { 'Authorization': 'Bearer ' + _apiToken } : {};
}
// The one Microsoft account this browser signed in with. Email, OneDrive, the server and the owner check all
// use it, so a second account in the same browser can never supply one of them. see DECISIONS.md#screen-lock
var _acct = null;
function _account() {
  if (_acct) return _acct;
  var all = (msalInstance && msalInstance.getAllAccounts()) || [], id = '';
  try { id = localStorage.getItem('lhca_acct') || ''; } catch (e) {}
  var pick = all.filter(function(a){ return id && a.homeAccountId === id; });
  if (pick.length !== 1 && all.length > 1) pick = all.filter(_accountAllowed);
  if (pick.length !== 1) pick = all;
  return pick.length === 1 ? pick[0] : null;
}
function _accountAllowed(a) {
  var email = String((a && a.username) || '').toLowerCase();
  return ALLOWED_USERS.some(function(u){ return u.toLowerCase() === email; });
}
function _useAccount(a) {
  _acct = a;
  try { localStorage.setItem('lhca_acct', a.homeAccountId || ''); } catch (e) {}
}
// Every token request goes through here. An answer that lands after a lock or sign-out is dropped.
function _getToken(scopes) {
  var a = _account(), gen = _authGen;
  if (!msalInstance || !a) return Promise.reject(new Error('Not signed in'));
  return msalInstance.acquireTokenSilent({ scopes: scopes, account: a, redirectUri: REDIRECT_URI }).then(function(res){
    if (gen !== _authGen) { var e = new Error('Locked'); e.locked = true; throw e; }
    return res;
  }, function(e){ if (gen !== _authGen) e.locked = true; throw e; });
}
function _keepApiToken(res) {
  _apiToken = res.accessToken;
  // Refresh 10 min before expiry (tokens last about an hour).
  var ttl = res.expiresOn ? (res.expiresOn.getTime() - Date.now() - 600000) : 3000000;
  clearTimeout(_apiTokenTimer);
  _apiTokenTimer = setTimeout(refreshApiToken, Math.max(ttl, 60000));
}
async function refreshApiToken() {
  if (!msalInstance || !_account()) return;
  try { _keepApiToken(await _getToken([API_SCOPE])); }
  catch(e) {
    if (e && e.locked) return;
    console.warn('API token silent refresh failed, falling back to redirect:', e);
    // Redirect works on mobile (popup is blocked on iOS Safari)
    try {
      await msalInstance.acquireTokenRedirect({ scopes: [API_SCOPE], account: _account() });
    } catch(e2) { console.warn('API token redirect failed:', e2); }
  }
}

// ── Reactive auth-expiry handling ────────────────────────────────────────────
// The proactive refresh misses when a device sleeps and wakes with an expired token, so also react to
// any 401 from our API: try a silent refresh and show a banner, so nobody keeps typing into failing saves.
var _authBannerShown = false, _authRecovering = false;
function _showAuthExpiredBanner(){
  if(_authBannerShown) return; _authBannerShown = true;
  var bar = document.getElementById('authExpiredBar');
  if(!bar){
    bar = document.createElement('div');
    bar.id = 'authExpiredBar';
    bar.style.cssText = 'position:fixed;top:0;left:0;right:0;z-index:99999;background:#B91C1C;color:#fff;'+
      'font-size:13px;font-weight:600;text-align:center;padding:10px 14px;box-shadow:0 2px 8px rgba(0,0,0,.25);';
    bar.innerHTML = 'Your sign-in expired — a recent change may not have saved. '+
      '<a href="#" style="color:#fff;text-decoration:underline;" onclick="_reauthNow();return false;">Sign in again</a>';
    (document.body||document.documentElement).appendChild(bar);
  }
  bar.style.display = 'block';
}
function _hideAuthExpiredBanner(){ _authBannerShown = false; var b=document.getElementById('authExpiredBar'); if(b) b.style.display='none'; }
function _reauthNow(){
  try{ if(msalInstance){ msalInstance.acquireTokenRedirect({ scopes:[API_SCOPE], account:_account()||undefined }); return; } }
  catch(e){ console.warn('reauth redirect failed:', e); }
  try{ location.reload(); }catch(e2){}
}
// On a 401: show the banner and kick ONE silent refresh. Never auto-redirect (it would yank a worker
// mid-edit); the banner's link does that on demand.
function _onApiAuthFail(){
  _showAuthExpiredBanner();
  if(_authRecovering) return; _authRecovering = true;
  Promise.resolve().then(function(){
    if(!msalInstance || !_account()) return;
    return _getToken([API_SCOPE])
      .then(function(res){ if(res && res.accessToken) _apiToken = res.accessToken; })
      .catch(function(){ /* leave the banner up; the worker must click Sign in again */ });
  }).catch(function(){}).then(function(){ _authRecovering = false; });
}
// One-time fetch wrapper: watch ONLY our API responses. On 401 → surface auth expiry; on any OK
// response → clear a stale banner. Everything is passed through untouched (the body is never read).
(function installApiAuthWatch(){
  if(typeof window==='undefined' || window.__apiAuthWatch) return;
  var _origFetch = window.fetch;
  if(typeof _origFetch !== 'function') return; // jsdom test env has no fetch — no-op there
  window.__apiAuthWatch = true;
  window.fetch = function(input, init){
    var p = _origFetch.apply(this, arguments);
    try{
      var url = (typeof input === 'string') ? input : (input && input.url) || '';
      if(url && typeof API_BASE === 'string' && API_BASE && url.indexOf(API_BASE) === 0){
        p.then(function(resp){
          if(!resp) return;
          if(resp.status === 401) _onApiAuthFail();
          else if(resp.ok && _authBannerShown) _hideAuthExpiredBanner();
        }, function(){});
      }
    }catch(e){}
    return p;
  };
})();

// Business data (clients, invoices, rosters, tasks, logs) lives only in this page's memory; the server
// is the real copy. Same calls as localStorage, so every reader still gets its own parsed copy.
// Preferences (column widths, page sizes, state rate) stay in localStorage. see DECISIONS.md#memory-store
var BIZ_KEY = /^lhca_(profiles|clients|client_notes|note_drafts|caregivers|caseworkers|supervisors|signatures|sig|todos|id_map|activity|audit|email_audit|autogen_undo|draft_.*)$/;
var _store = (function () {
  var m = Object.create(null);
  return {
    getItem: function (k) { return k in m ? m[k] : null; },
    setItem: function (k, v) { m[k] = String(v); },
    removeItem: function (k) { delete m[k]; },
    keys: function () { return Object.keys(m); },
    clear: function () { m = Object.create(null); },
  };
})();
// Older versions kept business data in localStorage; remove any copy a crash or force-quit left behind.
try { Object.keys(localStorage).filter(function (k) { return BIZ_KEY.test(k); })
  .forEach(function (k) { localStorage.removeItem(k); }); } catch (e) {}

// ── Shared API request (ENGINEERING-RULES.md #14, #20) ───────────────────────
// New server calls go through here: sign-in token, a timeout, and a sign-out check, so a reply that lands
// after sign-out is dropped. Never throws. Resolves {ok, status, data, error, conflict, network, timedOut, stale}.
var API_TIMEOUT_MS = 20000;
function apiRequest(method, path, body, opts){
  opts = opts || {};
  var gen = _authGen;
  var ctl = (typeof AbortController === 'function') ? new AbortController() : null;
  var timer = ctl ? setTimeout(function(){ ctl.abort(); }, opts.timeout || API_TIMEOUT_MS) : null;
  var init = { method: method, headers: apiHeaders() };
  if (body !== undefined) init.body = JSON.stringify(body);
  if (ctl) init.signal = ctl.signal;
  var done = function(res){ if (timer) clearTimeout(timer); return res; };
  var p;
  try { p = fetch(API_BASE + path, init); } catch (e) { p = Promise.reject(e); }
  return Promise.resolve(p).then(function(r){
    return (typeof r.text === 'function' ? r.text() : Promise.resolve('')).then(function(t){
      var data = null; try { data = t ? JSON.parse(t) : null; } catch (e) {}
      if (gen !== _authGen) return done({ ok: false, status: r.status, stale: true, error: 'signed out' });
      return done({ ok: r.ok, status: r.status, data: data, conflict: r.status === 409,
        error: r.ok ? null : ((data && data.error) || ('HTTP ' + r.status)) });
    });
  }, function(e){
    var to = !!(e && e.name === 'AbortError');
    return done({ ok: false, status: 0, network: true, timedOut: to, stale: gen !== _authGen,
      error: to ? 'the server did not answer in time' : 'network error' });
  });
}

// ── Invoice sends: claim → send → record (ENGINEERING-RULES.md #13) ───────────
// An email can't be unsent: the server records each attempt before Outlook sends and the outcome after
// (sent, failed = safe to retry, uncertain = never auto-retried; settled on the Billing page).
var SEND_STALE_MINUTES = 15;
var SEND_RECORD_RETRY_MS = 1500;   // back-off between attempts to record an outcome   // matches the backend: a claim that never reported back is treated as uncertain
function _newAttemptId(){
  var b = new Uint8Array(12);
  try { crypto.getRandomValues(b); } catch (e) { for (var i = 0; i < b.length; i++) b[i] = Math.floor(Math.random() * 256); }
  return 'a' + Array.prototype.map.call(b, function(x){ return ('0' + x.toString(16)).slice(-2); }).join('');
}
// items: what each PDF was made from (_sendPin). The server refuses the claim if any of it changed since.
function _sendPin(inv, prof){
  return { id: inv && inv.dbId, version: (inv && inv.rowVersion) || '', client_version: (prof && prof._rowVersion) || '' };
}
async function claimInvoiceSend(items, recipient, resend, cc){
  var attempt = _newAttemptId();
  var body = { invoices: items, invoice_ids: items.map(function(x){ return x.id; }), attempt_id: attempt, recipient: recipient || '', resend: !!resend };
  if (cc != null) body.cc = cc;   // the supervisor's copy; the server checks it is still theirs
  var r = await apiRequest('POST', '/invoices/send-claim', body);
  // Same attempt id, so asking again after a lost answer is safe: the server hands back its own claim.
  if (r.network && !r.stale) r = await apiRequest('POST', '/invoices/send-claim', body);
  if (r.ok) {
    var ids = {}; items.forEach(function(x){ ids[x.id] = 1; });
    var all = getClients();   // so an unconfirmed send can say where it went
    Object.keys(all).forEach(function(k){ ((all[k] && all[k].invoices) || []).forEach(function(iv){ if (iv && ids[iv.dbId]) iv.sendRecipient = recipient || ''; }); });
    saveClients(all);
    return { ok: true, attemptId: attempt };
  }
  return { ok: false, status: r.status, conflict: !!r.conflict, network: !!r.network,
    rows: (r.data && r.data.invoices) || [], error: r.error, attemptId: attempt };
}
// Returns the server's updated rows, or null when the outcome could not be recorded.
async function recordInvoiceSend(attemptId, outcome, errText){
  for (var i = 0; i < 3; i++){
    var r = await apiRequest('POST', '/invoices/send-result',
      { attempt_id: attemptId, outcome: outcome, error: String(errText || '').slice(0, 400) });
    if (r.ok) return (r.data && r.data.updated) || [];
    if (r.stale || (r.status && r.status < 500 && r.status !== 429)) break;
    await new Promise(function(res){ setTimeout(res, SEND_RECORD_RETRY_MS * (i + 1)); });
  }
  return null;
}
// What Microsoft's answer means for this email.
function mailOutcome(result){ return result && result.ok ? 'sent' : (result && result.uncertain ? 'uncertain' : 'failed'); }
// The browser copy takes the server's answer (ENGINEERING-RULES.md #1).
function applyInvoiceSendRows(rows){
  if (!rows || !rows.length) return;
  var byId = {}; rows.forEach(function(r){ if (r && r.id != null) byId[r.id] = r; });
  var p = getClients();   // every client: a hidden namesake's invoices too
  Object.keys(p).forEach(function(n){
    ((p[n] && p[n].invoices) || []).forEach(function(inv){
      var r = inv && inv.dbId != null && byId[inv.dbId]; if (!r) return;
      if (r.status) inv.status = r.status;
      inv.sendState = r.send_state || '';
      if (r.row_version) inv.rowVersion = r.row_version;
      inv._synced = _invoiceSig(inv);
    });
  });
  saveClients(p);
}
// True when an invoice's last send is unconfirmed and needs the owner to check Outlook.
function invoiceSendNeedsCheck(inv){
  if (!inv) return false;
  if (inv.sendState === 'uncertain') return true;
  if (inv.sendState !== 'sending') return false;
  var t = inv.sendClaimedAt ? Date.parse(inv.sendClaimedAt) : NaN;
  return !isNaN(t) && (Date.now() - t) > SEND_STALE_MINUTES * 60000;
}
// Why a claim was refused, one line per invoice, by client name.
function claimRefusalText(claim, nameById){
  if (!claim.conflict) return 'The server could not reserve the invoice' + (claim.network ? ' (no connection).' : ': ' + (claim.error || 'unknown error') + '.');
  var lines = (claim.rows || []).map(function(r){
    var who = (nameById && nameById[r.id]) || ('Invoice #' + r.id);
    if (r.status === 'paid') return who + ': already paid';
    if (r.send_state === 'uncertain' || (r.send_state === 'sending' && r.stale)) return who + ': the last send was never confirmed. Check Outlook’s Sent Items, then settle it on the Billing page.';
    if (r.send_state === 'sending') return who + ': being sent right now (another tab or device)';
    if (r.status === 'submitted' || r.send_state === 'sent') return who + ': already sent';
    return who + ': the invoice, the client or the caseworker’s email changed after the PDF was made. Reload, check it, then send again.';
  }).filter(Boolean);
  return lines.length ? lines.join('\n') : 'These invoices changed on the server. Reload and try again.';
}
// Live-format an SSN input as the user types: digits only, capped at 9, auto-dashed
// to XXX-XX-XXXX. Wired to oninput on every SSN field.
function formatSSN(el){
  if(!el)return;
  var d=(el.value||'').replace(/\D/g,'').slice(0,9);
  if(d.length>5) el.value=d.slice(0,3)+'-'+d.slice(3,5)+'-'+d.slice(5);
  else if(d.length>3) el.value=d.slice(0,3)+'-'+d.slice(3);
  else el.value=d;
  if(el.hasAttribute&&el.hasAttribute('data-ff-edited'))el.setAttribute('data-ff-edited',el.value);   // still what the user typed
}
// All nine digits or none: a partial number would replace the full one on file.
function ffParseSsn(raw){
  var s=String(raw==null?'':raw).trim(), d=s.replace(/\D/g,'');
  if(!s||d.length===9)return {ok:true,value:s};
  return {ok:false,value:s,msg:'Enter all 9 digits, or clear this to keep the number on file.'};
}
// DB2: keep a money field numeric — digits + a single decimal point, max 2 decimals.
// So "$27/hr" or "twenty" can't be typed into pay_rate. Wired to oninput on rate fields.
function formatRate(el){
  if(!el)return;
  var v=(el.value||'').replace(/[^0-9.]/g,'');
  var parts=v.split('.');
  el.value=parts[0]+(parts.length>1 ? '.'+parts.slice(1).join('').slice(0,2) : '');
}
// ── Shared field behaviour (FF) ──────────────────────────────
// One set of rules for phone, email, ZIP, money, date and name fields (FF_FIELDS or data-ff). Only a
// value the user typed is reformatted or can block a save; legacy values are never rewritten.
var FF_FIELDS={
  phone:['nc-phone','nc-hphone','ei-phone','ei-home-phone','cg-phone','cgi-phone','cw-phone','cwi-phone','cw-fax','cwi-fax','sup-phone','supd-phone','ag-phone','qc-phone'],
  email:['nc-cemail','ei-cemail','cg-email','cgi-email','qc-email'],
  govEmail:['cw-email','cwi-email','sup-email','supd-email'],
  ssn:['nc-ssn','ei-ssn','cg-ssn','cgi-ssn'],
  zip:['nc-zip','ei-zip','cg-zip','cgi-zip','cw-zip','cwi-zip','ag-zip'],
  money:['nc-rate','ei-rate','cg-pay','cgi-pay'],
  dob:['nc-dob','ei-dob','cg-dob','cgi-dob'],
  name:['nc-first','nc-middle','nc-last','nc-nickname','ei-first','ei-middle','ei-last','ei-nickname',
    'cg-first','cg-middle','cg-last','cg-nickname','cgi-first','cgi-middle','cgi-last','cgi-nickname',
    'cw-first-name','cw-middle-name','cw-last-name','cw-nickname','cwi-first','cwi-middle','cwi-last'],
  text:['nc-street','ei-street','cg-street','cgi-street','cw-street','cwi-street','ag-address',
    'nc-city','ei-city','cg-city','cgi-city','cw-city','cwi-city','ag-city']
};
// Caseworker email fields → the org selector that decides whether @michigan.gov may be added.
var FF_GOV_ORG={'cw-email':'cw-org','cwi-email':'cwi-org'};
var _FF_BY_ID={};
Object.keys(FF_FIELDS).forEach(function(t){FF_FIELDS[t].forEach(function(id){_FF_BY_ID[id]=t;});});
function _ffType(el){
  if(!el||el.tagName!=='INPUT')return '';
  return (el.getAttribute&&el.getAttribute('data-ff'))||_FF_BY_ID[el.id]||'';
}

// Parsers: raw text → {ok, value, msg?, suggestion?}. Pure, so they are unit-tested directly.
function ffParsePhone(raw){
  var orig=String(raw==null?'':raw).trim(), s=orig;
  if(!s)return {ok:true,value:''};
  var ext='', m=s.match(/\s*(?:ext\.?|extension|x|#)\s*(\d{1,6})\s*$/i);
  if(m){ext=m[1];s=s.slice(0,m.index);}
  var d=s.replace(/\D/g,'');
  // Non-US numbers (+ and a country code other than 1) are kept exactly as typed.
  if(/^\+/.test(s)&&d.charAt(0)!=='1')return {ok:true,value:orig,intl:true};
  if(d.length===11&&d.charAt(0)==='1')d=d.slice(1);
  if(d.length!==10)return {ok:false,value:orig,msg:'Enter a 10-digit phone number, like (586) 555-0123.'};
  return {ok:true,value:'('+d.slice(0,3)+') '+d.slice(3,6)+'-'+d.slice(6)+(ext?' ext. '+ext:''),digits:d,ext:ext};
}
// Display-only: format a stored phone if it parses as US, otherwise show it untouched.
function fmtPhone(v){var r=ffParsePhone(v);return r.ok&&r.digits?r.value:String(v==null?'':v);}
// Phone search ignores punctuation and a leading +1: "586555" finds (586) 555-0123.
function _phoneMatch(phone,q){var qd=phoneDigits(q);return qd.length>=3&&!/[a-z]/i.test(q)&&phoneDigits(phone).indexOf(qd)>=0;}
function phoneDigits(v){var d=String(v==null?'':v).replace(/\D/g,'');return d.length===11&&d.charAt(0)==='1'?d.slice(1):d;}

var FF_EMAIL_DOMAINS=['gmail.com','yahoo.com','hotmail.com','outlook.com','aol.com','icloud.com','live.com',
  'msn.com','comcast.net','att.net','sbcglobal.net','ymail.com','me.com','mail.com','gmx.com','protonmail.com',
  'michigan.gov','mybellcare.com','libertybellhealth.com','example.com'];
function _ffLev(a,b){
  if(Math.abs(a.length-b.length)>2)return 9;
  var prev=[],i,j;
  for(j=0;j<=b.length;j++)prev[j]=j;
  for(i=1;i<=a.length;i++){
    var cur=[i];
    for(j=1;j<=b.length;j++)cur[j]=Math.min(prev[j]+1,cur[j-1]+1,prev[j-1]+(a[i-1]===b[j-1]?0:1));
    prev=cur;
  }
  return prev[b.length];
}
function ffParseEmail(raw){
  var s=String(raw==null?'':raw).trim();
  if(!s)return {ok:true,value:''};
  if(!/^[^\s@]+@[^\s@]+\.[^\s@.]{2,}$/.test(s))return {ok:false,value:s,msg:'Enter a full email address, like name@example.com.'};
  var at=s.lastIndexOf('@'), local=s.slice(0,at), dom=s.slice(at+1).toLowerCase(), sug='';
  if(FF_EMAIL_DOMAINS.indexOf(dom)<0&&dom.length>=6){
    var best=3;
    FF_EMAIL_DOMAINS.forEach(function(k){var dd=_ffLev(dom,k);if(dd<best){best=dd;sug=k;}});
  }
  return {ok:true,value:local+'@'+dom,suggestion:sug?local+'@'+sug:''};
}
function ffParseZip(raw){
  var s=String(raw==null?'':raw).trim();
  if(!s)return {ok:true,value:''};
  if(/^\d{5}$/.test(s))return {ok:true,value:s,zip5:s};
  var c=s.replace(/\s/g,'');
  if(/^\d{5}-?\d{4}$/.test(c)){var d=c.replace('-','');return {ok:true,value:d.slice(0,5)+'-'+d.slice(5),zip5:d.slice(0,5)};}
  return {ok:false,value:s,msg:'Enter a 5-digit ZIP code (ZIP+4 is fine too).'};
}
// Money stays a string: pad to two decimals without passing through a float.
function ffParseMoney(raw){
  var s=String(raw==null?'':raw).trim().replace(/[$,\s]/g,'');
  if(!s)return {ok:true,value:''};
  if(!/^\d*(\.\d{0,2})?$/.test(s)||s==='.')return {ok:false,value:s,msg:'Enter an amount like 27.00.'};
  var p=s.split('.'), whole=(p[0]||'0').replace(/^0+(?=\d)/,''), cents=((p[1]||'')+'00').slice(0,2);
  return {ok:true,value:whole+'.'+cents};
}
function _ffTodayYmd(){var d=new Date();return d.getFullYear()+'-'+('0'+(d.getMonth()+1)).slice(-2)+'-'+('0'+d.getDate()).slice(-2);}
function ffParseDob(raw,today){
  var s=String(raw==null?'':raw).trim();
  if(!s)return {ok:true,value:''};
  if(!/^\d{4}-\d{2}-\d{2}$/.test(s))return {ok:false,value:s,msg:'Enter a valid date.'};
  if(s>(today||_ffTodayYmd()))return {ok:false,value:s,msg:'Date of birth can’t be in the future.'};
  if(s<'1900-01-01')return {ok:false,value:s,msg:'Check the year — that date is before 1900.'};
  return {ok:true,value:s};
}
function _ffSquash(s){return String(s==null?'':s).replace(/\s+/g,' ').trim();}
// Names, streets and cities typed all in lowercase are capitalized automatically. Anything with a
// capital letter in it is taken as intentional (McDonald, DE LA CRUZ) and left alone.
function _ffCapWords(s){return s.replace(/(^|[\s\-'’])([a-z])/g,function(m,a,b){return a+b.toUpperCase();});}
function ffParseName(raw){
  var s=_ffSquash(raw);
  if(!s||s!==s.toLowerCase()||!/[a-z]/.test(s))return {ok:true,value:s};
  return {ok:true,value:_ffCapWords(s)};
}
// Street directions and PO stay upper case: "123 main st nw" → "123 Main St NW".
var FF_ADDR_UPPER={n:1,s:1,e:1,w:1,ne:1,nw:1,se:1,sw:1,po:1};
function ffParseText(raw){
  var s=_ffSquash(raw);
  if(!s||s!==s.toLowerCase()||!/[a-z]/.test(s))return {ok:true,value:s};
  return {ok:true,value:_ffCapWords(s).replace(/\b([A-Za-z]{1,2})\b/g,function(w){return FF_ADDR_UPPER[w.toLowerCase()]?w.toUpperCase():w;})};
}
// MDHHS staff are allowed to type just the username. Only for a supervisor field, or a caseworker
// whose Organization is explicitly MDHHS — never guessed for carriers or unknown orgs.
function _ffGovAllowed(el){
  var orgId=FF_GOV_ORG[el.id];
  if(!orgId)return true;
  var org=document.getElementById(orgId);
  return !!org&&org.value==='MDHHS';
}
function _autoGovEmail(input){
  if(!input||!_ffGovAllowed(input))return;
  var v=(input.value||'').trim();
  if(v&&/^[A-Za-z0-9._-]+$/.test(v))input.value=v+'@michigan.gov';
}
function _ffParse(type,el){
  var v=el.value;
  switch(type){
    case 'phone':return ffParsePhone(v);
    case 'email':return ffParseEmail(v);
    case 'govEmail':_autoGovEmail(el);return ffParseEmail(el.value);
    case 'zip':return ffParseZip(v);
    case 'money':return ffParseMoney(v);
    case 'dob':return ffParseDob(v);
    case 'name':return ffParseName(v);
    case 'text':return ffParseText(v);
    case 'ssn':return (el.dataset&&el.dataset.fetched&&el.dataset.fetched===v)?{ok:true,value:v}:ffParseSsn(v);
  }
  return {ok:true,value:v};
}

// Inline message under a field. kind 'error' blocks a save; 'hint' offers a one-click fix.
function ffMsg(el,kind,text,action){
  if(!el||!el.parentNode)return;
  var id=el.id?el.id+'-ffmsg':'', box=id?document.getElementById(id):null;
  if(!text){
    if(box&&box.parentNode)box.parentNode.removeChild(box);
    if(kind!=='hint'||!el.classList.contains('ff-invalid')){el.classList.remove('ff-invalid');el.removeAttribute('aria-invalid');}
    return;
  }
  if(!box){
    box=document.createElement('div');
    if(id)box.id=id;
    el.parentNode.insertBefore(box,el.nextSibling);
    if(id)el.setAttribute('aria-describedby',id);
  }
  box.className='ff-msg ff-'+kind;
  box.setAttribute('role',kind==='error'?'alert':'status');
  box.textContent=text;
  if(action){
    var b=document.createElement('button');
    b.type='button';b.className='ff-fix';b.textContent=action.label;
    b.addEventListener('mousedown',function(e){e.preventDefault();});
    b.addEventListener('click',function(){action.run();ffMsg(el,'hint','');});
    box.appendChild(document.createTextNode(' '));box.appendChild(b);
  }
  if(kind==='error'){el.classList.add('ff-invalid');el.setAttribute('aria-invalid','true');}
}
function _ffSetValue(el,v){
  if(el.value===v)return;
  el.value=v;
  el.setAttribute('data-ff-edited',v);
  // Pages that track unsaved edits listen for input.
  try{el.dispatchEvent(new Event('input',{bubbles:true}));}catch(e){}
}
// Tidy, validate and show feedback for one field. Returns false when the value is invalid.
function ffApply(el){
  var type=_ffType(el);
  if(!type)return true;
  var r=_ffParse(type,el);
  if(!r.ok){ffMsg(el,'error',r.msg);return false;}
  _ffSetValue(el,r.value);
  ffMsg(el,'error','');
  if(r.suggestion){
    var sug=r.suggestion;
    ffMsg(el,'hint','Did you mean '+sug+'?',
      {label:'Use it',run:function(){_ffSetValue(el,sug);}});
  }
  return true;
}
// A field counts as edited only while it still holds what the user last typed, so a form reused
// for another record (values set by code) never inherits the previous record's edit state.
function _ffEdited(el){return el.hasAttribute('data-ff-edited')&&el.getAttribute('data-ff-edited')===el.value;}
// Run before a save: validates every edited field whose id starts with prefix (e.g. 'nc-').
// Focuses the first problem and returns false if anything is invalid.
function ffCheck(prefix,root){
  var els=(root||document).querySelectorAll('input[id^="'+prefix+'"]'), first=null;
  for(var i=0;i<els.length;i++){
    var el=els[i];
    // An SSN is checked however it got there (typed, or read from a card): a partial one replaces the full one.
    if(!_ffType(el)||!(_ffEdited(el)||(_ffType(el)==='ssn'&&_typedSecret(el))))continue;
    if(!ffApply(el)&&!first)first=el;
  }
  if(first){try{first.focus();if(first.scrollIntoView)first.scrollIntoView({block:'center'});}catch(e){}return false;}
  return true;
}
if(typeof document!=='undefined'&&document.addEventListener){
  document.addEventListener('input',function(e){
    var el=e.target;
    if(!_ffType(el))return;
    el.setAttribute('data-ff-edited',el.value);
    if(el.classList.contains('ff-invalid'))ffMsg(el,'error','');
  },true);
  document.addEventListener('focusout',function(e){
    var el=e.target;
    if(_ffType(el)&&_ffEdited(el))ffApply(el);
  },true);
}
// C4: one place for CLIENT status labels — 'inactive' displays as "In Progress"
// (onboarding, not yet billing). Keeps every client-status badge consistent.
function clientStatusLabel(s){ s=s||'active'; return s==='inactive' ? 'In Progress' : s.charAt(0).toUpperCase()+s.slice(1); }
// A small pill showing the client's program: "CHAMPS" (green) or the carrier name (blue) for
// managed-care. Self-contained inline styles so no CSS file change is needed. Absent = CHAMPS.
function _programBadge(prof){
  if(!prof)return '';
  var carrier=prof.program==='carrier';
  var label=carrier?(prof.carrier||'Managed Care'):'CHAMPS';
  var bg=carrier?'#FDFDEF':'#F1F1F1', fg=carrier?'#55232C':'#444444';
  return '<span style="display:inline-block;font-size:10px;font-weight:700;padding:1px 7px;border-radius:10px;background:'+bg+';color:'+fg+';vertical-align:middle;">'+esc(label)+'</span>';
}
// Caseworker Org pill: MDHHS (neutral) vs a managed-care carrier (brand). Empty org → no badge.
function _cwOrgBadge(cw){
  var org=(cw&&cw.org||'').trim();
  if(!org)return '';
  var isMdhhs=/mdhhs/i.test(org);
  var bg=isMdhhs?'#F1F1F1':'#FDFDEF', fg=isMdhhs?'#444444':'#55232C';
  return '<span style="display:inline-block;font-size:10px;font-weight:700;padding:1px 7px;border-radius:10px;background:'+bg+';color:'+fg+';vertical-align:middle;">'+esc(org)+'</span>';
}

//  NAVIGATION
function showPage(p){
  document.querySelectorAll('.page').forEach(function(el){el.classList.remove('active');});
  document.getElementById('page-'+p).classList.add('active');
  ['sb-dashboard','sb-home','sb-caregivers','sb-settings','sb-tasks','sb-reports','sb-caseworkers','sb-forms','sb-billing'].forEach(function(id){
    var el=document.getElementById(id);if(el)el.classList.remove('active');
  });
  var map={'dashboard':'sb-dashboard','home':'sb-home','caregivers':'sb-caregivers','settings':'sb-settings','tasks':'sb-tasks','reports':'sb-reports','caseworkers':'sb-caseworkers','forms':'sb-forms','form-fill':'sb-forms','billing':'sb-billing'};
  if(map[p]){var el=document.getElementById(map[p]);if(el)el.classList.add('active');}
  var db=document.getElementById('draftBadge');if(db)db.style.display='none';
}
function bc(crumbs){
  var el=document.getElementById('breadcrumb');el.innerHTML='';
  crumbs.forEach(function(c,i){
    if(i>0){var s=document.createElement('span');s.className='tb-sep';s.textContent='›';el.appendChild(s);}
    var s=document.createElement('span');
    if(i<crumbs.length-1){s.className='tb-crumb';s.textContent=c.l;s.onclick=c.fn;}
    else{s.className='tb-active';s.textContent=c.l;}
    el.appendChild(s);
  });
}
// The client whose forms are on the client page. Search, Billing or Back can open someone else while an
// edit is unsaved, so leaving is settled BEFORE the open client changes.
var _paneRef=null;
function _paneIsFor(ref){
  if(!_paneRef||ref==null)return false;
  var a=_recOf(_paneRef); return _paneRef===ref||(!!a&&a===_recOf(ref));
}
// True when it is fine to go to nextRef (null: a page that is not a client). Otherwise asks, and runs
// go() only if the user discards the edit.
function _leaveEditsOk(nextRef,go){
  if(!unsavedChanges||!_paneRef||_paneIsFor(nextRef))return true;
  if(!_recOf(_paneRef)){ unsavedChanges=false; return true; }   // that client is gone: nothing left to save
  var owner=_paneRef;
  showConfirm('You have unsaved changes to '+_nameOfRef(owner)+'. Leave without saving them?',function(){
    unsavedChanges=false; _paneRef=null; go();
  },{title:'Unsaved Changes',okText:'Discard & Leave',cancelText:'Stay',danger:true,onCancel:function(){
    // The address may already name the other page; put this client's back.
    var pg=document.getElementById('page-detail');
    if(pg&&pg.classList.contains('active')&&_isCurClient(owner))try{history.replaceState(null,'',buildClientUrl(owner));}catch(e){}
  }});
  return false;
}
function navHome(){if(!_leaveEditsOk(null,navHome))return;showPage('home');bc([{l:'Clients'}]);document.getElementById('topbarActions').innerHTML='';unsavedChanges=false;renderClientTable();updateStats();renderSidebarClients();if(typeof revalidate==='function')revalidate();}

//  HASH ROUTER — #/client/<id>, #/caregiver/<id>, #/caseworker/<id>, #/forms, #/tasks, #/settings…
// Clients route by dbId so the patient NAME never lands in the URL (name only before a save).
// ref: a client's key (or, from older callers, its name).
function buildClientUrl(name){
  var _p=_recOf(name), id=(_p&&_p._dbId)||_clientIdFor(name);
  return '#/client/'+encodeURIComponent(id!=null&&id!==''?id:(_nameOfRef(name)||name));
}
function buildCaregiverUrl(id){return '#/caregiver/'+encodeURIComponent(id);}
function buildCaseworkerUrl(id){return '#/caseworker/'+encodeURIComponent(id);}

function routeFromHash(){
  if(!window.location.hash){if(typeof navDashboard==='function')navDashboard();return;}
  var hash=(window.location.hash||'').replace(/^#\/?/, '');
  if(!hash){if(typeof navHome==='function')navHome();return;}
  var parts=hash.split('/').map(decodeURIComponent);
  var route=parts[0];
  try{
    if(route==='client'&&parts[1]){
      var seg=parts[1], nm=seg;
      // seg is an opaque dbId (all digits) → resolve back to the client name. A non-numeric
      // seg is a legacy #/client/<name> link (old bookmark / open tab) — use it as-is.
      if(/^\d+$/.test(seg)){
        nm=null; var _cv=getClients();
        for(var ck in _cv){ if(_cv[ck]&&String(_cv[ck]._dbId)===seg){ openClient(ck,parts[2]||null); return; } }
        if(!nm){ if(typeof navHome==='function')navHome(); return; }
      }
      if(typeof navDetail==='function')navDetail(nm,parts[2]||null);
    } else if(route==='caregiver'&&parts[1]){
      if(typeof navCaregivers==='function')navCaregivers();
      setTimeout(function(){if(typeof openCgDetail==='function')openCgDetail(parts[1]);},80);
    } else if(route==='caseworker'&&parts[1]){
      if(typeof navCaseworkers==='function')navCaseworkers();
      setTimeout(function(){if(typeof openCwDetail==='function')openCwDetail(parts[1]);},80);
    } else if(route==='caregivers'){if(typeof navCaregivers==='function')navCaregivers();}
    else if(route==='caseworkers'){if(typeof navCaseworkers==='function')navCaseworkers();}
    else if(route==='forms'){if(typeof navForms==='function')navForms();}
    else if(route==='home'){if(typeof navDashboard==='function')navDashboard();}
    else if(route==='tasks'){if(typeof navTasks==='function')navTasks();}
    else if(route==='reports'){if(typeof navReports==='function')navReports();}
    else if(route==='billing'){if(typeof navBilling==='function')navBilling();}
    else if(route==='settings'){if(typeof navSettings==='function')navSettings();}
    else if(typeof navHome==='function')navHome();
  }catch(e){console.warn('Route error:',e);}
}
window.addEventListener('hashchange',routeFromHash);
// On a cold load the router runs before the roster downloads, so a deep link can't resolve yet. Re-run
// it when a roster loader finishes, but only while no detail is open.
function _restoreRouteAfterLoad(){
  var dp=document.getElementById('page-dashboard');
  if(dp&&dp.classList.contains('active')&&typeof renderDashboard==='function')renderDashboard();
  var h=window.location.hash||'';
  if(!h || h==='#/' || h==='#') return;
  var onDetail=(typeof activeProfileName!=='undefined'&&activeProfileName)
             ||(typeof activeCgId!=='undefined'&&activeCgId)
             ||(typeof activeCwId!=='undefined'&&activeCwId);
  if(onDetail) return;
  if(typeof routeFromHash==='function') routeFromHash();
}

// Nav click helper: re-renders even when the URL already matches (hashchange wouldn't fire).
// Cmd/Ctrl/Shift-click falls through so "open in new tab" works.
function navClick(e, targetHash, targetFn){
  if(e && (e.metaKey||e.ctrlKey||e.shiftKey||e.button===1))return true;
  if(e && typeof e.preventDefault==='function')e.preventDefault();
  var cur=window.location.hash||'';
  if(cur===targetHash){
    // Already on target, so force a re-render. Record links pass no targetFn, so re-run the router.
    if(typeof targetFn==='function')targetFn();
    else if(typeof routeFromHash==='function')routeFromHash();
  } else {
    // hashchange will fire and routeFromHash will call the appropriate nav function
    window.location.hash=targetHash;
  }
  return false;
}

//  MOBILE SIDEBAR — open via hamburger, close via backdrop tap or nav
function toggleMobileSidebar(){
  var sb=document.getElementById('sidebar');
  if(!sb)return;
  var opening=!sb.classList.contains('mobile-open');
  sb.classList.toggle('mobile-open');
  var existing=document.getElementById('sbBackdrop');
  if(opening){
    if(!existing){
      var bd=document.createElement('div');
      bd.id='sbBackdrop';
      bd.style.cssText='position:fixed;inset:0;background:rgba(0,0,0,0.35);z-index:999;cursor:pointer;';
      bd.addEventListener('click',closeMobileSidebar);
      document.body.appendChild(bd);
    }
  } else if(existing){
    existing.remove();
  }
}
function closeMobileSidebar(){
  var sb=document.getElementById('sidebar');
  if(sb)sb.classList.remove('mobile-open');
  var bd=document.getElementById('sbBackdrop');
  if(bd)bd.remove();
}
// Auto-close when any sidebar nav link or client row is tapped
document.addEventListener('click',function(e){
  var sb=document.getElementById('sidebar');
  if(!sb||!sb.classList.contains('mobile-open'))return;
  // If the tap landed inside the sidebar and on an <a> or .sb-btn, close it after navigation
  if(sb.contains(e.target)){
    var link=e.target.closest('a,.sb-btn');
    if(link)closeMobileSidebar();
  }
});

function navNewClient(){
  showPage('new-client');bc([{l:'Clients',fn:navHome},{l:'New Client'}]);document.getElementById('topbarActions').innerHTML='';
  ['nc-first','nc-middle','nc-last','nc-nickname','nc-program','nc-carrier','nc-member','nc-medicaid','nc-medicare','nc-rate','nc-dl','nc-ssn','nc-phone','nc-cemail','nc-street','nc-city','nc-state','nc-zip','nc-county','nc-start-date','nc-worker-search','nc-worker-val','nc-caregiver-search','nc-caregiver-val','nc-dob','nc-gender','nc-hphone','nc-lang','nc-auth-file'].forEach(function(id){var e=document.getElementById(id);if(e){e.value='';e.removeAttribute('data-ff-edited');e.classList.remove('ff-invalid');}});
  var st=document.getElementById('nc-status');if(st)st.value='inactive';
  var li=document.getElementById('nc-live-in');if(li)li.checked=false;
  var later=document.querySelector('input[name="nc-auth"][value="later"]');if(later)later.checked=true;
  _ensureLangList();
  if(typeof ncProgramToggle==='function')ncProgramToggle();   // re-hide carrier fields until a program is chosen
  _icStep=1;icRender();
  var drop=document.getElementById('nc-worker-drop');if(drop)drop.style.display='none';
  var cgDrop=document.getElementById('nc-caregiver-drop');if(cgDrop)cgDrop.style.display='none';
}
// ref: the client's store key, or a name from older callers.
function navDetail(ref,tab){
  var _k=Object.prototype.hasOwnProperty.call(getClients(),ref)?ref:_clientKeyFor(ref);
  if(!_leaveEditsOk(_k||ref,function(){navDetail(ref,tab);}))return;
  var prof=_k?getClients()[_k]:null, name=_k?clientNameOf(_k):ref;
  aiTrack('ClientRecordOpened',{tab:tab||'info'});
  activeProfileName=name;_activeKey=_k||null;if(!prof)return;
  if(prof._dbId)_dashRemember('client','c'+prof._dbId);   // the id, never the name (this list is on disk)
  showPage('detail');
  var ini=name.split(' ').map(function(w){return w[0]||'';}).slice(0,2).join('').toUpperCase();
  document.getElementById('detailAvatar').textContent=ini;
  document.getElementById('detailName').textContent=name+(prof.nickname?' ('+prof.nickname+')':'');
  var st=prof.clientStatus||'active';
  document.getElementById('detailMeta').innerHTML=(prof.medicaidId?'Medicaid: '+esc(prof.medicaidId):'No Medicaid ID')+(prof.phone?' &nbsp;·&nbsp; '+esc(prof.phone):'')+
    ' &nbsp;<span class="cs-badge cs-'+cssToken(st)+'">'+esc(clientStatusLabel(st))+'</span>'+' &nbsp;'+_programBadge(prof);
  // Carrier (managed-care) clients aren't invoiced in the CRM — hide the + New Invoice action.
  var _nib=document.getElementById('detailNewInvoiceBtn'); if(_nib)_nib.style.display=isCarrierClient(prof)?'none':'';
  bc([{l:'Clients',fn:navHome},{l:name}]);
  document.getElementById('topbarActions').innerHTML='';
  switchTab(tab||'overview');renderSidebarClients();
}
// forPeriod: the month the page asked for; the dialog then creates that month, not the usual next one.
var _newInvFor=null;
function navInvoice(loadSpecific,forPeriod){
  _newInvFor=null; _invForm=null;
  if(!activeProfileName){showAlert('Select a client first.');return;}
  var prof=curClient();
  // Only Active clients are invoiced; In Progress (stored 'inactive'), Lost and Terminated never are,
  // matching every bulk surface.
  if(isCarrierClient(prof)){showAlert('This is a managed-care (carrier) client — billing goes through the carrier’s software, so invoices aren’t created here.');return;}
  if(!isInvoiceableStatus(prof)){showAlert('“'+activeProfileName+'” is '+((prof&&prof.clientStatus==='inactive')?'In Progress':(prof&&prof.clientStatus)||'not active')+', so they are not invoiced. Set the client Active first if service has started.',{title:'Not an invoiceable client'});return;}
  if(loadSpecific){
    showPage('invoice');
    document.getElementById('invClientTag').textContent=activeProfileName;
    document.getElementById('saveInvoiceBtn').style.display='inline-block';
    bc([{l:'Clients',fn:navHome},{l:activeProfileName,fn:function(){navDetail(_curRef());}},{l:'Invoice'}]);
    document.getElementById('topbarActions').innerHTML='';
    document.getElementById('dupWarning').style.display='none';
    applyFullInvoice(loadSpecific);
    syncBillingPeriodFields();
    _invFormFrom(_curRef(),(prof.invoices||[]).find(function(x){return x&&x.data===loadSpecific;}));
    return;
  }
  var invs=prof.invoices||[];
  var copyBtn=document.getElementById('copyLastInvBtn');
  var copyMeta=document.getElementById('copyLastInvMeta');
  if(invs.length){
    copyBtn.disabled=false;copyBtn.style.opacity='1';
    copyMeta.textContent='Copy tasks from: '+invs[0].billingPeriod+' ('+invs[0].savedAt.split(',')[0]+')';
  } else {
    copyBtn.disabled=true;copyBtn.style.opacity='0.45';
    copyMeta.textContent='No previous invoices for this client';
  }
  var want=_periodNorm(forPeriod); if(want)_newInvFor={key:_curRef(),period:want};
  var lbl=document.getElementById('newInvFor'); if(lbl)lbl.textContent=want?'For '+activeProfileName+', '+want:'';
  document.getElementById('newInvChoiceModal').classList.add('open');
}
function confirmNewInvoice(mode){
  var prof=curClient();
  // Only Active clients are invoiced; In Progress (stored 'inactive'), Lost and Terminated never are,
  // matching every bulk surface.
  if(isCarrierClient(prof)){showAlert('This is a managed-care (carrier) client — billing goes through the carrier’s software, so no invoice is created here.');return;}
  if(!isInvoiceableStatus(prof)){showAlert('“'+activeProfileName+'” is '+((prof&&prof.clientStatus==='inactive')?'In Progress':(prof&&prof.clientStatus)||'not active')+', so no invoice should be created. Set the client Active first if service has started.',{title:'Not an invoiceable client'});return;}
  document.getElementById('newInvChoiceModal').classList.remove('open');
  var want=(_newInvFor&&_newInvFor.key===_curRef())?_newInvFor.period:''; _newInvFor=null;
  var have=want&&_findInv(prof.invoices,want);
  if(have){ navInvoice(have.data); showToast('An invoice for '+want+' already exists, so it was opened instead.',5000); return; }
  showPage('invoice');
  document.getElementById('invClientTag').textContent=activeProfileName;
  document.getElementById('saveInvoiceBtn').style.display='inline-block';
  bc([{l:'Clients',fn:navHome},{l:activeProfileName,fn:function(){navDetail(_curRef());}},{l:'Invoice'}]);
  document.getElementById('topbarActions').innerHTML='';
  document.getElementById('dupWarning').style.display='none';
  // Kill any stale draft (legacy cleanup — draft-autosave was removed)
  try{_store.removeItem('lhca_draft_'+activeProfileName);}catch(e){}
  if(mode==='copy'&&prof.invoices&&prof.invoices.length){
    // Copy tasks AND total hours from last invoice; auto-advance to next month
    var last=prof.invoices[0];
    applyFullInvoice(last.data);
    // Compute next month's billing period from the last invoice's period
    var nextBP='';
    var lastBP=last.billingPeriod||'';
    var bpParts=lastBP.split('/');
    if(bpParts.length===2&&bpParts[1].length===4){
      var lm=parseInt(bpParts[0]),ly=parseInt(bpParts[1]);
      if(!isNaN(lm)&&!isNaN(ly)){
        lm++;if(lm>12){lm=1;ly++;}
        nextBP=String(lm).padStart(2,'0')+'/'+ly;
      }
    }
    if(want)nextBP=want;
    // A new invoice is for the client as they are now, not the ID printed last month.
    if(prof.medicaidId)document.getElementById('medicaidId').value=prof.medicaidId;
    // A new invoice for a new period bills the CURRENT state rate: re-stamp the rate applyFullInvoice
    // restored from the copied invoice, as copyMonth() does.
    var _hrNew=document.getElementById('hourlyRate'); if(_hrNew)_hrNew.value=stateRate();
    document.getElementById('billingPeriod').value=nextBP;
    document.getElementById('billingPeriod2').value=nextBP;
    var T=today();
    document.getElementById('dateSubmitted').value=T;
    document.getElementById('sigDate1').value=T;
    document.getElementById('sigDate2').value=T;
    // Rebuild grid for the new month BEFORE applying states (so day count matches)
    if(nextBP){
      var partsNew=nextBP.split('/');
      var savedStates=captureStates();
      rebuild(daysIn(partsNew[0],partsNew[1]));
      applyStates(savedStates);
      checkDuplicatePeriod(nextBP);
    }
    // Keep hours fields populated from last invoice (do NOT clear them)
  } else {
    loadProfileIntoForm(prof);
    // Default billing period to the previous month (invoices are billed in arrears)
    // instead of leaving it blank — saves re-typing MM/YYYY every cycle.
    var _pm=new Date();_pm=new Date(_pm.getFullYear(),_pm.getMonth()-1,1);
    var _mm=String(_pm.getMonth()+1).padStart(2,'0'),_yy=String(_pm.getFullYear());
    if(want){_mm=want.slice(0,2);_yy=want.slice(3);}
    var _defBP=_mm+'/'+_yy;
    document.getElementById('billingPeriod').value=_defBP;
    document.getElementById('billingPeriod2').value=_defBP;
    var T=today();
    document.getElementById('dateSubmitted').value=T;
    document.getElementById('sigDate1').value=T;
    document.getElementById('sigDate2').value=T;
    ['svcHH','svcMM','cplxHH','cplxMM','p1HH','p1MM','grandHH','grandMM'].forEach(function(id){var e=document.getElementById(id);if(e)e.value='';});
    rebuild(daysIn(_mm,_yy));
    checkDuplicatePeriod(_defBP);
    resetSigArea(1);resetSigArea(2);
  }
}
function loadInvFromHistory(idx){
  // Open invoice as a file — no confirmation needed
  var inv=_histInv(idx);
  if(!inv)return;
  navInvoice(inv.data);
}
function navCaregivers(){
  showPage('caregivers');bc([{l:'Caregivers'}]);document.getElementById('topbarActions').innerHTML='';
  hideCgForm();
  document.getElementById('cgDetailView').style.display='none';
  document.getElementById('cgGridView').style.display='';
  activeCgId=null;
  renderCaregiverGrid();
  // Cold cache (nothing stored yet): fetch directly, bypassing the 30s revalidate throttle.
  if(typeof spToken!=='undefined'&&spToken&&Object.keys(getCaregivers()).length===0&&typeof loadCaregiversAPI==='function')loadCaregiversAPI();
  if(typeof revalidate==='function')revalidate();
}
function navSettings(){showPage('settings');bc([{l:'Settings'}]);document.getElementById('topbarActions').innerHTML='';renderSigSettings();updateSettingsAuth();renderEmailAuditTable();if(typeof loadSigningTemplates==='function')loadSigningTemplates();if(typeof revalidate==='function')revalidate();var sr=document.getElementById('stateRateInput');if(sr){sr.value=stateRate();sr.disabled=!isInvoiceAdmin();sr.title=sr.disabled?'Only the account owner can change this':'';}var srs=document.getElementById('stateRateStatus');if(srs){if(stateRateIsDefault()){srs.style.color='#8a6d3b';srs.textContent='⚠ Not saved — invoices are using the built-in default $'+STATE_RATE_DEFAULT+'/hr. Press Save to confirm it.';}else{srs.style.color='#166534';srs.textContent='';}}if(typeof renderAgencySettings==='function')renderAgencySettings();}
function navTasks(){showPage('tasks');bc([{l:'Tasks'}]);document.getElementById('topbarActions').innerHTML='';populateTodoClientSelect();renderTodos();if(typeof revalidate==='function')revalidate();}
function navReports(){showPage('reports');bc([{l:'Reports'}]);document.getElementById('topbarActions').innerHTML='';renderReports();}

//  SIDEBAR
function toggleSidebar(){document.getElementById('sidebar').classList.toggle('collapsed');}
// Sidebar: the last few records opened (clients, caregivers, caseworkers). The full client list
// lives on the Clients page and in the top-bar search.
function renderSidebarClients(){
  var list=document.getElementById('sbClientList'); if(!list)return;
  var items=(typeof _dashRecent==='function')?_dashRecent().slice(0,5):[];
  if(!items.length){list.innerHTML='<div class="sb-empty">Records you open show up here.</div>';return;}
  list.innerHTML=items.map(function(r){
    var ini=String(r.label).split(' ').map(function(w){return w[0]||'';}).slice(0,2).join('').toUpperCase();
    var act=(r.kind==='Client'&&r.key&&r.key===_activeKey)?' active':'';
    return '<a class="sb-client-row'+act+'" href="'+esc(r.href)+'"><div class="sb-avatar">'+esc(ini)+'</div>'+
      '<div class="sb-client-info"><div class="sb-client-name">'+esc(r.label)+'</div><div class="sb-client-meta">'+esc(r.kind)+'</div></div></a>';
  }).join('');
}

//  HOME
function updateStats(){
  var p=getClients(),keys=Object.keys(p),ti=0,outstanding=0;
  var activeKeys=keys.filter(function(k){return !p[k].clientStatus||p[k].clientStatus==='active';});
  // Only count outstanding invoices for ACTIVE clients (terminated/inactive/lost shouldn't appear in dashboard alerts)
  keys.forEach(function(k){
    var invs=(p[k].invoices)||[];ti+=invs.length;
    var st=p[k].clientStatus||'active';
    if(st!=='active')return;
    invs.forEach(function(inv){if(!inv.status||inv.status==='draft'||inv.status==='submitted')outstanding++;});
  });
  var s=document.getElementById('statTotal');if(s)s.textContent=activeKeys.length;
  var si=document.getElementById('statInvoices');if(si)si.textContent=ti;
  var sc=document.getElementById('statCaregivers');if(sc)sc.textContent=Object.keys(getCaregivers()).length;
  var so=document.getElementById('statOutstanding');if(so)so.textContent=outstanding;
  var d=new Date();var sm=document.getElementById('statMonth');if(sm)sm.textContent=String(d.getMonth()+1).padStart(2,'0')+'/'+d.getFullYear();
  var sel=document.getElementById('filterCaregiver');
  if(sel){var cur=sel.value;sel.innerHTML='<option value="">All Caregivers</option>';var cgs=getCaregivers();Object.keys(cgs).forEach(function(id){var o=document.createElement('option');o.value=id;o.textContent=cgs[id].name;if(id===cur)o.selected=true;sel.appendChild(o);});}
  renderAttentionPanel();
  if(typeof renderUndoBanner==='function')renderUndoBanner();
}
// Returns true if the given billing period (MM/YYYY) is on or after the client's startDate
function clientWasActiveInPeriod(prof,period){
  if(!prof.startDate)return true; // no start date set — assume always active
  if(!period||period.length<7)return true;
  var pp=period.split('/');if(pp.length!==2)return true;
  var pYear=parseInt(pp[1]),pMonth=parseInt(pp[0]);
  // Period start = first day of that month
  var periodEnd=new Date(pYear,pMonth,0); // last day of period month
  var startD=new Date(prof.startDate);
  return periodEnd>=startD;
}
// Carrier clients bill through the carrier's own software — never a CRM invoice.
// see DECISIONS.md#carrier-clients
function isCarrierClient(prof){ return !!prof && prof.program==='carrier'; }
// Only an ACTIVE client is invoiced. ONE predicate on purpose — four surfaces had their own inline
// status tests and drifted. see DECISIONS.md#invoiceable-status
function isInvoiceableStatus(prof){ return ((prof&&prof.clientStatus)||'active')==='active'; }
function clientDueForInvoice(prof, period){
  return !!(prof && prof.startDate) && !isCarrierClient(prof) && isInvoiceableStatus(prof) &&
         clientWasActiveInPeriod(prof, period);
}
// ── Billing month ── always 'MM/YYYY'. '' when it is not a real month.
function _periodNorm(v){
  var m=/^\s*(\d{1,2})\s*\/\s*(\d{4})\s*$/.exec(String(v==null?'':v)); if(!m)return '';
  var mm=parseInt(m[1],10), yy=parseInt(m[2],10);
  return (mm<1||mm>12||yy<2000||yy>2099)?'':_padMin(mm)+'/'+yy;
}
function _periodNum(v){ var n=_periodNorm(v); return n?(+n.slice(3))*12+(+n.slice(0,2)):null; }
// '5/2026' and '05/2026' are one month.
function _samePeriod(a,b){ return a===b||(!!_periodNorm(a)&&_periodNorm(a)===_periodNorm(b)); }
// A client's invoice for a month: the exact spelling first, so an older '5/2026' row stays reachable.
function _findInv(list,period){
  list=list||[];
  return list.find(function(i){return i&&i.billingPeriod===period;})||
         list.find(function(i){return i&&_samePeriod(i.billingPeriod,period);})||null;
}
// ── Which approval covers a month ── a renewal keeps the one it replaced in authorization.prior.
// see DECISIONS.md#approval-by-month
function _authPeriodNum(a){ var d=_ymd(a&&a.effectiveDate); return d&&d.m>=1&&d.m<=12?d.y*12+d.m:null; }
function _effectivePeriod(a){ var d=_ymd(a&&a.effectiveDate); return d?_periodNorm(d.m+'/'+d.y):''; }
function _authHasHours(a){ return !!a&&a.hours!=null&&String(a.hours).trim()!==''&&!isNaN(parseFloat(a.hours)); }
function authForPeriod(prof,period){
  var a=prof&&prof.authorization; if(!a)return null;
  var want=_periodNum(period), cur=_authPeriodNum(a);
  if(want==null||cur==null||cur<=want)return a;   // undated: nothing says it doesn't cover the month
  return (a.prior||[]).filter(function(x){var n=_authPeriodNum(x);return n!=null&&n<=want;})
    .sort(function(x,y){return _authPeriodNum(y)-_authPeriodNum(x);})[0]||null;
}
// The approvals to keep once `next` replaces `prev`.
function _priorApprovals(prev,next){
  var n=_authPeriodNum(next); if(n==null)return (prev&&prev.prior)||[];
  var all=((prev&&prev.prior)||[]).slice();
  if(_authHasHours(prev)&&_authPeriodNum(prev)!=null)
    all.unshift({hours:prev.hours,minutes:prev.minutes,effectiveDate:prev.effectiveDate,rate:prev.rate,tasks:prev.tasks||[],formType:prev.formType||''});
  return all.filter(function(x){return _authPeriodNum(x)<n;}).slice(0,8);
}
// True when a client has a real DHS-1210 authorization on file (hours, tasks, or an effective date).
// A DHS-1210 is what officially makes you the client's agency, so it gates the Active status.
function hasAuthorization(prof){
  var a=prof&&prof.authorization; if(!a)return false;
  return a.hours!=null || (a.tasks && a.tasks.length>0) || !!a.effectiveDate;
}
// Stricter than hasAuthorization: requires approved HOURS, so the invoice has a real Total Time.
// see DECISIONS.md#authorization-gates
// With a period: the approval that covers that month.
function hasBillableAuthorization(prof,period){
  return _authHasHours(period?authForPeriod(prof,period):(prof&&prof.authorization));
}
function renderAttentionPanel(){
  var panel=document.getElementById('attentionPanel');if(!panel)return;
  var p=getClients(),items=[];
  var d=new Date();
  // Flag PREVIOUS month — current month is generated on the 1st of next month, so it's not "missing" yet
  var prev=new Date(d.getFullYear(),d.getMonth()-1,1);
  var prevPeriod=String(prev.getMonth()+1).padStart(2,'0')+'/'+prev.getFullYear();
  var active=Object.keys(p).filter(function(k){return !p[k].clientStatus||p[k].clientStatus==='active';});
  var missingPrev=active.filter(function(k){return clientDueForInvoice(p[k],prevPeriod) && !((p[k].invoices)||[]).some(function(i){return i&&_samePeriod(i.billingPeriod,prevPeriod);});});
  if(missingPrev.length){
    items.push({cls:'attn-warn',count:missingPrev.length,label:missingPrev.length+' active client'+(missingPrev.length>1?'s':'')+' missing invoice for '+prevPeriod,fn:'showMissingInvoicesModal(\''+prevPeriod+'\')'});
  }
  var stale=[];Object.keys(p).forEach(function(k){(p[k].invoices||[]).forEach(function(inv){if(inv.status==='submitted'){var age=(new Date()-new Date(inv.savedAt))/(1000*60*60*24);if(age>30)stale.push(1);}});});
  if(stale.length)items.push({cls:'attn-danger',count:stale.length,label:stale.length+' submitted invoice'+(stale.length>1?'s':'')+' pending 30+ days — follow up on payment',fn:'openAllInvoicesModal(\'outstanding\')'});
  var overdueTasks=getTodos().filter(function(t){return !t.done&&t.due&&_isOverdueYmd(t.due);});
  if(overdueTasks.length)items.push({cls:'attn-warn',count:overdueTasks.length,label:overdueTasks.length+' overdue task'+(overdueTasks.length>1?'s':''),fn:'navTasks()'});
  if(!items.length)items.push({cls:'attn-ok',count:'',label:'No items require attention today',fn:null});
  panel.innerHTML=items.map(function(it){
    // The handler sits in a double-quoted attribute, so escape double quotes or the attribute ends early
    // and the click silently does nothing.
    return '<div class="attn-item '+it.cls+'"'+(it.fn?' onclick="'+String(it.fn).replace(/"/g,'&quot;')+'"':'')+'>'+
      (it.count?'<span class="attn-count">'+it.count+'</span>':'')+
      '<span class="attn-label">'+it.label+'</span>'+(it.fn?'<span class="attn-arrow">→</span>':'')+
    '</div>';
  }).join('');
}
// ── Home dashboard ───────────────────────────────────────────
// Read-only: counts come from the roster and tasks already in memory, and every count opens the
// list behind it. MDHHS reassessments and carrier authorization end dates are kept apart.
function _dashYmd(offsetDays){
  var d=new Date(); d.setDate(d.getDate()+(offsetDays||0));
  return d.getFullYear()+'-'+('0'+(d.getMonth()+1)).slice(-2)+'-'+('0'+d.getDate()).slice(-2);
}
function dashboardData(today){
  today=today||_dashYmd(0);
  var t=new Date(today+'T12:00:00'); t.setDate(t.getDate()+30);
  var soon=t.getFullYear()+'-'+('0'+(t.getMonth()+1)).slice(-2)+'-'+('0'+t.getDate()).slice(-2);
  // Lists hold store keys: every client counts, a same-name pair as two.
  var p=getClients(), cgs=getCaregivers(), cwIds={};
  (getCaseworkers()||[]).forEach(function(c){cwIds[c.id]=1;});
  var d={active:[],champs:0,carrier:0,onboarding:[],reassessSoon:[],reassessOverdue:[],authSoon:[],
    authExpired:[],authMissing:[],noCaregiver:[],noCaseworker:[],renewals:[]};
  Object.keys(p).forEach(function(k){
    var c=p[k], st=c.clientStatus||'active';
    if(st==='inactive')d.onboarding.push(k);
    if(st!=='active')return;
    d.active.push(k);
    var carrier=isCarrierClient(c);
    if(carrier)d.carrier++; else d.champs++;
    if(!c.caregiverId||!cgs[c.caregiverId])d.noCaregiver.push(k);
    if(!(c.caseworkerId&&cwIds[c.caseworkerId])&&!String(c.worker||'').trim())d.noCaseworker.push(k);
    if(carrier){
      var ca=c.carrierAuth;
      if(!ca||!ca.startDate){d.authMissing.push(k);return;}
      if(!ca.endDate)return;
      if(ca.endDate<today)d.authExpired.push(k);
      else{ if(ca.endDate<=soon)d.authSoon.push(k); d.renewals.push({name:clientNameOf(k),key:k,date:ca.endDate,kind:'Authorization ends'}); }
    } else {
      if(!hasAuthorization(c)){d.authMissing.push(k);return;}
      var r=_mdyToYmd((c.authorization||{}).reassessDate||'');
      if(!r)return;
      if(r<today)d.reassessOverdue.push(k);
      else{ if(r<=soon)d.reassessSoon.push(k); d.renewals.push({name:clientNameOf(k),key:k,date:r,kind:'Reassessment'}); }
    }
  });
  d.renewals.sort(function(a,b){return a.date<b.date?-1:a.date>b.date?1:0;});
  var open=getTodos().filter(function(x){return !x.done;});
  d.tasksOverdue=open.filter(function(x){var u=String(x.due||'').slice(0,10);return u&&u<today;});
  d.tasksToday=open.filter(function(x){return String(x.due||'').slice(0,10)===today;});
  return d;
}
var _DASH_LISTS={
  active:'Active clients', onboarding:'In Progress (onboarding)', reassessSoon:'MDHHS reassessment due in 30 days',
  reassessOverdue:'MDHHS reassessment overdue', authSoon:'Carrier authorization ending in 30 days',
  authExpired:'Carrier authorization expired', authMissing:'Active, no authorization on file',
  noCaregiver:'Active, no caregiver assigned', noCaseworker:'Active, no caseworker or coordinator',
  renewSoon:'Renewal due in 30 days (MDHHS reassessment or carrier authorization)'
};
var _dashLast=null;
function dashOpen(key){
  if(key==='tasks'){_taskView.tab='today';navTasks();return;}
  var d=_dashLast||dashboardData();
  navClientsPreset(_DASH_LISTS[key]||key, d[key]||[]);
}
// Recently opened records: ids/keys only, names are looked up when shown.
function _dashRemember(type,id){
  if(!id)return;
  try{
    var r=JSON.parse(localStorage.getItem('lhca_recent')||'[]').filter(function(x){return !(x.t===type&&x.id===id);});
    r.unshift({t:type,id:id}); localStorage.setItem('lhca_recent',JSON.stringify(r.slice(0,8)));
  }catch(e){}
  renderSidebarClients();
}
function _dashRecent(){
  var out=[], p=getClients(), cgs=getCaregivers(), cws=getCaseworkers()||[];
  var list=[]; try{list=JSON.parse(localStorage.getItem('lhca_recent')||'[]');}catch(e){}
  list.forEach(function(x){
    if(x.t==='client'){
      var c=Object.prototype.hasOwnProperty.call(p,x.id)?p[x.id]:null;
      if(c)out.push({label:clientNameOf(x.id),kind:'Client',key:x.id,href:'#/client/'+encodeURIComponent(c._dbId)});
    }
    else if(x.t==='caregiver'&&cgs[x.id])out.push({label:cgs[x.id].name||'Caregiver',kind:'Caregiver',href:buildCaregiverUrl(x.id)});
    else if(x.t==='caseworker'){var c=cws.find(function(w){return w.id===x.id;});if(c)out.push({label:c.name||'Caseworker',kind:'Caseworker',href:buildCaseworkerUrl(x.id)});}
  });
  return out.slice(0,6);
}
function _dashMdy(ymd){var p=String(ymd||'').slice(0,10).split('-');return p.length===3?p[1]+'/'+p[2]+'/'+p[0]:'';}
// Birthdays in the next `days` days, matching the backend email job: active people, YYYY-MM-DD dob,
// Feb 29 greeted on Feb 28 in non-leap years. `note` says why no email would go out.
function upcomingBirthdays(today,days){
  today=today||_dashYmd(0); days=days==null?14:days;
  var ty=+today.slice(0,4), leap=function(y){return (y%4===0&&y%100!==0)||y%400===0;}, out=[];
  var okEmail=function(e){return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(String(e||'').trim());};
  function add(kind,id,name,dob,email,optOut){
    var m=/^(\d{4})-(\d{2})-(\d{2})$/.exec(String(dob||'').trim()); if(!m)return;
    var by=+m[1],bm=+m[2],bd=+m[3]; if(by<1900||by>ty||bm<1||bm>12||bd<1||bd>31)return;
    for(var y=ty;y<=ty+1;y++){
      var d=(bm===2&&bd===29&&!leap(y))?28:bd;
      var ymd=y+'-'+('0'+bm).slice(-2)+'-'+('0'+d).slice(-2), n=_daysUntil(ymd,today);
      if(n>=0){ if(n<=days)out.push({kind:kind,id:id,name:name,date:ymd,days:n,age:y-by,
        note:optOut?'Opted out':(okEmail(email)?'':'No email on file')}); return; }
    }
  }
  var p=getClients(); Object.keys(p).forEach(function(k){var c=p[k];
    if((c.clientStatus||'active')==='active')add('Client',k,clientNameOf(k),c.dob,c.clientEmail,c.noBirthdayEmail);});
  var cgs=getCaregivers(); Object.keys(cgs).forEach(function(id){var g=cgs[id];
    if((g.status||'active')==='active')add('Caregiver',id,g.name||'Caregiver',g.dob,g.email,g.noBirthdayEmail);});
  return out.sort(function(a,b){return a.days-b.days||String(a.name).localeCompare(String(b.name));});
}
function dashOpenCaregiver(id){navCaregivers();setTimeout(function(){openCgDetail(id);},50);}
function dashCompleteTask(id){toggleTodo(id);renderDashboard();}
function _initials(s){return String(s||'').split(/\s+/).map(function(w){return w[0]||'';}).slice(0,2).join('').toUpperCase();}
function _daysUntil(ymd,today){
  var a=Date.UTC(+ymd.slice(0,4),+ymd.slice(5,7)-1,+ymd.slice(8,10)), b=Date.UTC(+today.slice(0,4),+today.slice(5,7)-1,+today.slice(8,10));
  return Math.round((a-b)/864e5);
}
function renderDashboard(){
  var el=document.getElementById('dashBody'); if(!el)return;
  var d=_dashLast=dashboardData(), today=_dashYmd(0);
  var hd=document.getElementById('dashDate'); if(hd)hd.textContent=new Date().toLocaleDateString('en-US',{weekday:'long',month:'long',day:'numeric',year:'numeric'});
  d.renewSoon=d.reassessSoon.concat(d.authSoon.filter(function(k){return d.reassessSoon.indexOf(k)<0;}));
  var nTasks=d.tasksOverdue.length+d.tasksToday.length;
  function big(key,n,label,sub,tone){
    return '<button type="button" class="dash-big'+(n>0&&tone?' dash-'+tone:'')+'" onclick="dashOpen(\''+key+'\')">'+
      '<span class="dash-l">'+esc(label)+'</span><span class="dash-n">'+n+'</span><span class="dash-s">'+esc(sub)+'</span></button>';
  }
  var cards=
    big('active',d.active.length,'Active clients',d.champs+' MDHHS · '+d.carrier+' managed care')+
    big('onboarding',d.onboarding.length,'Clients onboarding','In Progress')+
    big('renewSoon',d.renewSoon.length,'Upcoming renewals','Next 30 days','warn')+
    big('tasks',nTasks,'Tasks needing attention','Overdue and due today',d.tasksOverdue.length?'danger':'warn');
  var att=[['reassessOverdue','Reassessment overdue','MDHHS','danger'],['authExpired','Authorization expired','Managed care','danger'],
    ['authMissing','Authorization missing','Active clients','danger'],['noCaregiver','No caregiver','Active clients','warn'],
    ['noCaseworker','No caseworker','Active clients','warn'],['reassessSoon','Reassessment due soon','MDHHS · next 30 days','warn'],
    ['authSoon','Authorization ending soon','Managed care · next 30 days','warn']];
  var attHtml=att.map(function(x){
    var n=d[x[0]].length;
    return '<button type="button" class="dash-att'+(n?'':' dash-zero')+'"'+(n?' onclick="dashOpen(\''+x[0]+'\')"':' disabled')+'>'+
      '<span class="dash-row-main"><span class="dash-row-t">'+esc(x[1])+'</span><span class="dash-row-sub">'+esc(x[2])+'</span></span>'+
      '<span class="dash-pill '+(n?'dash-pill-'+x[3]:'')+'">'+n+'</span></button>';
  }).join('');
  var pri=d.tasksOverdue.concat(d.tasksToday).sort(function(a,b){return String(a.due)<String(b.due)?-1:1;}).slice(0,6);
  var priHtml=pri.length?pri.map(function(x){
    var due=String(x.due||'').slice(0,10), late=due<today;
    var chips=(x.category?'<span class="tk-chip">'+esc(_taskCatLabel(x.category))+'</span>':'')+(x.priority==='high'?'<span class="tk-chip tk-high">High</span>':'')+
      (x.status==='waiting'?'<span class="tk-chip tk-wait">Waiting'+(x.waitingOn?' on '+esc(x.waitingOn):'')+'</span>':'');
    return '<div class="dash-row"><input type="checkbox" aria-label="Mark done: '+esc(x.text)+'" onclick="dashCompleteTask(\''+escJsAttr(x.id)+'\')">'+
      '<span class="dash-row-main"><span class="dash-row-t">'+esc(x.text)+'</span>'+
      '<span class="dash-row-sub">'+(x.client?esc(x.client)+' · Client':'')+chips+'</span></span>'+
      '<span class="dash-due"><b class="'+(late?'late':'today')+'">'+(late?'Overdue':'Today')+'</b>'+(late?_dashMdy(due):'')+'</span></div>';
  }).join(''):'<div class="dash-empty">Nothing overdue or due today.</div>';
  var ren=d.renewals.slice(0,6);
  var renHtml=ren.length?ren.map(function(r){
    var n=_daysUntil(String(r.date).slice(0,10),today);
    return '<a class="dash-row dash-link" href="'+esc(buildClientUrl(r.key||r.name))+'"><span class="dash-av">'+esc(_initials(r.name))+'</span>'+
      '<span class="dash-row-main"><span class="dash-row-t">'+esc(r.name)+'</span><span class="dash-row-sub">'+esc(r.kind==='Reassessment'?'MDHHS · Reassessment':'Managed care · Authorization ends')+'</span></span>'+
      '<span class="dash-due"><b>'+_dashMdy(r.date)+'</b>'+(n<0?'<span class="late">'+(-n)+' days ago</span>':n+' day'+(n===1?'':'s'))+'</span></a>';
  }).join(''):'<div class="dash-empty">No upcoming reassessments or authorization end dates.</div>';
  var bd=upcomingBirthdays(today,14);
  var bdHtml=bd.length?bd.slice(0,8).map(function(b){
    var open=b.kind==='Client'?' href="'+esc(buildClientUrl(b.id))+'"':' href="#" onclick="dashOpenCaregiver(\''+escJsAttr(b.id)+'\');return false;"';
    return '<a class="dash-row dash-link"'+open+'><span class="dash-av">'+esc(_initials(b.name))+'</span>'+
      '<span class="dash-row-main"><span class="dash-row-t">'+esc(b.name)+'</span><span class="dash-row-sub">'+esc(b.kind+' · turns '+b.age+(b.note?' · '+b.note:''))+'</span></span>'+
      '<span class="dash-due"><b class="'+(b.days===0?'today':'')+'">'+(b.days===0?'Today':_dashMdy(b.date))+'</b>'+(b.days===0?'':b.days+' day'+(b.days===1?'':'s'))+'</span></a>';
  }).join('')+(bd.length>8?'<div class="dash-empty">+'+(bd.length-8)+' more</div>':''):'<div class="dash-empty">No birthdays in the next 2 weeks.</div>';
  el.innerHTML=
    '<div class="dash-cards">'+cards+'</div>'+
    '<div class="dash-panels">'+
      '<section class="dash-panel"><h2>Today’s priorities <a class="btn btn-secondary btn-sm" href="#/tasks" onclick="return navClick(event,\'#/tasks\',navTasks)">View all tasks</a></h2>'+priHtml+'</section>'+
      '<section class="dash-panel"><h2>Upcoming renewals</h2>'+renHtml+'</section>'+
      '<section class="dash-panel dash-panel-wide"><h2>Needs attention</h2><div class="dash-att-grid">'+attHtml+'</div>'+
        '<div id="dashOwnerAtt" class="dash-owner-att"></div></section>'+
      '<section class="dash-panel" id="dashBirthdays"><h2>Upcoming birthdays</h2>'+bdHtml+'</section>'+
    '</div>';
  // The dashboard repaints often; the owner rows come from memory and are re-fetched at most once a minute.
  renderOwnerAttention();
  if(Date.now()-_ownerAttAt>60000){_ownerAttAt=Date.now();loadOwnerAttention();}
}
// Owner only: things that went wrong unattended (unconfirmed emails, failed backups, incomplete restores).
var _ownerAtt=null, _ownerAttAt=0;
function loadOwnerAttention(){
  if(!isInvoiceAdmin()||typeof API_BASE!=='string')return Promise.resolve();
  // Started inside the promise, so a failure here can never break the dashboard that called it.
  return Promise.resolve().then(function(){ return fetch(API_BASE+'/attention',{headers:apiHeaders()}); })
    .then(function(r){ if(!r.ok)throw new Error('HTTP '+r.status); return r.json(); })
    .then(function(d){ _ownerAtt=(d&&d.items)||[]; renderOwnerAttention(); })
    .catch(function(e){ _ownerAtt=null; renderOwnerAttention(e); });
}
function renderOwnerAttention(err){
  var box=document.getElementById('dashOwnerAtt'); if(!box)return;
  if(!isInvoiceAdmin()){box.innerHTML='';return;}
  if(err){box.innerHTML='<div class="dash-empty">Couldn’t check for failed emails and backups. They’ll be checked again next time.</div>';return;}
  var items=_ownerAtt||[];
  box.innerHTML=items.map(function(x,i){
    var act=x.kind==='invoice'?'<button type="button" class="btn btn-secondary btn-sm" onclick="navBilling()">Open Billing</button>'
      :x.kind==='birthday'?'<button type="button" class="btn btn-secondary btn-sm" onclick="ownerAttOpen('+i+')">Open</button>'
      :x.kind==='backup'?'<button type="button" class="btn btn-secondary btn-sm" onclick="doBackupToOneDrive(false)">Back up now</button>'
      :x.kind==='restore'?'<button type="button" class="btn btn-secondary btn-sm" onclick="ownerAttDismissRestore()">Dismiss</button>':'';
    return '<div class="dash-row dash-owner-row"><span class="dash-row-main"><span class="dash-row-t">'+esc(x.title)+'</span>'+
      '<span class="dash-row-sub">'+esc(x.detail)+'</span></span>'+act+'</div>';
  }).join('');
}
function ownerAttOpen(i){
  var x=(_ownerAtt||[])[i]; if(!x)return;
  if(x.personKind==='caregiver')dashOpenCaregiver(x.id);
  else if(x.name)location.href=buildClientUrl(x.name);
}
function ownerAttDismissRestore(){
  _pushSettings({restore_last:null}).then(loadOwnerAttention).catch(function(e){showAlert('Couldn’t dismiss it: '+((e&&e.message)||e));});
}
function dashQuick(kind){
  if(kind==='caregiver'){navCaregivers();setTimeout(function(){if(typeof showNewCaregiverForm==='function')showNewCaregiverForm();},60);}
  else if(kind==='caseworker'){navCaseworkers();setTimeout(function(){if(typeof showCaseworkerForm==='function')showCaseworkerForm();},60);}
  else if(kind==='supervisor'){openSupervisorModal();}
  else if(kind==='task'){navTasks();setTimeout(function(){var t=document.getElementById('todoText');if(t)t.focus();},60);}
}
// ── Top bar: global search and the + New menu ──
function gsResults(q){
  q=String(q||'').trim().toLowerCase(); if(q.length<2)return [];
  var out=[], p=getClients(), cgs=getCaregivers(), cws=getCaseworkers()||[], sups=getSupervisors();
  var hit=function(){for(var i=0;i<arguments.length;i++){var v=arguments[i];if(v&&String(v).toLowerCase().indexOf(q)>=0)return true;}return false;};
  Object.keys(p).forEach(function(key){var c=p[key], n=clientNameOf(key);
    if(hit(n,c.nickname,c.medicaidId,c.clientEmail)||_phoneMatch(c.phone,q)||_phoneMatch(c.homePhone,q))
      out.push({kind:'Clients',label:n,meta:c.medicaidId||'',go:function(){openClient(key);}});});
  Object.keys(cgs).forEach(function(id){var g=cgs[id];
    if(hit(g.name,g.email)||_phoneMatch(g.phone,q))out.push({kind:'Caregivers',label:g.name||'Caregiver',meta:fmtPhone(g.phone||''),go:function(){openCgDetail(id);}});});
  cws.forEach(function(w){
    if(hit(w.name,w.email,w.org)||_phoneMatch(w.phone,q))out.push({kind:'Caseworkers',label:w.name||'Caseworker',meta:w.org||'',go:function(){openCwDetail(w.id);}});});
  Object.keys(sups).forEach(function(id){var s=sups[id];
    if(hit(s.name,s.email)||_phoneMatch(s.phone,q))out.push({kind:'Supervisors',label:s.name||'Supervisor',meta:s.org||'',go:function(){openSupDetail(id);}});});
  getTodos().forEach(function(t){
    if(!t.done&&hit(t.text,t.note))out.push({kind:'Tasks',label:t.text,meta:t.client||'',go:function(){navTasks();_taskView.tab='open';_taskView.q=t.text;var s=document.getElementById('taskSearch');if(s)s.value=t.text;renderTodos();}});});
  var per={}; return out.filter(function(r){per[r.kind]=(per[r.kind]||0)+1;return per[r.kind]<=5;});
}
var _gsList=[], _gsSel=-1;
function gsRender(q){
  var box=document.getElementById('globalResults'), inp=document.getElementById('globalSearch'); if(!box)return;
  _gsList=gsResults(q); _gsSel=_gsList.length?0:-1;
  if(String(q||'').trim().length<2){box.style.display='none';if(inp)inp.setAttribute('aria-expanded','false');return;}
  var html='', last='';
  _gsList.forEach(function(r,i){
    if(r.kind!==last){html+='<div class="gr-section">'+esc(r.kind)+'</div>';last=r.kind;}
    html+='<div class="gr-item'+(i===_gsSel?' sel':'')+'" role="option" id="gs-'+i+'" aria-selected="'+(i===_gsSel)+'" onmousedown="event.preventDefault();gsOpen('+i+')"><span class="gr-label">'+esc(r.label)+'</span><span class="gr-meta">'+esc(r.meta)+'</span></div>';
  });
  box.innerHTML=html||'<div class="gr-empty">No matches.</div>';
  box.style.display='block'; if(inp)inp.setAttribute('aria-expanded','true');
}
function gsOpen(i){
  var r=_gsList[i]; if(!r)return;
  var inp=document.getElementById('globalSearch'); if(inp){inp.value='';inp.blur();}
  document.getElementById('globalResults').style.display='none';
  r.go();
}
function gsKey(e){
  var box=document.getElementById('globalResults');
  if(e.key==='Escape'){e.target.value='';box.style.display='none';return;}
  if(!_gsList.length)return;
  if(e.key==='ArrowDown'||e.key==='ArrowUp'){
    e.preventDefault(); _gsSel=(_gsSel+(e.key==='ArrowDown'?1:-1)+_gsList.length)%_gsList.length;
    box.querySelectorAll('.gr-item').forEach(function(el,i){el.classList.toggle('sel',i===_gsSel);el.setAttribute('aria-selected',i===_gsSel);});
    var s=document.getElementById('gs-'+_gsSel); if(s)s.scrollIntoView({block:'nearest'});
  } else if(e.key==='Enter'){e.preventDefault();gsOpen(_gsSel<0?0:_gsSel);}
}
function tbNewToggle(force){
  var m=document.getElementById('tbNewMenu'), b=document.getElementById('tbNewBtn'); if(!m)return;
  var open=force!=null?force:m.style.display==='none';
  m.style.display=open?'block':'none'; if(b)b.setAttribute('aria-expanded',String(open));
  if(open){var f=m.querySelector('button');if(f)f.focus();}
}
function tbNew(kind){
  tbNewToggle(false);
  if(kind==='client')navNewClient();
  else if(kind==='task')newTaskModal();
  else dashQuick(kind);
}
document.addEventListener('click',function(e){
  if(!e.target.closest)return;
  if(!e.target.closest('.tb-new'))tbNewToggle(false);
  if(!e.target.closest('.tb-search')){var b=document.getElementById('globalResults');if(b)b.style.display='none';}
});
document.addEventListener('keydown',function(e){
  if(e.key==='Escape')tbNewToggle(false);
  if(e.key==='/'&&!/INPUT|TEXTAREA|SELECT/.test((document.activeElement||{}).tagName||'')&&!(document.activeElement||{}).isContentEditable){
    var s=document.getElementById('globalSearch'); if(s){e.preventDefault();s.focus();}
  }
});
function navDashboard(){
  if(!document.getElementById('page-dashboard')){navHome();return;}
  if(!_leaveEditsOk(null,navDashboard))return;
  showPage('dashboard');bc([{l:'Home'}]);document.getElementById('topbarActions').innerHTML='';
  unsavedChanges=false;renderDashboard();if(typeof revalidate==='function')revalidate();
}
// Client list narrowed to a dashboard list. Stays until cleared, so it survives opening a client
// and coming back.
var _clientPreset=null;
function navClientsPreset(label,keys){
  var m={}; (keys||[]).forEach(function(k){m[k]=1;});
  _clientPreset={label:label,keys:m,count:(keys||[]).length};
  if(window.location.hash==='#/')navHome(); else window.location.hash='#/';
}
function clearClientPreset(){_clientPreset=null;renderClientTable();}
function _renderClientPresetBar(){
  var bar=document.getElementById('clientPresetBar'); if(!bar)return;
  if(!_clientPreset){bar.style.display='none';bar.innerHTML='';return;}
  bar.style.display='flex';
  bar.innerHTML='<span>Showing: <b>'+esc(_clientPreset.label)+'</b> ('+_clientPreset.count+')</span>'+
    '<button type="button" class="btn btn-secondary btn-sm" onclick="clearClientPreset()">Show all clients</button>';
}
var bulkSelected={};
// Sort state for the Clients table — column-header clicks toggle this
var _clientSort={key:'name',dir:'asc'};
function sortClientBy(key){
  if(_clientSort.key===key)_clientSort.dir=_clientSort.dir==='asc'?'desc':'asc';
  else {_clientSort.key=key;_clientSort.dir='asc';}
  renderClientTable();
}
function _clientSortCompare(a,b,profiles,cgs,cwsArr){
  var pa=profiles[a],pb=profiles[b];
  var key=_clientSort.key,dir=_clientSort.dir==='asc'?1:-1;
  function val(k,p,name){
    if(k==='name')return (name||'').toLowerCase();
    if(k==='status')return (p.clientStatus||'active');
    if(k==='caregiver'){var cg=p.caregiverId&&cgs[p.caregiverId]?cgs[p.caregiverId].name:'';return (cg||'').toLowerCase();}
    if(k==='caseworker'){
      var cw=null;
      if(p.caseworkerId && Array.isArray(cwsArr))cw=cwsArr.find(function(c){return c.id===p.caseworkerId;});
      return (cw?cw.name:(p.worker||'')).toLowerCase();
    }
    if(k==='county')return (p.county||'').toLowerCase();
    if(k==='phone')return (p.phone||'').toLowerCase();
    if(k==='lastInvoice'){var inv=(p.invoices||[])[0];return inv?new Date(inv.savedAt).getTime():0;}
    return 0;
  }
  var va=val(key,pa,_nameOfRef(a)),vb=val(key,pb,_nameOfRef(b));
  if(typeof va==='string'){return va.localeCompare(vb)*dir;}
  return (va<vb?-1:va>vb?1:0)*dir;
}

// ── Client-table column widths + pagination, persisted per device ──
// Widths are % of table width (excluding the 32px checkbox column) and sum to 100, so the browser never
// auto-expands a column.
var _clientColDefaults={name:18,status:11,phone:13,caregiver:15,caseworker:15,county:10,lastInvoice:14};
var _clientColumnWidths=null;
var _clientPage=1;
var _clientPageSize=25;
(function loadClientPrefs(){
  try{
    var w=localStorage.getItem('lhca_client_col_widths');if(w)_clientColumnWidths=JSON.parse(w);
    var ps=localStorage.getItem('lhca_client_page_size');
    if(ps==='all')_clientPageSize=Infinity;
    else if(ps){var n=parseInt(ps);if(n>0)_clientPageSize=n;}
  }catch(e){}
})();
function applyClientColWidths(){
  var headers=document.querySelectorAll('#clientTable thead th[data-col]');
  headers.forEach(function(th){
    var col=th.dataset.col;
    var w=(_clientColumnWidths&&_clientColumnWidths[col])||_clientColDefaults[col];
    if(w)th.style.width=w+'%';
  });
}
function startColResize(e,col){
  e.preventDefault();e.stopPropagation();
  var th=e.target.closest('th');if(!th)return;
  var startX=e.pageX;
  var startWidth=th.offsetWidth;
  var tableWidth=th.closest('table').offsetWidth;
  document.body.style.cursor='col-resize';document.body.style.userSelect='none';
  function onMove(ev){
    var delta=ev.pageX-startX;
    var newPx=Math.max(60,startWidth+delta);
    var newPct=(newPx/tableWidth)*100;
    th.style.width=newPct+'%';
    if(!_clientColumnWidths)_clientColumnWidths={};
    _clientColumnWidths[col]=newPct;
  }
  function onUp(){
    document.removeEventListener('mousemove',onMove);
    document.removeEventListener('mouseup',onUp);
    document.body.style.cursor='';document.body.style.userSelect='';
    try{localStorage.setItem('lhca_client_col_widths',JSON.stringify(_clientColumnWidths||{}));}catch(e){}
  }
  document.addEventListener('mousemove',onMove);
  document.addEventListener('mouseup',onUp);
}
function clientPageSizeChange(){
  var sel=document.getElementById('clientPageSize');
  var v=sel.value;
  if(v==='all'){_clientPageSize=Infinity;}
  else {_clientPageSize=parseInt(v)||25;}
  _clientPage=1;
  try{localStorage.setItem('lhca_client_page_size',v);}catch(e){}
  renderClientTable();
}
function goToClientPage(n){_clientPage=n;renderClientTable();}
function renderClientTable(forceStatus){
  // Every client by store key, so a same-name pair shows as two rows.
  var profiles=getClients();
  var q=((document.getElementById('clientSearch')?document.getElementById('clientSearch').value:'')||'').toLowerCase();
  var filterStatus=forceStatus||(document.getElementById('filterStatus')?document.getElementById('filterStatus').value:'active');
  var filterCg=(document.getElementById('filterCaregiver')&&document.getElementById('filterCaregiver').value)||'';
  var cgs=getCaregivers();
  var cwsArr=getCaseworkers();
  var cwById={};cwsArr.forEach(function(c){cwById[c.id]=c;});
  _renderClientPresetBar();
  var keys=Object.keys(profiles).filter(function(k){
    var st=profiles[k].clientStatus||'active';
    // Archived clients only show when asked for; "All" means all working statuses.
    var matchStatus=filterStatus==='all'?st!=='archived':st===filterStatus;
    var matchQ=!q||String(clientNameOf(k)||'').toLowerCase().includes(q)||(profiles[k].medicaidId||'').toLowerCase().includes(q)||_phoneMatch(profiles[k].phone,q)||_phoneMatch(profiles[k].homePhone,q)||(profiles[k].clientEmail||'').toLowerCase().includes(q);
    if(_clientPreset)return !!_clientPreset.keys[k]&&matchQ;
    var matchCg=!filterCg||profiles[k].caregiverId===filterCg;
    return matchStatus&&matchQ&&matchCg;
  });
  keys.sort(function(a,b){return _clientSortCompare(a,b,profiles,cgs,cwsArr);});

  var headers=document.querySelectorAll('#clientTable thead th.sortable');
  headers.forEach(function(h){
    h.classList.remove('sort-asc','sort-desc');
    if(h.dataset.sortkey===_clientSort.key){h.classList.add(_clientSort.dir==='asc'?'sort-asc':'sort-desc');}
  });
  // Restore user-set column widths on every render (headers rebuild if the page reloads)
  applyClientColWidths();

  var totalMatched=keys.length;
  var totalPages=Math.max(1,Math.ceil(totalMatched/_clientPageSize));
  if(_clientPage>totalPages)_clientPage=totalPages;
  var startIdx=(_clientPage-1)*_clientPageSize;
  var endIdx=Math.min(startIdx+_clientPageSize,totalMatched);
  var visibleKeys=keys.slice(startIdx,endIdx);

  var tbody=document.getElementById('clientTableBody'),empty=document.getElementById('clientTableEmpty');
  var countEl=document.getElementById('clientTableCount');
  if(countEl){
    if(!totalMatched){countEl.textContent='';}
    else if(_clientPageSize===Infinity||totalMatched<=_clientPageSize){
      countEl.textContent=totalMatched+' client'+(totalMatched===1?'':'s');
    } else {
      countEl.textContent='Showing '+(startIdx+1)+'–'+endIdx+' of '+totalMatched;
    }
  }
  var pageControls=document.getElementById('clientPageControls');
  if(pageControls){
    if(totalPages<=1){pageControls.innerHTML='';}
    else {
      var html='';
      html+='<button class="pg-btn" onclick="goToClientPage('+(_clientPage-1)+')"'+(_clientPage===1?' disabled':'')+'>‹</button>';
      var startPg=Math.max(1,_clientPage-2);
      var endPg=Math.min(totalPages,startPg+4);
      if(endPg-startPg<4)startPg=Math.max(1,endPg-4);
      for(var p=startPg;p<=endPg;p++){
        html+='<button class="pg-btn'+(p===_clientPage?' active':'')+'" onclick="goToClientPage('+p+')">'+p+'</button>';
      }
      html+='<button class="pg-btn" onclick="goToClientPage('+(_clientPage+1)+')"'+(_clientPage===totalPages?' disabled':'')+'>›</button>';
      pageControls.innerHTML=html;
    }
  }

  if(!tbody)return;tbody.innerHTML='';
  if(!keys.length){if(empty)empty.style.display='block';if(tbody)tbody.innerHTML='';return;}
  if(empty)empty.style.display='none';
  visibleKeys.forEach(function(key){
    var prof=profiles[key], name=clientNameOf(key);
    var st=prof.clientStatus||'active';
    var stLabel=st==='inactive'?'In Progress':st.charAt(0).toUpperCase()+st.slice(1);
    var cgName=prof.caregiverId&&cgs[prof.caregiverId]?cgs[prof.caregiverId].name:'—';
    var cw=prof.caseworkerId?cwById[prof.caseworkerId]:null;
    var cwName=cw?cw.name:(prof.worker||'—');
    var county=prof.county||'—';
    var phone=fmtPhone(prof.phone)||'—';
    var invs=prof.invoices||[];
    var lastInv=invs.length?invs[0].billingPeriod:'—';
    var checked=bulkSelected[key]?'checked':'';
    var tr=document.createElement('tr');
    var hrefCl=buildClientUrl(key);
    tr.innerHTML=
      '<td style="width:26px;" onclick="event.stopPropagation()"><input type="checkbox" '+checked+' onchange="toggleBulkClient(\''+escJsAttr(key)+'\',this)" style="width:12px;height:12px;cursor:pointer;"></td>'+
      '<td><a href="'+hrefCl+'" class="link-plain ct-namecell" onclick="return navClick(event,this.getAttribute(\'href\'))"><span class="ct-av" aria-hidden="true">'+esc(_initials(name))+'</span><span class="ct-namebox"><div class="ct-name">'+esc(name)+(prof.nickname?'<span style="font-weight:normal;color:var(--text-subtle);"> ('+esc(prof.nickname)+')</span>':'')+'</div><div class="ct-id">'+esc(prof.medicaidId||'No Medicaid ID')+' '+_programBadge(prof)+'</div></span></a></td>'+
      '<td><span class="status-inline st-pill st-'+cssToken(st)+'"><span class="status-dot '+cssToken(st)+'"></span>'+esc(stLabel)+'</span></td>'+
      '<td style="color:var(--text-muted);font-size:12px;">'+esc(phone)+'</td>'+
      '<td style="color:var(--text-muted);font-size:12px;">'+esc(cgName)+'</td>'+
      '<td style="color:var(--text-muted);font-size:12px;">'+esc(cwName)+'</td>'+
      '<td style="color:var(--text-muted);font-size:12px;">'+esc(county)+'</td>'+
      '<td style="font-size:12px;color:var(--text-muted);">'+esc(lastInv)+'</td>';
    tr.addEventListener('click',function(e){
      if(e.target.closest('a')||e.target.tagName==='BUTTON'||e.target.tagName==='INPUT')return;
      openClient(key);
    });
    tbody.appendChild(tr);
  });

  // Sync the page-size selector with saved value on first render (dropdown may still show default)
  var sel=document.getElementById('clientPageSize');
  if(sel){
    var savedPs=_clientPageSize===Infinity?'all':String(_clientPageSize);
    if(sel.value!==savedPs)sel.value=savedPs;
  }
}
function renderClientGrid(){renderClientTable();}
function toggleBulkClient(name,cb){
  if(cb.checked)bulkSelected[name]=true;else delete bulkSelected[name];
  var count=Object.keys(bulkSelected).length;
  var bar=document.getElementById('ctBulkBar');
  if(bar){bar.classList.toggle('visible',count>0);var lbl=document.getElementById('ctBulkCount');if(lbl)lbl.textContent=count+' selected';}
}
function clearBulkSelect(){bulkSelected={};var bar=document.getElementById('ctBulkBar');if(bar)bar.classList.remove('visible');renderClientTable();}
// F3: run a batch as QUIET saves with ONE summary status, so a mid-batch failure can't be hidden by a
// later "Saved ✓". On any failure the persistent red toast says how many and which.
function batchSaveWithSummary(label, thunks){
  if(!thunks.length)return Promise.resolve({ok:0,fail:0});
  var ok=0,failed=[];
  return Promise.all(thunks.map(function(t){
    return Promise.resolve(t()).then(function(){ok++;},function(){failed.push(t._label||'');});
  })).then(function(){
    if(failed.length){
      var some=failed.filter(Boolean).slice(0,3).join(', ');
      _showSaveStatus('failed', label+': '+ok+' saved, '+failed.length+' FAILED'+(some?' ('+some+')':'')+' — re-check and save again', null);
    } else { _showSaveStatus('saved', label+' ('+ok+')'); }
    return {ok:ok,fail:failed.length,failed:failed};
  });
}
function bulkSetClientStatus(status){
  // Bulk "Mark Active" enforces the same rule as saveClientInfo/createClient: no Active CHAMPS client
  // without a DHS-1210, or invoice generation picks up an unauthorized client.
  if(status==='active'){
    var _blocked=Object.keys(bulkSelected).filter(function(n){
      var pr=_recOf(n); return pr && pr.program!=='carrier' && !hasAuthorization(pr);
    }).map(function(n){ return _nameOfRef(n); });
    if(_blocked.length){
      showAlert('These clients have no DHS-1210 authorization on file, so they can’t be set Active:\n\n• '+
        _blocked.slice(0,10).join('\n• ')+(_blocked.length>10?('\n• …and '+(_blocked.length-10)+' more'):'')+
        '\n\nImport each authorization on the client’s Authorization tab first.',{title:'Authorization required'});
      return;
    }
  }
  // bulkSelected holds store keys.
  var refs=Object.keys(bulkSelected);if(!refs.length)return;
  var changed=0,thunks=[];
  refs.forEach(function(ref){
    var rec=_recOf(ref); if(!rec)return;
    var name=_nameOfRef(ref);
    rec.clientStatus=status;
    _auditClientRef(ref,'Client status changed to '+status+' (bulk action)');
    var th=function(){var r=_recOf(ref);return r?saveProfileSP(_nameOfRef(ref),r,true):Promise.resolve();}; th._label=name; thunks.push(th);
    changed++;
  });
  saveClients(getClients());
  clearBulkSelect();updateStats();renderClientTable();renderSidebarClients();
  // The summary waits for the server, so it never reports a change that failed (ENGINEERING-RULES.md #12).
  batchSaveWithSummary('Status update', thunks).then(function(res){
    logActivity('status','Bulk client status update: '+res.ok+' set to '+status+(res.fail?(', '+res.fail+' failed'):''));
    if(res.fail)showAlert(res.ok+' client'+(res.ok!==1?'s were':' was')+' set to '+clientStatusLabel(status)+'. '+res.fail+
      ' could not be saved and may show the wrong status until you reload. Check the red notice for which ones.',{title:'Some changes were not saved',danger:true});
    else showAlert(res.ok+' client'+(res.ok!==1?'s':'')+' set to '+clientStatusLabel(status)+'.');
  });
}
function bulkDelete(){
  // bulkSelected holds store keys; names are only for the messages.
  var refs=Object.keys(bulkSelected);if(!refs.length)return;
  var kept=refs.filter(function(n){return clientHasInvoiceHistory(_recOf(n));}).map(function(n){return _nameOfRef(n);});
  refs=refs.filter(function(n){return _recOf(n)&&!clientHasInvoiceHistory(_recOf(n));});
  var names=refs.map(function(n){return _nameOfRef(n);});
  var keptNote=kept.length?('\n\nNot deleted (they have sent or paid invoices; archive them instead):\n'+kept.slice(0,5).map(function(n){return '• '+n;}).join('\n')+(kept.length>5?'\n• …and '+(kept.length-5)+' more':'')):'';
  if(!names.length){showAlert('None of the selected clients can be deleted: each has invoices that were sent or paid. Archive them instead (Set status → Archived).'+keptNote,{title:'Nothing deleted'});return;}
  var preview=names.slice(0,5).map(function(n){return '• '+n;}).join('\n')+(names.length>5?'\n• …and '+(names.length-5)+' more':'');
  var seen=refs.map(_seenForDelete);
  showConfirm(
    'Delete '+names.length+' client'+(names.length>1?'s':'')+' and ALL their data (draft invoices, notes, audit log)?\n\n'+preview+'\n\nThis cannot be undone.'+keptNote,
    async function(){
      var deleted=[], failed=[];
      for(var i=0;i<refs.length;i++){
        if(!_recOf(refs[i]))continue;   // deleted elsewhere while the dialog was open
        var r=await deleteClientOnServer(refs[i],seen[i]);
        if(r.stale)return;
        if(r.ok){_forgetDeletedClient(refs[i]);deleted.push(names[i]);}
        else failed.push(names[i]+' ('+(r.conflict&&r.data&&r.data.hasInvoiceHistory?'has sent or paid invoices':(r.error||'no answer'))+')');
      }
      if(deleted.length)logActivity('delete','Bulk delete: '+deleted.length+' client'+(deleted.length!==1?'s':'')+' removed');
      if(activeProfileName && !curClient()){activeProfileName=null;_activeKey=null;}
      clearBulkSelect();updateStats();renderSidebarClients();if(typeof renderClientTable==='function')renderClientTable();
      showAlert(deleted.length+' client'+(deleted.length!==1?'s':'')+' deleted.'+
        (failed.length?'\n\nNot deleted:\n• '+failed.join('\n• '):''),{title:failed.length?'Some clients were not deleted':'Deleted',danger:!!failed.length});
    },
    {title:'Delete '+names.length+' Clients?',okText:'Delete '+names.length+(names.length>1?' Clients':' Client'),danger:true}
  );
}

//  CLIENT DETAIL TABS
function switchTab(tab){
  if(unsavedChanges&&tab!=='info'){
    showConfirm('You have unsaved changes on the Profile tab. Leave anyway?',function(){
      unsavedChanges=false;
      _doSwitchTab(tab);
    },{title:'Unsaved Changes',okText:'Discard & Leave',danger:true});
    return;
  }
  _doSwitchTab(tab);
}
function _doSwitchTab(tab){
  _paneRef=_curRef();
  ['overview','info','auth','history','notes','docs','audit'].forEach(function(t){
    var dtab=document.getElementById('dtab-'+t);
    var dpane=document.getElementById('dpane-'+t);
    if(dtab){dtab.classList.toggle('active',t===tab);dtab.setAttribute('aria-selected',t===tab?'true':'false');}
    if(dpane)dpane.classList.toggle('active',t===tab);
  });
  if(tab==='overview')renderOverviewPane();
  if(tab==='info')renderInfoPane();
  if(tab==='auth')renderAuthPane();
  if(tab==='history')renderInvHistory();
  if(tab==='notes')renderNotesPane();
  if(tab==='docs')renderDocsPane();
  if(tab==='audit')renderAuditPane();
}

function renderOverviewPane(){
  if(!activeProfileName)return;
  var prof=curClient(); if(!prof)return;
  var pane=document.getElementById('dpane-overview');
  var invoices=prof.invoices||[];
  var cgName='';if(prof.caregiverId){var cgs=getCaregivers();if(cgs[prof.caregiverId])cgName=cgs[prof.caregiverId].name;}
  var paid=invoices.filter(function(i){return i.status==='paid';}).length;
  var submitted=invoices.filter(function(i){return i.status==='submitted';}).length;
  var draft=invoices.filter(function(i){return !i.status||i.status==='draft';}).length;
  var _lastNote=_notesFor(_curRef())[0];
  var notesPreview=_lastNote?_lastNote.body.slice(0,200):(prof.clientNotes?prof.clientNotes.slice(0,200):'No notes yet.');
  var cwRec=_clientCaseworker(prof);
  var cwName=cwRec?cwRec.name:(prof.worker||'');
  var addrStr=(prof.street||'')+( prof.city?', '+prof.city:'')+(prof.state?' '+prof.state:'')+(prof.zip?' '+prof.zip:'');
  var clientTasks=getTodos().filter(function(t){return _taskIsFor(t,_curRef())&&!t.done;});
  var tasksHtml='';
  if(clientTasks.length){
    tasksHtml=clientTasks.slice(0,4).map(function(t){
      var overdue=t.due&&_isOverdueYmd(t.due);
      return '<div class="ov-inv-row" style="cursor:pointer;" onclick="navTasks()" title="Go to Tasks">'+
        '<span style="font-size:11px;'+(overdue?'color:#B91C1C;font-weight:600;':'color:#222222;')+'">'+esc(t.text)+'</span>'+
        (t.due?'<span style="font-size:10px;color:'+(overdue?'#B91C1C':'#5B5B5B')+';">'+t.due+'</span>':'')+
      '</div>';
    }).join('');
  } else {
    tasksHtml='<div style="color:#5B5B5B;font-size:12px;padding:4px 0;">No open tasks.</div>';
  }
  var recentInvHtmlRO='';
  if(!invoices.length){recentInvHtmlRO='<div style="color:#5B5B5B;font-size:12px;padding:6px 0;">No invoices yet.</div>';}
  else{invoices.slice(0,4).forEach(function(inv){
    var st=inv.status||'draft';
    var daysSince=Math.floor((Date.now()-new Date(inv.savedAt))/86400000);
    var overdueFlag=(st==='submitted'&&daysSince>30)?'<span style="background:#ff8c00;color:#fff;font-size:10px;padding:1px 6px;border-radius:8px;margin-left:4px;">'+daysSince+'d</span>':'';
    recentInvHtmlRO+='<div class="ov-inv-row" style="cursor:pointer;" onclick="switchTab(\'history\')" title="Open Invoices tab">'+
      '<span class="inv-badge" style="min-width:60px;text-align:center;">'+esc(inv.billingPeriod)+'</span>'+
      '<span class="inv-badge st-'+cssToken(st)+'" style="min-width:70px;text-align:center;">'+esc(st.charAt(0).toUpperCase()+st.slice(1))+overdueFlag+'</span>'+
      '<span style="flex:1;color:#5B5B5B;font-size:11px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;">'+esc(inv.invoiceNote||'')+'</span>'+
      '<span style="font-size:11px;color:#5B5B5B;white-space:nowrap;">'+esc(String(inv.savedAt||'').split(',')[0])+'</span></div>';
  });}
  // Authorization (DHS-1210) card — only when the client has an imported authorization.
  var auth=prof.authorization, authCardHtml='';
  if(auth){
    var dueTxt='', dueColor='#222222';
    if(auth.reassessDate){
      var dp=auth.reassessDate.split('/');
      if(dp.length===3){var dd=new Date(+dp[2],(+dp[0])-1,+dp[1]);var days=Math.floor((dd-new Date())/86400000);
        if(days<0){dueTxt=' · overdue';dueColor='#B91C1C';}else if(days<=30){dueTxt=' · '+days+'d';dueColor='#92400E';}}
    }
    // Slim read-only glance — the editable version lives in the Profile tab. Click to go there.
    authCardHtml='<div class="ov-card" style="cursor:pointer;" onclick="switchTab(\'auth\')" title="Open Authorization tab">'+
      '<h4>Authorization (DHS-1210)</h4>'+
      '<div class="ov-row"><span class="ov-label">Approved / mo</span><span class="ov-value">'+(auth.hours!=null?auth.hours+'h '+(auth.minutes||0)+'m':'—')+'</span></div>'+
      '<div class="ov-row"><span class="ov-label">Reassess due</span><span class="ov-value" style="color:'+dueColor+';">'+esc(auth.reassessDate||'—')+dueTxt+'</span></div>'+
      '<div style="margin-top:6px;font-size:10px;color:#5B5B5B;">Click to open the Authorization tab</div>'+
    '</div>';
  }
  var ca=isCarrierClient(prof)&&prof.carrierAuth;
  if(ca&&ca.startDate){
    var caUm=_caUnitMinutes(ca), caWk=_caWeekUnits(ca), caLeft=_caDaysUntil(ca.endDate), caEndTxt='', caEndColor='#222222';
    if(caLeft!=null){ if(caLeft<0){caEndTxt=' · ended';caEndColor='#B91C1C';} else if(caLeft<=30){caEndTxt=' · '+caLeft+'d';caEndColor='#92400E';} }
    var caNowYm=new Date().getFullYear()+'-'+('0'+(new Date().getMonth()+1)).slice(-2);
    var caMonth=_carrierAuthMonths(ca).find(function(m){return m.ym===caNowYm;});
    authCardHtml+='<div class="ov-card" style="cursor:pointer;" onclick="switchTab(\'auth\')" title="Open Authorization tab">'+
      '<h4>Authorization ('+esc(prof.carrier||'carrier')+')</h4>'+
      '<div class="ov-row"><span class="ov-label">Per week</span><span class="ov-value">'+caWk+' units · '+_caHoursLabel(caWk,caUm)+'</span></div>'+
      (caMonth?'<div class="ov-row"><span class="ov-label">This month</span><span class="ov-value">'+caMonth.units+' units · '+_caHoursLabel(caMonth.units,caUm)+'</span></div>':'')+
      '<div class="ov-row"><span class="ov-label">Ends</span><span class="ov-value" style="color:'+caEndColor+';">'+esc(_caYmdToMdy(ca.endDate)||'—')+caEndTxt+'</span></div>'+
      '<div style="margin-top:6px;font-size:10px;color:#5B5B5B;">Click to open the Authorization tab</div>'+
    '</div>';
  }
  pane.innerHTML='<div class="overview-grid">'+
    '<div class="ov-card"><h4>Client Info</h4>'+
      '<div class="ov-row"><span class="ov-label">Medicaid ID</span><span class="ov-value">'+esc(prof.medicaidId||'—')+'</span></div>'+
      (prof.medicare?'<div class="ov-row"><span class="ov-label">Medicare #</span><span class="ov-value">'+esc(prof.medicare)+'</span></div>':'')+
      '<div class="ov-row"><span class="ov-label">Hourly Rate</span><span class="ov-value">'+(prof.hourlyRate?'$'+esc(prof.hourlyRate)+'/hr':'—')+'</span></div>'+
      '<div class="ov-row"><span class="ov-label">Phone</span><span class="ov-value">'+esc(fmtPhone(prof.phone)||'—')+'</span></div>'+
      (addrStr.trim()?'<div class="ov-row"><span class="ov-label">Address</span><span class="ov-value">'+esc(addrStr.trim())+'</span></div>':'')+
      '<div class="ov-row"><span class="ov-label">Caregiver</span>'+(cgName&&prof.caregiverId?'<span class="ov-value" style="color:#55232C;cursor:pointer;text-decoration:underline;" onclick="navCaregivers();setTimeout(function(){openCgDetail(\''+escJsAttr(prof.caregiverId)+'\');},50)">'+esc(cgName)+'</span>':'<span class="ov-value">'+esc(cgName||'Unassigned')+'</span>')+'</div>'+
      (prof.liveIn?'<div class="ov-row"><span class="ov-label">Live-In</span><span class="ov-value" style="display:inline-block;background:#FFF4DB;color:#92400E;font-size:11px;font-weight:600;padding:2px 10px;border-radius:10px;border:1px solid #ffeaa7;">YES</span></div>':'')+
      '<div class="ov-row"><span class="ov-label">Caseworker</span>'+(cwRec?'<span class="ov-value" style="color:#55232C;cursor:pointer;text-decoration:underline;" onclick="navCaseworkers();setTimeout(function(){openCwDetail(\''+escJsAttr(cwRec.id)+'\');},50)">'+esc(cwName)+'</span>':'<span class="ov-value">'+esc(cwName||'—')+'</span>')+'</div>'+
      (prof.startDate?'<div class="ov-row"><span class="ov-label">Service Start</span><span class="ov-value">'+esc(prof.startDate)+'</span></div>':'')+
    '</div>'+
    authCardHtml+
    '<div class="ov-card"><h4>Invoice Summary</h4>'+
      '<div class="ov-row"><span class="ov-label">Total Saved</span><span class="ov-value">'+invoices.length+'</span></div>'+
      '<div class="ov-row"><span class="ov-label">Paid</span><span class="ov-value" style="color:#166534;">'+paid+'</span></div>'+
      '<div class="ov-row"><span class="ov-label">Submitted</span><span class="ov-value" style="color:#55232C;">'+submitted+'</span></div>'+
      '<div class="ov-row"><span class="ov-label">Draft / Unsent</span><span class="ov-value" style="color:#666;">'+draft+'</span></div>'+
      '<div style="margin-top:10px;border-top:1px solid #F3F3F3;padding-top:10px;">'+recentInvHtmlRO+'</div>'+
    '</div>'+
    '<div class="ov-card"><h4>Tasks <span style="font-size:10px;color:#5B5B5B;font-weight:normal;text-transform:none;letter-spacing:0;">('+clientTasks.length+' open)</span>'+
      '<div style="margin-left:auto;display:flex;gap:6px;">'+
        '<button class="btn btn-secondary btn-sm" style="font-size:10px;" onclick="addTaskForClient(\''+escJsAttr(_curRef())+'\')">+ Add Task</button>'+
        '<button class="btn btn-secondary btn-sm" style="font-size:10px;" onclick="openWorkflowModal()">Workflow</button>'+
      '</div></h4>'+
      tasksHtml+
      '<div style="margin-top:8px;"><button class="btn btn-secondary btn-sm" onclick="navTasks()">View All Tasks</button></div>'+
    '</div>'+
    '<div class="ov-card"><h4>Notes</h4>'+
      '<div class="ov-notes-preview">'+esc(notesPreview)+'</div>'+
    '</div>'+
  '</div>';
}

var _allInvFilter=null;
function openAllInvoicesModal(filter){
  _allInvFilter=filter;
  var p=getClients(),rows=[];   // by key: namesakes' invoices stay apart
  Object.keys(p).forEach(function(key){
    (p[key].invoices||[]).forEach(function(inv,idx){
      if(filter==='outstanding'&&inv.status==='paid')return;
      rows.push({client:clientNameOf(key),key:key,inv:inv,idx:idx});
    });
  });
  rows.sort(function(a,b){return new Date(b.inv.savedAt)-new Date(a.inv.savedAt);});
  document.getElementById('allInvModalTitle').textContent=filter==='outstanding'?'Outstanding Invoices':'All Saved Invoices';
  document.getElementById('allInvModalSubtitle').textContent=rows.length+' invoice'+(rows.length!==1?'s':'')+(filter==='outstanding'?' not yet paid':'');
  var list=document.getElementById('allInvModalList');list.innerHTML='';
  if(!rows.length){list.innerHTML='<div class="af-empty">'+(filter==='outstanding'?'No outstanding invoices. ':'No invoices saved yet.')+'</div>';document.getElementById('allInvoicesModal').classList.add('open');return;}
  rows.forEach(function(r){
    var st=r.inv.status||'draft';
    var row=document.createElement('div');row.className='inv-file-card';row.style.marginBottom='6px';
    row.innerHTML=
      ''+
      '<div class="inv-file-info">'+
        '<div style="display:flex;align-items:center;gap:8px;">'+
          '<span class="inv-file-period">'+esc(r.inv.billingPeriod)+'</span>'+
          '<span style="font-size:11px;color:#55232C;font-weight:600;">'+esc(r.client)+'</span>'+
        '</div>'+
        '<div class="inv-file-meta">'+esc(r.inv.savedAt)+(r.inv.invoiceNote?' · '+esc(r.inv.invoiceNote):'')+'</div>'+
      '</div>'+
      '<div class="inv-file-actions">'+
        // Editable here: this list is reached from "follow up on payment", so marking one Paid is
        // the whole point of arriving. Keyed by client + period, never an array index.
        '<select class="status-select st-'+cssToken(st)+'" onclick="event.stopPropagation();" '+
          'onchange="changeInvStatusFromList(this)" '+
          'data-client="'+esc(r.key)+'" data-period="'+esc(r.inv.billingPeriod)+'">'+
          ['draft','submitted','paid'].map(function(o2){
            return '<option value="'+o2+'"'+(o2===st?' selected':'')+'>'+o2.charAt(0).toUpperCase()+o2.slice(1)+'</option>';
          }).join('')+
        '</select>'+
        '<button class="btn btn-secondary btn-sm" onclick="event.stopPropagation();openClient(\''+escJsAttr(r.key)+'\')">Profile</button>'+
        '<button class="btn btn-secondary btn-sm" onclick="event.stopPropagation();openInvFromModal(\''+escJsAttr(r.key)+'\',\''+escJsAttr(r.inv.billingPeriod||'')+'\')">Open Invoice →</button>'+
      '</div>';
    list.appendChild(row);
  });
  document.getElementById('allInvoicesModal').classList.add('open');
}
// Status change from the all-invoices list. Re-renders the list afterwards so an invoice that no
// longer belongs in an "outstanding" view disappears from it.
function changeInvStatusFromList(sel){
  var client=sel.getAttribute('data-client'), period=sel.getAttribute('data-period');
  if(!client||!_recOf(client)||!period)return;
  setInvoiceStatus(client, period, sel.value, sel, function(){
    if(typeof openAllInvoicesModal==='function')openAllInvoicesModal(_allInvFilter);
  });
}
// By client key and billing period: the list can sit open while a reload re-sorts the invoices.
function openInvFromModal(ref,period){
  document.getElementById('allInvoicesModal').classList.remove('open');
  var rec=_recOf(ref);
  var inv=rec&&(rec.invoices||[]).find(function(i){return i&&(i.billingPeriod||'')===period;});
  if(!inv){showToast('That invoice is no longer there.',3000);return;}
  _setActiveClient(rec._key||ref);
  navInvoice(inv.data);
}

// ── Hover-copy on detail-form fields (ported from the Health CRM's wireCopyableFields) ──
var _SVG_COPY='<svg viewBox="0 0 24 24" width="12" height="12" stroke="currentColor" stroke-width="1.8" fill="none" stroke-linecap="round" stroke-linejoin="round"><rect x="9" y="9" width="13" height="13" rx="2"/><path d="M5 15H4a2 2 0 0 1-2-2V4a2 2 0 0 1 2-2h9a2 2 0 0 1 2 2v1"/></svg>';
var _SVG_CHECK='<svg viewBox="0 0 24 24" width="12" height="12" stroke="currentColor" stroke-width="1.8" fill="none" stroke-linecap="round" stroke-linejoin="round"><polyline points="20 6 9 17 4 12"/></svg>';
// Format the value for copying: SSN / Medicaid / Medicare / Driver's-License → digits only (dash-free
// for pasting into state portals); date fields → MM/DD/YYYY; everything else copied as shown.
function _copyFmt(inp){
  var v=(inp.value||'').trim(); if(!v)return '';
  var id=inp.id||'';
  // ID numbers → strip separators only (dashes/spaces), keeping letters — Medicare MBI and many
  // driver's licenses are alphanumeric, so digits-only would corrupt them.
  if(/ssn|medicaid|medicare/i.test(id) || /-dl$/i.test(id)) return v.replace(/[^0-9A-Za-z]/g,'');
  if(inp.type==='date'){ var m=v.match(/^(\d{4})-(\d{2})-(\d{2})$/); return m?(m[2]+'/'+m[3]+'/'+m[1]):v; }
  return v;
}
// Hover copy button on every text/date input in a detail form (.info-field, or .ff for caseworkers).
// Idempotent via data-copyable; skips checkboxes, hidden fields, buttons and fields without an id.
function wireCopyableFields(c){
  var root=(typeof c==='string')?document.getElementById(c):c; if(!root)return;
  root.querySelectorAll('input:not([type=checkbox]):not([type=hidden]):not([type=button]):not([data-copyable])').forEach(function(inp){
    if(!inp.id)return;
    inp.setAttribute('data-copyable','1');
    var field=inp.closest('.info-field, .ff'); if(!field)return;
    field.classList.add('field-copyable');
    var btn=document.createElement('button');
    btn.type='button'; btn.className='copy-hover-btn'; btn.title='Copy'; btn.tabIndex=-1; btn.innerHTML=_SVG_COPY;
    btn.addEventListener('click',function(e){
      e.preventDefault(); e.stopPropagation();
      var v=_copyFmt(inp); if(!v)return;
      try{ if(navigator.clipboard&&navigator.clipboard.writeText)navigator.clipboard.writeText(v); }catch(_){}
      btn.classList.add('copied'); btn.innerHTML=_SVG_CHECK;
      setTimeout(function(){ btn.classList.remove('copied'); btn.innerHTML=_SVG_COPY; },1200);
    });
    field.appendChild(btn);
  });
}
function renderInfoPane(){
  if(!activeProfileName)return;
  var prof=curClient(),g=document.getElementById('infoGrid');if(!prof)return;g.innerHTML='';

  // Derive first/last from stored fields or split activeProfileName as fallback
  var storedFirst=prof.firstName||'';
  var storedLast=prof.lastName||'';
  if(!storedFirst&&!storedLast){
    var parts=activeProfileName.split(' ');
    storedFirst=parts[0]||'';storedLast=parts.slice(1).join(' ')||'';
  }

  function mkField(id,label,val,full){
    var d=document.createElement('div');d.className='info-field'+(full?' full':'');
    // autocomplete=off: keep PHI (DL, phone, email, address, medicaid id) out of the
    // browser's form-autofill store, which lives outside the app and survives the idle-wipe.
    d.innerHTML='<label for="'+id+'">'+label+'</label><input id="'+id+'" value="'+esc(val)+'" autocomplete="off" oninput="unsavedChanges=true;">';
    g.appendChild(d);
  }
  function mkDivider(label){
    var div=document.createElement('div');div.className='form-section-divider full';div.innerHTML='<span>'+label+'</span>';g.appendChild(div);
  }

  var dName=document.createElement('div');dName.className='info-field-row full';dName.style.gridTemplateColumns='1fr 1fr 1fr';
  dName.innerHTML='<div class="info-field"><label for="ei-first">First Name *</label><input id="ei-first" value="'+esc(storedFirst)+'" oninput="unsavedChanges=true;"></div>'+
    '<div class="info-field"><label for="ei-middle">Middle Name</label><input id="ei-middle" value="'+esc(prof.middleName||'')+'" oninput="unsavedChanges=true;"></div>'+
    '<div class="info-field"><label for="ei-last">Last Name *</label><input id="ei-last" value="'+esc(storedLast)+'" oninput="unsavedChanges=true;"></div>';
  g.appendChild(dName);

  var dNickSt=document.createElement('div');dNickSt.className='info-field-row full';
  dNickSt.innerHTML='<div class="info-field"><label for="ei-nickname">Nickname / Goes By</label><input id="ei-nickname" value="'+esc(prof.nickname||'')+'" oninput="unsavedChanges=true;"></div>'+
    '<div class="info-field"><label for="ei-status">Client Status</label><select id="ei-status">'+
      ['active','inactive','lost','terminated','archived'].map(function(s){return '<option value="'+s+'"'+((prof.clientStatus||'active')===s?' selected':'')+'>'+esc(clientStatusLabel(s))+'</option>';}).join('')+
    '</select></div>';
  g.appendChild(dNickSt);

  mkField('ei-medicaid','Medicaid ID',prof.medicaidId||'',false);
  mkField('ei-medicare','Medicare #',prof.medicare||'',false);
  // Program (CHAMPS vs Managed-Care carrier). Absent = champs. Carrier shows carrier + member #.
  var _pg=prof.program||'champs';
  var dProg=document.createElement('div');dProg.className='info-field-row full';dProg.style.gridTemplateColumns='1fr 1fr 1fr';
  dProg.innerHTML='<div class="info-field"><label for="ei-program">Program</label><select id="ei-program" onchange="unsavedChanges=true;eiProgramToggle();">'+
      '<option value="champs"'+(_pg!=='carrier'?' selected':'')+'>MDHHS (CHAMPS)</option>'+
      '<option value="carrier"'+(_pg==='carrier'?' selected':'')+'>Carrier (Managed Care)</option>'+
    '</select></div>'+
    '<div class="info-field" id="ei-carrier-wrap"><label for="ei-carrier">Carrier</label><select id="ei-carrier" onchange="unsavedChanges=true;">'+
      _selOpts([['','— Select carrier —'],['Humana','Humana'],['Priority Health','Priority Health'],['Aetna','Aetna'],['UnitedHealthcare','UnitedHealthcare'],['HAP','HAP'],['Molina','Molina'],['Meridian','Meridian'],['Other','Other']],prof.carrier)+
    '</select></div>'+
    '<div class="info-field" id="ei-member-wrap"><label for="ei-member">Member #</label><input id="ei-member" value="'+esc(prof.memberId||'')+'" autocomplete="off" oninput="unsavedChanges=true;"></div>';
  g.appendChild(dProg);
  eiProgramToggle();
  // Date of Birth — needed on DHS-390 / MDHHS-6200 / MSA-4676 state forms
  var dDob=document.createElement('div');dDob.className='info-field';
  dDob.innerHTML='<label for="ei-dob">Date of Birth <span style="font-weight:400;font-size:11px;color:#5B5B5B;">(double-click to copy)</span></label><input id="ei-dob" type="date" value="'+esc(prof.dob||'')+'" autocomplete="off" oninput="unsavedChanges=true;" ondblclick="_copyField(this,\'mdy\')" title="Double-click to copy as MM/DD/YYYY">';
  g.appendChild(dDob);
  var dGender=document.createElement('div');dGender.className='info-field';
  var gv=prof.gender||'';
  dGender.innerHTML='<label for="ei-gender">Gender</label><select id="ei-gender" onchange="unsavedChanges=true;">'+
    _selOpts([['','—'],['Male','Male'],['Female','Female']],gv)+
  '</select>';
  g.appendChild(dGender);
  _ensureLangList();
  var dLang=document.createElement('div');dLang.className='info-field';
  dLang.innerHTML='<label for="ei-lang">Preferred Language</label><input id="ei-lang" list="lang-list" maxlength="60" autocomplete="off" placeholder="Type to search" value="'+esc(prof.preferredLanguage||'')+'" oninput="unsavedChanges=true;" onblur="langNormalize(this)">';
  g.appendChild(dLang);
  // Hourly Rate: numeric-guarded (formatRate) like caregiver pay, so it can't hold
  // free text (defense-in-depth alongside the esc() on the overview render).
  var dRate=document.createElement('div');dRate.className='info-field';
  dRate.innerHTML='<label for="ei-rate">Hourly Rate</label><input id="ei-rate" value="'+esc(prof.hourlyRate||'')+'" inputmode="decimal" oninput="formatRate(this);unsavedChanges=true;">';
  g.appendChild(dRate);
  mkField('ei-dl',"Driver's License #",prof.driversLicense||'',false);
  // SSN masked by default; reveals on focus, re-masks a few seconds after blur (#9).
  // Double-click copies the 9 digits with no dashes (#6).
  var dSsn=document.createElement('div');dSsn.className='info-field';
  dSsn.innerHTML='<label for="ei-ssn">Social Security # <span style="font-weight:400;font-size:11px;color:#5B5B5B;">(double-click to copy, no dashes)</span></label>'+
    '<input id="ei-ssn" type="password" autocomplete="off" maxlength="11" placeholder="'+(prof.ssnLast4&&!prof.ssn?('•••-••-'+esc(prof.ssnLast4)+' — click to show'):'XXX-XX-XXXX')+'" value="'+esc(prof.ssn||'')+'" oninput="formatSSN(this);unsavedChanges=true;" onfocus="_revealClientSsnField(this,\''+escJsAttr(_curRef()||'')+'\')" onblur="_maskSecretSoon(this)" ondblclick="_copyField(this,\'digits\')" title="Double-click to copy without dashes">';
  g.appendChild(dSsn);
  mkField('ei-phone','Client Phone',prof.phone||'',false);
  mkField('ei-home-phone','Home Phone',prof.homePhone||'',false);
  mkField('ei-cemail','Client Email',prof.clientEmail||'',false);
  mkField('ei-street','Street',prof.street||'',true);

  var dCityState=document.createElement('div');dCityState.className='info-field-row full';
  dCityState.innerHTML='<div class="info-field"><label for="ei-zip">ZIP</label><input id="ei-zip" value="'+esc(prof.zip||'')+'" oninput="unsavedChanges=true;lookupZip(\'ei-zip\',\'ei-city\',\'ei-state\',\'ei-county\')"></div>'+
    '<div class="info-field"><label for="ei-city">City</label><input id="ei-city" value="'+esc(prof.city||'')+'" oninput="unsavedChanges=true;"></div>';
  g.appendChild(dCityState);

  var dZipCounty=document.createElement('div');dZipCounty.className='info-field-row full';
  dZipCounty.innerHTML='<div class="info-field"><label for="ei-state">State</label><input id="ei-state" value="'+esc(prof.state||'')+'" oninput="unsavedChanges=true;"></div>'+
    '<div class="info-field"><label for="ei-county">County</label><input id="ei-county" value="'+esc(prof.county||'')+'" oninput="unsavedChanges=true;"></div>';
  g.appendChild(dZipCounty);

  mkDivider('Assignments');

  // Service Start Date — moved ABOVE caregiver per user
  var dStart=document.createElement('div');dStart.className='info-field full';
  dStart.innerHTML='<label for="ei-start-date">Service Start Date <span style="font-weight:400;font-size:11px;color:#5B5B5B;">(prevents missing-invoice warnings for months before this date)</span></label><input type="date" id="ei-start-date" value="'+esc(prof.startDate||'')+'" oninput="unsavedChanges=true;" ondblclick="_copyField(this,\'mdy\')" title="Double-click to copy as MM/DD/YYYY">';
  g.appendChild(dStart);

  // Assigned Caregiver — full width, with Open button (now matches the Caseworker layout below)
  var cgName='';var cgsMap=getCaregivers();if(prof.caregiverId&&cgsMap[prof.caregiverId])cgName=cgsMap[prof.caregiverId].name;
  var dCg=document.createElement('div');dCg.className='info-field full';
  dCg.innerHTML='<label for="ei-caregiver-search">Assigned Caregiver</label>'+
    '<div style="display:flex;align-items:center;gap:6px;position:relative;">'+
      '<div style="flex:1;position:relative;">'+
        '<input id="ei-caregiver-search" placeholder="Click to browse, or type to search…" maxlength="80" autocomplete="off" value="'+esc(cgName)+'" oninput="cgSearch(this,\'ei-caregiver-val\',\'ei-caregiver-drop\');unsavedChanges=true;" onfocus="cgSearch(this,\'ei-caregiver-val\',\'ei-caregiver-drop\')" onblur="setTimeout(function(){var d=document.getElementById(\'ei-caregiver-drop\');if(d)d.style.display=\'none\';},200)" style="width:100%;padding:7px 10px;border:1px solid #C8C8C8;border-radius:5px;font-size:13px;font-family:inherit;outline:none;">'+
        '<input type="hidden" id="ei-caregiver-val" value="'+esc(prof.caregiverId||'')+'">'+
        '<div id="ei-caregiver-drop" style="display:none;position:absolute;top:100%;left:0;right:0;background:#fff;border:1px solid #C8C8C8;border-radius:0 0 6px 6px;z-index:200;max-height:180px;overflow-y:auto;box-shadow:0 4px 12px rgba(0,0,0,0.1);"></div>'+
      '</div>'+
      (prof.caregiverId?'<button class="btn-open" onclick="navCaregivers();setTimeout(function(){openCgDetail(\''+escJsAttr(prof.caregiverId)+'\');},50)">Open ↗</button>':'')+
    '</div>';
  g.appendChild(dCg);
  // Live-In on its own row (was cramped beside the caregiver box, making it narrower)
  var dLiveIn=document.createElement('div');dLiveIn.className='info-field full';
  dLiveIn.innerHTML='<label style="display:flex;align-items:center;gap:6px;cursor:pointer;font-weight:500;margin:0;"><input type="checkbox" id="ei-live-in" '+(prof.liveIn?'checked':'')+' onchange="unsavedChanges=true;" style="width:14px;height:14px;cursor:pointer;"> Live-In Caregiver</label>'+
    '<label style="display:flex;align-items:center;gap:6px;cursor:pointer;font-weight:500;margin:6px 0 0;"><input type="checkbox" id="ei-no-bday" '+(prof.noBirthdayEmail?'checked':'')+' onchange="unsavedChanges=true;" style="width:14px;height:14px;cursor:pointer;"> Don\'t send birthday email</label>';
  g.appendChild(dLiveIn);

  // Caseworker — full width. Open resolves by id OR by matching name, so a caseworker stored as a
  // plain name (legacy data with no caseworkerId) still gets an Open button.
  var cwName=prof.worker||'';
  var cwRecOpen=_clientCaseworker(prof);
  var cwOpenId=cwRecOpen?cwRecOpen.id:'';
  var dCw=document.createElement('div');dCw.className='info-field full';
  dCw.innerHTML='<label for="ei-worker-search">Caseworker</label>'+
    '<div style="display:flex;align-items:center;gap:6px;position:relative;">'+
      '<div style="flex:1;position:relative;">'+
        '<input id="ei-worker-search" placeholder="Click to browse, or type to search…" maxlength="80" autocomplete="off" value="'+esc(cwName)+'" oninput="cwSearch(this,\'ei-worker-val\',\'ei-worker-drop\');unsavedChanges=true;" onfocus="cwSearch(this,\'ei-worker-val\',\'ei-worker-drop\')" onblur="setTimeout(function(){var d=document.getElementById(\'ei-worker-drop\');if(d)d.style.display=\'none\';},200)" style="width:100%;padding:7px 10px;border:1px solid #C8C8C8;border-radius:5px;font-size:13px;font-family:inherit;outline:none;">'+
        '<input type="hidden" id="ei-worker-val" value="'+esc(prof.caseworkerId||'')+'">'+
        '<div id="ei-worker-drop" style="display:none;position:absolute;top:100%;left:0;right:0;background:#fff;border:1px solid #C8C8C8;border-radius:0 0 6px 6px;z-index:200;max-height:180px;overflow-y:auto;box-shadow:0 4px 12px rgba(0,0,0,0.1);"></div>'+
      '</div>'+
      (cwOpenId?'<button class="btn-open" onclick="navCaseworkers();setTimeout(function(){openCwDetail(\''+escJsAttr(cwOpenId)+'\');},50)">Open ↗</button>':'')+
    '</div>';
  g.appendChild(dCw);
  wireCopyableFields('infoGrid');
  _markOpened(g);
  _formOpened('client',_curRef(),prof);
}
// The form remembers what each field showed when it opened, so Save writes only the fields this person
// changed. A field someone else changed meanwhile keeps their value instead of this form's stale one.
function _markOpened(root){
  if(!root||!root.querySelectorAll)return;
  root.querySelectorAll('input,select,textarea').forEach(function(el){
    if(el.id) el.dataset.opened = el.type==='checkbox' ? String(el.checked) : String(el.value);
  });
}
// What is being saved becomes the "opened" value, so changing a field back afterwards counts as a change.
// A save that fails puts the old one back.
function _saveOpened(root,pr){
  var was=[];
  if(root&&root.querySelectorAll)root.querySelectorAll('input,select,textarea').forEach(function(el){
    if(!el.id||el.dataset.opened===undefined)return;
    var now=el.type==='checkbox'?String(el.checked):String(el.value);
    if(now!==el.dataset.opened){ was.push([el,'opened',el.dataset.opened,now]); el.dataset.opened=now; }
  });
  _undoIfFailed(was,pr);
}
// The same for an SSN or password field, whose baseline is the value fetched from the server.
function _saveFetched(el,value,pr){
  if(!el||!value)return;
  var old=el.dataset.fetched||''; el.dataset.fetched=value;
  _undoIfFailed([[el,'fetched',old,value]],pr);
}
function _undoIfFailed(was,pr){
  Promise.resolve(pr).catch(function(){ was.forEach(function(w){ if(w[0].dataset[w[1]]===w[3])w[0].dataset[w[1]]=w[2]; }); });
}
// The record each profile form was filled from. Save compares it with the record now, so a refresh or
// another person's save while the form was open is neither overwritten nor sent back.
var _formOpen={};
function _formOpened(kind,key,rec){
  var c={}; Object.keys(rec||{}).forEach(function(k){ if(k.charAt(0)!=='_'&&k!=='ssn'&&k!=='miloginPassword'&&(rec[k]==null||typeof rec[k]!=='object'))c[k]=rec[k]; });
  _formOpen[kind]={key:key,rec:c};
}
// rec: the record with the form written over it; now: the same record before that. Fields this form did not
// change keep the newer value. Returns the fields both people changed.
function _formClash(kind,key,now,rec,derived){
  var o=_formOpen[kind], out=[], v=function(x){return x==null?'':String(x);};
  if(!o||o.key!==key)return out;
  Object.keys(rec).forEach(function(k){
    if(k.charAt(0)==='_'||k==='miloginPassword'||derived.indexOf(k)>=0||(rec[k]&&typeof rec[k]==='object'))return;
    var a=v(rec[k]), n=v(now[k]), b=v(o.rec[k]);
    if(k==='ssn'){ if(a&&a!==n&&v(now.ssnLast4)!==v(o.rec.ssnLast4))out.push(k); return; }
    if(a===n||n===b)return;
    if(a===b)rec[k]=now[k]; else out.push(k);
  });
  return out;
}
var _FIELD_NAMES={dob:'date of birth',ssn:'Social Security number',worker:'caseworker',caseworkerId:'caseworker',caregiverId:'caregiver',supervisor_id:'supervisor',clientStatus:'status',emptype:'employment type',org:'organization'};
function _askFormClash(fields,now,rec,onMine){
  var show=function(k,x){ if(k==='caregiverId')x=(getCaregivers()[x]||{}).name||x; if(k==='supervisor_id')x=(getSupervisors()[x]||{}).name||x; return '“'+(x==null||x===''?'blank':x)+'”'; };
  if(fields.indexOf('worker')>=0)fields=fields.filter(function(k){return k!=='caseworkerId';});
  showConfirm('Someone else changed this while you had the form open:\n\n'+fields.map(function(k){
      var name=_FIELD_NAMES[k]||k.replace(/_/g,' ').replace(/([A-Z])/g,' $1').toLowerCase();
      return '• '+name+(k==='ssn'||k==='caseworkerId'?'':': now '+show(k,now[k])+', yours '+show(k,rec[k]));
    }).join('\n')+'\n\nNothing is saved yet. Use yours to replace theirs, or go back and change the form.',
    onMine,{title:'Changed by someone else',okText:'Use mine',danger:true,cancelText:'Go back'});
}
function _putBack(rec,snap){ Object.keys(rec).forEach(function(k){ if(!(k in snap))delete rec[k]; }); Object.assign(rec,snap); }
function _touched(el){
  if(!el)return false;
  if(!el.dataset||el.dataset.opened===undefined)return true;   // no record of what it showed: treat as changed
  return (el.type==='checkbox' ? String(el.checked) : String(el.value)) !== el.dataset.opened;
}
// Editable task rows for the Authorization section.
function _renderAuthTaskRows(tasks){
  var host=document.getElementById('ei-auth-tasks'); if(!host)return; host.innerHTML='';
  if(!tasks||!tasks.length){ _authAddTaskRow(); return; }
  tasks.forEach(function(t){_authAddTaskRow(t);});
}
function _authAddTaskRow(t){
  t=t||{};
  var host=document.getElementById('ei-auth-tasks'); if(!host)return;
  var row=document.createElement('div');
  row.className='ei-auth-task-row';
  row.style.cssText='display:grid;grid-template-columns:1.7fr 0.9fr 1.4fr 0.9fr 0.9fr 24px;gap:6px;margin-bottom:5px;align-items:center;';
  // min-width:0 lets each input shrink to its grid track instead of forcing the row wider than
  // the card (the cause of the overflow + header misalignment).
  var s=' style="min-width:0;width:100%;box-sizing:border-box;"';
  row.innerHTML=
    '<input class="ei-at-task" placeholder="Task" value="'+esc(t.task||'')+'"'+s+'>'+
    '<input class="ei-at-perDay" placeholder="HH:MM" value="'+esc(t.perDay||'')+'"'+s+'>'+
    '<input class="ei-at-freq" placeholder="e.g. 7 days per week" value="'+esc(t.freq||'')+'"'+s+'>'+
    '<input class="ei-at-perMonth" placeholder="HH:MM" value="'+esc(t.perMonth||'')+'"'+s+'>'+
    '<input class="ei-at-amount" placeholder="$" value="'+esc(t.amount!=null?String(t.amount):'')+'" inputmode="decimal"'+s+'>'+
    '<button type="button" class="btn btn-secondary btn-sm" title="Remove" onclick="this.parentNode.remove();" style="padding:2px 4px;min-width:0;">×</button>';
  host.appendChild(row);
}
// Reassessment due = effective + 6 months, advanced in 6-month steps to the next date on/after today
// (MDHHS reviews every 6 months), so an old form yields the upcoming review. refDate is for tests.
function _nextReassessment(effMdy, refDate){
  var p=String(effMdy||'').split('/'); if(p.length!==3)return '';
  var y=+p[2], mi=(+p[0])-1, day=+p[1];
  if(isNaN(y)||isNaN(mi)||isNaN(day))return '';
  var ref=refDate||new Date(); ref=new Date(ref.getFullYear(),ref.getMonth(),ref.getDate());
  var d=new Date(y,mi+6,day);            // first reassessment (effective + 6 months)
  var guard=0;
  while(d<ref && guard++<400){ d=new Date(d.getFullYear(),d.getMonth()+6,d.getDate()); }
  return ('0'+(d.getMonth()+1)).slice(-2)+'/'+('0'+d.getDate()).slice(-2)+'/'+d.getFullYear();
}
function _fillReassess(){
  var eff=(document.getElementById('ei-auth-eff').value||'').trim();
  var next=_nextReassessment(eff);
  if(!next){showAlert('Enter the effective date first (MM/DD/YYYY).');return false;}
  document.getElementById('ei-auth-reassess').value=next;
  unsavedChanges=true; return false;
}
// Auto-fill reassessment = effective + 6 months when the user finishes entering the effective
// date, but only if reassessment is still blank (never clobber a value they typed).
function _autoReassessFromEff(){
  var eff=(document.getElementById('ei-auth-eff').value||'').trim();
  var re=document.getElementById('ei-auth-reassess');
  var p=eff.split('/');
  if(re && !re.value.trim() && p.length===3 && p[2].length===4){
    var next=_nextReassessment(eff);
    if(next) re.value=next;
  }
}
function _mdyToYmd(mdy){var p=String(mdy||'').split('/');if(p.length!==3)return '';return p[2]+'-'+('0'+p[0]).slice(-2)+'-'+('0'+p[1]).slice(-2);}
// 1st of the effective month as YYYY-MM-01 (the usual service start date on a DHS-1210).
function _firstOfEffectiveMonth(effMdy){var p=String(effMdy||'').split('/');if(p.length!==3)return '';return p[2]+'-'+('0'+p[0]).slice(-2)+'-01';}
// Approved time as HH:MM (e.g. 29:47), matching the DHS-1210. Empty when no hours set.
// Numbers only: this goes into the page as is.
function _authHM(a){
  if(!a||a.hours==null||a.hours==='')return '';
  var h=Number(a.hours), m=Number(a.minutes||0);
  return isFinite(h)&&isFinite(m)?h+':'+('0'+m).slice(-2):'';
}
// Parse "HH:MM" (or plain hours) back to {hours,minutes}.
function _parseHM(v){ v=String(v||'').trim(); if(!v)return {hours:null,minutes:null}; var p=v.split(':'); var h=parseInt(p[0]); var m=p.length>1?parseInt(p[1]):0; return {hours:isNaN(h)?null:h, minutes:isNaN(m)?0:m}; }
// ── Authorization tab — read-only display by default; Edit reveals the form ──
function renderAuthPane(edit){
  if(!activeProfileName)return;
  var host=document.getElementById('authContent'); if(!host)return;
  var prof=curClient(); if(!prof)return;
  // Managed-care (carrier) clients don't use the DHS-1210 / CRM invoicing path — they get a weekly unit schedule.
  if(isCarrierClient(prof)){ host.innerHTML=edit?_carrierAuthEditHtml(prof):_carrierAuthViewHtml(prof); return; }
  var a=prof.authorization;
  if(edit){ host.innerHTML=_authEditHtml(a||{}); _renderAuthTaskRows((a&&a.tasks)||[]); return; }
  if(!a || (a.hours==null && !(a.tasks&&a.tasks.length) && !a.effectiveDate)){
    host.innerHTML='<div class="form-card" style="max-width:640px;text-align:center;padding:28px;">'+
      '<div style="font-size:13px;color:#5B5B5B;margin-bottom:12px;">No DHS-1210 authorization on file for this client yet.</div>'+
      '<button class="btn btn-primary" onclick="importDHS1210()">Import DHS-1210 / MDHHS-6064</button>'+
      '<div style="font-size:11px;color:#5B5B5B;margin-top:10px;">or <a href="#" onclick="renderAuthPane(true);return false;">enter it manually</a></div>'+
    '</div>';
    return;
  }
  var dueTxt='',dueColor='#222222';
  if(a.reassessDate){var dp=a.reassessDate.split('/');if(dp.length===3){var dd=new Date(+dp[2],(+dp[0])-1,+dp[1]);var days=Math.floor((dd-new Date())/86400000);
    if(days<0){dueTxt=' · overdue';dueColor='#B91C1C';}else if(days<=30){dueTxt=' · '+days+' days';dueColor='#92400E';}}}
  var kv=function(l,v,color){return '<div style="display:flex;justify-content:space-between;gap:16px;padding:6px 0;border-bottom:1px solid #F3F3F3;"><span style="color:#5B5B5B;font-size:13px;">'+l+'</span><span style="font-weight:600;color:'+(color||'#222222')+';font-size:13px;">'+v+'</span></div>';};
  var _sheetTasks=_taskSheetPaddedTasks(a.tasks, (a.hours!=null)?(a.hours*60+(a.minutes||0)):0);
  var rows=_sheetTasks.map(function(t){
    return '<tr><td style="padding:4px 8px;">'+esc(t.task||'')+'</td><td style="padding:4px 8px;color:#5B5B5B;">'+esc(t.perDay||'—')+'</td><td style="padding:4px 8px;color:#5B5B5B;">'+esc(t.freq||'')+'</td><td style="padding:4px 8px;text-align:right;">'+esc(t.perMonth||'')+'</td><td style="padding:4px 8px;text-align:right;">'+(t.amount!=null?'$'+Number(t.amount).toFixed(2):'—')+'</td></tr>';
  }).join('');
  // First invoice: offer it when there's no invoice yet for the authorization's effective month.
  var _effPeriod=_effectivePeriod(a);
  var _canCreateInv=_effPeriod && !((prof.invoices||[]).some(function(i){return i&&_samePeriod(i.billingPeriod,_effPeriod);}));
  host.innerHTML='<div class="form-card" style="max-width:720px;">'+
    '<div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:14px;gap:10px;flex-wrap:wrap;">'+
      '<h3 style="margin:0;">Authorization ('+esc(a.formType||'DHS-1210')+')</h3>'+
      '<div style="display:flex;gap:8px;flex-wrap:wrap;">'+
        (_canCreateInv?'<button class="btn btn-primary btn-sm" onclick="createFirstInvoiceFromAuth()">Create '+esc(_effPeriod)+' invoice</button>':'')+
        ((a.tasks&&a.tasks.length)?'<button class="btn btn-secondary btn-sm" onclick="shareCaregiverTaskImage()" title="Copy the task chart (with times) as an image — paste into Messages or Mail">Task chart image</button>':'')+
        ((a.tasks&&a.tasks.length)?'<button class="btn btn-secondary btn-sm" onclick="exportCaregiverTaskSheet()" title="Open the printable task sheet (Print / Save PDF)">Task sheet (print/PDF)</button>':'')+
        '<button class="btn btn-secondary btn-sm" onclick="importDHS1210()">Import DHS-1210 / MDHHS-6064</button>'+
        '<button class="btn btn-secondary btn-sm" onclick="renderAuthPane(true)">Edit</button>'+
      '</div>'+
    '</div>'+
    '<div style="display:grid;grid-template-columns:1fr 1fr;gap:0 24px;">'+
      kv('Approved / month', _authHM(a)||'—')+
      kv('Provider rate', (a.rate!=null&&a.rate!=='')?'$'+esc(String(a.rate))+'/hr':'—')+
      kv('Effective', esc(a.effectiveDate||'—'))+
      (a.prior||[]).map(function(x){return kv('Earlier approval, from '+esc(x.effectiveDate||'—'), esc(_authHM(x)||'—'));}).join('')+
      kv('Reassessment due', esc(a.reassessDate||'—')+dueTxt, dueColor)+
      kv('Monthly total', (a.total!=null&&a.total!=='')?'$'+esc(Number(a.total).toFixed(2)):'—')+
      kv('Caseworker (ASW)', esc(a.aswName||prof.worker||'—'))+
    '</div>'+
    (rows?'<div style="font-size:11px;font-weight:700;text-transform:uppercase;letter-spacing:.5px;color:#5B5B5B;margin:18px 0 4px;">Tasks</div>'+
      '<table style="width:100%;border-collapse:collapse;font-size:12px;"><thead><tr style="color:#5B5B5B;text-align:left;font-size:9px;text-transform:uppercase;letter-spacing:.3px;"><th style="padding:4px 8px;">Task</th><th style="padding:4px 8px;">Time/Day</th><th style="padding:4px 8px;">Number of Days</th><th style="padding:4px 8px;text-align:right;">Time/Month</th><th style="padding:4px 8px;text-align:right;">Amount</th></tr></thead><tbody>'+rows+'</tbody></table>':'')+
    (a.importedAt?'<div style="font-size:10px;color:#5B5B5B;margin-top:14px;">Imported '+esc(a.importedAt)+(a.sourceFile?' · '+esc(a.sourceFile):'')+'</div>':'')+
  '</div>';
}
function _authEditHtml(a){
  return '<div class="form-card" style="max-width:720px;">'+
    '<div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:10px;gap:10px;flex-wrap:wrap;">'+
      '<h3 style="margin:0;">Edit Authorization</h3>'+
      '<button type="button" class="btn btn-secondary btn-sm" onclick="importDHS1210()">Import DHS-1210 / MDHHS-6064</button>'+
    '</div>'+
    '<div class="info-field-row" style="grid-template-columns:1fr 1fr;margin-bottom:16px;">'+
      '<div class="info-field"><label for="ei-auth-permonth">Approved Hours / Month <span style="font-weight:400;font-size:10px;color:#5B5B5B;">(HH:MM)</span></label><input id="ei-auth-permonth" placeholder="HH:MM" value="'+esc(_authHM(a))+'"></div>'+
      '<div class="info-field"><label for="ei-auth-rate">Rate ($/hr)</label><input id="ei-auth-rate" value="'+esc(a.rate!=null?String(a.rate):'')+'" inputmode="decimal"></div>'+
    '</div>'+
    '<div class="info-field-row" style="grid-template-columns:1fr 1fr;margin-bottom:16px;">'+
      '<div class="info-field"><label for="ei-auth-eff">Effective <span style="font-weight:400;font-size:10px;color:#5B5B5B;">(MM/DD/YYYY)</span></label><input id="ei-auth-eff" placeholder="MM/DD/YYYY" value="'+esc(a.effectiveDate||'')+'" onchange="_autoReassessFromEff()"></div>'+
      '<div class="info-field"><label for="ei-auth-reassess">Reassessment due <span style="font-weight:400;font-size:10px;color:#5B5B5B;">(MM/DD/YYYY)</span></label><input id="ei-auth-reassess" placeholder="MM/DD/YYYY" value="'+esc(a.reassessDate||'')+'">'+
        '<button type="button" onclick="_fillReassess()" style="margin-top:5px;font-size:10px;background:none;border:none;color:#55232C;text-decoration:underline;cursor:pointer;padding:0;">Set to 6 months after effective</button></div>'+
    '</div>'+
    '<div class="info-field" style="margin-bottom:16px;"><label for="ei-auth-total">Monthly Total ($)</label><input id="ei-auth-total" value="'+esc(a.total!=null?String(a.total):'')+'" inputmode="decimal"></div>'+
    '<div style="margin-top:14px;">'+
      '<div style="font-size:11px;font-weight:700;text-transform:uppercase;letter-spacing:.5px;color:#5B5B5B;margin-bottom:6px;">Tasks</div>'+
      '<div style="display:grid;grid-template-columns:1.7fr 0.9fr 1.4fr 0.9fr 0.9fr 24px;gap:6px;margin-bottom:5px;font-size:9px;font-weight:700;text-transform:uppercase;letter-spacing:.3px;color:#5B5B5B;">'+
        '<span style="min-width:0;overflow:hidden;">Task</span><span style="min-width:0;overflow:hidden;">Time/Day</span><span style="min-width:0;overflow:hidden;">Number of Days</span><span style="min-width:0;overflow:hidden;">Time/Month</span><span style="min-width:0;overflow:hidden;">Amount</span><span></span>'+
      '</div>'+
      '<div id="ei-auth-tasks"></div>'+
      '<button type="button" class="btn btn-secondary btn-sm" onclick="_authAddTaskRow()" style="margin-top:6px;font-size:11px;">+ Add task</button>'+
    '</div>'+
    '<div style="display:flex;gap:8px;margin-top:16px;align-items:center;">'+
      '<button class="btn btn-primary" onclick="saveAuthPane()">Save</button>'+
      '<button class="btn btn-secondary" onclick="renderAuthPane(false)">Cancel</button>'+
      ((a&&a.hours!=null)?'<button class="btn btn-danger btn-sm" onclick="_clearAuth()" style="margin-left:auto;">Remove authorization</button>':'')+
    '</div>';
}
function _authNotSaved(e){
  showAlert('The authorization is NOT saved on the server: '+((e&&e.message)||'no answer')+'\n\n'+(_isConflict(e)
    ? 'Reload to see the current one, then enter yours again. No reminder was changed.'
    : 'It is on this screen only. Press Retry on the red notice; the reminder and any PDF follow once it saves.'),{title:'Authorization not saved',danger:true});
}
function saveAuthPane(){
  if(!activeProfileName)return;
  var ref=_curRef(), rec=curClient(); if(!rec)return;
  var tasks=[];
  document.querySelectorAll('#ei-auth-tasks .ei-auth-task-row').forEach(function(r){
    var tk=(r.querySelector('.ei-at-task').value||'').trim();
    var pd=(r.querySelector('.ei-at-perDay').value||'').trim();
    var fq=(r.querySelector('.ei-at-freq').value||'').trim();
    var pm=(r.querySelector('.ei-at-perMonth').value||'').trim();
    var am=(r.querySelector('.ei-at-amount').value||'').trim();
    if(tk||pd||fq||pm||am)tasks.push({task:tk,perDay:pd,freq:fq,perMonth:pm,amount:am!==''?parseFloat(am):null});
  });
  var hm=_parseHM(document.getElementById('ei-auth-permonth').value);
  var re=(document.getElementById('ei-auth-reassess').value||'').trim();
  var eff=(document.getElementById('ei-auth-eff').value||'').trim(), ed=_ymd(eff);
  if(eff&&(!ed||!_periodNorm(ed.m+'/'+ed.y)||ed.d<1||ed.d>daysIn(ed.m,ed.y))){
    showAlert('“'+eff+'” is not a date. Enter the effective date as MM/DD/YYYY. Nothing was saved.',{title:'Check the effective date'});return;
  }
  if(ed)eff=_padMin(ed.m)+'/'+_padMin(ed.d)+'/'+ed.y;
  var was=rec.authorization||{}, next=Object.assign({},was,{
    hours:hm.hours, minutes:hm.minutes,
    effectiveDate:eff,
    reassessDate:re, rate:(document.getElementById('ei-auth-rate').value||'').trim(),
    total:(function(v){return v!==''?parseFloat(v):'';})((document.getElementById('ei-auth-total').value||'').trim()),
    tasks:tasks,
  });
  var save=function(renewal){
    var r2=_recOf(ref); if(!r2){showAlert('That client is no longer in the list, so nothing was saved.');return;}
    if(renewal)next.prior=_priorApprovals(was,next);
    r2.authorization=next;
    _whenSaved(ref,_saveClientRef(ref),function(){
      _syncReassessTask(ref, re);
      _auditClientRef(ref,'Authorization (DHS-1210) updated'+(renewal?' (renewal; earlier approval kept)':''));
      if(typeof showToast==='function')showToast('✓ Authorization saved');
    },_authNotSaved);
    if(_isCurClient(ref))renderAuthPane(false);
  };
  // A later month is either a renewal or a corrected date, and only the owner knows which.
  if(_authHasHours(was)&&_authPeriodNum(was)!=null&&_authPeriodNum(next)>_authPeriodNum(was)){
    showConfirm('The effective date moved from '+was.effectiveDate+' to '+next.effectiveDate+'. Is this a new approval?\n\n'+
      '• New approval: '+_authHM(was)+' a month stays on file for the months before '+_effectivePeriod(next)+'.\n'+
      '• Fixing the date: the earlier date was a mistake and is replaced.',
      function(){save(true);},{title:'New approval or a correction?',okText:'New approval',danger:false,extraText:'Fixing the date',onExtra:function(){save(false);}});
    return;
  }
  save(false);
}
function _clearAuth(){
  // Capture the client before the dialog, or navigating away first would remove another client's
  // authorization, the thing that makes a client billable.
  // Held by key: a rename while the dialog is open must not move this onto someone else.
  var forClient=_curRef(), shown=activeProfileName;
  if(!forClient)return;
  showConfirm('Remove the DHS-1210 authorization from '+shown+'? The filed PDF stays in Documents.',function(){
    var rec=_recOf(forClient);
    if(!rec){ if(typeof showAlert==='function')showAlert('“'+shown+'” is no longer available — nothing was removed.'); return; }
    rec.authorization=null; _saveClientRef(forClient);
    if(typeof addAuditEntry==='function')_auditClientRef(forClient,'Authorization removed');
    if(_isCurClient(forClient))renderAuthPane(false);
  },{title:'Remove Authorization',okText:'Remove'});
}
// Renewal tasks are found by a key made from the client's id, so a renamed client or a reworded task
// never gets a second one. The server keeps one open task per key. Older tasks without a key are
// matched by client name and wording once, then given the key.
var _RENEW_TEXT={dhs:/^DHS-1210 reassessment/,carrier:/^Carrier authorization ends /};
function _renewKeys(kind,clientRef){
  var prof=_recOf(clientRef), clientName=_nameOfRef(clientRef), cid=_autoClientKey(clientName,prof,_nameIsUnique(clientName)?null:clientRef);
  return {key:'renew-'+kind+':'+cid, alt:'renew-'+kind+':'+clientName, cid:cid};
}
function _findRenewalTask(todos,kind,clientRef,open){
  var k=_renewKeys(kind,clientRef), rx=_RENEW_TEXT[kind], clientName=_nameOfRef(clientRef);
  // Name-keyed and unkeyed (older) tasks only while one client has the name.
  var uniq=_nameIsUnique(clientRef);
  var t=todos.find(function(x){return x&&(!open||!x.done)&&(x.sourceKey===k.key||(uniq&&x.sourceKey===k.alt));})
    ||todos.find(function(x){return x&&(!open||!x.done)&&!x.sourceKey&&uniq&&x.client===clientName&&rx.test(x.text||'');});
  if(t&&t.sourceKey!==k.key&&!t.done){t.sourceKey=k.key;t.recordType='client';t.recordId=k.cid;t._keyed=true;}
  return t||null;
}
// Keep a single "reassessment due" task per client in sync with the authorization date.
function _syncReassessTask(clientRef, reassessMdy){
  if(!reassessMdy)return; // don't auto-delete existing tasks if the date is cleared
  var todos=getTodos(), clientName=_nameOfRef(clientRef);
  var dueYmd=_mdyToYmd(reassessMdy);
  var text='DHS-1210 reassessment due ('+reassessMdy+')';
  var existing=_findRenewalTask(todos,'dhs',clientRef,true);
  if(existing){
    var keyed=existing._keyed; delete existing._keyed;
    if(!keyed&&existing.text===text&&existing.due===dueYmd)return;
    existing.due=dueYmd; existing.text=text; saveTodos(todos);
    if(typeof saveTaskAPI==='function')saveTaskAPI(existing);
  } else {
    // Already completed for this date: leave it. A new date gets a new task.
    if(todos.some(function(x){return x&&x.done&&x.text===text&&((x.client===clientName&&_nameIsUnique(clientRef))||x.sourceKey===_renewKeys('dhs',clientRef).key);}))return;
    var k=_renewKeys('dhs',clientRef);
    var nt={id:todoId(),text:text,client:clientName,due:dueYmd,note:'Auto-added from the DHS-1210 authorization. Review services with the client + provider.',done:false,kind:'dhs-reassess',
      category:'authorization',recordType:'client',recordId:k.cid,sourceKey:k.key,created:new Date().toLocaleString()};
    todos.unshift(nt); saveTodos(todos);
    if(typeof saveTaskAPI==='function')saveTaskAPI(nt);
  }
  if(typeof updateTaskBadge==='function')updateTaskBadge();
}
// ── Carrier authorization: a weekly unit schedule (e.g. DAAA / Priority Health T1019) ──
// The carrier authorizes per calendar month: the scheduled units falling on that month's dates.
var _CA_DAYS=['Sun','Mon','Tue','Wed','Thu','Fri','Sat'];
var _CA_MONTHS=['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'];
function _caYmdToUTC(ymd){
  var m=/^(\d{4})-(\d{2})-(\d{2})$/.exec(String(ymd||'')); if(!m)return null;
  var d=new Date(Date.UTC(+m[1],+m[2]-1,+m[3]));
  return (d.getUTCMonth()===+m[2]-1 && d.getUTCDate()===+m[3])?d:null;
}
function _caUTCToYmd(d){ return d.getUTCFullYear()+'-'+('0'+(d.getUTCMonth()+1)).slice(-2)+'-'+('0'+d.getUTCDate()).slice(-2); }
function _caYmdToMdy(ymd){ var p=String(ymd||'').split('-'); return p.length===3?(p[1]+'/'+p[2]+'/'+p[0]):''; }
function _caWeekUnits(ca){ return ((ca&&ca.week)||[]).reduce(function(s,u){return s+(+u||0);},0); }
function _caUnitMinutes(ca){ var m=+(ca&&ca.unitMinutes); return m>0?m:15; }
function _caHoursLabel(units,unitMinutes){ var t=Math.round(units*unitMinutes); return Math.floor(t/60)+'h '+(t%60)+'m'; }
function _caRate(ca){ var r=parseFloat(String((ca&&ca.rate)||'').replace(/[$,\s]/g,'')); return isNaN(r)?null:r; }
function _caAmount(units,rate){ return rate==null?null:Math.round(units*rate*100)/100; }
function _caMoney(n){ return n==null?'—':'$'+n.toFixed(2).replace(/\B(?=(\d{3})+(?!\d))/g,','); }
// Whole days from today to a YYYY-MM-DD date (negative once it has passed).
function _caDaysUntil(ymd){
  var d=_caYmdToUTC(ymd); if(!d)return null;
  var n=new Date(); return Math.round((d-Date.UTC(n.getFullYear(),n.getMonth(),n.getDate()))/86400000);
}
// One row per calendar month the schedule touches; start and end dates both count. No end date → through next month.
function _carrierAuthMonths(ca){
  var out=[]; if(!ca)return out;
  var start=_caYmdToUTC(ca.startDate); if(!start)return out;
  var end=_caYmdToUTC(ca.endDate);
  if(!end){ var n=new Date(), base=Math.max(start.getTime(),Date.UTC(n.getFullYear(),n.getMonth(),1)), b=new Date(base);
    end=new Date(Date.UTC(b.getUTCFullYear(),b.getUTCMonth()+2,0)); }
  if(end<start)return out;
  var week=ca.week||[], rate=_caRate(ca), y=start.getUTCFullYear(), mo=start.getUTCMonth();
  // At most 36 months, the latest ones: capping from the start hid this month (and its billing) once an
  // open-ended schedule had run three years.
  var span=(end.getUTCFullYear()-y)*12+(end.getUTCMonth()-mo)+1;
  if(span>36){ var skip=span-36; out.earlier=skip; mo+=skip; y+=Math.floor(mo/12); mo%=12; start=new Date(Date.UTC(y,mo,1)); }
  for(var guard=0; guard<36; guard++){
    var mStart=new Date(Date.UTC(y,mo,1)); if(mStart>end)break;
    var mEnd=new Date(Date.UTC(y,mo+1,0));
    var from=mStart<start?start:mStart, to=mEnd>end?end:mEnd, units=0;
    for(var d=new Date(from.getTime()); d<=to; d.setUTCDate(d.getUTCDate()+1)) units+=(+week[d.getUTCDay()]||0);
    out.push({ym:y+'-'+('0'+(mo+1)).slice(-2), label:_CA_MONTHS[mo]+' '+y, from:_caUTCToYmd(from), to:_caUTCToYmd(to), units:units, amount:_caAmount(units,rate)});
    if(++mo>11){mo=0;y++;}
  }
  return out;
}
// Typing posted units month after month fires saves back to back. Each POST carries the row version it read, so
// an overlapping second save 409s against the first; run them one at a time, the next one sending the latest record.
var _caSaveQueue={};
function _caQueueSave(clientRef){
  var q=_caSaveQueue[clientRef];
  if(q){ q.again=true; return q.done; }
  q=_caSaveQueue[clientRef]={again:false};
  var run=function(){
    q.again=false;
    var rec=_recOf(clientRef); if(!rec)return Promise.resolve();
    return Promise.resolve(saveProfileSP(_nameOfRef(clientRef),rec)).then(function(){ if(q.again)return run(); },function(e){ if(q.again)return run(); throw e; });
  };
  q.done=run().then(function(){ delete _caSaveQueue[clientRef]; },function(e){ delete _caSaveQueue[clientRef]; throw e; });
  q.done.catch(function(){});   // the red notice reports it when no caller does
  return q.done;
}
function _caDiffHtml(units,posted){
  if(posted==null||posted==='')return '<span style="color:#5B5B5B;">—</span>';
  var d=units-posted;
  if(d===0)return '<span style="color:#166534;font-weight:600;">✓ all posted</span>';
  return d>0?'<span style="color:#92400E;font-weight:600;">'+d+' left</span>':'<span style="color:#B91C1C;font-weight:600;">'+(-d)+' over</span>';
}
function _carrierAuthViewHtml(prof){
  var ca=prof.carrierAuth, carrier=prof.carrier||'the carrier';
  if(!ca||!ca.startDate){
    return '<div class="form-card" style="max-width:640px;text-align:center;padding:28px;">'+
      '<div style="font-size:13px;color:#5B5B5B;margin-bottom:12px;">This is a <b>managed-care</b> client ('+esc(carrier)+'). Billing is entered in the carrier’s system, not invoiced here.<br>No authorization schedule on file yet.</div>'+
      '<button class="btn btn-primary" onclick="renderAuthPane(true)">Enter authorization schedule</button>'+
    '</div>';
  }
  var um=_caUnitMinutes(ca), rate=_caRate(ca), wk=_caWeekUnits(ca);
  var kv=function(l,v,color){return '<div style="display:flex;justify-content:space-between;gap:16px;padding:6px 0;border-bottom:1px solid #F3F3F3;"><span style="color:#5B5B5B;font-size:13px;">'+l+'</span><span style="font-weight:600;color:'+(color||'#222222')+';font-size:13px;text-align:right;">'+v+'</span></div>';};
  var left=_caDaysUntil(ca.endDate), endTxt='', endColor='#222222';
  if(left!=null){ if(left<0){endTxt=' · ended';endColor='#B91C1C';} else if(left<=30){endTxt=' · '+left+' days left';endColor='#92400E';} }
  var th='padding:4px 8px;', thR=th+'text-align:right;';
  var weekRow=_CA_DAYS.map(function(_,i){ var u=+((ca.week||[])[i])||0; return '<td style="padding:6px 8px;text-align:center;border:1px solid #F3F3F3;">'+(u?u:'')+'</td>'; }).join('');
  var nowYm=new Date().getFullYear()+'-'+('0'+(new Date().getMonth()+1)).slice(-2);
  var clientArg=escJsAttr(_curRef());
  var posted=ca.posted||{};
  var caMonths=_carrierAuthMonths(ca);
  var monthRows=(caMonths.earlier?'<tr><td colspan="7" style="padding:4px 8px;font-size:11px;color:#5B5B5B;">Showing the latest 36 months; '+
    caMonths.earlier+' earlier '+(caMonths.earlier===1?'month is':'months are')+' not shown.</td></tr>':'')+caMonths.map(function(m){
    var pv=posted[m.ym], cur=m.ym===nowYm;
    return '<tr style="'+(cur?'background:#FAFAFA;':'')+'border-bottom:1px solid #F3F3F3;">'+
      '<td style="'+th+'font-weight:600;">'+esc(m.label)+(cur?' <span style="font-size:10px;color:#55232C;">(this month)</span>':'')+'</td>'+
      '<td style="'+th+'color:#5B5B5B;">'+esc(_caYmdToMdy(m.from).slice(0,5))+'–'+esc(_caYmdToMdy(m.to).slice(0,5))+'</td>'+
      '<td style="'+thR+'font-weight:600;">'+m.units+'</td>'+
      '<td style="'+thR+'">'+_caHoursLabel(m.units,um)+'</td>'+
      '<td style="'+thR+'">'+_caMoney(m.amount)+'</td>'+
      '<td style="'+thR+'"><input type="number" min="0" step="1" inputmode="numeric" aria-label="Posted units for '+esc(m.label)+'" value="'+(pv!=null?esc(String(pv)):'')+'" style="width:72px;text-align:right;" onchange="_carrierPostedChange(\''+clientArg+'\',\''+m.ym+'\','+m.units+',this.value)"></td>'+
      '<td style="'+thR+'" id="ca-diff-'+m.ym+'">'+_caDiffHtml(m.units,pv)+'</td>'+
    '</tr>';
  }).join('');
  return '<div class="form-card" style="max-width:760px;">'+
    '<div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:14px;gap:10px;flex-wrap:wrap;">'+
      '<h3 style="margin:0;">Authorization ('+esc(carrier)+')</h3>'+
      '<button class="btn btn-secondary btn-sm" onclick="renderAuthPane(true)">Edit</button>'+
    '</div>'+
    '<div style="display:grid;grid-template-columns:1fr 1fr;gap:0 24px;">'+
      kv('Procedure', esc(ca.procedure||'—'))+
      kv('Rate', rate!=null?_caMoney(rate)+'/unit · '+_caMoney(Math.round(rate*60/um*100)/100)+'/hr':'—')+
      kv('Dates', esc(_caYmdToMdy(ca.startDate))+' – '+esc(_caYmdToMdy(ca.endDate)||'no end date')+endTxt, endColor)+
      kv('Per week', wk+' units · '+_caHoursLabel(wk,um)+(rate!=null?' · '+_caMoney(_caAmount(wk,rate)):''))+
    '</div>'+
    '<div style="font-size:11px;font-weight:700;text-transform:uppercase;letter-spacing:.5px;color:#5B5B5B;margin:18px 0 6px;">Weekly schedule (units, 1 unit = '+um+' min)</div>'+
    '<div style="overflow-x:auto;"><table style="border-collapse:collapse;font-size:13px;"><thead><tr style="color:#5B5B5B;font-size:10px;text-transform:uppercase;">'+
      _CA_DAYS.map(function(d){return '<th style="padding:4px 8px;min-width:44px;">'+d+'</th>';}).join('')+'<th style="padding:4px 8px;">Week</th></tr></thead>'+
      '<tbody><tr>'+weekRow+'<td style="padding:6px 8px;text-align:center;border:1px solid #F3F3F3;font-weight:700;">'+wk+'</td></tr></tbody></table></div>'+
    '<div style="font-size:11px;font-weight:700;text-transform:uppercase;letter-spacing:.5px;color:#5B5B5B;margin:18px 0 6px;">By month</div>'+
    '<div style="overflow-x:auto;"><table style="width:100%;border-collapse:collapse;font-size:12px;"><thead><tr style="color:#5B5B5B;text-align:left;font-size:9px;text-transform:uppercase;letter-spacing:.3px;">'+
      '<th style="'+th+'">Month</th><th style="'+th+'">Dates</th><th style="'+thR+'">Authorized units</th><th style="'+thR+'">Hours</th><th style="'+thR+'">Amount</th><th style="'+thR+'">Posted units</th><th style="'+thR+'"></th>'+
    '</tr></thead><tbody>'+monthRows+'</tbody></table></div>'+
    '<div style="font-size:11px;color:#5B5B5B;margin-top:10px;">Authorized units are counted from the weekly schedule. If the carrier’s portal shows a different number, the portal is right — check the schedule here. Type what you posted in the carrier’s system to track what’s left.</div>'+
  '</div>';
}
function _carrierAuthEditHtml(prof){
  var ca=prof.carrierAuth||{}, week=ca.week||[];
  var f=function(id,label,val,attrs){return '<div class="info-field"><label for="'+id+'">'+label+'</label><input id="'+id+'" value="'+esc(val==null?'':String(val))+'" '+(attrs||'')+'></div>';};
  var dayCells=_CA_DAYS.map(function(d,i){
    var u=week[i];
    return '<div class="info-field" style="min-width:0;"><label for="ca-day-'+i+'">'+d+'</label><input id="ca-day-'+i+'" type="number" min="0" step="1" inputmode="numeric" value="'+(u?esc(String(u)):'')+'" oninput="_caEditTotals()" style="text-align:center;"></div>';
  }).join('');
  return '<div class="form-card" style="max-width:720px;">'+
    '<h3 style="margin:0 0 6px;">Edit Authorization ('+esc(prof.carrier||'carrier')+')</h3>'+
    '<div style="font-size:12px;color:#5B5B5B;margin-bottom:14px;">Copy it from the carrier’s service schedule. If the schedule has more than one line (e.g. Thu/Sat 12 units and the other days 10), put each day’s units in its box — add them together if two lines share a day.</div>'+
    '<div class="info-field-row" style="grid-template-columns:1fr 1fr 1fr;margin-bottom:16px;">'+
      f('ca-proc','Procedure code',ca.procedure||'','placeholder="T1019" autocomplete="off"')+
      f('ca-rate','Rate ($ per unit)',ca.rate||'','inputmode="decimal" placeholder="7.46" oninput="_caEditTotals()"')+
      f('ca-unit-min','Minutes per unit',ca.unitMinutes||15,'type="number" min="1" step="1" oninput="_caEditTotals()"')+
    '</div>'+
    '<div class="info-field-row" style="grid-template-columns:1fr 1fr;margin-bottom:16px;">'+
      f('ca-start','Start date',ca.startDate||'','type="date"')+
      f('ca-end','End date',ca.endDate||'','type="date"')+
    '</div>'+
    '<div style="font-size:11px;font-weight:700;text-transform:uppercase;letter-spacing:.5px;color:#5B5B5B;margin-bottom:6px;">Units per day</div>'+
    '<div style="display:grid;grid-template-columns:repeat(7,minmax(0,1fr));gap:6px;">'+dayCells+'</div>'+
    '<div id="ca-edit-totals" style="font-size:12px;color:#222222;margin-top:8px;"></div>'+
    '<div style="display:flex;gap:8px;margin-top:16px;align-items:center;">'+
      '<button class="btn btn-primary" onclick="saveCarrierAuthPane()">Save</button>'+
      '<button class="btn btn-secondary" onclick="renderAuthPane(false)">Cancel</button>'+
      (prof.carrierAuth?'<button class="btn btn-danger btn-sm" onclick="_clearCarrierAuth()" style="margin-left:auto;">Remove authorization</button>':'')+
    '</div>'+
  '</div>';
}
function _caReadEditForm(){
  var val=function(id){return ((document.getElementById(id)||{}).value||'').trim();};
  return { procedure:val('ca-proc'), rate:val('ca-rate').replace(/[$,\s]/g,''), unitMinutes:val('ca-unit-min'),
    startDate:val('ca-start'), endDate:val('ca-end'),
    week:_CA_DAYS.map(function(_,i){ var v=val('ca-day-'+i); return v===''?0:Number(v); }) };
}
function _caEditTotals(){
  var el=document.getElementById('ca-edit-totals'); if(!el)return;
  var ca=_caReadEditForm(), wk=_caWeekUnits(ca), rate=_caRate(ca);
  el.textContent='Per week: '+wk+' units · '+_caHoursLabel(wk,_caUnitMinutes(ca))+(rate!=null?' · '+_caMoney(_caAmount(wk,rate)):'');
}
function saveCarrierAuthPane(){
  var forClient=_curRef(); if(!forClient)return;
  var rec=_recOf(forClient); if(!rec)return;
  var ca=_caReadEditForm();
  if(ca.week.some(function(u){return !(u>=0)||Math.floor(u)!==u;})){showAlert('Units per day must be whole numbers (0 or more).');return;}
  if(!_caWeekUnits(ca)){showAlert('Enter the units for at least one day.');return;}
  if(!_caYmdToUTC(ca.startDate)){showAlert('Enter the authorization start date.');return;}
  if(ca.endDate&&!_caYmdToUTC(ca.endDate)){showAlert('The end date isn’t a valid date.');return;}
  if(ca.endDate&&ca.endDate<ca.startDate){showAlert('The end date is before the start date.');return;}
  var um=ca.unitMinutes===''?15:Number(ca.unitMinutes);
  if(!(um>0)){showAlert('Minutes per unit must be more than 0.');return;}
  if(ca.rate!==''&&_caRate(ca)==null){showAlert('The rate must be a number, like 7.46.');return;}
  rec.carrierAuth=Object.assign({},rec.carrierAuth||{},ca,{unitMinutes:um, updatedAt:new Date().toLocaleString()});
  saveClients(getClients());
  _whenSaved(forClient,_caQueueSave(forClient),function(){
    _syncCarrierAuthEndTask(forClient, rec.carrier, ca.endDate);
    _auditClientRef(forClient,'Carrier authorization schedule updated');
    if(typeof showToast==='function')showToast('✓ Authorization saved');
  },_authNotSaved);
  if(_isCurClient(forClient))renderAuthPane(false);
}
function _carrierPostedChange(clientName, ym, units, v){
  var rec=_recOf(clientName);
  if(!rec||!rec.carrierAuth){ showAlert('“'+(_nameOfRef(clientName)||'That client')+'” is no longer available, so the posted units were NOT saved.'); return; }
  v=String(v==null?'':v).trim();
  var posted=Object.assign({},rec.carrierAuth.posted||{});
  if(v===''){ delete posted[ym]; }
  else {
    var n=Number(v);
    if(!(n>=0)||Math.floor(n)!==n){ showAlert('Posted units must be a whole number.'); return; }
    posted[ym]=n;
  }
  rec.carrierAuth=Object.assign({},rec.carrierAuth,{posted:posted});
  saveClients(getClients()); _caQueueSave(clientName);
  var cell=document.getElementById('ca-diff-'+ym);
  if(cell&&_isCurClient(clientName))cell.innerHTML=_caDiffHtml(units,posted[ym]);
}
function _clearCarrierAuth(){
  var forClient=_curRef(), shown=activeProfileName; if(!forClient)return;
  showConfirm('Remove the authorization schedule from '+shown+'? Posted units recorded here are removed too.',function(){
    var rec=_recOf(forClient);
    if(!rec){ showAlert('“'+shown+'” is no longer available — nothing was removed.'); return; }
    rec.carrierAuth=null; saveClients(getClients()); _caQueueSave(forClient);
    if(typeof addAuditEntry==='function')_auditClientRef(forClient,'Carrier authorization removed');
    if(_isCurClient(forClient))renderAuthPane(false);
  },{title:'Remove Authorization',okText:'Remove'});
}
// One open "authorization ends" task per client, due 30 days before the end so there's time to renew.
function _syncCarrierAuthEndTask(clientRef, carrier, endYmd){
  var clientName=_nameOfRef(clientRef);
  var end=_caYmdToUTC(endYmd); if(!end)return;
  var due=new Date(end.getTime()); due.setUTCDate(due.getUTCDate()-30);
  var text='Carrier authorization ends '+_caYmdToMdy(endYmd)+(carrier?' ('+carrier+')':'')+' — get it renewed';
  var todos=getTodos();
  var existing=_findRenewalTask(todos,'carrier',clientRef,true);
  if(existing){
    var keyed=existing._keyed; delete existing._keyed;
    if(!keyed && existing.text===text && existing.due===_caUTCToYmd(due))return;
    existing.due=_caUTCToYmd(due); existing.text=text; saveTodos(todos);
    if(typeof saveTaskAPI==='function')saveTaskAPI(existing);
  } else {
    var k=_renewKeys('carrier',clientRef);
    var nt={id:todoId(),text:text,client:clientName,due:_caUTCToYmd(due),note:'Auto-added from the carrier authorization schedule.',done:false,
      category:'authorization',recordType:'client',recordId:k.cid,sourceKey:k.key,created:new Date().toLocaleString()};
    todos.unshift(nt); saveTodos(todos);
    if(typeof saveTaskAPI==='function')saveTaskAPI(nt);
  }
  if(typeof updateTaskBadge==='function')updateTaskBadge();
}
function saveClientInfo(opts){
  opts=opts||{};
  if(!activeProfileName)return;
  if(!ffCheck('ei-'))return;
  // The open client by key: the record on screen, whatever its name is now.
  var ref=_curRef(), rec=curClient(); if(!rec)return;
  if(_paneRef&&!_paneIsFor(ref)){
    showAlert('This form was opened for a different client, so nothing was saved. Reopen “'+activeProfileName+'” and make the change again.',{title:'Not saved',danger:true});
    return;
  }
  if(((document.getElementById('ei-status')||{}).value||'')==='active' && !((document.getElementById('ei-start-date')||{}).value||'').trim()){showAlert('Service Start Date is required when the status is Active.');return;}
  // Require a DHS-1210 only when TURNING a client active, so existing active clients stay editable
  // without importing an authorization first.
  var _newStatus=((document.getElementById('ei-status')||{}).value||'');
  var _wasActive=(rec && rec.clientStatus==='active');
  // CHAMPS only: carrier clients are authorized by the carrier and never have a DHS-1210.
  var _newProgram=((document.getElementById('ei-program')||{}).value)||(rec&&rec.program)||'';
  if(_newStatus==='active' && !_wasActive && _newProgram!=='carrier' && !hasAuthorization(rec)){showAlert('A DHS-1210 authorization is required before a client can be Active.\n\nImport one on the Authorization tab first — that’s what officially makes you their agency.');return;}
  var first=(document.getElementById('ei-first').value||'').trim();
  var middle=(document.getElementById('ei-middle').value||'').trim();
  var last=(document.getElementById('ei-last').value||'').trim();
  var nickname=(document.getElementById('ei-nickname').value||'').trim();
  var newName=((first+' '+last).trim())||activeProfileName;
  // Name left as it opened: keep the current one (someone else may have renamed the client meanwhile).
  var _nameTouched=['ei-first','ei-middle','ei-last'].some(function(id){return _touched(document.getElementById(id));});
  if(!_nameTouched){ newName=activeProfileName; first=rec.firstName||first; middle=rec.middleName||''; last=rec.lastName||last; }
  // Two clients may share a name (Release 7.15), but renaming onto one in use is checked with the user
  // first: it is more often the same person entered twice than a second person.
  if(newName!==activeProfileName&&!opts.sameNameOk){
    var _same=_sameNameKeys(newName,ref);
    if(_same.length){
      showConfirm(_sameNameMessage(newName,_same)+'\n\nSave “'+newName+'” as a different person?',
        function(){ if(stillOn('client',ref))saveClientInfo({sameNameOk:true}); },
        {title:'Same name as another client',okText:'Save anyway'});
      return;
    }
  }
  var T=function(id){return _touched(document.getElementById(id));};
  var _snap=Object.assign({},rec);
  if(_nameTouched){ rec.firstName=first;rec.middleName=middle;rec.lastName=last; }
  if(T('ei-nickname'))rec.nickname=nickname;
  rec.clientName=newName;
  if(T('ei-medicaid'))rec.medicaidId=document.getElementById('ei-medicaid').value;
  if(T('ei-medicare'))rec.medicare=(document.getElementById('ei-medicare')||{}).value||'';
  var _prevProgram=rec.program;   // capture BEFORE the select overwrites it
  var _pgEl=document.getElementById('ei-program');if(_pgEl&&_touched(_pgEl))rec.program=_pgEl.value;
  var _caEl=document.getElementById('ei-carrier');if(_caEl&&_touched(_caEl))rec.carrier=_caEl.value;
  var _meEl=document.getElementById('ei-member');if(_meEl&&_touched(_meEl))rec.memberId=_meEl.value;
  // Carrier/member # are hidden for CHAMPS: clear them on an actual switch away from carrier. Legacy
  // records have program '' (rendered as CHAMPS), so testing `!== 'carrier'` would wipe them on any save.
  if(_prevProgram==='carrier'&&rec.program!=='carrier'){ rec.carrier=''; rec.memberId=''; }
  var dobEl=document.getElementById('ei-dob');if(dobEl&&_touched(dobEl))rec.dob=dobEl.value||'';
  var genderEl=document.getElementById('ei-gender');if(genderEl&&_touched(genderEl))rec.gender=genderEl.value||'';
  var langEl=document.getElementById('ei-lang');if(langEl&&_touched(langEl))rec.preferredLanguage=langNormalize(langEl);
  if(T('ei-rate'))rec.hourlyRate=document.getElementById('ei-rate').value;
  var dlEl=document.getElementById('ei-dl');if(dlEl&&_touched(dlEl))rec.driversLicense=dlEl.value;
  // Empty means "not loaded" (lists carry only the last 4), so it never blanks the stored SSN.
  var ssnEl=document.getElementById('ei-ssn'),_ts=_typedSecret(ssnEl);if(_ts)rec.ssn=_ts;
  if(T('ei-phone'))rec.phone=document.getElementById('ei-phone').value;
  if(T('ei-cemail'))rec.clientEmail=document.getElementById('ei-cemail').value;
  if(T('ei-home-phone'))rec.homePhone=(document.getElementById('ei-home-phone')||{}).value||'';
  ['street','city','state','zip','county'].forEach(function(f){ if(T('ei-'+f))rec[f]=document.getElementById('ei-'+f).value; });
  var cgValEl=document.getElementById('ei-caregiver-val');if(!cgValEl||_touched(cgValEl))rec.caregiverId=cgValEl?cgValEl.value:'';
  var liveInEl=document.getElementById('ei-live-in');if(liveInEl&&_touched(liveInEl))rec.liveIn=liveInEl.checked;
  var noBdayEl=document.getElementById('ei-no-bday');if(noBdayEl&&_touched(noBdayEl))rec.noBirthdayEmail=noBdayEl.checked;
  var startDateEl=document.getElementById('ei-start-date');if(startDateEl&&_touched(startDateEl))rec.startDate=startDateEl.value||'';
  var cwValEl=document.getElementById('ei-worker-val');var cwSearchEl=document.getElementById('ei-worker-search');
  if(!cwValEl||_touched(cwValEl)||_touched(cwSearchEl)){ rec.caseworkerId=cwValEl?cwValEl.value:''; rec.worker=cwSearchEl?cwSearchEl.value:''; }
  var statusEl=document.getElementById('ei-status');if(statusEl&&_touched(statusEl))rec.clientStatus=statusEl.value;
  var _clash=_formClash('client',ref,_snap,rec,['clientName']);
  if(_clash.length&&!opts.mine){
    var _mine=Object.assign({},rec); _putBack(rec,_snap);
    _askFormClash(_clash,_snap,_mine,function(){ if(stillOn('client',ref))saveClientInfo(Object.assign({},opts,{mine:true})); });
    return;
  }
  if(_nameTouched){ newName=((rec.firstName+' '+rec.lastName).trim())||newName; rec.clientName=newName; }
  // (Authorization lives in its own tab now — see renderAuthPane/saveAuthPane.)
  if(newName!==activeProfileName){
    // The record keeps its key; only its name changes.
    rec._name=newName;
    // Tasks show the client's name. Only this client's tasks are renamed (by id), not a namesake's.
    try{
      var _td=getTodos(), _tdMoved=0;
      _td.forEach(function(t){ if(t&&t.client===activeProfileName&&_taskIsFor(t,ref)){ t.client=newName; _tdMoved++; } });
      // Tasks linked by id follow the rename on every browser; only unlinked ones need the server's name changed.
      if(_tdMoved){ saveTodos(_td); _td.forEach(function(t){ if(t&&t.client===newName&&!(t.recordType==='client'&&t.recordId)&&typeof saveTaskAPI==='function')saveTaskAPI(t); }); }
    }catch(e){}
    // Audit rows carry the client's id, so one entry covers it. Without an id, link the two names from
    // both sides so either record leads to the other.
    try{
      var _rnId=_clientIdFor(ref);
      if(_rnId) addAuditEntry(newName,'Client renamed from "'+activeProfileName+'" to "'+newName+'"',_rnId);
      else{
        addAuditEntry(activeProfileName,'Client renamed to "'+newName+'" — earlier entries stay under this name');
        addAuditEntry(newName,'Client renamed from "'+activeProfileName+'" — earlier entries are under that name');
      }
    }catch(e){}
    // Memory-only overlays are keyed by name too. Left behind, the old key keeps a client signature
    // (which embeds the SSN) alive in memory under a name that no longer exists.

    activeProfileName=newName;
  }
  saveClients(getClients()); delete rec._name;
  var _infoSave=saveProfileSP(activeProfileName,rec);
  _saveOpened(document.getElementById('infoGrid'),_infoSave); _saveFetched(ssnEl,_ts,_infoSave);
  var _asSaved=Object.assign({},rec);
  Promise.resolve(_infoSave).then(function(){ if((_formOpen.client||{}).key===ref)_formOpened('client',ref,_asSaved); },
    function(){ if(stillOn('client',ref)&&_paneIsFor(ref))unsavedChanges=true; });   // still only on this screen
  unsavedChanges=false;
  logActivity('edit','Profile updated for '+activeProfileName);
  _auditClientRef(_curRef(),'Profile information updated');
  var displayName=activeProfileName+(rec.nickname?' ('+rec.nickname+')':'');
  document.getElementById('detailName').textContent=displayName;
  var st=rec.clientStatus||'active';
  document.getElementById('detailMeta').innerHTML=(rec.medicaidId?'Medicaid: '+esc(rec.medicaidId):'No Medicaid ID')+(rec.phone?' &nbsp;·&nbsp; '+esc(fmtPhone(rec.phone)):'')+' &nbsp;<span class="cs-badge cs-'+cssToken(st)+'">'+esc(clientStatusLabel(st))+'</span>'+' &nbsp;'+_programBadge(rec);
  renderSidebarClients();
  _savedWhenDone(document.getElementById('saveInfoBtn'),_infoSave,'Save Changes');
}
// Financial history is never deleted (ENGINEERING-RULES.md #9): a client with a sent or paid invoice is archived.
// Submitted, paid, or in an email that went out or might have.
function clientHasInvoiceHistory(prof){
  return ((prof&&prof.invoices)||[]).some(function(i){return i&&(i.status==='submitted'||i.status==='paid'||/^(sending|uncertain|sent)$/.test(i.sendState||''));});
}
function offerArchiveClient(ref){
  var name=_nameOfRef(ref);
  showConfirm('“'+name+'” has invoices that were sent or paid, so the client can’t be deleted. Billing records are kept.\n\n'+
    'Archive the client instead? Archived clients are hidden from the client list and never billed. To bring one back, '+
    'choose Archived in the status filter and change the client’s status.',
    function(){archiveClient(ref);},{title:'Archive instead of delete',okText:'Archive client'});
}
function archiveClient(ref){
  var rec=_recOf(ref); if(!rec)return;
  ref=rec._key||ref;
  var name=_nameOfRef(ref), before=rec.clientStatus||'active';
  rec.clientStatus='archived';
  Promise.resolve(_saveClientRef(ref,true)).then(function(){
    _auditClientRef(ref,'CLIENT ARCHIVED by '+currentUserEmail());
    logActivity('status','Client archived: '+name);
    showToast('✓ '+name+' archived');
    if(_isCurClient(ref)){activeProfileName=null;_activeKey=null;unsavedChanges=false;navHome();}
    updateStats();renderSidebarClients();if(typeof renderClientTable==='function')renderClientTable();
  },function(e){
    var q=_recOf(ref); if(q){q.clientStatus=before;saveClients(getClients());}
    showAlert('“'+name+'” was not archived: '+((e&&e.message)||'the server did not answer')+'.',{title:'Not archived',danger:true});
  });
}
// Removes what the browser keeps for a client, after the server confirmed the delete.
function _forgetDeletedClient(ref){
  var name=_nameOfRef(ref), key=_recOf(ref)&&_recOf(ref)._key;
  try{_store.removeItem('lhca_draft_'+name);}catch(e){}
  // Tasks are name-keyed too. Left pointing at a deleted client they vanish from every view and
  // are silently adopted by the next client created with that name — detach them instead.
  try{
    var _td=getTodos(), _n=0;
    var _gone={};
    _td.forEach(function(t){ if(_taskIsFor(t,ref)){ t.client=''; t.recordType=''; t.recordId=''; _gone[t.id]=1; _n++; } });
    if(_n){ saveTodos(_td); _td.forEach(function(t){ if(t&&_gone[t.id]&&typeof saveTaskAPI==='function')saveTaskAPI(t); }); }
  }catch(e){}
  // After the tasks: they are matched by this client's id, which needs the record still there.
  // By key, so a namesake stays. Saving also drops the client's memory-only SSN.
  if(key){ var c=getClients(); delete c[key]; saveClients(c); }
}
function deleteClient(){
  if(!activeProfileName)return;
  // Held by key while the dialog is open, so a rename meanwhile can't turn this into someone else.
  var ref=_curRef(), name=activeProfileName;
  if(clientHasInvoiceHistory(curClient())){offerArchiveClient(ref);return;}
  var _seen=_seenForDelete(ref);
  showConfirm('Delete "'+name+'" and all their data? Draft invoices are deleted too. This cannot be undone.',async function(){
    if(!_recOf(ref)){ showAlert('“'+name+'” is no longer in the list, so nothing was deleted.',{title:'Not deleted'}); return; }
    name=_nameOfRef(ref);
    var _id=_clientIdFor(ref);
    var r=await deleteClientOnServer(ref,_seen);
    if(r.stale)return;
    if(!r.ok){
      if(r.conflict&&r.data&&r.data.hasInvoiceHistory){offerArchiveClient(ref);return;}
      showAlert('“'+name+'” was not deleted: '+(r.error||'the server did not answer')+'.',{title:'Not deleted',danger:true});
      return;
    }
    aiTrack('ClientDeleted',{client:name});
    addAuditEntry(name,'CLIENT RECORD DELETED by '+currentUserEmail(),_id||undefined);   // durable record — aiTrack is scrubbed telemetry, not an audit trail
    var _wasOpen=_isCurClient(ref);
    _forgetDeletedClient(ref);
    if(_wasOpen){activeProfileName=null;_activeKey=null;}
    logActivity('delete','Client deleted: '+name);navHome();
  },{title:'Delete Client',okText:'Delete'});
}

//  INVOICE HISTORY
// The invoice each history card was drawn for. The list behind the cards can change and re-sort.
var _histCards=null;
function _histInv(idx){
  var rec=curClient(), list=(rec&&rec.invoices)||[], ref=_curRef();
  if(!_histCards||_histCards.ref!==ref)return list[idx]||null;
  var c=_histCards.cards[idx];
  var inv=c&&list.find(function(x){return x&&(c.id&&x.dbId?x.dbId===c.id:(x.billingPeriod||'')===c.period&&x.savedAt===c.savedAt);});
  if(inv&&(inv.status||'draft')===c.status&&(inv.billingPeriod||'')===c.period)return inv;
  renderInvHistory();
  showToast('This invoice list just changed, so nothing was done. Check it and try again.',5000);
  return null;
}
function renderInvHistory(){
  if(!activeProfileName)return;
  var prof=curClient(),invoices=(prof&&prof.invoices)?prof.invoices:[],c=document.getElementById('invHistoryContent');
  _histCards={ref:_curRef(),cards:invoices.map(function(i){return {id:i.dbId||null,period:i.billingPeriod||'',savedAt:i.savedAt,status:i.status||'draft'};})};
  if(!invoices.length){
    c.innerHTML='<div class="empty-state"><h3>No invoices yet</h3><p style="font-size:13px;">Click "+ New Invoice" to create one.</p></div>';
    return;
  }
  c.innerHTML='<div style="margin-bottom:12px;display:flex;align-items:center;justify-content:space-between;"><span style="font-size:13px;color:#5B5B5B;">'+invoices.length+' invoice'+(invoices.length!==1?'s':'')+' saved</span></div>';
  invoices.forEach(function(inv,idx){
    var st=inv.status||'draft';
    var daysSince=Math.floor((Date.now()-new Date(inv.savedAt))/86400000);
    var overdueFlag=(st==='submitted'&&daysSince>30)?'<span style="background:#ff8c00;color:#fff;font-size:10px;padding:1px 6px;border-radius:8px;margin-left:6px;">'+daysSince+'d overdue</span>':'';
    var card=document.createElement('div');card.className='inv-file-card';
    card.innerHTML=
      ''+
      '<div class="inv-file-info">'+
        '<div class="inv-file-period">'+esc(inv.billingPeriod)+overdueFlag+'</div>'+
        '<div class="inv-file-meta">Saved '+esc(inv.savedAt)+'</div>'+
        (inv.invoiceNote?'<div class="inv-file-note">'+esc(inv.invoiceNote)+'</div>':'')+
      '</div>'+
      '<div class="inv-file-actions">'+
        '<select class="status-select st-'+cssToken(st)+'" data-idx="'+idx+'" onchange="changeInvStatus(this)" onclick="event.stopPropagation()" title="Change status">'+
          '<option value="draft"'+(st==='draft'?' selected':'')+'>Draft</option>'+
          '<option value="submitted"'+(st==='submitted'?' selected':'')+'>Submitted</option>'+
          '<option value="paid"'+(st==='paid'?' selected':'')+'>Paid</option>'+
        '</select>'+
        '<button class="btn btn-secondary btn-sm" onclick="event.stopPropagation();promptInvNote('+idx+')" title="Add or edit a note for this invoice">'+(inv.invoiceNote?'Edit Note':'+ Note')+'</button>'+
        '<button class="btn btn-secondary btn-sm" onclick="event.stopPropagation();downloadInvoice('+idx+')" title="Download as PDF">Download</button>'+
        '<button class="btn btn-danger btn-sm" onclick="event.stopPropagation();deleteInv('+idx+')" title="Delete this invoice">Delete</button>'+
      '</div>';
    card.addEventListener('click',function(){loadInvFromHistory(idx);});
    c.appendChild(card);
  });
}
function changeInvStatus(sel){
  var idx=parseInt(sel.dataset.idx),next=sel.value;
  var inv=_histInv(idx); if(!inv)return;
  setInvoiceStatus(_curRef(), inv.billingPeriod, next, sel, function(){
    if(_histCards&&_histCards.cards[idx]&&_findInv((curClient()||{}).invoices,inv.billingPeriod)){
      _histCards.cards[idx].status=(_findInv(curClient().invoices,inv.billingPeriod).status)||'draft';
    }
  });
}
// Change one invoice's status from any surface. Keyed by client + billing period, both captured before
// the confirmation. `sel` (optional) is restyled or reverted; `onDone` runs after success.
function setInvoiceStatus(forClient, period, next, sel, onDone){
  // forClient: the client's key (or a name from older callers).
  var ref=_clientRef(forClient);
  forClient=_nameNow(ref);
  var rec=_recOf(ref); if(!rec||!rec.invoices)return;
  var inv=_findInv(rec.invoices,period);
  if(!inv)return;
  var prev=inv.status||'draft';
  if(prev===next)return;
  var who='\n\n'+forClient+'\n'+_billId(ref)+'\nAmount: '+_billAmount(inv);
  if(!isInvoiceAdmin()){
    if(sel)sel.value=prev;
    showAlert('Only the account owner can change an invoice’s status.');
    return;
  }
  // Risky transitions need confirmation
  var needsConfirm=null;
  if(next==='paid'){
    needsConfirm={
      title:'Mark as Paid?',
      message:'Mark invoice '+period+' as PAID?'+who+'\n\nPaid invoices are locked from further edits. Only mark Paid after you have actually received payment.',
      okText:'Mark as Paid'
    };
  } else if(next==='submitted'&&prev==='draft'){
    needsConfirm={
      title:'Mark as Submitted?',
      message:'Mark invoice '+period+' as SUBMITTED?'+who+'\n\nThis indicates the invoice has been sent to the caseworker. Only do this if you have actually emailed/delivered it.',
      okText:'Mark as Submitted'
    };
  } else if(prev==='paid'&&next!=='paid'){
    needsConfirm={
      title:'Unlock Paid Invoice?',
      message:'Invoice '+period+' is currently marked Paid.'+who+'\n\nChanging it back to '+next+' will allow edits — only do this if the prior Paid status was a mistake.',
      okText:'Change to '+next.charAt(0).toUpperCase()+next.slice(1),
      danger:true
    };
  }
  // Captured now: the dialog can stay open for minutes while a background load re-sorts the invoices and
  // the owner navigates away, so an index or active client read later would hit the wrong invoice.
  async function applyChange(){
    var find=function(){ var c=_recOf(ref); return c&&c.invoices?_findInv(c.invoices,period):null; };
    var redraw=function(){ updateStats(); if(typeof renderOverviewPane==='function')renderOverviewPane(); if(typeof onDone==='function')onDone(); };
    var show=function(st){ if(sel){sel.disabled=false;sel.value=st;sel.className='status-select st-'+cssToken(st);} };
    if(!find())return;
    if(sel)sel.disabled=true;
    var r;
    try{
      // Edits to it that are not saved yet go first; the status then changes on this one invoice alone.
      var a=find(); if(!a.dbId||a._synced!==_invoiceSig(a))await saveProfileSP(_nameNow(ref),_recOf(ref));
      a=find(); if(!a||!a.dbId)throw new Error('the invoice is not saved on the server yet');
      r=await apiRequest('PATCH','/invoices/'+encodeURIComponent(a.dbId)+'/status',{status:next,expected_version:a.rowVersion||''});
    }catch(e){ r={ok:false,status:0,error:(e&&e.message)||'no answer'}; }
    if(r.stale)return;
    forClient=_nameNow(ref)||forClient;
    var now=find();
    if(r.ok&&now){
      now.status=next; if(r.data&&r.data.row_version)now.rowVersion=r.data.row_version;
      if(next==='draft'&&now.sendState==='sent')now.sendState='';
      now._synced=_invoiceSig(now); saveClients(getClients());
    } else {
      // No clear answer: read the invoice back rather than guess.
      var p0=_profilesLoadOk;
      if(r.network||r.conflict||r.status>=500){ try{ await loadProfilesAPI(); }catch(e){} now=find(); }
      var known=_profilesLoadOk>p0||!(r.network||r.status>=500), st=(now&&now.status)||prev;
      if(!known||st!==next){
        show(st); redraw();
        showAlert(known?'The '+period+' invoice for '+forClient+' is still '+st+'. The server did not accept the change'+(r.error?': '+r.error:'')+'.'
          :'The server did not answer, so it is not known whether the '+period+' invoice for '+forClient+' is '+st+' or '+next+'. Reload before changing it again.',{title:known?'Status not changed':'Status not confirmed',danger:true});
        return;
      }
    }
    logActivity('status','Invoice '+period+' for '+forClient+' marked '+next);
    show(next); redraw();
  }
  if(needsConfirm){
    showConfirm(needsConfirm.message,applyChange,{title:needsConfirm.title,okText:needsConfirm.okText,danger:!!needsConfirm.danger,onCancel:function(){if(sel)sel.value=prev;}});
  } else {
    applyChange();
  }
}
function promptInvNote(idx){
  // Held by key and invoice identity: the list can re-sort, and another client can be opened, while the box is up.
  var ref=_curRef(), inv=_histInv(idx);if(!inv)return;
  var cur=inv.invoiceNote||'', invId=inv.dbId, period=inv.billingPeriod||'', savedAt=inv.savedAt;
  showPrompt('Note for this invoice:',cur,function(note){
    var r2=_recOf(ref), i2=r2&&(r2.invoices||[]).filter(function(x){return x&&(invId?x.dbId===invId:(!x.dbId&&(x.billingPeriod||'')===period&&x.savedAt===savedAt));})[0];
    if(!i2){showAlert('That invoice is no longer in the list, so the note was not saved.');return;}
    // invoice_note is NVARCHAR(1000). An over-length note used to fail the ENTIRE client save with a
    // generic 500 that named nothing — say so here instead of letting it become a failed save.
    if((note||'').length>1000){
      showAlert('That note is '+note.length+' characters. The limit is 1000 — shorten it and save again.',{title:'Note too long'});
      return;
    }
    i2.invoiceNote=note||'';
    saveClients(getClients());saveProfileSP(_nameNow(ref),r2);
    if(_isCurClient(ref)){renderInvHistory();renderOverviewPane();}
  },{title:'Invoice Note',okText:'Save Note'});
}
function deleteInv(idx){
  if(!isInvoiceAdmin()){showAlert('Only the account owner can delete an invoice.');return;}
  var ref=_curRef(), inv=_histInv(idx);
  if(!inv)return;
  if((inv.status||'draft')!=='draft'){
    showAlert('The '+inv.billingPeriod+' invoice is '+inv.status+', so it is part of your billing record and can’t be deleted.\n\nIf it was marked by mistake, change it back to Draft first, then delete it.',{title:'Not deleted'});
    return;
  }
  // The dialog can stay open while the list re-sorts or another client opens: delete this invoice of this client,
  // as it is now. The server refuses if it changes before the answer.
  var seen=inv.rowVersion||'';
  showConfirm('Permanently delete the '+inv.billingPeriod+' invoice for '+activeProfileName+'? This cannot be undone.',function(){doDeleteInv(idx,ref,inv,seen);},{title:'Delete Invoice',okText:'Delete'});
}
function doDeleteInv(idx,ref,inv,seen){
  if(!ref){ ref=_curRef(); var r0=curClient(); inv=r0&&r0.invoices&&r0.invoices[idx]; }
  var rec=_recOf(ref);
  if(!inv||!rec||!(rec.invoices||[]).some(function(x){return x===inv||(inv.dbId?x.dbId===inv.dbId:(!x.dbId&&(x.billingPeriod||'')===(inv.billingPeriod||'')&&x.savedAt===inv.savedAt));})){
    showAlert('That invoice is no longer in the list, so nothing was deleted.');return;
  }
  var clientName=_nameNow(ref);
  // Remove from LS by INVOICE IDENTITY (dbId, else period+savedAt) — the array index can
  // shift, and this runs later (after the server delete confirms).
  var removeLocally=function(audited){
    // The server records its own deletes; older servers and never-saved drafts don't.
    if(!audited)_auditClientRef(ref,'Invoice DELETED for '+(inv.billingPeriod||'(no period)')+' by '+currentUserEmail());
    var r2=_recOf(ref); if(!r2||!r2.invoices)return;
    var i = inv.dbId
      ? r2.invoices.findIndex(function(x){return x.dbId===inv.dbId;})
      : r2.invoices.findIndex(function(x){return !x.dbId && (x.billingPeriod||'')===(inv.billingPeriod||'') && x.savedAt===inv.savedAt;});
    if(i>=0){ r2.invoices.splice(i,1); saveClients(getClients()); }
    if(_isCurClient(ref))renderInvHistory();
  };
  // Delete server-side FIRST; remove locally ONLY on a confirmed delete. A no-dbId invoice
  // was never synced, so just remove it locally.
  deleteInvoiceAPI(inv.dbId,clientName,inv.billingPeriod,removeLocally,seen!=null?seen:inv.rowVersion);
}
async function downloadInvoice(idx){
  var inv=_histInv(idx);if(!inv)return;
  var clientName=activeProfileName, ref=_curRef();
  var period=inv.billingPeriod||'';
  // Use the same vector PDF path as Print/PDF and Email Worker — works whether or not the invoice page is currently open
  var savedActive=document.querySelector('.page.active')&&document.querySelector('.page.active').id;
  var invPage=document.getElementById('page-invoice');
  invPage.style.position='fixed';invPage.style.left='-9999px';invPage.style.top='0';invPage.style.zIndex='-1';
  invPage.classList.add('active');
  try{
    var base64=await _captureInvoiceFor(ref,inv,period);
    var bin=atob(base64);
    var bytes=new Uint8Array(bin.length);
    for(var i=0;i<bin.length;i++)bytes[i]=bin.charCodeAt(i);
    var blob=new Blob([bytes],{type:'application/pdf'});
    var url=URL.createObjectURL(blob);
    var fname=(clientName.replace(/[^a-z0-9]/gi,'_'))+'_'+(period.replace('/','_'))+'.pdf';
    var a=document.createElement('a');a.href=url;a.download=fname;
    document.body.appendChild(a);a.click();document.body.removeChild(a);
    setTimeout(function(){URL.revokeObjectURL(url);},2000);
  }catch(e){showAlert('Download failed: '+e.message);console.error(e);}
  finally{
    invPage.classList.remove('active');
    invPage.style.position='';invPage.style.left='';invPage.style.top='';invPage.style.zIndex='';
    document.querySelectorAll('.page').forEach(function(el){el.classList.remove('active');});
    if(savedActive){var p=document.getElementById(savedActive);if(p)p.classList.add('active');}
  }
}

//  NOTES (Release 7.3): dated entries, newest first, append-only; a correction is a new note. The old
// notes box became each client's first entry. Notes and unsent drafts live in _store, which sign-out clears.
function getClientNotesMap(){try{return JSON.parse(_store.getItem('lhca_client_notes')||'{}');}catch(e){return {};}}
function saveClientNotesMap(m){_store.setItem('lhca_client_notes',JSON.stringify(m));}
function _getNoteDrafts(){try{return JSON.parse(_store.getItem('lhca_note_drafts')||'{}');}catch(e){return {};}}
function _saveNoteDrafts(d){_store.setItem('lhca_note_drafts',JSON.stringify(d));}
function _noteDraftKey(name){ var id=_clientIdFor(name); return id?String(id):'n:'+_nameOfRef(name); }
function _hasNoteDraft(){ var d=_getNoteDrafts(); return Object.keys(d).some(function(k){ return d[k]&&(d[k].text||'').trim(); }); }
function _notesFor(name){ var id=_clientIdFor(name); return id?(getClientNotesMap()[String(id)]||[]):[]; }
function loadClientNotesAPI(){
  var _a=_authGen;
  return fetch(API_BASE+'/homecare-client-notes',{headers:apiHeaders()})
    .then(function(r){ if(!r.ok)throw new Error('HTTP '+r.status); return r.json(); })
    .then(function(rows){
      if(_a!==_authGen)return;   // signed out meanwhile
      var m={};
      (Array.isArray(rows)?rows:[]).forEach(function(n){ var k=String(n.client_id); (m[k]=m[k]||[]).push(n); });
      // A note added here while this load was under way may be missing from it: keep it.
      var old=getClientNotesMap();
      Object.keys(old).forEach(function(k){ (old[k]||[]).forEach(function(n){
        if(n&&n._local&&!(m[k]||[]).some(function(x){return x.id===n.id;})) (m[k]=m[k]||[]).unshift(n);
      }); });
      saveClientNotesMap(m); _loadOk.notes++;
      if(activeProfileName)renderNotesList();
    })
    .catch(function(e){ console.error('Client notes load failed:',e); });
}
function renderNotesList(){
  var box=document.getElementById('clientNotesList'); if(!box||!activeProfileName)return;
  var notes=_notesFor(_curRef());
  if(!notes.length){ box.innerHTML='<div style="color:#5B5B5B;font-size:13px;padding:4px 0;">No notes yet.</div>'; return; }
  box.innerHTML=notes.map(function(n){
    var who=n.source==='legacy'?'Earlier notes (before dated entries)':(n.author||'');
    var when=(n.source!=='legacy'&&n.created_at)?new Date(n.created_at).toLocaleString():'';
    return '<div class="audit-row note-row"><div style="flex:1;min-width:0;"><div class="note-body">'+esc(n.body)+'</div>'+
      '<div class="audit-who">'+esc(who)+(when?' · '+esc(when):'')+'</div></div></div>';
  }).join('');
}
// Spreadsheet export: the newest notes, dated, up to 500 characters.
function _notesExportText(name,p){
  var notes=_notesFor(name);
  if(!notes.length)return (p.clientNotes||'').replace(/\s+/g,' ').slice(0,500);
  return notes.map(function(n){
    var d=(n.source!=='legacy'&&n.created_at)?new Date(n.created_at).toLocaleDateString()+': ':'';
    return d+String(n.body||'').replace(/\s+/g,' ');
  }).join(' | ').slice(0,500);
}
// Restore: a backup's notes are added back to the client, each saying who wrote it and when. A note the
// client already has is skipped, and the key keeps a repeated restore from adding them twice. A backup
// from before dated notes has the old notes box instead.
function _hash36(str){ var h=2166136261; for(var i=0;i<str.length;i++){ h^=str.charCodeAt(i); h=Math.imul(h,16777619)>>>0; } return h.toString(36); }
// Newest first. A file from before dated notes has one text.
function _backupNotes(rec){
  return Array.isArray(rec.notesLog)?rec.notesLog.filter(function(n){return n&&typeof n==='object';})
    :(String(rec.clientNotes||'').trim()?[{body:rec.clientNotes,source:'legacy'}]:[]);
}
function _restoreClientNotes(cid, rec){
  if(!cid||!rec)return Promise.resolve();
  var src=_backupNotes(rec).slice().reverse();
  var have=(getClientNotesMap()[String(cid)]||[]).map(function(n){return String(n.body||'').trim();});
  var chain=Promise.resolve();
  src.forEach(function(n){
    var body=String(n.body||'').trim(); if(!body)return;
    var head=n.source==='legacy'?'Restored from backup (earlier notes):'
      :'Restored from backup. Written by '+(n.author||'unknown')+(n.created_at?' on '+new Date(n.created_at).toLocaleString():'')+':';
    var full=head+'\n'+body;
    if(have.indexOf(body)>=0||have.indexOf(full)>=0)return;
    var key='rs'+_hash36(cid+'|'+(n.created_at||'')+'|'+body);
    chain=chain.then(function(){
      return fetch(API_BASE+'/homecare-client-notes',{method:'POST',headers:apiHeaders(),body:JSON.stringify({client_id:cid,body:full,note_key:key})})
        .then(function(r){ if(!r.ok)throw new Error('note: HTTP '+r.status); });
    });
  });
  return chain;
}
var _noteAdding=false;
function addClientNote(){
  if(_noteAdding)return Promise.resolve();
  var name=_curRef(), ta=document.getElementById('clientNotesArea');
  if(!name||!ta)return Promise.resolve();
  var text=ta.value.trim(); if(!text)return Promise.resolve();
  var cid=_clientIdFor(name);
  if(!cid){ showAlert('This client hasn’t reached the database yet. Wait for it to save, then add the note.'); return Promise.resolve(); }
  // The key makes a retry of the same text return the first note instead of adding it twice. Changed
  // text gets a new key.
  var dk=String(cid), all=_getNoteDrafts(), d=all[dk]||{};
  d.text=ta.value; if(!d.key||d.keyText!==text){ d.key='n'+Date.now().toString(36)+Math.random().toString(36).slice(2,10); d.keyText=text; }
  all[dk]=d; _saveNoteDrafts(all);
  var key=d.key, btn=document.getElementById('clientNoteAddBtn');
  _noteAdding=true; if(btn)btn.disabled=true;
  return fetch(API_BASE+'/homecare-client-notes',{method:'POST',headers:apiHeaders(),body:JSON.stringify({client_id:cid,body:text,note_key:key})})
    .then(function(r){ return r.json().catch(function(){return {};}).then(function(j){ if(!r.ok)throw new Error(j.error||('HTTP '+r.status)); return j; }); })
    .then(function(n){
      var m=getClientNotesMap(), list=m[dk]||[];
      if(!list.some(function(x){return x.id===n.id;})){ n._local=true; list.unshift(n); }
      m[dk]=list; saveClientNotesMap(m);
      // Clear the box only if it still holds what was sent; anything typed since stays.
      var all2=_getNoteDrafts();
      if(all2[dk]&&(all2[dk].text||'').trim()===text) delete all2[dk];
      _saveNoteDrafts(all2);
      if(_isCurClient(name)){ var t2=document.getElementById('clientNotesArea'); if(t2&&t2.value.trim()===text)t2.value=''; renderNotesList(); _flashSaved('notesSavedFlash'); }
    })
    .catch(function(e){
      if(typeof _showSaveStatus==='function')_showSaveStatus('failed','Note not added ('+((e&&e.message)||'no answer')+'). It is still in the box: press Add note to try again.');
    })
    .then(function(){ _noteAdding=false; var b=document.getElementById('clientNoteAddBtn'); if(b)b.disabled=false; });
}
function _flashSaved(id){ var f=document.getElementById(id); if(!f)return; f.textContent='· Saved ✓'; f.style.color='#166534'; f.style.display='inline'; setTimeout(function(){f.style.display='none';},2000); }
function renderNotesPane(){
  if(!activeProfileName)return;
  var ref=_curRef(), prof=curClient(),ta=document.getElementById('clientNotesArea');
  // The box is a draft until Add note; it is kept per client, so switching clients doesn't lose it.
  var d=_getNoteDrafts()[_noteDraftKey(ref)]||{};
  ta.value=d.text||'';
  if(ta._nl)ta.removeEventListener('input',ta._nl);
  ta._nl=function(){
    var k=_noteDraftKey(ref), all=_getNoteDrafts(), cur=all[k]||{};
    cur.text=ta.value; if(!ta.value.trim())delete all[k]; else all[k]=cur;
    _saveNoteDrafts(all);
  };
  ta.addEventListener('input',ta._nl);
  renderNotesList();
  var c=document.getElementById('invNotesContent'),invoices=(prof&&prof.invoices)?prof.invoices:[];
  if(!invoices.length){c.innerHTML='<div style="color:#5B5B5B;font-size:13px;">No saved invoices yet.</div>';return;}
  c.innerHTML='';
  invoices.forEach(function(inv,idx){
    var row=document.createElement('div');row.style.cssText='display:flex;align-items:center;gap:10px;margin-bottom:8px;';
    row.innerHTML='<span style="min-width:72px;font-size:12px;font-weight:600;color:#55232C;">'+esc(inv.billingPeriod)+'</span>'+
      '<input maxlength="1000" style="flex:1;padding:6px 10px;border:1px solid #C8C8C8;border-radius:5px;font-size:12px;font-family:inherit;outline:none;color:#222222;" value="'+esc(inv.invoiceNote||'')+'" placeholder="Note…" data-idx="'+idx+'">';
    c.appendChild(row);
  });
  c.querySelectorAll('input[data-idx]').forEach(function(inp){
    inp.addEventListener('change',function(){
      var r2=_recOf(ref),i=parseInt(inp.dataset.idx);
      if(r2&&r2.invoices&&r2.invoices[i]){
        r2.invoices[i].invoiceNote=inp.value;
        saveClients(getClients());
        // D8: surface a failure toast instead of silently saving to LS only.
        var doSave=function(){var r3=_recOf(ref);return surfaceSaveFailure(r3?saveProfileSP(_nameOfRef(ref),r3,true):Promise.resolve(),'Invoice note',doSave);};
        doSave();
      }
    });
  });
}

//  DOCUMENTS (Azure Blob Storage)
function getHcClientId(){
  var prof=curClient();
  return prof&&prof._dbId?prof._dbId:null;
}
// DHS-1210 reader: authorized hours/tasks from the MDHHS packet, entirely in-browser via self-hosted
// pdf.js so the PHI never leaves the machine. Output goes to a review step, then the profile.
function _dhsReady(){ return typeof pdfjsLib!=='undefined'; }

// Group one page's text items into ordered lines (top→bottom, then left→right).
async function _dhsPageLines(page){
  var tc=await page.getTextContent();
  var buckets={};
  tc.items.forEach(function(it){
    if(!it.str||!it.str.trim())return;
    var x=it.transform[4], y=Math.round(it.transform[5]);
    var key=Object.keys(buckets).find(function(k){return Math.abs(k-y)<=3;}); // merge a row's items
    if(key===undefined)key=y;
    (buckets[key]=buckets[key]||[]).push({x:x,s:it.str});
  });
  return Object.keys(buckets).map(Number).sort(function(a,b){return b-a;}).map(function(y){
    return buckets[y].sort(function(a,b){return a.x-b.x;}).map(function(o){return o.s;}).join(' ').replace(/\s+/g,' ').trim();
  }).filter(Boolean);
}

// The "Number of Days" column as MDHHS writes it: ONE definition shared by the row pattern, the OCR
// pass and _dhsFreqToDays. Accept both "per week" and "a week".
var _DHS_FREQ_SRC='(?:\\d+\\s*(?:days?|times?)\\s*(?:per|a)\\s*(?:week|month)'+
  '|(?:once|twice|thrice|three\\s*times|four\\s*times|five\\s*times|six\\s*times)\\s*(?:per|a)\\s*(?:week|month)'+
  '|daily|every\\s*day|weekly|monthly)';
var _DHS_ROW_RE=new RegExp('^(.+?)\\s+(\\d{2}:\\d{2})\\s+('+_DHS_FREQ_SRC+')\\s+(\\d{2}:\\d{2})(?:\\s+\\$?([\\d,]+\\.\\d{2}))?','i');
var _DHS_FREQ_RE=new RegExp('^'+_DHS_FREQ_SRC+'$','i');
// A row shaped like a task row whose frequency we do NOT recognise — so a new wording is reported
// rather than silently dropped the way "Twice per month" was.
var _DHS_ROWISH_RE=/^(.+?)\s+(\d{2}:\d{2})\s+(.+?)\s+(\d{2}:\d{2})(?:\s+\$?[\d,]+\.\d{2})?\s*$/i;
// Parse grouped lines into an authorization, self-checked against the form's printed totals. Handles
// DHS-1210 and MDHHS-6064-P (effective 9-25), which share the Section 3 task table.
function parseDHS1210(pages){
  var lines=[].concat.apply([],pages);
  var flat=lines.join(' ').replace(/\s+/g,' ');
  var out={warnings:[]};
  // Detect which form this is so downstream UI can label it correctly
  out.formType = /MDHHS-?6064/i.test(flat) ? 'MDHHS-6064' : 'DHS-1210';
  // The monthly total can appear twice and disagree: the DHS-1210-A letter vs the MDHHS-6064 task table.
  // The TABLE WINS (owner's ruling, 2026-09-01): it is the billing form and its rows add up to it. When
  // they disagree, say so rather than silently choosing.
  var _letter=flat.match(/approved for\s+(\d+)\s*Hours?\s+(?:and\s+)?(\d+)\s*Minutes?/i)
           || flat.match(/(\d+)\s*Hours?\s+(?:and\s+)?(\d+)\s*Minutes?\s+per\s+month/i);
  var _tableM=flat.match(/Total\s*per\s*month[^0-9]*(\d{1,3}):(\d{2})/i);
  var _lMin=_letter?(+_letter[1]*60 + +_letter[2]):null;
  var _tMin=_tableM?(+_tableM[1]*60 + +_tableM[2]):null;
  var _hm=function(v){return Math.floor(v/60)+':'+_padMin(String(v%60));};
  if(_tMin!=null){ out.hours=Math.floor(_tMin/60); out.minutes=_tMin%60; }
  else if(_lMin!=null){ out.hours=Math.floor(_lMin/60); out.minutes=_lMin%60; }
  if(_lMin!=null && _tMin!=null && _lMin!==_tMin){
    out.totalsDisagree=true;
    out.warnings.push('the form states two different monthly totals — task table '+_hm(_tMin)+
      ', approval letter '+_hm(_lMin)+'. The task table was used (it is what the task rows add up to).');
  }
  // Last resort: ANY "N Hours M Minutes" on the form. It may be one task's time, so it's flagged and the
  // task-minutes reconciliation confirms it.
  if(out.hours==null){
    var lm=flat.match(/(\d+)\s*Hours?\s+(?:and\s+)?(\d+)\s*Minutes?/i);
    if(lm){ out.hours=+lm[1]; out.minutes=+lm[2]; out.hoursGuessed=true;
      out.warnings.push('approved hours (read from an unlabeled line — verify the total)'); }
  }
  if(out.hours==null) out.warnings.push('approved hours');
  // Effective date: the DHS-1210-A letter's "effective MM/DD/YYYY" is the real service start. A
  // standalone MDHHS-6064-P only has Section 2's "Date", when the ASW signed, which may differ.
  var e=flat.match(/effective\s+(\d{2}\/\d{2}\/\d{4})/i);
  if(e)out.effectiveDate=e[1];
  else if(out.formType==='MDHHS-6064'){
    // Section 2 is a two-column table: labels on one line, values on the next, so "Date" is never followed
    // by its value. Take the date beside the ASW email, then fall back to the label form.
    var g=flat.match(/@michigan\.gov\s+(\d{2}\/\d{2}\/\d{4})/i)
        || flat.match(/(?:^|\s)Date\s+(\d{2}\/\d{2}\/\d{4})/i);
    if(g){
      out.effectiveDate=g[1]; out.effectiveDateGuessed=true;
      out.warnings.push('effective date (read from the form\'s Date field — confirm the service start date)');
    } else out.warnings.push('effective date');
  }
  else out.warnings.push('effective date');
  // Digits are legal in the local part and MDHHS uses them to disambiguate workers with the same
  // surname (SmithJ2@, SmithJ3@) — the old [A-Za-z.] class silently dropped exactly those.
  var em=flat.match(/([A-Za-z][A-Za-z0-9._-]*@michigan\.gov)/i); if(em)out.aswEmail=em[1];
  var ph=flat.match(/(\d{3}-\d{3}-\d{4})/); if(ph)out.aswPhone=ph[1];
  var co=flat.match(/\b(\d{2}-[A-Z]{3,})\b/); if(co)out.county=co[1];
  // Client ID (= Medicaid #). Anchored to the "Client ID" label so it doesn't grab the Case Number.
  var mid=flat.match(/Client ID(?:\s*Number)?\s*:?\s*([0-9]{6,12})/i); if(mid)out.medicaidId=mid[1];
  pages.forEach(function(ls){ls.forEach(function(ln,i){
    if(out.aswName)return;
    if(/Adult Services Worker.*Name/i.test(ln)){var nxt=(ls[i+1]||'').match(/^([A-Z]\.?\s?[A-Z][a-z]+)/); if(nxt)out.aswName=nxt[1].trim();}
  });});
  if(!out.aswName){var a2=flat.match(/\b([A-Z]\s[A-Z][a-z]+)\b\s+\d{3}-\d{3}-\d{4}/); if(a2)out.aswName=a2[1];}
  // Provider name + pay rate: a "<name> $NN.NN" line that isn't a task row.
  pages.forEach(function(ls){ls.forEach(function(ln){
    var r=ln.match(/^([A-Za-z][A-Za-z .,&'-]+?)\s+\$\s*(\d{1,3}\.\d{2})$/);
    if(r && !/\d{2}:\d{2}/.test(ln) && out.rate===undefined){out.providerName=r[1].trim();out.rate=+r[2];}
  });});
  var t=flat.match(/Total per month[\s\S]*?\$\s*([\d,]+\.\d{2})/i); if(t)out.printedTotal=+t[1].replace(/,/g,'');
  // Task rows: <task> <HH:MM/day> <frequency> <HH:MM/month> [$amount]
  var tasks=[],seen={},unknownFreqs=[];
  pages.forEach(function(ls){ls.forEach(function(ln){
    var r=ln.match(_DHS_ROW_RE);
    if(r){var nm=r[1].trim(); if(!seen[nm]){seen[nm]=1;tasks.push({task:nm,perDay:r[2],freq:r[3],perMonth:r[4],amount:r[5]?+r[5].replace(/,/g,''):null});}}
    else{
      var _rw=ln.match(_DHS_ROWISH_RE);
      if(_rw && !_DHS_FREQ_RE.test(_rw[3].trim()) && _rw[3].trim().length<40 && /[a-z]/i.test(_rw[3]))
        unknownFreqs.push(_rw[3].trim());
    }
  });});
  // OCR fallback: Document Intelligence returns table CELLS one per line, so a row spans 4-5 lines and the
  // single-line pattern matches nothing. Runs only when that pass found nothing; totals still reconcile.
  if(!tasks.length){
    var _HM=/^\d{1,3}:\d{2}$/;
    var _FREQ=_DHS_FREQ_RE;
    var _NAME=/^[A-Za-z][A-Za-z .,'\/&-]{1,59}$/;
    var _AMT=/^\$?\s*([\d,]+\.\d{2})$/;
    for(var _i=0;_i+3<lines.length;_i++){
      var _nm=String(lines[_i]||'').trim();
      if(!_NAME.test(_nm))continue;
      if(!_HM.test(String(lines[_i+1]||'').trim()))continue;
      if(!_FREQ.test(String(lines[_i+2]||'').trim()))continue;
      if(!_HM.test(String(lines[_i+3]||'').trim()))continue;
      var _am=String(lines[_i+4]||'').trim().match(_AMT);
      if(!seen[_nm]){
        seen[_nm]=1;
        tasks.push({task:_nm,perDay:String(lines[_i+1]).trim(),freq:String(lines[_i+2]).trim(),
                    perMonth:String(lines[_i+3]).trim(),amount:_am?+_am[1].replace(/,/g,''):null});
      }
      _i+=_am?4:3;
    }
  }
  // Provider name/rate are their own cells too ("Provider Pay Rate" then "$ 27.00" on the next
  // line), so the single-line "<name> $NN.NN" pattern misses them on any OCR'd form.
  if(out.rate===undefined){
    lines.forEach(function(ln,i){
      if(out.rate!==undefined)return;
      if(/^Provider Pay Rate$/i.test(String(ln).trim())){
        var m=String(lines[i+1]||'').trim().match(/^\$\s*(\d{1,3}\.\d{2})$/);
        if(m)out.rate=+m[1];
      }
    });
  }
  if(!out.providerName){
    lines.forEach(function(ln,i){
      if(out.providerName)return;
      if(/^Provider Name$/i.test(String(ln).trim())){
        var v=String(lines[i+1]||'').trim();
        if(v && !/^Provider Pay Rate$/i.test(v))out.providerName=v;
      }
    });
  }
  out.tasks=tasks;
  // An empty task table means no caregiver sheet and no invoice day grid, so say so plainly rather than
  // reporting it as an hours mismatch.
  if(unknownFreqs.length){
    var _uf=unknownFreqs.filter(function(v,i,a){return a.indexOf(v)===i;}).slice(0,3);
    out.warnings.push('a task row with an unrecognised frequency ("'+_uf.join('", "')+'") — that task was NOT imported');
  }
  if(!tasks.length) out.warnings.push('the task table (no tasks were read — the caregiver task sheet and invoice day grid need them)');
  if(tasks.length){
    var sum=Math.round(tasks.filter(function(x){return x.amount!=null;}).reduce(function(a,x){return a+x.amount;},0)*100)/100;
    out.taskAmountSum=sum;
    out.total=out.printedTotal!=null?out.printedTotal:sum; // bill from summed line items; printed total cross-checks
    out.amountReconciles=out.printedTotal!=null?Math.abs(sum-out.printedTotal)<0.02:null;
  }
  // Only reconcile when there is something to reconcile — comparing an empty task list against the
  // approved hours renders a ✗ that reads as "your numbers disagree" instead of "I read no tasks".
  if(out.hours!=null && tasks.length){
    var mins=tasks.reduce(function(a,x){var p=(x.perMonth||'0:0').split(':');return a+(+p[0])*60+(+p[1]);},0);
    out.taskMinuteSum=mins; out.approvedTotalMin=out.hours*60+out.minutes;
    // The 6064 rounds each task row to the minute, so N rows may sum up to N minutes BELOW the printed
    // total; that costs nothing, since invoices bill the approved total. A bigger shortfall is a misread, and
    // any OVERRUN is flagged tightly: that direction ends in a recoupment.
    var _diff=mins-out.approvedTotalMin;
    out.timeReconciles = _diff<=0 ? (-_diff<=tasks.length) : (_diff<=1);
  }
  // Reassessment due = effective + 6 months, advanced to the next date on/after today (so an old
  // form doesn't show a long-past reassessment — see _nextReassessment).
  if(out.effectiveDate){ out.reassessDate=_nextReassessment(out.effectiveDate); }
  return out;
}

function readDHS1210File(file){
  return file.arrayBuffer().then(function(buf){
    if(!pdfjsLib.GlobalWorkerOptions.workerSrc) pdfjsLib.GlobalWorkerOptions.workerSrc='vendor/pdf.worker.min.mjs';
    // pdf.js 4.10.38 (CVE-2024-4367 fixed in 4.2.67); isEvalSupported:false stays as defense in depth.
    return pdfjsLib.getDocument({data:buf, isEvalSupported:false}).promise;
  }).then(function(pdf){
    var jobs=[]; for(var p=1;p<=pdf.numPages;p++)jobs.push(pdf.getPage(p).then(_dhsPageLines));
    return Promise.all(jobs);
  }).then(function(pages){
    // A digital PDF has a text layer: parse it here (free, instant). A scan has almost none, so fall back to
    // server OCR (Document Intelligence), which returns the same pages shape.
    var totalText=pages.reduce(function(a,p){return a+p.join('').length;},0);
    if(totalText>=200) return parseDHS1210(pages);
    return _dhsOcrFile(file).then(function(ocrPages){
      var r=parseDHS1210(ocrPages&&ocrPages.length?ocrPages:pages);
      // The file left the browser. The review modal says so — see showDhsReview.
      r.viaOcr=true;
      return r;
    });
  });
}
// Read a File to base64 (no data: prefix) for the OCR endpoint.
function _fileToBase64(file){
  return new Promise(function(res,rej){
    var fr=new FileReader();
    fr.onload=function(){ var s=String(fr.result||''); var i=s.indexOf(','); res(i>=0?s.slice(i+1):s); };
    fr.onerror=function(){rej(new Error('read failed'));};
    fr.readAsDataURL(file);
  });
}
// Send a scanned/photo authorization to the backend OCR (Document Intelligence) and return
// pages = [[line,...],...] — the same shape pdf.js produces — for parseDHS1210().
function _dhsOcrFile(file){
  var status=document.getElementById('hcDocStatus'); if(status)status.textContent='Reading scanned authorization (OCR)…';
  return _fileToBase64(file).then(function(b64){
    return fetch(API_BASE+'/dhs-ocr',{method:'POST',headers:apiHeaders(),body:JSON.stringify({fileBase64:b64})});
  }).then(function(r){
    if(r.status===401) throw new Error('Sign in first (Settings) to read a scanned authorization.');
    if(!r.ok) throw new Error('OCR service error (HTTP '+r.status+')');
    return r.json();
  }).then(function(j){ return (j&&Array.isArray(j.pages))?j.pages:[]; });
}

// Entry point — triggered from the client Documents pane.
function importDHS1210(){
  if(!activeProfileName){showAlert('Open a client first.');return;}
  if(!_dhsReady()){showAlert('PDF reader is still loading — try again in a second.');return;}
  var inp=document.getElementById('dhsImportFile'); if(!inp)return;
  inp.value=''; inp.click();
}
function handleDhsImport(input,ref){
  var file=input&&input.files&&input.files[0]; if(!file)return;
  // The client this form is for, taken now: reading a scan takes seconds and the open client can change.
  var target=ref||_curRef();
  if(!target){showAlert('Open the client first, then import the form.');return;}
  var isPdf=/\.pdf$/i.test(file.name)||file.type==='application/pdf';
  var isImg=/\.(jpe?g|png|tiff?|bmp|heic|webp)$/i.test(file.name)||/^image\//.test(file.type);
  if(!isPdf&&!isImg){showAlert('Please choose the DHS-1210 / MDHHS-6064 PDF, or a photo/scan of it.');return;}
  var status=document.getElementById('hcDocStatus'); if(status)status.textContent='Reading authorization…';
  // PDFs: try pdf.js first, OCR-fallback for scans. Images (phone photos): straight to OCR.
  var work=isPdf?readDHS1210File(file)
                :_dhsOcrFile(file).then(parseDHS1210).then(function(r){r.viaOcr=true;return r;});
  work.then(function(res){
    if(status)status.textContent='';
    showDhsReview(file,res,target);
  }).catch(function(e){
    if(status)status.textContent='';
    showAlert('Could not read that file: '+((e&&e.message)||e));
  });
}

function _dhsChip(ok){return ok?'<span style="color:#166534;font-weight:700;">✓</span>':(ok===false?'<span style="color:#B91C1C;font-weight:700;">✗</span>':'<span style="color:#5B5B5B;">–</span>');}

// Find the caseworker a form's ASW already is, so the import doesn't create a duplicate. MDHHS prints
// initial + surname ("A Smith") while the roster holds the full name. Match email first (authoritative),
// then phone digits, then initial+surname.
function _dhsCwNameKey(n){
  var t=String(n||'').toLowerCase().replace(/[^a-z\s]/g,' ').trim().split(/\s+/).filter(Boolean);
  if(t.length<2)return null;
  return {first:t[0], last:t[t.length-1]};
}
// Do two names fit one person? "J Smith" fits "Jane Smith" either way round.
function _dhsNamesFit(a,b){
  var f=_dhsCwNameKey(a), r=_dhsCwNameKey(b); if(!f||!r||r.last!==f.last)return false;
  return r.first===f.first||(f.first.length===1&&r.first.charAt(0)===f.first)||(r.first.length===1&&f.first.charAt(0)===r.first);
}
// → {cw, by:'email'|'phone'|'name', named} or null. An office shares one main line, so a phone (or a shared
// email) counts only when it points at one caseworker, and never against the name printed on the form.
function _dhsFindCaseworker(res, cws){
  cws=cws||[];
  var named=!!_dhsCwNameKey(res&&res.aswName), fits=function(c){return _dhsNamesFit(res.aswName,c.name);};
  var em=String(res&&res.aswEmail||'').trim().toLowerCase();
  var byEmail=em?cws.filter(function(c){return String(c.email||'').trim().toLowerCase()===em;}):[];
  if(byEmail.length>1&&named)byEmail=byEmail.filter(fits);
  if(byEmail.length===1)return {cw:byEmail[0],by:'email',named:named};
  var ph=String(res&&res.aswPhone||'').replace(/\D/g,'');
  if(ph.length>=10){
    var byPhone=cws.filter(function(c){return String(c.phone||'').replace(/\D/g,'').slice(-10)===ph.slice(-10);});
    if(named)byPhone=byPhone.filter(fits);
    if(byPhone.length===1)return {cw:byPhone[0],by:'phone',named:named};
  }
  if(!named)return null;
  // By name only when one caseworker fits; two would be a guess between people.
  var hits=cws.filter(fits);
  return hits.length===1?{cw:hits[0],by:'name',named:true}:null;
}
function _dhsMatchCaseworker(res, cws){ var m=_dhsFindCaseworker(res,cws); return m?m.cw:null; }
// #5: fields the form suggests updating, only when its value DIFFERS from what's stored; never blanks a
// field. The client NAME is excluded: renaming changes the record key.
function _dhsSuggestedUpdates(res, prof, cw){
  var out=[];
  // `verify` = read heuristically (the ASW phone/email are the first found anywhere, possibly a main line
  // or fax). When it would overwrite a stored value, the review leaves it unchecked.
  var add=function(label,target,field,from,to,id,verify){
    to=(to==null?'':String(to)).trim(); from=(from==null?'':String(from)).trim();
    if(to && to!==from) out.push({label:label,target:target,field:field,from:from,to:to,id:id||null,
      overwrite:!!from, verify:!!verify, shared:(target==='caseworker')});
  };
  if(cw){
    add('Caseworker email','caseworker','email',cw.email,res.aswEmail,cw.id,true);
    // Compare phones by digits only, so a formatting difference isn't flagged as a change.
    var _digits=function(s){return (s==null?'':String(s)).replace(/\D/g,'');};
    if(_digits(res.aswPhone) && _digits(res.aswPhone)!==_digits(cw.phone)){
      add('Caseworker phone','caseworker','phone',cw.phone,res.aswPhone,cw.id,true);
    }
  }
  add('Client Medicaid ID','client','medicaidId',prof&&prof.medicaidId,res.medicaidId,null,false);
  // The client "Hourly Rate" field is NOT the invoice rate — invoices always bill the state rate
  // ($27) — so the DHS provider rate is no longer pushed into it (that mismatch was confusing).
  return out;
}
function showDhsReview(file,res,target){
  var ex=document.getElementById('dhsReviewModal'); if(ex)ex.remove();
  // Capture the client this review is for: a background sync or a click elsewhere can change
  // activeProfileName while the modal is open.
  var targetName=target||_curRef();
  var prof=_recOf(targetName)||{};
  var cws=getCaseworkers();
  var found=_dhsFindCaseworker(res, cws), match=found?found.cw:null;
  var hasCw=!!prof.caseworkerId;
  var row=function(l,v){return '<div style="display:flex;justify-content:space-between;gap:12px;padding:3px 0;font-size:13px;"><span style="color:#5B5B5B;">'+l+'</span><span style="font-weight:600;color:#222222;text-align:right;">'+v+'</span></div>';};
  var warn=(res.warnings&&res.warnings.length)?'<div style="background:#FFF4DB;border:1px solid #ffeaa7;color:#92400E;font-size:12px;padding:6px 10px;border-radius:6px;margin:8px 0;">Couldn\'t read: '+esc(res.warnings.join(', '))+' — verify before saving.</div>':'';
  var tasksHtml=(res.tasks||[]).map(function(t){
    return '<tr><td style="padding:2px 6px;">'+esc(t.task)+'</td><td style="padding:2px 6px;color:#5B5B5B;">'+esc(t.freq)+'</td><td style="padding:2px 6px;text-align:right;">'+esc(t.perMonth)+'</td><td style="padding:2px 6px;text-align:right;">'+(t.amount!=null?'$'+t.amount.toFixed(2):'—')+'</td></tr>';
  }).join('');
  var cwSection='';
  if(match){
    cwSection='<label style="display:flex;gap:8px;align-items:flex-start;font-size:13px;margin-top:4px;"><input type="checkbox" id="dhs-link-cw" '+(!hasCw&&(found.by==='email'||found.named)?'checked':'')+' style="margin-top:3px;"><span>Set this client\'s caseworker to <b>'+esc(match.name)+'</b> <span style="color:#166534;">(matched by '+(found.by==='phone'?(found.named?'phone and name':'phone only — check the name'):found.by)+')</span></span></label>';
  } else if(res.aswName){
    cwSection='<label style="display:flex;gap:8px;align-items:flex-start;font-size:13px;margin-top:4px;"><input type="checkbox" id="dhs-add-cw" checked style="margin-top:3px;"><span>Add <b>'+esc(res.aswName)+'</b> ('+esc(res.aswEmail||'no email')+') as a caseworker and assign to this client</span></label>';
  }
  // #5: the caseworker to potentially update is the client's current one (a differing email wouldn't match),
  // unless the form names someone else: their contact details must not land on this one.
  var cwNow=prof.caseworkerId?cws.find(function(c){return String(c.id)===String(prof.caseworkerId);}):null;
  if(cwNow&&_dhsCwNameKey(res.aswName)&&!_dhsNamesFit(res.aswName,cwNow.name)) cwNow=null;
  var cwForUpdate=cwNow||match||_cwByUniqueName(res.aswName,cws);
  var updates=_dhsSuggestedUpdates(res, prof, cwForUpdate);
  var updatesSection='';
  if(updates.length){
    updatesSection='<div style="border-top:1px solid #E8E8E8;margin-top:12px;padding-top:10px;">'+
      '<div style="font-size:11px;font-weight:700;text-transform:uppercase;letter-spacing:.5px;color:#5B5B5B;margin-bottom:6px;">Update from this form?</div>'+
      updates.map(function(u,i){
        // Filling a BLANK is pre-checked; REPLACING a value already on file is not — the stored one
        // may well be the correct one, and this is OCR output, not a verified read.
        var notes=[];
        if(u.overwrite)notes.push('replaces the value on file — verify against the form');
        if(u.verify)notes.push('read from anywhere on the form (could be a county main line/fax)');
        if(u.shared)notes.push('shared caseworker record — changes it for every client assigned to them');
        return '<label style="display:flex;gap:8px;align-items:flex-start;font-size:13px;margin-bottom:6px;"><input type="checkbox" id="dhs-upd-'+i+'"'+(u.overwrite?'':' checked')+' style="margin-top:3px;"><span>'+esc(u.label)+': '+
          (u.from?'<span style="color:#B91C1C;text-decoration:line-through;">'+esc(u.from)+'</span> &rarr; ':'<span style="color:#5B5B5B;">(empty) &rarr; </span>')+
          '<b>'+esc(u.to)+'</b>'+
          (notes.length?'<span style="display:block;color:#b8860b;font-size:11px;font-weight:600;">⚠ '+esc(notes.join(' · '))+'</span>':'')+
          '</span></label>';
      }).join('')+
    '</div>';
  }
  // Render whenever a check ran, not only when one passed, with wording that follows the outcome.
  var _recRan=(res.timeReconciles!=null)||(res.amountReconciles!=null);
  var _recFail=(res.timeReconciles===false)||(res.amountReconciles===false);
  var reconcileNote=_recRan
    ? '<div style="font-size:12px;color:'+(_recFail?'#B91C1C':'#166534')+';margin-top:6px;'+(_recFail?'font-weight:700;':'')+'">'+
        (res.timeReconciles!=null?(_dhsChip(res.timeReconciles)+' Task times '+(res.timeReconciles?'match':'DO NOT match')+' the approved hours'):'')+
        (res.amountReconciles!=null?(' &nbsp; '+_dhsChip(res.amountReconciles)+' Task $ '+(res.amountReconciles?'match':'DO NOT match')+' the printed total'):'')+
      '</div>'
    : '';
  var ov=document.createElement('div');
  ov.id='dhsReviewModal'; ov.className='modal-overlay open';
  ov.innerHTML='<div class="modal-box" style="max-width:560px;max-height:88vh;overflow:auto;">'+
    '<h3>'+esc(res.formType||'DHS-1210')+' — review before saving</h3>'+
    // Provenance, stated accurately: scans are uploaded to Document Intelligence, so never claim PHI stayed
    // local when it didn't.
    '<p style="font-size:12px;color:#5B5B5B;margin:-4px 0 8px;">Read from <b>'+esc(file.name)+'</b>. '+
      (res.viaOcr
        ? 'No text in this file, so it was uploaded to your agency\'s Azure Document Intelligence service to be read.'
        : 'Nothing was sent anywhere — parsed in your browser.')+'</p>'+
    warn+
    '<div style="background:#F3F3F3;border-radius:8px;padding:10px 12px;">'+
      row('Approved / month', (res.hours!=null?res.hours+'h '+res.minutes+'m':'—'))+
      row('Effective', esc(res.effectiveDate||'—'))+
      row('Reassessment due', esc(res.reassessDate||'—'))+
      row('Provider rate', (res.rate!=null?'$'+res.rate+'/hr':'—'))+
      row('Monthly total', (res.total!=null?'$'+res.total.toFixed(2):'—'))+
      row('Adult Services Worker', esc((res.aswName||'—')+(res.aswEmail?' · '+res.aswEmail:'')))+
    '</div>'+
    reconcileNote+
    (tasksHtml?'<div style="font-size:11px;font-weight:700;text-transform:uppercase;letter-spacing:.5px;color:#5B5B5B;margin:12px 0 4px;">Tasks ('+res.tasks.length+')</div>'+
      '<table style="width:100%;border-collapse:collapse;font-size:12px;"><thead><tr style="color:#5B5B5B;text-align:left;"><th style="padding:2px 6px;">Task</th><th style="padding:2px 6px;">Frequency</th><th style="padding:2px 6px;text-align:right;">Time/mo</th><th style="padding:2px 6px;text-align:right;">Amount</th></tr></thead><tbody>'+tasksHtml+'</tbody></table>':'')+
    (cwSection?'<div style="border-top:1px solid #E8E8E8;margin-top:12px;padding-top:10px;">'+cwSection+'</div>':'')+
    updatesSection+
    // #6: a DHS-1210 makes you the client's agency → offer to set them Active with a start date.
    '<div style="border-top:1px solid #E8E8E8;margin-top:12px;padding-top:10px;">'+
      '<label style="display:flex;gap:8px;align-items:flex-start;font-size:13px;"><input type="checkbox" id="dhs-set-active" '+((prof.clientStatus||'active')!=='active'?'checked':'')+' style="margin-top:3px;"><span>Set <b>'+esc(_formClientLabel(targetName)||_nameOfRef(targetName))+'</b> to <b>Active</b> — this DHS-1210 officially makes you their agency</span></label>'+
      '<div style="display:flex;align-items:center;gap:8px;margin-top:8px;padding-left:24px;flex-wrap:wrap;">'+
        '<label for="dhs-start-date" style="font-size:12px;color:#5B5B5B;">Service start date</label>'+
        '<input type="date" id="dhs-start-date" value="'+esc(_firstOfEffectiveMonth(res.effectiveDate))+'" style="padding:5px 8px;border:1px solid #C8C8C8;border-radius:5px;font-size:13px;">'+
        '<span style="font-size:11px;color:#5B5B5B;">defaults to the 1st of the effective month — edit if needed</span>'+
      '</div>'+
    '</div>'+
    '<div class="modal-row" style="justify-content:flex-end;gap:8px;margin-top:14px;">'+
      '<button class="btn btn-secondary" onclick="document.getElementById(\'dhsReviewModal\').remove()">Cancel</button>'+
      '<button class="btn btn-primary" id="dhs-confirm-btn">Save to '+esc(_formClientLabel(targetName)||_nameOfRef(targetName))+'</button>'+
    '</div>'+
  '</div>';
  document.body.appendChild(ov);
  document.getElementById('dhs-confirm-btn').onclick=function(){
    var opts={link:!!(document.getElementById('dhs-link-cw')&&document.getElementById('dhs-link-cw').checked),
              add:!!(document.getElementById('dhs-add-cw')&&document.getElementById('dhs-add-cw').checked),
              setActive:!!(document.getElementById('dhs-set-active')&&document.getElementById('dhs-set-active').checked),
              startDate:(document.getElementById('dhs-start-date')&&document.getElementById('dhs-start-date').value)||'',
              updates:updates.filter(function(u,i){var el=document.getElementById('dhs-upd-'+i);return el&&el.checked;}),
              match:match, target:targetName};
    _applyDhsImport(file,res,opts);
    ov.remove();
  };
}

async function _applyDhsImport(file,res,opts){
  // Apply to the client captured when the review opened — never to whatever is active NOW.
  var ref=(opts&&opts.target)||_curRef();
  var prof=_recOf(ref), name=_nameOfRef(ref);
  if(!prof){ showAlert('That client is no longer available, so the authorization was NOT saved. Re-open the client and import the form again.'); return; }
  // A new caseworker is saved before the client points at them. If that fails, the rest still goes in.
  var _newCw=null;
  if(!opts.match && opts.add && res.aswName){
    var parts=res.aswName.split(/\s+/); var first=parts[0]||res.aswName; var last=parts.slice(1).join(' ')||'';
    var cw={id:cwId(),name:res.aswName,first_name:first,last_name:last,agency:'MDHHS',org:'MDHHS',email:res.aswEmail||'',phone:res.aswPhone||'',supervisor_id:''};
    var cws=getCaseworkers(); cws.push(cw); saveCaseworkersLS(cws);
    try{ await saveCaseworkerAPI(cw); _newCw=cw; }
    catch(e){ showAlert('The caseworker '+cw.name+' was not saved, so they are not assigned to '+name+' yet. The authorization is being saved without them. Use Retry on the red notice, then pick them on the Profile tab.',{title:'Caseworker not saved',danger:true}); }
    prof=_recOf(ref); name=_nameOfRef(ref);
    if(!prof){ showAlert('That client is no longer available, so the authorization was NOT saved.'); return; }
  }
  var _wasAuth=prof.authorization;
  prof.authorization={
    hours:res.hours!=null?res.hours:null, minutes:res.minutes!=null?res.minutes:null,
    effectiveDate:res.effectiveDate||'', reassessDate:res.reassessDate||'',
    rate:res.rate!=null?res.rate:'', total:res.total!=null?res.total:'',
    providerName:res.providerName||'', county:res.county||'',
    tasks:res.tasks||[], aswName:res.aswName||'', aswEmail:res.aswEmail||'', aswPhone:res.aswPhone||'',
    importedAt:new Date().toLocaleString(), sourceFile:file.name,
    formType:res.formType||'DHS-1210',   // tracks which form (older DHS-1210 vs newer MDHHS-6064)
  };
  var _kept=_priorApprovals(_wasAuth,prof.authorization);
  if(_kept.length)prof.authorization.prior=_kept;   // months before the renewal still bill the old approval
  // Caseworker verify/match/add (the "verify and match; if not there, add it" ask).
  if(opts.match && opts.link){ prof.caseworkerId=opts.match.id; prof.worker=opts.match.name; }
  else if(_newCw){ prof.caseworkerId=_newCw.id; prof.worker=_newCw.name; }
  // #5: apply the field updates the user confirmed (caseworker email/phone, client Medicaid ID).
  if(opts.updates && opts.updates.length){
    var cwDirty=null, allCws=null;
    opts.updates.forEach(function(u){
      if(u.target==='client'){ prof[u.field]=u.to; }
      else if(u.target==='caseworker' && u.id){
        if(!allCws){ allCws=getCaseworkers(); }
        var rec=allCws.find(function(c){return c.id===u.id;});
        if(rec){ rec[u.field]=u.to; cwDirty=rec; }
      }
    });
    if(cwDirty){ saveCaseworkersLS(allCws); if(typeof saveCaseworkerAPI==='function') saveCaseworkerAPI(cwDirty); }
  }
  // #6: activate the client from the DHS-1210 (the authorization we just set satisfies the
  // Active-requires-authorization rule). Needs a start date; default to the 1st of the effective month.
  if(opts.setActive){
    var sd=opts.startDate||_firstOfEffectiveMonth(res.effectiveDate);
    if(sd){ prof.clientStatus='active'; prof.startDate=sd; }
  }
  var _due=prof.authorization.reassessDate;
  saveClients(getClients());
  // Repaint only if the imported client is still on screen: the panes show the active client.
  if(_isCurClient(ref)){
    if(typeof renderOverviewPane==='function')renderOverviewPane();
    var ap=document.getElementById('dpane-auth');
    if(ap && ap.classList.contains('active') && typeof renderAuthPane==='function')renderAuthPane(false);
  }
  await _whenSaved(ref,saveProfileSP(name,prof),function(){ _syncReassessTask(ref,_due); _fileDhsPdf(ref,name,file); },_authNotSaved);
  if(typeof renderSidebarClients==='function') renderSidebarClients(); // reflect a newly-active client in the sidebar
}
// Files the PDF into Documents, once the authorization it belongs to is saved. A separate, best-effort upload.
function _fileDhsPdf(ref,name,file){
  var cid=(_recOf(ref)||{})._dbId||null;
  if(cid){
    var fd=new FormData();
    fd.append('clientType','homecare'); fd.append('clientId',cid); fd.append('category','Authorization');
    fd.append('file',new File([file],'Authorization__'+file.name,{type:file.type||'application/pdf'}));
    var _uk=_addUploadId(fd,'auth:'+cid,file);
    showToast('✓ Authorization saved for '+name+' — filing PDF…');
    fetch(API_BASE+'/documents',{method:'POST',headers:authUploadHeaders(),body:fd})
      .then(function(r){ if(!r.ok)throw new Error('HTTP '+r.status); _uploadIdDone(_uk); if(_isCurClient(ref)&&document.getElementById('hcDocList'))loadHcDocs(cid); showToast('✓ Authorization PDF filed for '+name); })
      .catch(function(e){ console.error('DHS PDF upload failed',e);
        showAlert('The authorization was saved, but the PDF could not be filed ('+((e&&e.message)||'connection error')+'). Your data is safe — re-upload the PDF from the Documents tab'+(/\b401\b/.test(String((e&&e.message)||''))?' after signing in again.':'.')); });
  } else {
    showToast('✓ Authorization saved for '+name+' (save the client to file the PDF)');
  }
}

// Caregiver task sheet: the authorized tasks, with NO dollar amounts, as a printable/emailable one-pager
// built locally in the browser.
// PHI-minimized label for caregiver-facing outputs: first name + last initial ("Jane D.").
function _caregiverClientLabel(prof, fullName){
  var first=((prof&&prof.firstName)||'').trim();
  var last=((prof&&prof.lastName)||'').trim();
  if(!first && !last){
    var parts=String(fullName||'').trim().split(/\s+/).filter(Boolean);
    first=parts[0]||''; last=parts.length>1?parts[parts.length-1]:'';
  }
  return (first+(last?(' '+last.charAt(0).toUpperCase()+'.'):'')).trim() || String(fullName||'').trim();
}
// ── Caregiver task sheet: schedule slightly OVER the authorization ─────────────
// Next half hour with ≥15 min headroom (owner's rule 2026-09-01). Sheet only: invoices bill the exact
// approved total. see DECISIONS.md#billing-rounding · 80:36→81:00 · 80:05→80:30 · 80:55→81:30
function _taskSheetTargetMin(authMin){
  if(!(authMin>0))return 0;
  return Math.ceil((authMin+15)/30)*30;
}
// Spread the headroom across rows in proportion to their monthly time (largest remainder, so the total
// is exact). Task name, time per day and frequency stay as authorized.
function _taskSheetPaddedTasks(tasks, authMin){
  var list=(tasks||[]).map(function(t){return {task:t.task,perDay:t.perDay,freq:t.freq,perMonth:t.perMonth,amount:t.amount};});
  var target=_taskSheetTargetMin(authMin);
  var base=list.map(function(t){return _dhsHmToMin(t.perMonth);});
  var sum=base.reduce(function(a,b){return a+b;},0);
  if(!target||!sum||target<=sum)return list;   // nothing to pad, or the rows already meet the target
  var extra=target-sum;
  var exact=base.map(function(m){return extra*m/sum;});
  var give=exact.map(Math.floor);
  var left=extra-give.reduce(function(a,b){return a+b;},0);
  // Hand the leftover minutes to the largest fractional parts first.
  exact.map(function(v,i){return {i:i,frac:v-Math.floor(v)};})
       .sort(function(a,b){return b.frac-a.frac;})
       .slice(0,left)
       .forEach(function(o){give[o.i]++;});
  list.forEach(function(t,i){
    var m=base[i]+give[i];
    t.perMonth=String(Math.floor(m/60)).padStart(2,'0')+':'+String(m%60).padStart(2,'0');
  });
  return list;
}
// "126" -> "2h 6m", matching how the sheet already prints the approved monthly total.
function _hmText(min){
  if(!(min>0))return '';
  var h=Math.floor(min/60), m=min%60;
  return h ? (h+'h '+m+'m') : (m+'m');   // a sub-hour group reads "15m", not "0h 15m"
}
// The average can't say how long TODAY is, since tasks run on different days. Group rows by frequency and
// total each group; frequencies come from _dhsFreqSpec, the invoice grid's parser, never a second one.
// Group totals round UP to 5 minutes. see DECISIONS.md#billing-rounding
function _taskSheetFreqGroups(tasks){
  var order=[], by={};
  (tasks||[]).forEach(function(t){
    var spec=_dhsFreqSpec(t.freq);
    var key, label, rank;
    if(!spec){ key='raw:'+(t.freq||''); label=t.freq||'As scheduled'; rank=-1; }
    else if(spec.per==='day'){ key='day'; label='Every day'; rank=1000; }
    else if(spec.per==='week'){ key='w'+spec.n; label=spec.n+(spec.n===1?' day':' days')+' a week'; rank=100+spec.n; }
    else { key='m'+spec.n; label=spec.n+(spec.n===1?' day':' days')+' a month'; rank=spec.n; }
    if(!by[key]){ by[key]={label:label,rank:rank,min:0,tasks:[]}; order.push(key); }
    by[key].min+=_dhsHmToMin(t.perDay);
    by[key].tasks.push(t.task||'');
  });
  return order.map(function(k){return by[k];})
    .filter(function(g){return g.min>0;})
    .sort(function(a,b){return b.rank-a.rank;})
    .map(function(g){ g.min=Math.ceil(g.min/5)*5; g.text=_hmText(g.min); return g; });
}
function exportCaregiverTaskSheet(){
  if(!activeProfileName){showAlert('Open a client first.');return;}
  var prof=curClient()||{};
  var a=prof.authorization;
  if(!a || !a.tasks || !a.tasks.length){showAlert('No authorized tasks to export. Import a DHS-1210 / MDHHS-6064 first.');return;}

  var clientName=_caregiverClientLabel(prof, activeProfileName);  // first name + last initial (PHI-minimized)
  var effective=a.effectiveDate||'';
  var reassess=a.reassessDate||'';
  var totalHours=(a.hours!=null)? a.hours+'h '+(a.minutes||0)+'m' : '';

  // The padded schedule, the same rows the Authorization tab shows.
  var _sheetTasks=_taskSheetPaddedTasks(a.tasks, (a.hours!=null)?(a.hours*60+(a.minutes||0)):0);
  // What the caregiver actually clocks to, grouped by how often each task runs.
  var _groups=_taskSheetFreqGroups(_sheetTasks);
  var visitBlock=_groups.length
    ? '<div class="visit"><div class="vh">Time per visit</div>'+
      _groups.map(function(g){
        return '<div class="vr"><span class="vl">'+_escHtml(g.label)+'</span>'+
               '<span class="vt">'+_escHtml(g.text)+'</span>'+
               '<span class="vn">'+_escHtml(g.tasks.join(', '))+'</span></div>';
      }).join('')+
      '<div class="vf">On a day when more than one line applies, add them together.</div></div>'
    : '';
  // Rows: task · time per day · number of days · time per month. No amounts or rate: caregivers never
  // need them.
  var rows=_sheetTasks.map(function(t){
    return '<tr>'+
      '<td>'+_escHtml(t.task||'')+'</td>'+
      '<td class="c">'+_escHtml(t.perDay||'—')+'</td>'+
      '<td class="c">'+_escHtml(t.freq||'')+'</td>'+
      '<td class="c">'+_escHtml(t.perMonth||'')+'</td>'+
    '</tr>';
  }).join('');

  var today=new Date();
  var todayStr=(today.getMonth()+1)+'/'+today.getDate()+'/'+today.getFullYear();

  // Plain-text body for the Email button: one task per line, without the on-screen button labels that
  // innerText would sweep in.
  var _emailLines=[
    'Liberty Home Care Assistance',
    'Authorized Tasks', '',
    'Client: '+clientName,
  ];
  if(effective)  _emailLines.push('Effective: '+effective);
  if(reassess)   _emailLines.push('Reassessment due: '+reassess);
  if(totalHours) _emailLines.push('Approved per month: '+totalHours);
  if(a.aswName)  _emailLines.push('Caseworker (ASW): '+a.aswName+(a.aswPhone?' — '+a.aswPhone:''));
  if(_groups.length){
    _emailLines.push('', 'TIME PER VISIT');
    _groups.forEach(function(g){
      _emailLines.push('  '+g.label+' — '+g.text+'  ('+g.tasks.join(', ')+')');
    });
    _emailLines.push('  On a day when more than one line applies, add them together.');
  }
  _emailLines.push('', 'Authorized tasks (perform during each scheduled visit):');
  _sheetTasks.forEach(function(t){
    _emailLines.push('• '+(t.task||'')+' — '+(t.perDay||'—')+'/day · '+(t.freq||'')+(t.perMonth?(' · '+t.perMonth+'/month'):''));
  });
  _emailLines.push('', 'Note: Complete each authorized task during each scheduled visit. If a task cannot be performed on a given day, note the reason in your visit log. Do not perform tasks outside this authorization list without checking with the office first.');
  var _plainBody=_emailLines.join('\n');  // used by the "Copy text" button (clean, no page chrome)

  var html='<!doctype html><html><head><meta charset="utf-8">'+
    '<title>Authorized Tasks — '+_escHtml(clientName)+'</title>'+
    '<meta name="viewport" content="width=device-width,initial-scale=1">'+
    '<style>'+
      '*{box-sizing:border-box}'+
      'body{font-family:-apple-system,BlinkMacSystemFont,"Segoe UI",Helvetica,Arial,sans-serif;'+
        'color:#1a2b45;margin:0;padding:32px 40px;background:#fff;line-height:1.4}'+
      'h1{margin:0 0 4px;font-size:22px;color:#1a2b45}'+
      '.sub{color:#5c7590;font-size:13px;margin-bottom:20px}'+
      '.brand{display:flex;justify-content:space-between;align-items:baseline;'+
        'border-bottom:2px solid #1a2b45;padding-bottom:10px;margin-bottom:18px}'+
      '.brand .co{font-size:14px;font-weight:700;color:#1a2b45}'+
      '.brand .doc{font-size:12px;color:#5c7590;text-transform:uppercase;letter-spacing:.06em}'+
      '.meta{display:grid;grid-template-columns:1fr 1fr;gap:6px 24px;margin-bottom:18px;font-size:13px}'+
      '.meta .l{color:#5c7590}'+
      '.meta .v{font-weight:600}'+
      'table{width:100%;border-collapse:collapse;font-size:13px;margin-top:6px}'+
      'th{background:#eef4fb;color:#2b4a6b;text-align:left;padding:8px 10px;'+
        'font-size:11px;text-transform:uppercase;letter-spacing:.06em;border-bottom:2px solid #d5e4f3}'+
      'td{padding:9px 10px;border-bottom:1px solid #edf1f6;vertical-align:top}'+
      'td.c{text-align:center;color:#334a68}'+
      'tr:last-child td{border-bottom:1px solid #edf1f6}'+
      '.visit{margin:0 0 18px;padding:12px 14px;background:#f4f9ff;border:1px solid #d5e4f3;border-radius:8px}'+
      '.visit .vh{font-size:11px;font-weight:700;text-transform:uppercase;letter-spacing:.06em;color:#5c7590;margin-bottom:6px}'+
      '.visit .vr{display:grid;grid-template-columns:140px 84px 1fr;gap:10px;align-items:baseline;'+
        'padding:5px 0;border-bottom:1px solid #e3edf8}'+
      '.visit .vr:last-of-type{border-bottom:0}'+
      '.visit .vl{font-weight:600;font-size:13px}'+
      '.visit .vt{font-weight:700;font-size:15px;color:#1a3a5c}'+
      '.visit .vn{font-size:11px;color:#5c7590}'+
      '.visit .vf{margin-top:7px;font-size:11px;color:#5c7590}'+
      '.notes{margin-top:16px;padding:10px 12px;background:#fff9e6;'+
        'border:1px solid #f0e0a0;border-radius:6px;font-size:12px;color:#5b4a1f}'+
      '.actions{position:fixed;bottom:14px;right:14px;display:flex;gap:8px}'+
      '.actions button,.actions a{background:#1a2b45;color:#fff;border:0;padding:9px 14px;'+
        'border-radius:6px;font-size:13px;font-weight:600;cursor:pointer;text-decoration:none;'+
        'display:inline-flex;align-items:center;box-shadow:0 2px 8px rgba(0,0,0,.18)}'+
      '.actions .sec{background:#4d6c88}'+
      '@media print{.actions{display:none}}'+
    '</style></head><body>'+
    '<div class="brand">'+
      '<div class="co">Liberty Home Care Assistance</div>'+
      '<div class="doc">Authorized Tasks</div>'+
    '</div>'+
    '<h1>'+_escHtml(clientName)+'</h1>'+
    '<div class="sub">Authorized services approved by the Michigan Department of Health &amp; Human Services (MDHHS). Perform these tasks during each visit as scheduled below.</div>'+
    '<div class="meta">'+
      (effective ? '<div><span class="l">Effective:</span> <span class="v">'+_escHtml(effective)+'</span></div>':'')+
      (reassess  ? '<div><span class="l">Reassessment due:</span> <span class="v">'+_escHtml(reassess)+'</span></div>':'')+
      (totalHours? '<div><span class="l">Approved per month:</span> <span class="v">'+_escHtml(totalHours)+'</span></div>':'')+
      (a.aswName ? '<div><span class="l">Adult Services Worker:</span> <span class="v">'+_escHtml(a.aswName)+(a.aswPhone?' · '+_escHtml(a.aswPhone):'')+'</span></div>':'')+
      '<div><span class="l">Agency Manager:</span> <span class="v">Thomas Jaboro · 248-291-4106</span></div>'+
      '<div><span class="l">Prepared:</span> <span class="v">'+_escHtml(todayStr)+'</span></div>'+
    '</div>'+
    visitBlock+
    '<table><thead><tr>'+
      '<th>Authorized Task</th>'+
      '<th style="text-align:center;">Time / Day</th>'+
      '<th style="text-align:center;">Frequency</th>'+
      '<th style="text-align:center;">Time / Month</th>'+
    '</tr></thead><tbody>'+rows+'</tbody></table>'+
    '<div class="notes"><b>Caregiver note:</b> Complete each authorized task during each scheduled visit. '+
      'If a task cannot be performed on a given day, note the reason in your visit log. '+
      'Do not perform tasks outside this authorization list without checking with the office first.'+
      '</div>'+
    // Clean text used by Copy / Email / Text (hidden; escaped so quotes/brackets can't break markup).
    '<pre id="plainBody" style="display:none;white-space:pre-wrap;">'+_escHtml(_plainBody)+'</pre>'+
    '<div class="actions">'+
      '<button onclick="window.print()">Print / Save PDF</button>'+
      '<button class="sec" onclick="var t=document.getElementById(\'plainBody\').textContent;navigator.clipboard&&navigator.clipboard.writeText(t);this.textContent=\'Copied ✓\';setTimeout(()=>this.textContent=\'Copy text\',1400)">Copy text</button>'+
    '</div>'+
    '</body></html>';

  // The sheet carries PHI and the idle wipe only clears this document, so _openPhiWindow registers the
  // popup for clearPHIFromStorage to close.
  var w=_openPhiWindow('','_blank');
  if(!w){showAlert('Pop-up was blocked. Allow pop-ups from this site to open the task sheet.');return;}
  w.document.write(html); w.document.close(); w.focus();
}

// tiny escaper used by exportCaregiverTaskSheet so the generated HTML tab
// stays safe even if a task name or client name contains angle brackets/quotes
function _escHtml(s){s=(s==null?'':String(s));return s.replace(/[&<>"']/g,function(c){return {'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c];});}

// Render the task chart (with times) to a PNG to paste into Messages or Mail. Copies to the clipboard
// when allowed, otherwise downloads it. Uses html2canvas (already loaded for invoice PDFs).
async function shareCaregiverTaskImage(){
  if(!activeProfileName){showAlert('Open a client first.');return;}
  var prof=curClient()||{};
  var a=prof.authorization;
  if(!a||!a.tasks||!a.tasks.length){showAlert('No authorized tasks to export. Import a DHS-1210 / MDHHS-6064 first.');return;}
  if(typeof html2canvas!=='function'){showAlert('The image tool is still loading — give it a second and try again.');return;}
  var clientName=_caregiverClientLabel(prof, activeProfileName), esc=_escHtml;  // first name + last initial (PHI-minimized)
  var totalHours=(a.hours!=null)?(a.hours+'h '+(a.minutes||0)+'m'):'';
  var td='padding:7px 9px;border-bottom:1px solid #edf1f6;', tdc=td+'text-align:center;color:#334a68;';
  // Pad here too: the image is what reaches the caregiver, and it must match the sheet.
  var _imgTasks=_taskSheetPaddedTasks(a.tasks, (a.hours!=null)?(a.hours*60+(a.minutes||0)):0);
  var _imgGroups=_taskSheetFreqGroups(_imgTasks);
  var rows=_imgTasks.map(function(t){
    return '<tr><td style="'+td+'">'+esc(t.task||'')+'</td>'+
      '<td style="'+tdc+'">'+esc(t.perDay||'—')+'</td>'+
      '<td style="'+tdc+'">'+esc(t.freq||'')+'</td>'+
      '<td style="'+tdc+'">'+esc(t.perMonth||'')+'</td></tr>';
  }).join('');
  // Caregivers don't need the reassessment date, so it's left off. Contacts are spelled out (no
  // "ASW" abbreviation a caregiver wouldn't recognize) and include the agency manager to call.
  var metaLines=[];
  if(a.effectiveDate) metaLines.push('Effective '+esc(a.effectiveDate));
  if(a.aswName) metaLines.push('Adult Services Worker: '+esc(a.aswName)+(a.aswPhone?' · '+esc(a.aswPhone):''));
  metaLines.push('Agency Manager: Thomas Jaboro · 248-291-4106');
  var metaBits=metaLines.join('<br>');
  // Two stat boxes, side by side: the month is the limit, the day is what the caregiver clocks to.
  var _statBox=function(label,val){
    return '<div style="background:#eef4fb;border:1px solid #d5e4f3;border-radius:7px;padding:4px 11px;text-align:center;white-space:nowrap;">'+
      '<div style="font-size:9px;font-weight:700;text-transform:uppercase;letter-spacing:.06em;color:#5c7590;">'+label+'</div>'+
      '<div style="font-size:15px;font-weight:700;color:#1a3a5c;line-height:1.1;">'+esc(val)+'</div></div>';
  };
  var approvedBox=totalHours?_statBox('Approved / month',totalHours):'';
  var host=document.createElement('div');
  host.style.cssText='position:fixed;left:-99999px;top:0;width:680px;background:#fff;color:#1a2b45;'+
    'font-family:-apple-system,BlinkMacSystemFont,"Segoe UI",Helvetica,Arial,sans-serif;padding:26px 30px;line-height:1.4;';
  host.innerHTML=
    '<div style="display:flex;justify-content:space-between;align-items:baseline;border-bottom:2px solid #1a2b45;padding-bottom:8px;margin-bottom:12px;">'+
      '<div style="font-size:15px;font-weight:700;">Liberty Home Care Assistance</div>'+
      '<div style="font-size:11px;color:#5c7590;text-transform:uppercase;letter-spacing:.06em;">Authorized Tasks</div></div>'+
    '<div style="display:flex;justify-content:space-between;align-items:center;gap:12px;">'+
      '<div style="font-size:20px;font-weight:700;">'+esc(clientName)+'</div>'+
      approvedBox+
    '</div>'+
    (metaBits?'<div style="font-size:12px;color:#5c7590;margin:3px 0 14px;line-height:1.55;">'+metaBits+'</div>':'<div style="height:12px;"></div>')+
    (_imgGroups.length
      ? '<div style="background:#f4f9ff;border:1px solid #d5e4f3;border-radius:8px;padding:10px 12px;margin-bottom:14px;">'+
          '<div style="font-size:10px;font-weight:700;text-transform:uppercase;letter-spacing:.06em;color:#5c7590;margin-bottom:5px;">Time per visit</div>'+
          _imgGroups.map(function(g){
            return '<div style="display:flex;align-items:baseline;gap:10px;padding:3px 0;">'+
              '<span style="width:120px;font-weight:600;font-size:12px;">'+esc(g.label)+'</span>'+
              '<span style="width:74px;font-weight:700;font-size:14px;color:#1a3a5c;">'+esc(g.text)+'</span>'+
              '<span style="flex:1;font-size:10px;color:#5c7590;">'+esc(g.tasks.join(', '))+'</span></div>';
          }).join('')+
          '<div style="margin-top:5px;font-size:10px;color:#5c7590;">On a day when more than one line applies, add them together.</div>'+
        '</div>'
      : '')+
    '<table style="width:100%;border-collapse:collapse;font-size:13px;">'+
      '<thead><tr style="background:#eef4fb;color:#2b4a6b;">'+
        '<th style="text-align:left;padding:7px 9px;border-bottom:2px solid #d5e4f3;">Authorized Task</th>'+
        '<th style="padding:7px 9px;border-bottom:2px solid #d5e4f3;">Time/Day</th>'+
        '<th style="padding:7px 9px;border-bottom:2px solid #d5e4f3;">Frequency</th>'+
        '<th style="padding:7px 9px;border-bottom:2px solid #d5e4f3;">Time/Month</th>'+
      '</tr></thead><tbody>'+rows+'</tbody></table>'+
    '<div style="margin-top:12px;font-size:11px;color:#5c7590;">Perform each authorized task during each scheduled visit. Do not perform tasks outside this list without checking with the office first.'+
    '</div>';
  document.body.appendChild(host);
  try{
    var canvas=await html2canvas(host,{scale:2,backgroundColor:'#ffffff',useCORS:true,logging:false});
    var dataUrl=canvas.toDataURL('image/png');
    canvas.toBlob(function(blob){ _showTaskImagePreview(dataUrl, blob, clientName); }, 'image/png');
  }catch(e){ console.error('Task image failed',e); showAlert('Could not generate the image: '+((e&&e.message)||'error')); }
  finally{ host.remove(); }
}
// Show the generated image so the user can see it, then copy, download or drag it into a message.
function _showTaskImagePreview(dataUrl, blob, clientName){
  var ex=document.getElementById('taskImgModal'); if(ex)ex.remove();
  var ov=document.createElement('div');
  ov.id='taskImgModal'; ov.className='modal-overlay open';
  ov.innerHTML='<div class="modal-box" style="max-width:640px;max-height:92vh;overflow:auto;">'+
    '<div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:8px;">'+
      '<h3 style="margin:0;">Task chart image</h3>'+
      '<button class="btn btn-secondary btn-sm" onclick="var m=document.getElementById(\'taskImgModal\');if(m)m.remove();">Close</button>'+
    '</div>'+
    '<div style="font-size:12px;color:#5c7590;margin-bottom:10px;">Drag this image straight into a text or email — or use the buttons below.</div>'+
    '<img src="'+dataUrl+'" alt="Authorized tasks for '+esc(clientName)+'" style="width:100%;border:1px solid #e2e8f0;border-radius:8px;display:block;">'+
    '<div style="display:flex;gap:8px;margin-top:12px;flex-wrap:wrap;">'+
      '<button class="btn btn-primary btn-sm" id="taskImgCopyBtn">Copy image</button>'+
      '<button class="btn btn-secondary btn-sm" id="taskImgDlBtn">Download</button>'+
    '</div></div>';
  document.body.appendChild(ov);
  var copyBtn=document.getElementById('taskImgCopyBtn');
  copyBtn.onclick=async function(){
    try{
      if(!blob || !navigator.clipboard || !window.ClipboardItem) throw new Error('clipboard unavailable');
      await navigator.clipboard.write([new ClipboardItem({'image/png':blob})]);
      copyBtn.textContent='Copied ✓'; setTimeout(function(){copyBtn.textContent='Copy image';},1500);
    }catch(e){ showToast("Copy isn't available here — use Download, or drag the image into your message."); }
  };
  document.getElementById('taskImgDlBtn').onclick=function(){
    var url=(blob?URL.createObjectURL(blob):dataUrl);
    var link=document.createElement('a'); link.href=url; link.download='Authorized Tasks - '+clientName+'.png';
    document.body.appendChild(link); link.click(); link.remove();
    if(blob) setTimeout(function(){URL.revokeObjectURL(url);},5000);
  };
}

function renderDocsPane(){
  var c=document.getElementById('docsContent');c.innerHTML='';
  if(!activeProfileName)return;
  var clientId=getHcClientId();
  var _dprof=curClient()||{};
  c.innerHTML=
    (isCarrierClient(_dprof)?'':   // no DHS-1210 import prompt for managed-care clients
    '<div style="display:flex;justify-content:space-between;align-items:center;gap:12px;background:#FDFDEF;border:1px solid #FDFDEF;border-radius:8px;padding:10px 14px;margin-bottom:12px;flex-wrap:wrap;">'+
      '<div style="font-size:12px;color:#5B5B5B;"><b>📄 DHS-1210 or MDHHS-6064?</b> Import it to auto-fill authorized hours &amp; tasks — and file the PDF here.</div>'+
      '<button class="btn btn-primary btn-sm" onclick="importDHS1210()" style="white-space:nowrap;">Import DHS-1210 / MDHHS-6064</button>'+
    '</div>')+
    docUploaderHtml({title:'Client Documents',subtitle:"SSN cards, driver's licenses, insurance cards, authorizations, etc.",hasCategory:true,catId:'hcDocCategory',fileId:'hcDocFileInput',scanId:'docScanInput',scanFn:'handleDocScan(this)',uploadFn:'uploadHcDoc()',statusId:'hcDocStatus',listId:'hcDocList'});
  if(clientId){loadHcDocs(clientId);}
  else{document.getElementById('hcDocList').innerHTML='<div style="color:#5B5B5B;font-size:12px;">Save this client to the database first before uploading documents.</div>';}
}
// Render a load FAILURE with a retry, never a false "No documents yet", or a worker may re-upload
// duplicates. retryExpr re-runs the loader.
function _renderDocLoadError(listId, retryExpr, err){
  var el=document.getElementById(listId); if(!el)return;
  el.className='';
  var is401=/\b401\b/.test(String((err&&err.message)||''));
  el.innerHTML='<div style="color:#B91C1C;font-size:12px;padding:8px 2px;line-height:1.5;">'+
    (is401?'Your sign-in expired — <b>sign in again</b>, then ':'Couldn’t load documents (connection issue) — ')+
    'your files are safe on the server. <a href="#" style="color:#55232C;font-weight:600;" onclick="'+retryExpr+';return false;">Retry</a></div>';
}
// A documents response belongs on screen only if that pane is still open, or one client's list repaints
// another's. see DECISIONS.md#current-record-across-async
function _docListStillCurrent(kind, id){
  // Documents key on the client's DATABASE id, not the profile name, so 'homecare' is checked
  // against getHcClientId(); the others share the general definition.
  try{ if(kind==='homecare') return String(getHcClientId()||'')===String(id); }catch(e){ return true; }
  return stillOn(kind, id);
}
function loadHcDocs(clientId){
  fetch(API_BASE+'/documents?clientType=homecare&clientId='+clientId,{headers:apiHeaders()})
  .then(function(r){ if(!r.ok)throw new Error('HTTP '+r.status); return r.json(); })
  .then(function(docs){ if(!_docListStillCurrent('homecare',clientId))return; renderHcDocList(clientId, Array.isArray(docs)?docs:[]); })
  .catch(function(err){ if(!_docListStillCurrent('homecare',clientId))return; _renderDocLoadError('hcDocList', "loadHcDocs('"+clientId+"')", err); });
}
// ── Shared modern document grid (client / caregiver / caseworker) ──
var DOC_CATS=[['Other','Other'],['SSN_Card','SSN Card'],['Drivers_License',"Driver's License"],['Insurance_Card','Insurance Card'],['Medicare_Card','Medicare Card'],['Medicaid_Card','Medicaid Card'],['Authorization','Authorization'],['Certification','Certification'],['Background_Check','Background Check'],['I9_W4','I-9 / W-4']];
function _docCatLabel(c){for(var i=0;i<DOC_CATS.length;i++){if(DOC_CATS[i][0]===c)return DOC_CATS[i][1];}return c||'Other';}
// Categories are free text: resolve a DOC_CATS key, its label or custom text to the canonical KEY so
// key-based gating matches. Unknown values pass through.
function _catKey(c){for(var i=0;i<DOC_CATS.length;i++){if(DOC_CATS[i][0]===c||DOC_CATS[i][1]===c)return DOC_CATS[i][0];}return c;}
function _fmtDocSize(n){if(!n)return '';return n<1048576?Math.round(n/1024)+' KB':(n/1048576).toFixed(1)+' MB';}
// Names the FORM only — never the filename (routinely the client's name), never a typed category.
// see DECISIONS.md#email-subjects
function _isMsa4676(d, display){
  var name=String(display||'');
  if(/\bMSA[\s._-]*4676(?![0-9])/i.test(name))return true;
  var cat=_docCatLabel(_catKey(d&&d.category));
  return /\bMSA[\s._-]*4676(?![0-9])/i.test(String(cat||''));
}
function _docEmailSubject(d, is4676, signed){
  if(is4676)return (signed?'Signed ':'')+'MSA-4676 Home Help Services Agreement';
  // Only an app-defined category may appear in a subject line: typed categories often include the client's
  // name ("<name> SSN card"), so they fall back to a neutral word.
  var key=_catKey(d&&d.category);
  var known=DOC_CATS.some(function(c){return c[0]===key;});
  var label=known?_docCatLabel(key):'';
  if(!label||/^other$/i.test(label))label='Document';
  return (signed?'Signed ':'')+label;
}
var _docEditCtx=null;
// Emailing a client document to a CAREGIVER (both re-checked in the handler): _DOC_EMAIL_BLOCKED never
// sends (ID cards, SSN-bearing HR forms); _DOC_EMAIL_SAFE sends; anything else asks first ("Other" is
// the default upload bucket, so blocking it would break the 4676 workflow).
var _DOC_EMAIL_BLOCKED={SSN_Card:1,Drivers_License:1,Insurance_Card:1,Medicare_Card:1,Medicaid_Card:1,I9_W4:1,Background_Check:1};
var _DOC_EMAIL_SAFE={Authorization:1,Certification:1};
function renderDocGrid(list,docs,opts){
  if(!list)return; opts=opts||{};
  if(!docs||!docs.length){list.className='';list.innerHTML='<div class="doc-empty">No documents yet.</div>';return;}
  list.className='doc-grid';
  _docEditCtx={docs:docs,clientType:opts.clientType,clientId:opts.clientId,refresh:opts.refresh};
  list.innerHTML=docs.map(function(d,i){
    var display=d.displayName||d.name||'Document';
    var ext=(display.split('.').pop()||'').toLowerCase();
    var isImg=['jpg','jpeg','png','gif','webp','heic','bmp'].indexOf(ext)>=0;
    var isPdf=ext==='pdf';
    // Email buttons show on client docs except the blocked categories; the handlers re-check. Two
    // destinations: the caregiver (a 4676 to sign) and the caseworker (the signed 4676).
    var _catk=_catKey(d.category);   // normalize label/free-text → canonical key before gating
    var canEmail=(opts.clientType==='homecare')&&!_DOC_EMAIL_BLOCKED[_catk];
    // Extract (OCR → fill client fields) is offered only on the ID/benefit cards we can read.
    var canExtract=(opts.clientType==='homecare')&&_CARD_TYPE[_catk];
    var thumb=isImg
      ?'<span class="doc-thumb" style="background-image:url(\''+escJsAttr(d.url)+'\')"></span>'
      :'<span class="doc-thumb doc-thumb-file">'+_docFileIcon(ext)+'</span>';
    return '<div class="doc-card">'+
      '<a class="doc-card-preview" href="'+esc(safeUrl(d.url))+'" target="_blank" rel="noopener" onclick="return openDocPreview('+i+')" title="Preview">'+thumb+'</a>'+
      '<div class="doc-card-body">'+
        '<a class="doc-card-name" href="'+esc(safeUrl(d.url))+'" target="_blank" rel="noopener" onclick="return openDocPreview('+i+')" title="'+esc(display)+'">'+esc(display)+'</a>'+
        '<div class="doc-card-meta"><span class="doc-cat-pill">'+esc(_docCatLabel(d.category))+'</span>'+(d.size?'<span class="doc-size">'+_fmtDocSize(d.size)+'</span>':'')+'</div>'+
      '</div>'+
      '<div class="doc-card-actions">'+
        (canExtract?'<button class="doc-act" title="Read this card &amp; fill client fields" onclick="extractCardFields('+i+')">🔍</button>':'')+
        (canEmail?'<button class="doc-act" title="Email to caregiver (e.g. a 4676 to sign)" onclick="emailDocToCaregiver('+i+')">✉</button>':'')+
        (canEmail?'<button class="doc-act" title="Email to caseworker (e.g. the signed 4676)" onclick="emailDocToCaseworker('+i+')">📨</button>':'')+
        '<a class="doc-act" href="'+esc(safeUrl(d.downloadUrl||d.url))+'" title="Download" download>⬇</a>'+
        '<button class="doc-act" title="Rename / relabel" onclick="openDocEditModal('+i+')">✎</button>'+
        '<button class="doc-act doc-act-del" title="Delete" onclick="deleteDocAt('+i+')">✕</button>'+
      '</div>'+
    '</div>';
  }).join('');
}
// Delete by grid index via the shared render context, so no filename is ever interpolated into an inline
// handler (an apostrophe breaks it; a crafted name is XSS). Used by all three panes.
function deleteDocAt(i){
  var ctx=_docEditCtx; if(!ctx||!ctx.docs||!ctx.docs[i])return;
  var d=ctx.docs[i];
  showConfirm('Delete this document?',function(){
    fetch(API_BASE+'/documents?clientType='+encodeURIComponent(ctx.clientType)+'&clientId='+encodeURIComponent(ctx.clientId),
      {method:'DELETE',headers:apiHeaders(),body:JSON.stringify({name:d.name})})
      .then(function(r){if(!r.ok)throw new Error('HTTP '+r.status);if(typeof ctx.refresh==='function')ctx.refresh();})
      .catch(function(e){showAlert('Delete failed: '+((e&&e.message)||e));});
  },{title:'Delete Document',okText:'Delete'});
}
// The document-email gate, enforced here as well as in the grid: a document can be re-categorized after
// the button was drawn. `who` is the word used in the prompts.
function _docEmailGate(d, who, onOk){
  var cat=_catKey(d.category);
  if(_DOC_EMAIL_BLOCKED[cat]){
    showAlert('“'+_docCatLabel(d.category)+'” documents can’t be emailed to a '+who+' — they contain a Social Security number or ID card.');
    return;
  }
  if(_DOC_EMAIL_SAFE[cat]){ onOk(); return; }
  var display=d.displayName||d.name||'the document';
  showConfirm('“'+display+'” is filed as “'+_docCatLabel(d.category)+'”, which isn’t a known safe category to send.\n\nOpen it first and confirm it contains no Social Security number, ID card, or other sensitive identifiers before emailing it to a '+who+'.',
    onOk, {title:'Send this to the '+who+'?',okText:'I’ve checked — continue',danger:true});
}
// Step 1 of the MSA-4676 workflow: email a client document to the assigned caregiver to sign, with an
// editable draft and an optional first-time introduction (not tracked, so it works across devices).
function emailDocToCaregiver(index){
  var ctx=_docEditCtx; if(!ctx||ctx.clientType!=='homecare')return;
  var d=ctx.docs[index]; if(!d)return;
  var prof=curClient()||{};
  var clientName=prof.clientName||activeProfileName||'the client';
  var cgs=getCaregivers(); var cg=(prof.caregiverId&&cgs[prof.caregiverId])?cgs[prof.caregiverId]:null;
  var cgEmail=cg?(cg.email||''):'';
  var cgFirst=cg?((cg.firstName||(cg.name||'').split(' ')[0])||''):'';
  var ag=getAgencyInfo()||{}; var agName=ag.agency_name||ag.agency_provider_name||'our agency'; var agPhone=ag.agency_phone||'';
  var display=d.displayName||d.name||'the document';
  var is4676=_isMsa4676(d, display);
  var greet='Hello'+(cgFirst?(' '+cgFirst):'')+',';
  var subject, body;
  if(is4676){
    subject=_docEmailSubject(d, true, false);
    body=greet+'\n\n'+
      'My name is [your name] with '+agName+(agPhone?(' ('+agPhone+')'):'')+'. I am reaching out about '+clientName+'’s Home Help services.\n\n'+
      'Attached is the MSA-4676 Home Help Services Agreement for '+clientName+'. Please review and sign it so we can transition '+clientName+'’s Home Help services to '+agName+'.\n\n'+
      'Once signed, please reply to this email with the completed form, or let me know if you have any questions.\n\n'+
      'Thank you,\n'+agName;
  } else {
    subject=_docEmailSubject(d, false, false);
    body=greet+'\n\n'+
      'Attached is '+display+' for '+clientName+' from '+agName+'. Please review and let me know if you have any questions.\n\n'+
      'Thank you,\n'+agName;
  }
  _docEmailGate(d, 'caregiver', function(){ _openDocEmailModal(d, cgEmail, subject, body, {who:'caregiver'}); });
}
// Step 2 of the MSA-4676 workflow: send the signed document on to the caseworker; also any other client
// document the caseworker needs. Same gate as the caregiver path.
function emailDocToCaseworker(index){
  var ctx=_docEditCtx; if(!ctx||ctx.clientType!=='homecare')return;
  var d=ctx.docs[index]; if(!d)return;
  var prof=curClient()||{};
  var clientName=prof.clientName||activeProfileName||'the client';
  var cws=getCaseworkers();
  var cw=_clientCaseworker(prof,cws);
  var cwEmail=cw?(cw.email||''):'';
  if(!cwEmail){
    showAlert('No email on file for '+clientName+'’s caseworker'+(cw&&cw.name?(' ('+cw.name+')'):'')+'.\n\nAdd it on the Caseworkers page (or assign a caseworker to this client), then try again.');
    return;
  }
  var cwFirst=cw?((cw.first_name||(cw.name||'').split(' ')[0])||''):'';
  var ag=getAgencyInfo()||{}; var agName=ag.agency_name||ag.agency_provider_name||'our agency'; var agPhone=ag.agency_phone||'';
  var display=d.displayName||d.name||'the document';
  var is4676=_isMsa4676(d, display);
  var greet='Hello'+(cwFirst?(' '+cwFirst):'')+',';
  var subject, body;
  if(is4676){
    subject=_docEmailSubject(d, true, true);
    body=greet+'\n\n'+
      'Attached is the signed MSA-4676 Home Help Services Agreement for '+clientName+', authorizing '+agName+(agPhone?(' ('+agPhone+')'):'')+' as their Home Help provider.\n\n'+
      'Please let me know if you need anything else to complete the transition.\n\n'+
      'Thank you,\n'+agName;
  } else {
    subject=_docEmailSubject(d, false, true);
    body=greet+'\n\n'+
      'Attached is '+display+' for '+clientName+' from '+agName+'. Please let me know if you have any questions.\n\n'+
      'Thank you,\n'+agName;
  }
  _docEmailGate(d, 'caseworker', function(){ _openDocEmailModal(d, cwEmail, subject, body, {who:'caseworker'}); });
}
// d may be null → plain email with no attachment (the Assistant uses this for a note). opts.auditClient
// names the client to log the send under; the Assistant may email for a client that isn't open.
// The assigned person's address as the server has it now. null: it could not be checked.
async function _freshDocRecipient(ref,who){
  var c0=_cwLoadOk, g0=_loadOk.caregivers, p0=_profilesLoadOk;
  try{ await Promise.all([loadProfilesAPI(), who==='caregiver'?loadCaregiversAPI():loadCaseworkersAPI()]); }catch(e){ return null; }
  if(_profilesLoadOk<=p0||(who==='caregiver'?_loadOk.caregivers<=g0:_cwLoadOk<=c0))return null;
  var rec=_recOf(ref)||{};
  return String(((who==='caregiver'?getCaregivers()[rec.caregiverId]:_clientCaseworker(rec))||{}).email||'').trim();
}
function _openDocEmailModal(d, to, subject, body, opts){
  opts=opts||{};
  // The client's key (the open one unless given), taken now: the send is logged against this person,
  // by id, even if renamed meanwhile.
  var _auditRef=opts.auditClient||_curRef();
  var _auditClient=_nameOfRef(_auditRef)||opts.auditClient||activeProfileName;
  var _auditCid=_clientIdFor(_auditRef);
  var _lbl=d?(d.displayName||d.name||'document'):'email';
  var ov=document.createElement('div');ov.className='modal-overlay open';
  ov.innerHTML='<div class="modal-box" style="max-width:520px;">'+
    '<h3>'+(d?'Email document':'Compose email')+'</h3>'+
    // A warning about the RECIPIENT must reach the person clicking Send, not only the model.
    (opts.warn?('<div style="background:#FFF4DB;border:1px solid #ffeaa7;color:#92400E;font-size:12px;padding:8px 10px;border-radius:6px;margin:6px 0;">'+esc(opts.warn)+'</div>'):'')+
    '<p style="font-size:12px;color:#5B5B5B;margin-top:-4px;">'+(d?('Sends “'+esc(_lbl)+'” as an attachment from your Microsoft account. '):'Sends from your Microsoft account. ')+'Edit anything below before sending.</p>'+
    '<label class="qc-l" for="dem-to">To</label><input id="dem-to" class="qc-i" value="'+esc(to)+'" placeholder="caregiver@email.com">'+
    '<label class="qc-l" for="dem-subj">Subject</label><input id="dem-subj" class="qc-i" value="'+esc(subject)+'">'+
    '<label class="qc-l" for="dem-body">Message <span style="font-weight:400;color:#5B5B5B;">(delete the intro line if you’ve emailed them before)</span></label>'+
    '<textarea id="dem-body" class="qc-i" style="min-height:180px;resize:vertical;font-family:inherit;">'+esc(body)+'</textarea>'+
    '<div id="dem-status" style="font-size:12px;color:#B91C1C;min-height:16px;margin-top:4px;"></div>'+
    '<div class="modal-row"><button class="btn btn-primary" id="dem-send">Send Email</button><button class="btn btn-secondary" id="dem-cancel">Cancel</button></div>'+
  '</div>';
  document.body.appendChild(ov);
  var close=function(){if(ov.parentNode)ov.parentNode.removeChild(ov);};
  ov.querySelector('#dem-cancel').addEventListener('click',close);
  ov.addEventListener('mousedown',function(e){if(e.target===ov)close();});
  ov.querySelector('#dem-send').addEventListener('click',async function(){
    var toV=(ov.querySelector('#dem-to').value||'').trim();
    var subjV=(ov.querySelector('#dem-subj').value||'').trim();
    var bodyText=ov.querySelector('#dem-body').value||'';
    var status=ov.querySelector('#dem-status');
    if(!toV||!/@/.test(toV)){status.style.color='#B91C1C';status.textContent='Enter a valid recipient email.';return;}
    if(typeof spToken==='undefined'||!spToken){status.style.color='#B91C1C';status.textContent='Sign in first (Settings) to send email.';return;}
    var btn=ov.querySelector('#dem-send');btn.disabled=true;btn.textContent='Sending…';status.style.color='#5B5B5B';status.textContent='Checking the address…';
    // Addressed to the assigned person: make sure it still is theirs. An address typed by hand is not checked.
    if(opts.who&&to&&toV.toLowerCase()===String(to).trim().toLowerCase()){
      var _now=await _freshDocRecipient(_auditRef,opts.who);
      if(!ov.parentNode)return;   // cancelled meanwhile
      if(_now===null||_now.toLowerCase()!==toV.toLowerCase()){
        btn.disabled=false;btn.textContent='Send Email';status.style.color='#B91C1C';
        status.textContent=_now===null?'Not sent: the current address could not be checked. Try again in a moment.'
          :'Not sent: this client’s '+opts.who+' or their email changed'+(_now?' (now '+_now+')':'')+'. Check the address, then send.';
        to='';   // said once; the next press sends to whatever is in the box
        if(_now===null)to=toV;
        return;
      }
    }
    status.textContent=(d?'Attaching document…':'Sending…');
    var bodyHtml=esc(bodyText).replace(/\n/g,'<br>');
    var attachP=d?_docToBase64(d.url||d.downloadUrl).then(function(b64){return [{name:(d.displayName||d.name||'document.pdf'),base64:b64}];}):Promise.resolve([]);
    attachP.then(function(atts){
      status.textContent='Sending…';
      return sendMailWithPDF(toV,subjV,bodyHtml,atts);
    }).then(function(result){
      var outcome=mailOutcome(result);
      if(outcome!=='sent'){
        // Not confirmed: stay open with everything typed, and never log it as emailed.
        btn.disabled=false;btn.textContent='Send again';status.style.color='#B91C1C';
        var code=(result&&result.status)?' (error '+result.status+')':'';
        status.textContent=outcome==='uncertain'
          ? 'Outlook did not confirm this email, so it may or may not have gone. Check Sent Items before sending again.'
          : 'Not sent: Outlook refused it'+code+'. Sign in again if it has been a while, then retry.';
        if(typeof addAuditEntry==='function')addAuditEntry(_auditClient,(outcome==='uncertain'?'Email not confirmed: “':'Email NOT sent: “')+_lbl+'” to '+toV,_auditCid||undefined);
        return;
      }
      if(typeof showToast==='function')showToast('✓ Emailed '+_lbl+' to '+toV,3500);
      if(typeof addAuditEntry==='function')addAuditEntry(_auditClient,'Emailed “'+_lbl+'” to '+toV,_auditCid||undefined);
      // Keys the _aiScrub scrubber recognizes: telemetry records that a document was emailed, never WHO or
      // WHICH.
      if(typeof aiTrack==='function')aiTrack('DocEmailedToCaregiver',{recipient:toV,docName:_lbl});
      close();
    }).catch(function(err){
      btn.disabled=false;btn.textContent='Send Email';status.style.color='#B91C1C';
      status.textContent='Could not send: '+((err&&err.message)||'error')+'. Try again.';
    });
  });
}
// For OCR: downscale an image to <= maxDim and re-encode as JPEG. The OCR tier caps documents at 4 MB and
// rejects HEIC, which full-res phone photos break. PDFs and undecodable images pass through as raw bytes.
function _imageToOcrBase64(url, maxDim){
  maxDim = maxDim || 2200;
  return fetch(url).then(function(r){ if(!r.ok)throw new Error('HTTP '+r.status); return r.blob(); })
    .then(function(blob){
      if((blob.type&&blob.type.indexOf('pdf')>=0) || /\.pdf(\?|$)/i.test(url)) return _fileToBase64(blob);
      return new Promise(function(res,rej){
        var objUrl=URL.createObjectURL(blob), img=new Image();
        img.onload=function(){
          try{
            var sc=Math.min(1, maxDim/Math.max(img.naturalWidth||1, img.naturalHeight||1));
            var cw=Math.max(1,Math.round((img.naturalWidth||1)*sc)), ch=Math.max(1,Math.round((img.naturalHeight||1)*sc));
            var cv=document.createElement('canvas'); cv.width=cw; cv.height=ch;
            cv.getContext('2d').drawImage(img,0,0,cw,ch);
            var dataUrl=cv.toDataURL('image/jpeg',0.85);
            URL.revokeObjectURL(objUrl);
            res(dataUrl.slice(dataUrl.indexOf(',')+1));
          }catch(e){ URL.revokeObjectURL(objUrl); _fileToBase64(blob).then(res); }
        };
        img.onerror=function(){   // e.g. HEIC on a browser that can't decode it
          URL.revokeObjectURL(objUrl);
          // Azure's OCR rejects HEIC outright, so sending the raw bytes just returns an opaque 502.
          // Fail here with an instruction the user can act on.
          if(/heic|heif/i.test(blob.type||'') || /\.hei[cf](\?|$)/i.test(url)){
            rej(new Error('This photo is in Apple’s HEIC format, which this browser can’t convert and the reader can’t accept. Re-save or re-take it as JPEG/PNG (iPhone: Settings → Camera → Formats → Most Compatible) and upload again.'));
            return;
          }
          _fileToBase64(blob).then(res);
        };
        img.src=objUrl;
      });
    });
}
// Fetch a stored document (blob-storage URL) and return its base64 (no data: prefix) for attaching.
function _docToBase64(url){
  if(!url)return Promise.reject(new Error('no document URL'));
  return fetch(url).then(function(r){ if(!r.ok)throw new Error('HTTP '+r.status); return r.blob(); })
    .then(function(blob){ return new Promise(function(res,rej){
      var fr=new FileReader();
      fr.onload=function(){ var s=String(fr.result||''); var i=s.indexOf(','); res(i>=0?s.slice(i+1):s); };
      fr.onerror=function(){rej(new Error('read failed'));};
      fr.readAsDataURL(blob);
    }); });
}
// ── ID / benefit card autofill (Driver's License, SSN, Medicaid) ─────────────
// Read a labeled card via backend OCR and compare with the client: offer blanks, show matches, flag
// differences. Never auto-applies. Names are not applied here: the name is the record key.
var _CARD_TYPE={Drivers_License:'drivers_license',SSN_Card:'ssn',Medicaid_Card:'medicaid',Medicare_Card:'medicare'};
var _CARD_FIELD_LABEL={dob:'Date of Birth',driversLicense:"Driver's License #",street:'Street',city:'City',state:'State',zip:'ZIP',ssn:'Social Security #',medicaidId:'Medicaid ID',medicare:'Medicare #'};
var _CARD_FIELD_INPUT={dob:'ei-dob',driversLicense:'ei-dl',street:'ei-street',city:'ei-city',state:'ei-state',zip:'ei-zip',ssn:'ei-ssn',medicaidId:'ei-medicaid',medicare:'ei-medicare'};
function extractCardFields(index){
  var ctx=_docEditCtx; if(!ctx||ctx.clientType!=='homecare')return;
  var d=ctx.docs[index]; if(!d)return;
  var targetName=_curRef();   // capture now (by key) — OCR is async and the active client can change
  var type=_CARD_TYPE[_catKey(d.category)];
  if(!type){showAlert('This document type can’t be auto-read.');return;}
  if(typeof spToken==='undefined'||!spToken){showAlert('Sign in first (Settings) to read a card.');return;}
  if(typeof showToast==='function')showToast('Reading card…',1500);
  _imageToOcrBase64(d.url||d.downloadUrl).then(function(b64){
    return fetch(API_BASE+'/id-extract',{method:'POST',headers:apiHeaders(),body:JSON.stringify({fileBase64:b64,cardType:type})});
  }).then(function(r){
    if(r.ok)return r.json();
    return r.json().then(function(j){throw new Error((j&&j.error)||('HTTP '+r.status));},function(){throw new Error('HTTP '+r.status);});
  }).then(function(j){
    var fields=(j&&j.fields)||{};
    var conf=(j&&j.confidence)||{};
    if(!Object.keys(fields).length){showAlert('Couldn’t read any fields off that card. Try a clearer photo/scan.');return;}
    _showCardReview(fields,conf,targetName);
  }).catch(function(e){showAlert('Could not read the card: '+((e&&e.message)||e));});
}
// Normalize for comparison: numbers by their digits/letters only (so 123-45-6789 == 123456789),
// everything else case-insensitively.
function _cardNorm(field,v){
  v=(v==null?'':String(v)).trim();
  if(field==='ssn'||field==='medicaidId'||field==='medicare'||field==='driversLicense') return v.replace(/[^0-9A-Za-z]/g,'').toLowerCase();
  return v.toLowerCase();
}
function _showCardReview(fields,conf,targetName){
  conf=conf||{};
  targetName=targetName||_curRef();
  var prof=_recOf(targetName)||{};
  var rows=[];
  Object.keys(fields).forEach(function(k){
    if(!_CARD_FIELD_LABEL[k])return;                      // only known, applyable fields (skips name)
    if(k==='ssn'&&!ffParseSsn(fields[k]).ok)return;           // a partly read card never replaces a full SSN
    var ext=String(fields[k]||'').trim(); if(!ext)return;
    var cur=String(prof[k]||'').trim();
    var same=cur && _cardNorm(k,cur)===_cardNorm(k,ext);
    // low-confidence = the number was only a format-fallback (not found next to its label). It is
    // flagged and NOT pre-checked, so a possibly-wrong ID can't be silently applied.
    rows.push({field:k,label:_CARD_FIELD_LABEL[k],cur:cur,ext:ext,lowconf:conf[k]==='guess',state:(!cur?'fill':(same?'match':'differ'))});
  });
  if(!rows.length){showAlert('Nothing new to apply from that card.');return;}
  var warnTag='<span style="color:#b8860b;font-weight:600;font-size:11px;"> ⚠ verify — not clearly labeled on the card</span>';
  var bodyHtml=rows.map(function(r,i){
    if(r.state==='match') return '<div style="padding:6px 0;font-size:13px;"><span style="color:#166534;font-weight:700;">✓</span> <b>'+esc(r.label)+'</b> matches the card ('+esc(r.ext)+')</div>';
    if(r.state==='fill') return '<label style="display:flex;gap:8px;align-items:flex-start;padding:6px 0;font-size:13px;"><input type="checkbox" data-idx="'+i+'" class="cardfill"'+(r.lowconf?'':' checked')+' style="margin-top:3px;"><span>Fill <b>'+esc(r.label)+'</b> → <span style="color:#55232C;font-weight:600;">'+esc(r.ext)+'</span>'+(r.lowconf?warnTag:'')+'</span></label>';
    return '<div style="padding:6px 0;font-size:13px;border-top:1px dashed #DDDDDD;">'+
      '<div style="color:#b8860b;font-weight:700;">⚠ '+esc(r.label)+' differs from the card</div>'+
      '<label style="display:block;margin-top:3px;"><input type="radio" name="card'+i+'" value="keep" checked> Keep on file: <b>'+esc(r.cur)+'</b></label>'+
      '<label style="display:block;"><input type="radio" name="card'+i+'" value="use"> Use card: <span style="color:#55232C;font-weight:600;">'+esc(r.ext)+'</span>'+(r.lowconf?warnTag:'')+'</label>'+
    '</div>';
  }).join('');
  var ov=document.createElement('div');ov.className='modal-overlay open';ov.id='cardReviewModal';
  ov.innerHTML='<div class="modal-box" style="max-width:480px;">'+
    '<h3>Apply card details to '+esc((targetName&&(_formClientLabel(targetName)||_nameOfRef(targetName)))||'client')+'?</h3>'+
    '<p style="font-size:12px;color:#5B5B5B;margin-top:-4px;">Blanks are filled, matches are confirmed, and differences are yours to choose. Nothing changes until you click Apply.</p>'+
    '<div style="max-height:340px;overflow:auto;">'+bodyHtml+'</div>'+
    '<div class="modal-row"><button class="btn btn-primary" id="card-apply">Apply</button><button class="btn btn-secondary" id="card-cancel">Cancel</button></div>'+
  '</div>';
  document.body.appendChild(ov);
  var close=function(){if(ov.parentNode)ov.parentNode.removeChild(ov);};
  ov.querySelector('#card-cancel').addEventListener('click',close);
  ov.addEventListener('mousedown',function(e){if(e.target===ov)close();});
  ov.querySelector('#card-apply').addEventListener('click',function(){
    var apply={};
    rows.forEach(function(r,i){
      if(r.state==='fill'){ var cb=ov.querySelector('.cardfill[data-idx="'+i+'"]'); if(cb&&cb.checked)apply[r.field]=r.ext; }
      else if(r.state==='differ'){ var rd=ov.querySelector('input[name="card'+i+'"][value="use"]'); if(rd&&rd.checked)apply[r.field]=r.ext; }
    });
    close();
    if(Object.keys(apply).length)_applyCardFields(apply,targetName);
  });
}
function _applyCardFields(apply,targetName){
  // Write to the client the review was opened for (captured at extract time), not to whatever is
  // active now — a background sync can change activeProfileName while the OCR/review is on screen.
  var ref=targetName||_curRef();
  var prof=_recOf(ref), name=_nameOfRef(ref);
  if(!prof){showAlert('That client is no longer available — nothing was applied.');return;}
  var sameClient=_isCurClient(ref);
  Object.keys(apply).forEach(function(k){
    prof[k]=apply[k];
    var inputId=_CARD_FIELD_INPUT[k]; var el=sameClient&&inputId&&document.getElementById(inputId);
    if(el)el.value=apply[k];                              // reflect in the Profile form if it's open
  });
  saveClients(getClients());
  if(typeof saveProfileSP==='function')saveProfileSP(name,prof);
  if(typeof addAuditEntry==='function')_auditClientRef(ref,'Applied card details: '+Object.keys(apply).map(function(k){return _CARD_FIELD_LABEL[k]||k;}).join(', '));
  if(typeof showToast==='function')showToast('✓ Applied '+Object.keys(apply).length+' field(s) from the card',3000);
}
function openDocEditModal(index){
  var ctx=_docEditCtx;if(!ctx)return; var d=ctx.docs[index];if(!d)return;
  var ov=document.createElement('div');ov.className='modal-overlay open';
  ov.innerHTML='<div class="modal-box" style="max-width:380px;">'+
    '<h3>Edit Document</h3>'+
    '<p>Rename this document or change its category.</p>'+
    '<label class="qc-l" for="de-name">Name</label><input id="de-name" class="qc-i" maxlength="120" value="'+esc(d.displayName||d.name||'')+'">'+
    docCategoryFieldHtml('de-cat',_docCatLabel(d.category))+
    '<div class="modal-row"><button class="btn btn-primary" id="de-save">Save</button><button class="btn btn-secondary" id="de-cancel">Cancel</button></div>'+
  '</div>';
  document.body.appendChild(ov);
  var close=function(){if(ov.parentNode)ov.parentNode.removeChild(ov);};
  ov.querySelector('#de-cancel').addEventListener('click',close);
  ov.addEventListener('mousedown',function(e){if(e.target===ov)close();});
  ov.querySelector('#de-save').addEventListener('click',function(){
    var name=(ov.querySelector('#de-name').value||'').trim();var cat=ov.querySelector('#de-cat').value;
    if(!name){ov.querySelector('#de-name').focus();return;}
    var btn=ov.querySelector('#de-save');btn.textContent='Saving…';btn.disabled=true;
    fetch(API_BASE+'/documents/meta',{method:'PATCH',headers:apiHeaders(),body:JSON.stringify({clientType:ctx.clientType,clientId:ctx.clientId,name:d.name,displayName:name,category:cat})})
      .then(function(r){if(!r.ok)throw new Error('Save failed ('+r.status+')');close();if(typeof ctx.refresh==='function')ctx.refresh();})
      .catch(function(e){btn.textContent='Save';btn.disabled=false;showAlert(String(e));});
  });
  setTimeout(function(){var n=ov.querySelector('#de-name');if(n){n.focus();}},30);
}
// In-app document preview (lightbox) — images inline, PDFs in a frame, else open in a tab.
function openDocPreview(index){
  var ctx=_docEditCtx;if(!ctx)return true; var d=ctx.docs[index];if(!d)return true;
  var name=d.displayName||d.name||'Document';
  var ext=(name.split('.').pop()||'').toLowerCase();
  var isImg=['jpg','jpeg','png','gif','webp','bmp'].indexOf(ext)>=0;
  var isPdf=ext==='pdf';
  if(!isImg&&!isPdf){_openPhiWindow(d.url);return false;}
  var ov=document.createElement('div');ov.className='modal-overlay open doc-lightbox';
  var body=isImg?'<img src="'+esc(safeUrl(d.url))+'" alt="'+esc(name)+'" class="doc-lb-img">':'<iframe src="'+esc(safeUrl(d.url))+'" class="doc-lb-frame" title="'+esc(name)+'"></iframe>';
  ov.innerHTML='<div class="doc-lb-box">'+
    '<div class="doc-lb-head"><span class="doc-lb-title" title="'+esc(name)+'">'+esc(name)+'</span>'+
      '<span class="doc-lb-actions">'+
        '<a class="btn btn-secondary btn-sm" href="'+esc(safeUrl(d.downloadUrl||d.url))+'" download>Download</a>'+
        '<a class="btn btn-secondary btn-sm" href="'+esc(safeUrl(d.url))+'" target="_blank" rel="noopener">Open in tab</a>'+
        '<button class="btn btn-secondary btn-sm doc-lb-close">Close</button>'+
      '</span></div>'+
    '<div class="doc-lb-body">'+body+'</div>'+
  '</div>';
  document.body.appendChild(ov);
  var close=function(){if(ov.parentNode)ov.parentNode.removeChild(ov);};
  ov.querySelector('.doc-lb-close').addEventListener('click',close);
  ov.addEventListener('mousedown',function(e){if(e.target===ov)close();});
  return false;
}
// Clean colour-coded file icon for non-image documents.
function _docFileIcon(ext){
  var colors={pdf:'#e2574c',doc:'#2b7cd3',docx:'#2b7cd3',txt:'#5B5B5B',xls:'#166534',xlsx:'#166534',csv:'#166534'};
  var col=colors[ext]||'#5B5B5B';
  return '<span class="doc-fileicon" style="color:'+col+'">'+
    '<svg viewBox="0 0 24 24" width="38" height="38" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"><path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><polyline points="14 2 14 8 20 8"/></svg>'+
    '<span class="doc-fileicon-ext">'+esc((ext||'FILE').toUpperCase().slice(0,4))+'</span>'+
  '</span>';
}
// Shared modern document uploader (drop zone + category combobox + scan) for all 3 panes.
function docCategoryFieldHtml(id,value){
  var chips=DOC_CATS.map(function(c){return '<button type="button" class="doc-chip" onclick="var e=document.getElementById(\''+id+'\');if(e){e.value=this.textContent;e.focus();}">'+esc(c[1])+'</button>';}).join('');
  return '<div class="doc-field"><label class="doc-flabel" for="'+id+'">Category</label>'+
    '<input id="'+id+'" class="doc-input" value="'+esc(value||'Other')+'" placeholder="Type a category, or tap one below" autocomplete="off">'+
    '<div class="doc-chips">'+chips+'</div>'+
  '</div>';
}
function docUploaderHtml(o){
  return '<div class="doc-uploader">'+
    '<div class="doc-uploader-head"><h4>'+esc(o.title)+'</h4><p>'+esc(o.subtitle)+'</p></div>'+
    (o.hasCategory?docCategoryFieldHtml(o.catId,'Other'):'')+
    '<label class="doc-drop" id="'+o.fileId+'-drop" for="'+o.fileId+'" ondragover="event.preventDefault();this.classList.add(\'dragover\')" ondragleave="this.classList.remove(\'dragover\')" ondrop="_docDrop(event,\''+o.fileId+'\')">'+
      '<svg class="doc-drop-icon" viewBox="0 0 24 24" width="26" height="26" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"><path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/><polyline points="7 9 12 4 17 9"/><line x1="12" y1="4" x2="12" y2="15"/></svg>'+
      '<span class="doc-drop-text"><b>Choose a file</b> or drag it here</span>'+
      '<span class="doc-drop-file" id="'+o.fileId+'-name"></span>'+
      '<input type="file" id="'+o.fileId+'" accept=".pdf,.jpg,.jpeg,.png,.doc,.docx,.heic,.webp" multiple style="position:absolute;width:1px;height:1px;opacity:0;overflow:hidden;" onchange="_docShowPick(this)">'+
    '</label>'+
    '<div class="doc-uploader-actions">'+
      '<button class="btn btn-primary" onclick="'+o.uploadFn+'">Upload</button>'+
      '<input type="file" id="'+o.scanId+'" accept="image/*" capture="environment" style="display:none" onchange="'+o.scanFn+'">'+
      '<button class="btn btn-secondary" onclick="document.getElementById(\''+o.scanId+'\').click()">📷 Scan / Photo</button>'+
    '</div>'+
    '<span id="'+o.statusId+'" class="doc-upload-status"></span>'+
  '</div>'+
  '<div id="'+o.listId+'"><div class="doc-empty">Loading…</div></div>';
}
function _docShowPick(input){
  var el=document.getElementById(input.id+'-name');
  if(el)el.textContent=input.files&&input.files.length?(input.files.length>1?input.files.length+' files selected':input.files[0].name):'';
  var drop=document.getElementById(input.id+'-drop');if(drop)drop.classList.toggle('has-file',!!(input.files&&input.files.length));
}
function _docDrop(e,fileId){
  e.preventDefault();
  var inp=document.getElementById(fileId);var drop=document.getElementById(fileId+'-drop');
  if(drop)drop.classList.remove('dragover');
  if(inp&&e.dataTransfer&&e.dataTransfer.files&&e.dataTransfer.files.length){
    try{inp.files=e.dataTransfer.files;}catch(err){}
    _docShowPick(inp);
  }
}
function renderHcDocList(clientId,docs){
  renderDocGrid(document.getElementById('hcDocList'),docs,{clientType:'homecare',clientId:clientId,refresh:function(){loadHcDocs(clientId);}});
}
// Documents go up one per request. When some fail, the ones that made it are remembered, so pressing
// Upload again with the same selection sends only the failures instead of duplicating the rest.
function _docFileKey(ctx,f){ return ctx+'|'+f.name+'|'+f.size+'|'+(f.lastModified||0); }
// Each file keeps one upload id until it is confirmed. If an upload reached the server but the answer
// was lost, sending it again with the same id is recognized there instead of storing a second copy.
var _docUploadIds=Object.create(null);
function _addUploadId(fd,ctx,f){
  var k=_docFileKey(ctx,f);
  fd.append('uploadId',_docUploadIds[k]||(_docUploadIds[k]=Date.now().toString(36)+Math.random().toString(36).slice(2,12)));
  return k;
}
function _uploadIdDone(k){ delete _docUploadIds[k]; }
async function _uploadDocsOneByOne(fields, files, wrap){
  var ctx=fields.clientType+':'+fields.clientId, res={ok:[],skipped:[],failed:[],error:null}, keys=[];
  for(var i=0;i<files.length;i++){
    var f=files[i], key=_docFileKey(ctx,f); keys.push(key);
    if(_docUploadedOnce[key]){ res.skipped.push(f.name); continue; }
    var fd=new FormData();
    Object.keys(fields).forEach(function(k){ fd.append(k,fields[k]); });
    fd.append('file', wrap?wrap(f):f);
    _addUploadId(fd,ctx,f);
    try{
      var r=await fetch(API_BASE+'/documents',{method:'POST',headers:authUploadHeaders(),body:fd});
      if(!r.ok)throw new Error('Upload failed ('+r.status+')');
      _docUploadedOnce[key]=true; _uploadIdDone(key); res.ok.push(f.name);
    }catch(e){ res.failed.push(f.name); res.error=e; }
  }
  // All in: forget them, so choosing the same file again later is a deliberate new upload.
  if(!res.failed.length) keys.forEach(function(k){ delete _docUploadedOnce[k]; });
  return res;
}
function _docUploadFailText(res){
  var done=res.ok.length+res.skipped.length;
  return 'Upload failed for '+res.failed.join(', ')+' ('+((res.error&&res.error.message)||'error')+').'+
    (done?' The other '+done+' uploaded. Press Upload again to send only the failed one'+(res.failed.length>1?'s':'')+'.':'');
}
async function uploadHcDoc(){
  var clientId=getHcClientId();
  if(!clientId){showAlert('Save this client first before uploading documents.');return;}
  var input=document.getElementById('hcDocFileInput');
  if(!input||!input.files||!input.files.length){showAlert('Please select a file first.');return;}
  var cat=_catKey((document.getElementById('hcDocCategory')&&document.getElementById('hcDocCategory').value)||'Other');
  var status=document.getElementById('hcDocStatus');
  status.textContent='Uploading...';
  var files=Array.from(input.files);
  var res=await _uploadDocsOneByOne({clientType:'homecare',clientId:clientId,category:cat}, files,
    function(f){ return new File([f],cat+'__'+f.name,{type:f.type}); });
  if(res.ok.length) aiTrack('DocumentUploaded',{clientType:'homecare',clientId:clientId,category:cat,files:res.ok.join(', ')});
  if(res.failed.length){ status.textContent=_docUploadFailText(res); if(res.ok.length)loadHcDocs(clientId); return; }
  status.textContent='';input.value='';loadHcDocs(clientId);
}
function handleDocScan(input){
  var clientId=getHcClientId();
  if(!clientId){showAlert('Save this client first before uploading documents.');return;}
  if(!input||!input.files||!input.files.length)return;
  var cat=_catKey((document.getElementById('hcDocCategory')&&document.getElementById('hcDocCategory').value)||'Other');
  var status=document.getElementById('hcDocStatus');
  if(status)status.textContent='Uploading scanned image…';
  var fd=new FormData();
  fd.append('clientType','homecare');fd.append('clientId',clientId);fd.append('category',cat);
  var f=input.files[0];
  var prefixedFile=new File([f],cat+'__'+f.name,{type:f.type});
  fd.append('file',prefixedFile);
  var _uk=_addUploadId(fd,'scan:'+fd.get('clientType')+':'+fd.get('clientId'),f);
  fetch(API_BASE+'/documents',{method:'POST',headers:authUploadHeaders(),body:fd})
  .then(function(r){if(!r.ok)throw new Error('Upload failed ('+r.status+')');_uploadIdDone(_uk);return r;})
  .then(function(){
    aiTrack('DocumentUploaded',{clientType:'homecare',clientId:clientId,category:cat,files:f.name,source:'scan'});
    if(status)status.textContent='';input.value='';loadHcDocs(clientId);
  })
  .catch(function(e){if(status)status.textContent='Upload failed: '+e;});
}
function deleteHcDoc(clientId,encodedName){
  showConfirm('Delete this document?',function(){
    fetch(API_BASE+'/documents?clientType=homecare&clientId='+clientId,{method:'DELETE',headers:apiHeaders(),body:JSON.stringify({name:decodeURIComponent(encodedName)})})
    .then(function(r){if(!r.ok)throw new Error('HTTP '+r.status);loadHcDocs(clientId);}).catch(function(e){showAlert('Delete failed: '+e);});
  },{title:'Delete Document',okText:'Delete'});
}

// ── CAREGIVER DOCUMENTS ──────────────────────────────────────
function loadCgDocs(cgId){
  var sec=document.getElementById('cgDocsSection');if(!sec)return;
  sec.innerHTML='<div style="font-weight:600;font-size:12px;margin-bottom:8px;color:#55232C;">Documents <span style="font-weight:normal;color:#5B5B5B;font-size:11px;">(SSN card, license, certs)</span></div>'+
    '<div id="cgDocList" style="margin-bottom:8px;"><div style="color:#5B5B5B;font-size:12px;">Loading...</div></div>'+
    '<div style="display:flex;gap:8px;align-items:center;flex-wrap:wrap;">'+
    '<input type="file" id="cgDocFileInput" accept=".pdf,.jpg,.jpeg,.png,.doc,.docx" multiple style="font-size:11px;flex:1;min-width:0;">'+
    '<button class="btn btn-primary btn-sm" onclick="uploadCgDoc(\''+cgId+'\')">Upload</button>'+
    '</div>'+
    '<span id="cgDocStatus" style="font-size:11px;color:#666;"></span>';
  fetch(API_BASE+'/documents?clientType=caregiver&clientId='+cgId,{headers:apiHeaders()})
  .then(function(r){ if(!r.ok)throw new Error('HTTP '+r.status); return r.json(); })
  .then(function(docs){
    var list=document.getElementById('cgDocList');if(!list)return;
    if(!Array.isArray(docs)||!docs.length){list.innerHTML='<div style="color:#5B5B5B;font-size:12px;">No documents yet.</div>';return;}
    list.innerHTML='';
    docs.forEach(function(d){
      var kb=d.size?Math.round(d.size/1024)+'KB':'';
      var div=document.createElement('div');
      div.style.cssText='display:flex;align-items:center;gap:6px;padding:5px 0;border-bottom:1px solid #f0f0f0;font-size:12px;';
      div.innerHTML='<a href="'+esc(safeUrl(d.url))+'" target="_blank" style="flex:1;color:#55232C;text-decoration:none;word-break:break-all;">'+esc(d.name)+'</a>'+
        '<span style="color:#5B5B5B;font-size:11px;">'+kb+'</span>'+
        '<button class="btn btn-danger btn-sm" style="padding:2px 8px;font-size:10px;" onclick="deleteCgDoc(\''+cgId+'\',\''+encodeURIComponent(d.name)+'\')">✕</button>';
      list.appendChild(div);
    });
  }).catch(function(err){ _renderDocLoadError('cgDocList', "loadCgDocs('"+cgId+"')", err); });
}
async function uploadCgDoc(cgId){
  var input=document.getElementById('cgDocFileInput');
  if(!input||!input.files||!input.files.length){showAlert('Please select a file first.');return;}
  var status=document.getElementById('cgDocStatus');status.textContent='Uploading...';
  var res=await _uploadDocsOneByOne({clientType:'caregiver',clientId:cgId}, Array.from(input.files));
  if(res.ok.length) aiTrack('DocumentUploaded',{clientType:'caregiver',clientId:cgId,files:res.ok.join(', ')});
  if(res.failed.length){ status.textContent=_docUploadFailText(res); if(res.ok.length)loadCgDocs(cgId); return; }
  status.textContent='';input.value='';loadCgDocs(cgId);
}
function deleteCgDoc(cgId,encodedName){
  showConfirm('Delete this document?',function(){
    fetch(API_BASE+'/documents?clientType=caregiver&clientId='+cgId,{method:'DELETE',headers:apiHeaders(),body:JSON.stringify({name:decodeURIComponent(encodedName)})})
    .then(function(r){if(!r.ok)throw new Error('HTTP '+r.status);loadCgDocs(cgId);}).catch(function(e){showAlert('Delete failed: '+e);});
  },{title:'Delete Document',okText:'Delete'});
}

//  NEW CLIENT
// Show carrier + member fields only when Program = Carrier (managed care). Used by the new-client form and
// navNewClient's reset.
function ncProgramToggle(){
  var prog=(document.getElementById('nc-program')||{}).value||'';
  var show=prog==='carrier';
  var cw=document.getElementById('nc-carrier-wrap'), mw=document.getElementById('nc-member-wrap');
  if(cw)cw.style.display=show?'':'none';
  if(mw)mw.style.display=show?'':'none';
  var iw=document.getElementById('nc-auth-import-wrap'),ml=document.getElementById('nc-auth-manual-label');
  if(iw)iw.style.display=show?'none':'';
  if(ml)ml.textContent=show?'Enter the weekly unit schedule by hand':'Enter it by hand';
  if(show){var imp=document.querySelector('input[name="nc-auth"][value="import"]');
    if(imp&&imp.checked){imp.checked=false;var l=document.querySelector('input[name="nc-auth"][value="later"]');if(l)l.checked=true;}}
  if(typeof icAuthChoice==='function')icAuthChoice();
}
// Same show/hide for the client EDIT form (ei-*): carrier + member appear only for a Carrier client.
function eiProgramToggle(){
  var prog=(document.getElementById('ei-program')||{}).value||'champs';
  var show=prog==='carrier';
  var cw=document.getElementById('ei-carrier-wrap'), mw=document.getElementById('ei-member-wrap');
  if(cw)cw.style.display=show?'':'none';
  if(mw)mw.style.display=show?'':'none';
}
// Clients other than exceptKey whose name matches (ignoring case and spacing, as the old rule did).
function _sameNameKeys(name,exceptKey){
  var nm=String(name||'').replace(/\s+/g,' ').trim().toLowerCase(), c=getClients();
  return Object.keys(c).filter(function(k){ return k!==exceptKey&&String(clientNameOf(k)||'').replace(/\s+/g,' ').trim().toLowerCase()===nm; });
}
function _sameNameMessage(name,keys){
  var c=getClients();
  return 'Already in the CRM with the name “'+name+'”:\n\n'+keys.map(function(k){
    var r=c[k]||{}, parts=[];
    if(r.medicaidId)parts.push('Medicaid '+r.medicaidId); if(r.dob)parts.push('born '+r.dob); if(r.city)parts.push(r.city);
    return '• '+clientNameOf(k)+(parts.length?' — '+parts.join(' · '):' (no Medicaid ID, date of birth or city on file)');
  }).join('\n')+'\n\nIf this is the same person, open their record instead.';
}
function createClient(opts){
  opts=opts||{};
  if(!ffCheck('nc-'))return;
  var first=(document.getElementById('nc-first').value||'').trim();
  var middle=(document.getElementById('nc-middle').value||'').trim();
  var last=(document.getElementById('nc-last').value||'').trim();
  var nickname=(document.getElementById('nc-nickname').value||'').trim();
  if(!first||!last){showAlert('First Name and Last Name are required.');return;}
  // Program is REQUIRED at creation so a client can never be mislabeled MDHHS vs Carrier.
  var ncProgram=(document.getElementById('nc-program')||{}).value||'';
  if(!ncProgram){showAlert('Please choose a Program — MDHHS (CHAMPS) or Carrier (Managed Care) — for this client.');return;}
  var ncStatus=(document.getElementById('nc-status')||{}).value||'active';
  if(ncStatus==='active' && !((document.getElementById('nc-start-date')||{}).value||'').trim()){showAlert('Service Start Date is required when the status is Active.');return;}
  // The "must import a DHS-1210 to go Active" rule is CHAMPS-only — carrier clients don't use that form.
  if(ncStatus==='active' && ncProgram!=='carrier'){showAlert('A new client can’t start as Active — a DHS-1210 authorization is required first.\n\nCreate them as “In Progress”, then import the DHS-1210 on their Authorization tab to activate them.');return;}
  var name=(first+' '+last).trim();
  // Two clients may share a name (Release 7.15); the user confirms it is a different person.
  var _same=opts.sameNameOk?[]:_sameNameKeys(name);
  if(_same.length){
    showConfirm(_sameNameMessage(name,_same)+'\n\nCreate “'+name+'” as a different person?',
      function(){ createClient({sameNameOk:true}); },
      {title:'Same name as another client',okText:'Create anyway'});
    return;
  }
  _doCreateClient(name,first,middle,last,nickname);
}
function _doCreateClient(name,first,middle,last,nickname){
  aiTrack('ClientCreated',{client:name});
  // A new record under a new key; its name is only a field.
  var rec={invoices:[],clientNotes:''}, p={}; p[name]=rec;
  p[name].clientName=name;p[name].firstName=first;p[name].middleName=middle;p[name].lastName=last;p[name].nickname=nickname;
  p[name].program=(document.getElementById('nc-program')||{}).value||'';
  p[name].carrier=(document.getElementById('nc-carrier')||{}).value||'';
  p[name].memberId=(document.getElementById('nc-member')||{}).value.trim()||'';
  if(p[name].program!=='carrier'){ p[name].carrier=''; p[name].memberId=''; }   // hidden fields keep stale values
  p[name].medicaidId=document.getElementById('nc-medicaid').value.trim();
  p[name].medicare=(document.getElementById('nc-medicare')||{}).value.trim()||'';
  p[name].hourlyRate=document.getElementById('nc-rate').value.trim();
  p[name].driversLicense=document.getElementById('nc-dl').value.trim();
  p[name].ssn=document.getElementById('nc-ssn').value.trim();
  p[name].phone=document.getElementById('nc-phone').value.trim();p[name].clientEmail=document.getElementById('nc-cemail').value.trim();
  p[name].street=document.getElementById('nc-street').value.trim();
  p[name].city=document.getElementById('nc-city').value.trim();
  p[name].state=document.getElementById('nc-state').value.trim();
  p[name].zip=document.getElementById('nc-zip').value.trim();
  p[name].county=document.getElementById('nc-county').value.trim();
  p[name].worker=document.getElementById('nc-worker-search').value.trim();
  p[name].caseworkerId=document.getElementById('nc-worker-val').value.trim();
  p[name].caregiverId=(document.getElementById('nc-caregiver-val').value||'').trim();
  p[name].liveIn=document.getElementById('nc-live-in').checked;
  p[name].startDate=document.getElementById('nc-start-date').value||'';
  p[name].clientStatus=document.getElementById('nc-status').value||'active';
  p[name].dob=(document.getElementById('nc-dob')||{}).value||'';
  p[name].gender=(document.getElementById('nc-gender')||{}).value||'';
  p[name].homePhone=((document.getElementById('nc-hphone')||{}).value||'').trim();
  p[name].preferredLanguage=langNormalize(document.getElementById('nc-lang'));
  p[name].hasComplex=false;if(!p[name].tasks)p[name].tasks=captureStates();
  var authPick=_icAuthPick(), authFile=((document.getElementById('nc-auth-file')||{}).files||[])[0];
  var key=_newClientKey(rec), cl=getClients(); rec._name=name; cl[key]=rec; saveClients(cl);
  saveProfileSP(name,_recOf(key));logActivity('client','New client added: '+name);
  if(authPick==='manual'){navDetail(key,'auth');renderAuthPane(true);}
  else if(authPick==='import'&&authFile&&!isCarrierClient(rec)){
    navDetail(key,'auth');
    if(_dhsReady())handleDhsImport({files:[authFile]},key);
    else showAlert('The PDF reader is still loading. Use “Import DHS-1210” on this tab in a moment.');
  }
  else navDetail(key);
}

// ── Unified intake: 5 steps over the one new-client form ──
var _icStep=1;
function _icDate(ymd){var m=String(ymd||'').match(/^(\d{4})-(\d{2})-(\d{2})$/);return m?m[2]+'/'+m[3]+'/'+m[1]:String(ymd||'');}
function _icAuthPick(){var r=document.querySelector('input[name="nc-auth"]:checked');return r?r.value:'later';}
function icAuthChoice(){
  var w=document.getElementById('nc-auth-file-wrap');if(w)w.style.display=_icAuthPick()==='import'?'':'none';
}
// Returns an error message for step n, or '' when it can move on.
function _icStepError(n){
  var v=function(id){return ((document.getElementById(id)||{}).value||'').trim();};
  var root=document.querySelector('.ic-step[data-step="'+n+'"]');
  if(root&&!ffCheck('nc-',root))return 'fix';
  if(n===1&&(!v('nc-first')||!v('nc-last')))return 'First Name and Last Name are required.';
  // A name already in use is shown on the Review step and confirmed on Create (Release 7.15), not blocked here.
  if(n===2&&!v('nc-program'))return 'Please choose a Program — MDHHS (CHAMPS) or Carrier (Managed Care) — for this client.';
  if(n===3&&v('nc-status')==='active'){
    if(v('nc-program')!=='carrier')return 'A new MDHHS client starts as “In Progress”. Import the DHS-1210 to make them Active.';
    if(!v('nc-start-date'))return 'Service Start Date is required when the status is Active.';
  }
  if(n===4&&_icAuthPick()==='import'&&!((document.getElementById('nc-auth-file')||{}).files||[]).length)
    return 'Choose the DHS-1210 file, or pick “Add it later”.';
  return '';
}
function icGo(n){
  if(n<1||n>5)return;
  // Moving forward checks every step being passed, so jumping ahead can't skip a required field.
  for(var k=_icStep;k<n;k++){
    var err=_icStepError(k);
    if(err){_icStep=k;icRender();if(err!=='fix')showAlert(err);return;}
  }
  _icStep=n;icRender();
}
function icRender(){
  document.querySelectorAll('.ic-step').forEach(function(el){el.classList.toggle('active',+el.dataset.step===_icStep);});
  document.querySelectorAll('#icSteps li').forEach(function(li){
    var k=+li.dataset.step;li.classList.toggle('current',k===_icStep);li.classList.toggle('done',k<_icStep);
    var b=li.querySelector('button');if(b){if(k===_icStep)b.setAttribute('aria-current','step');else b.removeAttribute('aria-current');}
  });
  var show=function(id,on){var e=document.getElementById(id);if(e)e.style.display=on?'':'none';};
  show('icBack',_icStep>1);show('icNext',_icStep<5);show('icCreate',_icStep===5);
  if(_icStep===5)icRenderReview();
}
// Possible duplicates of a new client: same name, Medicaid ID, phone, or last name + date of birth.
function icFindDupes(profiles,rec){
  var out=[],nm=(rec.firstName+' '+rec.lastName).trim().toLowerCase();
  var ph=[phoneDigits(rec.phone),phoneDigits(rec.homePhone)].filter(function(d){return d.length===10;});
  Object.keys(profiles).forEach(function(k){
    // profiles by store key (or by name from older callers)
    var c=profiles[k]||{},why=[],name=(typeof clientNameOf==='function'&&clientNameOf(k))||k;
    if(String(name).toLowerCase()===nm)why.push('same name');
    if(rec.medicaidId&&String(c.medicaidId||'').trim().toLowerCase()===rec.medicaidId.toLowerCase())why.push('same Medicaid ID');
    if(ph.length&&[phoneDigits(c.phone),phoneDigits(c.homePhone)].some(function(d){return ph.indexOf(d)>=0;}))why.push('same phone');
    if(rec.dob&&c.dob===rec.dob&&String(c.lastName||'').toLowerCase()===rec.lastName.toLowerCase())why.push('same last name and birth date');
    if(why.length)out.push({name:name,why:why});
  });
  return out;
}
function _icRec(){
  var v=function(id){return ((document.getElementById(id)||{}).value||'').trim();};
  return {firstName:v('nc-first'),middleName:v('nc-middle'),lastName:v('nc-last'),nickname:v('nc-nickname'),
    dob:v('nc-dob'),gender:v('nc-gender'),phone:v('nc-phone'),homePhone:v('nc-hphone'),clientEmail:v('nc-cemail'),
    preferredLanguage:v('nc-lang'),street:v('nc-street'),city:v('nc-city'),state:v('nc-state'),zip:v('nc-zip'),county:v('nc-county'),
    program:v('nc-program'),carrier:v('nc-carrier'),memberId:v('nc-member'),medicaidId:v('nc-medicaid'),medicare:v('nc-medicare'),
    caregiver:v('nc-caregiver-val')?v('nc-caregiver-search'):'',caseworker:v('nc-worker-val')?v('nc-worker-search'):'',
    startDate:v('nc-start-date'),status:v('nc-status')||'inactive',auth:_icAuthPick()};
}
// Information still missing after creation. Not blockers — a client can be created without paperwork.
function icOutstanding(r){
  var carrier=r.program==='carrier',out=[];
  if(!r.dob)out.push('Date of birth');
  if(!r.phone&&!r.homePhone)out.push('Phone number');
  if(!r.street||!r.zip)out.push('Address');
  if(carrier&&!r.carrier)out.push('Carrier');
  if(carrier&&!r.memberId)out.push('Carrier member #');
  if(!carrier&&!r.medicaidId)out.push('Medicaid ID');
  if(!r.caregiver)out.push('Caregiver');
  if(!r.caseworker)out.push('Caseworker');
  if(!r.startDate)out.push('Service start date');
  if(r.auth==='later')out.push(carrier?'Authorization schedule':'DHS-1210 authorization');
  return out;
}
function icRenderReview(){
  var r=_icRec(),e=esc;
  var row=function(l,v){return '<div class="ic-kv"><span>'+l+'</span><b>'+(v?e(v):'<span class="ic-none">—</span>')+'</b></div>';};
  var sec=function(t,step,body){return '<div class="ic-rsec"><div class="ic-rhead">'+t+' <a href="#" onclick="icGo('+step+');return false;">Edit</a></div>'+body+'</div>';};
  var addr=[r.street,[r.city,r.state].filter(Boolean).join(', '),r.zip].filter(Boolean).join(' ');
  var prog=r.program==='carrier'?'Carrier'+(r.carrier?' — '+r.carrier:''):(r.program==='champs'?'MDHHS (CHAMPS)':'');
  var authTxt={import:'Upload DHS-1210 after creating',manual:'Enter by hand after creating',later:'Add later'}[r.auth];
  var html=sec('Client',1,row('Name',[r.firstName,r.middleName,r.lastName].filter(Boolean).join(' ')+(r.nickname?' ('+r.nickname+')':''))+
      row('Date of birth',r.dob?_icDate(r.dob):'')+row('Phone',[r.phone,r.homePhone].filter(Boolean).join(' · '))+
      row('Email',r.clientEmail)+row('Preferred language',r.preferredLanguage)+row('Address',addr))+
    sec('Coverage',2,row('Program',prog)+(r.program==='carrier'?row('Member #',r.memberId):'')+row('Medicaid ID',r.medicaidId)+row('Medicare #',r.medicare))+
    sec('Care team',3,row('Caregiver',r.caregiver)+row('Caseworker',r.caseworker)+row('Service start',r.startDate?_icDate(r.startDate):'')+row('Status',clientStatusLabel(r.status)))+
    sec('Authorization',4,row('Plan',authTxt));
  var miss=icOutstanding(r);
  if(miss.length)html+='<div class="ic-missing"><b>Still needed later</b> (you can create the client now)<ul>'+miss.map(function(m){return '<li>'+e(m)+'</li>';}).join('')+'</ul></div>';
  document.getElementById('icReview').innerHTML=html;
  var d=icFindDupes(getClients(),r);
  document.getElementById('icDupes').innerHTML=d.length?'<div class="ic-dupes"><b>This may already be in the CRM:</b><ul>'+
    d.map(function(x){return '<li>'+e(x.name)+' — '+e(x.why.join(', '))+'</li>';}).join('')+'</ul>Check before creating a second record.</div>':'';
}

// ── Preferred Language (searchable; free text allowed for anything not listed) ──
var LANGUAGES=['English','Spanish','Arabic','Chaldean (Neo-Aramaic)','Bengali','Albanian','Polish','Ukrainian','Russian',
  'Romanian','Serbian','Bosnian','Macedonian','Greek','Italian','Armenian','Chinese (Mandarin)','Chinese (Cantonese)',
  'Vietnamese','Korean','Japanese','Tagalog','Hmong','Burmese','Karen','Nepali','Hindi','Urdu','Punjabi','Gujarati',
  'Telugu','Tamil','Farsi (Persian)','Somali','Swahili','French','Haitian Creole','German','Portuguese',
  'American Sign Language (ASL)','Other'];
function _ensureLangList(){
  var dl=document.getElementById('lang-list');if(!dl||dl.options.length)return;
  dl.innerHTML=LANGUAGES.map(function(l){return '<option value="'+esc(l)+'">';}).join('');
}
// Snap a typed value onto the list's spelling ("spanish" → "Spanish"); returns the value.
function langNormalize(el){
  if(!el)return '';
  var v=String(el.value||'').trim(),lv=v.toLowerCase();
  for(var i=0;i<LANGUAGES.length;i++){var L=LANGUAGES[i];if(L.toLowerCase()===lv||L.toLowerCase().split(' (')[0]===lv){v=L;break;}}
  el.value=v;return v;
}

//  CAREGIVERS
var _cgSsnMem = Object.create(null);
function getCaregivers(){
  try{
    var cg=JSON.parse(_store.getItem('lhca_caregivers')||'{}');
    for(var id in cg){ if(cg[id] && _cgSsnMem[id]!==undefined) cg[id].ssn=_cgSsnMem[id]; }
    return cg;
  }catch(e){return{};}
}
function saveCaregiversLS(cg){
  // HIPAA/S8: never persist MI Login passwords or SSN to localStorage. Strip them on a copy so the in-memory
  // record keeps them for the API save; SSN is cached in _cgSsnMem and overlaid by getCaregivers.
  var clean={};
  Object.keys(cg).forEach(function(k){
    var c=Object.assign({},cg[k]);
    if(c.ssn) _cgSsnMem[k]=c.ssn;
    delete c.miloginPassword;delete c.milogin_password;delete c.ssn;
    clean[k]=c;
  });
  _store.setItem('lhca_caregivers',JSON.stringify(clean));
}
function cgId(){return 'cg_'+Date.now()+'_'+Math.random().toString(36).slice(2,7);}

var cgBulkSelected={};
// Sort / pagination / column-width state for Caregivers table — mirrors Clients pattern
var _cgSort={key:'name',dir:'asc'};
// Widths sum to ~95; Caregiver column trimmed from 24 → 20 for balance.
var _cgColDefaults={name:20,status:9,phone:16,role:16,hireDate:15,clients:19};
var _cgColumnWidths=null;
var _cgPage=1;
var _cgPageSize=25;
(function loadCgPrefs(){
  try{
    var w=localStorage.getItem('lhca_cg_col_widths');if(w)_cgColumnWidths=JSON.parse(w);
    var ps=localStorage.getItem('lhca_cg_page_size');
    if(ps==='all')_cgPageSize=Infinity;else if(ps){var n=parseInt(ps);if(n>0)_cgPageSize=n;}
  }catch(e){}
})();
function sortCgBy(key){if(_cgSort.key===key)_cgSort.dir=_cgSort.dir==='asc'?'desc':'asc';else{_cgSort.key=key;_cgSort.dir='asc';}renderCaregiverGrid();}
function _cgSortCompare(a,b,cgs,profiles){
  var ca=cgs[a],cb=cgs[b];
  var key=_cgSort.key,dir=_cgSort.dir==='asc'?1:-1;
  function clientCount(id){return Object.keys(profiles).filter(function(k){return profiles[k].caregiverId===id && (profiles[k].clientStatus||'active')==='active';}).length;}
  function val(k,c,id){
    if(k==='name')return (c.name||'').toLowerCase();
    if(k==='status')return c.status||'active';
    if(k==='phone')return (c.phone||'').toLowerCase();
    if(k==='role')return (c.emptype||'').toLowerCase();
    if(k==='hireDate')return c.hireDate?new Date(c.hireDate).getTime():0;
    if(k==='clients')return clientCount(id);
    return 0;
  }
  var va=val(key,ca,a),vb=val(key,cb,b);
  if(typeof va==='string')return va.localeCompare(vb)*dir;
  return (va<vb?-1:va>vb?1:0)*dir;
}
function applyCgColWidths(){
  var headers=document.querySelectorAll('#cgTable thead th[data-col]');
  headers.forEach(function(th){var col=th.dataset.col;var w=(_cgColumnWidths&&_cgColumnWidths[col])||_cgColDefaults[col];if(w)th.style.width=w+'%';});
}
function startCgColResize(e,col){
  e.preventDefault();e.stopPropagation();
  var th=e.target.closest('th');if(!th)return;
  var startX=e.pageX,startWidth=th.offsetWidth,tableWidth=th.closest('table').offsetWidth;
  document.body.style.cursor='col-resize';document.body.style.userSelect='none';
  function onMove(ev){var d=ev.pageX-startX;var nx=Math.max(60,startWidth+d);var pct=(nx/tableWidth)*100;th.style.width=pct+'%';if(!_cgColumnWidths)_cgColumnWidths={};_cgColumnWidths[col]=pct;}
  function onUp(){document.removeEventListener('mousemove',onMove);document.removeEventListener('mouseup',onUp);document.body.style.cursor='';document.body.style.userSelect='';try{localStorage.setItem('lhca_cg_col_widths',JSON.stringify(_cgColumnWidths||{}));}catch(e){}}
  document.addEventListener('mousemove',onMove);document.addEventListener('mouseup',onUp);
}
function cgPageSizeChange(){var s=document.getElementById('cgPageSize');var v=s.value;if(v==='all')_cgPageSize=Infinity;else _cgPageSize=parseInt(v)||25;_cgPage=1;try{localStorage.setItem('lhca_cg_page_size',v);}catch(e){}renderCaregiverGrid();}
function goToCgPage(n){_cgPage=n;renderCaregiverGrid();}

function renderCaregiverGrid(){
  var cgs=getCaregivers();
  var q=(document.getElementById('cgSearch')?document.getElementById('cgSearch').value:'').toLowerCase();
  var filterStatus=(document.getElementById('cgFilterStatus')&&document.getElementById('cgFilterStatus').value)||'active';
  var profiles=getClients();   // every client by key: a same-name pair counts as two

  var allIds=Object.keys(cgs);
  var ids=allIds.filter(function(id){
    var cg=cgs[id];
    var st=cg.status||'active';
    var matchStatus=filterStatus==='all'||st===filterStatus;
    var matchQ=!q||(cg.name||'').toLowerCase().includes(q)||(cg.phone||'').includes(q)||_phoneMatch(cg.phone,q);
    return matchStatus&&matchQ;
  });
  ids.sort(function(a,b){return _cgSortCompare(a,b,cgs,profiles);});

  var headers=document.querySelectorAll('#cgTable thead th.sortable');
  headers.forEach(function(h){h.classList.remove('sort-asc','sort-desc');if(h.dataset.sortkey===_cgSort.key)h.classList.add(_cgSort.dir==='asc'?'sort-asc':'sort-desc');});
  applyCgColWidths();

  var totalMatched=ids.length;
  var totalPages=Math.max(1,Math.ceil(totalMatched/_cgPageSize));
  if(_cgPage>totalPages)_cgPage=totalPages;
  var startIdx=(_cgPage-1)*_cgPageSize;
  var endIdx=Math.min(startIdx+_cgPageSize,totalMatched);
  var visibleIds=ids.slice(startIdx,endIdx);
  var countEl=document.getElementById('cgTableCount');
  if(countEl){
    if(!totalMatched)countEl.textContent='';
    else if(_cgPageSize===Infinity||totalMatched<=_cgPageSize)countEl.textContent=totalMatched+' caregiver'+(totalMatched===1?'':'s');
    else countEl.textContent='Showing '+(startIdx+1)+'–'+endIdx+' of '+totalMatched;
  }
  var pageControls=document.getElementById('cgPageControls');
  if(pageControls){
    if(totalPages<=1)pageControls.innerHTML='';
    else {
      var html='<button class="pg-btn" onclick="goToCgPage('+(_cgPage-1)+')"'+(_cgPage===1?' disabled':'')+'>‹</button>';
      var startPg=Math.max(1,_cgPage-2),endPg=Math.min(totalPages,startPg+4);
      if(endPg-startPg<4)startPg=Math.max(1,endPg-4);
      for(var p=startPg;p<=endPg;p++)html+='<button class="pg-btn'+(p===_cgPage?' active':'')+'" onclick="goToCgPage('+p+')">'+p+'</button>';
      html+='<button class="pg-btn" onclick="goToCgPage('+(_cgPage+1)+')"'+(_cgPage===totalPages?' disabled':'')+'>›</button>';
      pageControls.innerHTML=html;
    }
  }

  var tbody=document.getElementById('cgTableBody');if(!tbody)return;tbody.innerHTML='';
  var empty=document.getElementById('cgTableEmpty');
  if(!ids.length){if(empty)empty.style.display='block';return;}
  if(empty)empty.style.display='none';
  visibleIds.forEach(function(id){
    var cg=cgs[id];
    var st=cg.status||'active';
    var stLabel=st.charAt(0).toUpperCase()+st.slice(1);
    var clientCount=Object.keys(profiles).filter(function(k){return profiles[k].caregiverId===id && (profiles[k].clientStatus||'active')==='active';}).length;
    var displayName=(cg.firstName&&cg.lastName)?(cg.firstName+(cg.middleName?' '+cg.middleName:'')+' '+cg.lastName).trim():(cg.name||id);
    var tr=document.createElement('tr');
    var hrefCg=buildCaregiverUrl(id);
    var checked=cgBulkSelected[id]?'checked':'';
    tr.innerHTML=
      '<td style="width:26px;" onclick="event.stopPropagation()"><input type="checkbox" class="cg-select" data-id="'+esc(id)+'" '+checked+' onchange="toggleBulkCaregiver(\''+escJsAttr(id)+'\',this)" style="width:12px;height:12px;cursor:pointer;"></td>'+
      '<td><a href="'+hrefCg+'" class="link-plain" style="display:block;" onclick="return navClick(event,this.getAttribute(\'href\'))"><div class="ct-name">'+esc(displayName)+(cg.nickname?'<span style="font-weight:normal;color:var(--text-subtle);"> ('+esc(cg.nickname)+')</span>':'')+'</div><div class="ct-id">'+esc(cg.email||'No email')+'</div></a></td>'+
      '<td><span class="status-inline st-pill st-'+cssToken(st)+'"><span class="status-dot '+cssToken(st)+'"></span>'+esc(stLabel)+'</span></td>'+
      '<td style="color:var(--text-muted);font-size:12px;">'+esc(fmtPhone(cg.phone)||'—')+'</td>'+
      '<td style="color:var(--text-muted);font-size:12px;">'+esc(cg.emptype||'—')+'</td>'+
      '<td style="color:var(--text-muted);font-size:12px;">'+esc(cg.hireDate||'—')+'</td>'+
      '<td style="color:var(--text);font-size:12px;">'+clientCount+'</td>';
    tr.addEventListener('click',function(e){
      if(e.target.closest('a')||e.target.tagName==='BUTTON'||e.target.tagName==='INPUT')return;
      openCgDetail(id);
    });
    tbody.appendChild(tr);
  });

  var sel=document.getElementById('cgPageSize');
  if(sel){var savedPs=_cgPageSize===Infinity?'all':String(_cgPageSize);if(sel.value!==savedPs)sel.value=savedPs;}
}
function toggleBulkCaregiver(id,cb){
  if(cb.checked)cgBulkSelected[id]=true;else delete cgBulkSelected[id];
  var count=Object.keys(cgBulkSelected).length;
  var bar=document.getElementById('cgBulkBar');
  if(bar){bar.classList.toggle('visible',count>0);var lbl=document.getElementById('cgBulkCount');if(lbl)lbl.textContent=count+' selected';}
}
function clearCgBulkSelect(){cgBulkSelected={};var bar=document.getElementById('cgBulkBar');if(bar)bar.classList.remove('visible');var sa=document.getElementById('cgSelectAll');if(sa)sa.checked=false;renderCaregiverGrid();}
function toggleAllCaregivers(cb){
  document.querySelectorAll('.cg-select').forEach(function(c){
    c.checked=cb.checked;
    var id=c.dataset.id;
    if(cb.checked)cgBulkSelected[id]=true;else delete cgBulkSelected[id];
  });
  var count=Object.keys(cgBulkSelected).length;
  var bar=document.getElementById('cgBulkBar');
  if(bar){bar.classList.toggle('visible',count>0);var lbl=document.getElementById('cgBulkCount');if(lbl)lbl.textContent=count+' selected';}
}
function bulkSetCaregiverStatus(status){
  var ids=Object.keys(cgBulkSelected);if(!ids.length)return;
  var cgs=getCaregivers(),changed=0;
  ids.forEach(function(id){if(cgs[id]){cgs[id].status=status;changed++;}});
  saveCaregiversLS(cgs);
  batchSaveWithSummary('Caregiver status', ids.filter(function(id){return cgs[id];}).map(function(id){var th=function(){return saveCaregiverAPI(id,cgs[id],true);};th._label=(cgs[id]&&cgs[id].name)||id;return th;}));
  logActivity('status','Bulk caregiver update: '+changed+' set to '+status);
  clearCgBulkSelect();updateStats();
  showAlert(changed+' caregiver'+(changed!==1?'s':'')+' updated to '+status+'.');
}
function bulkDeleteCaregivers(){
  var ids=Object.keys(cgBulkSelected);if(!ids.length){showAlert('No caregivers selected.');return;}
  var cgs=getCaregivers();
  var seen=_rosterSeen('caregiver',ids);
  var preview=ids.slice(0,5).map(function(id){return '• '+(cgs[id]?cgs[id].name||id:id);}).join('\n')+(ids.length>5?'\n• …and '+(ids.length-5)+' more':'');
  showConfirm(
    'Delete '+ids.length+' caregiver'+(ids.length>1?'s':'')+'?\n\n'+preview+'\n\nThis cannot be undone.',
    async function(){
      var out=await _deleteRoster('caregiver',seen), n=out.deleted.length;
      if(n)logActivity('delete','Bulk caregiver delete: '+n+' removed');
      clearCgBulkSelect();updateStats();
      if(!out.failed.length)showAlert(n+' caregiver'+(n!==1?'s':'')+' deleted.');
    },
    {title:'Delete '+ids.length+' Caregivers?',okText:'Delete '+ids.length+(ids.length>1?' Caregivers':' Caregiver'),danger:true}
  );
}
function showNewCaregiverForm(){
  document.getElementById('cgFormWrap').style.display='block';
  document.getElementById('cgFormTitle').textContent='New Caregiver';
  document.getElementById('cg-editing-id').value='';
  ['cg-first','cg-middle','cg-last','cg-nickname','cg-phone','cg-email','cg-dl','cg-ssn','cg-street','cg-city','cg-state','cg-zip','cg-county','cg-dob','cg-gender','cg-hire','cg-pay','cg-champs','cg-milogin-user','cg-milogin-pass','cg-notes'].forEach(function(id){var e=document.getElementById(id);if(e)e.value='';});
  document.getElementById('cg-status').value='active';document.getElementById('cg-emptype').value='full-time';
  document.getElementById('cgDeleteBtn').style.display='none';
  var cgDocSec=document.getElementById('cgDocsSection');if(cgDocSec)cgDocSec.style.display='none';
  document.getElementById('cgFormWrap').scrollIntoView({behavior:'smooth'});
}
// (Removed) editCaregiver() populated the old inline form, replaced by the detail pane.
function _cgDisplayName(first,middle,last){
  return ((first||'')+((middle||'')?(' '+middle):'')+' '+(last||'')).trim();
}
function saveCaregiver(){
  if(!ffCheck('cg-'))return;
  var first=(document.getElementById('cg-first').value||'').trim();
  var middle=(document.getElementById('cg-middle').value||'').trim();
  var last=(document.getElementById('cg-last').value||'').trim();
  var nickname=(document.getElementById('cg-nickname').value||'').trim();
  if(!first||!last){showAlert('First Name and Last Name are required.');return;}
  var name=(first+' '+last).trim();
  aiTrack('CaregiverSaved',{caregiver:name});
  var cgs=getCaregivers();
  var id=document.getElementById('cg-editing-id').value||cgId();
  cgs[id]={name:name,firstName:first,middleName:middle,lastName:last,nickname:nickname,
    status:document.getElementById('cg-status').value,phone:document.getElementById('cg-phone').value,
    email:document.getElementById('cg-email').value,
    driversLicense:(document.getElementById('cg-dl')||{}).value||'',
    ssn:_typedSecret(document.getElementById('cg-ssn')),
    street:document.getElementById('cg-street').value,
    city:document.getElementById('cg-city').value,
    state:document.getElementById('cg-state').value,
    zip:document.getElementById('cg-zip').value,
    county:document.getElementById('cg-county').value,
    address:[document.getElementById('cg-street').value,document.getElementById('cg-city').value,document.getElementById('cg-state').value,document.getElementById('cg-zip').value].filter(Boolean).join(', '),
    dob:(document.getElementById('cg-dob')||{}).value||'',
    hireDate:document.getElementById('cg-hire').value,emptype:document.getElementById('cg-emptype').value,
    payRate:document.getElementById('cg-pay').value,
    champsId:(document.getElementById('cg-champs')||{}).value||'',
    miloginUsername:(document.getElementById('cg-milogin-user')||{}).value||'',
    miloginPassword:_typedSecret(document.getElementById('cg-milogin-pass')),
    gender:(document.getElementById('cg-gender')||{}).value||'',
    notes:document.getElementById('cg-notes').value};
  saveCaregiversLS(cgs);saveCaregiverAPI(id, cgs[id]);hideCgForm();updateStats();
  // Return to detail view if we were editing an existing caregiver
  if(id&&document.getElementById('cg-editing-id').value){
    openCgDetail(id);
  } else {
    document.getElementById('cgGridView').style.display='';renderCaregiverGrid();
  }
}
function deleteCaregiver(){
  var id=document.getElementById('cg-editing-id').value;if(!id)return;
  var cgs=getCaregivers();var cgName=(cgs[id]&&cgs[id].name)||id;
  var seen=_rosterSeen('caregiver',[id]);
  showConfirm('Delete caregiver "'+cgName+'"? This cannot be undone.',function(){_doDeleteCaregiver(id,seen);},{title:'Delete Caregiver',okText:'Delete'});
}
async function _doDeleteCaregiver(id,seen){
  var out=await _deleteRoster('caregiver',seen||_rosterSeen('caregiver',[id])); if(!out.deleted.length)return;
  addAuditEntry('','Caregiver DELETED: '+out.deleted[0]+' by '+currentUserEmail());
  aiTrack('CaregiverDeleted',{caregiverId:id,caregiverName:out.deleted[0]});
  if(activeCgId&&activeCgId!==id){ renderCaregiverGrid();updateStats(); return; }   // someone else's page is open by now
  hideCgForm();activeCgId=null;
  document.getElementById('cgDetailView').style.display='none';
  document.getElementById('cgGridView').style.display='';
  renderCaregiverGrid();updateStats();
}
function hideCgForm(){
  document.getElementById('cgFormWrap').style.display='none';
  // If neither detail nor grid is visible, show grid
  var dv=document.getElementById('cgDetailView');
  var gv=document.getElementById('cgGridView');
  if(gv&&gv.style.display==='none'&&(!dv||dv.style.display==='none')){
    gv.style.display='';
    renderCaregiverGrid();
  }
}


// --- Caregiver detail view ---
var activeCgId=null;
function openCgDetail(id){
  var cg=getCaregivers()[id];if(!cg)return;
  activeCgId=id;
  _dashRemember('caregiver',id);
  // Breadcrumb "Caregivers > [name]" with the parent clickable, matching client detail.
  bc([{l:'Caregivers',fn:navCaregivers},{l:cg.name||''}]);
  document.getElementById('cgGridView').style.display='none';
  document.getElementById('cgFormWrap').style.display='none';
  document.getElementById('cgDetailView').style.display='block';
  var ini=(cg.name||'?').split(' ').map(function(w){return w[0]||'';}).slice(0,2).join('').toUpperCase();
  document.getElementById('cgDetailAvatar').textContent=ini;
  document.getElementById('cgDetailName').textContent=cg.name||'';
  var st=cg.status||'active';
  document.getElementById('cgDetailMeta').innerHTML=esc(cg.emptype||'')+(cg.payRate?' · $'+esc(cg.payRate)+'/hr':'')+
    ' &nbsp;<span class="cs-badge cs-'+cssToken(st)+'">'+esc(st.charAt(0).toUpperCase()+st.slice(1))+'</span>';
  switchCgTab('overview');
}
function showCgGrid(){
  activeCgId=null;
  document.getElementById('cgDetailView').style.display='none';
  document.getElementById('cgGridView').style.display='';
  renderCaregiverGrid();
}

// ── SIGNING TEMPLATES (admin uploader in Settings) ──────────────
async function loadSigningTemplates(){
  var host=document.getElementById('signTplList');if(!host)return;
  try{
    var resp=await fetch(API_BASE+'/signing/templates',{headers:apiHeaders()});
    if(!resp.ok)throw new Error('HTTP '+resp.status);
    var arr=await resp.json();
    if(!arr.length){host.innerHTML='<div style="padding:14px;color:#5B5B5B;text-align:center;">No templates uploaded yet. Pick a PDF above to add your first one.</div>';return;}
    host.innerHTML=arr.map(function(t){
      var when=new Date(t.created_at).toLocaleDateString();
      return '<div style="display:flex;align-items:center;gap:10px;padding:10px 14px;border-bottom:1px solid #F3F3F3;">'+
        '<div style="flex:1;min-width:0;">'+
          '<div style="font-weight:600;color:#222222;">'+esc(t.name)+(t.version?' <span style="color:#5B5B5B;font-weight:400;font-size:11px;">('+esc(t.version)+')</span>':'')+'</div>'+
          '<div style="font-size:11px;color:#5B5B5B;">Uploaded '+when+(t.is_active?'':' · Inactive')+'</div>'+
        '</div>'+
      '</div>';
    }).join('');
  }catch(e){
    host.innerHTML='<div style="padding:14px;color:#92400E;font-size:12px;">Could not load templates: '+esc(e.message||'unknown')+'</div>';
  }
}
async function uploadSigningTemplate(){
  var fileInp=document.getElementById('signTplFile');var nameInp=document.getElementById('signTplName');var verInp=document.getElementById('signTplVersion');
  if(!fileInp.files||!fileInp.files[0]){showAlert('Pick a PDF file first.');return;}
  var file=fileInp.files[0];
  if(file.type!=='application/pdf'&&!/\.pdf$/i.test(file.name)){showAlert('Only PDF files are accepted as signing templates.');return;}
  var name=(nameInp.value||'').trim()||file.name.replace(/\.pdf$/i,'');
  var version=(verInp.value||'').trim()||'v1';
  try{
    showToast('Uploading '+file.name+'…',2000);
    // Step 1: upload PDF bytes
    var upResp=await fetch(API_BASE+'/signing/templates/upload?name='+encodeURIComponent(name.replace(/\s+/g,'_'))+'&version='+encodeURIComponent(version),{
      method:'POST',headers:Object.assign({},apiHeaders(),{'Content-Type':'application/pdf'}),body:file
    });
    var upData=await upResp.json();
    if(!upResp.ok)throw new Error(upData.error||'Upload failed ('+upResp.status+')');
    // Step 2: register the template
    var regResp=await fetch(API_BASE+'/signing/templates',{
      method:'POST',headers:apiHeaders(),body:JSON.stringify({name:name,version:version,blobPath:upData.blobPath})
    });
    var regData=await regResp.json();
    if(!regResp.ok)throw new Error(regData.error||'Register failed ('+regResp.status+')');
    showToast('✓ Template uploaded',3000);
    fileInp.value='';nameInp.value='';verInp.value='';
    loadSigningTemplates();
  }catch(e){
    showAlert('Upload failed: '+(e.message||e));
  }
}

// ── SIGNING REQUESTS (per-caregiver panel) ──────────────────────
async function loadCgSigningRequests(){
  var host=document.getElementById('cgSigList');if(!host||!activeCgId)return;
  host.innerHTML='<div style="padding:14px;color:#5B5B5B;text-align:center;font-size:12px;">Loading…</div>';
  try{
    var resp=await fetch(API_BASE+'/signing/list?caregiverId='+encodeURIComponent(activeCgId),{headers:apiHeaders()});
    if(!resp.ok)throw new Error('HTTP '+resp.status);
    var arr=await resp.json();
    if(!arr.length){host.innerHTML='<div style="padding:14px;color:#5B5B5B;text-align:center;font-size:12px;">No signing requests yet. Use the Send for Signature button above to create one.</div>';return;}
    var now=Date.now();
    host.innerHTML=arr.map(function(r){
      var status=r.status||'sent';
      var locked=!!r.locked_at;
      var color=status==='signed'?'#166534':status==='revoked'?'#888':locked?'#B91C1C':status==='expired'?'#888':'#55232C';
      var label=locked?'LOCKED':status.toUpperCase();
      var expDate=new Date(r.expires_at);
      var expDays=Math.round((expDate-now)/86400000);
      var expText=status==='signed'?'Signed '+new Date(r.signed_at).toLocaleDateString()
                 :status==='revoked'?'Revoked'
                 :status==='expired'||now>expDate?'Expired '+expDate.toLocaleDateString()
                 :locked?'Locked — needs resend'
                 :('Expires in '+expDays+'d ('+expDate.toLocaleDateString()+')');
      var actions='';
      if(status==='signed')actions+='<button class="btn btn-secondary btn-sm" style="font-size:11px;padding:3px 8px;" onclick="downloadSignedDoc('+r.id+')">Download</button>';
      if(status!=='signed'&&status!=='revoked')actions+='<button class="btn btn-secondary btn-sm" style="font-size:11px;padding:3px 8px;" onclick="revokeSigningRequest('+r.id+')">Revoke</button>';
      if(locked||status==='expired'||status==='revoked'||(now>expDate&&status!=='signed'))actions+='<button class="btn btn-primary btn-sm" style="font-size:11px;padding:3px 8px;" onclick="resendSigningRequest('+r.id+')">Resend</button>';
      actions+='<button class="btn btn-secondary btn-sm" style="font-size:11px;padding:3px 8px;" onclick="viewSigningAudit('+r.id+')">Audit</button>';
      return '<div style="padding:10px 14px;border-bottom:1px solid #F3F3F3;display:flex;align-items:center;gap:10px;flex-wrap:wrap;">'+
        '<div style="flex:1;min-width:200px;">'+
          '<div style="font-weight:600;font-size:12px;color:#222222;">'+esc(r.template_name||'Document')+(r.template_version?' <span style="color:#5B5B5B;font-weight:400;">('+esc(r.template_version)+')</span>':'')+'</div>'+
          '<div style="font-size:11px;color:#5B5B5B;">'+esc(expText)+(locked?' · '+(r.verification_attempts||0)+' failed DOB attempts':'')+'</div>'+
        '</div>'+
        '<span style="font-size:10px;font-weight:700;color:#fff;background:'+color+';padding:2px 7px;border-radius:3px;">'+label+'</span>'+
        '<div style="display:flex;gap:5px;">'+actions+'</div>'+
      '</div>';
    }).join('');
  }catch(e){
    host.innerHTML='<div style="padding:14px;color:#92400E;font-size:12px;">Could not load requests: '+esc(e.message||'unknown')+'</div>';
  }
}
async function downloadSignedDoc(id){
  try{
    var resp=await fetch(API_BASE+'/signing/'+id+'/signed-url',{headers:apiHeaders()});
    var data=await resp.json();
    if(!resp.ok)throw new Error(data.error||'HTTP '+resp.status);
    _openPhiWindow(data.url);
  }catch(e){showAlert('Could not open signed copy: '+(e.message||e));}
}
function revokeSigningRequest(id){
  showConfirm('Revoke this signing request? The recipient\'s link will stop working immediately. They can be sent a new one with the Resend button.',async function(){
    try{
      var resp=await fetch(API_BASE+'/signing/'+id+'/revoke',{method:'POST',headers:apiHeaders()});
      if(!resp.ok)throw new Error('HTTP '+resp.status);
      showToast('Request revoked',3000);
      loadCgSigningRequests();
    }catch(e){showAlert('Failed: '+(e.message||e));}
  },{title:'Revoke',okText:'Revoke',danger:true});
}
// Shared signing-request email for the initial send and reminders. Table layout, inline styles and no
// external images, so it renders reliably and doesn't look like spam or phishing.
function buildSigningEmail(o){
  o=o||{};
  var brand='Liberty Home Care Assistance';
  var accent='#185FA5';
  var logoUrl=((typeof location!=='undefined'&&location.origin)?location.origin:'https://app.libertybellhealth.com')+'/email-logo.png';
  var docName=esc((o.docName||'').trim()||'your document');
  var name=esc((o.name||'').trim()||'there');
  var url=o.signUrl||'#';
  var urlEsc=esc(url);
  var expiry='';
  try{ if(o.expiresAt) expiry=new Date(o.expiresAt).toLocaleDateString(undefined,{month:'long',day:'numeric',year:'numeric'}); }catch(e){}
  var subject=o.isReminder ? ('Reminder — please sign '+docName) : ('Signature requested: '+docName);
  var lead=o.isReminder
    ? ('This is a friendly reminder that '+brand+' still needs your signature on <strong>'+docName+'</strong>. Your previous link has expired, so here is a fresh one.')
    : (brand+' has a document ready for your signature: <strong>'+docName+'</strong>. It only takes a minute to review and sign online — no account or app needed.');
  var html=''
    +'<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="background:#f4f6f8;padding:24px 0;margin:0;font-family:-apple-system,BlinkMacSystemFont,\'Segoe UI\',Roboto,Helvetica,Arial,sans-serif;">'
    +'<tr><td align="center">'
    +'<table role="presentation" width="600" cellpadding="0" cellspacing="0" style="max-width:600px;width:100%;background:#ffffff;border-radius:10px;overflow:hidden;border:1px solid #e6eaee;">'
    +'<tr><td align="center" style="background:#000000;padding:22px 32px;">'
    +'<img src="'+esc(logoUrl)+'" width="280" alt="'+brand+'" style="display:block;margin:0 auto;border:0;outline:none;text-decoration:none;width:280px;max-width:72%;height:auto;color:#d4af6a;font-size:20px;font-weight:700;">'
    +'</td></tr>'
    +'<tr><td style="padding:32px 32px 28px;color:#243b53;font-size:15px;line-height:1.6;">'
    +'<p style="margin:0 0 16px;">Hi '+name+',</p>'
    +'<p style="margin:0 0 26px;">'+lead+'</p>'
    +'<table role="presentation" cellpadding="0" cellspacing="0" style="margin:0 auto 26px;"><tr><td style="border-radius:6px;background:'+accent+';">'
    +'<a href="'+urlEsc+'" style="display:inline-block;padding:14px 32px;color:#ffffff;font-size:15px;font-weight:600;text-decoration:none;border-radius:6px;">Review &amp; sign your document</a>'
    +'</td></tr></table>'
    +'<p style="margin:0 0 20px;font-size:13px;color:#486581;background:#eef3f8;border-radius:6px;padding:12px 14px;">🔒 For your protection, you\'ll be asked to confirm your date of birth before the document opens — so your information stays private even if this email is forwarded.</p>'
    +(expiry?'<p style="margin:0 0 4px;font-size:13px;color:#627d98;">This secure link expires on <strong>'+esc(expiry)+'</strong> and can only be used once.</p>':'')
    +'<p style="margin:18px 0 0;font-size:12px;color:#9fb3c8;">If the button doesn\'t work, copy and paste this link into your browser:<br><a href="'+urlEsc+'" style="color:'+accent+';word-break:break-all;">'+urlEsc+'</a></p>'
    +'</td></tr>'
    +'<tr><td style="padding:18px 32px;background:#f7f9fb;border-top:1px solid #e6eaee;color:#829ab1;font-size:12px;line-height:1.5;">'
    +'<p style="margin:0 0 6px;color:#486581;font-weight:600;">'+brand+'</p>'
    +'<p style="margin:0 0 6px;">Need help or have a question? Just reply to this email, or call us at <a href="tel:+12482914106" style="color:#486581;font-weight:600;text-decoration:none;">(248) 291-4106</a>.</p>'
    +'<p style="margin:0;color:#9fb3c8;">You received this email because '+brand+' requested your signature on a document.</p>'
    +'</td></tr>'
    +'</table>'
    +'</td></tr></table>';
  return {subject:subject, html:html};
}
// One resend per request at a time: a double-click would email two links, the first already dead.
var _resendInFlight=Object.create(null);
async function resendSigningRequest(id){
  if(!spToken){showAlert('Sign in with Microsoft first to send the email.');return;}
  if(_resendInFlight[id])return;
  _resendInFlight[id]=true;
  try{
    var cg=getCaregivers()[activeCgId]||{};
    var resp=await fetch(API_BASE+'/signing/'+id+'/resend',{method:'POST',headers:apiHeaders()});
    var data=await resp.json();
    if(resp.status===409&&data&&data.alreadySigned){showAlert(data.error);loadCgSigningRequests();return;}
    if(!resp.ok)throw new Error(data.error||'HTTP '+resp.status);
    var _mail=buildSigningEmail({name:data.recipientName||cg.name,docName:data.templateName||data.documentName||'',signUrl:data.signUrl,expiresAt:data.expiresAt,isReminder:true});
    var subject=_mail.subject;
    var body=_mail.html;
    // The server made this link for the caregiver on file and says who that is; this page may be older.
    var emailResp=await sendMailWithPDF(data.recipientEmail,subject,body,[]);
    if(!emailResp.ok){showAlert('Created the new link but email send failed: '+(emailResp.err||emailResp.status||'unknown')+'\n\nManual link:\n'+data.signUrl);loadCgSigningRequests();return;}
    showToast('✓ New link emailed',4000);
    logActivity('signing','Resent signing request to '+data.recipientName);
    loadCgSigningRequests();
  }catch(e){showAlert('Resend failed: '+(e.message||e));}
  finally{delete _resendInFlight[id];}
}
async function viewSigningAudit(id){
  try{
    var resp=await fetch(API_BASE+'/signing/'+id+'/audit',{headers:apiHeaders()});
    if(!resp.ok)throw new Error('HTTP '+resp.status);
    var arr=await resp.json();
    var rows=arr.map(function(e){
      var when=new Date(e.logged_at).toLocaleString();
      return when+'  ·  '+e.event_type+(e.ip?'  ·  '+e.ip:'')+(e.detail_json?'\n   '+e.detail_json:'');
    }).join('\n\n');
    showAlert(rows||'No audit events yet.',{title:'Audit Trail — Request #'+id});
  }catch(e){showAlert('Could not load audit log: '+(e.message||e));}
}

// ── SEND FOR SIGNATURE ──────────────────────────────────────────
// Pick a template, create a SigningRequest server-side, then email the secure link via Graph.
async function openSendForSignatureModal(){
  if(!activeCgId){showAlert('Open a caregiver first.');return;}
  // Capture the caregiver AND their id together, before the templates fetch: the body is built from `cg`,
  // and an id re-read afterwards could name whoever was clicked during the fetch.
  var sigCgIdAtOpen=activeCgId;
  var cg=getCaregivers()[sigCgIdAtOpen];if(!cg){showAlert('Caregiver not found.');return;}
  if(!cg.email){showAlert('This caregiver has no email on file. Add one in their Profile tab first.',{title:'Email Required'});return;}

  var templates=[];
  try{
    var resp=await fetch(API_BASE+'/signing/templates',{headers:apiHeaders()});
    if(resp.ok)templates=await resp.json();
  }catch(e){console.error('Templates fetch failed:',e);}
  templates=templates.filter(function(t){return t.is_active!==false;});

  var existing=document.getElementById('sendSigModal');if(existing)existing.remove();
  var ov=document.createElement('div');
  ov.id='sendSigModal';ov.className='modal-overlay open';
  // The modal is the captured context (it names the caregiver and their email): stamp the id so Send acts
  // on who the modal says.
  ov.dataset.cgId=sigCgIdAtOpen;
  var tplOptions=templates.length
    ? templates.map(function(t){return '<option value="'+esc(t.id)+'">'+esc(t.name)+(t.version?' ('+esc(t.version)+')':'')+'</option>';}).join('')
    : '<option value="">No templates yet — use Settings → Signing Templates to upload one</option>';
  // Pre-fill DOB if we have it on the caregiver record (multiple possible field names)
  var prefillDob=(cg.dob||cg.dateOfBirth||cg.birthDate||'').trim();
  ov.innerHTML='<div class="modal-box" style="max-width:540px;">'+
    '<h3>📝 Send for Signature</h3>'+
    '<div style="font-size:13px;color:#5B5B5B;margin:8px 0 14px;">Sends <b>'+esc(cg.name||'')+'</b> a secure link to '+esc(cg.email)+'. They verify their DOB, then sign — no CRM login needed.</div>'+
    '<label style="display:block;font-size:11px;color:#5B5B5B;font-weight:600;text-transform:uppercase;letter-spacing:.4px;margin-bottom:4px;" for="sendSigTemplate">Document</label>'+
    '<select id="sendSigTemplate" style="width:100%;padding:8px 10px;border:1px solid #C8C8C8;border-radius:5px;font-size:13px;outline:none;background:#fff;margin-bottom:12px;">'+tplOptions+'</select>'+
    '<label style="display:block;font-size:11px;color:#5B5B5B;font-weight:600;text-transform:uppercase;letter-spacing:.4px;margin-bottom:4px;" for="sendSigDob">Recipient Date of Birth <span style="font-weight:400;text-transform:none;letter-spacing:0;color:#92400E;">(used to verify identity at signing — 3 wrong attempts locks the link)</span></label>'+
    '<input id="sendSigDob" type="date" value="'+esc(prefillDob)+'" style="width:200px;padding:8px 10px;border:1px solid #C8C8C8;border-radius:5px;font-size:13px;outline:none;margin-bottom:14px;">'+
    '<div style="font-size:11px;color:#5B5B5B;margin-bottom:14px;">Link expires in 14 days. A copy of every signed document is auto-CC\'d to <b>tommy@mybellcare.com</b>.</div>'+
    '<div id="sendSigError" style="display:none;background:#fdeaea;border:1px solid #e7a8a8;border-radius:5px;padding:10px;font-size:12px;color:#7a1f1f;margin-bottom:12px;"></div>'+
    '<div class="modal-row" style="display:flex;gap:8px;justify-content:flex-end;margin-top:8px;">'+
      '<button class="btn btn-secondary" onclick="closeSendSigModal()">Cancel</button>'+
      '<button id="sendSigBtn" class="btn btn-primary"'+(templates.length?'':' disabled')+' onclick="doSendForSignature()">Send Link</button>'+
    '</div>'+
  '</div>';
  document.body.appendChild(ov);
}
function closeSendSigModal(){var m=document.getElementById('sendSigModal');if(m)m.remove();}

async function doSendForSignature(){
  var btn=document.getElementById('sendSigBtn');var errEl=document.getElementById('sendSigError');
  errEl.style.display='none';
  // Read the caregiver from the modal, not the global: activeCgId can change between opening the dialog
  // and clicking Send, including via Back/Forward with no click on the page.
  var mdl=document.getElementById('sendSigModal');
  var sigCgId=(mdl&&mdl.dataset&&mdl.dataset.cgId)||'';
  // Refuse rather than silently correcting: this emails a DOB-gated link to a real person, so a drifted
  // recipient must be pointed out.
  if(!sigCgId||!stillOn('caregiver',sigCgId)){
    var whoFor=(getCaregivers()[sigCgId]||{}).name||'that caregiver';
    errEl.textContent='This link is for '+whoFor+', but a different caregiver is open now. Nothing has been sent — close this and reopen Send for Signature from their profile.';
    errEl.style.display='block';return;
  }
  var cg=getCaregivers()[sigCgId];
  var tplId=parseInt(document.getElementById('sendSigTemplate').value,10);
  var dob=(document.getElementById('sendSigDob').value||'').trim();
  if(!tplId){errEl.textContent='Pick a document template.';errEl.style.display='block';return;}
  if(!/^\d{4}-\d{2}-\d{2}$/.test(dob)){errEl.textContent='Enter the recipient\'s date of birth (used for identity verification).';errEl.style.display='block';return;}
  // Refuse before creating anything: the backend creates the request (token, expiry, audit row) before
  // emailing, so a missing address would leave a dangling request.
  if(!cg||!(cg.email||'').trim()){
    errEl.textContent='No email address on file for '+((cg&&cg.name)||'this caregiver')+'. Add one on their profile, then send the link.';
    errEl.style.display='block';return;
  }
  btn.disabled=true;btn.textContent='Creating link…';
  try{
    // 1. Backend creates the request and returns the sign URL
    var resp=await fetch(API_BASE+'/signing/send',{
      method:'POST',
      headers:apiHeaders(),
      body:JSON.stringify({
        templateId:tplId,
        caregiverId:sigCgId,
        recipientName:cg.name||'',
        recipientEmail:cg.email,
        recipientDob:dob,
        ccEmails:'tommy@mybellcare.com'
      })
    });
    var data=await resp.json();
    if(!resp.ok){throw new Error(data.error||'HTTP '+resp.status);}
    // 2. Frontend uses existing Graph email infra to deliver it
    btn.textContent='Sending email…';
    var _to=data.recipientEmail||cg.email;   // the address the server made the link for
    var _mail=buildSigningEmail({name:data.recipientName||cg.name,docName:(document.getElementById('sendSigTemplate').selectedOptions[0].textContent||'').trim(),signUrl:data.signUrl,expiresAt:data.expiresAt,isReminder:false});
    var subject=_mail.subject;
    var body=_mail.html;
    if(spToken){
      var emailResp=await sendMailWithPDF(_to,subject,body,[]);
      if(!emailResp.ok){
        // Backend already created the request — show the URL so admin can copy/paste
        errEl.innerHTML='Created the request, but email failed to send: '+esc(emailResp.err||emailResp.status||'unknown')+'<br><br>You can manually share this link:<br><a href="'+esc(safeUrl(data.signUrl))+'" target="_blank">'+esc(safeUrl(data.signUrl))+'</a>';
        errEl.style.display='block';
        btn.textContent='Send Link';btn.disabled=false;
        return;
      }
    } else {
      errEl.innerHTML='Sign in with Microsoft first to email the link automatically.<br><br>For now, you can manually share this link:<br><a href="'+esc(safeUrl(data.signUrl))+'" target="_blank">'+esc(safeUrl(data.signUrl))+'</a>';
      errEl.style.display='block';
      btn.textContent='Send Link';btn.disabled=false;
      return;
    }
    closeSendSigModal();
    var _expTxt=data.expiresAt?('The link expires '+new Date(data.expiresAt).toLocaleDateString()+'.'):'The link expires in 14 days.';
    showAlert('✓ Signing link emailed to '+_to+'.\n\n'+_expTxt+' You can track status from the caregiver detail page.',{title:'Sent'});
    logActivity('signing','Sent signing request to '+cg.name+' for template #'+tplId);
  } catch(e){
    errEl.textContent='Error: '+(e.message||e);
    errEl.style.display='block';
    btn.textContent='Send Link';btn.disabled=false;
  }
}
function deleteCaregiverFromDetail(){
  var cg=getCaregivers()[activeCgId];
  if(!cg)return;
  var id=activeCgId, seen=_rosterSeen('caregiver',[id]);
  showConfirm('Delete caregiver "'+cg.name+'"? This cannot be undone.',function(){_doDeleteCaregiver(id,seen);},{title:'Delete Caregiver',okText:'Delete'});
}
var cgUnsavedChanges=false;
function switchCgTab(tab){
  // Guard against losing edits when leaving the Info tab with unsaved changes
  if(cgUnsavedChanges && tab!=='info'){
    showConfirm('You have unsaved changes on the caregiver Info tab. Leave anyway?',function(){
      cgUnsavedChanges=false;
      _doSwitchCgTab(tab);
    },{title:'Unsaved Changes',okText:'Discard & Leave',danger:true});
    return;
  }
  _doSwitchCgTab(tab);
}
function _doSwitchCgTab(tab){
  ['overview','info','clients','notes','docs','audit'].forEach(function(t){
    var tb=document.getElementById('cgtab-'+t);
    var pn=document.getElementById('cgpane-'+t);
    if(tb)tb.classList.toggle('active',t===tab);
    if(pn)pn.classList.toggle('active',t===tab);
  });
  if(tab==='overview')renderCgOverviewPane();
  if(tab==='info')renderCgInfoPane();
  if(tab==='clients')renderCgClientsPane();
  if(tab==='notes')renderCgNotesPane();
  if(tab==='docs'){
    renderCgDocsPane();
    // Signatures used to have its own tab; now they live at the bottom of Documents.
    // Kick off the fetch so the list populates when the tab opens.
    if(typeof loadCgSigningRequests==='function')loadCgSigningRequests();
  }
  if(tab==='audit')renderCgAuditPane();
}
function renderCgOverviewPane(){
  if(!activeCgId)return;
  var cg=getCaregivers()[activeCgId];
  var pane=document.getElementById('cgpane-overview');
  if(!cg||!pane)return;
  var profiles=getClients();   // every client by key: a same-name pair counts as two
  // Active assignments only — terminated clients shouldn't count toward caregiver's current workload
  var assigned=Object.keys(profiles).filter(function(k){return profiles[k].caregiverId===activeCgId && (profiles[k].clientStatus||'active')==='active';});
  var addrStr=(cg.street||cg.address||'').trim();
  pane.innerHTML='<div class="overview-grid">'+
    '<div class="ov-card"><h4>Contact Info</h4>'+
      (cg.phone?'<div class="ov-row"><span class="ov-label">Phone</span><span class="ov-value">'+esc(cg.phone)+'</span></div>':'')+
      (cg.email?'<div class="ov-row"><span class="ov-label">Email</span><span class="ov-value">'+esc(cg.email)+'</span></div>':'')+
      (addrStr?'<div class="ov-row"><span class="ov-label">Address</span><span class="ov-value">'+esc(addrStr)+'</span></div>':'')+
    '</div>'+
    '<div class="ov-card"><h4>Employment</h4>'+
      (cg.emptype?'<div class="ov-row"><span class="ov-label">Type</span><span class="ov-value">'+esc(cg.emptype)+'</span></div>':'')+
      (cg.hireDate?'<div class="ov-row"><span class="ov-label">Hire Date</span><span class="ov-value">'+esc(cg.hireDate)+'</span></div>':'')+
      (cg.payRate?'<div class="ov-row"><span class="ov-label">Pay Rate</span><span class="ov-value">$'+esc(cg.payRate)+'/hr</span></div>':'')+
    '</div>'+
    '<div class="ov-card"><h4>Assigned Clients</h4>'+
      '<div class="ov-row" style="cursor:pointer;" onclick="switchCgTab(\'clients\')">'+
        '<span class="ov-label">Clients</span>'+
        '<span class="ov-value" style="color:#55232C;font-size:18px;font-weight:700;">'+assigned.length+'</span>'+
      '</div>'+
      (assigned.length?'<div style="font-size:12px;color:#5B5B5B;margin-top:6px;">'+assigned.slice(0,3).map(function(n){return esc(n);}).join(', ')+(assigned.length>3?' + '+(assigned.length-3)+' more':'')+'</div>':'<div style="font-size:12px;color:#5B5B5B;">No clients assigned.</div>')+
    '</div>'+
  '</div>';
}
function renderCgNotesPane(){
  var cg=getCaregivers()[activeCgId];
  var c=document.getElementById('cgNotesContent');
  if(!c||!cg)return;
  c.innerHTML='<div style="margin-bottom:6px;font-size:11px;color:#5B5B5B;">Auto-saves as you type <span id="cgNotesSavedFlash" style="display:none;color:#166534;font-weight:600;">· Saved ✓</span></div>'+
    '<textarea id="cgNotesArea" style="width:100%;min-height:200px;padding:12px;border:1px solid #C8C8C8;border-radius:6px;font-size:13px;font-family:inherit;outline:none;resize:vertical;max-width:620px;">'+esc(cg.notes||'')+'</textarea>';
  var ta=document.getElementById('cgNotesArea');
  ta.addEventListener('input',function(){
    // Capture the caregiver and text now, and write LS synchronously so a tab close or switch inside the
    // 600ms debounce can't lose the note. Only the backend save is debounced. Mirrors renderNotesPane.
    var cgId=activeCgId, val=ta.value;
    var cgsNow=getCaregivers();
    // _unsaved = "local copy is newer, keep it". The reload's merge honours it; without it a roster
    // load landing inside the 600ms window put the old note back, and autosave re-sent that.
    if(cgsNow[cgId]){ cgsNow[cgId].notes=val; cgsNow[cgId]._unsaved=true; saveCaregiversLS(cgsNow); }
    // Debounce the backend save, but register it so a tab-close can flush it (F4). Keying by
    // caregiver also cancels this caregiver's own pending save across re-renders of the pane.
    _scheduleNoteSave('caregiver:'+cgId, function(){
      if(!getCaregivers()[cgId])return;
      // doSave is also the retry handler and can fire much later, so read the record and flash target per
      // attempt: otherwise stale notes overwrite newer ones, or "Saved ✓" lands under someone else.
      var doSave=function(){
        var cgsAt=getCaregivers(),rec=cgsAt[cgId];
        if(!rec)return Promise.resolve();
        var flash=stillOn('caregiver',cgId)?'cgNotesSavedFlash':null, sent=rec.notes;
        // saveCaregiverAPI clears _unsaved on success. If more was typed while it was in flight,
        // the local copy is newer again — put the flag back or the next reload reverts it.
        var pr=saveCaregiverAPI(cgId,rec,true).then(function(r){
          var now=getCaregivers()[cgId];
          if(now&&now.notes!==sent)_rosterMarkUnsaved('caregiver',cgId,true);
          return r;
        });
        return flashQuietSave(pr,flash,'Caregiver note ('+(rec.name||cgId)+')',doSave);
      };
      doSave();
    });
  });
}
function renderCgAuditPane(){
  var pane=document.getElementById('cgpane-audit');
  var cg=getCaregivers()[activeCgId];
  if(!pane||!cg)return;
  pane.innerHTML='<div style="color:#5B5B5B;font-size:13px;padding:8px 0;">Loading…</div>';
  if(spToken){
    fetch(API_BASE+'/audit/search',{method:'POST',headers:apiHeaders(),body:JSON.stringify({client:cg.name||activeCgId,limit:100})})
      .then(function(r){return r.ok?r.json():Promise.reject();})
      .then(function(rows){
        pane.innerHTML='';
        if(!rows.length){pane.innerHTML='<div style="color:#5B5B5B;font-size:13px;padding:16px 0;">No audit entries yet.</div>';return;}
        var wrap=document.createElement('div');wrap.style.cssText='max-width:600px;';
        rows.forEach(function(e){
          var row=document.createElement('div');row.className='audit-row';
          var ts=e.created_at?new Date(e.created_at).toLocaleString():e.ts||'';
          row.innerHTML='<span class="audit-icon">—</span><div><div class="audit-text">'+esc(e.action)+'</div><div class="audit-who">'+esc(e.who)+' · '+esc(ts)+'</div></div>';
          wrap.appendChild(row);
        });
        pane.appendChild(wrap);
      })
      .catch(function(){pane.innerHTML='<div style="color:#5B5B5B;font-size:13px;padding:16px 0;">No audit entries yet.</div>';});
  } else {
    pane.innerHTML='<div style="color:#5B5B5B;font-size:13px;padding:16px 0;">Sign in to view audit log.</div>';
  }
}
function renderCgInfoPane(){
  if(!activeCgId)return;
  var cg=getCaregivers()[activeCgId];
  var c=document.getElementById('cgInfoContent');c.innerHTML='';
  if(!cg)return;
  // Re-rendering the pane means the prior unsaved state is being replaced by a fresh form load
  cgUnsavedChanges=false;
  // Capture any subsequent input/change as "unsaved" — delegated listener on the pane
  c.oninput=function(){cgUnsavedChanges=true;};
  c.onchange=function(){cgUnsavedChanges=true;};

  var g=document.createElement('div');g.className='info-grid';
  c.appendChild(g);

  function mkF(id,label,val,full){
    var d=document.createElement('div');d.className='info-field'+(full?' full':'');
    d.innerHTML='<label for="'+id+'">'+label+'</label><input id="'+id+'" value="'+esc(val||'')+'">';
    g.appendChild(d);
  }
  function mkDiv(label){
    var d=document.createElement('div');d.className='form-section-divider full';d.innerHTML='<span>'+label+'</span>';g.appendChild(d);
  }
  function mkRow(children){
    var d=document.createElement('div');d.className='info-field-row full';d.innerHTML=children;g.appendChild(d);
  }

  var dName=document.createElement('div');dName.className='info-field-row full';dName.style.gridTemplateColumns='1fr 1fr 1fr';
  var storedFirst=cg.firstName||cg.first_name||(cg.name||'').split(' ')[0]||'';
  var storedLast=cg.lastName||cg.last_name||(cg.name||'').split(' ').slice(1).join(' ')||'';
  dName.innerHTML='<div class="info-field"><label for="cgi-first">First Name *</label><input id="cgi-first" value="'+esc(storedFirst)+'"></div>'+
    '<div class="info-field"><label for="cgi-middle">Middle Name</label><input id="cgi-middle" value="'+esc(cg.middleName||cg.middle_name||'')+'"></div>'+
    '<div class="info-field"><label for="cgi-last">Last Name *</label><input id="cgi-last" value="'+esc(storedLast)+'"></div>';
  g.appendChild(dName);

  // DOB + Gender row (moved up — needed for state forms / identity)
  mkRow('<div class="info-field"><label for="cgi-dob">Date of Birth <span style="font-weight:400;font-size:11px;color:#5B5B5B;">(double-click to copy)</span></label><input id="cgi-dob" type="date" value="'+esc(cg.dob||cg.dateOfBirth||'')+'" autocomplete="off" ondblclick="_copyField(this,\'mdy\')" title="Double-click to copy as MM/DD/YYYY"></div>'+
    '<div class="info-field"><label for="cgi-gender">Gender</label><select id="cgi-gender">'+_selOpts([['','—'],['Male','Male'],['Female','Female']],cg.gender)+'</select></div>');

  mkRow('<div class="info-field"><label for="cgi-nickname">Nickname</label><input id="cgi-nickname" value="'+esc(cg.nickname||'')+'"></div>'+
    '<div class="info-field"><label for="cgi-status">Status</label><select id="cgi-status"><option value="active"'+((!cg.status||cg.status==="active")?" selected":"")+'>Active</option><option value="inactive"'+(cg.status==="inactive"?" selected":"")+'>Inactive</option><option value="terminated"'+(cg.status==="terminated"?" selected":"")+'>Terminated</option></select></div>');

  mkF('cgi-phone','Phone',cg.phone,false);
  mkF('cgi-email','Email',cg.email,false);
  mkRow('<div class="info-field full"><label style="display:flex;align-items:center;gap:6px;cursor:pointer;font-weight:500;margin:0;"><input type="checkbox" id="cgi-no-bday" '+(cg.noBirthdayEmail?'checked':'')+' style="width:14px;height:14px;cursor:pointer;"> Don\'t send birthday email</label></div>');
  mkF('cgi-dl',"Driver's License #",cg.driversLicense,false);
  // SSN masked; reveals on focus, re-masks a few seconds after blur (#9). Double-click copies
  // the 9 digits with no dashes (#6).
  var cgSsnDiv=document.createElement('div');cgSsnDiv.className='info-field';
  cgSsnDiv.innerHTML='<label for="cgi-ssn">Social Security # <span style="font-weight:400;font-size:11px;color:#5B5B5B;">(double-click to copy, no dashes)</span></label>'+
    '<input id="cgi-ssn" type="password" autocomplete="off" maxlength="11" placeholder="'+(cg.ssnLast4?('•••-••-'+esc(cg.ssnLast4)+' — click to show'):'XXX-XX-XXXX')+'" value="'+esc(cg.ssn||'')+'" oninput="formatSSN(this);" onfocus="_revealCgSsnField(this,activeCgId)" onblur="_maskSecretSoon(this)" ondblclick="_copyField(this,\'digits\')" title="Click to reveal; double-click to copy without dashes">';
  g.appendChild(cgSsnDiv);
  mkF('cgi-street','Street',cg.street||cg.address,true);
  mkRow('<div class="info-field"><label for="cgi-zip">ZIP</label><input id="cgi-zip" value="'+esc(cg.zip||'')+'" oninput="lookupZip(\'cgi-zip\',\'cgi-city\',\'cgi-state\',\'cgi-county\')"></div>'+
    '<div class="info-field"><label for="cgi-city">City</label><input id="cgi-city" value="'+esc(cg.city||'')+'"></div>');
  mkRow('<div class="info-field"><label for="cgi-state">State</label><input id="cgi-state" value="'+esc(cg.state||'')+'"></div>'+
    '<div class="info-field"><label for="cgi-county">County</label><input id="cgi-county" value="'+esc(cg.county||'')+'"></div>');

  mkRow('<div class="info-field full"><label for="cgi-champs">CHAMPS Provider ID <span style="font-weight:400;color:#5B5B5B;">(used on BPHASA-2421)</span></label><input id="cgi-champs" value="'+esc(cg.champsId||cg.champs_id||'')+'" placeholder="e.g. 6221933"></div>');
  mkRow(
    '<div class="info-field"><label for="cgi-milogin-user">MI Login Username <span style="font-weight:400;color:#5B5B5B;">(state portal)</span></label><input id="cgi-milogin-user" value="'+esc(cg.miloginUsername||cg.milogin_username||'')+'" placeholder="username" autocomplete="off"></div>'+
    '<div class="info-field"><label for="cgi-milogin-pass">MI Login Password <span style="font-weight:400;font-size:11px;color:#5B5B5B;">(click to reveal)</span></label>'+
      '<input id="cgi-milogin-pass" type="password" value="" placeholder="•••••• (click to reveal)" autocomplete="off" onfocus="_revealMiloginField(this,\''+escJsAttr(activeCgId)+'\')" onblur="_maskSecretSoon(this)" style="width:100%;">'+
    '</div>'
  );

  mkDiv('Employment');
  mkRow('<div class="info-field"><label for="cgi-hire">Hire Date <span style="font-weight:400;font-size:11px;color:#5B5B5B;">(double-click to copy)</span></label><input id="cgi-hire" type="date" value="'+esc(cg.hireDate||'')+'" ondblclick="_copyField(this,\'mdy\')" title="Double-click to copy as MM/DD/YYYY"></div>'+
    // No blank option meant a caregiver with no employment type set rendered as Full-Time and was
    // SAVED as Full-Time — a silent change to a plausible-looking wrong value, not an obvious blank.
    '<div class="info-field"><label for="cgi-emptype">Employment Type</label><select id="cgi-emptype">'+_selOpts([['','—'],['full-time','Full-Time'],['part-time','Part-Time'],['per-diem','Per Diem']],cg.emptype)+'</select></div>');
  mkRow('<div class="info-field"><label for="cgi-pay">Pay Rate ($/hr)</label><input id="cgi-pay" value="'+esc(cg.payRate||'')+'" inputmode="decimal" oninput="formatRate(this)"></div>');

  var actions=document.createElement('div');actions.style.cssText='margin-top:16px;display:flex;gap:8px;';
  actions.innerHTML='<button class="btn btn-primary" id="cgSaveInfoBtn" onclick="saveCgInfoPane()">Save Changes</button>'+
    '<button class="btn btn-danger btn-sm" onclick="deleteCaregiverFromDetail()" style="padding:6px 14px;">Delete Caregiver</button>';
  c.appendChild(actions);
  wireCopyableFields('cgInfoContent');
  _formOpened('caregiver',activeCgId,cg);
}
// Build <option>s that can always represent `cur`: keeps a blank selectable and carries a stored
// value the list doesn't know about, so no save can silently rewrite it. See saveCwInfoPane's Title.
function _selOpts(pairs, cur){
  var c=String(cur==null?'':cur), seen=pairs.some(function(p){return String(p[0])===c;});
  var all=seen?pairs.slice():pairs.concat([[c, c||'—']]);
  return all.map(function(p){
    return '<option value="'+esc(String(p[0]))+'"'+(String(p[0])===c?' selected':'')+'>'+esc(String(p[1]))+'</option>';
  }).join('');
}
function saveCgInfoPane(mine){
  if(!activeCgId)return;
  if(!ffCheck('cgi-'))return;
  var cgs=getCaregivers();var cg=cgs[activeCgId];if(!cg)return;
  var first=(document.getElementById('cgi-first').value||'').trim();
  var last=(document.getElementById('cgi-last').value||'').trim();
  if(!first||!last){showAlert('First and last name are required.');return;}
  var _snap=Object.assign({},cg), _id=activeCgId;
  cg.firstName=first;cg.middleName=document.getElementById('cgi-middle').value;cg.lastName=last;
  cg.name=_cgDisplayName(first,document.getElementById('cgi-middle').value,last);
  cg.nickname=document.getElementById('cgi-nickname').value;
  cg.status=document.getElementById('cgi-status').value;
  cg.phone=document.getElementById('cgi-phone').value;cg.email=document.getElementById('cgi-email').value;
  var cgiDl=document.getElementById('cgi-dl');if(cgiDl)cg.driversLicense=cgiDl.value;
  // Only take the SSN when the field holds one: the roster lacks it, so an untouched field is empty and
  // would blank the stored value. saveCaregiverAPI omits an empty ssn.
  var cgiSsn=_typedSecret(document.getElementById('cgi-ssn'));if(cgiSsn)cg.ssn=cgiSsn;
  cg.street=document.getElementById('cgi-street').value;cg.city=document.getElementById('cgi-city').value;
  cg.state=document.getElementById('cgi-state').value;cg.zip=document.getElementById('cgi-zip').value;cg.county=document.getElementById('cgi-county').value;
  var cgiDob=document.getElementById('cgi-dob');if(cgiDob)cg.dob=cgiDob.value;
  var cgiNoBday=document.getElementById('cgi-no-bday');if(cgiNoBday)cg.noBirthdayEmail=cgiNoBday.checked;
  var cgiGender=document.getElementById('cgi-gender');if(cgiGender)cg.gender=cgiGender.value;
  cg.hireDate=document.getElementById('cgi-hire').value;cg.emptype=document.getElementById('cgi-emptype').value;
  cg.payRate=document.getElementById('cgi-pay').value;
  var cgiChamps=document.getElementById('cgi-champs');if(cgiChamps)cg.champsId=cgiChamps.value;
  var cgiMiu=document.getElementById('cgi-milogin-user');if(cgiMiu)cg.miloginUsername=cgiMiu.value;
  // Empty means "not loaded", not "cleared": the field fills only on focus. Same guard as the SSN above.
  var cgiMip=_typedSecret(document.getElementById('cgi-milogin-pass'));if(cgiMip)cg.miloginPassword=cgiMip;
  var _clash=_formClash('caregiver',_id,_snap,cg,['name']);
  if(_clash.length&&mine!==true){
    var _mine=Object.assign({},cg); _putBack(cg,_snap);
    _askFormClash(_clash,_snap,_mine,function(){ if(activeCgId===_id)saveCgInfoPane(true); });
    return;
  }
  cg.name=_cgDisplayName(cg.firstName,cg.middleName,cg.lastName);
  saveCaregiversLS(cgs);var _cgSave=saveCaregiverAPI(activeCgId,cg);
  var _asSaved=Object.assign({},cg);
  Promise.resolve(_cgSave).then(function(){ if((_formOpen.caregiver||{}).key===_id)_formOpened('caregiver',_id,_asSaved); },function(){ if(activeCgId===_id)cgUnsavedChanges=true; });
  _saveFetched(document.getElementById('cgi-ssn'),cgiSsn,_cgSave);
  _saveFetched(document.getElementById('cgi-milogin-pass'),cgiMip,_cgSave);
  document.getElementById('cgDetailName').textContent=cg.name;
  var st=cg.status||'active';
  document.getElementById('cgDetailMeta').innerHTML=esc(cg.emptype||'')+(cg.payRate?' · $'+esc(cg.payRate)+'/hr':'')+' &nbsp;<span class="cs-badge cs-'+cssToken(st)+'">'+esc(st.charAt(0).toUpperCase()+st.slice(1))+'</span>';
  _savedWhenDone(document.getElementById('cgSaveInfoBtn'),_cgSave,'Save Changes');
  addAuditEntry(cg.name,'Caregiver profile updated','staff');
  cgUnsavedChanges=false;
  renderCaregiverGrid();
}
function renderCgClientsPane(){
  if(!activeCgId)return;
  var c=document.getElementById('cgClientsContent');
  var profiles=getClients();   // every client by key: a same-name pair counts as two
  // Active clients only — keeps the caregiver's current workload view clean
  var assigned=Object.keys(profiles).filter(function(k){return profiles[k].caregiverId===activeCgId && (profiles[k].clientStatus||'active')==='active';});
  if(!assigned.length){c.innerHTML='<div class="empty-state"><h3>No clients assigned</h3><p style="font-size:13px;">Assign this caregiver from the client\'s Profile tab.</p></div>';return;}
  c.innerHTML='';
  assigned.forEach(function(key){
    var prof=profiles[key], name=clientNameOf(key)||'';
    var ini=name.split(' ').map(function(w){return w[0]||'';}).slice(0,2).join('').toUpperCase();
    var row=document.createElement('div');
    row.style.cssText='display:flex;align-items:center;gap:12px;padding:11px 14px;background:#fff;border:1px solid #DDDDDD;border-radius:8px;margin-bottom:8px;cursor:pointer;transition:border-color 0.15s;max-width:500px;';
    var liveBadge=prof.liveIn?'<span style="display:inline-block;background:#FFF4DB;color:#92400E;font-size:10px;font-weight:600;padding:2px 8px;border-radius:10px;border:1px solid #ffeaa7;margin-left:6px;">LIVE-IN</span>':'';
    row.innerHTML='<div class="cc-avatar" style="width:36px;height:36px;font-size:13px;">'+ini+'</div>'+
      '<div style="flex:1;min-width:0;">'+
        '<div style="font-size:13px;font-weight:600;color:#222222;">'+esc(name)+liveBadge+'</div>'+
        '<div style="font-size:11px;color:#5B5B5B;">'+esc(prof.medicaidId||'No Medicaid ID')+(prof.phone?' · '+esc(prof.phone):'')+'</div>'+
      '</div>'+
      '<span style="font-size:11px;color:#55232C;font-weight:500;">Open →</span>';
    row.addEventListener('mouseenter',function(){this.style.borderColor='#DDDDDD';});
    row.addEventListener('mouseleave',function(){this.style.borderColor='#DDDDDD';});
    row.addEventListener('click',function(){openClient(key);});
    c.appendChild(row);
  });
}
function renderCgDocsPane(){
  if(!activeCgId)return;
  var cgName=getCaregivers()[activeCgId]?getCaregivers()[activeCgId].name:'Caregiver';
  var c=document.getElementById('cgDocsContent');
  c.innerHTML=docUploaderHtml({title:'Documents for '+esc(cgName),subtitle:"SSN card, driver's license, certifications, etc.",hasCategory:true,catId:'cgDocCategory',fileId:'cgDocFileInput2',scanId:'cgDocScanInput',scanFn:'handleCgDocScan(this)',uploadFn:'uploadCgDocAzure()',statusId:'cgDocUploadStatus',listId:'cgDocListAzure'});
  loadCgDocsAzure(activeCgId);
}
function loadCgDocsAzure(cgId){
  fetch(API_BASE+'/documents?clientType=caregiver&clientId='+cgId,{headers:apiHeaders()})
  .then(function(r){ if(!r.ok)throw new Error('HTTP '+r.status); return r.json(); })
  .then(function(docs){ if(!_docListStillCurrent('caregiver',cgId))return; renderCgDocListAzure(cgId, Array.isArray(docs)?docs:[]); })
  .catch(function(err){ if(!_docListStillCurrent('caregiver',cgId))return; _renderDocLoadError('cgDocListAzure', "loadCgDocsAzure('"+cgId+"')", err); });
}
function renderCgDocListAzure(cgId,docs){
  renderDocGrid(document.getElementById('cgDocListAzure'),docs,{clientType:'caregiver',clientId:cgId,refresh:function(){loadCgDocsAzure(cgId);}});
}
async function uploadCgDocAzure(){
  var input=document.getElementById('cgDocFileInput2');
  if(!input||!input.files||!input.files.length){showAlert('Please select a file first.');return;}
  var cat=document.getElementById('cgDocCategory').value||'Other';
  var status=document.getElementById('cgDocUploadStatus');status.textContent='Uploading...';
  var cgId=activeCgId;
  var res=await _uploadDocsOneByOne({clientType:'caregiver',clientId:cgId,category:cat}, Array.from(input.files),
    function(f){ return new File([f],cat+'__'+f.name,{type:f.type}); });
  if(res.failed.length){ status.textContent=_docUploadFailText(res); if(res.ok.length)loadCgDocsAzure(cgId); return; }
  status.textContent='';input.value='';loadCgDocsAzure(cgId);
}
function deleteCgDocAzure(cgId,encodedName){
  showConfirm('Delete this document?',function(){
    fetch(API_BASE+'/documents?clientType=caregiver&clientId='+cgId,{method:'DELETE',headers:apiHeaders(),body:JSON.stringify({name:decodeURIComponent(encodedName)})})
    .then(function(r){if(!r.ok)throw new Error('HTTP '+r.status);loadCgDocsAzure(cgId);}).catch(function(e){showAlert('Delete failed: '+e);});
  },{title:'Delete Document',okText:'Delete'});
}
function handleCgDocScan(input){
  if(!activeCgId){showAlert('Open a caregiver first.');return;}
  if(!input||!input.files||!input.files.length)return;
  var cat=(document.getElementById('cgDocCategory')&&document.getElementById('cgDocCategory').value)||'Other';
  var status=document.getElementById('cgDocUploadStatus');
  if(status)status.textContent='Uploading scanned image…';
  var fd=new FormData();fd.append('clientType','caregiver');fd.append('clientId',activeCgId);fd.append('category',cat);
  var f=input.files[0];
  var prefixedFile=new File([f],cat+'__'+f.name,{type:f.type});
  fd.append('file',prefixedFile);
  var _uk=_addUploadId(fd,'scan:'+fd.get('clientType')+':'+fd.get('clientId'),f);
  fetch(API_BASE+'/documents',{method:'POST',headers:authUploadHeaders(),body:fd})
  .then(function(r){if(!r.ok)throw new Error('Upload failed ('+r.status+')');_uploadIdDone(_uk);return r;})
  .then(function(){if(status)status.textContent='';input.value='';loadCgDocsAzure(activeCgId);})
  .catch(function(e){if(status)status.textContent='Upload failed: '+e;});
}

//  SETTINGS
// ── Signatures: DB-backed, LS used as a local display cache ──
function getSigs(){try{return JSON.parse(_store.getItem('lhca_signatures')||'[]');}catch(e){return[];}}
function saveSigsLS(arr){try{_store.setItem('lhca_signatures',JSON.stringify(arr));}catch(e){}}
function sigId(){return 'sig_'+Date.now()+'_'+Math.random().toString(36).slice(2,6);}
// Merge a loaded id-array over the local one without dropping unsynced local additions. Server wins for
// shared ids; a local-only item is kept unless it carries `syncedProp` (confirmed before, so deleted
// elsewhere). No syncedProp keeps every local-only item (signatures).
function _mergeByIdKeepUnsynced(serverArr, localArr, syncedProp){
  var have={}, idx={};
  (serverArr||[]).forEach(function(x,i){ if(x&&x.id!=null){ have[x.id]=true; idx[x.id]=i; } });
  var out=(serverArr||[]).slice();
  (localArr||[]).forEach(function(x){
    if(!x || x.id==null) return;
    // A durable failed-save marker wins in BOTH directions: a new task keeps its local id until reload, so it
    // isn't in `have` and would otherwise fall through to the syncedProp drop.
    if(!have[x.id] && x._unsaved === true){ out.push(x); return; }
    if(have[x.id]){
      // ...and over the server's older row, as _mergeRosterArr does, so a failed edit isn't reverted by the
      // next load.
      if(x._unsaved === true) out[idx[x.id]] = x;
      return;
    }
    if(syncedProp && x[syncedProp]) return;   // was synced, now absent from server → deleted elsewhere
    out.push(x);
  });
  return out;
}
function loadSignaturesAPI(){
  if(!spToken)return;
  var _t=_loadTicket();
  return fetch(API_BASE+'/signatures',{headers:apiHeaders()})
    .then(function(r){return r.ok?r.json():Promise.reject(r.status);})
    .then(function(rows){
      // rows: [{id,label,data_url,created_at}]
      var sigs=(Array.isArray(rows)?rows:[]).map(function(r){return {id:r.id,label:r.label,data:r.data_url};});
      // Merge so a signature saved on this device while the load was in flight isn't wiped.
      if(_loadStale(_t))return;
      saveSigsLS(_mergeByIdKeepUnsynced(sigs, getSigs()));
      _loadOk.signatures++;
      renderSigSettings();
    })
    .catch(function(e){console.error('Signatures load error:',e);});
}
function renderSigSettings(){
  var sigs=getSigs(),list=document.getElementById('sigStoredList');list.innerHTML='';
  if(!sigs.length){list.innerHTML='<div style="color:#5B5B5B;font-size:13px;">No signatures saved yet.</div>';return;}
  sigs.forEach(function(s,i){
    var item=document.createElement('div');item.className='sig-stored-item';
    // Build via DOM API so quoted IDs don't break the onclick attribute
    var img=document.createElement('img');img.className='sig-stored-img';img.src=s.data;img.alt='sig';
    var lbl=document.createElement('span');lbl.className='sig-stored-label';lbl.textContent=s.label||'Signature '+(i+1);
    var btn=document.createElement('button');btn.className='btn btn-danger btn-sm';btn.textContent='Remove';
    (function(target){btn.addEventListener('click',function(){deleteSig(target);});})(s.id||i);
    item.appendChild(img);item.appendChild(lbl);item.appendChild(btn);
    list.appendChild(item);
  });
}
// In-website confirm modal — replaces native browser confirm() for cleaner UX
function showConfirm(message,onConfirm,opts){
  opts=opts||{};
  var modal=document.getElementById('confirmModal');
  document.getElementById('confirmTitle').textContent=opts.title||'Confirm';
  document.getElementById('confirmMessage').textContent=message||'Are you sure?';
  var okBtn=document.getElementById('confirmOkBtn'),cancelBtn=document.getElementById('confirmCancelBtn'),extraBtn=document.getElementById('confirmExtraBtn');
  // Alert mode: hide cancel button (used by showAlert)
  cancelBtn.style.display=opts.hideCancel?'none':'';
  // If okText is explicitly empty, hide the OK button entirely (e.g., extra-only choice)
  if(opts.okText===''||opts.okText===null){
    okBtn.style.display='none';
  } else {
    okBtn.style.display='';
    okBtn.textContent=opts.okText||'Confirm';
    okBtn.className='btn '+(opts.danger!==false?'btn-danger':'btn-primary');
  }
  cancelBtn.textContent=opts.cancelText||'Cancel';
  // Optional third button (e.g., 'Send Anyway')
  if(opts.extraText){
    extraBtn.textContent=opts.extraText;
    extraBtn.style.display='';
    extraBtn.className='btn '+(opts.extraDanger?'btn-danger':'btn-secondary');
  } else {
    extraBtn.style.display='none';
  }
  // Replace handlers freshly each time
  var newOk=okBtn.cloneNode(true),newCancel=cancelBtn.cloneNode(true),newExtra=extraBtn.cloneNode(true);
  okBtn.parentNode.replaceChild(newOk,okBtn);
  cancelBtn.parentNode.replaceChild(newCancel,cancelBtn);
  extraBtn.parentNode.replaceChild(newExtra,extraBtn);
  newOk.addEventListener('click',function(){modal.classList.remove('open');if(typeof onConfirm==='function')onConfirm();});
  newCancel.addEventListener('click',function(){modal.classList.remove('open');if(typeof opts.onCancel==='function')opts.onCancel();});
  newExtra.addEventListener('click',function(){modal.classList.remove('open');if(typeof opts.onExtra==='function')opts.onExtra();});
  modal.classList.add('open');
}

// Single-button alert modal — replaces native showAlert()
function showAlert(message,opts){
  opts=opts||{};
  showConfirm(message,function(){if(typeof opts.onOK==='function')opts.onOK();},{title:opts.title||'Notice',okText:opts.okText||'OK',danger:!!opts.danger,hideCancel:true});
}

// In-website prompt modal — replaces native browser prompt() for cleaner UX
function showPrompt(message,initialValue,onSave,opts){
  opts=opts||{};
  var modal=document.getElementById('promptModal');
  document.getElementById('promptTitle').textContent=opts.title||'Enter value';
  document.getElementById('promptMessage').textContent=message||'';
  var inp=document.getElementById('promptInput');
  inp.value=initialValue||'';
  var okBtn=document.getElementById('promptOkBtn'),cancelBtn=document.getElementById('promptCancelBtn');
  okBtn.textContent=opts.okText||'Save';
  var newOk=okBtn.cloneNode(true),newCancel=cancelBtn.cloneNode(true);
  okBtn.parentNode.replaceChild(newOk,okBtn);cancelBtn.parentNode.replaceChild(newCancel,cancelBtn);
  newOk.addEventListener('click',function(){modal.classList.remove('open');if(typeof onSave==='function')onSave(inp.value);});
  newCancel.addEventListener('click',function(){modal.classList.remove('open');});
  modal.classList.add('open');
  setTimeout(function(){inp.focus();inp.select();},50);
}

// Fetch a caregiver's MI Login password on demand (never preloaded or cached), then reveal it.
// ── Secret-field reveal / copy helpers (SSN, MI Login password, dates) ──────────
// Reveal a masked field and cancel any pending auto re-mask.
function _revealSecret(inp){ if(!inp)return; if(inp._maskTimeout){clearTimeout(inp._maskTimeout);inp._maskTimeout=null;} inp.type='text'; }
// Re-mask a few seconds after blur, not instantly, so the value can be pasted into another window.
// Cancelled if the field regains focus.
function _maskSecretSoon(inp,ms){ if(!inp)return; if(inp._maskTimeout)clearTimeout(inp._maskTimeout); inp._maskTimeout=setTimeout(function(){ inp._maskTimeout=null; if(inp.type==='text')inp.type='password'; _dropFetched(inp); },ms||4000); }
// MI Login password and SSN: fetched on focus (never preloaded; audited server-side), then revealed.
// Only a value the user typed is saved, so opening a record and saving never re-sends either secret;
// empty on save keeps the stored value.
function _typedSecret(el){
  if(!el)return '';
  var v=String(el.value||'').trim(), f=String((el.dataset&&el.dataset.fetched)||'').trim();
  return v&&v!==f?v:'';
}
// Once masked, a value that was only looked at leaves the page too; it is fetched again when needed.
function _dropFetched(inp){ if(inp.dataset.fetched&&inp.value===inp.dataset.fetched){ inp.value=''; inp.dataset.fetched=''; } }
function _showFetched(inp,v){ inp.value=v; inp.dataset.fetched=v; }
function _revealCgSsnField(inp,id){
  if(!inp)return;
  _revealSecret(inp);
  if(inp.value||!id)return;                 // already fetched, or the user is typing a new one
  if(inp.dataset.fetching==='1')return;
  inp.dataset.fetching='1';
  var gen=_authGen;
  fetch(API_BASE+'/caregivers/'+encodeURIComponent(id)+'/ssn',{headers:apiHeaders()})
    .then(function(r){return r.ok?r.json():null;})
    .then(function(d){
      if(gen!==_authGen)return;   // answered after sign-out
      if(d&&typeof d.ssn==='string'&&!inp.value) _showFetched(inp,d.ssn);
    })
    .catch(function(){})
    .then(function(){ inp.dataset.fetching=''; });
}
// Client SSN: same as the caregiver one. Fetched on focus, shown in the field only; not written to the
// profile, so opening it never counts as an edit.
// ref: the client's key, so the SSN fetched is this person's and never a namesake's.
function _revealClientSsnField(inp,name){
  if(!inp)return;
  _revealSecret(inp);
  if(inp.value||!name)return;
  var prof=_recOf(name)||{}, id=_clientIdFor(name);
  if(!id||!prof.ssnLast4||inp.dataset.fetching==='1')return;
  inp.dataset.fetching='1';
  var gen=_authGen;
  fetch(API_BASE+'/homecare-clients/'+encodeURIComponent(id)+'/ssn',{headers:apiHeaders()})
    .then(function(r){return r.ok?r.json():null;})
    // Only into the same field, still on the page, and still signed in.
    .then(function(d){ if(gen===_authGen&&d&&typeof d.ssn==='string'&&!inp.value&&inp.isConnected) _showFetched(inp,d.ssn); })
    .catch(function(){})
    .then(function(){ inp.dataset.fetching=''; });
}
// Every client's full SSN, for a FULL backup or export only. An SSN edited this session wins.
// Everything secret a full backup holds, and a line for each kind that could not all be read.
async function _backupSecrets(){
  var mi=await _fetchMiloginForBackup(), ss=await _fetchSsnForBackup(), cs=await _fetchClientSsnsForBackup(), missing=[];
  var note=function(x,what){ if(x.failed.length)missing.push(x.failed.length+' '+what+(x.failed.length===1?'':'s')); };
  note(mi,'MI Login password'); note(ss,'caregiver SSN'); note(cs,'client SSN');
  var n=function(x,m){ return {expected:x.expected||0,included:Object.keys(m).length}; };
  return {creds:mi.creds,ssns:ss.ssns,clientSsns:cs.ssns,missing:missing,
    manifest:{miloginPasswords:n(mi,mi.creds),caregiverSsns:n(ss,ss.ssns),clientSsns:n(cs,cs.ssns)}};
}
function _askStaleBackup(stale){
  return new Promise(function(res){
    showConfirm('Couldn\u2019t load the latest '+stale.join(', ')+' from the database.\n\n'+
      'You can still back up the copy on this computer, but it may be out of date. The file will be marked as possibly out of date.',
      function(){res(true);},{title:'Backup may be out of date',okText:'Back up anyway',onCancel:function(){res(false);}});
  });
}
async function _fetchClientSsnsForBackup(){
  // By store key, like the backup's clients; failures are listed by name.
  var out={}, failed=[], expected=0, p=getClients();
  var keys=Object.keys(p);
  for(var i=0;i<keys.length;i++){
    var k=keys[i], c=p[k], nm=clientNameOf(k)||k; if(!c)continue;
    if(c.ssn){ expected++; out[k]=c.ssn; continue; }
    if(!c.ssnLast4&&!c.ssnOnFile)continue;         // none stored
    expected++;
    var id=c._dbId||_clientIdFor(k); if(!id){ failed.push(nm); continue; }
    try{
      var r=await fetch(API_BASE+'/homecare-clients/'+encodeURIComponent(id)+'/ssn',{headers:apiHeaders()});
      var d=r.ok?await r.json():null;
      if(d&&typeof d.ssn==='string'&&d.ssn) out[k]=d.ssn; else failed.push(nm);
    }catch(e){ failed.push(nm); }
  }
  return { ssns:out, failed:failed, expected:expected };
}
function _maskClientSsn(prof){
  if(!prof)return;
  if(prof.ssn) prof.ssn=_maskSsnValue(prof.ssn);
  else if(prof.ssnLast4) prof.ssn='***-**-'+prof.ssnLast4;
}
// ── "Is this still the record on screen?" ── capture the id before any async gap, then write through
// whenStillOn('caregiver', id, fn). see DECISIONS.md#current-record-across-async
function stillOn(kind, id){
  try{
    var current='';
    if(kind==='client'){         _syncActiveKey(); if(_activeKey&&String(id)===_activeKey)return true;
                                 current=activeProfileName||''; }
    else if(kind==='caregiver'){ var el=document.getElementById('cg-editing-id');
                                 current=(el&&el.value)||activeCgId||''; }
    else if(kind==='caseworker') current=activeCwId||'';
    else if(kind==='supervisor') current=activeSupId||'';
    else return false;
    return String(current)===String(id);
  }catch(e){ return false; }
}
// Runs fn only if `id` is still the record on screen. Returns whether it ran, so a caller can
// report a skip rather than assume success.
function whenStillOn(kind, id, fn){
  if(!stillOn(kind, id))return false;
  fn();
  return true;
}
// True when `id` is still the caregiver on screen. The MI Login password field is a STATIC element reused
// for every caregiver and saveCaregiver reads it, so a late fetch would copy one person's credential onto
// another's record.
function _miloginStillCurrent(id){ return stillOn('caregiver', id); }
function _revealMiloginField(inp,id){
  if(!inp)return;
  _revealSecret(inp);
  if(inp.value||!id)return;                 // already fetched / user typed one / new caregiver
  var gen=_authGen;
  fetch(API_BASE+'/caregivers/'+encodeURIComponent(id)+'/milogin',{headers:apiHeaders()})
    .then(function(r){return r.ok?r.json():null;})
    .then(function(d){
      if(gen!==_authGen||!_miloginStillCurrent(id))return;   // signed out, or moved to another caregiver
      if(d&&typeof d.milogin_password==='string'&&!inp.value)_showFetched(inp,d.milogin_password);
    })
    .catch(function(){});
}
// Copy a field to the clipboard with a "Copied ✓" flash. transform 'digits' strips non-digits (SSN
// without dashes); 'mdy' turns YYYY-MM-DD into MM/DD/YYYY. Wired to ondblclick.
function _copyField(el,transform){
  if(!el)return;
  var v=(el.value!=null&&el.value!=='')?el.value:(el.textContent||'');
  if(transform==='digits') v=String(v).replace(/\D/g,'');
  else if(transform==='mdy'){ var m=String(v).match(/^(\d{4})-(\d{2})-(\d{2})$/); if(m)v=m[2]+'/'+m[3]+'/'+m[1]; }
  v=String(v).trim(); if(!v)return;
  try{ if(navigator.clipboard&&navigator.clipboard.writeText)navigator.clipboard.writeText(v); }catch(e){}
  _flashCopied(el);
}
function _flashCopied(el){
  try{
    var tip=document.createElement('span'); tip.textContent='Copied ✓';
    tip.style.cssText='position:absolute;background:#166534;color:#fff;font-size:11px;font-weight:600;padding:2px 7px;border-radius:4px;z-index:99999;pointer-events:none;box-shadow:0 1px 4px rgba(0,0,0,.2);';
    var r=el.getBoundingClientRect();
    tip.style.left=(r.left+window.scrollX)+'px'; tip.style.top=(r.top+window.scrollY-24)+'px';
    document.body.appendChild(tip); setTimeout(function(){if(tip&&tip.parentNode)tip.parentNode.removeChild(tip);},1000);
  }catch(e){}
}
function revealMilogin(inputId,btn,cgIdArg){
  var inp=document.getElementById(inputId);if(!inp)return;
  // Already revealed, or the user has typed a value — just toggle visibility.
  if(inp.type==='text'||inp.value){toggleMask(inputId,btn);return;}
  var idEl=document.getElementById('cg-editing-id');
  var id=cgIdArg||(idEl&&idEl.value)||activeCgId||'';
  if(!id){toggleMask(inputId,btn);return;} // new caregiver — nothing stored yet
  var orig=btn?btn.textContent:'';if(btn)btn.textContent='…';
  var gen=_authGen;
  fetch(API_BASE+'/caregivers/'+encodeURIComponent(id)+'/milogin',{headers:apiHeaders()})
    .then(function(r){return r.ok?r.json():null;})
    .then(function(d){
      if(btn)btn.textContent=orig||'Show';
      if(gen!==_authGen||!_miloginStillCurrent(id))return;   // signed out, or A's password into B's form
      if(d&&typeof d.milogin_password==='string')_showFetched(inp,d.milogin_password);
      toggleMask(inputId,btn);
    })
    .catch(function(){if(btn)btn.textContent=orig||'Show';});
}
function toggleMask(inputId,btn){
  var inp=document.getElementById(inputId);if(!inp)return;
  if(inp.type==='password'){
    inp.type='text';
    if(btn){btn.textContent='Hide';btn.classList.remove('btn-secondary');btn.classList.add('btn-danger');}
    // Auto re-mask after 8 seconds for safety
    if(inp._maskTimeout)clearTimeout(inp._maskTimeout);
    inp._maskTimeout=setTimeout(function(){
      if(inp.type==='text'){
        inp.type='password'; _dropFetched(inp);
        if(btn){btn.textContent='Show';btn.classList.remove('btn-danger');btn.classList.add('btn-secondary');}
      }
    },8000);
  } else {
    inp.type='password'; _dropFetched(inp);
    if(btn){btn.textContent='Show';btn.classList.remove('btn-danger');btn.classList.add('btn-secondary');}
    if(inp._maskTimeout){clearTimeout(inp._maskTimeout);inp._maskTimeout=null;}
  }
}

function deleteSig(idOrIdx){
  showConfirm('Remove this signature? This cannot be undone.',function(){doDeleteSig(idOrIdx);},{title:'Remove Signature',okText:'Remove'});
}
function doDeleteSig(idOrIdx){
  var sigs=getSigs();
  // idOrIdx may be a string ID or a legacy numeric index
  var sigId_=typeof idOrIdx==='number'?null:(idOrIdx||null);
  if(sigId_){
    // D10: a delete the server refused must be visible, with a retry, or the next sync silently brings the
    // signature back. A signature certifies an invoice.
    var doDel=function(){return surfaceSaveFailure(
      fetch(API_BASE+'/signatures/'+encodeURIComponent(sigId_),{method:'DELETE',headers:apiHeaders()})
        .then(function(r){if(!r.ok && r.status!==404)throw new Error('HTTP '+r.status);return r;}),
      'Delete signature',doDel);};
    doDel();
    saveSigsLS(sigs.filter(function(s){return s.id!==sigId_;}));
  } else {
    sigs.splice(idOrIdx,1);saveSigsLS(sigs);
  }
  renderSigSettings();
}
function openAddSigModal(){
  document.getElementById('sigLabel').value='';
  var tn=document.getElementById('sigTypeName');if(tn)tn.value='';
  window._sigUploadOriginal=null;window._sigUploadProcessed=null;
  var uf=document.getElementById('sigUploadFile');if(uf)uf.value='';
  var uh=document.getElementById('sigUploadHint');if(uh)uh.textContent='Click to choose file or drag & drop';
  var uc=document.getElementById('sigUploadCanvas');if(uc){var uctx=uc.getContext('2d');uctx.clearRect(0,0,uc.width,uc.height);uctx.fillStyle='#fff';uctx.fillRect(0,0,uc.width,uc.height);}
  document.getElementById('sigModal').classList.add('open');
  if(!sigCanvas)initSigCanvas();
  clearSigPad();
  switchSigTab('draw');
}
function updateSettingsAuth(){
  var s=document.getElementById('settingsAuthStatus'),b=document.getElementById('settingsAuthBtn');
  if(spToken){if(s){s.textContent='✓ Signed in — Azure SQL sync & email active';s.style.color='#166534';}if(b){b.textContent='Sign Out';b.onclick=signOut;}}
  else{if(s){s.textContent='Authentication required';s.style.color='#B91C1C';}if(b){b.textContent='Sign In';b.onclick=signIn;}}
}
function clearAllDrafts(){
  showConfirm('Clear all draft invoices? Saved invoices are not affected.',function(){
    _store.keys().filter(function(k){return k.startsWith('lhca_draft_');}).forEach(function(k){_store.removeItem(k);});
    showConfirm('All drafts cleared.',function(){},{title:'Done',okText:'OK',danger:false});
  },{title:'Clear Drafts',okText:'Clear All Drafts'});
}
function clearAllData(){
  showConfirm(
    'This clears the LOCAL browser cache (clients, caregivers, caseworkers, drafts, signatures, tasks, audit log).\n\n'+
    'IMPORTANT: This does NOT delete data from the Azure SQL database. After you reload, the app will re-download everything from the cloud.\n\n'+
    'Use this only when you want to force a fresh sync — for example, if local data looks out-of-date or corrupted.',
    function(){
      showConfirm('Last chance — clear local cache now?\n\n(Server data is safe; it will re-download on next reload.)',function(){
        _store.clear(); _clientCacheOk=null;
        try{localStorage.removeItem('lhca_last_synced');}catch(e){}
        showConfirm('Local cache cleared. Reload the page now to re-sync from the cloud.',function(){location.reload();},{title:'Cache Cleared',okText:'Reload Now',danger:false});
      },{title:'Confirm Clear',okText:'Clear Local Cache'});
    },
    {title:'Clear Local Cache',okText:'Continue',danger:false}
  );
}

//  EMAIL AUTOCOMPLETE

//  ZIP LOOKUP — first five digits → city/state/county. Fills only empty fields or ones still holding
// the previous lookup; typed values are offered, not replaced. Latest request wins; cached in memory.
var _zipCache={}, _zipSeq={};
function _zipFill(el,val){
  if(!el||!val)return;
  var cur=(el.value||'').trim(), auto=el.getAttribute('data-zip-auto');
  if(!cur||cur===auto||cur.toLowerCase()===val.toLowerCase()){
    el.value=val;el.setAttribute('data-zip-auto',val);
    try{el.dispatchEvent(new Event('input',{bubbles:true}));}catch(e){}
    return;
  }
  ffMsg(el,'hint','ZIP lookup says '+val+'.',{label:'Use it',run:function(){el.value=val;el.setAttribute('data-zip-auto',val);try{el.dispatchEvent(new Event('input',{bubbles:true}));}catch(e){}}});
}
function _zipFetch(zip5){
  if(_zipCache[zip5])return Promise.resolve(_zipCache[zip5]);
  return fetch('https://api.zippopotam.us/us/'+zip5)
    .then(function(r){if(r.status===404)return {places:[]};return r.ok?r.json():Promise.reject(new Error('HTTP '+r.status));})
    .then(function(data){
      var places=(data&&data.places)||[], out={places:places.map(function(p){return {city:p['place name']||'',state:p['state abbreviation']||'',lat:p.latitude,lon:p.longitude};})};
      var p0=out.places[0];
      // FCC block/find needs latitude+longitude; Zippopotam supplies them.
      if(!p0||!p0.lat||!p0.lon){_zipCache[zip5]=out;return out;}
      return fetch('https://geo.fcc.gov/api/census/block/find?format=json&latitude='+p0.lat+'&longitude='+p0.lon+'&showall=true')
        .then(function(r2){return r2.ok?r2.json():null;})
        .then(function(d2){var c=d2&&d2.County&&d2.County.name;out.county=c?c.replace(/ County$/i,'').trim():'';_zipCache[zip5]=out;return out;})
        .catch(function(){out.county='';return out;});
    });
}
function lookupZip(zipId, cityId, stateId, countyId) {
  var zEl=document.getElementById(zipId); if(!zEl)return;
  var d=(zEl.value||'').replace(/\D/g,'');
  if(d.length!==5&&d.length!==9)return;
  var zip5=d.slice(0,5);
  if(zEl.getAttribute('data-zip-last')===zip5)return;
  zEl.setAttribute('data-zip-last',zip5);
  var seq=_zipSeq[zipId]=(_zipSeq[zipId]||0)+1;
  ffMsg(zEl,'hint','Looking up ZIP…');
  _zipFetch(zip5).then(function(r){
    if(_zipSeq[zipId]!==seq)return;
    if(!r.places.length){ffMsg(zEl,'hint','No match for ZIP '+zip5+' — enter the city, state and county yourself.');return;}
    ffMsg(zEl,'hint','');
    var p=r.places[0];
    _zipFill(document.getElementById(cityId),p.city);
    _zipFill(document.getElementById(stateId),p.state);
    _zipFill(document.getElementById(countyId),r.county||'');
    // Some ZIPs cover several towns: offer the others.
    var others=r.places.slice(1).map(function(x){return x.city;}).filter(function(c,i,a){return c&&c!==p.city&&a.indexOf(c)===i;});
    if(others.length){
      var cEl=document.getElementById(cityId);
      if(cEl)ffMsg(cEl,'hint','This ZIP also covers '+others.slice(0,4).join(', ')+'. Edit the city if needed.');
    }
  }).catch(function(e){
    if(_zipSeq[zipId]!==seq)return;
    zEl.removeAttribute('data-zip-last');
    ffMsg(zEl,'hint','Couldn’t look up the ZIP right now — enter the city, state and county yourself.');
    console.warn('ZIP lookup failed:',e);
  });
}

//  CASEWORKER SEARCH AUTOCOMPLETE
function cwSearch(input, hiddenId, dropId) {
  var val = input.value.trim().toLowerCase();
  var drop = document.getElementById(dropId);
  var hidden = document.getElementById(hiddenId);
  var cws = getCaseworkers().slice().sort(function(a,b){return (a.name||'').localeCompare(b.name||'');});
  // When empty: show ALL caseworkers (scrollable). When typing: filter.
  var matches = val ? cws.filter(function(c){ return (c.name||'').toLowerCase().includes(val); }) : cws.slice();
  drop.innerHTML = '';
  matches.slice(0, 50).forEach(function(c) {
    var item = document.createElement('div');
    item.style.cssText = 'padding:8px 12px;cursor:pointer;font-size:13px;border-bottom:1px solid #F3F3F3;';
    item.textContent = c.name + (c.agency ? ' — ' + c.agency : '');
    item.addEventListener('mousedown', function(e){ e.preventDefault(); input.value = c.name; if(hidden)hidden.value = c.id; drop.style.display = 'none'; });
    item.addEventListener('mouseover', function(){ this.style.background='#FDFDEF'; });
    item.addEventListener('mouseout', function(){ this.style.background=''; });
    drop.appendChild(item);
  });
  // "Add new" option only when typing AND no exact match exists
  if (val && !matches.some(function(c){ return (c.name||'').toLowerCase() === val; })) {
    var addItem = document.createElement('div');
    addItem.style.cssText = 'padding:8px 12px;cursor:pointer;font-size:13px;color:#55232C;font-weight:600;';
    addItem.textContent = '+ Add "' + input.value.trim() + '" as new caseworker';
    addItem.addEventListener('mousedown', function(e){
      e.preventDefault();
      drop.style.display = 'none';
      openQuickCreate('caseworker', input.value.trim(), function(id, name){
        input.value = name; if(hidden) hidden.value = id;
      });
    });
    drop.appendChild(addItem);
  }
  if(!matches.length && !val){
    var noItem=document.createElement('div');noItem.style.cssText='padding:8px 12px;font-size:13px;color:#5B5B5B;';noItem.textContent='No caseworkers yet';drop.appendChild(noItem);
  }
  drop.style.display = 'block';
}

//  CAREGIVER SEARCH AUTOCOMPLETE
function cgSearch(input, hiddenId, dropId) {
  var val = input.value.trim().toLowerCase();
  var drop = document.getElementById(dropId);
  var hidden = document.getElementById(hiddenId);
  var cgs = getCaregivers();
  // When empty: show ALL caregivers (scrollable). When typing: filter.
  var ids = Object.keys(cgs).sort(function(a,b){return (cgs[a].name||'').localeCompare(cgs[b].name||'');});
  if (val) ids = ids.filter(function(id){ return (cgs[id].name||'').toLowerCase().includes(val); });
  drop.innerHTML = '';
  // Show up to 50 (dropdown is scrollable beyond initial 180px)
  ids.slice(0, 50).forEach(function(id) {
    var cg = cgs[id];
    var item = document.createElement('div');
    item.style.cssText = 'padding:8px 12px;cursor:pointer;font-size:13px;border-bottom:1px solid #F3F3F3;';
    item.textContent = cg.name + (cg.status !== 'active' ? ' (' + cg.status + ')' : '');
    item.addEventListener('mousedown', function(e){ e.preventDefault(); input.value = cg.name; if(hidden)hidden.value = id; drop.style.display = 'none'; });
    item.addEventListener('mouseover', function(){ this.style.background='#FDFDEF'; });
    item.addEventListener('mouseout', function(){ this.style.background=''; });
    drop.appendChild(item);
  });
  // "+ Add new" option only when typing AND no exact name match exists
  if (val && !ids.some(function(id){ return (cgs[id].name||'').toLowerCase() === val; })) {
    var addItem = document.createElement('div');
    addItem.style.cssText = 'padding:8px 12px;cursor:pointer;font-size:13px;color:#55232C;font-weight:600;';
    addItem.textContent = '+ Add "' + input.value.trim() + '" as new caregiver';
    addItem.addEventListener('mousedown', function(e){
      e.preventDefault();
      drop.style.display = 'none';
      openQuickCreate('caregiver', input.value.trim(), function(id, name){
        input.value = name; if(hidden) hidden.value = id;
      });
    });
    drop.appendChild(addItem);
  }
  if (!ids.length && !val) {
    var noItem = document.createElement('div');
    noItem.style.cssText = 'padding:8px 12px;font-size:13px;color:#5B5B5B;';
    noItem.textContent = 'No caregivers yet';
    drop.appendChild(noItem);
  }
  drop.style.display = 'block';
}

// Quick-create popup for a new caregiver/caseworker from an assignment field: name + contact now, the
// rest later on their page. Calls onCreated(id, name).
function openQuickCreate(kind, prefillName, onCreated){
  var isCg = kind === 'caregiver';
  var ov = document.createElement('div');
  ov.className = 'modal-overlay open';
  ov.innerHTML =
    '<div class="modal-box" style="max-width:380px;">'+
      '<h3>New ' + (isCg ? 'Caregiver' : 'Caseworker') + '</h3>'+
      '<p>Just the essentials — add the rest later on their page.</p>'+
      '<label class="qc-l" for="qc-name">Name</label><input id="qc-name" class="qc-i" maxlength="80" value="'+esc(prefillName||'')+'">'+
      (isCg ? '' : '<label class="qc-l" for="qc-agency">Agency</label><input id="qc-agency" class="qc-i" maxlength="80">')+
      '<label class="qc-l" for="qc-phone">Phone</label><input id="qc-phone" class="qc-i" maxlength="20" placeholder="(555) 555-5555">'+
      '<label class="qc-l" for="qc-email">Email</label><input id="qc-email" class="qc-i" maxlength="80" placeholder="name@email.com">'+
      '<div class="modal-row">'+
        '<button class="btn btn-primary" id="qc-save">Create &amp; select</button>'+
        '<button class="btn btn-secondary" id="qc-cancel">Cancel</button>'+
      '</div>'+
    '</div>';
  document.body.appendChild(ov);
  var close = function(){ if(ov.parentNode) ov.parentNode.removeChild(ov); };
  ov.querySelector('#qc-cancel').addEventListener('click', close);
  ov.addEventListener('mousedown', function(e){ if(e.target === ov) close(); });
  ov.querySelector('#qc-save').addEventListener('click', function(){
    if(!ffCheck('qc-', ov))return;
    var name = (ov.querySelector('#qc-name').value||'').trim();
    if(!name){ ov.querySelector('#qc-name').focus(); return; }
    var phone = (ov.querySelector('#qc-phone').value||'').trim();
    var email = (ov.querySelector('#qc-email').value||'').trim();
    var newId;
    if(isCg){
      newId = cgId();
      var cg = { id:newId, name:name, phone:phone, email:email, status:'active' };
      var all = getCaregivers(); all[newId] = cg; saveCaregiversLS(all);
      if(typeof saveCaregiverAPI === 'function') saveCaregiverAPI(newId, cg);
    } else {
      newId = cwId();
      var agency = (ov.querySelector('#qc-agency').value||'').trim();
      var cw = { id:newId, name:name, first_name:'', last_name:'', agency:agency, phone:phone, email:email, fax:'', street:'', city:'', state:'', zip:'', county:'', notes:'' };
      var arr = getCaseworkers(); arr.push(cw); saveCaseworkersLS(arr);
      if(typeof saveCaseworkerAPI === 'function') saveCaseworkerAPI(cw);
    }
    close();
    if(typeof onCreated === 'function') onCreated(newId, name);
  });
  setTimeout(function(){ var n = ov.querySelector('#qc-name'); if(n){ n.focus(); n.setSelectionRange(n.value.length, n.value.length); } }, 30);
}

//  ACTIVITY LOG
function getActivity(){try{return JSON.parse(_store.getItem('lhca_activity')||'[]');}catch(e){return[];}}
function logActivity(type,text){
  var log=getActivity();
  log.unshift({type:type,text:text,ts:new Date().toLocaleString()});
  if(log.length>40)log=log.slice(0,40);
  try{_store.setItem('lhca_activity',JSON.stringify(log));}catch(e){}
  _postAuditRecord({event_type:type,client_name:'',action:text,who:currentUserEmail()});
  renderActivityFeed();
}
function renderActivityFeed(){
  var list=document.getElementById('activityList');if(!list)return;
  var log=getActivity();
  if(!log.length){list.innerHTML='<div class="af-empty">No recent activity.</div>';return;}
  var icons={invoice:'inv',edit:'edit',client:'client',caregiver:'cg',status:'status',delete:'del'};
  list.innerHTML='';
  log.slice(0,10).forEach(function(e){
    var item=document.createElement('div');item.className='af-item';
    // Try to extract client name from activity text for navigation
    // The text names the client; link only a name a single client has, never a guess between namesakes.
    var clientLink='', all=getClients(), seen={};
    // Whole names only ("Ann Lee" is not in "Joann Lee"); the longest one wins.
    var _hasName=function(t,n){ var i=t.indexOf(n); while(i!==-1){ var a=t.charAt(i-1), z=t.charAt(i+n.length);
      if(!/[A-Za-z0-9]/.test(a)&&!/[A-Za-z0-9]/.test(z))return true; i=t.indexOf(n,i+1); } return false; };
    Object.keys(all).forEach(function(k){ var n=clientNameOf(k); if(n&&_hasName(e.text,n))(seen[n]=seen[n]||[]).push(k); });
    Object.keys(seen).sort(function(x,y){return y.length-x.length;}).some(function(n){ if(seen[n].length===1){clientLink=seen[n][0];return true;} return false; });
    var clickable=clientLink&&(e.type==='invoice'||e.type==='edit'||e.type==='status'||e.type==='client');
    item.style.cssText=clickable?'cursor:pointer;':'';
    item.innerHTML='<span class="af-icon">'+(icons[e.type]||'')+'</span>'+
      '<div style="flex:1;"><div class="af-text"'+(clickable?' style="color:#55232C;"':'')+'>'+esc(e.text)+'</div><div class="af-time">'+esc(e.ts)+'</div></div>'+
      (clickable?'<span style="font-size:11px;color:#55232C;">→</span>':'');
    if(clickable){
      (function(n,t){item.addEventListener('click',function(){
        navDetail(n);
        // If it's an invoice activity, also open the invoices tab
        if(t==='invoice'||t==='status'){setTimeout(function(){switchTab('history');},50);}
      });})(clientLink,e.type);
    }
    list.appendChild(item);
  });
}
//  AUDIT TRAIL
function currentUserEmail(){
  return (_account()||{}).username||'Local User';
}
// Only this account may generate invoices or send the monthly emails.
var INVOICE_ADMIN_EMAIL='tommy@mybellcare.com';
function isInvoiceAdmin(){return (currentUserEmail()||'').toLowerCase()===INVOICE_ADMIN_EMAIL;}
// Hide the Generate Invoices, Billing and Email Worker controls for everyone else.
function applyInvoiceAdminVisibility(){
  var admin=isInvoiceAdmin();
  ['genInvoicesBtn','sb-billing','sendEmailInvBtn'].forEach(function(id){var e=document.getElementById(id);if(e)e.style.display=admin?'':'none';});
}
function getAuditLog(){try{return JSON.parse(_store.getItem('lhca_audit')||'[]');}catch(e){return[];}}
// A client's database id from its key (or a name one client has), and back.
function _clientIdFor(name){
  if(!name)return null;
  // The record's own id. A name finds a record only when one client has it (see _recOf).
  var p=_recOf(name), id=p&&p._dbId;
  return id?Number(id):null;
}
function _clientNameById(id){
  var k=_clientKeyById(id); return k?clientNameOf(k):null;
}
// who: a client's name, or a caregiver's/caseworker's with opt 'staff'. A client's row also carries the
// client's id (opt may give it), so the history stays together through a rename.
function addAuditEntry(clientName,action,opt){
  var who=currentUserEmail();
  var log=getAuditLog();
  var cid=opt==='staff'?null:(typeof opt==='number'?opt:_clientIdFor(clientName));
  log.unshift({client:clientName,cid:cid||null,action:action,who:who,ts:new Date().toLocaleString()});
  if(log.length>200)log=log.slice(0,200);
  try{_store.setItem('lhca_audit',JSON.stringify(log));}catch(e){}
  // Persist to the DB. This is the HIPAA §164.312(b) record, so a failure must be visible, including when
  // the token has expired.
  var body={event_type:'audit',client_name:clientName,action:action,who:who};
  if(cid)body.client_id=cid;
  _postAuditRecord(body);
}
// Shared writer for both audit paths. Surfaces a failure through the save-status toast rather than
// swallowing it, and says plainly when the record could not be written at all.
function _postAuditRecord(body){
  if(typeof spToken==='undefined'||!spToken){
    if(typeof _showSaveStatus==='function')_showSaveStatus('failed','Not signed in — this action was NOT written to the audit log.');
    return;
  }
  fetch(API_BASE+'/audit',{method:'POST',headers:apiHeaders(),body:JSON.stringify(body)})
    .then(function(r){
      if(!r.ok){
        console.error('Audit save failed: HTTP '+r.status);
        if(typeof _showSaveStatus==='function')_showSaveStatus('failed','Audit log write failed ('+r.status+') — this action was not recorded.');
      }
    })
    .catch(function(e){
      console.error('Audit save error:',e);
      if(typeof _showSaveStatus==='function')_showSaveStatus('failed','Audit log write failed — this action was not recorded.');
    });
}
function renderAuditPane(){
  if(!activeProfileName)return;
  var ref=_curRef();
  var pane=document.getElementById('dpane-audit');pane.innerHTML='';
  // Only by id: a client with no id yet has no server history, and its name could find someone else's
  // (a deleted client of the same name).
  if(spToken&&_clientIdFor(ref)){
    pane.innerHTML='<div style="color:#5B5B5B;font-size:13px;padding:8px 0;">Loading audit history…</div>';
    fetch(API_BASE+'/audit/search',{method:'POST',headers:apiHeaders(),body:JSON.stringify({client:activeProfileName,client_id:_clientIdFor(_curRef())||undefined,limit:100})})
      .then(function(r){return r.ok?r.json():Promise.reject(r.status);})
      .then(function(rows){
        // Another client opened meanwhile: this history is not theirs.
        if(!_isCurClient(ref))return;
        pane.innerHTML='';
        if(!rows.length){pane.innerHTML='<div style="color:#5B5B5B;font-size:13px;padding:16px 0;">No audit entries for this client yet.</div>';return;}
        var wrap=document.createElement('div');wrap.style.cssText='max-width:600px;';
        rows.forEach(function(e){
          var row=document.createElement('div');row.className='audit-row';
          var ts=e.created_at?new Date(e.created_at).toLocaleString():e.ts||'';
          row.innerHTML='<span class="audit-icon">—</span><div><div class="audit-text">'+esc(e.action)+'</div><div class="audit-who">'+esc(e.who)+' · '+esc(ts)+'</div></div>';
          wrap.appendChild(row);
        });
        pane.appendChild(wrap);
      })
      .catch(function(){
        // Fallback to local cache
        if(_isCurClient(ref))_renderAuditPaneLocal(pane);
      });
  } else {
    _renderAuditPaneLocal(pane);
  }
}
function _renderAuditPaneLocal(pane){
  // By id where the entry has one; older entries only by name.
  var cid=_clientIdFor(_curRef()), uniq=_nameIsUnique(_curRef());
  var log=getAuditLog().filter(function(e){ if(e.cid!=null)return cid!=null&&String(e.cid)===String(cid); return uniq&&e.client===activeProfileName; });
  if(!log.length){pane.innerHTML='<div style="color:#5B5B5B;font-size:13px;padding:16px 0;">No audit entries for this client yet.</div>';return;}
  var wrap=document.createElement('div');wrap.style.cssText='max-width:600px;';
  log.forEach(function(e){
    var row=document.createElement('div');row.className='audit-row';
    row.innerHTML='<span class="audit-icon">—</span><div><div class="audit-text">'+esc(e.action)+'</div><div class="audit-who">'+esc(e.who)+' · '+esc(e.ts)+'</div></div>';
    wrap.appendChild(row);
  });
  pane.appendChild(wrap);
}

//  TASKS / TODOS
function getTodos(){try{return JSON.parse(_store.getItem('lhca_todos')||'[]');}catch(e){return[];}}
function saveTodos(t){_store.setItem('lhca_todos',JSON.stringify(t));}
function todoId(){return 'td_'+Date.now()+'_'+Math.random().toString(36).slice(2,6);}
function addTodo(){
  var text=document.getElementById('todoText').value.trim();if(!text)return;
  var cf=_taskClientFields(document.getElementById('todoClient').value);
  var due=document.getElementById('todoDue').value;
  var note=document.getElementById('todoNote')?document.getElementById('todoNote').value.trim():'';
  var todos=getTodos();
  todos.unshift(Object.assign({id:todoId(),text:text,due:due,note:note,done:false,created:new Date().toLocaleString()},cf));
  saveTodos(todos);saveTaskAPI(todos[0]);
  document.getElementById('todoText').value='';
  document.getElementById('todoDue').value='';
  if(document.getElementById('todoNote'))document.getElementById('todoNote').value='';
  renderTodos();updateTaskBadge();
}
// Add a follow-up task that comes AFTER an existing task (linked via parentId)
// Generic show task edit/create modal — handles name, due date, and note
function showTaskEditModal(opts){
  opts=opts||{};
  var modal=document.getElementById('taskEditModal');
  document.getElementById('taskEditTitle').textContent=opts.title||'Edit Task';
  document.getElementById('taskEditSubtitle').textContent=opts.subtitle||'';
  var nameInp=document.getElementById('taskEditName');
  var dueInp=document.getElementById('taskEditDue');
  var noteInp=document.getElementById('taskEditNote');
  var clientSel=document.getElementById('taskEditClient');
  nameInp.value=opts.name||'';
  dueInp.value=opts.due||'';
  noteInp.value=opts.note||'';
  var catSel=document.getElementById('taskEditCategory'), asgSel=document.getElementById('taskEditAssignee');
  var priSel=document.getElementById('taskEditPriority'), stSel=document.getElementById('taskEditStatus'), waitInp=document.getElementById('taskEditWaitingOn');
  if(catSel){catSel.innerHTML='<option value="">—</option>'+TASK_CATEGORIES.map(function(c){return '<option value="'+c[0]+'">'+c[1]+'</option>';}).join('');catSel.value=opts.category||'';}
  if(asgSel){
    var me=currentUserEmail(), people={}; getTodos().forEach(function(t){if(t.assignee)people[t.assignee]=1;});
    if(me&&me!=='Local User')people[me]=1; if(opts.assignee)people[opts.assignee]=1;
    asgSel.innerHTML='<option value="">Unassigned</option>'+Object.keys(people).sort().map(function(e){return '<option value="'+esc(e)+'">'+esc(_taskWho(e))+'</option>';}).join('');
    asgSel.value=opts.assignee||'';
  }
  if(priSel)priSel.value=opts.priority==='high'?'high':'normal';
  if(stSel){stSel.value=opts.status==='waiting'?'waiting':'open';}
  if(waitInp)waitInp.value=opts.waitingOn||'';
  _taskEditWaitToggle();
  if(clientSel){
    // Every client by key, any status (tasks go to In Progress / onboarding clients too). Namesakes show
    // their Medicaid ID.
    var keys=Object.keys(getClients()).sort(_byClientName);
    // A task linked by id to a client not here keeps that link; its name must not pick a namesake.
    var keepId=!opts.clientKey&&/^\d+$/.test(String(opts.recordId||''));
    var selKey=opts.clientKey||((!keepId&&opts.client&&_nameIsUnique(opts.client))?_clientKeyFor(opts.client):null)||'';
    var optsHtml=keys.map(function(k){return '<option value="'+esc(k)+'"'+(k===selKey?' selected':'')+'>'+esc(_formClientLabel(k))+'</option>';});
    // Keep the task's own label when it matches no one client, or saving another field would unlink it.
    if(opts.client&&!selKey)optsHtml.push('<option value="'+esc(keepId?'#'+opts.recordId+'#'+opts.client:opts.client)+'" selected>'+esc(opts.client)+'</option>');
    clientSel.innerHTML='<option value="">— No client —</option>'+optsHtml.join('');
  }
  var saveBtn=document.getElementById('taskEditSaveBtn');
  var cancelBtn=document.getElementById('taskEditCancelBtn');
  saveBtn.textContent=opts.okText||'Save';
  // Replace handlers freshly each open
  var newSave=saveBtn.cloneNode(true),newCancel=cancelBtn.cloneNode(true);
  saveBtn.parentNode.replaceChild(newSave,saveBtn);
  cancelBtn.parentNode.replaceChild(newCancel,cancelBtn);
  newSave.addEventListener('click',function(){
    var name=(nameInp.value||'').trim();if(!name){nameInp.focus();return;}
    modal.classList.remove('open');
    if(typeof opts.onSave==='function')opts.onSave({name:name,due:dueInp.value||'',note:(noteInp.value||'').trim(),client:clientSel?clientSel.value:'',
      category:catSel?catSel.value:'',assignee:asgSel?asgSel.value:'',priority:priSel?priSel.value:'normal',
      status:stSel?stSel.value:'open',waitingOn:waitInp?(waitInp.value||'').trim():''});
  });
  newCancel.addEventListener('click',function(){modal.classList.remove('open');});
  modal.classList.add('open');
  setTimeout(function(){nameInp.focus();nameInp.select();},50);
}

// Waiting tasks say who or what we're waiting on, and the due date becomes the next follow-up.
function _taskEditWaitToggle(){
  var st=document.getElementById('taskEditStatus'), w=document.getElementById('taskEditWaitWrap'), lbl=document.getElementById('taskEditDueLabel');
  var waiting=!!st&&st.value==='waiting';
  if(w)w.style.display=waiting?'':'none';
  if(lbl)lbl.textContent=waiting?'Next follow-up':'Due date';
}
// Edit an existing task — name, due date, and note all in one modal
function editTodoTask(id){
  var todos=getTodos();var t=todos.find(function(x){return String(x.id)===String(id);});if(!t)return;
  showTaskEditModal({
    title:'Edit Task',
    subtitle:t.parentId?'(follow-up task)':'',
    name:t.text||'',
    due:t.due||'',
    note:t.note||'',
    client:t.client||'', clientKey:_taskKey(t), recordId:t.recordType==='client'?t.recordId:'',
    category:t.category||'',assignee:t.assignee||'',priority:t.priority||'normal',status:t.status||'open',waitingOn:t.waitingOn||'',
    okText:'Save Changes',
    onSave:function(vals){
      var todos2=getTodos();var t2=todos2.find(function(x){return String(x.id)===String(id);});if(!t2)return;
      t2.text=vals.name;Object.assign(t2,_taskFieldsFrom(vals));
      saveTodos(todos2);saveTaskAPI(t2);renderTodos();updateTaskBadge();
    }
  });
}

function addFollowUpTask(parentId){
  var todos=getTodos();var parent=todos.find(function(x){return String(x.id)===String(parentId);});if(!parent)return;
  showTaskEditModal({
    title:'Add Follow-up Task',
    subtitle:'Comes after: '+parent.text,
    name:'',
    due:'',
    note:'',
    client:parent.client||'',clientKey:_taskKey(parent),recordId:parent.recordType==='client'?parent.recordId:'',category:parent.category||'',assignee:parent.assignee||'',
    okText:'Add Follow-up',
    onSave:function(vals){
      var todos2=getTodos();
      var idx=todos2.findIndex(function(x){return String(x.id)===String(parentId);});
      var newTask=Object.assign({id:todoId(),text:vals.name,parentId:String(parentId),done:false,created:new Date().toLocaleString()},_taskFieldsFrom(vals));
      if(idx>=0)todos2.splice(idx+1,0,newTask);else todos2.unshift(newTask);
      saveTodos(todos2);saveTaskAPI(newTask);renderTodos();updateTaskBadge();
    }
  });
}
function toggleTodo(id){
  // Use loose equality so legacy numeric IDs from DB still match string IDs from inline onclick
  var todos=getTodos(),t=todos.find(function(x){return String(x.id)===String(id);});
  if(t){t.done=!t.done;t.doneAt=t.done?new Date().toLocaleString():null;}
  saveTodos(todos);if(t) saveTaskAPI(t);renderTodos();updateTaskBadge();
}
// A due date is a calendar DAY: `new Date('2026-09-04')` is UTC midnight, the previous evening in
// Michigan. Compare calendar dates as text (see _ymd).
function _todayYmd(){
  var d=new Date();
  return d.getFullYear()+'-'+String(d.getMonth()+1).padStart(2,'0')+'-'+String(d.getDate()).padStart(2,'0');
}
function _isOverdueYmd(due){
  due=String(due||'').slice(0,10);
  return /^\d{4}-\d{2}-\d{2}$/.test(due) ? (due < _todayYmd()) : false;
}
function deleteTodo(id){
  // Use string-coerced comparison so legacy DB tasks (numeric IDs) match too
  var toDelete=getTodos().find(function(x){return String(x.id)===String(id);});
  if(!toDelete)return;
  var followUps=getTodos().filter(function(x){return String(x.parentId||'')===String(id);});
  var msg='Remove this task?';
  if(followUps.length)msg='Remove this task AND its '+followUps.length+' follow-up'+(followUps.length>1?'s':'')+'?';
  showConfirm(msg,function(){
    var idsToRemove={};idsToRemove[String(id)]=true;followUps.forEach(function(t){idsToRemove[String(t.id)]=true;});
    // Re-read the current rows before deleting: a task created just before the dialog may have got its dbId
    // while it was open, and deleting the stale copy would send no DELETE.
    var _now=getTodos();
    var _live=_now.filter(function(x){return idsToRemove[String(x.id)];});
    var remaining=_now.filter(function(x){return !idsToRemove[String(x.id)];});
    saveTodos(remaining);
    _live.forEach(function(t){ if(t.dbId)deleteTaskAPI(t.dbId, _taskVersion(t)); });
    renderTodos();updateTaskBadge();
  },{title:'Remove Task',okText:'Remove'});
}
function clearDoneTasks(){
  showConfirm('Remove all completed tasks?',function(){
    var all=getTodos();
    var done=all.filter(function(t){return t.done;});
    var keep=all.filter(function(t){return !t.done;});
    saveTodos(keep);
    // Also delete each completed task from the backend so they don't reappear on next load
    done.forEach(function(t){if(t.dbId)deleteTaskAPI(t.dbId, _taskVersion(t));});
    renderTodos();updateTaskBadge();
  },{title:'Clear Completed Tasks',okText:'Remove All'});
}
function populateTodoClientSelect(){
  var sel=document.getElementById('todoClient');if(!sel)return;
  var cur=sel.value;sel.innerHTML='<option value="">— Link to client —</option>';
  Object.keys(getClients()).sort(_byClientName).forEach(function(k){
    var o=document.createElement('option');o.value=k;o.textContent=_formClientLabel(k);if(o.value===cur)o.selected=true;sel.appendChild(o);
  });
}
function addTaskForClient(clientName){
  var ref=_clientRef(clientName);
  showTaskEditModal({
    title:'Add Task',
    subtitle:'For client: '+(_nameOfRef(clientName)||clientName),
    name:'',
    due:'',
    note:'',
    okText:'Add Task',
    onSave:function(vals){
      var cf=_taskClientFields(ref); if(!_nameNow(ref)){showAlert('That client is no longer in the list, so the task was not added.');return;}
      clientName=cf.client;
      var todos=getTodos();
      todos.unshift(Object.assign({id:todoId(),text:vals.name,done:false,created:new Date().toLocaleString()},_taskFieldsFrom(vals),cf));
      saveTodos(todos);saveTaskAPI(todos[0]);updateTaskBadge();
      renderOverviewPane();
      logActivity('client','Task added for '+clientName+': '+vals.name);
    }
  });
}
// ── Tasks: views, filters, waiting, assignee ────────────────
var TASK_CATEGORIES=[['authorization','Authorization'],['care-team','Care team'],['onboarding','Onboarding'],
  ['documents','Documents'],['billing','Billing'],['general','General']];
function _taskCatLabel(c){for(var i=0;i<TASK_CATEGORIES.length;i++)if(TASK_CATEGORIES[i][0]===c)return TASK_CATEGORIES[i][1];return '';}
var _taskView={tab:'today',assignee:'',category:'',priority:'',q:''};
function _taskIsAuto(t){return !!(t&&(t.sourceKey||t.kind==='dhs-reassess'||/^(DHS-1210 reassessment|Carrier authorization ends )/.test(t.text||'')));}
function _taskWho(email){
  if(!email)return 'Unassigned';
  var me=(typeof currentUserEmail==='function')?currentUserEmail():'';
  if(me&&email.toLowerCase()===String(me).toLowerCase())return 'Me';
  var n=String(email).split('@')[0].replace(/[._-]+/g,' ');
  return n.charAt(0).toUpperCase()+n.slice(1);
}
// Which tab a task belongs to. Today = overdue or due today (including waiting follow-ups).
function taskBuckets(todos,today){
  today=today||_todayYmd();
  var b={today:[],upcoming:[],waiting:[],open:[],done:[]};
  (todos||[]).forEach(function(t){
    if(t.done){b.done.push(t);return;}
    b.open.push(t);
    var due=String(t.due||'').slice(0,10);
    if(t.status==='waiting')b.waiting.push(t);
    if(due&&due<=today)b.today.push(t);
    else if(t.status!=='waiting')b.upcoming.push(t);
  });
  var byDue=function(a,c){var x=String(a.due||'9999'),y=String(c.due||'9999');return x<y?-1:x>y?1:0;};
  b.today.sort(byDue);b.upcoming.sort(byDue);b.waiting.sort(byDue);b.open.sort(byDue);
  b.done.sort(function(a,c){return String(c.doneAt||'').localeCompare(String(a.doneAt||''));});
  return b;
}
function _taskPasses(t,v){
  var me=(typeof currentUserEmail==='function')?String(currentUserEmail()).toLowerCase():'';
  if(v.assignee==='me'&&String(t.assignee||'').toLowerCase()!==me)return false;
  if(v.assignee==='none'&&t.assignee)return false;
  if(v.assignee&&v.assignee!=='me'&&v.assignee!=='none'&&t.assignee!==v.assignee)return false;
  if(v.category&&(t.category||'general')!==v.category)return false;
  if(v.priority==='high'&&t.priority!=='high')return false;
  if(v.q){var q=v.q.toLowerCase();if((t.text+' '+(t.client||'')+' '+(t.note||'')+' '+(t.waitingOn||'')).toLowerCase().indexOf(q)<0)return false;}
  return true;
}
function setTaskView(k,val){_taskView[k]=val;renderTodos();}
function _taskDueLabel(t,today){
  var due=String(t.due||'').slice(0,10); if(!due)return '';
  var mdy=due.slice(5,7)+'/'+due.slice(8,10);
  if(t.status==='waiting')return {cls:due<=today?'late':'',txt:'Follow up '+(due===today?'today':mdy)};
  if(due<today)return {cls:'late',txt:'Overdue · '+mdy};
  if(due===today)return {cls:'today',txt:'Due today'};
  return {cls:'',txt:'Due '+mdy};
}
function _taskRow(t,today,filterClient){
  var auto=_taskIsAuto(t), d=_taskDueLabel(t,today), id=escJsAttr(t.id);
  var chips=(t.category?'<span class="tk-chip">'+esc(_taskCatLabel(t.category))+'</span>':'')+
    (t.priority==='high'?'<span class="tk-chip tk-high">High</span>':'')+
    (t.status==='waiting'?'<span class="tk-chip tk-wait">Waiting'+(t.waitingOn?' on '+esc(t.waitingOn):'')+'</span>':'')+
    (auto?'<span class="tk-chip tk-auto" title="'+esc(t.autoReason||'Created automatically')+'">Auto</span>':'')+
    (t.parentId?'<span class="tk-chip">Follow-up</span>':'');
  return '<div class="tk-row'+(t.done?' tk-done':'')+'">'+
    '<input type="checkbox" class="todo-cb" aria-label="'+(t.done?'Reopen':'Mark done')+': '+esc(t.text)+'"'+(t.done?' checked':'')+' onchange="toggleTodo(\''+id+'\')">'+
    '<div class="tk-main">'+
      '<div class="tk-title">'+esc(t.text)+chips+'</div>'+
      (t.note?'<div class="tk-note">'+esc(t.note)+'</div>':'')+
      '<div class="tk-meta">'+
        (!filterClient&&t.client?(_taskKey(t)?'<span class="todo-link" onclick="openClient(\''+escJsAttr(_taskKey(t))+'\')">'+esc(t.client)+'</span>':'<span>'+esc(t.client)+'</span>'):'')+
        (t.done?(t.doneAt?'<span>Completed '+esc(t.doneAt)+'</span>':''):'<span>'+esc(_taskWho(t.assignee))+'</span>')+
      '</div>'+
    '</div>'+
    (d?'<div class="tk-due '+d.cls+'">'+esc(d.txt)+'</div>':'<div class="tk-due"></div>')+
    '<div class="tk-actions">'+
      (!t.done&&!t.assignee?'<button class="btn btn-secondary btn-sm" onclick="takeTask(\''+id+'\')" title="Assign this task to me">Take it</button>':'')+
      (!t.done?'<button class="btn btn-secondary btn-sm" onclick="editTodoTask(\''+id+'\')">Edit</button>':'')+
      (!t.done?'<button class="btn btn-secondary btn-sm" onclick="addFollowUpTask(\''+escJsAttr(t.parentId||t.id)+'\')" title="Add a follow-up that comes after this one">+ Follow-up</button>':'')+
      // An open automatic task would just come back: finish it instead of removing it.
      ((t.done||!auto)?'<button class="btn btn-danger btn-sm" onclick="deleteTodo(\''+id+'\')">Remove</button>':'')+
    '</div></div>';
}
function renderTodos(filterClient){
  var all=getTodos(), today=_todayYmd();
  if(filterClient)all=all.filter(function(t){return _taskIsFor(t,filterClient);});
  var v=_taskView, b=taskBuckets(all,today);
  var tabs=[['today','Today'],['upcoming','Upcoming'],['waiting','Waiting'],['open','All open'],['done','Completed']];
  var tabsEl=document.getElementById('taskTabs');
  if(tabsEl)tabsEl.innerHTML=tabs.map(function(x){
    var n=b[x[0]].filter(function(t){return _taskPasses(t,v);}).length;
    var late=x[0]==='today'?b.today.filter(function(t){return String(t.due).slice(0,10)<today;}).length:0;
    return '<button type="button" role="tab" aria-selected="'+(v.tab===x[0])+'" class="tk-tab'+(v.tab===x[0]?' active':'')+'" onclick="setTaskView(\'tab\',\''+x[0]+'\')">'+
      x[1]+' <span class="tk-count'+(late?' late':'')+'">'+n+'</span></button>';
  }).join('');
  var asg=document.getElementById('taskFilterAssignee');
  if(asg){
    var seen={}; getTodos().forEach(function(t){if(t.assignee)seen[t.assignee]=1;});
    var me=(typeof currentUserEmail==='function')?currentUserEmail():''; if(me&&me!=='Local User')delete seen[me];
    asg.innerHTML='<option value="">Anyone</option><option value="me">Me</option><option value="none">Unassigned</option>'+
      Object.keys(seen).sort().map(function(e){return '<option value="'+esc(e)+'">'+esc(_taskWho(e))+'</option>';}).join('');
    asg.value=v.assignee;
  }
  var cat=document.getElementById('taskFilterCategory');
  if(cat&&cat.options.length<2)cat.innerHTML='<option value="">All categories</option>'+TASK_CATEGORIES.map(function(c){return '<option value="'+c[0]+'">'+c[1]+'</option>';}).join('');
  if(cat)cat.value=v.category;
  var sum=document.getElementById('taskSummary');
  if(sum)sum.innerHTML=[['today','Today / Overdue'],['upcoming','Upcoming'],['waiting','Waiting'],['done','Completed']].map(function(x){
    var n=b[x[0]].length, late=x[0]==='today'&&b.today.some(function(t){return String(t.due).slice(0,10)<today;});
    return '<button type="button" class="tk-sum'+(v.tab===x[0]?' active':'')+'" onclick="setTaskView(\'tab\',\''+x[0]+'\')" aria-pressed="'+(v.tab===x[0])+'">'+
      '<span class="tk-sum-l">'+x[1]+'</span><span class="tk-sum-n'+(late?' late':'')+'">'+n+'</span></button>';
  }).join('');
  var list=document.getElementById('todoList'); if(!list)return;
  var rows=b[v.tab].filter(function(t){return _taskPasses(t,v);});
  var empty={today:'Nothing overdue or due today.',upcoming:'Nothing scheduled.',waiting:'Nothing waiting on anyone.',open:'No open tasks.',done:'Nothing completed yet.'};
  list.innerHTML=rows.length?rows.map(function(t){return _taskRow(t,today,filterClient);}).join(''):'<div class="tk-empty">'+empty[v.tab]+'</div>';
  var clr=document.getElementById('taskClearDone'); if(clr)clr.style.display=v.tab==='done'&&rows.length?'':'none';
}
function takeTask(id){
  var todos=getTodos(),t=todos.find(function(x){return String(x.id)===String(id);}); if(!t)return;
  t.assignee=currentUserEmail(); saveTodos(todos); saveTaskAPI(t); renderTodos();
}
function newTaskModal(){
  showTaskEditModal({title:'New Task',okText:'Add Task',category:'general',status:'open',
    onSave:function(vals){
      var todos=getTodos();
      todos.unshift(Object.assign({id:todoId(),text:vals.name,done:false,created:new Date().toLocaleString()},_taskFieldsFrom(vals)));
      saveTodos(todos);saveTaskAPI(todos[0]);renderTodos();updateTaskBadge();
    }});
}
// A task's client fields from a client key (or a name), linked by id when the client has one.
function _taskClientFields(ref){
  if(!ref)return {client:'',recordType:'',recordId:''};
  var kept=/^#(\d+)#([\s\S]*)$/.exec(String(ref));   // the edit modal's "unchanged link" choice
  if(kept)return {client:kept[2],recordType:'client',recordId:kept[1]};
  var n=_nameNow(ref); if(!n)return {client:String(ref)};   // a name no longer in the list: keep the label and link
  // A name two clients share says nothing about which one: keep it as a label, linked to neither.
  if(!Object.prototype.hasOwnProperty.call(getClients(),ref)&&!_nameIsUnique(ref))return {client:n,recordType:'',recordId:''};
  var r=_recOf(ref);
  return (r&&r._dbId)?{client:n,recordType:'client',recordId:String(r._dbId)}:{client:n,recordType:'',recordId:''};
}
// Does task t belong to this client? By id when the task has one, else by a name only one client has.
function _taskIsFor(t,name){
  if(!t)return false;
  var r=_recOf(name);
  if(t.recordType==='client'&&/^\d+$/.test(String(t.recordId||'')))return !!(r&&r._dbId!=null)&&String(t.recordId)===String(r._dbId);
  // An older task with only a name: this client's only while no other client has that name.
  return t.client===_nameOfRef(name)&&_nameIsUnique(name);
}
function _taskFieldsFrom(vals){
  return Object.assign({due:vals.due||'',note:vals.note||'',category:vals.category||'',
    assignee:vals.assignee||'',priority:vals.priority||'normal',status:vals.status||'open',
    waitingOn:vals.status==='waiting'?(vals.waitingOn||''):''},_taskClientFields(vals.client));
}

// ── Automatic tasks (rules approved 2026-12-16) ── one task per gap on an active client (no caregiver,
// caseworker or authorization), closed when fixed; overdue renewals escalate their existing task. Stable
// keys: never duplicated, a finished task isn't recreated, manual tasks untouched.
// The client's id; with none yet, its name, or its store key (alt) when another client has that name.
function _autoClientKey(name,prof,alt){return String(prof&&prof._dbId!=null&&prof._dbId!==''?prof._dbId:(alt||name));}
function autoTaskPlan(profiles,cgs,cws,todos,today){
  var plan={create:[],close:[],escalate:[],deescalate:[]}, cwIds={};
  (cws||[]).forEach(function(c){cwIds[c.id]=1;});
  var byKey={}; (todos||[]).forEach(function(t){if(t.sourceKey)(byKey[t.sourceKey]=byKey[t.sourceKey]||[]).push(t);});
  var haveCg=Object.keys(cgs||{}).length>0, haveCw=(cws||[]).length>0;
  // profiles: by store key (or by name from older callers). A name held by two clients matches no
  // name-only task.
  var nameOfK=function(k){ return (typeof clientNameOf==='function'&&clientNameOf(k))||k; }, cnt={};
  Object.keys(profiles||{}).forEach(function(k){ var n=nameOfK(k); cnt[n]=(cnt[n]||0)+1; });
  Object.keys(profiles||{}).forEach(function(pk){
    var c=profiles[pk], name=nameOfK(pk), active=(c.clientStatus||'active')==='active', carrier=isCarrierClient(c), cid=_autoClientKey(name,c,cnt[name]>1?pk:null);
    var rules=[
      {key:'nocg:'+cid,need:active&&haveCg&&!(c.caregiverId&&cgs[c.caregiverId]),known:haveCg,cat:'care-team',
        text:'Assign a caregiver',reason:'Active client with no caregiver assigned',fixed:'caregiver assigned or client no longer active'},
      {key:'nocw:'+cid,need:active&&haveCw&&!(c.caseworkerId&&cwIds[c.caseworkerId])&&!String(c.worker||'').trim(),known:haveCw,cat:'care-team',
        text:carrier?'Assign a care coordinator':'Assign a caseworker',reason:'Active client with no caseworker or coordinator',fixed:'caseworker assigned or client no longer active'},
      {key:'noauth:'+cid,need:active&&(carrier?!(c.carrierAuth&&c.carrierAuth.startDate):!hasAuthorization(c)),known:true,cat:'authorization',
        text:carrier?'Add the carrier authorization':'Get the DHS-1210 authorization on file',reason:'Active client with no authorization recorded',fixed:'authorization recorded or client no longer active'}
    ];
    rules.forEach(function(r){
      var existing=byKey[r.key]||[];
      if(r.need){
        if(!existing.length)plan.create.push({id:todoId(),text:r.text,client:name,due:today,done:false,priority:'normal',
          status:'open',category:r.cat,recordType:'client',recordId:cid,sourceKey:r.key,autoReason:r.reason,
          note:'',created:new Date().toLocaleString()});
      } else if(r.known&&existing.length){
        existing.forEach(function(t){plan.close.push({task:t,why:r.fixed});});
      }
    });
    if(!active)return;
    // Renewal escalation: reuse the renewal task the DHS-1210 import or carrier schedule already made.
    var rk='renew-'+(carrier?'carrier':'dhs')+':', rx=_RENEW_TEXT[carrier?'carrier':'dhs'];
    var openRenewal=(todos||[]).find(function(t){return t&&!t.done&&(t.sourceKey===rk+cid||(cnt[name]===1&&t.sourceKey===rk+name));})
      ||(todos||[]).find(function(t){return t&&!t.done&&!t.sourceKey&&cnt[name]===1&&t.client===name&&rx.test(t.text||'');});
    var date=carrier?String((c.carrierAuth||{}).endDate||''):_mdyToYmd((c.authorization||{}).reassessDate||'');
    if(!date||!openRenewal)return;
    if(date<today&&openRenewal.priority!=='high')plan.escalate.push({task:openRenewal,why:carrier?'Carrier authorization has expired':'MDHHS reassessment date has passed'});
    if(date>=today&&openRenewal.priority==='high'&&openRenewal.autoReason)plan.deescalate.push(openRenewal);
  });
  return plan;
}
var _autoTasksLast=0, _tasksLoadedOnce=false;
function runAutoTasks(force){
  // Only on complete, fresh data: never after a failed or partial load, which would look like
  // every client lost their caregiver.
  if(!force&&Date.now()-_autoTasksLast<5*60*1000)return null;
  if(!_tasksLoadedOnce||!window._initialLoadDone||window._dbSyncPending>0)return null;
  if(typeof _savesInFlight!=='undefined'&&_savesInFlight>0)return null;
  var err=document.getElementById('dbErrorBanner'); if(err&&err.style.display!=='none')return null;
  var profiles=getClients(); if(!Object.keys(profiles).length)return null;   // by key: namesakes too
  _autoTasksLast=Date.now();
  var today=_todayYmd(), todos=getTodos();
  var plan=autoTaskPlan(profiles,getCaregivers(),getCaseworkers(),todos,today), changed=[];
  plan.create.forEach(function(t){todos.unshift(t);changed.push(t);});
  plan.close.forEach(function(x){
    var t=x.task;
    if(!t.done){t.done=true;t.doneAt=new Date().toLocaleString();t.note=(t.note?t.note+'\n':'')+'Closed automatically: '+x.why+'.';}
    // Retire the key so the same gap later gets a fresh task.
    t.sourceKey=t.sourceKey+'|resolved:'+today;
    changed.push(t);
  });
  plan.escalate.forEach(function(x){x.task.priority='high';x.task.autoReason=x.why;x.task.category=x.task.category||'authorization';changed.push(x.task);});
  plan.deescalate.forEach(function(t){t.priority='normal';t.autoReason='';changed.push(t);});
  if(changed.length){saveTodos(todos);changed.forEach(function(t){saveTaskAPI(t);});}
  if(changed.length){
    updateTaskBadge();
    var tp=document.getElementById('page-tasks'); if(tp&&tp.classList.contains('active'))renderTodos();
    var dp=document.getElementById('page-dashboard'); if(dp&&dp.classList.contains('active')&&typeof renderDashboard==='function')renderDashboard();
  }
  return plan;
}
function updateTaskBadge(){
  var overdue=getTodos().filter(function(t){
    return !t.done&&t.due&&_isOverdueYmd(t.due);
  }).length;
  // Badge = everything needing attention today (overdue + due today); red when anything is overdue.
  var today=_todayYmd(), due=getTodos().filter(function(t){return !t.done&&t.due&&String(t.due).slice(0,10)<=today;}).length;
  var badge=document.getElementById('taskBadge');
  if(badge){badge.style.display=due?'inline-block':'none';badge.textContent=due;badge.classList.toggle('late',overdue>0);
    badge.setAttribute('aria-label',due+' task'+(due===1?'':'s')+' due'+(overdue?', '+overdue+' overdue':''));}
}

//  WORKFLOW
var wfSteps=[];
function openWorkflowModal(){
  wfSteps=[];
  document.getElementById('wfStepsList').innerHTML='';
  document.getElementById('wfTemplate').value='';
  var sel=document.getElementById('wfClientSelect');
  sel.innerHTML='<option value="">— Link workflow to client (optional) —</option>';
  Object.keys(getClients()).sort(_byClientName).forEach(function(k){var o=document.createElement('option');o.value=k;o.textContent=_formClientLabel(k);sel.appendChild(o);});
  if(_curRef()){sel.value=_curRef();}
  document.getElementById('workflowModal').classList.add('open');
}
function loadWfTemplate(){
  var tpl=document.getElementById('wfTemplate').value;
  if(!tpl)return;
  var templates={
    invoice:[
      {text:'Prepare invoice',daysFromNow:0},
      {text:'Fill out service grid',daysFromNow:0},
      {text:'Review and sign invoice',daysFromNow:1},
      {text:'Submit invoice to MDHHS',daysFromNow:2},
      {text:'Confirm invoice received by worker',daysFromNow:5},
      {text:'Follow up if no payment by end of month',daysFromNow:28}
    ],
    newclient:[
      {text:'Collect intake form',daysFromNow:0},
      {text:'Verify Medicaid eligibility',daysFromNow:1},
      {text:'Assign caregiver',daysFromNow:2},
      {text:'Schedule first service visit',daysFromNow:3},
      {text:'Confirm MDHHS worker assigned',daysFromNow:3},
      {text:'Enter client into CRM',daysFromNow:0},
      {text:'File signed intake form',daysFromNow:7}
    ],
    custom:[]
  };
  wfSteps=(templates[tpl]||[]).map(function(s,i){
    var d=new Date();d.setDate(d.getDate()+s.daysFromNow);
    return {text:s.text,due:_ymdOf(d),id:'wf_'+i};
  });
  renderWfSteps();
}
function renderWfSteps(){
  var list=document.getElementById('wfStepsList');list.innerHTML='';
  wfSteps.forEach(function(s,i){
    var row=document.createElement('div');row.className='wf-step';
    row.style.cssText=i===0?'':'opacity:0.7;';
    row.innerHTML='<div class="wf-step-num">'+(i+1)+'</div>'+
      '<input type="text" value="'+esc(s.text)+'" placeholder="Step description…" onchange="wfSteps['+i+'].text=this.value" style="'+(i===0?'':'background:#FAFAFA;')+'">' +
      '<input type="date" value="'+esc(s.due)+'" onchange="wfSteps['+i+'].due=this.value">'+
      '<button class="wf-step-del" onclick="wfSteps.splice('+i+',1);renderWfSteps()">✕</button>';
    list.appendChild(row);
  });
}
function addWfStep(){
  var d=new Date();d.setDate(d.getDate()+1);
  wfSteps.push({text:'',due:_ymdOf(d),id:'wf_'+Date.now()});
  renderWfSteps();
}
function saveWorkflow(){
  // The client's key; its tasks carry its id, so they follow a rename.
  var cf=_taskClientFields(document.getElementById('wfClientSelect').value), client=cf.client||'';
  // Filter out empty step rows
  var validSteps=wfSteps.filter(function(s){return s.text&&s.text.trim();});
  if(!validSteps.length){
    showConfirm('Add at least one step before saving the workflow.',function(){},{title:'No Steps',okText:'OK',danger:false});
    return;
  }
  // First step = parent task; remaining steps = follow-ups linked to it via parentId
  var todos=getTodos();
  var newTasks=[];
  var parentId=null;
  validSteps.forEach(function(s,i){
    var tId=todoId();
    var newTask={
      id:tId,
      text:s.text.trim(),
      client:client, recordType:cf.recordType||'', recordId:cf.recordId||'',
      due:s.due,
      note:'',
      done:false,
      created:new Date().toLocaleString(),
      parentId:i===0?null:parentId
    };
    if(i===0)parentId=tId;
    newTasks.push(newTask);
  });
  // Insert in reverse so the parent ends up at the top, follow-ups directly below
  todos.unshift.apply(todos,newTasks);
  saveTodos(todos);
  newTasks.forEach(function(t){saveTaskAPI(t);});
  updateTaskBadge();
  document.getElementById('workflowModal').classList.remove('open');
  if(document.getElementById('page-tasks').classList.contains('active'))renderTodos();
  if(activeProfileName&&document.getElementById('page-detail').classList.contains('active'))renderOverviewPane();
  logActivity('client','Workflow created'+(client?' for '+client:''));
  var msg=newTasks.length+' task'+(newTasks.length>1?'s':'')+' added'+(client?' for '+client:'')+'.';
  if(newTasks.length>1)msg+='\n\nThe first step is the parent task; the rest are follow-ups under it (collapsed by default).';
  showConfirm(msg,function(){},{title:'Workflow Created',okText:'OK',danger:false});
}

//  EMAIL COMPOSER (Microsoft Graph)
function sendGraphEmail(){
  if(!spToken){showAlert('Please sign in with your Microsoft account to send email.');return;}
  var to=document.getElementById('emailTo').value.trim();
  var subj=document.getElementById('emailSubject').value.trim();
  var body=document.getElementById('emailBody').value.trim();
  if(!to||!subj||!body){showAlert('Please fill in To, Subject, and Message.');return;}
  var btn=document.getElementById('emailSendBtn');btn.textContent='Sending…';btn.disabled=true;
  var forRef=_curRef(), forName=activeProfileName;
  var payload={message:{subject:subj,body:{contentType:'Text',content:body},toRecipients:[{emailAddress:{address:to}}]},saveToSentItems:true};
  fetch('https://graph.microsoft.com/v1.0/me/sendMail',{
    method:'POST',headers:{'Authorization':'Bearer '+spToken,'Content-Type':'application/json'},
    body:JSON.stringify(payload)
  }).then(function(r){
    if(r.ok||r.status===202){
      if(forRef) _auditClientRef(forRef,'Email sent to '+to+': '+subj); else addAuditEntry(forName||'—','Email sent to '+to+': '+subj);
      logActivity('edit','Email sent to '+to);
      document.getElementById('emailComposerModal').classList.remove('open');
      btn.textContent='Send Email';btn.disabled=false;
      showAlert('Email sent successfully.');
    } else {
      btn.textContent='Send Email';btn.disabled=false;
      r.text().then(function(t){showAlert('Error sending email: '+r.status+'\n'+t);});
    }
  }).catch(function(e){btn.textContent='Send Email';btn.disabled=false;showAlert('Network error: '+e.message);});
}
function renderReports(){
  var c=document.getElementById('reportsContent');if(!c)return;c.innerHTML='';
  var profiles=getClients(),allInvoices=[];   // by key: namesakes are separate rows
  Object.keys(profiles).forEach(function(key){
    (profiles[key].invoices||[]).forEach(function(inv){
      allInvoices.push({client:clientNameOf(key),key:key,inv:inv});
    });
  });
  var statusCounts={draft:0,submitted:0,paid:0};
  allInvoices.forEach(function(r){statusCounts[r.inv.status||'draft']++;});
  var s1=document.createElement('div');s1.className='report-section';
  s1.innerHTML='<h3>Invoice Status Summary</h3>'+
    '<table class="report-table"><thead><tr><th>Status</th><th>Count</th><th>Visual</th></tr></thead><tbody>'+
    ['draft','submitted','paid'].map(function(st){
      var n=statusCounts[st],total=allInvoices.length||1;
      var pct=Math.round(n/total*100);
      var color=st==='paid'?'#166534':st==='submitted'?'#55232C':'#767676';
      return '<tr><td style="text-transform:capitalize;">'+st+'</td><td style="font-weight:600;">'+n+'</td>'+
        '<td style="width:200px;"><div class="report-bar"><div class="report-bar-fill" style="width:'+pct+'%;background:'+color+';"></div></div><span style="font-size:10px;color:#5B5B5B;">'+pct+'%</span></td></tr>';
    }).join('')+
    '<tr class="total-row"><td>Total</td><td>'+allInvoices.length+'</td><td></td></tr></tbody></table>';
  c.appendChild(s1);
  var s2=document.createElement('div');s2.className='report-section';
  var clientRows=Object.keys(profiles).map(function(key){
    var invs=profiles[key].invoices||[], name=clientNameOf(key)||'';
    var paid=invs.filter(function(i){return i.status==='paid';}).length;
    var open=invs.filter(function(i){return !i.status||i.status!=='paid';}).length;
    return {key:key,name:name,total:invs.length,paid:paid,open:open};
  }).sort(function(a,b){return b.total-a.total;});
  s2.innerHTML='<h3>Per-Client Invoice Breakdown</h3>'+
    (clientRows.length?'<table class="report-table"><thead><tr><th>Client</th><th>Total</th><th>Paid</th><th>Open</th></tr></thead><tbody>'+
    clientRows.map(function(r){
      return '<tr><td style="cursor:pointer;color:#55232C;" onclick="openClient(\''+escJsAttr(r.key)+'\')">'+esc(r.name)+'</td><td>'+r.total+'</td>'+
        '<td style="color:#166534;font-weight:600;">'+r.paid+'</td><td style="color:'+(r.open?'#92400E':'#767676')+';font-weight:600;">'+r.open+'</td></tr>';
    }).join('')+'</tbody></table>':'<div style="color:#5B5B5B;font-size:13px;">No client data yet.</div>');
  c.appendChild(s2);
  var byMonth={};
  allInvoices.forEach(function(r){var bp=r.inv.billingPeriod||'Unknown';byMonth[bp]=(byMonth[bp]||0)+1;});
  var months=Object.keys(byMonth).sort(function(a,b){
    var pa=a.split('/'),pb=b.split('/');
    if(pa.length<2||pb.length<2)return 0;
    return (parseInt(pb[1])*12+parseInt(pb[0]))-(parseInt(pa[1])*12+parseInt(pa[0]));
  }).slice(0,12);
  var s3=document.createElement('div');s3.className='report-section';
  var maxV=months.reduce(function(m,k){return Math.max(m,byMonth[k]);},1);
  s3.innerHTML='<h3>Monthly Invoice Volume <span style="font-size:11px;font-weight:normal;color:#5B5B5B;">(last 12 months)</span></h3>'+
    (months.length?'<table class="report-table"><thead><tr><th>Period</th><th>Count</th><th>Visual</th></tr></thead><tbody>'+
    months.map(function(m){
      var n=byMonth[m],pct=Math.round(n/maxV*100);
      return '<tr><td style="font-weight:500;">'+esc(m)+'</td><td>'+n+'</td>'+
        '<td style="width:200px;"><div class="report-bar"><div class="report-bar-fill" style="width:'+pct+'%;"></div></div></td></tr>';
    }).join('')+'</tbody></table>':'<div style="color:#5B5B5B;font-size:13px;">No invoices yet.</div>');
  c.appendChild(s3);
  var s4=document.createElement('div');s4.className='report-section';
  var allPeriods=Object.keys(byMonth).sort(function(a,b){
    var pa=a.split('/'),pb=b.split('/');
    if(pa.length<2||pb.length<2)return 0;
    return (parseInt(pb[1])*12+parseInt(pb[0]))-(parseInt(pa[1])*12+parseInt(pa[0]));
  });
  var allClients=Object.keys(profiles);
  // Default check period: most recent period that has at least 1 invoice, or current month
  var d=new Date();
  var defaultPeriod=String(d.getMonth()+1).padStart(2,'0')+'/'+d.getFullYear();
  if(allPeriods.length)defaultPeriod=allPeriods[0];
  var periodOpts=allPeriods.slice(0,12).map(function(p){return '<option value="'+esc(p)+'"'+(p===defaultPeriod?' selected':'')+'>'+esc(p)+'</option>';}).join('');
  // Also allow typing a period
  var missingNow=allClients.filter(function(name){
    if(!clientDueForInvoice(profiles[name],defaultPeriod))return false;   // #10: only clients actually due (start date on/before the period; excludes carriers/inactive)
    return !((profiles[name].invoices)||[]).some(function(i){return i&&_samePeriod(i.billingPeriod,defaultPeriod);});
  });
  s4.innerHTML='<h3>Clients Missing Invoice for Month</h3>'+
    '<div style="display:flex;align-items:center;gap:10px;margin-bottom:12px;flex-wrap:wrap;">'+
      '<label style="font-size:12px;color:#5B5B5B;" for="missingPeriodSelect">Check period:</label>'+
      '<select id="missingPeriodSelect" onchange="updateMissingReport()" style="padding:5px 10px;border:1px solid #C8C8C8;border-radius:5px;font-size:12px;font-family:inherit;">'+periodOpts+'</select>'+
      '<input id="missingPeriodCustom" placeholder="or type MM/YYYY" maxlength="7" style="padding:5px 10px;border:1px solid #C8C8C8;border-radius:5px;font-size:12px;font-family:inherit;width:120px;" onblur="updateMissingReport(true)" onkeydown="if(event.key===\'Enter\')updateMissingReport(true)">'+
    '</div>'+
    '<div id="missingReportList"></div>';
  c.appendChild(s4);
  updateMissingReport();
}
function updateMissingReport(useCustom){
  var profiles=getClients(),allClients=Object.keys(profiles).sort(_byClientName);   // by key: namesakes listed apart
  var period=useCustom?document.getElementById('missingPeriodCustom').value.trim():document.getElementById('missingPeriodSelect').value;
  if(!period||period.length<7)return;
  var missing=allClients.filter(function(name){
    if(!clientDueForInvoice(profiles[name],period))return false;   // start date, carrier AND status (see clientDueForInvoice)
    return !((profiles[name].invoices)||[]).some(function(i){return i&&_samePeriod(i.billingPeriod,period);});
  });
  var list=document.getElementById('missingReportList');if(!list)return;
  if(!missing.length){list.innerHTML='<div style="color:#166534;font-size:13px;font-weight:600;">✓ All clients have an invoice for '+esc(period)+'</div>';return;}
  list.innerHTML='<div style="font-size:12px;color:#92400E;font-weight:600;margin-bottom:8px;">'+missing.length+' client'+(missing.length>1?'s':'')+' missing invoice for '+esc(period)+':</div>'+
    missing.map(function(key){
      var name=clientNameOf(key)||'', k=escJsAttr(key);
      return '<div style="display:flex;align-items:center;gap:10px;padding:6px 0;border-bottom:1px solid #F3F3F3;">'+
        '<span style="cursor:pointer;color:#55232C;font-size:13px;" onclick="openClient(\''+k+'\')">'+esc(name)+'</span>'+
        '<button class="btn btn-primary btn-sm" style="font-size:11px;" onclick="_setActiveClient(_recOf(\''+k+'\')?\''+k+'\':null);navInvoice()">+ Create Invoice</button>'+
      '</div>';
    }).join('');
}
// HIPAA §164.528: a bulk extract of client data is a disclosure and needs a record.
function _logBulkExport(what, count, noun){
  noun=noun||'client';
  try{
    logActivity('export', what+' downloaded ('+count+' '+noun+(count===1?'':'s')+') by '+currentUserEmail());
  }catch(e){ console.error('export audit failed', e); }
}
function exportReportExcel(){
  var profiles=getClients(),rows=[['Client','Medicaid ID','Billing Period','Status','Saved At','Note']];
  Object.keys(profiles).sort(_byClientName).forEach(function(key){
    (profiles[key].invoices||[]).forEach(function(inv){
      rows.push([clientNameOf(key),profiles[key].medicaidId||'',inv.billingPeriod||'',inv.status||'draft',inv.savedAt||'',inv.invoiceNote||'']);
    });
  });
  var ws=XLSX.utils.aoa_to_sheet(rows);
  var wb=XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb,ws,'Invoices');
  _logBulkExport('Invoice report spreadsheet', Math.max(0,((rows&&rows.length)||0)-1), 'invoice');
  XLSX.writeFile(wb,'liberty_invoices_'+_localYmd()+'.xlsx');
}

//  PROFILES (memory store + Azure SQL)
// S8: SSN lives in memory only (by key), never in a store, and is refilled from the API on load.
// Windows opened this session that display PHI, tracked so the idle/sign-out wipe can close them.
var _phiWindows = [];
// ALWAYS open a PHI document through here, never window.open, so sign-out and the idle timeout close it.
// Limit: closing a tab doesn't revoke a SAS URL already handed out or reach a downloaded file.
function _openPhiWindow(url, target){
  var w = null;
  try { w = window.open(url, target || '_blank'); } catch (e) { console.error('window.open failed', e); }
  try { if (w) _phiWindows.push(w); } catch (e) {}
  return w;
}
// Clients are stored by a fixed key: 'c<id>' once on the server, 'n<random>' before. A rename touches
// only the name; a name finds a client only when one client has it. see DECISIONS.md#name-view-retired
// _ssnMem/_clientSyncedMem: memory-only overlays by key (the SSN never goes into the store).
var _ssnMem = Object.create(null);
var _clientSyncedMem = Object.create(null);
var _clientCacheOk=null;   // collapses repeated reads within one synchronous pass; cleared on the next microtask
function _readClientStore(){ try{ return JSON.parse(_store.getItem('lhca_clients')||'{}')||{}; }catch(e){ return {}; } }
function _newClientKey(prof){ return (prof&&prof._dbId)?'c'+prof._dbId:'n'+Date.now().toString(36)+Math.random().toString(36).slice(2,8); }
// The store key of the one client with this name, or null: no client has it, or more than one does.
function _clientKeyFor(name){
  if(name==null)return null;
  var c=getClients(), hit=null;
  for(var k in c){ if(clientNameOf(k)===name){ if(hit)return null; hit=k; } }
  return hit;
}
// True when any client has this name.
function _nameHeld(name){ var c=getClients(); for(var k in c){ if(clientNameOf(k)===name)return true; } return false; }
function _clientKeyById(id){
  if(id===null||id===undefined||id==='')return null;
  var st=_readClientStore();
  for(var k in st){ if(st[k]&&String(st[k]._dbId)===String(id))return k; }
  return null;
}
// One build of the store per tick: every reader in that pass gets the same record objects.
var _clientsCache=null, _clientNamesCache=null;
// The name→id map (lhca_id_map) is retired: ids live on the records. A map left by an older version is
// folded in once, only for a name exactly one client has and only where that client has no id yet and
// no other client has the id, then removed. Returns true when a record changed.
function _foldLegacyIdMap(st){
  var raw=null; try{ raw=_store.getItem('lhca_id_map'); }catch(e){}
  if(raw==null)return false;
  var m={}; try{ m=JSON.parse(raw)||{}; }catch(e){}
  var byName={}, ids={}, changed=false;
  for(var k in st){ var r=st[k]; if(!r||typeof r!=='object')continue;
    var n=r._name||r.clientName||k; (byName[n]=byName[n]||[]).push(k); if(r._dbId!=null)ids[String(r._dbId)]=1; }
  Object.keys(m).forEach(function(n){
    var ks=byName[n], id=m[n];
    if(!ks||ks.length!==1||st[ks[0]]._dbId!=null||!/^\d+$/.test(String(id))||ids[String(id)])return;
    st[ks[0]]._dbId=Number(id); ids[String(id)]=1; changed=true;
  });
  try{ _store.removeItem('lhca_id_map'); }catch(e){}
  return changed;
}
// The stored _name of each record, for the store text it was read from. saveClients needs only these, so
// it skips re-reading the whole store (most of a save's cost with hundreds of clients).
var _storedNames=null, _storedNamesRaw=null;
function _storedNamesNow(){
  var raw=_store.getItem('lhca_clients');
  if(_storedNames&&raw===_storedNamesRaw)return _storedNames;
  var st=_readClientStore(), n={};
  for(var k in st){ if(st[k]&&typeof st[k]==='object')n[k]=st[k]._name; }
  _storedNames=n; _storedNamesRaw=raw;
  return n;
}
function _buildClientCaches(){
  var st=_readClientStore(), c={}, nm={}, raw={};
  if(_foldLegacyIdMap(st)) _store.setItem('lhca_clients',JSON.stringify(st));
  for(var key in st){
    var prof=st[key]; if(!prof||typeof prof!=='object')continue;
    raw[key]=prof._name;
    var name=prof._name||prof.clientName||key; delete prof._name;
    prof._key=key;
    if(_ssnMem[key]!==undefined) prof.ssn=_ssnMem[key];
    if(_clientSyncedMem[key]!==undefined) prof._clientSynced=_clientSyncedMem[key];
    c[key]=prof; nm[key]=name;
  }
  _clientsCache=c; _clientNamesCache=nm; _clientCacheOk=true;
  _storedNames=raw; _storedNamesRaw=_store.getItem('lhca_clients');
  Promise.resolve().then(function(){_clientCacheOk=null;});
}
// Clients by store key: every client, including any that share a name.
function getClients(){ if(!_clientCacheOk)_buildClientCaches(); return _clientsCache; }
// A client's current name, by store key.
// True when another client has the same name as this key's.
function _namesakes(key){ var n=clientNameOf(key), c=getClients(); return Object.keys(c).some(function(k){ return k!==key&&clientNameOf(k)===n; }); }
// Array.sort comparator for store keys, by client name.
function _byClientName(a,b){ return String(clientNameOf(a)||'').localeCompare(String(clientNameOf(b)||'')); }
function clientNameOf(key){ if(!_clientCacheOk)_buildClientCaches(); return Object.prototype.hasOwnProperty.call(_clientNamesCache,key)?_clientNamesCache[key]:null; }
// A record ready for the store: memory-only fields go to their overlays, the name goes in _name.
function _clientForStore(key,prof,name){
  if(prof.ssn) _ssnMem[key]=prof.ssn;
  if(prof._clientSynced!==undefined) _clientSyncedMem[key]=prof._clientSynced;
  var clone={}; for(var f in prof){ if(f!=='ssn'&&f!=='_clientSynced'&&f!=='_key'&&f!=='_name') clone[f]=prof[f]; }
  clone._name=name;
  try{ prof._key=key; }catch(e){}
  return clone;
}
function _writeClients(out){
  _clientCacheOk=null;
  // The open client follows its key: renamed here or elsewhere, the page moves to the new name. With no
  // key yet (an older path set only the name), it adopts the key of the one client with that name.
  if(typeof activeProfileName!=='undefined'&&activeProfileName){
    if(_activeKey){ if(out[_activeKey]) activeProfileName=out[_activeKey]._name; }
    else { var _hit=null, _n=0; for(var k in out){ if(out[k]&&out[k]._name===activeProfileName){ _hit=k; _n++; } } if(_n===1)_activeKey=_hit; }
  }
  // Memory overlays of clients no longer in the store go too.
  Object.keys(_ssnMem).forEach(function(k){ if(!out[k]) delete _ssnMem[k]; });
  Object.keys(_clientSyncedMem).forEach(function(k){ if(!out[k]) delete _clientSyncedMem[k]; });
  var txt=JSON.stringify(out);
  _store.setItem('lhca_clients',txt);
  var n={}; for(var k2 in out){ n[k2]=out[k2]._name; }
  _storedNames=n; _storedNamesRaw=_store.getItem('lhca_clients');
  return true;
}
// Takes the key-keyed view back. A record's name is its _name if set, else the stored one.
function saveClients(c){
  var old=_storedNamesNow(), out={};
  for(var key in c){
    var prof=c[key]; if(!prof||typeof prof!=='object')continue;
    var name=prof._name||old[key]||prof.clientName||key;
    out[key]=_clientForStore(key,prof,name);
  }
  return _writeClients(out);
}
var _activeKey=null;   // store key of the open client; activeProfileName is its current name
// The open client's record, by key. If code set only the name, take the key of the one client with that
// name; a key whose client was deleted elsewhere is never re-pointed (no turning into a namesake).
function _syncActiveKey(){
  if(!activeProfileName)return;
  if(_activeKey&&!getClients()[_activeKey])return;
  if(!_activeKey||clientNameOf(_activeKey)!==activeProfileName){ var k=_clientKeyFor(activeProfileName); if(k)_activeKey=k; }
}
function curClient(){
  if(!activeProfileName)return null;
  _syncActiveKey();
  // By key from every client: a twin hidden from the name view is still found.
  if(_activeKey){ var c=getClients(); return c[_activeKey]||null; }
  var k=_clientKeyFor(activeProfileName); return k?getClients()[k]:null;
}
// A client reference is a store key (c25, n…) or, from older callers, a name. These resolve one, so code
// that holds a key keeps the same person through a rename or a namesake.
function _recOf(ref){
  if(ref==null||ref==='')return null;
  var c=getClients(); if(Object.prototype.hasOwnProperty.call(c,ref))return c[ref];
  // A name: only the one client with it.
  var k=_clientKeyFor(ref); return k?c[k]:null;
}
function _nameOfRef(ref){
  if(ref==null||ref==='')return null;
  var c=getClients(); return Object.prototype.hasOwnProperty.call(c,ref)?clientNameOf(ref):ref;
}
// The open client, as a reference: its key once it has one.
function _curRef(){ if(!activeProfileName)return null; _syncActiveKey(); return _activeKey||activeProfileName; }
// True while `ref` (a key or a name) is the client on screen.
function _isCurClient(ref){
  if(ref==null||!activeProfileName)return false;
  if(_activeKey&&ref===_activeKey)return true;
  var r=_recOf(ref); return !!r&&r===curClient();
}
// Saves one client's record here and on the server, under its current name.
// Follow-ups to a client save (a reminder, a filed PDF, an audit line) run once the server has it, also when
// that takes a Retry. After a conflict they never run: that edit was not accepted.
var _afterSave={};
function _whenSaved(ref,pr,done,failed){
  return Promise.resolve(pr).then(done,function(e){
    if(!_isConflict(e))(_afterSave[ref]=_afterSave[ref]||[]).push(done);
    failed(e);
  });
}
function _saveClientRef(ref,quiet){
  var rec=_recOf(ref), name=_nameOfRef(ref); if(!rec)return Promise.resolve();
  saveClients(getClients());
  return saveProfileSP(name,rec,quiet);
}
// An audit entry for a client, carrying its id so it is found by id, not by the name.
// True when no other client has this client's (or this) name. Records that carry only a name (older
// tasks, history entries) are given to a client only while this holds.
function _nameIsUnique(ref){ var n=_nameOfRef(ref), c=getClients(), seen=0; for(var k in c){ if(clientNameOf(k)===n&&++seen>1)return false; } return true; }
// The client a task belongs to, as a store key: by id, else by a name only one client has.
function _taskKey(t){
  if(!t)return null;
  if(t.recordType==='client'&&/^\d+$/.test(String(t.recordId||'')))return _clientKeyById(t.recordId);
  return (t.client&&_nameIsUnique(t.client))?_clientKeyFor(t.client):null;
}
function _auditClientRef(ref,action){ var id=_clientIdFor(ref); addAuditEntry(_nameOfRef(ref),action,id||undefined); }
// A client reference that survives a rename: the store key (a name only for a client not stored yet).
function _clientRef(name){ if(name!=null&&Object.prototype.hasOwnProperty.call(getClients(),name))return name; return (name!=null&&_clientKeyFor(name))||name; }
// The current name for a _clientRef value; null when that client is gone.
function _nameNow(ref){
  if(ref==null)return null;
  if(Object.prototype.hasOwnProperty.call(getClients(),ref))return clientNameOf(ref);
  return _nameHeld(ref)?ref:null;
}
// Makes `name` the open client, key included, for code that opens the invoice page directly.
// A store key opens that exact client; a name (older callers) opens the one client with it.
function _setActiveClient(name){
  if(name!=null&&Object.prototype.hasOwnProperty.call(getClients(),name)){ _activeKey=name; activeProfileName=clientNameOf(name); return; }
  activeProfileName=name; _activeKey=_clientKeyFor(name); }
// Opens a client by store key (or, for older callers, by name).
function openClient(ref,tab){
  if(!_recOf(ref)){ if(typeof showToast==='function')showToast('That client is no longer in the list.',3000); return; }
  navDetail(ref,tab);
}
// Clients by database id, for code that has moved to ids.
function getClientById(id){ var k=_clientKeyById(id); return k?(getClients()[k]||null):null; }
// Perf: debounce the list filter inputs so typing doesn't re-parse the whole dataset and
// rebuild the entire table on every keystroke (~150ms after the last keystroke instead).
function _debounce(fn, ms){ var t; return function(){ var a=arguments, c=this; clearTimeout(t); t=setTimeout(function(){ fn.apply(c,a); }, ms||150); }; }
var filterClients     = _debounce(function(){ if(typeof renderClientTable==='function') renderClientTable(); }, 150);
var filterCaregivers  = _debounce(function(){ if(typeof renderCaregiverGrid==='function') renderCaregiverGrid(); }, 150);
var filterCaseworkers = _debounce(function(){ if(typeof renderCaseworkerList==='function') renderCaseworkerList(); }, 150);
var filterSupervisors = _debounce(function(){ if(typeof renderSupervisorList==='function') renderSupervisorList(); }, 150);
// F4: register each debounced note save so pagehide can FLUSH it before the PHI wipe erases the local
// copy. Best-effort on a hard close.
var _pendingNoteSaves = Object.create(null);
function _scheduleNoteSave(key, saveFn){
  var ex=_pendingNoteSaves[key]; if(ex) clearTimeout(ex._t);
  var entry={};
  entry._t=setTimeout(function(){ delete _pendingNoteSaves[key]; saveFn(); }, 600);
  entry.flush=function(){ clearTimeout(entry._t); delete _pendingNoteSaves[key]; saveFn(); };
  _pendingNoteSaves[key]=entry;
}
function _flushPendingNoteSaves(){ Object.keys(_pendingNoteSaves).forEach(function(k){ var e=_pendingNoteSaves[k]; if(e) e.flush(); }); }
// ── Password-protected FULL backups ── real SSNs and MI Login passwords, so encrypted in the browser:
// PBKDF2-SHA256 (600k) → AES-256-GCM. The password is never sent or stored; without it, no restore.
var _BACKUP_KDF_ITER=600000;
function _b64(buf){var b=new Uint8Array(buf),s='';for(var i=0;i<b.length;i++)s+=String.fromCharCode(b[i]);return btoa(s);}
function _unb64(str){var s=atob(str),b=new Uint8Array(s.length);for(var i=0;i<s.length;i++)b[i]=s.charCodeAt(i);return b;}
function _backupKey(password,salt,iter){
  var c=window.crypto.subtle;
  return c.importKey('raw',new TextEncoder().encode(password),'PBKDF2',false,['deriveKey']).then(function(base){
    return c.deriveKey({name:'PBKDF2',salt:salt,iterations:iter,hash:'SHA-256'},base,{name:'AES-GCM',length:256},false,['encrypt','decrypt']);
  });
}
function _encryptBackup(text,password){
  var salt=window.crypto.getRandomValues(new Uint8Array(16)), iv=window.crypto.getRandomValues(new Uint8Array(12));
  return _backupKey(password,salt,_BACKUP_KDF_ITER).then(function(key){
    return window.crypto.subtle.encrypt({name:'AES-GCM',iv:iv},key,new TextEncoder().encode(text));
  }).then(function(ct){
    return JSON.stringify({_lhcEncryptedBackup:1,kdf:'PBKDF2-SHA256',iter:_BACKUP_KDF_ITER,salt:_b64(salt),iv:_b64(iv),ct:_b64(ct)});
  });
}
function _isEncryptedBackup(obj){return !!(obj&&obj._lhcEncryptedBackup===1&&obj.ct&&obj.iv&&obj.salt);}
// A file's own round count is used only within sane bounds: a huge one would freeze the tab, a tiny one is
// not a file this app made.
function _backupIterOk(n){ return n===undefined||(Number.isInteger(n)&&n>=Math.min(100000,_BACKUP_KDF_ITER)&&n<=5000000); }
var _BACKUP_MAX_BYTES=100*1024*1024;
// Rejects with {wrongPassword:true} on a bad password (GCM tag mismatch).
function _decryptBackup(env,password){
  return _backupKey(password,_unb64(env.salt),env.iter||_BACKUP_KDF_ITER).then(function(key){
    return window.crypto.subtle.decrypt({name:'AES-GCM',iv:_unb64(env.iv)},key,_unb64(env.ct));
  }).then(function(pt){return new TextDecoder().decode(pt);},function(){var e=new Error('wrong password');e.wrongPassword=true;throw e;});
}
// Password dialog. confirm:true asks twice (creating a backup); otherwise once (restoring).
function _askBackupPassword(opts,cb){
  opts=opts||{};
  var old=document.getElementById('backupPwModal'); if(old)old.remove();
  var m=document.createElement('div'); m.className='modal-overlay open'; m.id='backupPwModal';
  m.innerHTML='<div class="modal-box" role="dialog" aria-modal="true" aria-labelledby="backupPwTitle">'+
    '<h3 id="backupPwTitle">'+esc(opts.title||'Backup password')+'</h3>'+
    '<p style="font-size:13px;color:#222;margin:8px 0;">'+esc(opts.message||'')+'</p>'+
    '<label for="backupPw1" style="font-size:12px;font-weight:600;">Password</label>'+
    '<input id="backupPw1" type="password" autocomplete="new-password" style="width:100%;padding:8px 10px;border:1px solid #C8C8C8;border-radius:5px;margin:4px 0 8px;box-sizing:border-box;">'+
    (opts.confirm?'<label for="backupPw2" style="font-size:12px;font-weight:600;">Type it again</label>'+
      '<input id="backupPw2" type="password" autocomplete="new-password" style="width:100%;padding:8px 10px;border:1px solid #C8C8C8;border-radius:5px;margin:4px 0 8px;box-sizing:border-box;">':'')+
    '<div id="backupPwErr" role="alert" style="color:#B42318;font-size:12px;min-height:16px;"></div>'+
    '<div class="modal-row" style="display:flex;gap:8px;justify-content:flex-end;margin-top:8px;">'+
      '<button class="btn btn-secondary" id="backupPwCancel">Cancel</button>'+
      '<button class="btn btn-primary" id="backupPwOk">'+esc(opts.okText||'OK')+'</button></div></div>';
  document.body.appendChild(m);
  var p1=m.querySelector('#backupPw1'), p2=m.querySelector('#backupPw2'), err=m.querySelector('#backupPwErr');
  function close(){m.remove();}
  function ok(){
    var a=p1.value, b=p2?p2.value:a;
    if(opts.confirm&&a.length<10){err.textContent='Use at least 10 characters.';return;}
    if(!a){err.textContent='Enter the password.';return;}
    if(a!==b){err.textContent='The two passwords don\u2019t match.';return;}
    close(); cb(a);
  }
  m.querySelector('#backupPwOk').addEventListener('click',ok);
  m.querySelector('#backupPwCancel').addEventListener('click',function(){close(); if(opts.onCancel)opts.onCancel();});
  [p1,p2].forEach(function(el){if(el)el.addEventListener('keydown',function(e){if(e.key==='Enter'){e.preventDefault();ok();}if(e.key==='Escape'){close();if(opts.onCancel)opts.onCancel();}});});
  setTimeout(function(){p1.focus();},30);
}
var _BACKUP_PW_MSG='This backup includes full SSNs and MI Login passwords, so it will be locked with a password. '+
  'You will need this password to restore it. It is not saved anywhere \u2014 if you lose it, this file cannot be restored.';
function exportProfiles(){
  var p=getClients();if(!Object.keys(p).length){showConfirm('No clients yet.',function(){},{title:'Nothing to Export',okText:'OK',danger:false});return;}
  // Ask whether to include plaintext SSN (default: masked)
  showConfirm(
    'Export client data as JSON for backup or transfer between devices.\n\n'+
    'By default, SSN is masked (last 4 digits only). Choose "Include Full SSN" if this backup will be used to restore data — only do this if you will store the file in a secure location (encrypted drive, OneDrive, etc).',
    function(){doExportProfiles(false);},
    {
      title:'Export Clients (JSON)',
      okText:'Export with Masked SSN',
      danger:false,
      extraText:'Include Full SSN',
      extraDanger:true,
      onExtra:function(){_askBackupPassword({title:'Lock this backup',message:_BACKUP_PW_MSG,confirm:true,okText:'Export'},function(pw){doExportProfiles(true,pw);});}
    }
  );
}
//  AUTOMATIC WEEKLY ONEDRIVE BACKUP
// Once per 7 days on first sign-in, to /Liberty Home Care Backups/. Keeps the 26 most recent.
var ONEDRIVE_BACKUP_RETENTION=26;          // keep 26 weekly backups (~6 months)
var ONEDRIVE_BACKUP_INTERVAL_DAYS=7;
function _msSinceLastBackup(){
  var last=localStorage.getItem('lhca_last_onedrive_backup');
  if(!last)return Infinity;
  return Date.now()-new Date(last).getTime();
}
async function maybeAutoBackupOneDrive(){
  if(!spToken)return; // not signed in yet
  if(!isInvoiceAdmin())return;   // the owner's backup, in the owner's OneDrive; no copies in staff drives
  if(window._onedriveAutoRunning)return;
  // Wait for DB sync to finish — empty localStorage right after sign-in is normal
  // until loadProfilesAPI completes. Poll up to 60 seconds.
  var waitedMs=0;
  while((window._dbSyncPending>0||!Object.keys(getClients()).length)&&waitedMs<60000){
    await new Promise(function(r){setTimeout(r,1000);});
    waitedMs+=1000;
  }
  // If still no clients after 60s, there genuinely is nothing to back up — skip silently
  if(!Object.keys(getClients()).length){
    console.log('[OneDrive backup] Skipped — no clients to back up.');
    return;
  }
  var failed=localStorage.getItem('lhca_onedrive_backup_failed')==='1';
  var ms=_msSinceLastBackup();
  var dueByTime=ms>=ONEDRIVE_BACKUP_INTERVAL_DAYS*24*60*60*1000;
  if(!dueByTime&&!failed)return;
  window._onedriveAutoRunning=true;
  try{
    await doBackupToOneDrive(false,/*silent=*/true);
    localStorage.setItem('lhca_last_onedrive_backup',new Date().toISOString());
    // Also on the server, so the owner sees a failed or overdue backup from any computer.
    _pushSettings({backup_last_ok:{at:new Date().toISOString()}}).catch(function(){});
    localStorage.removeItem('lhca_onedrive_backup_failed');
    localStorage.removeItem('lhca_onedrive_backup_failed_msg');
    await pruneOldOneDriveBackups();
    renderOneDriveBackupBanner('done');
  }catch(e){
    console.error('Auto-backup failed:',e);
    // Soft-skip "No clients yet" — it's not really a failure
    if(/no clients yet/i.test(e.message||'')){
      console.log('[OneDrive backup] No clients to back up — skipping silently.');
      window._onedriveAutoRunning=false;
      return;
    }
    localStorage.setItem('lhca_onedrive_backup_failed','1');
    localStorage.setItem('lhca_onedrive_backup_failed_msg',e.message||'unknown error');
    _pushSettings({backup_last_fail:{at:new Date().toISOString(),error:String(e.message||'unknown error').slice(0,200)}}).catch(function(){});
    renderOneDriveBackupBanner('failed');
  }finally{
    window._onedriveAutoRunning=false;
  }
}

// Show a small banner near the top of the page when auto-backup needs attention
function renderOneDriveBackupBanner(state){
  var existing=document.getElementById('odBackupBanner');
  // Only 'done' and 'failed' are ever passed (see the two call sites) — the old 'running' arm was
  // unreachable and did nothing beyond removing the banner.
  if(state==='done'){
    if(existing)existing.remove();
    showToast('☁ Weekly backup to OneDrive complete',3500);
    return;
  }
  if(state!=='failed')return;
  if(existing)return;
  var msg=localStorage.getItem('lhca_onedrive_backup_failed_msg')||'';
  var banner=document.createElement('div');
  banner.id='odBackupBanner';
  banner.style.cssText='position:fixed;top:0;left:0;right:0;z-index:9997;background:linear-gradient(90deg,#FFF4DB,#ffe9a8);color:#92400E;padding:8px 16px;border-bottom:1px solid #ffeaa7;box-shadow:0 2px 6px rgba(0,0,0,0.08);font-family:inherit;font-size:13px;display:flex;align-items:center;gap:12px;';
  banner.innerHTML='<span>⚠ Last weekly OneDrive backup failed'+(msg?': '+esc(msg.slice(0,80)):'')+'</span>'+
    '<button class="btn btn-primary btn-sm" onclick="retryOneDriveBackup()" style="margin-left:auto;">Retry Now</button>'+
    '<button class="btn btn-secondary btn-sm" onclick="document.getElementById(\'odBackupBanner\').remove();">Dismiss</button>';
  document.body.appendChild(banner);
}
async function retryOneDriveBackup(){
  var b=document.getElementById('odBackupBanner');if(b)b.remove();
  // Clear stale "no clients yet" failure (it's no longer a failure)
  var msg=(localStorage.getItem('lhca_onedrive_backup_failed_msg')||'');
  if(/no clients yet/i.test(msg)){
    localStorage.removeItem('lhca_onedrive_backup_failed');
    localStorage.removeItem('lhca_onedrive_backup_failed_msg');
  }
  await maybeAutoBackupOneDrive();
}

// Prune auto-backups beyond the retention count (newest N kept). Manual backups ('_manual') are kept
// forever.
async function pruneOldOneDriveBackups(){
  if(!spToken)return;
  try{
    var url='https://graph.microsoft.com/v1.0/me/drive/root:/Liberty Home Care Backups:/children?$select=id,name,lastModifiedDateTime&$orderby=lastModifiedDateTime desc&$top=200';
    var r=await fetch(url,{headers:{'Authorization':'Bearer '+spToken}});
    if(!r.ok)return;
    var data=await r.json();
    // Only auto-backup files (no '_manual' in the name) are eligible for prune
    var autoFiles=(data.value||[]).filter(function(f){
      return /^liberty_clients_\d{4}-\d{2}-\d{2}(_staging|_local)?_(masked|FULL)\.json$/.test(f.name);
    });
    // Retention is per environment: a run of staging backups must not evict production's history,
    // and pruning from production must not be the only thing that clears staging's.
    var _envOf=function(n){ var m=String(n).match(/^liberty_clients_\d{4}-\d{2}-\d{2}(_staging|_local)?_/); return (m&&m[1])||'_prod'; };
    autoFiles=autoFiles.filter(function(f){ return _envOf(f.name)===(_BACKUP_ENV_TAG||'_prod'); });
    if(autoFiles.length<=ONEDRIVE_BACKUP_RETENTION)return;
    var toDelete=autoFiles.slice(ONEDRIVE_BACKUP_RETENTION);
    for(var i=0;i<toDelete.length;i++){
      try{
        await fetch('https://graph.microsoft.com/v1.0/me/drive/items/'+toDelete[i].id,{method:'DELETE',headers:{'Authorization':'Bearer '+spToken}});
      }catch(e){console.warn('Failed to prune',toDelete[i].name,e);}
    }
    console.log('[OneDrive] Pruned '+toDelete.length+' old auto-backup'+(toDelete.length>1?'s':'')+', keeping '+ONEDRIVE_BACKUP_RETENTION+' newest. Manual backups are not affected.');
  }catch(e){console.warn('Prune failed:',e);}
}

// One-click backup straight to user's OneDrive via Microsoft Graph.
// Asks whether to include full SSN, then uploads to /Liberty Home Care Backups/.
async function backupToOneDrive(){
  if(!spToken){
    showConfirm('Sign in with your Microsoft account to back up to OneDrive.',function(){signIn();},{title:'Sign In Required',okText:'Sign In',danger:false});
    return;
  }
  showConfirm(
    'Back up all client data to your OneDrive?\n\n'+
    'File goes to: OneDrive / Liberty Home Care Backups /\n\n'+
    'SSN is masked by default. Choose "Include Full SSN" if this backup needs to restore real SSNs (file stays on YOUR OneDrive — covered by your Microsoft BAA).',
    function(){doBackupToOneDrive(false);},
    {
      title:'Backup to OneDrive',
      okText:'Backup with Masked SSN',
      danger:false,
      extraText:'Include Full SSN',
      extraDanger:true,
      onExtra:function(){_askBackupPassword({title:'Lock this backup',message:_BACKUP_PW_MSG,confirm:true,okText:'Back up'},function(pw){doBackupToOneDrive(true,false,pw);});}
    }
  );
}

// A FULL backup fetches each caregiver's MI Login credential from the server (never in localStorage).
// Each read is audited, which is correct for a backup that captures credentials.
async function _fetchMiloginForBackup(){
  var out={}, cgs=getCaregivers();
  var ids=Object.keys(cgs).filter(function(id){
    var c=cgs[id]; return c && (c.miloginOnFile||c.miloginUsername||c.milogin_username);
  });
  var failed=[];
  for(var i=0;i<ids.length;i++){
    try{
      var r=await fetch(API_BASE+'/caregivers/'+encodeURIComponent(ids[i])+'/milogin',{headers:apiHeaders()});
      if(!r.ok){ failed.push(ids[i]); continue; }
      var d=await r.json();
      if(d&&typeof d.milogin_password==='string'&&d.milogin_password) out[ids[i]]=d.milogin_password;
      else if(cgs[ids[i]].miloginOnFile) failed.push(ids[i]);   // stored, but the server can't read it
    }catch(e){ failed.push(ids[i]); }
  }
  // Never let a partial read pass as complete — a backup you believe holds the credentials but
  // doesn't is worse than one you know doesn't.
  return { creds:out, failed:failed, expected:Object.keys(out).length+failed.length };
}
// Caregiver SSNs aren't in the roster or localStorage (only ones revealed this session are in memory), so
// fetch them explicitly for a FULL backup, as the MI Login credential is.
async function _fetchSsnForBackup(){
  var out={}, cgs=getCaregivers();
  // Anyone who HAS a stored SSN: last4 present (the roster's proof one exists), or a full value
  // already in memory. A caregiver with neither has nothing to back up.
  var ids=Object.keys(cgs).filter(function(id){
    var c=cgs[id]; return c && (c.ssnLast4 || c.ssn_last4 || c.ssnOnFile || c.ssn);
  });
  var failed=[];
  for(var i=0;i<ids.length;i++){
    var id=ids[i];
    try{
      var r=await fetch(API_BASE+'/caregivers/'+encodeURIComponent(id)+'/ssn',{headers:apiHeaders()});
      if(!r.ok){ failed.push(id); continue; }
      var d=await r.json();
      if(d&&typeof d.ssn==='string'&&d.ssn) out[id]=d.ssn;
      else if(cgs[id]&&cgs[id].ssn) out[id]=cgs[id].ssn;   // server has none but memory does
      else failed.push(id);
    }catch(e){ failed.push(id); }
  }
  // Same rule as the credentials: a backup you BELIEVE holds the SSNs but doesn't is worse than
  // one you know doesn't. Report what could not be read.
  return { ssns:out, failed:failed, expected:ids.length };
}
async function doBackupToOneDrive(includeFullSSN,silent,password){
  // Never write real SSNs/credentials to a file without a password.
  if(includeFullSSN&&!password){ if(!silent)showAlert('A full backup must be locked with a password.'); return null; }
  var btn=document.getElementById('oneDriveBackupBtn');
  var oldText=btn?btn.textContent:'';
  if(btn&&!silent){btn.disabled=true;btn.textContent='Refreshing from DB…';}
  try{
    // Pull canonical state from the DB and wait for it before serializing: a backup reflects the source of
    // truth, not this device's cache.
    var _stale=[];
    if(spToken && typeof loadProfilesAPI==='function'){
      _stale=await _refreshForBackup();
      if(_stale.length){
        // An automatic backup never stores an out-of-date copy; it tries again next time.
        if(silent)throw new Error('could not load the latest '+_stale.join(', ')+' from the database');
        if(!(await _askStaleBackup(_stale)))return null;
      }
    } else {
      _stale=['everything (not signed in)'];
    }
    if(btn&&!silent){btn.textContent='Uploading…';}
    // Build the backup payload (same logic as JSON export)
    var p=getClients();
    if(!Object.keys(p).length){throw new Error('No clients yet.');}
    var sec=includeFullSSN?await _backupSecrets():null;
    var payload=_buildBackupPayload(includeFullSSN,sec&&sec.creds,sec&&sec.ssns,sec&&sec.clientSsns,{secrets:sec,stale:_stale});
    var _short=payload._incomplete||[];
    var content=JSON.stringify(payload);
    if(includeFullSSN)content=await _encryptBackup(content,password);
    var bytes=new Blob([content]).size;

    // Filename: auto-backups use date-only (eligible for retention prune),
    // manual backups include timestamp + 'manual' marker (kept forever).
    var ts=new Date().toISOString();
    var dateOnly=ts.slice(0,10);
    var manualMarker='';
    if(!silent){
      // HH-MM-SS for uniqueness across multiple manual saves on the same day
      var hms=ts.slice(11,19).replace(/:/g,'-');
      manualMarker='_'+hms+'_manual';
    }
    var fname='liberty_clients_'+dateOnly+_BACKUP_ENV_TAG+manualMarker+(includeFullSSN?'_FULL':'_masked')+(_short.length?'_INCOMPLETE':'')+'.json';
    var path='Liberty Home Care Backups/'+fname;
    var resp=await _oneDrivePut(path,content,bytes);
    if(!resp.ok){
      var errTxt=await resp.text();
      // 403 likely means we don't have Files.ReadWrite scope yet — prompt re-sign-in
      if(resp.status===403){throw new Error('Permission denied. Sign out and sign back in, then accept OneDrive permission when prompted.');}
      throw new Error('Upload failed ('+resp.status+'): '+errTxt.slice(0,200));
    }
    var info=await resp.json();
    aiTrack('OneDriveBackup',{file:fname,size:bytes,fullSSN:!!includeFullSSN,auto:!!silent});
    // After a successful manual backup, also prune old files
    if(!silent)pruneOldOneDriveBackups();
    if(!silent){
      showConfirm(
        'Manual backup uploaded to OneDrive — this file is kept forever.\n\n'+
        'File: '+fname+'\n'+
        'Folder: Liberty Home Care Backups\n'+
        'Size: '+(bytes/1024).toFixed(1)+' KB\n'+
        'Contains: '+_backupCounts(payload)+'\n'+
        _incompleteNote(_short)+
        (_stale.length?'\n⚠️ Possibly out of date: '+_stale.join(', ')+' could not be loaded from the database.\n':'')+
        (includeFullSSN?'\n🔒 Locked with your password. It holds full SSNs and MI Login passwords; you need the password to restore it.':'')+
        '\n\nClick Open to view in OneDrive, or OK to dismiss.',
        function(){if(info.webUrl)window.open(info.webUrl,'_blank');},
        {title:_short.length?'Backup is not complete':'Manual Backup Complete',okText:'Open in OneDrive',danger:false,extraText:'OK',onExtra:function(){}}
      );
    }
    return info;
  }catch(e){
    console.error('OneDrive backup failed:',e);
    if(!silent)showConfirm('Backup failed: '+e.message,function(){},{title:'Backup Failed',okText:'OK',danger:false});
    throw e;
  }finally{
    if(btn&&!silent){btn.disabled=false;btn.textContent=oldText||'☁ Backup to OneDrive';}
  }
}

// Reloads every dataset a backup contains; returns the names of those that did not load fresh.
async function _refreshForBackup(){
  var p0=_profilesLoadOk, c0=_cwLoadOk, o0=Object.assign({},_loadOk);
  await Promise.all([loadProfilesAPI(),loadCaregiversAPI(),loadCaseworkersAPI(),loadSupervisorsAPI(),loadTasksAPI(),loadSignaturesAPI(),loadClientNotesAPI()]
    .map(function(pr){return Promise.resolve(pr).catch(function(){});}));
  var out=[];
  if(_profilesLoadOk<=p0)out.push('clients and invoices');
  if(_cwLoadOk<=c0)out.push('caseworkers');
  var st=await apiRequest('GET','/settings');
  if(!st.ok||!st.data)out.push('settings'); else _databaseId=String(st.data.database_id||'');
  [['caregivers','caregivers'],['supervisors','supervisors'],['tasks','tasks'],['signatures','signatures'],['notes','client notes']].forEach(function(x){
    if(_loadOk[x[0]]<=o0[x[0]])out.push(x[1]);
  });
  return out;
}
function _backupCounts(pl){
  var inv=0,nt=0; Object.keys(pl.clients||{}).forEach(function(n){var c=pl.clients[n]||{};inv+=(c.invoices||[]).length;nt+=(c.notesLog||[]).length;});
  return Object.keys(pl.clients||{}).length+' clients, '+inv+' invoices, '+nt+' dated notes, '+Object.keys(pl.caregivers||{}).length+' caregivers, '+
    (pl.caseworkers||[]).length+' caseworkers, '+(pl.tasks||[]).length+' tasks';
}
// Graph's simple upload stops at 4 MB; larger files go through an upload session in 3.2 MB pieces.
async function _oneDrivePut(path,content,bytes){
  var base='https://graph.microsoft.com/v1.0/me/drive/root:/'+encodeURIComponent(path).replace(/%2F/g,'/');
  if(bytes<=4*1024*1024){
    return fetch(base+':/content',{method:'PUT',headers:{'Authorization':'Bearer '+spToken,'Content-Type':'application/json'},body:content});
  }
  var sess=await fetch(base+':/createUploadSession',{method:'POST',headers:{'Authorization':'Bearer '+spToken,'Content-Type':'application/json'},
    body:JSON.stringify({item:{'@microsoft.graph.conflictBehavior':'replace'}})});
  if(!sess.ok)return sess;
  var up=(await sess.json()).uploadUrl, data=new TextEncoder().encode(content), CH=10*320*1024, last=null;
  for(var off=0;off<data.length;off+=CH){
    var end=Math.min(off+CH,data.length);
    last=await fetch(up,{method:'PUT',headers:{'Content-Range':'bytes '+off+'-'+(end-1)+'/'+data.length},body:data.slice(off,end)});
    if(!last.ok&&last.status!==202)return last;
  }
  return last;
}
// Strip the dirty-tracking baseline from anything leaving the app: _clientSig embeds the raw SSN, so
// masking prof.ssn alone isn't enough.
function _stripInternalPHI(copy){
  Object.keys(copy).forEach(function(name){ if(copy[name]){ delete copy[name]._clientSynced; delete copy[name]._base; delete copy[name]._key; } });
  return copy;
}
// Every client by store key, each carrying its name, so a same-name pair stays two clients in the file.
// A restore tells this from an older name-keyed file by _clientsKeyedBy. see DECISIONS.md#backup-by-key
function _backupClients(){
  var c=getClients(), out={};
  Object.keys(c).forEach(function(k){ var r=JSON.parse(JSON.stringify(c[k])); r._name=clientNameOf(k);
    var nl=_notesFor(k); if(nl.length) r.notesLog=nl.map(function(n){ return {id:n.id,body:n.body,author:n.author,created_at:n.created_at,source:n.source||null}; });
    out[k]=r; });
  return _stripInternalPHI(out);
}
function _maskSsnValue(v){
  var digits=String(v||'').replace(/\D/g,'');
  return digits.length>=4?'***-**-'+digits.slice(-4):'***-**-****';
}
// The whole backup payload, built in one testable place. Everything that leaves this device for
// OneDrive goes through here, so the SSN rules are enforced once and can be pinned by a test.
// Used for the OneDrive backup and the downloaded one alike. info: {secrets: _backupSecrets(), stale: [...]}
function _buildBackupPayload(includeFullSSN,miloginByCgId,ssnByCgId,ssnByClient,info){
  var copy=_backupClients();
  Object.keys(copy).forEach(function(k){
    var prof=copy[k]; if(!prof)return;
    // FULL backup only: the SSN fetched for it, since client lists carry only the last 4.
    if(includeFullSSN && ssnByClient && ssnByClient[k]) prof.ssn=ssnByClient[k];
    if(!includeFullSSN) _maskClientSsn(prof);
  });
  // Mask caregivers too: getCaregivers() re-attaches SSNs from memory. Never ship the MI Login password.
  var cgCopy=JSON.parse(JSON.stringify(getCaregivers()));
  Object.keys(cgCopy).forEach(function(id){
    var c=cgCopy[id]; if(!c)return;
    delete c.miloginPassword; delete c.milogin_password;
    // FULL backup only: include the credential so the file can rebuild a wiped device. The backend keeps the
    // stored value when it's empty, so this round-trips.
    if(includeFullSSN && miloginByCgId && miloginByCgId[id]) c.miloginPassword=miloginByCgId[id];
    // FULL backup only: the SSN fetched for this backup; getCaregivers() only has ones touched this session.
    if(includeFullSSN && ssnByCgId && ssnByCgId[id]) c.ssn=ssnByCgId[id];
    if(!includeFullSSN && c.ssn) c.ssn=_maskSsnValue(c.ssn);
  });
  info=info||{};
  var count={clients:Object.keys(copy).length,invoices:0,notes:0,caregivers:Object.keys(cgCopy).length,
    caseworkers:getCaseworkers().length,supervisors:Object.keys(getSupervisors()).length,signatures:getSigs().length,tasks:getTodos().length};
  Object.keys(copy).forEach(function(k){ count.invoices+=(copy[k].invoices||[]).length; count.notes+=(copy[k].notesLog||[]).length; });
  var sec=info.secrets||{}, out={
    _exportedAt:new Date().toISOString(),
    _exportedBy:currentUserEmail(),   // window.signedInEmail was never assigned — every backup said "unknown"
    _includesFullSSN:!!includeFullSSN,
    _appVersion:'liberty-homecare-v13',
    // The database these client ids belong to. A restore uses them only against the same one.
    _databaseId:_databaseId||undefined,
    _apiBase:API_BASE,
    _clientsKeyedBy:'store',
    // What the file should hold, so a short one shows itself. Counts only.
    _manifest:Object.assign(count,sec.manifest||{}),
    caregivers:cgCopy,
    caseworkers:getCaseworkers(),
    // Supervisors were in NO backup and no restore branch — a wiped device lost every supervisor
    // record permanently, while the dialog still reported a successful restore.
    supervisors:getSupervisors(),
    signatures:getSigs(),
    // Tasks were in no backup. Restore does not push them back (they are recreated by hand or by the
    // automatic-task rules); they are kept so nothing is lost for good.
    tasks:getTodos(),
    clients:copy
  };
  if(sec.missing&&sec.missing.length)out._incomplete=sec.missing;
  if(info.stale&&info.stale.length)out._possiblyOutOfDate=info.stale;
  return out;
}
function _incompleteNote(list){
  return list&&list.length?'\n\u26a0\ufe0f Could not read '+list.join(' and ')+'. The file is marked INCOMPLETE and can\u2019t fully rebuild a lost database, so make another one.\n':'';
}
async function doExportProfiles(includeFullSSN,password){
  if(includeFullSSN&&!password){showAlert('A full backup must be locked with a password.');return;}
  showToast('Getting the latest from the database\u2026',3000);
  var stale=await _refreshForBackup();
  if(stale.length&&!(await _askStaleBackup(stale)))return;
  // Recorded before the SSN reads start, so even an export that fails partway is in the log.
  _logRosterExport(includeFullSSN);
  return _doExportProfiles(includeFullSSN,includeFullSSN?await _backupSecrets():null,password,stale);
}
function _logRosterExport(includeFullSSN){
  // HIPAA §164.528: a bulk extract of the roster is a disclosure. It used to leave no record at all.
  try{
    var names=Object.keys(getClients());   // store keys
    logActivity('export',(includeFullSSN?'FULL-SSN':'Masked')+' client export downloaded ('+names.length+' clients) by '+currentUserEmail());
    if(includeFullSSN&&typeof addAuditEntry==='function')
      names.forEach(function(k){ _auditClientRef(k,'Included in a FULL-SSN roster export'); });
  }catch(e){ console.error('export audit failed',e); }
}
function _doExportProfiles(includeFullSSN,sec,password,stale){
  if(includeFullSSN&&!password){ showAlert('A full backup must be locked with a password.'); return Promise.resolve(); }
  var pl=_buildBackupPayload(includeFullSSN,sec&&sec.creds,sec&&sec.ssns,sec&&sec.clientSsns,{secrets:sec,stale:stale}), short=pl._incomplete||[];
  var fname='liberty_clients_'+_localYmd()+_BACKUP_ENV_TAG+(includeFullSSN?'_FULL':'_masked')+(short.length?'_INCOMPLETE':'')+'.json';
  function save(text){
    var b=new Blob([text],{type:'application/json'}),u=URL.createObjectURL(b);
    var a=document.createElement('a');a.href=u;a.download=fname;a.click();URL.revokeObjectURL(u);
  }
  if(!includeFullSSN){ save(JSON.stringify(pl,null,2)); return Promise.resolve(); }
  return _encryptBackup(JSON.stringify(pl),password).then(function(text){
    save(text);
    showConfirm('Password-locked backup downloaded.\n\nFile: '+fname+'\nContains: '+_backupCounts(pl)+'\n'+_incompleteNote(short)+
      '\nYou need the password to restore it. Still store it somewhere safe and do not email or share it.',function(){},
      {title:short.length?'Backup is not complete':'Backup Locked',okText:'OK',danger:false});
  });
}

// Export all client+invoice data as multi-sheet Excel workbook
function exportClientsXLSX(){
  if(!window.XLSX){showAlert('Excel library not loaded — please reload the page.');return;}
  var profiles=getClients();   // every client by key: a same-name pair is two rows
  var caregivers=getCaregivers();
  var caseworkers=getCaseworkers();
  if(!Object.keys(profiles).length){showAlert('No clients yet.');return;}

  // Sheet 1: Clients
  // Mask SSN to last 4 digits (PII safety in exports)
  function maskSSN(ssn){
    if(!ssn)return '';
    var digits=String(ssn).replace(/\D/g,'');
    if(digits.length<4)return '***-**-****';
    return '***-**-'+digits.slice(-4);
  }
  var clientsRows=Object.keys(profiles).sort(_byClientName).map(function(key){
    var p=profiles[key], name=clientNameOf(key)||'';
    var cg=caregivers[p.caregiverId]||{};
    var cw=_clientCaseworker(p,caseworkers)||{};
    return {
      'Client Name':name,
      'First Name':p.firstName||'','Last Name':p.lastName||'','Middle':p.middleName||'','Nickname':p.nickname||'',
      'Preferred Language':p.preferredLanguage||'',
      'Medicaid ID':p.medicaidId||'',
      'Status':clientStatusLabel(p.clientStatus||'active'),   // was p.status — never set, so every row exported as "active"
      'Hourly Pay Rate':p.hourlyRate||'',
      "Driver's License":p.driversLicense||'',
      'SSN (masked)':(p.ssn?maskSSN(p.ssn):(p.ssnLast4?'***-**-'+p.ssnLast4:'')),
      'Service Start':p.startDate||'',
      'Live-In':p.liveIn?'Yes':'',
      'Street':p.street||'','City':p.city||'','State':p.state||'','Zip':p.zip||'','County':p.county||'',
      'Caregiver':cg.name||'',
      'Caseworker':cw.name||'',
      'Caseworker Email':cw.email||'',
      'Bill To (Agency)':cw.agency||cw.county||'',
      'Invoice Count':(p.invoices||[]).length,
      'Notes':_notesExportText(key,p)
    };
  });
  // Sheet 2: Invoices (one row per invoice)
  var invoicesRows=[];
  Object.keys(profiles).sort(_byClientName).forEach(function(key){
    var p=profiles[key], name=clientNameOf(key)||'';
    (p.invoices||[]).forEach(function(inv){
      invoicesRows.push({
        'Client Name':name,
        'Medicaid ID':p.medicaidId||'',
        'Billing Period':inv.billingPeriod||'',
        'Status':inv.status||'draft',
        'Saved At':inv.savedAt||'',
        // The GRAND total when the invoice carries one: svcHH alone omits complex care, so a
        // complex-care invoice exported fewer hours than it billed.
        'Hours (HH.MM)':(function(d){
          var hh=(d&&d.grandHH)||(d&&d.svcHH)||'', mm=(d&&d.grandHH)?(d.grandMM||''):((d&&d.svcMM)||'');
          return hh===''?'':(hh+'.'+_padMin(mm));
        })(inv.data),
        // The configured rate, not a hardcoded one — every reprint path falls back to stateRate().
        // Hardcoding 27.00 meant that after a rate change the spreadsheet and the PDF disagreed.
        'Hourly Rate':(inv.data&&inv.data.hourlyRate)||stateRate(),
        'Caseworker':p.worker||'',
        'Note':inv.invoiceNote||''
      });
    });
  });
  // Sheet 3: Caregivers (SSN masked to last 4)
  var caregiversRows=Object.keys(caregivers).map(function(id){
    var c=caregivers[id];
    return {'ID':id,'Name':c.name||'','First':c.firstName||'','Last':c.lastName||'','Status':c.status||'','Role':c.emptype||'','Phone':c.phone||'','Email':c.email||'',"Driver's License":c.driversLicense||'','SSN (masked)':(c.ssn?maskSSN(c.ssn):(c.ssnLast4?'***-**-'+c.ssnLast4:'')),'Hire Date':c.hireDate||'','Notes':(c.notes||'').slice(0,500)};
  });
  // Sheet 4: Caseworkers
  var caseworkersRows=caseworkers.map(function(c){
    return {'ID':c.id,'Name':c.name||'','Agency':c.agency||'','Phone':c.phone||'','Email':c.email||'','County':c.county||'','Notes':(c.notes||'').slice(0,500)};
  });

  var wb=XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb,XLSX.utils.json_to_sheet(clientsRows),'Clients');
  XLSX.utils.book_append_sheet(wb,XLSX.utils.json_to_sheet(invoicesRows),'Invoices');
  if(caregiversRows.length)XLSX.utils.book_append_sheet(wb,XLSX.utils.json_to_sheet(caregiversRows),'Caregivers');
  if(caseworkersRows.length)XLSX.utils.book_append_sheet(wb,XLSX.utils.json_to_sheet(caseworkersRows),'Caseworkers');
  _logBulkExport('Roster spreadsheet (clients, invoices, caregivers, caseworkers)', clientsRows.length);
  var fname='liberty_clients_'+_localYmd()+'.xlsx';
  XLSX.writeFile(wb,fname);
}

// Export each client as a folder with all their invoice PDFs — all packaged into one ZIP
async function exportClientsAsPDFFolders(){
  if(!window.JSZip){showAlert('JSZip library not loaded — please reload the page.');return;}
  var profiles=getClients();   // by key
  var clientNames=Object.keys(profiles).sort(_byClientName);
  if(!clientNames.length){showAlert('No clients yet.');return;}
  var clientsWithInvoices=clientNames.filter(function(n){return (profiles[n].invoices||[]).length>0;});
  if(!clientsWithInvoices.length){showAlert('No saved invoices to export.');return;}
  showConfirm(
    'Generate PDFs for '+clientsWithInvoices.length+' client'+(clientsWithInvoices.length>1?'s':'')+' and download as ZIP?\n\nThis may take a minute or two.',
    function(){_doExportClientsAsPDFFolders(clientsWithInvoices,profiles);},
    {title:'Export PDFs',okText:'Generate ZIP',danger:false}
  );
}
async function _doExportClientsAsPDFFolders(clientsWithInvoices,profiles){
  var btn=document.getElementById('exportPDFFoldersBtn');
  var oldText=btn?btn.textContent:'';
  if(btn){btn.disabled=true;btn.textContent='Preparing…';}

  // Stage invoice page for capture (must be active to render correctly)
  var savedActive=document.querySelector('.page.active')&&document.querySelector('.page.active').id;
  var invPage=document.getElementById('page-invoice');
  invPage.style.position='fixed';invPage.style.left='-9999px';invPage.style.top='0';invPage.style.zIndex='-1';
  invPage.classList.add('active');

  try{
    var zip=new JSZip();
    var totalInvoices=clientsWithInvoices.reduce(function(sum,n){return sum+(profiles[n].invoices||[]).length;},0);
    var done=0;
    for(var i=0;i<clientsWithInvoices.length;i++){
      var key=clientsWithInvoices[i], name=clientNameOf(key)||'';
      var prof=profiles[key];
      // Sanitize client name for folder safety; namesakes get their Medicaid ID so the folders stay apart.
      var folder=name.replace(/[\/\\:*?"<>|]/g,'_');
      if(_namesakes(key))folder+=' ('+String(prof.medicaidId||key).replace(/[\/\\:*?"<>|]/g,'_')+')';
      var clientFolder=zip.folder(folder);
      var invoices=(prof.invoices||[]).slice().sort(function(a,b){return (b.billingPeriod||'').localeCompare(a.billingPeriod||'');});
      for(var j=0;j<invoices.length;j++){
        var inv=invoices[j];
        if(btn)btn.textContent='Generating '+(++done)+' of '+totalInvoices+'…';
        try{
          var base64=await _captureInvoiceFor(key,inv,inv.billingPeriod||'');
          var bin=atob(base64);
          var bytes=new Uint8Array(bin.length);
          for(var k=0;k<bin.length;k++)bytes[k]=bin.charCodeAt(k);
          var pdfName=(inv.billingPeriod||'invoice').replace(/\//g,'_')+'.pdf';
          clientFolder.file(pdfName,bytes);
        }catch(e){console.error('PDF gen failed for period '+inv.billingPeriod,e);}
      }
    }
    if(btn)btn.textContent='Building ZIP…';
    var zipBlob=await zip.generateAsync({type:'blob',compression:'DEFLATE',compressionOptions:{level:6}});
    var url=URL.createObjectURL(zipBlob);
    _logBulkExport('Per-client invoice PDF folders (ZIP)', (clientsWithInvoices&&clientsWithInvoices.length)||0);
    var a=document.createElement('a');a.href=url;a.download='liberty_invoices_'+_localYmd()+'.zip';
    document.body.appendChild(a);a.click();document.body.removeChild(a);
    setTimeout(function(){URL.revokeObjectURL(url);},2000);
  }catch(e){showAlert('Export failed: '+e.message);console.error(e);}
  finally{
    invPage.classList.remove('active');
    invPage.style.position='';invPage.style.left='';invPage.style.top='';invPage.style.zIndex='';
    document.querySelectorAll('.page').forEach(function(el){el.classList.remove('active');});
    if(savedActive){var p=document.getElementById(savedActive);if(p)p.classList.add('active');}
    if(btn){btn.disabled=false;btn.textContent=oldText||'Export Clients + Invoices (PDFs)';}
  }
}
// Two shapes are importable: the JSON export ({name:{...}}) and the OneDrive backup
// ({clients:{...}, caregivers:{...}, ...}). Treating every top-level key as a client restored none.
function _strList(v){ return Array.isArray(v)?v.map(String):[]; }
function _parseBackupFile(raw){
  var imp=JSON.parse(raw);
  if(!imp||typeof imp!=='object')throw new Error('not an object');
  var wrapped=(imp.clients&&typeof imp.clients==='object'&&!Array.isArray(imp.clients));
  // Newer files key clients by store key with the name inside; older ones key them by name.
  var byStore=imp._clientsKeyedBy==='store';
  var nameOf=function(clients){ return function(k){ var r=clients[k]; return byStore?String((r&&(r._name||r.clientName))||k):k; }; };
  // Only objects can be records; anything else in the file is skipped.
  var objs=function(m){ var o={}; Object.keys(m||{}).forEach(function(k){ var v=m[k]; if(v&&typeof v==='object'&&!Array.isArray(v))o[k]=v; }); return o; };
  if(wrapped){
    imp.clients=objs(imp.clients);
    return { clients:imp.clients, keyedBy:byStore?'store':'name', nameOf:nameOf(imp.clients), caregivers:imp.caregivers||null, caseworkers:imp.caseworkers||null,
             supervisors:imp.supervisors||null,
             signatures:imp.signatures||null,
             meta:{ exportedAt:imp._exportedAt||'', exportedBy:imp._exportedBy||'', includesFullSSN:!!imp._includesFullSSN,
                    apiBase:imp._apiBase||'', databaseId:typeof imp._databaseId==='string'?imp._databaseId:'',
                    incomplete:_strList(imp._incomplete), outOfDate:_strList(imp._possiblyOutOfDate) } };
  }
  // Flat export. Drop any underscore-prefixed metadata defensively so it can never become a client.
  var clients={}; Object.keys(objs(imp)).forEach(function(k){ if(k.charAt(0)!=='_')clients[k]=imp[k]; });
  return { clients:clients, keyedBy:byStore?'store':'name', nameOf:nameOf(clients), caregivers:null, caseworkers:null, supervisors:null, signatures:null, meta:{} };
}
function importProfiles(ev){
  var file=ev.target.files[0];if(!file)return;
  var bad=function(msg){ ev.target.value=''; showConfirm(msg,function(){},{title:'Can\u2019t restore this file',okText:'OK',danger:false}); };
  if(file.size>_BACKUP_MAX_BYTES){ bad('This file is too large to be a backup from this app.'); return; }
  var r=new FileReader();r.onload=function(e){
    var raw0=e.target.result, env=null;
    try{ env=JSON.parse(raw0); }catch(x){}
    if(_isEncryptedBackup(env)&&!_backupIterOk(env.iter)){ bad('This locked file wasn\u2019t made by this app, so it can\u2019t be restored.'); return; }
    if(_isEncryptedBackup(env)){
      var tryPw=function(msg){
        _askBackupPassword({title:'Unlock backup',message:msg,okText:'Unlock',onCancel:function(){ev.target.value='';}},function(pw){
          _decryptBackup(env,pw).then(function(txt){_importProfilesRaw(txt,ev);},
            function(){tryPw('That password didn\u2019t unlock this file. Try again.');});
        });
      };
      tryPw('This backup is locked. Enter the password it was saved with.');
      return;
    }
    _importProfilesRaw(raw0,ev);
  };r.readAsText(file);
}
function _importProfilesRaw(raw,ev){
  try{
    var parsed=_parseBackupFile(raw), keys=Object.keys(parsed.clients), nameOf=parsed.nameOf||function(k){return k;}, meta=parsed.meta||{};
    if(!keys.length){showConfirm('No clients found in that file.',function(){},{title:'Nothing to Import',okText:'OK',danger:false});return;}
    var here={}; Object.keys(getClients()).forEach(function(k){ here[clientNameOf(k)]=1; });
    var conf=keys.map(nameOf).filter(function(n){return here[n];});
    var warn=_backupWarnings(meta);
    if(!conf.length&&!warn){ _runRestore(parsed); return; }
    showConfirm(warn+(conf.length?conf.length+' client'+(conf.length>1?'s are':' is')+' already here: '+conf.join(', ')+'.\n\n'+
      'Their current details and invoices are kept. The backup only fills in empty fields and missing notes and months, '+
      'so an old backup can never undo newer work. ':'')+'Clients not here yet are restored in full.\n\n'+
      'If the backup can\u2019t show that a client is the same person as one here with that name, you will be asked.',
      function(){ _runRestore(parsed); },{title:'Restore from backup',okText:'Restore'});
  }catch(err){showConfirm('Could not read that file. It may be corrupted or not a valid JSON export.',function(){},{title:'Import Failed',okText:'OK',danger:false});}
  finally{ if(ev&&ev.target)ev.target.value=''; }
}
function _backupWarnings(meta){
  return (meta.incomplete&&meta.incomplete.length?'\u26a0\ufe0f This backup is INCOMPLETE. It was made without '+meta.incomplete.join(' and ')+'.\n\n':'')+
    (meta.outOfDate&&meta.outOfDate.length?'\u26a0\ufe0f This backup may be out of date: '+meta.outOfDate.join(', ')+' could not be loaded when it was made.\n\n':'');
}
// Restores a parsed backup. Everything goes to the server, which adds what is missing and changes nothing that
// is here; nothing is written to this browser first. People before the records that point at them.
var _restoreRunning=false;
async function _runRestore(parsed){
  if(_restoreRunning){ showAlert('A restore is already running. Wait for it to finish.'); return; }
  _restoreRunning=true;
  try{ await _doRestore(parsed); }
  catch(e){ console.error('restore stopped',e); showAlert('The restore stopped: '+((e&&e.message)||e)+'. Import the same file again; records that were saved are left alone.',{title:'Import INCOMPLETE',danger:true}); }
  finally{ _restoreRunning=false; }
}
async function _doRestore(parsed){
  var imp=parsed.clients, keys=Object.keys(imp), nameOf=parsed.nameOf||function(k){return k;}, meta=parsed.meta||{};
  showToast('Checking what is already here\u2026',3000);
  var stale=await _refreshForBackup();
  if(stale.length){ showConfirm('Nothing was restored. The latest '+stale.join(', ')+' could not be loaded, so what is missing can\u2019t be told. Check your connection and import the file again.',
    function(){},{title:'Import Failed',okText:'OK',danger:false}); return; }
  var total=0, failed=[], added={caregivers:0,caseworkers:0,supervisors:0,signatures:0};
  var send=async function(kind,label,path,body){
    total++;
    var r=await apiRequest('POST',path,body);
    if(!r.ok){ failed.push(label); console.error('restore write failed ['+label+']:',r.error); }
    else if(!(r.data&&r.data.existing)) added[kind]++;   // someone may have added it meanwhile
  };
  var missing=function(o,have){ return o&&typeof o==='object'&&!Array.isArray(o)?Object.keys(o).filter(function(id){return o[id]&&!have[id];}):[]; };
  var roster=function(b){ return Object.assign(b,{only_if_missing:true}); };
  await Promise.all(missing(parsed.supervisors,getSupervisors()).map(function(id){ var x=parsed.supervisors[id];
    return send('supervisors','supervisor '+(x.name||id),'/supervisors',roster(Object.assign(_cwBody(x),{id:id}))); })
    .concat(missing(parsed.caregivers,getCaregivers()).map(function(id){
      var x=parsed.caregivers[id], b=_cgBody(id,x);
      // A masked backup's '***-**-1234' is not an SSN.
      if(!/^\d{3}-?\d{2}-?\d{4}$/.test(b.ssn)) delete b.ssn;
      if(!b.milogin_password) delete b.milogin_password;
      return send('caregivers','caregiver '+(x.name||id),'/caregivers',roster(b)); })));
  var cwHere={}; getCaseworkers().forEach(function(c){ if(c)cwHere[c.id]=1; });
  await Promise.all((Array.isArray(parsed.caseworkers)?parsed.caseworkers:[]).filter(function(c){return c&&c.id!=null&&!cwHere[c.id];})
    .map(function(c){ return send('caseworkers','caseworker '+(c.name||c.id),'/caseworkers',roster(_cwBody(c))); }));
  var sigHere={}; getSigs().forEach(function(x){ if(x)sigHere[x.id]=1; });
  await Promise.all((Array.isArray(parsed.signatures)?parsed.signatures:[]).filter(function(x){return x&&x.id&&!sigHere[x.id];})
    .map(function(x){ return send('signatures','signature '+(x.label||x.id),'/signatures',{id:x.id,label:x.label||'',data_url:x.data||x.data_url||''}); }));

  // Clients one at a time, in file order. A backup's ids count only in the database they came from; a file
  // from before Release 9.5 has only the address. see DECISIONS.md#restore-by-id
  var sameDb=meta.databaseId&&_databaseId?meta.databaseId===_databaseId:!!(meta.apiBase&&meta.apiBase===API_BASE);
  // One file, two records of one name: two people. What one record became is not offered to the next.
  var byStore=parsed.keyedBy==='store', used={}, asks=[], skipped=[], invSkipped=[], ssnSkipped=[], notes=0, clientsDone=0;
  var opts=function(k,more){
    var id=parseInt(imp[k]._dbId,10); id=id>0?id:null;
    return Object.assign({id:sameDb?id:null,databaseId:sameDb?meta.databaseId:'',restoreKey:meta.databaseId&&id?'bk_'+meta.databaseId+'_'+id:'',
      notIds:Object.keys(used).map(Number)},more);
  };
  var free=function(c){ return !used[c.id]; };
  var one=async function(k,more){
    try{
      var r=await restoreClientOnServer(nameOf(k),imp[k],opts(k,more));
      if(r.sameName) return r.sameName;
      if(byStore&&r.id)used[r.id]=1;
      clientsDone++;
      (r.invoicesSkipped||[]).forEach(function(x){ invSkipped.push(nameOf(k)+' '+x.period+' ('+(x.reason==='owner only'?'only the owner can restore a sent or paid invoice':x.reason)+')'); });
      if(r.ssnIncomplete)ssnSkipped.push(nameOf(k));
      // The server restores the notes with the client; one older than Release 9.5 doesn't.
      if(r.notesAdded===undefined) await _restoreClientNotes(r.id,imp[k]); else notes+=r.notesAdded;
    }catch(e){ console.error('restore failed ['+nameOf(k)+']:',e); failed.push('client '+nameOf(k)+(e&&e.message?' ('+e.message+')':'')); }
    return null;
  };
  showToast('Restoring '+(total+keys.length)+' records to the database\u2026',4000);
  for(var i=0;i<keys.length;i++){ total++; var c0=await one(keys[i]); if(c0)asks.push({key:keys[i],cands:c0}); }
  // Clients the server could not tell apart from one here: the owner decides, one at a time.
  for(var j=0;j<asks.length;j++){
    // An older server also lists clients this file already became: with none left, it is a separate person.
    var k=asks[j].key, cands=asks[j].cands.filter(free), same=null;
    for(var n=0;n<cands.length&&!same;n++) if(await _askSameRestore(nameOf(k),imp[k],cands[n]))same=cands[n];
    if(same) await one(k,{targetId:same.id});
    else if(!cands.length||await _askSeparateRestore(nameOf(k),imp[k])) await one(k,{createNew:true});
    else skipped.push(nameOf(k));
  }

  // Recorded last, with every failure in it, so the owner's dashboard shows an incomplete restore from any computer.
  _pushSettings({restore_last:{at:new Date().toISOString(),total:total,failed:failed.slice(0,50)}}).catch(function(){});
  loadProfilesAPI();   // show what the server now has, rosters and notes included
  var ok=total-failed.length-skipped.length, many=function(x,w){ return x?[x+' '+w+(x>1?'s':'')]:[]; };
  var extra=many(added.caregivers,'caregiver').concat(many(added.caseworkers,'caseworker'),many(added.supervisors,'supervisor'),many(added.signatures,'signature'),many(notes,'dated note'));
  var sum='Imported '+(clientsDone<keys.length?clientsDone+' of ':'')+keys.length+' client'+(keys.length>1?'s':'')+(extra.length?', plus '+extra.join(', '):'')+'.';
  if(meta.exportedAt) sum+='\n\nBackup taken '+new Date(meta.exportedAt).toLocaleString()+(meta.exportedBy?' by '+meta.exportedBy:'')+
    (meta.includesFullSSN?'':'\n\nNote: this backup was MASKED, so SSNs were not restored \u2014 they remain as stored on the server.');
  var w=_backupWarnings(meta); if(w)sum+='\n\n'+w.trim();
  if(!byStore) sum+='\n\nThis backup is from before clients with the same name were kept apart: if two clients shared a name then, only one of them is in this file.';
  if(invSkipped.length) sum+='\n\nInvoices left out:\n\u2022 '+invSkipped.join('\n\u2022 ');
  if(ssnSkipped.length) sum+='\n\nThe backup has an incomplete Social Security number for these clients, so it was not restored: '+ssnSkipped.join(', ')+'.';
  if(skipped.length) sum+='\n\nSkipped, as you chose: '+skipped.join(', ')+'.';
  if(!failed.length){
    logActivity('import','Restore complete — '+ok+' record(s) written to the database');
    showConfirm(sum+(ok?'\n\nAll '+ok+' record'+(ok===1?'':'s')+' confirmed saved to the database.':'\n\nNothing was written to the database.'),
      function(){},{title:'Import Complete',okText:'OK',danger:false});
    return;
  }
  // NEVER say "complete" when something did not land. Name the records so they can be re-tried.
  logActivity('import','Restore INCOMPLETE — '+ok+' saved, '+failed.length+' FAILED: '+failed.slice(0,20).join(', '));
  showConfirm(sum+'\n\n\u26a0 NOT FULLY RESTORED. '+ok+' record'+(ok===1?'':'s')+' reached the database, but '+failed.length+' FAILED:\n\n\u2022 '+failed.slice(0,15).join('\n\u2022 ')+
    (failed.length>15?('\n\u2026and '+(failed.length-15)+' more.'):'')+
    '\n\nThose records were not saved. Check your connection and import the same file again \u2014 records that already saved are left alone.',
    function(){},{title:'Import INCOMPLETE',okText:'OK',danger:true});
}
function esc(s){return String(s||'').replace(/&/g,'&amp;').replace(/"/g,'&quot;').replace(/'/g,'&#39;').replace(/</g,'&lt;').replace(/>/g,'&gt;');}
// Shared escaping (ENGINEERING-RULES.md #16): esc() for text and quoted attributes, escJsAttr() for a value
// inside an onclick string, cssToken() for a value used in a class name, safeImgSrc() for an image URL
// that came from stored data, safeUrl() for a link or frame URL (https, blob: or same-site only).
function cssToken(v){return String(v==null?'':v).toLowerCase().replace(/[^a-z0-9_-]/g,'');}
function safeUrl(v){v=String(v||'').trim();return /^(https:\/\/|blob:|#|\/(?!\/))/i.test(v)||/^http:\/\/(localhost|127\.0\.0\.1)[:\/]/i.test(v)?v:'#';}
function safeImgSrc(v){v=String(v||'');return /^data:image\/(png|jpe?g|gif|webp);base64,[A-Za-z0-9+\/=]+$/i.test(v)?v:'';}
// Escape a value inside a JS single-quoted string inside an HTML attribute (onclick="fn('<HERE>')").
// esc() alone is unsafe: the parser decodes &#39; before the JS runs. Backslash-escape FIRST, then
// HTML-escape. Use this for ALL data in on* handler arguments.
function escJsAttr(v){
  return esc(String(v==null?'':v)
    .replace(/\\/g,'\\\\')
    .replace(/'/g,"\\'")
    .replace(/[\r\n\u2028\u2029]/g,' '));
}

//  INVOICE FORM
function loadProfileIntoForm(prof){
  document.getElementById('clientName').value=prof.clientName||'';document.getElementById('clientName2').value=prof.clientName||'';
  document.getElementById('medicaidId').value=prof.medicaidId||'';
  // Bill To: use caseworker's county code (e.g. "50-MACOMB"); fall back to county name
  var cwRec=_clientCaseworker(prof)||{};
  document.getElementById('billTo').value=(cwRec.agency||cwRec.county||'');
  document.getElementById('worker').value=prof.worker||'';document.getElementById('worker2').value=prof.worker||'';
  // Invoice bills at the client's own rate (set from their DHS-1210 authorization or manually),
  // falling back to the Settings state rate. NOT the caregiver's pay rate.
  document.getElementById('hourlyRate').value=clientInvoiceRate(prof);
  document.getElementById('showComplex').checked=prof.hasComplex||false;toggleComplex();
  if(prof.tasks){applyStates(prof.tasks);lastLoadedStates=prof.tasks;}
}
function captureFullInvoice(){
  var f=['clientName','medicaidId','billTo','worker','billingPeriod','hourlyRate','svcHH','svcMM','cplxHH','cplxMM','p1HH','p1MM','grandHH','grandMM','dateSubmitted','sigDate1','sigDate2'],d={};
  f.forEach(function(id){var el=document.getElementById(id);if(el)d[id]=el.value;});
  d.hasComplex=document.getElementById('showComplex').checked;d.tasks=captureStates();
  // Which signature certified this invoice. Stored so a reprint or re-send replays the SAME one.
  var _s1=document.getElementById('sigArea1');
  d.sigId=(_s1&&_s1.getAttribute&&_s1.getAttribute('data-sig-id'))||'';
  return d;
}
function applyFullInvoice(data){
  // A signature belongs to the invoice it was placed on: clear the previous stamp when loading another
  // invoice, since the PDF and email read it from the DOM.
  resetSigArea(1); resetSigArea(2);
  // ...then replay the signature this invoice was certified with; only an explicitly stored sigId is
  // replayed. see DECISIONS.md#invoice-immutability
  try{
    if(data&&data.sigId&&typeof getSigs==='function'){
      var _sigs=getSigs()||[];
      var _sig=_sigs.find(function(x){return x&&String(x.id)===String(data.sigId);});
      if(_sig){
        stampSignatureData(1,_sig.data,_sig.id);
        if(data.hasComplex)stampSignatureData(2,_sig.data,_sig.id);
      } else {
        // Do NOT substitute another signature — the record says which one certified this invoice.
        console.warn('Invoice '+(data.billingPeriod||'')+' was certified with a signature that no longer exists; leaving it unsigned.');
      }
    }
  }catch(e){ console.warn('signature replay failed',e); }
  var f=['clientName','medicaidId','worker','billingPeriod','svcHH','svcMM','cplxHH','cplxMM','p1HH','p1MM','grandHH','grandMM','dateSubmitted','sigDate1','sigDate2'];
  f.forEach(function(id){var el=document.getElementById(id);if(el&&data[id]!==undefined)el.value=data[id];});
  // The rate SAVED on the invoice wins: an invoice is a certified record of what was billed. Fall back to
  // the current rate only when it has none.
  var profCur=(activeProfileName&&curClient())||{};
  var _hrEl=document.getElementById('hourlyRate');
  if(_hrEl)_hrEl.value=(data.hourlyRate!=null&&String(data.hourlyRate).trim()!=='')
    ? data.hourlyRate : clientInvoiceRate(profCur);
  // Bill To: the value SAVED on the invoice wins, like hourlyRate and the PDF/email path, so reassigning a
  // caseworker never rewrites historic invoices. The live caseworker is only a fallback.
  var cwApply=_clientCaseworker(profCur,null,data.worker||profCur.worker)||{};
  document.getElementById('billTo').value=(data.billTo||cwApply.agency||cwApply.county||'');
  document.getElementById('clientName2').value=data.clientName||'';document.getElementById('worker2').value=data.worker||'';document.getElementById('billingPeriod2').value=data.billingPeriod||'';
  var bp=data.billingPeriod||'',p=bp.split('/');rebuild(p.length===2&&p[1].length===4?daysIn(p[0],p[1]):31);
  if(data.tasks){applyStates(data.tasks);lastLoadedStates=data.tasks;}
  document.getElementById('showComplex').checked=data.hasComplex||false;toggleComplex();
}
// The month on the form as MM/YYYY (written back), or '' after saying what is wrong.
function _canonFormPeriod(){
  var el=document.getElementById('billingPeriod'), v=el.value.trim(), bp=_periodNorm(v);
  if(!bp){ showAlert(v?'“'+v+'” is not a billing month. Enter it as MM/YYYY.':'Enter a billing period first.'); return ''; }
  if(v!==bp){ el.value=bp; document.getElementById('billingPeriod2').value=bp; }
  return bp;
}
// The invoice the editor was filled from, as it was then (see _formOpen). Its contents only: sending it
// changes the status, and that is no one else's edit.
var _invForm=null;
function _invFormFrom(ref,inv){ _invForm=inv?{ref:ref,period:inv.billingPeriod||'',sig:_sigHash(JSON.stringify(inv.data||null))}:null; }
function _invFormStale(ref,inv){ return !!(_invForm&&inv&&_invForm.ref===ref&&_samePeriod(_invForm.period,inv.billingPeriod)&&_invForm.sig!==_sigHash(JSON.stringify(inv.data||null))); }
function saveInvoiceToClient(){
  if(!activeProfileName){showAlert('No client selected.');return;}
  var bp=_canonFormPeriod(); if(!bp)return;
  var rec=curClient();if(!rec)return;if(!rec.invoices)rec.invoices=[];
  var ex=rec.invoices.indexOf(_findInv(rec.invoices,bp));
  if(ex>=0){
    var existingStatus=rec.invoices[ex].status||'draft';
    if(existingStatus==='paid'){
      showAlert('Invoice '+bp+' is marked Paid and cannot be overwritten. Change the status to Draft first if you need to edit it.',{title:'Invoice Locked'});
      return;
    }
    var msg=existingStatus==='submitted'
      ? 'Invoice '+bp+' has already been submitted. Are you sure you want to overwrite it?'
      : 'Invoice for '+bp+' already exists. Overwrite?';
    // Don't pass `ex`/`existingStatus`: they were read before the dialog, which may stay open for minutes.
    // _doSaveInvoiceToClient re-finds the invoice by billing period when it writes.
    var forClient=_curRef();
    if(_invFormStale(forClient,rec.invoices[ex]))msg='Someone else changed the '+bp+' invoice after you opened it (saved '+(rec.invoices[ex].savedAt||'recently')+'). Overwriting replaces their changes.\n\nReopen the invoice to see them first, or overwrite anyway?';
    showConfirm(msg,function(){_doSaveInvoiceToClient(bp,forClient);},{title:'Overwrite Invoice',okText:'Overwrite'});
    return;
  }
  _doSaveInvoiceToClient(bp,_curRef());
}
// Writes the on-screen invoice under `bp`. Located by billing period HERE, not by an index taken
// before the dialog — a sync can replace the array meanwhile. see DECISIONS.md#current-record-across-async
function _doSaveInvoiceToClient(bp,ref){
  var forClient=_nameNow(ref), rec=_recOf(ref); if(!forClient||!rec){showAlert('That client is no longer in the list, so the invoice was not saved.');return;}
  aiTrack('InvoiceSaved',{client:forClient,period:bp});
  if(!rec.invoices)rec.invoices=[];
  var ex=rec.invoices.indexOf(_findInv(rec.invoices,bp));
  var existingStatus=(ex>=0)?(rec.invoices[ex].status||'draft'):null;
  // Re-assert the lock too — the row may have been marked Paid since the dialog opened.
  if(ex>=0&&existingStatus==='paid'){
    showAlert('Invoice '+bp+' is marked Paid and cannot be overwritten. Change the status to Draft first if you need to edit it.',{title:'Invoice Locked'});
    return;
  }
  if(ex>=0){
    var prevInv=rec.invoices[ex];
    rec.invoices[ex]=Object.assign({},prevInv,{
      billingPeriod:bp,
      savedAt:new Date().toLocaleString(),
      status:existingStatus,
      data:captureFullInvoice()
    });
    _auditClientRef(ref,'Invoice '+bp+' overwritten');
  } else {
    rec.invoices.unshift({billingPeriod:bp,savedAt:new Date().toLocaleString(),status:'draft',invoiceNote:'',data:captureFullInvoice()});
    _auditClientRef(ref,'Invoice '+bp+' created');
  }
  saveClients(getClients());var _invSave=saveProfileSP(forClient,rec);
  _invFormFrom(ref,_findInv(rec.invoices,bp));
  logActivity('invoice','Invoice '+bp+' saved for '+forClient);
  try{_store.removeItem('lhca_draft_'+forClient);}catch(e){}
  _savedWhenDone(document.getElementById('saveInvoiceBtn'),_invSave,'Save Invoice');
  document.getElementById('dupWarning').style.display='none';
  updateStats();
}
function clearInvoiceForm(){
  showConfirm('Clear the invoice form? Unsaved changes will be lost.',function(){
    ['clientName','medicaidId','billTo','worker','billingPeriod','billingPeriod2','hourlyRate','clientName2','worker2','svcHH','svcMM','cplxHH','cplxMM','p1HH','p1MM','grandHH','grandMM'].forEach(function(id){var e=document.getElementById(id);if(e)e.value='';});
    var bpp=document.getElementById('billingPeriodPicker');if(bpp)bpp.value='';
    var T=today();document.getElementById('dateSubmitted').value=T;document.getElementById('sigDate1').value=T;document.getElementById('sigDate2').value=T;
    document.getElementById('showComplex').checked=false;document.getElementById('complexSection').style.display='none';rebuild(31);resetSigArea(1);resetSigArea(2);lastLoadedStates=null;
    document.getElementById('dupWarning').style.display='none';
  },{title:'Clear Invoice Form',okText:'Clear'});
}

//  AUTOSAVE DRAFT
// Removed: nothing ever read the drafts back. The removeItem('lhca_draft_'+…) cleanups elsewhere purge
// legacy keys.

//  INVOICE TABLE HELPERS (unchanged from original)
function today(){var d=new Date();return String(d.getMonth()+1).padStart(2,'0')+'/'+String(d.getDate()).padStart(2,'0')+'/'+d.getFullYear();}
function daysIn(mm,yyyy){var m=parseInt(mm),y=parseInt(yyyy);if(isNaN(m)||isNaN(y)||m<1||m>12)return 31;return new Date(y,m,0).getDate();}
function buildRows(tbodyId,cols){
  var tb=document.getElementById(tbodyId);tb.innerHTML='';
  var isSvc=(tbodyId==='svcBody');
  var hospIdx=isSvc?(cols-1):-1; // Hospital column is the LAST column in SVC table
  for(var d=1;d<=31;d++){
    var tr=document.createElement('tr');if(d>active)tr.classList.add('inactive');
    // First cell: per-row "All" button (own column, hidden in print)
    var tdAll=document.createElement('td');tdAll.className='all-col';
    if(d<=active){
      var allBtn=document.createElement('span');
      allBtn.className='row-all-btn';allBtn.textContent='All';
      allBtn.title='Toggle entire row';
      allBtn.style.cssText='cursor:pointer;font-size:8pt;color:#185FA5;padding:1px 6px;border:1px solid #aac4e0;border-radius:3px;background:#eaf4ff;font-weight:bold;display:inline-block;line-height:1.4;font-family:Arial,sans-serif;';
      allBtn.addEventListener('mouseenter',function(){this.style.background='#bbddff';});
      allBtn.addEventListener('mouseleave',function(){this.style.background='#eaf4ff';});
      allBtn.addEventListener('click',function(e){
        e.stopPropagation();
        var rowCells=this.closest('tr').querySelectorAll('td.mc');
        var nonHospOn=Array.from(rowCells).slice(0,hospIdx>=0?hospIdx:rowCells.length).some(function(c){return c.classList.contains('on');});
        if(nonHospOn){
          rowCells.forEach(function(c){c.classList.remove('on');});
        } else {
          rowCells.forEach(function(c,i){if(hospIdx>=0&&i===hospIdx)c.classList.remove('on');else c.classList.add('on');});
        }
      });
      tdAll.appendChild(allBtn);
    }
    tr.appendChild(tdAll);
    var td0=document.createElement('td');td0.className='dc';td0.textContent=d;
    tr.appendChild(td0);
    for(var c=0;c<cols;c++){
      var td=document.createElement('td');td.className='mc';
      var box=document.createElement('span');box.className='box';td.appendChild(box);
      if(d<=active){
        (function(colIdx){
          td.addEventListener('click',function(){
            this.classList.toggle('on');
            // Hospital exclusivity (SVC table only)
            if(hospIdx<0)return;
            var rowCells=this.parentNode.querySelectorAll('td.mc');
            if(colIdx===hospIdx){
              // Just turned hospital on/off — if on, clear all other cells in row
              if(this.classList.contains('on')){
                rowCells.forEach(function(c,i){if(i!==hospIdx)c.classList.remove('on');});
              }
            } else {
              // Just toggled a service column — if turned on, clear hospital
              if(this.classList.contains('on')){
                var hosp=rowCells[hospIdx];if(hosp)hosp.classList.remove('on');
              }
            }
          });
        })(c);
      }
      tr.appendChild(td);
    }
    tb.appendChild(tr);
  }
}
function buildAllRow(rowId,tbodyId,cols){
  // Keep first 2 children (the all-col placeholder + day-col placeholder); rebuild service-col cells
  var row=document.getElementById(rowId);while(row.children.length>2)row.removeChild(row.lastChild);
  // Helper: get start-of-month day-of-week (Mon=0..Sun=6)
  function getStartDow(){
    var bp=document.getElementById('billingPeriod').value.trim(),startDow=0;
    if(bp&&bp.length===7){var pts=bp.split('/'),m=parseInt(pts[0]),y=parseInt(pts[1]);if(!isNaN(m)&&!isNaN(y))startDow=(new Date(y,m-1,1).getDay()+6)%7;}
    return startDow;
  }
  // Apply a day-of-week pattern (array of dow indices 0-6 where 0=Mon) to a column
  function applyDowPattern(bid,col,dowSet){
    var startDow=getStartDow();
    var rows=Array.from(document.getElementById(bid).querySelectorAll('tr:not(.inactive)'));
    rows.forEach(function(tr){var cell=tr.querySelectorAll('td')[col+2];if(cell)cell.classList.remove('on');});
    rows.forEach(function(tr,i){if(dowSet.indexOf((startDow+i)%7)!==-1){var cell=tr.querySelectorAll('td')[col+2];if(cell)cell.classList.add('on');}});
  }
  for(var c=0;c<cols;c++){
    var td=document.createElement('td');td.style.cssText='padding:0;vertical-align:middle;';
    (function(col,bid){
      function mk(txt,css,fn){var d=document.createElement('div');d.textContent=txt;d.style.cssText=css;d.addEventListener('click',fn);return d;}
      var btnCss='cursor:pointer;font-size:7pt;font-weight:bold;padding:1px 0;border-bottom:1px solid #DDDDDD;';
      var allBtn=mk('All','cursor:pointer;font-size:7.5pt;color:#333;padding:1px 0;border-bottom:1px solid #DDDDDD;',function(){
        allBtn._on=!allBtn._on;document.getElementById(bid).querySelectorAll('tr:not(.inactive)').forEach(function(tr){var cell=tr.querySelectorAll('td')[col+2];if(cell)cell.classList.toggle('on',allBtn._on);});
      });
      allBtn.addEventListener('mouseenter',function(){this.style.background='#bbddff';});allBtn.addEventListener('mouseleave',function(){this.style.background='';});
      var wkdyBtn=mk('Wkdy',btnCss+'color:#0c5460;',function(){applyDowPattern(bid,col,[0,1,2,3,4]);});
      wkdyBtn.title='Weekdays (Mon-Fri)';
      wkdyBtn.addEventListener('mouseenter',function(){this.style.background='#bee5eb';});wkdyBtn.addEventListener('mouseleave',function(){this.style.background='';});
      var oneBtn=mk('1x/wk',btnCss+'color:#92400E;',function(){
        var cycle=parseInt(oneBtn.dataset.cycle)||0;applyDowPattern(bid,col,[cycle]);oneBtn.dataset.cycle=String((cycle+1)%7);
      });
      oneBtn.title='Once a week — click to cycle through days';
      oneBtn.addEventListener('mouseenter',function(){this.style.background='#FFF4DB';});oneBtn.addEventListener('mouseleave',function(){this.style.background='';});
      var rndBtn=mk('2x/wk',btnCss+'color:#155724;',function(){
        var patterns=[[1,3],[2,4],[3,5]],cycle=parseInt(rndBtn.dataset.cycle)||0,pair=patterns[cycle];rndBtn.dataset.cycle=String((cycle+1)%patterns.length);
        applyDowPattern(bid,col,pair);
      });
      rndBtn.title='2x a week — click to cycle patterns';
      rndBtn.addEventListener('mouseenter',function(){this.style.background='#b8dfc4';});rndBtn.addEventListener('mouseleave',function(){this.style.background='';});
      var threeBtn=mk('3x/wk',btnCss+'color:#166534;',function(){
        var patterns=[[0,2,4],[1,3,5],[0,2,5],[1,3,4]],cycle=parseInt(threeBtn.dataset.cycle)||0;applyDowPattern(bid,col,patterns[cycle]);threeBtn.dataset.cycle=String((cycle+1)%patterns.length);
      });
      threeBtn.title='3x a week — click to cycle patterns';
      threeBtn.addEventListener('mouseenter',function(){this.style.background='#a8e6c4';});threeBtn.addEventListener('mouseleave',function(){this.style.background='';});
      var cpyBtn=mk('Copy','cursor:pointer;font-size:7pt;color:#721c24;font-weight:bold;padding:1px 0;border-bottom:1px solid #DDDDDD;',function(){
        clipboard[bid]=Array.from(document.getElementById(bid).querySelectorAll('tr')).map(function(tr){var cell=tr.querySelectorAll('td')[col+2];return cell?cell.classList.contains('on'):false;});
        cpyBtn.style.background='#FEECEC';setTimeout(function(){cpyBtn.style.background='';},600);
      });
      cpyBtn.addEventListener('mouseenter',function(){this.style.background='#FEECEC';});cpyBtn.addEventListener('mouseleave',function(){this.style.background='';});
      var pstBtn=mk('Paste','cursor:pointer;font-size:7pt;color:#004085;font-weight:bold;padding:1px 0;',function(){
        if(!clipboard[bid])return;
        Array.from(document.getElementById(bid).querySelectorAll('tr')).forEach(function(tr,i){var cell=tr.querySelectorAll('td')[col+2];if(cell&&!tr.classList.contains('inactive'))cell.classList.toggle('on',clipboard[bid][i]||false);});
        pstBtn.style.background='#cce5ff';setTimeout(function(){pstBtn.style.background='';},600);
      });
      pstBtn.addEventListener('mouseenter',function(){this.style.background='#cce5ff';});pstBtn.addEventListener('mouseleave',function(){this.style.background='';});
      td.appendChild(allBtn);td.appendChild(wkdyBtn);td.appendChild(oneBtn);td.appendChild(rndBtn);td.appendChild(threeBtn);td.appendChild(cpyBtn);td.appendChild(pstBtn);
    })(c,tbodyId);
    row.appendChild(td);
  }
}
function rebuild(days){active=days;buildRows('svcBody',SVC);buildRows('cplxBody',CPLX);buildAllRow('svcAllRow','svcBody',SVC);buildAllRow('cplxAllRow','cplxBody',CPLX);}
function onBillingTextInput(el){
  var raw=el.value.replace(/\D/g,'');
  var formatted=raw;
  if(raw.length>2)formatted=raw.slice(0,2)+'/'+raw.slice(2);
  // Cap at 7 chars (MM/YYYY)
  if(formatted.length>7)formatted=formatted.slice(0,7);
  el.value=formatted;
  document.getElementById('billingPeriod2').value=formatted;
  // If complete, rebuild grid — preserve current checkbox state
  var parts=formatted.split('/');
  if(parts.length===2&&parts[1].length===4){
    var savedStates=captureStates();
    rebuild(daysIn(parts[0],parts[1]));
    applyStates(savedStates);
    checkDuplicatePeriod(formatted);
  }
}
function onBillingBlur(el){
  var val=el.value.trim();
  // Handle mmyy shorthand → MM/YYYY (e.g. 0425 → 04/2025)
  var raw=val.replace(/\D/g,'');
  if(raw.length===4){
    var mm=raw.slice(0,2),yy=raw.slice(2,4);
    var fullYear=parseInt(yy)<50?'20'+yy:'19'+yy;
    val=mm+'/'+fullYear;
    el.value=val;
    document.getElementById('billingPeriod2').value=val;
    var parts=val.split('/');
    var savedStates=captureStates();
    rebuild(daysIn(parts[0],parts[1]));
    applyStates(savedStates);
    checkDuplicatePeriod(val);
  } else if(raw.length===5){
    // "9/2025" types as 92025, so pad the month digit; a malformed period silently breaks every comparison.
    var mm5='0'+raw.slice(0,1), yyyy5=raw.slice(1,5);
    val=mm5+'/'+yyyy5;
    el.value=val;
    document.getElementById('billingPeriod2').value=val;
    var parts5=val.split('/');
    var savedStates5=captureStates();
    rebuild(daysIn(parts5[0],parts5[1]));
    applyStates(savedStates5);
    checkDuplicatePeriod(val);
  } else if(raw.length===6){
    // mmyyyy shorthand e.g. 042025
    var mm=raw.slice(0,2),yyyy=raw.slice(2,6);
    val=mm+'/'+yyyy;
    el.value=val;
    document.getElementById('billingPeriod2').value=val;
    var parts=val.split('/');
    var savedStates=captureStates();
    rebuild(daysIn(parts[0],parts[1]));
    applyStates(savedStates);
    checkDuplicatePeriod(val);
  }
}
function syncBillingPeriodFields(){
  var bp=document.getElementById('billingPeriod').value;
  document.getElementById('billingPeriod2').value=bp||'';
}
function checkDuplicatePeriod(bp){
  var warn=document.getElementById('dupWarning');if(!warn||!activeProfileName)return;
  var rec=curClient();if(!rec)return;
  var ex=_findInv(rec.invoices,bp);
  if(ex){
    var st=ex.status||'draft';
    var msg=st==='paid'?
      '[Locked] A <strong>Paid</strong> invoice already exists for '+esc(bp)+'. It is locked and cannot be overwritten.':
      'Warning: An invoice for '+esc(bp)+' already exists (status: '+esc(st)+'). Saving will overwrite it.';
    warn.innerHTML=msg;warn.style.display='block';
  } else {warn.style.display='none';}
}
function syncFields(){document.getElementById('clientName2').value=document.getElementById('clientName').value;document.getElementById('worker2').value=document.getElementById('worker').value;}
function toggleComplex(){document.getElementById('complexSection').style.display=document.getElementById('showComplex').checked?'block':'none';}
function captureStates(){
  var svc=Array.from(document.getElementById('svcBody').querySelectorAll('tr')).map(function(tr){return Array.from(tr.querySelectorAll('td.mc')).map(function(td){return td.classList.contains('on');});});
  var cplx=Array.from(document.getElementById('cplxBody').querySelectorAll('tr')).map(function(tr){return Array.from(tr.querySelectorAll('td.mc')).map(function(td){return td.classList.contains('on');});});
  return{svc:svc,cplx:cplx};
}
function applyStates(states){
  ['svc','cplx'].forEach(function(key){
    var tbodyId=key==='svc'?'svcBody':'cplxBody',rows=document.getElementById(tbodyId).querySelectorAll('tr');
    states[key].forEach(function(rowState,i){
      if(!rows[i])return;
      // Never re-apply a mark to a day the current month doesn't have, or a phantom day 31 prints on the
      // certified form.
      if(rows[i].classList.contains('inactive')){
        rows[i].querySelectorAll('td.mc').forEach(function(c){c.classList.remove('on');});
        return;
      }
      var cells=rows[i].querySelectorAll('td.mc');
      rowState.forEach(function(on,j){if(cells[j])cells[j].classList.toggle('on',on);});
    });
  });
}

// ── Toast ─────────────────────────────────────────────────────
// a11y: announce messages via a visually-hidden aria-live region so toasts are spoken (WCAG 4.1.3).
function _ariaAnnounce(msg){
  var r=document.getElementById('ariaLive');
  if(!r){
    r=document.createElement('div');r.id='ariaLive';
    r.setAttribute('aria-live','polite');r.setAttribute('role','status');
    r.style.cssText='position:absolute;width:1px;height:1px;overflow:hidden;clip:rect(0 0 0 0);clip-path:inset(50%);white-space:nowrap;';
    document.body.appendChild(r);
  }
  r.textContent='';setTimeout(function(){r.textContent=msg;},50); // clear+set so repeats re-announce
}
function showToast(msg,ms){
  var t=document.getElementById('lhcaToast');if(!t){t=document.createElement('div');t.id='lhcaToast';t.className='lhca-toast';document.body.appendChild(t);}
  t.textContent=msg;t.classList.add('show');
  _ariaAnnounce(msg);
  clearTimeout(t._tid);t._tid=setTimeout(function(){t.classList.remove('show');},ms||3500);
}
// ── Save-status toast, used by every API save path so failures are never silent ──
// trackSave('client', () => fetch(...)) returns the promise; on failure, a red toast with Retry.
var _saveStatusEl=null;
// Failed saves stay listed until they succeed, are retried or are dismissed: a later save must not hide one.
var _saveFails={};   // key -> {text, retry}
function _showSaveStatus(state,label,onRetry,key){
  key=key||label;
  if(!_saveStatusEl){
    _saveStatusEl=document.createElement('div');
    _saveStatusEl.id='saveStatusToast';
    _saveStatusEl.style.cssText='position:fixed;bottom:18px;right:18px;max-width:420px;background:#fff;border:1px solid #C8C8C8;border-radius:8px;padding:10px 14px;box-shadow:0 4px 12px rgba(0,0,0,0.15);font-size:12px;z-index:10000;display:none;align-items:center;gap:10px;font-family:inherit;';
    document.body.appendChild(_saveStatusEl);
  }
  if(state==='failed')_saveFails[key]={text:label,retry:onRetry||null};
  if(state==='saved'){ delete _saveFails[key]; _ariaAnnounce('Saved '+label); }
  if(state==='failed')_ariaAnnounce('Save failed: '+label);
  if(Object.keys(_saveFails).length){ _renderSaveFails(); return; }
  _saveStatusEl.style.display='flex';
  if(state==='saving'){
    _saveStatusEl.style.borderColor='#C8C8C8';_saveStatusEl.style.background='#fff';
    _saveStatusEl.innerHTML='<span style="display:inline-block;width:10px;height:10px;border-radius:50%;background:#cbb26b;animation:sfPulse 1.4s ease-in-out infinite;"></span><span style="color:#222222;">Saving '+esc(label)+'…</span>';
  } else {
    _saveStatusEl.style.borderColor='#b9e4c9';_saveStatusEl.style.background='#eef9f1';
    _saveStatusEl.innerHTML='<span style="color:#166534;font-weight:700;">✓</span><span style="color:#166534;">Saved '+esc(label)+'</span>';
  }
  clearTimeout(_saveStatusEl._t);_saveStatusEl._t=setTimeout(function(){_saveStatusEl.style.display='none';},state==='saving'?5000:2800);
}
function _renderSaveFails(){
  clearTimeout(_saveStatusEl._t);
  var keys=Object.keys(_saveFails);
  if(!keys.length){ _saveStatusEl.style.display='none'; return; }
  _saveStatusEl.style.display='flex';_saveStatusEl.style.borderColor='#f0c0c0';_saveStatusEl.style.background='#FEECEC';
  _saveStatusEl.innerHTML='<div style="flex:1;max-height:40vh;overflow:auto;">'+keys.map(function(k,i){ var f=_saveFails[k];
    return '<div style="display:flex;align-items:center;gap:10px;'+(i?'margin-top:6px;':'')+'"><span style="color:#B91C1C;font-weight:700;">✗</span><span style="color:#B91C1C;flex:1;">Save failed: '+esc(f.text)+'</span>'+
      (f.retry?'<button class="btn btn-secondary btn-sm" style="padding:4px 10px;" data-fail="'+i+'"'+(i?'':' id="_sstRetryBtn"')+'>Retry</button>':'')+'</div>'; }).join('')+'</div>'+
    '<button style="background:none;border:none;color:#B91C1C;cursor:pointer;font-size:14px;padding:0 4px;align-self:flex-start;" id="_sstDismiss" aria-label="Dismiss">✕</button>';
  _saveStatusEl.querySelectorAll('[data-fail]').forEach(function(b){ b.addEventListener('click',function(){
    var k=keys[+b.getAttribute('data-fail')], f=_saveFails[k]; if(!f)return;
    delete _saveFails[k]; _renderSaveFails(); f.retry();
  }); });
  // Dismissing hides the notice. One that can still be retried keeps asking before the page closes.
  _saveStatusEl.querySelector('#_sstDismiss').addEventListener('click',function(){
    Object.keys(_saveFails).forEach(function(k){ if(!_saveFails[k].retry)delete _saveFails[k]; });
    _saveStatusEl.style.display='none';
  });
}
// Anything the server does not have yet: open edits, saves under way, failed saves, records kept only here.
function _hasUnsavedWork(){
  if(_restoreRunning||unsavedChanges||cgUnsavedChanges||cwUnsavedChanges||_hasNoteDraft()||_savesInFlight>0)return true;
  if(Object.keys(_saveFails).some(function(k){return !!_saveFails[k].retry;}))return true;
  if(!_apiToken)return false;
  var c=getClients(); return Object.keys(c).some(function(k){return _profileHasUnsyncedChanges(c[k]);});
}
function trackSave(label,doSave,opts){
  var key=(opts&&opts.key)||label, again=(opts&&opts.retry)||function(){return trackSave(label,doSave,opts);};
  _showSaveStatus('saving',label,null,key);
  return doSave()
    .then(function(r){_showSaveStatus('saved',label,null,key);return r;})
    .catch(function(e){
      // A conflict is not a hiccup: retrying would send the same stale edit, so no Retry button.
      _showSaveStatus('failed',label+' ('+(e&&e.message?e.message:'unknown')+')',(e&&e.isConflict)?null:function(){Promise.resolve(again()).catch(function(){});},key);
      throw e;
    });
}
// A Save button reads "Saving…" until the server answers, then "Saved ✓"; on a failure it just resets
// (the failure toast says what went wrong). It used to say "Saved" the moment it was clicked.
function _savedWhenDone(el,pr,idle){
  if(!el)return;
  el.textContent='Saving\u2026';
  Promise.resolve(pr).then(function(){
    el.textContent='Saved \u2713';
    setTimeout(function(){ if(el.textContent==='Saved \u2713')el.textContent=idle; },1800);
  },function(){ el.textContent=idle; });
}
// ── Silent-save guards (D8/D10/D13) ── a quiet save never reports success on a failed call. Both take
// a promise that rejects on non-2xx: failure raises the red toast with Retry; success stays quiet
// (surfaceSaveFailure) or ticks "· Saved ✓" (flashQuietSave).
function surfaceSaveFailure(promise,label,onRetry){
  // Fire-and-forget callers don't chain, so swallow after surfacing (retry is wired
  // through the toast button) — rethrowing here would just be an unhandled rejection.
  return promise.catch(function(e){
    _showSaveStatus('failed',label+' ('+(e&&e.message?e.message:'network error')+')',onRetry||null);
  });
}
function flashQuietSave(promise,flashElId,label,onRetry){
  return promise.then(function(){
    var f=flashElId&&document.getElementById(flashElId);
    if(f){f.textContent='· Saved ✓';f.style.color='#166534';f.style.display='inline';setTimeout(function(){if(f)f.style.display='none';},2000);}
  }).catch(function(e){
    var f=flashElId&&document.getElementById(flashElId);
    if(f)f.style.display='none';
    _showSaveStatus('failed',label+' — not saved ('+(e&&e.message?e.message:'network error')+')',onRetry||null);
  });
}

// ── PDF / Print helpers ────────────────────────────────────────
function buildInvoiceHTML(){
  var p1=document.getElementById('page1').cloneNode(true);
  var cs=document.getElementById('complexSection').cloneNode(true);
  var showCplx=document.getElementById('showComplex').checked;
  var hasCplxChecked=document.querySelectorAll('#cplxTable td.mc.on').length>0;
  var includeCplx=showCplx&&hasCplxChecked;

  [p1,cs].forEach(function(root){
    // Remove UI quick-fill rows
    root.querySelectorAll('.allrow').forEach(function(r){if(r.parentNode)r.parentNode.removeChild(r);});
    // Inactive rows (beyond days in month): keep them but un-gray — they appear blank on the form
    root.querySelectorAll('tr.inactive').forEach(function(r){r.classList.remove('inactive');});
    // Strip "Click to place signature" placeholder text — keep just the underline
    root.querySelectorAll('.sig-placeholder').forEach(function(el){el.textContent='';});
  });

  // Column headers: html2canvas doesn't support writing-mode, so use transform:rotate on a width-constrained
  // box. Pre-rotation width (82px) becomes the column height; text height becomes the column width.
  [p1,cs].forEach(function(root){
    root.querySelectorAll('th.th').forEach(function(th){
      var text=th.textContent.trim();
      var safeText=text;
      th.removeAttribute('style');
      th.className='th';
      // The inner span is centered then rotated. width:82px constrains wrapping.
      th.innerHTML=
        '<div style="position:relative;width:100%;height:88px;overflow:hidden;">'+
          '<span style="position:absolute;left:50%;top:50%;display:inline-block;'+
          'width:82px;text-align:center;white-space:normal;word-break:break-word;line-height:1.25;'+
          'font-size:8pt;font-weight:normal;font-family:\'Times New Roman\',Times,serif;'+
          'transform:translate(-50%,-50%) rotate(-90deg);">'+
          safeText+
          '</span>'+
        '</div>';
    });
  });

  function syncInputs(root){
    var _MM={svcMM:1,cplxMM:1,p1MM:1,grandMM:1};
    root.querySelectorAll('input:not([type="checkbox"]):not([type="hidden"])').forEach(function(inp){
      // Minutes are printed as a DECIMAL beside the hours, so they must be zero-padded: unpadded,
      // "20" + "." + "5" reads as 20h50m on a form certified to MDHHS.
      inp.setAttribute('value', _MM[inp.id] ? _padMin(inp.value) : (inp.value||''));
    });
    root.querySelectorAll('input[type="checkbox"]').forEach(function(cb){
      if(cb.checked)cb.setAttribute('checked',''); else cb.removeAttribute('checked');
    });
  }
  syncInputs(p1); syncInputs(cs);

  [p1,cs].forEach(function(root){
    root.querySelectorAll('[onclick],[onchange],[oninput],[onblur]').forEach(function(el){
      ['onclick','onchange','oninput','onblur'].forEach(function(a){el.removeAttribute(a);});
    });
  });

  var css=[
    // @page margin:0 so the browser doesn't add its own margins on top of body margins
    '@page{margin:0;size:letter;}',
    'body{margin:0.44in 0.44in;font-family:"Times New Roman",Times,serif;background:#fff;color:#000;}',
    '.pg-title{text-align:center;margin-bottom:2px;}',
    '.pg-title .t1{font-size:13pt;font-weight:bold;font-family:"Times New Roman",Times,serif;}',
    '.pg-title .t2{font-size:9.5pt;font-family:"Times New Roman",Times,serif;}',
    '.bi{width:100%;border-collapse:collapse;}',
    '.bi td{border:1px solid #000;padding:1px 3px;vertical-align:top;font-size:8.5pt;}',
    '.bi .lbl{font-size:7.5pt;display:block;font-family:"Times New Roman",Times,serif;}',
    '.bi input{border:none;width:100%;font-size:8.5pt;font-family:"Times New Roman",Times,serif;background:transparent;outline:none;color:#000;}',
    '.sec-hdr{border:1px solid #000;border-top:none;background:#fff;text-align:center;font-weight:bold;font-size:9pt;padding:2px 4px;font-family:"Times New Roman",Times,serif;}',
    '.tt{width:100%;border-collapse:collapse;border-left:1px solid #000;border-right:1px solid #000;border-bottom:1px solid #000;table-layout:fixed;}',
    '.tt th,.tt td{border:1px solid #000;text-align:center;vertical-align:middle;padding:0;}',
    '.tt th.dh{width:52px;font-size:8pt;font-weight:normal;padding:2px;font-family:"Times New Roman",Times,serif;line-height:1.2;}',
    '.tt th.th{height:88px;padding:0;overflow:hidden;vertical-align:middle;position:relative;}',
    '.tt td.dc{font-size:8pt;text-align:center;width:52px;padding:0;font-family:"Times New Roman",Times,serif;line-height:1;}',
    '.tt td.mc{padding:0;height:14px;vertical-align:middle;text-align:center;}',
    '.tt td.mc .box{display:inline-block;width:11px;height:11px;border:1px solid #000;position:relative;vertical-align:middle;}',
    '.tt td.mc.on .box::before,.tt td.mc.on .box::after{content:"";position:absolute;left:50%;top:-1px;width:0;height:calc(100% + 2px);border-left:1.4px solid #000;}',
    '.tt td.mc.on .box::before{transform:rotate(45deg);}',
    '.tt td.mc.on .box::after{transform:rotate(-45deg);}',
    '.bottom-block{border:1px solid #000;border-top:none;font-size:8.5pt;font-family:"Times New Roman",Times,serif;}',
    '.bottom-block .tot-row{padding:2px 4px;font-weight:bold;}',
    '.bottom-block .tot-row input{border:none;border-bottom:1px solid #000;font-size:8.5pt;font-family:"Times New Roman",Times,serif;background:transparent;outline:none;text-align:center;width:28px;}',
    '.bottom-block .cert-row{padding:2px 4px;}',
    '.bottom-block .label-row{display:flex;justify-content:space-between;padding:2px 4px;align-items:flex-end;}',
    '.sig-label{display:flex;flex-direction:column;gap:0;width:60%;}',
    '.sig-label span{font-size:7.5pt;font-family:"Times New Roman",Times,serif;}',
    '.sig-placeholder{border-bottom:1px solid #000;height:28px;display:flex;align-items:center;}',
    '.sig-stamp{max-height:28px;display:block;}',
    '.pg-footer{display:flex;justify-content:space-between;font-size:7.5pt;margin-top:2px;font-family:"Times New Roman",Times,serif;}',
    '.p2info{width:100%;border-collapse:collapse;}',
    '.p2info td{border:1px solid #000;padding:1px 3px;font-size:8.5pt;vertical-align:top;}',
    '.p2info .lbl{font-size:7.5pt;display:block;font-family:"Times New Roman",Times,serif;}',
    '.p2info input{border:none;width:100%;font-size:8.5pt;font-family:"Times New Roman",Times,serif;background:transparent;outline:none;color:#000;}',
    '.pagebreak{margin-top:24px;}'
  ].join('\n');

  return '<!DOCTYPE html><html><head><meta charset="utf-8"><style>'+css+'</style></head><body>'+
    p1.outerHTML+(includeCplx?'\n'+cs.outerHTML:'')+'</body></html>';
}

async function printInvoiceAsPDF(){
  var cn=document.getElementById('clientName')?document.getElementById('clientName').value.trim():'';
  var bp=document.getElementById('billingPeriod')?document.getElementById('billingPeriod').value.trim():'';
  aiTrack('InvoicePrinted',{clientName:cn,billingPeriod:bp});
  var btn=document.querySelector('button[onclick="printInvoiceAsPDF()"]');
  var oldText=btn?btn.textContent:'';
  if(btn){btn.disabled=true;btn.textContent='Generating…';}
  try{
    var base64=await _withInvoiceForm(captureInvoicePDF);
    // Convert base64 to blob and download
    var bin=atob(base64);
    var bytes=new Uint8Array(bin.length);
    for(var i=0;i<bin.length;i++)bytes[i]=bin.charCodeAt(i);
    var blob=new Blob([bytes],{type:'application/pdf'});
    var url=URL.createObjectURL(blob);
    var fname=((cn||'Invoice').replace(/[^a-z0-9]/gi,'_'))+'_'+((bp||'').replace('/','_'))+'.pdf';
    var a=document.createElement('a');a.href=url;a.download=fname;
    document.body.appendChild(a);a.click();document.body.removeChild(a);
    setTimeout(function(){URL.revokeObjectURL(url);},2000);
  }catch(e){
    console.error('PDF generation failed:',e);
    showAlert('PDF generation failed: '+e.message);
  }finally{
    if(btn){btn.disabled=false;btn.textContent=oldText||'Print / PDF';}
  }
}

//  VECTOR PDF — direct jsPDF drawing for government-form fidelity
// Letter = 612x792 pt with 18pt margins (matching @page). 80-150 KB vs 1.6 MB raster; only the signature
// is a raster PNG.
async function captureInvoicePDFVector(){
  var jsPDF=window.jspdf.jsPDF;
  var pdf=new jsPDF({unit:'pt',format:'letter',orientation:'p'});
  var data=captureFullInvoice();

  var SVC_COLS=['Bathing','Dressing','Eating','Grooming','Mobility','Toileting',
    'Transferring','Housework','Laundry','Travel Time for Laundry','Medication',
    'Meal Preparation','Shopping','Travel Time for Shopping','Hospital/Nursing Facility Stay'];
  var CPLX_COLS=['Bowel Program','Catheters for Leg Bags','Colostomy Care',
    'Eating or Feeding Assistance','Peritoneal Dialysis','Range of Motion Exercises',
    'Specialized Skin Care','Suctioning','Wound Care'];

  // Pre-crop any signature images so legacy padded sigs render at full effective size
  var sig1El=document.getElementById('sigArea1');
  var sig2El=document.getElementById('sigArea2');
  var sig1Cropped=(sig1El&&sig1El.tagName==='IMG'&&sig1El.src)?await cropDataURL(sig1El.src):null;
  var sig2Cropped=(sig2El&&sig2El.tagName==='IMG'&&sig2El.src)?await cropDataURL(sig2El.src):null;
  data._sig1Cropped=sig1Cropped;
  data._sig2Cropped=sig2Cropped;

  drawInvoicePageVector(pdf,data,false,SVC_COLS);
  var hasCplx=data.hasComplex && (data.tasks.cplx||[]).some(function(r){return r.some(function(c){return c;});});
  if(hasCplx){pdf.addPage();drawInvoicePageVector(pdf,data,true,CPLX_COLS);}

  return pdf.output('datauristring').split(',')[1];
}

function drawInvoicePageVector(pdf,data,isPage2,cols){
  // ── Layout constants (points, 612x792 letter) ──
  var ML=18,MT=18,W=576;        // content area
  var x0=ML,y=MT;

  // ── Title block ──
  pdf.setFont('helvetica','bold');pdf.setFontSize(14);
  pdf.text('HOME HELP AGENCY INVOICE',ML+W/2,y+14,{align:'center'});
  pdf.setFont('helvetica','normal');pdf.setFontSize(13);
  pdf.text('Michigan Department of Health and Human Services',ML+W/2,y+30,{align:'center'});
  y+=38;

  // ── Info table — sizes bumped to match Arial 12pt visually ──
  var GRID_INFO=0.5;
  var rowH=26,labelSize=11,valSize=12;
  function cell(x,y,w,h,label,value,boldVal){
    pdf.setLineWidth(GRID_INFO);pdf.rect(x,y,w,h);
    pdf.setFont('helvetica','normal');pdf.setFontSize(labelSize);
    pdf.text(label,x+3,y+11);
    pdf.setFont('helvetica',boldVal?'bold':'normal');pdf.setFontSize(valSize);
    pdf.text(String(value||''),x+3,y+22);
  }
  // Inline cell: label + value on same line, ONE cell (no internal divider)
  function inlineCell(x,y,w,h,label,value){
    pdf.setLineWidth(GRID_INFO);pdf.rect(x,y,w,h);
    pdf.setFont('helvetica','normal');pdf.setFontSize(11);
    pdf.text(label,x+3,y+13);
    var lblW=pdf.getTextWidth(label);
    pdf.text(String(value||''),x+3+lblW+5,y+13);
  }
  // Inline with vertical DIVIDER (used only for Bill To per March reference)
  function inlineDividerCell(x,y,labelW,valueW,h,label,value){
    pdf.setLineWidth(GRID_INFO);
    pdf.rect(x,y,labelW,h);
    pdf.rect(x+labelW,y,valueW,h);
    pdf.setFont('helvetica','normal');pdf.setFontSize(11);
    pdf.text(label,x+3,y+13);
    pdf.text(String(value||''),x+labelW+3,y+13);
  }
  var inlineH=18; // tighter rows for Client/Medicaid/BillTo/Attention

  if(!isPage2){
    // Row 1: Agency Name | Provider Number | Phone (stacked label/value)
    var c1w=288,c2w=144,c3w=144;
    cell(x0,y,c1w,rowH,'Agency Name','Liberty Home Care Assistance');
    cell(x0+c1w,y,c2w,rowH,'Agency Provider Number','6221933');
    cell(x0+c1w+c2w,y,c3w,rowH,'Agency Phone Number','248-291-4106');
    y+=rowH;
    // Row 2: Contact wider | Period | Date narrower | Rate narrower (less internal whitespace)
    var b1=235,b2=155,b3=100,b4=W-b1-b2-b3; // 235+155+100 = 490; b4 = 86 (Hourly Rate snug to "27.00")
    cell(x0,y,b1,rowH,'Contact Person','Thomas Jaboro');
    cell(x0+b1,y,b2,rowH,'Billing Period',data.billingPeriod);
    cell(x0+b1+b2,y,b3,rowH,'Date Submitted',data.dateSubmitted);
    // A hard-coded 27.00 kept printing on the certified form after the state rate changed, and was
    // backed by no stored value at all. Fall back to the CURRENT Settings rate instead.
    cell(x0+b1+b2+b3,y,b4,rowH,'Hourly Rate',data.hourlyRate||stateRate());
    y+=rowH;
    // Row 3: 'Client Name: VAL' (one cell)  |  'Client Medicaid ID Number: VAL' (one cell)
    var halfW=W/2;
    inlineCell(x0,y,halfW,inlineH,'Client Name:',data.clientName);
    inlineCell(x0+halfW,y,halfW,inlineH,'Client Medicaid ID Number:',data.medicaidId);
    y+=inlineH;
    // Row 4: 'Bill To:' (cell) | VAL (cell) WITH vertical divider | 'Attention: VAL' (one cell, no divider)
    inlineDividerCell(x0,y,52,halfW-52,inlineH,'Bill To:',data.billTo);
    inlineCell(x0+halfW,y,halfW,inlineH,'Attention:',data.worker);
    y+=inlineH;
  } else {
    // Page 2 has a 3-col info row + the title repeated below it
    var p1=W*0.34,p2=W*0.33,p3=W-p1-p2;
    cell(x0,y,p1,rowH,'Client Name',data.clientName);
    cell(x0+p1,y,p2,rowH,'Caseworker Name',data.worker);
    cell(x0+p1+p2,y,p3,rowH,'Billing Period',data.billingPeriod);
    y+=rowH+4;
    pdf.setFont('helvetica','normal');pdf.setFontSize(9.5);
    pdf.text('Michigan Department of Health and Human Services',ML+W/2,y+9,{align:'center'});
    pdf.setFont('helvetica','bold');pdf.setFontSize(13);
    pdf.text('HOME HELP AGENCY INVOICE',ML+W/2,y+22,{align:'center'});
    y+=28;
  }

  // ── Section header bar — 12pt per March ──
  var secH=18;
  pdf.setLineWidth(0.6);pdf.rect(x0,y,W,secH);
  pdf.setFont('helvetica','bold');pdf.setFontSize(12);
  var secText=isPage2?'VERIFICATION OF COMPLEX CARE TASKS':'VERIFICATION OF SERVICES AND HOSPITAL/NURSING FACILITY STAYS';
  pdf.text(secText,ML+W/2,y+13,{align:'center'});
  y+=secH;

  // ── Day grid ──
  var dayColW=44,headerH=92,dayRowH=13,nCols=cols.length;
  var colW=(W-dayColW)/nCols;

  // ── Grid weight: 0.5pt — visible but not heavy, matches reference ──
  var GRID_W=0.5;

  // Header row
  pdf.setLineWidth(GRID_W);pdf.rect(x0,y,W,headerH);
  // Day-of-month label
  pdf.setFont('helvetica','normal');pdf.setFontSize(9);
  var dayLabel=['Days','of','Billing','Month'];
  dayLabel.forEach(function(line,i){
    pdf.text(line,x0+dayColW/2,y+headerH/2-15+i*10,{align:'center'});
  });
  // Vertical separator after day col
  pdf.line(x0+dayColW,y,x0+dayColW,y+headerH);
  // Column headers (rotated 90°) — Helvetica 11pt ≈ Arial 12pt visually (March reference size)
  pdf.setFontSize(11);
  for(var c=0;c<nCols;c++){
    var cx=x0+dayColW+c*colW;
    if(c>0)pdf.line(cx,y,cx,y+headerH);
    // Wrap long header text into 2 lines (max ~15 chars per line)
    var label=cols[c],lines=wrapHeaderText(label,15);
    var lineSpace=12;
    var totalW=lines.length*lineSpace;
    var startOffset=(totalW)/2-lineSpace/2;
    lines.forEach(function(line,li){
      // +3pt offset shifts the rotated text slightly right of center (matches March)
      var lineX=cx+colW/2-startOffset+li*lineSpace+3;
      pdf.text(line,lineX,y+headerH-4,{angle:90});
    });
  }
  y+=headerH;

  // Day rows (1..31)
  pdf.setFontSize(8.5);
  var dataRows=isPage2?(data.tasks.cplx||[]):(data.tasks.svc||[]);
  for(var d=1;d<=31;d++){
    pdf.setLineWidth(GRID_W);
    pdf.rect(x0,y,W,dayRowH);
    pdf.line(x0+dayColW,y,x0+dayColW,y+dayRowH);
    pdf.setFont('helvetica','normal');pdf.text(String(d),x0+dayColW/2,y+9,{align:'center'});
    var rowState=dataRows[d-1]||[];
    for(var c=0;c<nCols;c++){
      var cx=x0+dayColW+c*colW;
      pdf.setLineWidth(GRID_W);
      if(c>0)pdf.line(cx,y,cx,y+dayRowH);
      // Checkbox slightly taller than wide
      var bxW=10,bxH=11,bxX=cx+colW/2-bxW/2,bxY=y+dayRowH/2-bxH/2;
      pdf.rect(bxX,bxY,bxW,bxH);
      if(rowState[c]){
        // X stroke — lighter than before (was 1.1pt — too dark per user feedback)
        pdf.setLineWidth(0.8);
        pdf.line(bxX,bxY,bxX+bxW,bxY+bxH);
        pdf.line(bxX+bxW,bxY,bxX,bxY+bxH);
        pdf.setLineWidth(GRID_W);
      }
    }
    y+=dayRowH;
  }
  pdf.setLineWidth(GRID_W);

  // ── Bottom block — ONE outer rect, NO internal dividers, tight per March ──
  var totH=15,certH=14,sigH=70;
  var blockH=totH+certH+sigH;
  pdf.setLineWidth(GRID_W);
  pdf.rect(x0,y,W,blockH);

  // Total time row (no divider below) — 12pt, snug spacing per March
  if(!isPage2){
    pdf.setFont('helvetica','bold');pdf.setFontSize(12);
    var totLabel='Total Time for Services Above:';
    pdf.text(totLabel,x0+5,y+11);
    var lblWidth=pdf.getTextWidth(totLabel);
    pdf.setFont('helvetica','normal');pdf.setFontSize(12);
    pdf.text((data.svcHH||'')+'.'+_padMin(data.svcMM||''),x0+5+lblWidth+10,y+11);
  } else {
    pdf.setFontSize(9);
    var lblY=y+14;
    function dualText(label,val,xPos){
      pdf.setFont('helvetica','bold');pdf.text(label,xPos,lblY);
      var w=pdf.getTextWidth(label);
      pdf.setFont('helvetica','normal');pdf.text(val,xPos+w+4,lblY);
    }
    dualText('Total Time for Services Above:',(data.cplxHH||'')+'.'+_padMin(data.cplxMM||''),x0+5);
    dualText('Total Time from Previous Page:',(data.p1HH||'')+'.'+_padMin(data.p1MM||''),x0+200);
    dualText('Total Time for Billing Period:',(data.grandHH||'')+'.'+_padMin(data.grandMM||''),x0+395);
  }

  // Cert row (no divider above or below) — close to total time row
  pdf.setFont('helvetica','normal');pdf.setFontSize(12);
  pdf.text('I certify that Liberty Home Care Assistance has provided all the services as checked above.',x0+5,y+totH+10);

  // Signature row — NO vertical divider between sig and date.
  // Underline at sigY+44 leaves generous room for a much larger signature image above.
  var sigY=y+totH+certH;
  var sigBoxW=W*0.62;
  var sigUnderlineY=sigY+44;
  // Place signature image — uses pre-cropped (tight) version with known dimensions
  var sigInfo=isPage2?data._sig2Cropped:data._sig1Cropped;
  if(sigInfo&&sigInfo.dataUrl){
    try{
      var aspectRatio=sigInfo.w/sigInfo.h;
      // Generous height up to 40pt, width capped at 85% of sig box for wider rendering
      var sigImgH=40,sigImgW=sigImgH*aspectRatio;
      var maxW=sigBoxW*0.85;
      if(sigImgW>maxW){sigImgW=maxW;sigImgH=sigImgW/aspectRatio;}
      pdf.addImage(sigInfo.dataUrl,'PNG',x0+8,sigUnderlineY-sigImgH-1,sigImgW,sigImgH);
    }catch(e){console.warn('Signature embed failed:',e);throw new Error('the signature could not be added to the PDF');}
  }
  // Underlines (the only lines inside the bottom block other than the outer rect)
  pdf.line(x0+5,sigUnderlineY,x0+sigBoxW-5,sigUnderlineY);
  pdf.line(x0+sigBoxW+5,sigUnderlineY,x0+W-5,sigUnderlineY);
  // Date value above the date underline
  var sigDate=isPage2?(data.sigDate2||''):(data.sigDate1||'');
  pdf.setFontSize(12);pdf.text(sigDate,x0+sigBoxW+5,sigUnderlineY-3);
  // Labels a bit further below the underlines; ~13pt whitespace below labels before bottom border
  pdf.setFontSize(12);
  pdf.text('Signature of Authorized Representative',x0+5,sigUnderlineY+13);
  pdf.text('Date',x0+sigBoxW+5,sigUnderlineY+13);

  y+=blockH;

  // ── Footer — MSA form id on left, page number CENTERED (per March) ──
  pdf.setFont('helvetica','normal');pdf.setFontSize(10);
  pdf.text('MSA-1904 (1/2022)',x0,y+13);
  pdf.text(isPage2?'2':'1',x0+W/2,y+13,{align:'center'});
}

// Wrap header label text by greedy word break at maxLen chars
function wrapHeaderText(s,maxLen){
  if(s.length<=maxLen)return [s];
  var words=s.split(' '),lines=[],cur='';
  words.forEach(function(w){
    if((cur+' '+w).trim().length<=maxLen)cur=(cur?cur+' ':'')+w;
    else{if(cur)lines.push(cur);cur=w;}
  });
  if(cur)lines.push(cur);
  return lines;
}

//  RASTER FALLBACK — html2canvas → JPEG (kept for emergency rollback)
async function captureInvoicePDFRaster(){
  var jsPDF=window.jspdf.jsPDF;
  var pdf=new jsPDF('p','mm','letter');
  var pageW=195,pageH=257,marginL=10,marginT=11;

  var html=buildInvoiceHTML();
  var blob=new Blob([html],{type:'text/html;charset=utf-8'});
  var blobUrl=URL.createObjectURL(blob);

  var iframe=document.createElement('iframe');
  iframe.style.cssText='position:fixed;left:-9999px;top:0;width:816px;height:4000px;border:none;overflow:hidden;';
  document.body.appendChild(iframe);
  await new Promise(function(resolve,reject){iframe.onload=resolve;iframe.onerror=reject;iframe.src=blobUrl;});
  await new Promise(function(r){setTimeout(r,500);});

  var iDoc=iframe.contentDocument||iframe.contentWindow.document;

  function addPageImage(canvas,pdf,mL,mT,pW,pH){
    var ratio=canvas.height/canvas.width;
    var iW=pW,iH=iW*ratio;
    if(iH>pH){iH=pH;iW=pH/ratio;}
    pdf.addImage(canvas.toDataURL('image/jpeg',0.78),'JPEG',mL,mT,iW,iH);
  }

  var el1=iDoc.getElementById('page1');
  var c1=await html2canvas(el1,{scale:1.5,useCORS:true,allowTaint:true,backgroundColor:'#fff',logging:false});
  addPageImage(c1,pdf,marginL,marginT,pageW,pageH);

  var showCplx=document.getElementById('showComplex').checked;
  var hasCplxChecked=document.querySelectorAll('#cplxTable td.mc.on').length>0;
  if(showCplx&&hasCplxChecked){
    var el2=iDoc.getElementById('complexSection');
    if(el2&&el2.style.display!=='none'){
      pdf.addPage('letter','p');
      var c2=await html2canvas(el2,{scale:1.5,useCORS:true,allowTaint:true,backgroundColor:'#fff',logging:false});
      addPageImage(c2,pdf,marginL,marginT,pageW,pageH);
    }
  }

  document.body.removeChild(iframe);
  URL.revokeObjectURL(blobUrl);
  return pdf.output('datauristring').split(',')[1];
}

// ── Unified entry point — vector by default, raster fallback ──
// Set localStorage 'lhca_pdf_mode' to 'raster' to force the old path.
async function captureInvoicePDF(){
  var mode=(localStorage.getItem('lhca_pdf_mode')||'vector').toLowerCase();
  if(mode==='raster')return captureInvoicePDFRaster();
  try{
    return await captureInvoicePDFVector();
  }catch(e){
    console.error('[PDF] Vector render failed, falling back to raster:',e);
    return captureInvoicePDFRaster();
  }
}

// ── Graph API email with PDF attachments ──────────────────────
// Total ≤ 3.5 MB: one POST /me/sendMail. Larger: createDraft → upload session per attachment → send
// (up to ~150 MB). attachments [{name, base64}], onProgress?(done, total, label).
async function sendMailWithPDF(toEmail,subject,bodyHtml,attachments,onProgress,ccEmails){
  if(!spToken)return {ok:false,err:'Not signed in'};
  // Calculate total attachment size in bytes (base64 inflates ~33%, so actual=base64Length*0.75)
  var totalBytes=0;
  attachments.forEach(function(a){totalBytes+=Math.floor(a.base64.length*0.75);});
  var THRESHOLD_BYTES=3.5*1024*1024; // stay safely under Graph's 4 MB sendMail cap
  if(totalBytes<=THRESHOLD_BYTES){
    return _sendMailDirect(toEmail,subject,bodyHtml,attachments,ccEmails);
  }
  console.log('[Graph] Total attachments '+(totalBytes/1024/1024).toFixed(2)+' MB exceeds 3.5 MB — using upload-session flow');
  return _sendMailUploadSession(toEmail,subject,bodyHtml,attachments,onProgress,ccEmails);
}

// Fast path — direct sendMail with attachments inline (≤4 MB total)
async function _sendMailDirect(toEmail,subject,bodyHtml,attachments,ccEmails){
  var ccList=(ccEmails||[]).filter(Boolean).map(function(e){return{emailAddress:{address:e}};});
  var msg={subject:subject,body:{contentType:'HTML',content:bodyHtml},toRecipients:[{emailAddress:{address:toEmail}}],attachments:attachments.map(function(a){return{'@odata.type':'#microsoft.graph.fileAttachment',name:a.name,contentType:'application/pdf',contentBytes:a.base64};})};
  if(ccList.length)msg.ccRecipients=ccList;
  try{
    var resp=await fetch('https://graph.microsoft.com/v1.0/me/sendMail',{method:'POST',headers:{'Authorization':'Bearer '+spToken,'Content-Type':'application/json'},body:JSON.stringify({message:msg,saveToSentItems:true})});
    if(resp.ok||resp.status===202||resp.status===204)return {ok:true};
    var errText=await resp.text();
    console.error('Graph sendMail failed',resp.status,errText);
    // A 4xx is a refusal (nothing sent). A 5xx may have happened after Outlook accepted it.
    return {ok:false,status:resp.status,err:errText,uncertain:resp.status>=500};
  // No answer at all: the email may or may not have gone.
  }catch(e){console.error('Graph email error:',e);return {ok:false,err:e.message,uncertain:true};}
}

// Upload-session path — for emails > 4 MB. Creates draft, uploads each attachment via session, then sends.
async function _sendMailUploadSession(toEmail,subject,bodyHtml,attachments,onProgress,ccEmails){
  function progress(done,total,label){if(typeof onProgress==='function')onProgress(done,total,label);}
  var finalStep=false;
  try{
    // 1) Create draft message (no attachments yet)
    progress(0,attachments.length,'Creating draft…');
    var ccList=(ccEmails||[]).filter(Boolean).map(function(e){return{emailAddress:{address:e}};});
    var draftBody={subject:subject,body:{contentType:'HTML',content:bodyHtml},toRecipients:[{emailAddress:{address:toEmail}}]};
    if(ccList.length)draftBody.ccRecipients=ccList;
    var draftResp=await fetch('https://graph.microsoft.com/v1.0/me/messages',{method:'POST',headers:{'Authorization':'Bearer '+spToken,'Content-Type':'application/json'},body:JSON.stringify(draftBody)});
    if(!draftResp.ok){var t=await draftResp.text();return {ok:false,status:draftResp.status,err:'Draft creation failed: '+t};}
    var draft=await draftResp.json();
    var msgId=draft.id;

    // 2) Upload each attachment via createUploadSession
    for(var i=0;i<attachments.length;i++){
      var att=attachments[i];
      progress(i,attachments.length,'Uploading '+att.name+'…');
      // Decode base64 to byte length
      var byteLen=Math.floor(att.base64.length*0.75);
      // a) Create upload session
      var sessResp=await fetch('https://graph.microsoft.com/v1.0/me/messages/'+msgId+'/attachments/createUploadSession',{
        method:'POST',
        headers:{'Authorization':'Bearer '+spToken,'Content-Type':'application/json'},
        body:JSON.stringify({AttachmentItem:{attachmentType:'file',name:att.name,size:byteLen,contentType:'application/pdf'}})
      });
      if(!sessResp.ok){var et=await sessResp.text();return {ok:false,status:sessResp.status,err:'Upload session failed for '+att.name+': '+et};}
      var sess=await sessResp.json();
      var uploadUrl=sess.uploadUrl;
      // b) Decode base64 → bytes (Uint8Array)
      var bin=atob(att.base64);
      var bytes=new Uint8Array(bin.length);
      for(var j=0;j<bin.length;j++)bytes[j]=bin.charCodeAt(j);
      // c) Upload — for files <4 MB, single PUT works; for >4 MB, chunk in 4 MB pieces
      var CHUNK=4*1024*1024;
      if(bytes.length<=CHUNK){
        var putResp=await fetch(uploadUrl,{method:'PUT',headers:{'Content-Type':'application/octet-stream','Content-Range':'bytes 0-'+(bytes.length-1)+'/'+bytes.length},body:bytes});
        if(!putResp.ok&&putResp.status!==201){var pt=await putResp.text();return {ok:false,status:putResp.status,err:'Upload failed for '+att.name+': '+pt};}
      } else {
        // Chunked upload (rare — only triggered for very large signed PDFs)
        for(var off=0;off<bytes.length;off+=CHUNK){
          var end=Math.min(off+CHUNK,bytes.length);
          var slice=bytes.slice(off,end);
          var pr=await fetch(uploadUrl,{method:'PUT',headers:{'Content-Type':'application/octet-stream','Content-Range':'bytes '+off+'-'+(end-1)+'/'+bytes.length},body:slice});
          if(!pr.ok&&pr.status!==201&&pr.status!==202){var prt=await pr.text();return {ok:false,status:pr.status,err:'Chunked upload failed: '+prt};}
        }
      }
    }

    // 3) Send the draft
    progress(attachments.length,attachments.length,'Sending email…');
    finalStep=true;   // only from here can an error leave the outcome unknown; before it, only a draft exists
    var sendResp=await fetch('https://graph.microsoft.com/v1.0/me/messages/'+msgId+'/send',{method:'POST',headers:{'Authorization':'Bearer '+spToken}});
    if(!sendResp.ok&&sendResp.status!==202){var st=await sendResp.text();return {ok:false,status:sendResp.status,err:'Send failed: '+st,uncertain:sendResp.status>=500};}
    return {ok:true};
  }catch(e){console.error('Graph upload-session error:',e);return {ok:false,err:e.message,uncertain:finalStep};}
}

// ── Load invoice into page for capture ──── clientName: a store key or a name (shows the current name).
// The invoice form is shared, so each fill-then-capture runs alone: a send can't capture another's invoice.
var _invoiceFormLock=Promise.resolve();
function _withInvoiceForm(fn){ var run=_invoiceFormLock.then(fn,fn); _invoiceFormLock=run.catch(function(){}); return run; }
function _captureInvoiceFor(ref,inv,period){
  return _withInvoiceForm(async function(){ await loadInvoiceForCapture(ref,inv,period); return captureInvoicePDF(); });
}
async function loadInvoiceForCapture(clientName,inv,period){
  var prof=_recOf(clientName)||{}; clientName=_nameOfRef(clientName);
  var parts=(period||'').split('/');
  rebuild(parts.length===2?daysIn(parts[0],parts[1]):31);
  document.getElementById('clientName').value=clientName;
  document.getElementById('clientName2').value=clientName;
  document.getElementById('billingPeriod').value=period;
  document.getElementById('billingPeriod2').value=period;
  document.getElementById('medicaidId').value=prof.medicaidId||'';
  // Same rule on the PDF/email path: print the rate the invoice was BILLED at, not today's.
  var _invRate=(inv&&inv.data&&inv.data.hourlyRate!=null&&String(inv.data.hourlyRate).trim()!=='')
    ? inv.data.hourlyRate : stateRate();
  document.getElementById('hourlyRate').value=_invRate;
  // Prefer what the invoice was SAVED with, falling back to the live record, so a reprint never rewrites
  // Bill To or Attention on a historic invoice.
  var _d=(inv&&inv.data)||{};
  var cwRecCapture=_clientCaseworker(prof)||{};
  document.getElementById('billTo').value=(_d.billTo||cwRecCapture.agency||cwRecCapture.county||'');
  document.getElementById('worker').value=(_d.worker||prof.worker||cwRecCapture.name||'');
  document.getElementById('worker2').value=(_d.worker||prof.worker||cwRecCapture.name||'');
  if(_d.medicaidId)document.getElementById('medicaidId').value=_d.medicaidId;
  // An invoice certifies the dates it was SIGNED on. Forcing today() meant reprinting a March
  // invoice in August produced a certified form dated August.
  document.getElementById('dateSubmitted').value=(_d.dateSubmitted||today());
  document.getElementById('sigDate1').value=(_d.sigDate1||today());
  document.getElementById('sigDate2').value=(_d.sigDate2||today());
  if(inv.data&&inv.data.tasks)applyStates(inv.data.tasks);
  var fields=['svcHH','svcMM','cplxHH','cplxMM','p1HH','p1MM','grandHH','grandMM'];
  fields.forEach(function(id){var el=document.getElementById(id);if(el)el.value=(inv.data&&inv.data[id])||'';});
  var hc=inv.data&&inv.data.hasComplex;
  document.getElementById('showComplex').checked=!!hc;
  document.getElementById('complexSection').style.display=hc?'block':'none';
  // Auto-place the user's primary signature (so every captured PDF has a sig)
  // Reset first to avoid stale stamps from prior client; then stamp if any sig exists.
  resetSigArea(1);resetSigArea(2);
  var sigs=getSigs();
  if(!sigs.length&&_d.sigId)throw new Error('the '+period+' invoice for '+clientName+' was signed with a signature that has since been deleted. Re-sign it on the invoice before sending or downloading it.');
  if(sigs.length){
    // Replay the signature this invoice was certified with. sigs[0] is only a fallback for records saved
    // before the id was stored.
    var _want=_d.sigId&&sigs.find(function(x){return x&&String(x.id)===String(_d.sigId);});
    if(_d.sigId&&!_want)throw new Error('the '+period+' invoice for '+clientName+' was signed with a signature that has since been deleted. Re-sign it on the invoice before sending or downloading it.');
    var _use=_want||sigs[0];
    stampSignatureData(1,_use.data,_use.id);
    if(hc)stampSignatureData(2,_use.data,_use.id);
  }
  await new Promise(function(r){setTimeout(r,150);});
}

// EMAIL AUDIT LOG — HIPAA accounting of disclosures: one entry per PHI-bearing email, in localStorage and
// App Insights, downloadable as CSV from Settings > Email Audit Log.
function getEmailAuditLog(){try{return JSON.parse(_store.getItem('lhca_email_audit')||'[]');}catch(e){return[];}}
function saveEmailAuditLog(arr){
  // Cap at 1000 entries to avoid unbounded growth
  if(arr.length>1000)arr=arr.slice(-1000);
  try{_store.setItem('lhca_email_audit',JSON.stringify(arr));}catch(e){console.error('Audit log save failed:',e);}
}
function renderEmailAuditTable(){
  var wrap=document.getElementById('emailAuditTableWrap');if(!wrap)return;
  // Instant render from LS cache, then refresh from DB (source of truth)
  _renderEmailAuditTableFromArray(getEmailAuditLog());
  fetch(API_BASE+'/audit-events?type=email_send&limit=1000',{headers:apiHeaders()})
    .then(function(r){if(!r.ok)throw new Error('HTTP '+r.status);return r.json();})
    .then(function(rows){
      // Unpack metadata blob back into the rendering shape
      var unpacked=rows.map(function(ev){
        try{var m=JSON.parse(ev.metadata||'{}');m.timestamp=m.timestamp||ev.created_at;return m;}
        catch(e){return {timestamp:ev.created_at,recipient:'(parse error)',success:false};}
      });
      _renderEmailAuditTableFromArray(unpacked);
    })
    .catch(function(e){console.error('Email audit DB fetch failed (using LS cache):',e);});
}
function _renderEmailAuditTableFromArray(arr){
  var wrap=document.getElementById('emailAuditTableWrap');if(!wrap)return;
  if(!arr.length){wrap.innerHTML='<div style="padding:14px;color:#5B5B5B;text-align:center;">No log entries yet.</div>';return;}
  var rows=arr.slice().reverse().map(function(r){
    var dt=new Date(r.timestamp);var when=dt.toLocaleDateString()+' '+dt.toLocaleTimeString([],{hour:'2-digit',minute:'2-digit'});
    var clientList=Array.isArray(r.clientNames)?r.clientNames.join(', '):'';
    var statusIcon=r.success?'<span style="color:#166534;">✓</span>':'<span style="color:#B91C1C;">✗</span>';
    var detail=r.success?'Sent':('Failed: '+esc((r.errorMsg||'').toString().slice(0,80)));
    return '<tr>'+
      '<td style="padding:6px 8px;">'+statusIcon+'</td>'+
      '<td style="padding:6px 8px;white-space:nowrap;">'+when+'</td>'+
      '<td style="padding:6px 8px;">'+esc(r.recipient||'')+'</td>'+
      '<td style="padding:6px 8px;">'+esc(r.caseworkerName||'')+'</td>'+
      '<td style="padding:6px 8px;white-space:nowrap;">'+esc(r.billingPeriod||'')+'</td>'+
      '<td style="padding:6px 8px;text-align:center;">'+(parseInt(r.attachmentCount,10)||0)+'</td>'+
      '<td style="padding:6px 8px;">'+esc(clientList)+'</td>'+
      '<td style="padding:6px 8px;color:'+(r.success?'#166534':'#B91C1C')+';">'+detail+'</td>'+
    '</tr>';
  }).join('');
  wrap.innerHTML='<table style="width:100%;border-collapse:collapse;font-size:11px;">'+
    '<thead style="background:#F3F3F3;position:sticky;top:0;"><tr>'+
      '<th style="padding:6px 8px;text-align:left;border-bottom:1px solid #C8C8C8;"></th>'+
      '<th style="padding:6px 8px;text-align:left;border-bottom:1px solid #C8C8C8;">When</th>'+
      '<th style="padding:6px 8px;text-align:left;border-bottom:1px solid #C8C8C8;">Recipient</th>'+
      '<th style="padding:6px 8px;text-align:left;border-bottom:1px solid #C8C8C8;">Caseworker</th>'+
      '<th style="padding:6px 8px;text-align:left;border-bottom:1px solid #C8C8C8;">Period</th>'+
      '<th style="padding:6px 8px;text-align:center;border-bottom:1px solid #C8C8C8;">#</th>'+
      '<th style="padding:6px 8px;text-align:left;border-bottom:1px solid #C8C8C8;">Clients</th>'+
      '<th style="padding:6px 8px;text-align:left;border-bottom:1px solid #C8C8C8;">Status</th>'+
    '</tr></thead><tbody>'+rows+'</tbody></table>';
}

function downloadEmailAuditCSV(){
  // Pull canonical history from DB (HIPAA requirement: complete and authoritative)
  fetch(API_BASE+'/audit-events?type=email_send&limit=1000',{headers:apiHeaders()})
    .then(function(r){if(!r.ok)throw new Error('HTTP '+r.status);return r.json();})
    .then(function(rows){
      var arr=rows.map(function(ev){
        try{var m=JSON.parse(ev.metadata||'{}');m.timestamp=m.timestamp||ev.created_at;return m;}
        catch(e){return {timestamp:ev.created_at,recipient:'(parse error)',success:false};}
      });
      if(!arr.length){showAlert('No audit log entries to download.');return;}
      _doEmailAuditCSVDownload(arr);
    })
    .catch(function(e){
      // Fall back to LS cache if DB unreachable
      console.error('Email audit DB fetch failed, using LS cache:',e);
      var arr=getEmailAuditLog();
      if(!arr.length){showAlert('No audit log entries to download.');return;}
      _doEmailAuditCSVDownload(arr);
    });
}
function _doEmailAuditCSVDownload(arr){
  // Excel/Sheets evaluate a cell beginning = + - @ or tab. This file is a HIPAA disclosure register
  // whose cells carry operator-typed names and Graph error text, so neutralise the lead character.
  function csvEscape(v){
    var s=String(v==null?'':v);
    if(/^[=+\-@\t\r]/.test(s))s="'"+s;
    return /[",\n]/.test(s)?'"'+s.replace(/"/g,'""')+'"':s;
  }
  var header=['Timestamp','SentBy','Type','Recipient','CaseworkerName','BillingPeriod','AttachmentCount','ClientNames','Success','ErrorMsg'].join(',');
  var lines=arr.map(function(r){return [
    r.timestamp,r.sentBy,r.type,r.recipient,r.caseworkerName,r.billingPeriod,r.attachmentCount,(r.clientNames||[]).join('; '),r.success?'YES':'NO',r.errorMsg||''
  ].map(csvEscape).join(',');});
  // /audit-events caps at 1000 rows with no paging, so say on the file itself that the oldest entries may
  // be missing.
  var truncated=(arr.length>=1000);
  var csv=header+'\n'+lines.join('\n')+
    (truncated?'\n\n"WARNING: this export hit the 1000-record limit and is INCOMPLETE — disclosures older than the newest 1000 are NOT included."':'');
  var blob=new Blob([csv],{type:'text/csv;charset=utf-8;'});
  var url=URL.createObjectURL(blob);
  var a=document.createElement('a');a.href=url;
  a.download='email_audit_log_'+_localYmd()+'.csv';
  document.body.appendChild(a);a.click();document.body.removeChild(a);
  setTimeout(function(){URL.revokeObjectURL(url);},2000);
}

function logEmailSend(entry){
  // entry: { recipient, caseworkerName, billingPeriod, clientNames[], attachmentCount, sentBy, success, errorMsg?, cc? }
  var record=Object.assign({
    timestamp:new Date().toISOString(),
    sentBy:currentUserEmail()   // window.signedInEmail is never assigned anywhere — this logged "unknown" for every disclosure
  },entry);
  // HIPAA-critical — persist to DB FIRST, then mirror to LS as display cache
  var summary='Email to '+(record.recipient||'?')+' · '+((record.clientNames||[]).length)+' client'+((record.clientNames||[]).length===1?'':'s')+' · '+(record.success?'sent':'failed');
  // D13: this DB write is the authoritative HIPAA record (LS is a display cache), so check r.ok and surface
  // a failure loudly.
  var doAudit=function(){
    return fetch(API_BASE+'/audit-events',{
      method:'POST',
      headers:apiHeaders(),
      body:JSON.stringify({
        event_type:'email_send',
        actor:record.sentBy,
        target_type:record.caseworkerName?'caseworker':'',
        target_id:record.caseworkerName||'',
        summary:summary,
        metadata:JSON.stringify(record)
      })
    }).then(function(r){if(!r.ok)throw new Error('HTTP '+r.status);return r;});
  };
  doAudit().catch(function(e){
    console.error('Email audit DB write failed:',e);
    _showSaveStatus('failed','HIPAA email-audit record not saved to server ('+(e&&e.message?e.message:'network error')+')',doAudit);
  });
  // Mirror to LS for instant display (keep as cache only — DB is source of truth)
  var arr=getEmailAuditLog();arr.push(record);saveEmailAuditLog(arr);
  // App Insights for centralized observability
  try{aiTrack('PHIEmailSend',{
    recipient:record.recipient,
    caseworker:record.caseworkerName,
    period:record.billingPeriod,
    clientCount:(record.clientNames||[]).length,
    success:String(record.success),
    errorMsg:record.errorMsg||''
  });}catch(e){}
  return record;
}

// Records a send's outcome on the server and copies it into the browser; resolves true once the server
// holds Submitted. A failed write shows a red Retry (else it stays Draft and goes out twice); meanwhile
// the server shows the send as unconfirmed, never as unsent.
async function recordSendOutcome(attemptId,outcome,result,names,period,to){
  var err=result&&!result.ok?String(result.err||result.status||'unknown'):'';
  var rows=await recordInvoiceSend(attemptId,outcome,err);
  if(rows){applyInvoiceSendRows(rows);return rows;}
  var retry=function(){
    return recordInvoiceSend(attemptId,outcome,err).then(function(r){
      if(!r)throw new Error('still not recorded');
      applyInvoiceSendRows(r);if(_billingPageOpen())renderBillingPage();
    });
  };
  _showSaveStatus('failed','Invoice send result for '+names.join(', ')+' ('+period+') — not recorded on the server',retry);
  return null;
}
function _alertSendUncertain(names,period,to){
  showAlert('We couldn’t confirm whether the email to '+to+' went out (the connection dropped while it was sending).\n\n'+
    'Invoice'+(names.length>1?'s':'')+' for '+period+':\n• '+names.join('\n• ')+
    '\n\nDo NOT send '+(names.length>1?'them':'it')+' again yet. Open Outlook → Sent Items:\n'+
    '• If the email is there, mark it “Sent” on the Billing page.\n'+
    '• If it is not, mark it “Not sent”, then send again.',
    {title:'Send not confirmed',danger:true});
}
function _alertEmailedNotRecorded(names,period,to){
  showAlert('The invoice'+(names.length>1?'s were':' was')+' emailed to '+to+', but '+(names.length>1?'they are':'it is')+
    ' NOT recorded as Submitted on the server:\n\n• '+names.join('\n• ')+
    '\n\nDo not send '+(names.length>1?'them':'it')+' again. Use Retry on the red notice, or set the status to Submitted once the connection is back.',
    {title:'Emailed, but not recorded',danger:true});
}

// ── Email tone helpers (personalized but SAFE — never asserts a fact that could be wrong) ──
// Date-aware sign-off: only fires on unambiguous, always-correct windows; otherwise "Thanks,".
function _emailClose(){
  var d=new Date();
  if(d.getMonth()===0 && d.getDate()<=3) return 'Happy New Year,';
  if(d.getDay()===4 || d.getDay()===5) return 'Have a great weekend,';
  return 'Thanks,';
}
// Deterministic index from a string — STABLE for a given caseworker+month (so a resend
// matches), but different across caseworkers so a batch doesn't read identically to all.
function _emailSeed(s,n){var h=5381;for(var i=0;i<(s||'').length;i++)h=((h*33)^s.charCodeAt(i))>>>0;return h%n;}
// Occasional "here and there" appreciation line (~1 in 3), keyed off the same seed.
function _apprecLine(seed,plural){return _emailSeed(seed+'|a',3)===0?(' I appreciate your help with '+(plural?'these':'this')+', as always.'):'';}
// Standard sign-off block with the date-aware close.
function _emailSig(){return '<p>'+_emailClose()+'<br><b>Thomas Jaboro</b><br>Liberty Home Care Assistance<br>(248) 291-4106</p>';}

// ── Send single invoice email ─────────────────────────────────
// Shows who the invoice is about to go to. An email cannot be unsent.
function _confirmInvoiceTo(recName,printed,bp,cw,to){
  var onForm=((document.getElementById('worker')||{}).value||'').trim(), notes=[];
  if(printed&&_cwNameKey(printed)!==_cwNameKey(recName))notes.push('the invoice is made out to “'+printed+'”');
  if(onForm&&cw.name&&_cwNameKey(onForm)!==_cwNameKey(cw.name))notes.push('the invoice names “'+onForm+'” as the caseworker');
  return new Promise(function(res){
    showConfirm('Email '+recName+'’s '+(bp||'')+' invoice to:\n\n'+(cw.name||'Caseworker')+'\n'+to+
      (notes.length?'\n\nCheck first:\n• '+notes.join('\n• '):''),
      function(){res(true);},{title:'Send this invoice?',okText:'Send',danger:false,onCancel:function(){res(false);}});
  });
}
async function sendEmail(){
  var cn=document.getElementById('clientName').value.trim();
  // cn is what prints on the PDF; forClient is whose record this invoice belongs to. They are not
  // the same thing — the name on the form is editable — so capture the record before any gap.
  var forClient=activeProfileName;
  // The open client's key: every read and write below goes to this person, a namesake never.
  var ref=forClient?_curRef():_clientRef(cn);
  if(!isInvoiceAdmin()){showAlert('Only the account owner can email invoices.');return;}
  // Every check, the save and the status use the open record; cn only prints.
  var recName=_nameNow(ref)||forClient||cn;
  // Only Active clients are invoiced; In Progress (stored 'inactive'), Lost and Terminated never are,
  // matching every bulk surface.
  if(recName&&isCarrierClient(_recOf(ref))){showAlert('This is a managed-care (carrier) client — invoices are handled in the carrier’s software, so there is nothing to email here.');return;}
  if(recName&&!isInvoiceableStatus(_recOf(ref))){showAlert('“'+recName+'” is not an Active client, so this invoice should not be sent to MDHHS. Set the client Active first if service has started.',{title:'Not an invoiceable client'});return;}
  var bp=_canonFormPeriod(); if(!bp)return;
  // What is on screen now is what gets sent; if the form changes before the PDF is made, nothing is sent.
  var _formAtStart=JSON.stringify(captureFullInvoice());
  // The recipient is always this client's caseworker on file, never an address left on the form.
  var cwTo=_clientCaseworker(_recOf(ref)||{})||{}, ae=(cwTo.email||'').trim();
  var w=cwTo.name||document.getElementById('worker').value.trim();
  // Validate before sending so we don't email blank/incomplete invoices
  if(recName&&bp){
    var profSE=_recOf(ref)||{};
    var invSE=_findInv(profSE.invoices,bp);
    var cwRecSE=_clientCaseworker(profSE)||{};
    // Validate what will be SENT: the live form the PDF is built from, not the stored invoice. Status is
    // forced to 'draft' because validateInvoiceForSend skips submitted/paid, and a re-send must be checked.
    var _liveSE={ billingPeriod:bp, status:'draft', data:captureFullInvoice() };
    var issuesSE=validateInvoiceForSend(recName,profSE,_liveSE,cwRecSE);
    if(issuesSE.length){
      var proceed=false;
      await new Promise(function(res){
        showConfirm(
          'This invoice has issues:\n\n• '+issuesSE.join('\n• ')+'\n\nSend anyway?',
          function(){proceed=true;res();},
          {title:'Invoice Has Issues',okText:'Send Anyway',danger:true,onCancel:function(){res();}}
        );
      });
      if(!proceed)return;
    }
  }
  if(ae&&!(await _confirmInvoiceTo(recName,cn,bp,cwTo,ae)))return;
  // forClient was captured before the dialog above, a real gap: Back/Forward reassigns activeProfileName
  // with no click. This path sends a document out of the building, so don't guess.
  if(forClient&&!stillOn('client',ref)){
    showAlert('The open client changed while this invoice was being prepared. Nothing has been sent.\n\nReopen “'+forClient+'” and send again.',
      {title:'Client changed'});
    return;
  }
  if(!ae){showAlert('No caseworker email on file. Add an email to the caseworker record from the Caseworkers page.');return;}
  if(!spToken){
    showConfirm('Sign in with your Microsoft account to send email via Outlook?\n\nClicking Sign In will redirect you to authenticate.',function(){signIn();},{title:'Sign In Required',okText:'Sign In',danger:false});
    return;
  }
  var btn=document.getElementById('sendEmailInvBtn');
  if(btn){btn.disabled=true;btn.textContent='Generating PDF…';}
  try{
    var _pin=null;   // the saved version the PDF is made from
    // Persist the form before sending, so the saved record matches what the caseworker received.
    if(forClient&&bp){
      var rSE=_recOf(ref);
      if(rSE){
        if(!rSE.invoices)rSE.invoices=[];
        var idxSE=rSE.invoices.indexOf(_findInv(rSE.invoices,bp));
        var snapshot=captureFullInvoice();
        if(idxSE>=0){
          var existing=rSE.invoices[idxSE];
          if(_invFormStale(ref,existing)){
            if(btn){btn.disabled=false;btn.textContent='✉ Email Worker';}
            showAlert('Someone else changed this invoice after you opened it. Nothing has been sent.\n\nReopen the invoice, check it, then send.',{title:'Invoice changed'});
            return;
          }
          if(existing.status!=='paid'){
            rSE.invoices[idxSE]=Object.assign({},existing,{savedAt:new Date().toLocaleString(),data:snapshot});
          }
        } else {
          rSE.invoices.unshift({billingPeriod:bp,savedAt:new Date().toLocaleString(),status:'draft',invoiceNote:'',data:snapshot});
        }
        saveClients(getClients()); _invFormFrom(ref,_findInv(rSE.invoices,bp));
        // Nothing leaves the building until the server holds this exact invoice.
        var saveErr=null;
        try{ await saveProfileSP(_nameNow(ref)||forClient,rSE); }catch(e){ saveErr=e; }
        if(!saveErr){
          var _sv=_findInv((_recOf(ref)||{}).invoices,bp);
          if(!_sv||!_sv.dbId||_sv._conflict)saveErr=new Error('the server did not confirm the invoice');
          else _pin=_sendPin(_sv,_recOf(ref));
        }
        if(saveErr){
          if(btn){btn.disabled=false;btn.textContent='✉ Email Worker';}
          showAlert('Nothing was sent. The invoice has to be saved before it is emailed, and the save failed:\n\n'+
            (saveErr.message||'unknown error')+'\n\n'+(_isConflict(saveErr)
              ? 'Someone else changed this client or invoice. Reload, check the invoice, then send again.'
              : 'Check your connection, then send again.'),
            {title:'Invoice not sent',danger:true});
          return;
        }
      }
    }
    var base64=await _withInvoiceForm(function(){
      if((forClient&&!stillOn('client',ref))||JSON.stringify(captureFullInvoice())!==_formAtStart) return null;
      return captureInvoicePDF();
    });
    if(!base64){
      if(btn){btn.disabled=false;btn.textContent='✉ Email Worker';}
      showAlert('The invoice on screen changed while it was being saved. Nothing has been sent.\n\nCheck the invoice, then send again.',{title:'Invoice changed'});
      return;
    }
    var fname=(cn||'Invoice').replace(/[^a-z0-9]/gi,'_')+'_'+(bp||'').replace('/','_')+'.pdf';
    var _mo=['January','February','March','April','May','June','July','August','September','October','November','December'];
    var _bpP=(bp||'').split('/');
    var bpLabel=(_bpP.length===2&&parseInt(_bpP[0],10)>=1&&parseInt(_bpP[0],10)<=12)?_mo[parseInt(_bpP[0],10)-1]+' '+_bpP[1]:bp;
    var wFirst=(w||'').split(/\s+/)[0];
    // Subject is exactly "INVOICE", as in the bulk send (agency direction): subjects sit unencrypted in logs
    // and previews, so the client name and period stay in the body.
    var subj='INVOICE';
    var body='<p>Hi'+(wFirst?' '+esc(wFirst):'')+',</p>'+
      '<p>Attached is the invoice for <b>'+esc(cn)+'</b> for <b>'+esc(bpLabel)+'</b>. Please review it at your convenience, and let me know if you have any questions or if anything needs adjusting.'+_apprecLine((ae||'')+'|'+(bp||''),false)+'</p>'+
      _emailSig();
    // Reserve the invoice on the server first (see claimInvoiceSend). A Submitted invoice is a deliberate re-send.
    var _invNow=_findInv((_recOf(ref)||{}).invoices,bp);
    if(!_invNow||!_invNow.dbId){
      if(btn){btn.disabled=false;btn.textContent='✉ Email Worker';}
      showAlert('Nothing was sent: this invoice is not saved on the server yet. Save it, then send again.',{title:'Invoice not sent',danger:true});
      return;
    }
    if(((_clientCaseworker(_recOf(ref)||{})||{}).email||'').trim().toLowerCase()!==ae.toLowerCase()){
      if(btn){btn.disabled=false;btn.textContent='✉ Email Worker';}
      showAlert('Nothing was sent: this client’s caseworker or their email changed while the invoice was being prepared. Check it, then send again.',{title:'Caseworker changed'});
      return;
    }
    var _nm={}; _nm[_invNow.dbId]=recName;
    var claim=await claimInvoiceSend([_pin||_sendPin(_invNow,_recOf(ref))],ae,_invNow.status==='submitted');
    if(!claim.ok){
      if(btn){btn.disabled=false;btn.textContent='✉ Email Worker';}
      showAlert('Nothing was sent.\n\n'+claimRefusalText(claim,_nm),{title:'Invoice not sent',danger:true});
      return;
    }
    if(btn)btn.textContent='Sending…';
    var result=await sendMailWithPDF(ae,subj,body,[{name:fname,base64:base64}]);
    // HIPAA audit log entry
    logEmailSend({
      type:'single',
      recipient:ae,
      caseworkerName:w||'(none)',
      billingPeriod:bp,
      clientNames:[recName],
      attachmentCount:1,
      success:!!result.ok,
      errorMsg:result.ok?null:(result.err||result.status||'unknown')
    });
    var _outcome=mailOutcome(result);
    var _rows=await recordSendOutcome(claim.attemptId,_outcome,result,[recName],bp,ae);
    if(_outcome==='uncertain'){
      renderOverviewPane();updateStats();
      _alertSendUncertain([recName],bp,ae);
    }else if(result.ok){
      aiTrack('InvoiceEmailed',{clientName:cn,billingPeriod:bp,recipient:ae});
      renderOverviewPane();updateStats();
      if(_rows!==null)showToast('✓ Email sent to '+ae+' — invoice marked Submitted');
      else _alertEmailedNotRecorded([recName],bp,ae);
    }else{
      var msg='Email failed to send.';
      if(result.status===401)msg='Authentication error (401) — please sign out and sign back in.';
      else if(result.status===403)msg='Permission denied (403) — sign out, sign back in, and accept the Mail.Send permission when prompted.';
      else if(result.err)msg='Error ('+( result.status||'?')+'):\n'+result.err.slice(0,300);
      showAlert(msg);
    }
  }catch(e){showAlert('Error generating PDF: '+e.message);}
  if(btn){btn.disabled=false;btn.textContent='✉ Email Worker';}
}
// The rate used until one is saved. $27.00 is the Michigan Home Help rate as of 2026-09; it is a
// fallback, not an authority — see stateRateIsDefault.
var STATE_RATE_DEFAULT='27.00';
// The government/state hourly rate billed on every invoice (NOT the caregiver pay rate).
// Configurable in Settings so the once-a-year rate change is a setting, not a code edit.
function stateRate(){ var v=(localStorage.getItem('lhca_state_rate')||'').trim(); return v||STATE_RATE_DEFAULT; }
// True when no rate was ever saved on this device and invoices use the built-in default, which looks
// identical on screen. Callers surface it; nothing blocks.
function stateRateIsDefault(){ return !(localStorage.getItem('lhca_state_rate')||'').trim(); }
// Bill every invoice at the state rate ($27): the state pays a flat provider rate. The client "Hourly
// Rate" field doesn't affect invoices. prof is kept for call-site compatibility.
function clientInvoiceRate(prof){
  return stateRate();
}
function saveStateRate(){
  var el=document.getElementById('stateRateInput'); if(!el)return;
  var raw=(el.value||'').replace(/[^0-9.]/g,'').trim();
  var n=parseFloat(raw);
  var st=document.getElementById('stateRateStatus');
  if(!raw||isNaN(n)||n<=0){ if(st){st.style.color='#B91C1C';st.textContent='Enter a valid rate';} return; }
  var val=n.toFixed(2);
  if(!isInvoiceAdmin()){ el.value=stateRate(); if(st){st.style.color='#B91C1C';st.textContent='Only the account owner can change the billing rate.';} return; }
  el.value=val;
  if(st){st.style.color='#5B5B5B';st.textContent='Saving…';}
  // This computer uses the new rate only once the server has it, so two computers never bill different rates.
  _pushSettings({state_rate:val}).then(function(){
    localStorage.setItem('lhca_state_rate',val);
    if(st){st.style.color='#166534';st.textContent='✓ Saved — $'+val+'/hr on all invoices';}
  },function(e){
    if(!st)return;
    st.style.color='#B91C1C';
    st.textContent='⚠ Not saved'+(e&&e.notSignedIn?': sign in first':' ('+((e&&e.message)||'error')+')')+'. Invoices still use $'+stateRate()+'/hr.';
  });
}
// ── App settings sync (state rate + agency) across the owner's devices ──
// Pushed on save and pulled on load (server is the source of truth). Returns a promise so callers report
// the real outcome: a failed push would be silently reverted on the next load.
function _pushSettings(obj){
  if(typeof _apiToken==='undefined' || !_apiToken || typeof API_BASE!=='string'){
    // Not signed in is the normal local-only state, not a sync failure — flag it so callers stay quiet.
    var _e=new Error('not signed in'); _e.notSignedIn=true; return Promise.reject(_e);
  }
  // Join the in-flight counter so a settings GET can't land between this POST and its LS write and
  // revert it (see the guard in loadSettingsAPI).
  return _trackRosterSave(
    fetch(API_BASE+'/settings',{method:'POST',headers:apiHeaders(),body:JSON.stringify(obj)})
      .then(async function(r){
        if(r.ok) return r;
        var j=null; try{ j=await r.json(); }catch(e){}
        throw new Error((j&&j.error)||('HTTP '+r.status));
      }));
}
function loadSettingsAPI(){
  var _t=_loadTicket();
  return fetch(API_BASE+'/settings',{headers:apiHeaders()})
    .then(function(r){ if(!r.ok)throw new Error('HTTP '+r.status); return r.json(); })
    .then(function(s){
      if(!s||typeof s!=='object') return;
      // Every other loader gates on this; settings did not, so a GET in flight could revert a rate
      // the owner had just saved. The state rate is stamped on every invoice.
      if(_loadStale(_t)) return;
      // Capture the baseline BEFORE overwriting local storage, or the dirty test compares the DOM
      // against the value it is about to be judged against.
      var _agBase={}; try{ _agBase=JSON.parse(localStorage.getItem('lhca_agency')||'{}'); }catch(e){}
      if(s.state_rate!=null && s.state_rate!=='') localStorage.setItem('lhca_state_rate', String(s.state_rate));
      if(s.agency && typeof s.agency==='object') localStorage.setItem('lhca_agency', JSON.stringify(s.agency));
      // Never repaint the agency form while it's being edited: there's no dirty tracking, so a late GET would
      // wipe typing and the next Save would persist the server's values.
      var _agDirty=false;
      try{
        // EXPLICIT map: 'ag-name'/'ag-id' are stored as agency_provider_name/agency_provider_id, which a string
        // replace gets wrong.
        var _AG_KEYS={ 'ag-name':'agency_provider_name', 'ag-id':'agency_provider_id',
                       'ag-phone':'agency_phone', 'ag-address':'agency_address',
                       'ag-city':'agency_city', 'ag-state':'agency_state', 'ag-zip':'agency_zip' };
        Object.keys(_AG_KEYS).forEach(function(id){
          var e=document.getElementById(id); if(!e)return;
          var was=_agBase[_AG_KEYS[id]]!=null?String(_agBase[_AG_KEYS[id]]):'';
          if(String(e.value||'')!==was) _agDirty=true;
        });
      }catch(e){}
      if(!_agDirty && typeof renderAgencySettings==='function' && document.getElementById('ag-name')) renderAgencySettings();
      // The rate box is independent of the agency form — gating it on _agDirty meant a stale rate
      // stayed on screen and could be pushed back over the server's newer one.
      var sr=document.getElementById('stateRateInput');
      if(sr && s.state_rate && document.activeElement!==sr) sr.value=String(s.state_rate);
    })
    .catch(function(e){ console.warn('Load settings failed (using local):', e); });
}
function copyMonth(){
  var bp=document.getElementById('billingPeriod').value.trim();if(!bp||bp.length<7){showAlert('Enter a billing period first (MM/YYYY).');return;}
  var pts=bp.split('/'),m=parseInt(pts[0]),y=parseInt(pts[1]);m++;if(m>12){m=1;y++;}
  var newBP=String(m).padStart(2,'0')+'/'+y;
  // Smart fill: capture current task state to carry forward
  var states=captureStates();
  var cn=document.getElementById('clientName').value;
  var mid=((activeProfileName&&curClient())||{}).medicaidId||document.getElementById('medicaidId').value;
  var hr=document.getElementById('hourlyRate').value;
  var bt=document.getElementById('billTo').value; // carries forward the address string
  var wk=document.getElementById('worker').value;
  var hc=document.getElementById('showComplex').checked;
  // If current form has no billing period set yet, try pulling from most recent saved invoice
  if(!bp&&activeProfileName){
    var prof=curClient();
    if(prof&&prof.invoices&&prof.invoices.length){
      var latest=prof.invoices[0];
      if(latest.data&&latest.data.tasks)states=latest.data.tasks;
    }
  }
  ['svcHH','svcMM','cplxHH','cplxMM','p1HH','p1MM','grandHH','grandMM'].forEach(function(id){var e=document.getElementById(id);if(e)e.value='';});
  var T2=today();
  document.getElementById('billingPeriod').value=newBP;document.getElementById('billingPeriod2').value=newBP;
  document.getElementById('clientName').value=cn;document.getElementById('clientName2').value=cn;
  document.getElementById('medicaidId').value=mid;
  document.getElementById('hourlyRate').value=stateRate();document.getElementById('billTo').value=bt;
  document.getElementById('worker').value=wk;document.getElementById('worker2').value=wk;
  document.getElementById('dateSubmitted').value=T2;document.getElementById('sigDate1').value=T2;document.getElementById('sigDate2').value=T2;
  document.getElementById('showComplex').checked=hc;toggleComplex();
  rebuild(daysIn(String(m).padStart(2,'0'),String(y)));applyStates(states);resetSigArea(1);resetSigArea(2);
}

//  SIGNATURE (multi-sig from Settings)
function initSigCanvas(){
  sigCanvas=document.getElementById('sigCanvas');sigCtx=sigCanvas.getContext('2d');sigCtx.strokeStyle='#000';sigCtx.lineWidth=2;sigCtx.lineCap='round';sigCtx.lineJoin='round';
  function gp(e){var r=sigCanvas.getBoundingClientRect(),src=e.touches?e.touches[0]:e;return{x:src.clientX-r.left,y:src.clientY-r.top};}
  sigCanvas.addEventListener('mousedown',function(e){sigDrawing=true;var p=gp(e);sigCtx.beginPath();sigCtx.moveTo(p.x,p.y);});
  sigCanvas.addEventListener('mousemove',function(e){if(!sigDrawing)return;var p=gp(e);sigCtx.lineTo(p.x,p.y);sigCtx.stroke();});
  sigCanvas.addEventListener('mouseup',function(){sigDrawing=false;});sigCanvas.addEventListener('mouseleave',function(){sigDrawing=false;});
  sigCanvas.addEventListener('touchstart',function(e){e.preventDefault();sigDrawing=true;var p=gp(e);sigCtx.beginPath();sigCtx.moveTo(p.x,p.y);},{passive:false});
  sigCanvas.addEventListener('touchmove',function(e){e.preventDefault();if(!sigDrawing)return;var p=gp(e);sigCtx.lineTo(p.x,p.y);sigCtx.stroke();},{passive:false});
  sigCanvas.addEventListener('touchend',function(){sigDrawing=false;});
}
function placeSignature(target){
  pendingSigTarget=target;
  var sigs=getSigs();
  if(!sigs.length){openAddSigModal();return;}
  if(sigs.length===1){stampSignatureData(target,sigs[0].data,sigs[0].id);return;}
  var list=document.getElementById('pickSigList');list.innerHTML='';
  sigs.forEach(function(s,i){
    var item=document.createElement('div');item.style.cssText='display:flex;align-items:center;gap:10px;padding:8px;border:1px solid #DDDDDD;border-radius:6px;cursor:pointer;';
    item.innerHTML='<img src="'+safeImgSrc(s.data)+'" style="max-height:26px;max-width:140px;"><span style="font-size:12px;color:#222222;">'+esc(s.label||'Signature '+(i+1))+'</span>';
    item.addEventListener('click',function(){stampSignatureData(target,s.data,s.id);document.getElementById('pickSigModal').classList.remove('open');});
    list.appendChild(item);
  });
  document.getElementById('pickSigModal').classList.add('open');
}
function stampSignatureData(target,dataUrl,sigId){
  var area=document.getElementById('sigArea'+target);if(!area)return;
  var img=document.createElement('img');img.src=dataUrl;img.className='sig-stamp';img.title='Click to clear';img.id='sigArea'+target;
  // Record WHICH signature this is, so a reprint uses it rather than sigs[0].
  if(sigId)img.setAttribute('data-sig-id',String(sigId));
  img.addEventListener('click',function(){resetSigArea(target);});area.parentNode.replaceChild(img,area);
}
function resetSigArea(t){var a=document.getElementById('sigArea'+t);if(!a)return;var ph=document.createElement('div');ph.id='sigArea'+t;ph.className='sig-placeholder';ph.textContent='Click to place signature';ph.addEventListener('click',function(){placeSignature(t);});a.parentNode.replaceChild(ph,a);}
// Trim a canvas to its non-transparent content (tight bounding box + small padding).
// Returns a data URL, or null if canvas is fully transparent.
function trimCanvasToContent(canvas,padding){
  padding=padding==null?4:padding;
  var w=canvas.width,h=canvas.height;
  var ctx=canvas.getContext('2d');
  var imgData;try{imgData=ctx.getImageData(0,0,w,h).data;}catch(e){return null;}
  var minX=w,minY=h,maxX=-1,maxY=-1;
  for(var y=0;y<h;y++){
    for(var x=0;x<w;x++){
      var idx=(y*w+x)*4;
      // alpha threshold OR non-white pixel (covers white-background canvases too)
      if(imgData[idx+3]>10&&!(imgData[idx]>240&&imgData[idx+1]>240&&imgData[idx+2]>240)){
        if(x<minX)minX=x;if(x>maxX)maxX=x;
        if(y<minY)minY=y;if(y>maxY)maxY=y;
      }
    }
  }
  if(maxX<0)return null;
  minX=Math.max(0,minX-padding);minY=Math.max(0,minY-padding);
  maxX=Math.min(w-1,maxX+padding);maxY=Math.min(h-1,maxY+padding);
  var nw=maxX-minX+1,nh=maxY-minY+1;
  var crop=document.createElement('canvas');crop.width=nw;crop.height=nh;
  // Fill white background so PDFs don't show transparency artifacts
  var cctx=crop.getContext('2d');cctx.fillStyle='#fff';cctx.fillRect(0,0,nw,nh);
  cctx.drawImage(canvas,minX,minY,nw,nh,0,0,nw,nh);
  return crop.toDataURL('image/png');
}

// Async version for stored data URLs (used at PDF embed time for legacy padded sigs)
// Returns { dataUrl, w, h } — natural dimensions of the cropped image
function cropDataURL(dataUrl){
  return new Promise(function(resolve){
    if(!dataUrl){resolve(null);return;}
    var img=new Image();
    img.onload=function(){
      var c=document.createElement('canvas');c.width=img.width;c.height=img.height;
      c.getContext('2d').drawImage(img,0,0);
      var trimmed=trimCanvasToContent(c,4);
      if(!trimmed){resolve({dataUrl:dataUrl,w:img.width,h:img.height});return;}
      // Load the trimmed image to get its dimensions
      var t=new Image();
      t.onload=function(){resolve({dataUrl:trimmed,w:t.width,h:t.height});};
      t.onerror=function(){resolve({dataUrl:trimmed,w:img.width,h:img.height});};
      t.src=trimmed;
    };
    img.onerror=function(){resolve(null);};
    img.src=dataUrl;
  });
}

function confirmSig(){
  var data=sigCanvas.toDataURL('image/png'),blank=document.createElement('canvas');blank.width=sigCanvas.width;blank.height=sigCanvas.height;
  if(blank.toDataURL()===data){showAlert('Please draw your signature first.');return;}
  var trimmed=trimCanvasToContent(sigCanvas,4);if(trimmed)data=trimmed;
  var label=document.getElementById('sigLabel').value.trim()||'Signature';
  var id=sigId();
  var sigs=getSigs();sigs.push({id:id,label:label,data:data});saveSigsLS(sigs);
  // D6/D12: identity comes from Easy Auth (apiHeaders), NOT the Graph token —
  // persist unconditionally and surface a failure/retry instead of saving to LS only.
  trackSave('signature',function(){
    return fetch(API_BASE+'/signatures',{method:'POST',headers:apiHeaders(),body:JSON.stringify({id:id,label:label,data_url:data})})
      .then(function(r){if(!r.ok)throw new Error('HTTP '+r.status);return r;});
  });
  closeSigModal();
  if(pendingSigTarget!==null){stampSignatureData(pendingSigTarget,data);}
  if(document.getElementById('page-settings').classList.contains('active'))renderSigSettings();
}
function clearSigPad(){if(sigCtx)sigCtx.clearRect(0,0,sigCanvas.width,sigCanvas.height);}
function closeSigModal(){document.getElementById('sigModal').classList.remove('open');}

// ── Signature modal tab switching ────────────────────────────────
function switchSigTab(tab){
  var panes={draw:'sigPaneDraw',type:'sigPaneType',upload:'sigPaneUpload'};
  var tabs={draw:'sigTabDraw',type:'sigTabType',upload:'sigTabUpload'};
  Object.keys(panes).forEach(function(k){
    var p=document.getElementById(panes[k]);if(p)p.style.display=(k===tab?'':'none');
    var t=document.getElementById(tabs[k]);if(t){
      var active=(k===tab);
      t.style.cssText='flex:1;padding:7px;border:none;cursor:pointer;font-size:13px;font-family:inherit;background:'+(active?'#222222':'#F3F3F3')+';color:'+(active?'#fff':'#222222')+';';
    }
  });
  if(tab==='type'){previewCursiveSig();}
}

// ── Upload signature handling ───────────────────────────────────
window._sigUploadOriginal=null; // raw uploaded image (HTMLImageElement)
function handleSigUpload(ev){
  var file=ev.target.files&&ev.target.files[0];
  if(!file)return;
  if(!/^image\//.test(file.type)){showAlert('Please choose an image file (PNG or JPG).');return;}
  var hint=document.getElementById('sigUploadHint');if(hint)hint.textContent=file.name;
  var reader=new FileReader();
  reader.onload=function(e){
    var img=new Image();
    img.onload=function(){window._sigUploadOriginal=img;rerenderSigUpload();};
    img.onerror=function(){showAlert('Could not load that image. Try a different file.');};
    img.src=e.target.result;
  };
  reader.readAsDataURL(file);
}

// Re-render preview using current settings (line removal toggle)
function rerenderSigUpload(){
  var img=window._sigUploadOriginal;if(!img)return;
  var removeLine=document.getElementById('sigUploadRemoveLine').checked;
  var c=document.createElement('canvas');c.width=img.width;c.height=img.height;
  var ctx=c.getContext('2d');
  ctx.fillStyle='#fff';ctx.fillRect(0,0,c.width,c.height); // flatten transparency to white bg
  ctx.drawImage(img,0,0);
  if(removeLine)removeHorizontalLinesFromCanvas(c);
  var trimmed=trimCanvasToContent(c,8);
  // Draw trimmed result into preview canvas
  var preview=document.getElementById('sigUploadCanvas');
  var pctx=preview.getContext('2d');
  pctx.clearRect(0,0,preview.width,preview.height);
  pctx.fillStyle='#fff';pctx.fillRect(0,0,preview.width,preview.height);
  if(trimmed){
    var pImg=new Image();
    pImg.onload=function(){
      // Fit preserving aspect ratio inside 390x80 preview
      var sx=preview.width/pImg.width,sy=preview.height/pImg.height;
      var s=Math.min(sx,sy,1);
      var dw=pImg.width*s,dh=pImg.height*s;
      pctx.drawImage(pImg,(preview.width-dw)/2,(preview.height-dh)/2,dw,dh);
      window._sigUploadProcessed=trimmed;
    };
    pImg.src=trimmed;
  } else {
    pctx.fillStyle='#aaa';pctx.font='12px Arial';
    pctx.fillText('Image looks empty after processing.',10,40);
    window._sigUploadProcessed=null;
  }
}

// Detect rows that are mostly dark (a horizontal line) and clear them.
// Used to strip signature lines from scanned signatures.
function removeHorizontalLinesFromCanvas(c){
  var ctx=c.getContext('2d'),w=c.width,h=c.height;
  var data;try{data=ctx.getImageData(0,0,w,h);}catch(e){return;}
  var px=data.data;
  // For each row, count dark pixels (R+G+B < 300, alpha > 100)
  for(var y=0;y<h;y++){
    var dark=0;
    for(var x=0;x<w;x++){
      var i=(y*w+x)*4;
      if(px[i+3]>100&&(px[i]+px[i+1]+px[i+2])<300)dark++;
    }
    // Heuristic: row is a "line" if >=50% of its pixels are dark
    if(dark>=w*0.5){
      // Erase this row + 2px above/below (typical line is 1-3px tall)
      for(var dy=-2;dy<=2;dy++){
        var yy=y+dy;if(yy<0||yy>=h)continue;
        for(var x2=0;x2<w;x2++){
          var i2=(yy*w+x2)*4;
          px[i2]=255;px[i2+1]=255;px[i2+2]=255;px[i2+3]=255;
        }
      }
    }
  }
  ctx.putImageData(data,0,0);
}

function confirmUploadedSig(){
  var data=window._sigUploadProcessed;
  if(!data){showAlert('Please upload an image first.');return;}
  var label=document.getElementById('sigLabel').value.trim()||'Uploaded Signature';
  var id=sigId();
  var sigs=getSigs();sigs.push({id:id,label:label,data:data});saveSigsLS(sigs);
  // D6/D12: identity comes from Easy Auth (apiHeaders), NOT the Graph token —
  // persist unconditionally and surface a failure/retry instead of saving to LS only.
  trackSave('signature',function(){
    return fetch(API_BASE+'/signatures',{method:'POST',headers:apiHeaders(),body:JSON.stringify({id:id,label:label,data_url:data})})
      .then(function(r){if(!r.ok)throw new Error('HTTP '+r.status);return r;});
  });
  closeSigModal();
  if(pendingSigTarget!==null){stampSignatureData(pendingSigTarget,data);}
  if(document.getElementById('page-settings').classList.contains('active'))renderSigSettings();
}

// ── Cursive typed signature preview ──────────────────────────────
function previewCursiveSig(){
  var name=(document.getElementById('sigTypeName')||{}).value||'';
  var fontSel=document.getElementById('sigTypeFont');
  var fontFamily=fontSel?fontSel.value:'Caveat';
  var tc=document.getElementById('sigTypeCanvas');if(!tc)return;
  var ctx=tc.getContext('2d');
  ctx.clearRect(0,0,tc.width,tc.height);
  if(!name)return;
  // Real-signature fonts (Allura, Italianno, Great Vibes) need larger sizes to read well
  var sizeBoost=(fontFamily==='Allura'||fontFamily==='Italianno'||fontFamily==='Great Vibes'||fontFamily==='Mr Dafoe')?1.25:1.0;
  // Cedarville Cursive renders smaller naturally — boost it for legibility
  if(fontFamily==='Cedarville Cursive')sizeBoost=1.4;
  var fontSize=Math.min(56,Math.max(32,Math.floor(tc.width*0.11*sizeBoost)));
  ctx.font=fontSize+'px "'+fontFamily+'", cursive';
  ctx.fillStyle='#000';
  ctx.textBaseline='middle';
  var metrics=ctx.measureText(name);
  if(metrics.width>tc.width-16){
    fontSize=Math.floor(fontSize*(tc.width-16)/metrics.width);
    ctx.font=fontSize+'px "'+fontFamily+'", cursive';
    metrics=ctx.measureText(name);
  }
  var x=Math.max(8,(tc.width-metrics.width)/2);
  ctx.fillText(name,x,tc.height/2);
}

// ── Save cursive typed signature ──────────────────────────────────
function confirmTypedSig(){
  var name=(document.getElementById('sigTypeName')||{}).value.trim();
  if(!name){showAlert('Please type your name first.');return;}
  var tc=document.getElementById('sigTypeCanvas');
  var blank=document.createElement('canvas');blank.width=tc.width;blank.height=tc.height;
  if(blank.toDataURL()===tc.toDataURL()){showAlert('Please type your name first.');return;}
  // Trim padding around the typed text — keeps the signature tight when embedded in PDF
  var data=trimCanvasToContent(tc,4)||tc.toDataURL('image/png');
  var label=document.getElementById('sigLabel').value.trim()||name;
  var id=sigId();
  var sigs=getSigs();sigs.push({id:id,label:label,data:data});saveSigsLS(sigs);
  // D6/D12: identity comes from Easy Auth (apiHeaders), NOT the Graph token —
  // persist unconditionally and surface a failure/retry instead of saving to LS only.
  trackSave('signature',function(){
    return fetch(API_BASE+'/signatures',{method:'POST',headers:apiHeaders(),body:JSON.stringify({id:id,label:label,data_url:data})})
      .then(function(r){if(!r.ok)throw new Error('HTTP '+r.status);return r;});
  });
  closeSigModal();
  if(pendingSigTarget!==null){stampSignatureData(pendingSigTarget,data);}
  if(document.getElementById('page-settings').classList.contains('active'))renderSigSettings();
}

//  PRINT GUARDS — fix page 3, page 2 only if filled
window.addEventListener('beforeprint',function(){
  // Hide complex section if no complex tasks filled in
  var cplxRows=document.getElementById('cplxBody').querySelectorAll('td.mc.on');
  var hasComplex=cplxRows.length>0;
  var cs=document.getElementById('complexSection');
  if(!hasComplex){cs.setAttribute('data-print-hidden','1');cs.style.display='none';}

  // Swap column headers to rotated-span technique so print matches email PDF exactly
  document.querySelectorAll('.tt th.th').forEach(function(th){
    th.dataset.printOrigHtml=th.innerHTML;
    th.dataset.printOrigStyle=th.getAttribute('style')||'';
    var text=th.textContent.trim();
    th.setAttribute('style','height:110px;padding:0;overflow:hidden;vertical-align:middle;writing-mode:initial;transform:none;');
    th.innerHTML=
      '<div style="position:relative;width:100%;height:110px;overflow:hidden;">'+
        '<span style="position:absolute;left:50%;top:50%;display:inline-block;'+
        'width:105px;text-align:center;white-space:normal;word-break:break-word;line-height:1.25;'+
        'font-size:8pt;font-weight:normal;font-family:\'Times New Roman\',Times,serif;'+
        'transform:translate(-50%,-50%) rotate(-90deg);">'+
        text+
        '</span>'+
      '</div>';
  });
});
window.addEventListener('afterprint',function(){
  var cs=document.getElementById('complexSection');
  if(cs.getAttribute('data-print-hidden')==='1'){
    cs.removeAttribute('data-print-hidden');
    if(document.getElementById('showComplex').checked)cs.style.display='block';
  }
  document.querySelectorAll('.tt th.th').forEach(function(th){
    if(th.dataset.printOrigHtml!==undefined){
      th.innerHTML=th.dataset.printOrigHtml;
      if(th.dataset.printOrigStyle){th.setAttribute('style',th.dataset.printOrigStyle);}
      else{th.removeAttribute('style');}
      delete th.dataset.printOrigHtml;
      delete th.dataset.printOrigStyle;
    }
  });
});

//  AUTH & API (Azure Functions replaces SharePoint for data)
function initMSAL() {
  var cfg = {
    auth: {
      clientId: SP_CLIENT_ID,
      authority: 'https://login.microsoftonline.com/' + SP_TENANT_ID,
      redirectUri: REDIRECT_URI,
    },
    cache: {
      cacheLocation: 'localStorage',
      // iOS Safari Intelligent Tracking Prevention wipes sessionStorage mid-redirect
      // during the OAuth dance. Storing auth state in a cookie survives the trip.
      storeAuthStateInCookie: true,
    },
  };
  msalInstance = new msal.PublicClientApplication(cfg);
  msalInstance.initialize().then(function () {
    msalInstance.handleRedirectPromise().then(function (r) {
      var back = !!(r && r.accessToken), who = back ? r.account : null;
      // Locked: a reload, or Microsoft's own remembered sign-in, does not open the app. Only a new sign-in does.
      if (!back && _lockedWhy()) { updateAuthUI(false); return; }
      if (!who) who = _account();
      if (!who) { updateAuthUI(false); return; }
      if (!_accountAllowed(who)) { msalInstance.logoutRedirect({ account: who }); return; }
      _useAccount(who); _setLocked('');
      var email = String(who.username || '').toLowerCase();
      window._aiUser = email;
      if(window.appInsights&&window.appInsights.setAuthenticatedUserContext)window.appInsights.setAuthenticatedUserContext(email);
      aiTrack('UserSignIn',{method:back?'redirect':'silent'});
      var open = function(){ updateAuthUI(true); loadProfilesAPI(); };
      var gen = _authGen, later = function(){ if (gen === _authGen) setTimeout(maybeAutoBackupOneDrive,8000); };
      if (back && (r.scopes||[]).some(function(x){return String(x).indexOf('user_impersonation')>=0;})) {
        _keepApiToken(r);
        // Email needs its own token too; without it the app still opens.
        _getToken(GRAPH_SCOPES).then(function(g){ spToken = g.accessToken; later(); }).catch(function(){});
        open(); return;
      }
      (back ? Promise.resolve(r) : _getToken(GRAPH_SCOPES)).then(function(g){
        spToken = g.accessToken;
        return refreshApiToken().then(function(){ if (gen !== _authGen) return; open(); later(); });
      }).catch(function(e){
        if (e && e.locked) return;
        msalInstance.loginRedirect({ scopes: GRAPH_SCOPES, redirectUri: REDIRECT_URI, loginHint: who.username });
      });
    }).catch(function () { updateAuthUI(false); });
  });
}
function signIn() {
  // Only Graph scopes here — mixing API_SCOPE causes 400 on token endpoint (different resource).
  // refreshApiToken() acquires API token silently after login (admin consent already granted).
  var req = { scopes: GRAPH_SCOPES, redirectUri: REDIRECT_URI };
  // After a lock Microsoft must ask for the password again; with several accounts it must ask which one.
  if (_lockedWhy()) req.prompt = 'login';
  else if (!_account()) req.prompt = 'select_account';
  msalInstance.loginRedirect(req);
}
function clearPHIFromStorage() {
  // F4: before wiping, fire any pending note save (it reads the note from LS synchronously),
  // so a note typed just before an idle-wipe / sign-out / tab-close still reaches the backend.
  try{ if(typeof _flushPendingNoteSaves==='function') _flushPendingNoteSaves(); }catch(_){}
  // Remove ALL PHI/PII from localStorage (HIPAA idle-wipe / sign-out). Pending note saves are
  // flushed FIRST so a note typed just before the wipe still reaches the backend.
  var KEEP = /(_col_widths|_page_size)$|^lhca_state_rate$|^lhca_pdf_mode$|^lhca_last_onedrive_backup$|^lhca_agency$|^lhca_(locked|acct|active)$/;
  _store.clear();
  Object.keys(localStorage)
    .filter(function(k){ return k.indexOf('lhca_') === 0 && !KEEP.test(k); })
    .forEach(function(k){ try{ localStorage.removeItem(k); }catch(e){} });
  // S8: also wipe the in-memory SSN caches so nothing lingers after sign-out/idle.
  // _clientSyncedMem holds the dirty-tracking signatures, which embed SSN — wipe it too.
  _ssnMem = Object.create(null);
  _clientSyncedMem = Object.create(null);
  _clientCacheOk = null;   // the client store was just wiped — drop the read cache too
  _authGen++;   // loads still in flight must not write their answers back
  _formOpen={}; _saveFails={}; _afterSave={}; _invForm=null; _asstMessages=[];
  if (typeof _cgSsnMem !== 'undefined') _cgSsnMem = Object.create(null);
  // PHI also sits in the OPEN FORM. Wiping storage while an SSN / MiLogin password / client detail
  // stayed readable in an input behind the login wall left PHI on screen after "sign out".
  try{
    // Close any PHI-bearing popup this session opened (caregiver task sheets). They are separate
    // documents, so wiping storage and inputs here never touched them.
    try{
      for(var _w=0;_w<_phiWindows.length;_w++){
        try{ if(_phiWindows[_w] && !_phiWindows[_w].closed) _phiWindows[_w].close(); }catch(_e){}
      }
      _phiWindows=[];
    }catch(e){}
    var _els=document.querySelectorAll('input, textarea');
    for(var _i=0;_i<_els.length;_i++){
      var _el=_els[_i], _t=(_el.type||'').toLowerCase();
      if(_t==='checkbox'||_t==='radio'||_t==='button'||_t==='submit'||_t==='hidden')continue;
      try{ _el.value=''; }catch(_e){}
    }
  }catch(e){}
}
// Why the app is locked: 'idle' or 'out', kept in this browser so a reload cannot open it again.
function _lockedWhy() { try { return localStorage.getItem('lhca_locked') || ''; } catch (e) { return ''; } }
function _setLocked(why) { try { if (why) localStorage.setItem('lhca_locked', why); else localStorage.removeItem('lhca_locked'); } catch (e) {} }
// Ends this page's session. Everything but the sign-in wall is removed from the page: a wipe field by field
// misses copies in links, titles and hidden inputs. Signing in reloads the page, so nothing is needed after.
function _lockApp(why) {
  // The wall first, before anything that can throw. Each step is then attempted even if another fails.
  var wall = document.getElementById('loginWall');
  if (wall) wall.style.display = 'flex';
  var step = function(what, f){ try { f(); } catch (e) { console.error('lock: ' + what + ' failed', e); } };
  _locking = true;
  _setLocked(why);
  step('wipe', clearPHIFromStorage);
  spToken = null; _apiToken = null;
  clearTimeout(_apiTokenTimer); _apiTokenTimer = null;
  step('sign-in state', function(){ updateAuthUI(false); });
  step('page', function(){
    if (!wall) return;
    Array.prototype.slice.call(document.body.children).forEach(function(el){ if (el !== wall && el.tagName !== 'SCRIPT') el.remove(); });
    document.title = 'Liberty Home Care';
  });
}
var _locking = false;
function _reloadPage() { try { location.reload(); } catch (e) {} }
function signOut() {
  try { aiTrack('UserSignOut'); } catch (e) {}
  _lockApp('out');   // before anything that can throw
  var who = null; try { who = _account(); } catch (e) {}
  // The Microsoft session is separate: if that window is blocked or closed, say so.
  var unfinished = function(e){
    console.error('sign-out: Microsoft sign-out did not finish', e);
    var m = document.getElementById('loginWallMsg');
    if (m) m.textContent = 'Signed out of this app, but the Microsoft sign-out did not finish. Close the browser to finish.';
  };
  try { Promise.resolve(msalInstance.logoutPopup({ account: who || undefined, redirectUri: REDIRECT_URI })).then(_reloadPage, unfinished); }
  catch (e) { unfinished(e); }
}
function updateAuthUI(on) {
  applyInvoiceAdminVisibility();
  var wall = document.getElementById('loginWall');
  var wallMsg = document.getElementById('loginWallMsg');
  var wallBtn = document.getElementById('loginWallBtn');
  if (on) {
    // Authenticated — hide wall, show app, start inactivity timer
    if (wall) wall.style.display = 'none';
    resetSessionTimer();
  } else {
    // Not authenticated — stop timer, clear PHI, show wall
    clearTimeout(_sessionTimer); clearTimeout(_sessionWarnTimer);
    clearPHIFromStorage();
    if (wall) wall.style.display = 'flex';
    if (wallMsg) wallMsg.textContent = _lockedWhy()==='idle' ? 'Locked after 45 minutes without activity. Sign in again to continue.' : 'Sign in with your Microsoft account to access client data.';
    if (wallBtn) wallBtn.style.display = 'block';
  }
  var b = document.getElementById('authBtn'), s = document.getElementById('authStatus');
  if (b) { b.textContent = on ? 'Sign Out' : 'Sign In'; b.onclick = on ? signOut : signIn; }
  if (s) { s.textContent = on ? '✓ Signed in — Azure SQL sync active' : 'Not signed in'; s.style.color = on ? '#6dcf95' : '#5B5B5B'; }
  var lsl = document.getElementById('lastSyncedLabel');
  if (lsl) { var ls = localStorage.getItem('lhca_last_synced'); lsl.textContent = on && ls ? 'Last synced: ' + ls : (on ? 'Syncing…' : ''); }
  updateSettingsAuth();
}

// ── DB sync-state tracker — disables Add buttons during initial load ──
window._dbSyncPending=0;
function syncStart(){
  window._dbSyncPending++;
  // Show the full-page banner only on a cold load with empty LS, when Add buttons would be unsafe. Later
  // background revalidation stays silent.
  if(!window._initialLoadDone)document.body.classList.add('db-syncing');
}
function syncEnd(){
  window._dbSyncPending=Math.max(0,window._dbSyncPending-1);
  if(window._dbSyncPending===0){
    document.body.classList.remove('db-syncing');
    // Mark initial load complete — every subsequent sync is background revalidation
    window._initialLoadDone=true;
    if(typeof runAutoTasks==='function')setTimeout(function(){runAutoTasks();},1500);
  }
}
// ── DB load-error banner: surface a failed load instead of leaving a silent empty page ──
function showDbError(what){
  var el=document.getElementById('dbErrorBanner');
  if(!el){
    el=document.createElement('div');
    el.id='dbErrorBanner';
    el.style.cssText='position:fixed;top:0;left:0;right:0;z-index:9999;background:#FEECEC;color:#B91C1C;padding:9px 16px;font-family:inherit;font-size:13px;border-bottom:1px solid #f0c0c0;box-shadow:0 2px 6px rgba(0,0,0,0.08);display:flex;align-items:center;justify-content:center;gap:12px;';
    document.body.appendChild(el);
  }
  el.innerHTML='<span>⚠️ Couldn’t reach the database'+(what?' ('+esc(what)+')':'')+'. Your data is safe — this is usually a brief connection hiccup.</span>'+
    '<button class="btn btn-secondary btn-sm" id="_dbRetryBtn" style="padding:3px 12px;">Retry</button>'+
    '<button id="_dbErrDismiss" style="background:none;border:none;color:#B91C1C;cursor:pointer;font-size:16px;line-height:1;padding:0 4px;">✕</button>';
  el.style.display='flex';
  var rb=document.getElementById('_dbRetryBtn');
  if(rb)rb.onclick=function(){hideDbError();if(typeof loadProfilesAPI==='function')loadProfilesAPI();};
  var db=document.getElementById('_dbErrDismiss');
  if(db)db.onclick=hideDbError;
}
function hideDbError(){var el=document.getElementById('dbErrorBanner');if(el)el.style.display='none';}
// ── SWR: revalidate DB → LS on nav, throttled to avoid hammering on rapid clicks ──
// Skipped if any unsaved-changes flag is active so an in-flight edit doesn't get clobbered.
var _lastRevalidate=0;
var REVALIDATE_THROTTLE_MS=30000; // 30 sec — bandwidth vs freshness trade-off for a 3-user CRM
function revalidate(force){
  // Guard 1: avoid clobbering in-progress edits
  if(typeof unsavedChanges!=='undefined'&&unsavedChanges)return;
  if(typeof cgUnsavedChanges!=='undefined'&&cgUnsavedChanges)return;
  if(typeof cwUnsavedChanges!=='undefined'&&cwUnsavedChanges)return;
  // Guard 1b: never reload while a save is in flight. unsavedChanges clears before the save resolves (and
  // invoice-only saves never set it), so this counter is what stops a reload reverting a pending save.
  if(_savesInFlight>0)return;
  // Guard 2: throttle to once per 30 sec unless forced
  var now=Date.now();
  if(!force&&(now-_lastRevalidate)<REVALIDATE_THROTTLE_MS)return;
  _lastRevalidate=now;
  // Need an auth token to actually fetch — silently skip on cold start
  if(!spToken)return;
  // loadProfilesAPI already loads caregivers, caseworkers, supervisors, tasks and signatures and re-renders
  // them all.
  if(typeof loadProfilesAPI==='function')loadProfilesAPI();
}

// ── LOAD all clients + invoices from Azure SQL (bulk fetch) ───────────────
// One round-trip instead of N+1. Backend returns clients with invoices nested.
function loadProfilesAPI() {
  syncStart();
  // Load the supporting datasets in parallel on sign-in.
  if (typeof loadCaregiversAPI === 'function') loadCaregiversAPI();
  if (typeof loadCaseworkersAPI === 'function') loadCaseworkersAPI();
  if (typeof loadSupervisorsAPI === 'function') loadSupervisorsAPI();
  if (typeof loadSettingsAPI === 'function') loadSettingsAPI();   // state rate + agency, synced across devices
  if (typeof loadTasksAPI === 'function') loadTasksAPI();
  if (typeof loadClientNotesAPI === 'function') loadClientNotesAPI();
  if (typeof loadSignaturesAPI === 'function') loadSignaturesAPI();
  var _t = _loadTicket();
  // Return the promise so callers (e.g. OneDrive backup) can await freshness
  return fetch(API_BASE + '/homecare-clients-with-invoices', { headers: apiHeaders() })
    .then(function (r) {
      if (!r.ok) throw new Error('HTTP ' + r.status);
      return r.json();
    })
    .then(function (clients) {
      if (!Array.isArray(clients)) throw new Error('Bulk fetch returned non-array');
      var profiles = {};   // by c<id>, so two clients with one name are two entries
      clients.forEach(function (c) {
        var name = c.client_name, pk = 'c' + c.id;
        // Dedupe invoices by billing_period — keep the newest, schedule old duplicates for DB delete
        var invs = (c.invoices || []).slice().sort(function (a, b) {
          return new Date(b.saved_at || 0) - new Date(a.saved_at || 0);
        });
        // Dedupe by billing period for DISPLAY only, never deleting on a read path: a same-period row may be a
        // corrected re-issue. Hide only exact duplicates.
        var seenByPeriod = {};
        var dedupedInvs = [];
        invs.forEach(function (inv) {
          var key = (inv.billing_period || '').trim();
          if (!key) { dedupedInvs.push(inv); return; }
          var prior = seenByPeriod[key];
          if (prior) {
            if ((prior.invoice_data || '') === (inv.invoice_data || '')) return; // exact repeat — hide, keep DB intact
            dedupedInvs.push(inv); // different content, same period — keep both visible
            return;
          }
          seenByPeriod[key] = inv;
          dedupedInvs.push(inv);
        });
        var mappedInvs = dedupedInvs.map(function (inv) {
          var data = null; try { data = JSON.parse(inv.invoice_data || 'null'); } catch (e) {}
          var m = {
            dbId: inv.id, billingPeriod: inv.billing_period || '',
            status: inv.status || 'draft', invoiceNote: inv.invoice_note || '',
            savedAt: inv.saved_at ? new Date(inv.saved_at).toLocaleString() : '', data: data,
            // Concurrency token sent back on save (409 on a stale write). The bundled endpoint returns
            // row_version_hex, /invoices a hex row_version; a raw binary row_version is not a usable token.
            rowVersion: inv.row_version_hex || (typeof inv.row_version === 'string' ? inv.row_version : null),
            // Send tracking (claim → send → record). Read-only here; only the send endpoints change it.
            sendState: inv.send_state || '', sendClaimedAt: inv.send_claimed_at || '', sendRecipient: inv.send_recipient || '',
          };
          // Dirty-tracking baseline: this is the server-confirmed state, so mark it synced.
          m._synced = _invoiceSig(m);
          return m;
        });
        profiles[pk] = {
          _name: name, clientName: name, firstName: c.first_name || '', lastName: c.last_name || '',
          middleName: c.middle_name || '', nickname: c.nickname || '',
          medicaidId: c.medicaid_id || '', medicare: c.medicare || '', hourlyRate: c.hourly_rate || '',
          program: c.program || '', carrier: c.carrier || '', memberId: c.member_id || '',
          worker: c.worker || '', caseworkerId: c.caseworker_id || '',
          street: c.street || '', city: c.city || '', state: c.state || '',
          zip: c.zip || '', county: c.county || '',
          phone: c.phone || '', homePhone: c.home_phone || '', clientEmail: c.client_email || '', caregiverId: c.caregiver_id || '',
          dob: c.dob || '', gender: c.gender || '', preferredLanguage: c.preferred_language || '',
          driversLicense: c.drivers_license || '', ssn: c.ssn || '', ssnLast4: c.ssn_last4 || '', ssnOnFile: !!c.ssn_present,
          startDate: c.start_date || '', liveIn: !!c.live_in, noBirthdayEmail: !!c.no_birthday_email,
          clientStatus: c.client_status || 'active', hasComplex: !!c.has_complex,
          clientNotes: c.client_notes || '', _dbId: c.id,
          authorization: _parseAuth(c.dhs_authorization),
          carrierAuth: _parseAuth(c.carrier_authorization),
          tasks: _parseAuth(c.day_pattern) || undefined,
          // Optimistic-concurrency token (see saveProfileSP). Tolerant of both the bundled
          // (row_version_hex) and plain (/homecare-clients) endpoints.
          _rowVersion: c.row_version_hex || (typeof c.row_version === 'string' ? c.row_version : null),
          invoices: mappedInvs,
        };
        // Client-record dirty-tracking baseline (server-confirmed state) — mirror of the
        // per-invoice _synced above. saveProfileSP skips the client POST while this matches.
        profiles[pk]._clientSynced = _clientSig(profiles[pk]);
        profiles[pk]._base = _clientBase(name, profiles[pk]);
      });
      // A save may have started during this fetch: skip the full-store replace rather than revert its local
      // writes. A later revalidate refreshes.
      if (_loadStale(_t)) { syncEnd(); return; }
      // Merge, not replace, so a client save that failed isn't reverted. Server wins for clean synced
      // clients; unsynced changes are kept; deletes still propagate.
      var _renames = {};
      var _loc = getClients(), _ln = {}; for (var _k in _loc) _ln[_k] = clientNameOf(_k);
      var _before = { key: _activeKey, name: activeProfileName };
      saveClients(_mergeClientsLoad(profiles, _loc, _renames, _ln));
      _followRenames(_renames, _before);
      _closeIfOpenGone(_before);
      _relabelTasksById();
      _profilesLoadOk++;
      hideDbError(); // fresh data arrived — clear any stale connection-error banner
      var now = new Date().toLocaleString(); localStorage.setItem('lhca_last_synced', now);
      renderSidebarClients(); renderClientTable(); updateStats();
      var _hp = document.getElementById('dpane-history');
      if (_hp && _hp.classList.contains('active') && activeProfileName) renderInvHistory();
      var lsl = document.getElementById('lastSyncedLabel');
      if (lsl) lsl.textContent = 'Last synced: ' + now;
      _restoreRouteAfterLoad();
      syncEnd();
    })
    .catch(function (e) {
      console.error('Bulk load error:', e);
      showDbError('clients');
      renderSidebarClients(); renderClientTable(); updateStats();
      syncEnd();
    });
}

// A load is skipped while any save is in flight (it could revert it), so a reload asked for from inside a
// save waits for the saves to finish. Gives up after 20 s; the next routine load catches up.
function _reloadWhenSaved(){
  var tries=0;
  (function go(){
    if(typeof loadProfilesAPI!=='function')return;
    if(_savesInFlight>0&&++tries<80){ setTimeout(go,250); return; }
    loadProfilesAPI();
  })();
}
// Someone else renamed a client: memory keyed by the old name, its tasks' labels and the open page
// follow the new name. Nothing is saved: the server already has it.
// The open client was deleted elsewhere: leave its page rather than keep acting on a record that is gone.
function _closeIfOpenGone(before){
  if(!before||!before.key||_activeKey!==before.key||getClients()[before.key])return;
  activeProfileName=null; _activeKey=null;
  if(typeof showToast==='function') showToast('“'+(before.name||'This client')+'” was deleted by someone else.',6000);
  if(typeof navHome==='function') navHome();
}
// before: the open client's key and name from just before the load's store write.
function _followRenames(renames, before){
  if(!Object.keys(renames||{}).length) return;
  var td=getTodos(), moved=false;
  // Tasks with an id are relabelled by id. A name-only task moves only if no client still has the old name.
  td.forEach(function(t){ if(t && renames[t.client] && !(t.recordType==='client'&&/^\d+$/.test(String(t.recordId||''))) && !_nameHeld(t.client)){ t.client=renames[t.client]; moved=true; } });
  if(moved) saveTodos(td);
  // The open client follows its key: the store write already gave the page its new name, so here it is
  // only reported. Moving it by name would jump to a namesake renamed elsewhere. A page with no key yet
  // moves by name, and only once no client has the old name.
  var was=null;
  if(before&&before.key){
    if(_activeKey===before.key&&before.name&&activeProfileName!==before.name) was=before.name;
  } else if(typeof activeProfileName!=='undefined' && activeProfileName && renames[activeProfileName] && !_nameHeld(activeProfileName)){
    was=activeProfileName; activeProfileName=renames[was]; _activeKey=_clientKeyFor(activeProfileName);
  }
  if(was){
    var dn=document.getElementById('detailName');
    if(dn){ var r=curClient()||{}; dn.textContent=activeProfileName+(r.nickname?' ('+r.nickname+')':''); }
    if(typeof showToast==='function') showToast('“'+was+'” was renamed to “'+activeProfileName+'” by someone else.',6000);
  }
}
// Clients currently being RE-CREATED after a 404 (see saveProfileSP). Keyed by client name so two
// concurrent saves can't each create a row and leave the client duplicated.
var _rebornInFlight = {};
// ── SAVE client profile to Azure SQL ── returns a Promise with a save-status toast; Retry re-runs it.
// Creates still waiting for their new id, by client: a second save then would create a second row.
var _createInFlight = {};
function _clientBody(name, data, dbId) {
  return {
    id: dbId || undefined, client_name: name,
    first_name: data.firstName || '', last_name: data.lastName || '',
    middle_name: data.middleName || '', nickname: data.nickname || '',
    medicaid_id: data.medicaidId || '', medicare: data.medicare || '', hourly_rate: data.hourlyRate || '',
    program: data.program || '', carrier: data.carrier || '', member_id: data.memberId || '',
    worker: data.worker || '', caseworker_id: data.caseworkerId || '',
    street: data.street || '', city: data.city || '', state: data.state || '',
    zip: data.zip || '', county: data.county || '',
    phone: data.phone || '', home_phone: data.homePhone || '', client_email: data.clientEmail || '', caregiver_id: data.caregiverId || '',
    client_status: data.clientStatus || 'active', has_complex: data.hasComplex ? 1 : 0,
    dob: data.dob || '', gender: data.gender || '', preferred_language: data.preferredLanguage || '',
    drivers_license: data.driversLicense || '', ssn: data.ssn || '',
    start_date: data.startDate || '', live_in: data.liveIn ? 1 : 0,
    no_birthday_email: data.noBirthdayEmail ? 1 : 0,
    client_notes: data.clientNotes || '',
    // DHS-1210 authorization (hours/dates/tasks). Sent as an object; the backend
    // JSON.stringify's it. null when the client has no imported authorization yet.
    dhs_authorization: data.authorization || null,
    // Carrier clients' weekly unit schedule (see _carrierAuthMonths).
    carrier_authorization: data.carrierAuth || null,
    // Default day-grid pattern for a new invoice (see loadProfileIntoForm).
    day_pattern: data.tasks || null,
  };
}
// The client as the server last confirmed it (no id, no SSN), kept on the profile as `_base`. A save
// sends only the fields that differ from it. see DECISIONS.md#changed-fields
var _FLAG_FIELDS = { has_complex: 1, live_in: 1, no_birthday_email: 1 };
function _clientBase(name, data) {
  var b = _clientBody(name, data); delete b.id; delete b.ssn; return b;
}
function _fieldVal(k, v) {
  if (_FLAG_FIELDS[k]) return v ? '1' : '0';
  if (v == null) return '';
  return typeof v === 'object' ? JSON.stringify(v) : String(v);
}
function _changedFields(base, now) {
  return Object.keys(now).filter(function (k) { return _fieldVal(k, base[k]) !== _fieldVal(k, now[k]); });
}
// A key for one insert, stored with the client before it is sent so a reload does not lose it.
function _keptKey(ref, data, field) {
  var all = getClients(), r = all[ref] || data, k = r[field] || data[field] || _newAttemptId();
  data[field] = k; r[field] = k; if (all[ref]) saveClients(all);
  return k;
}
function saveProfileSP(name, data, quiet) {
  // The record's own key: write-backs land on this client, never on another client with its name.
  var _ref = (data && data._key) || _clientRef(name);
  if (_createInFlight[_ref] && !(data._dbId || _clientIdFor(_ref))) {
    var _after = function () {
      var cur = _recOf(_ref);
      if (cur && cur._dbId) { data._dbId = cur._dbId; if (cur._rowVersion) data._rowVersion = cur._rowVersion; }
      return saveProfileSP(name, data, quiet);
    };
    return _createInFlight[_ref].then(_after, _after);
  }
  var dbId = data._dbId || _clientIdFor(_ref);
  var body = _clientBody(name, data, dbId);
  // S8: only send ssn when it's in memory, so a save before it loads keeps the stored encrypted value.
  if (!data.ssn) delete body.ssn;
  // Optimistic concurrency: send the last-read row_version for an existing client (409 on stale). Omitted
  // for a new client.
  if (dbId && data._rowVersion) body.expected_version = data._rowVersion;
  var _changed = null;   // null = send everything (a new client, or no confirmed copy to compare with)
  if (dbId && data._base) {
    _changed = _changedFields(data._base, _clientBase(name, data));
    // The name goes only when it changed: sending it on every save would put the old name back if
    // someone else renamed the client meanwhile.
    var _part = { id: body.id };
    if (body.expected_version) _part.expected_version = body.expected_version;
    _changed.forEach(function (k) { _part[k] = body[k]; });
    if (body.ssn) _part.ssn = body.ssn;
    body = _part;
  }
  var _baseNow = _clientBase(name, data);
  // One key per new client, kept until the server confirms it: a retry then finds the row the first try
  // made instead of adding the same person twice.
  if (!dbId) {
    body.create_key = _keptKey(_ref, data, '_createKey');
  }
  // Skip the client POST when an existing client's own fields are unchanged since the last confirmed save:
  // it would bump row_version and falsely 409 a concurrent invoice edit. Invoices still sync.
  var _clientSigNow = _clientSig(data);
  var _clientUnchanged = dbId && data._clientSynced === _clientSigNow;
  var _lostSsn = false;
  var _doSave = function(){
    if (_clientUnchanged) {
      var now0 = new Date().toLocaleString(); localStorage.setItem('lhca_last_synced', now0);
      var lsl0 = document.getElementById('lastSyncedLabel'); if (lsl0) lsl0.textContent = 'Last synced: ' + now0;
      return syncNewInvoices(name, data).then(function(){ return { skipped: true }; });
    }
    // keepalive: a note flushed on tab close must survive the page dying. One client record (no invoice
    // blobs) is well under keepalive's 64KB cap.
    var _post = function (b) {
      return fetch(API_BASE + '/homecare-clients', { method: 'POST', headers: apiHeaders(), body: JSON.stringify(b), keepalive: true });
    };
    return _post(body)
      .then(function (r) {
        if (r.status === 409) {
          // Someone else changed this client since we loaded it. If they changed none of the fields this save
          // changes, re-send these fields once on top of their version; otherwise the user must reload.
          var ce = new Error("This client's info was changed by someone else. Reload to get the latest, then re-apply your edit.");
          ce.isConflict = true;
          return _rebaseClientSave(body, _changed, data._base).then(function (r2) {
            if (!r2 || r2.status === 409) throw ce;
            if (!r2.ok) { var er2 = new Error('HTTP ' + r2.status); er2.status = r2.status; throw er2; }
            return r2.json();
          });
        }
        // 404 on an id means the row is gone, which is what a RESTORE looks like (old _dbId, deleted row). Retry
        // once as a CREATE; only on the server's own 404, so it can't duplicate a live client.
        if (r.status === 404 && body.id) {
          // Another save for this client is already re-creating the row (a deliberate save racing a
          // debounced note flush). Wait for it instead of racing it into a second client.
          if (_rebornInFlight[_ref]) return _rebornInFlight[_ref];
          var _recreate = function () {
          // The whole record, not just this edit: the old row is gone. The key makes a repeat harmless.
          var src = _recOf(_ref) || data, reborn = _clientBody(_nameNow(_ref) || name, src);
          if (!src.ssn) { delete reborn.ssn; _lostSsn = !!src.ssnLast4; }
          reborn.create_key = _keptKey(_ref, src, '_rebornKey');
          var _reborn = _post(reborn)
            .then(function (r2) {
            if (!r2.ok) return r2.json().catch(function(){ return null; }).then(function(b2){ throw new Error((b2 && b2.error) || ('HTTP ' + r2.status)); });
            // The server made a new row, so the old id is dead: clear it locally along with the invoices' ids (their
            // rows cascaded away), letting the id-map writeback attach them to the new client.
            dbId = null;
            try {
              var pr = _recOf(_ref);
              if (pr) {
                delete pr._rowVersion;
                (pr.invoices || []).forEach(function (iv) { if (iv) { delete iv.dbId; delete iv.rowVersion; delete iv._synced; } });
                saveClients(getClients());
              }
              (data.invoices || []).forEach(function (iv) { if (iv) { delete iv.dbId; delete iv.rowVersion; delete iv._synced; } });
            } catch (e) {}
            return r2.json();
          });
          _rebornInFlight[_ref] = _reborn;
          return _reborn.then(function (v) { delete _rebornInFlight[_ref]; return v; },
                              function (e) { delete _rebornInFlight[_ref]; throw e; });
          };
          var _ask = _askAboutDeletedClient(name).then(function (restore) {
            delete _rebornInFlight[_ref];
            if (restore) return _recreate();
            _dropDeletedClient(_ref);
            var de = new Error('“' + name + '” was deleted by someone else, so your change was not saved.');
            de.isConflict = true; de.isDeleted = true; throw de;
          });
          _rebornInFlight[_ref] = _ask;
          return _ask;
        }
        if (!r.ok) {
          // Surface the server's explanation (a note over 1000 characters, a Key Vault outage), not just the status.
          return r.json().catch(function () { return null; }).then(function (eb) {
            var msg = (eb && eb.error) ? String(eb.error) : ('HTTP ' + r.status);
            var er = new Error(msg); er.status = r.status; throw er;
          });
        }
        return r.json();
      })
      .then(function (result) {
        if (_lostSsn && typeof showAlert === 'function') showAlert('“' + name + '” is back, with the details on this screen. The Social Security number and dated notes went with the deleted record, so enter them again.', { title: 'Client restored' });
        // An earlier try had already made this row: whatever was changed since goes on top of it now.
        if (result.existing) {
          [data, _recOf(_ref)].forEach(function (x) { if (!x) return; x._dbId = result.id; x._rowVersion = result.row_version; delete x._base; delete x._clientSynced; });
          saveClients(getClients());
          return saveProfileSP(_nameNow(_ref) || name, _recOf(_ref) || data, true);
        }
        if (!dbId && result.id) {
          // Re-read the record rather than writing back the call-time snapshot: a restore saves every client in
          // one pass, and each resolver would clobber its siblings' ids. The snapshot gets the id too, so the
          // invoice sync below posts to this row and not the deleted one.
          data._dbId = result.id;
        }
        // Refresh the concurrency token so the NEXT save carries the current one (both in
        // memory and in the stored profile), otherwise the next edit would falsely 409.
        if (result.row_version) {
          data._rowVersion = result.row_version;
        }
        // Client write confirmed — advance the dirty-tracking baseline to the state we just
        // sent, so the NEXT save skips the client POST if nothing changes.
        data._clientSynced = _clientSigNow; data._base = _baseNow;
        // One store write for the id, version and baseline (it was three, each rewriting every client).
        var pcs = _recOf(_ref);
        if (pcs) {
          if (!dbId && result.id) pcs._dbId = result.id;
          if (result.row_version) pcs._rowVersion = result.row_version;
          pcs._clientSynced = _clientSigNow; pcs._base = _baseNow;
          saveClients(getClients());
        }
        if (result._rebased) _reloadWhenSaved();   // pick up the other person's edit (a rename, say)
        // The server now holds this SSN: drop it from memory so later saves don't send it again.
        if (body.ssn) {
          var pss = _recOf(_ref);
          if (pss && pss.ssn === body.ssn) {
            pss.ssnLast4 = data.ssnLast4 = String(body.ssn).replace(/\D/g, '').slice(-4); pss.ssnOnFile = data.ssnOnFile = true;
            if (pss._key) delete _ssnMem[pss._key]; delete pss.ssn; delete data.ssn;
            _clientSigNow = _clientSig(pss); pss._clientSynced = data._clientSynced = _clientSigNow;
            saveClients(getClients());
          }
        }
        aiTrack('ClientInfoUpdated',{clientName:name,clientStatus:body.client_status});
        var now = new Date().toLocaleString(); localStorage.setItem('lhca_last_synced', now);
        var lsl = document.getElementById('lastSyncedLabel'); if (lsl) lsl.textContent = 'Last synced: ' + now;
        // Chain the invoice sync so a failed invoice write fails the whole save (with Retry) rather than showing a
        // false "Saved ✓".
        return syncNewInvoices(name, data).then(function () { return result; });
      });
  };
  // quiet = auto-save (notes): no corner toast, since the inline indicator covers it. Track in-flight saves
  // so a background reload can't clobber this one.
  _savesInFlight++; _saveGen++;
  var _p;
  // try/finally so a synchronous throw still decrements, or the counter sticks and blocks every reload.
  // Retry sends the record as it is by then, not the copy from the failed try.
  try { _p = quiet ? _doSave() : trackSave(name, _doSave, { key: 'client:' + _ref, retry: function () { var c = _recOf(_ref); return c ? saveProfileSP(_nameNow(_ref), c) : Promise.resolve(); } }); }
  finally { Promise.resolve(_p).then(function(){ _savesInFlight--; _saveGen++; }, function(){ _savesInFlight--; _saveGen++; }); }
  if (!dbId) {
    var _mine = Promise.resolve(_p);
    _createInFlight[_ref] = _mine;
    var _clear = function () { if (_createInFlight[_ref] === _mine) delete _createInFlight[_ref]; };
    _mine.then(_clear, _clear);
  }
  // Durable dirty flag: set on a real failure so the edit survives a reload, cleared on success. Not on a
  // 409: the server holds the newer row.
  Promise.resolve(_p).then(function(){
                             // Only if nothing changed locally while this was in flight. Clearing it
                             // anyway left newer edits unprotected, so the next load reverted them.
                             var cur=_recOf(_ref);
                             if(!cur || _clientSig(cur)===_clientSigNow) _markClientUnsaved(_ref, false);
                             delete _saveFails['client:' + _ref];
                             var todo=_afterSave[_ref]; delete _afterSave[_ref]; (todo||[]).forEach(function(f){ try{ f(); }catch(e){ console.error('after-save step failed', e); } });
                           },
                           function(e){
                             // On a conflict, leave the flag EXACTLY as it is. Clearing it here
                             // discarded an edit that an earlier genuine failure had protected.
                             if (!_isConflict(e)) _markClientUnsaved(_ref, true);
                           });
  return _p;
}
// After a 409: fetch the current row; if none of `changed` differs between it and our base, re-send
// the same fields with its version. Resolves the new response, or null when the edits overlap.
function _rebaseClientSave(body, changed, base) {
  if (!changed || !base || body.ssn || !body.id) return Promise.resolve(null);
  return fetch(API_BASE + '/homecare-clients', { headers: apiHeaders() })   // whole list: no name in a URL
    .then(function (r) { return r.ok ? r.json() : null; })
    .catch(function () { return null; })
    .then(function (list) {
      var row = (list || []).find(function (c) { return c && String(c.id) === String(body.id); });
      var ver = row && (row.row_version_hex || row.row_version);
      if (!ver) return null;
      var overlap = changed.some(function (k) { return _fieldVal(k, row[k]) !== _fieldVal(k, base[k]); });
      if (overlap) return null;
      var again = Object.assign({}, body, { expected_version: ver });
      return fetch(API_BASE + '/homecare-clients', { method: 'POST', headers: apiHeaders(), body: JSON.stringify(again) })
        .then(function (r2) {
          if (!r2.ok) return r2;
          return r2.json().then(function (j) {
            j._rebased = true;
            return { ok: true, status: r2.status, json: function () { return Promise.resolve(j); } };
          });
        });
    });
}
// Asked when a save finds its client deleted on the server. Resolves true to recreate it with this edit.
function _askAboutDeletedClient(name){
  return new Promise(function(resolve){
    // The save waits on this answer, so it must settle however the dialog closes (Escape included),
    // or the save never ends and every later reload is blocked.
    var done=false, modal=document.getElementById('confirmModal'), mo=null;
    var res=function(v){ if(done)return; done=true; if(mo)mo.disconnect(); resolve(v); };
    showConfirm('“'+name+'” was deleted by someone else while you had it open, so your change was not saved.\n\n'+
      'Restore the client with your changes, or leave it deleted?',
      function(){res(true);},{title:'Client was deleted',okText:'Restore client',extraText:'Leave deleted',
        onExtra:function(){res(false);},onCancel:function(){res(false);}});
    if(modal&&typeof MutationObserver==='function'){
      mo=new MutationObserver(function(){ if(!modal.classList.contains('open'))setTimeout(function(){res(false);},0); });
      mo.observe(modal,{attributes:true,attributeFilter:['class']});
    }
  });
}
// name: the client's key (or a name from older callers); only that client is dropped.
function _dropDeletedClient(name){
  var rec=_recOf(name), key=rec&&rec._key, nm=_nameOfRef(name), wasOpen=!!rec&&_isCurClient(key||name);
  if(key){ var c=getClients(); delete c[key]; saveClients(c); }
  if(wasOpen&&typeof navHome==='function'){ activeProfileName=null; _activeKey=null; navHome(); }
}
// Signature of an invoice's PERSISTED fields (what syncNewInvoices sends): period, status, note and data,
// so an edit to any of them counts as dirty.
function _invoiceSig(inv) {
  return 'h' + _sigHash(_invoiceSigRaw(inv));
}
function _invoiceSigRaw(inv) {
  return JSON.stringify([
    inv.billingPeriod || '', inv.status || 'draft', inv.invoiceNote || '',
    inv.data ? JSON.stringify(inv.data) : '',
  ]);
}
// Two 32-bit FNV-1a passes → 16 hex chars. Storing the full text doubled every invoice in localStorage.
function _sigHash(str) {
  var a = 0x811c9dc5, b = 0x01000193 ^ 0x5bd1e995;
  for (var i = 0; i < str.length; i++) {
    var c = str.charCodeAt(i);
    a = Math.imul(a ^ c, 0x01000193); b = Math.imul(b ^ c, 0x5bd1e995) ^ (b >>> 15);
  }
  return ('0000000' + (a >>> 0).toString(16)).slice(-8) + ('0000000' + (b >>> 0).toString(16)).slice(-8);
}
// Baselines stored before the hash (full JSON text, starting with '[') still count as matching.
function _invoiceSynced(inv) {
  var s = inv && inv._synced;
  if (!s) return false;
  return s.charAt(0) === '[' ? s === _invoiceSigRaw(inv) : s === _invoiceSig(inv);
}
// Signature of a client's own persisted fields (excluding invoices), so an invoice-only save can skip the
// client POST and avoid a false 409. ssn is included so an ssn-only edit is never skipped.
function _clientSig(d) {
  return JSON.stringify([
    d.firstName||'', d.lastName||'', d.middleName||'', d.nickname||'', d.medicaidId||'', d.medicare||'',
    d.hourlyRate||'', d.worker||'', d.caseworkerId||'', d.street||'', d.city||'', d.state||'',
    d.zip||'', d.county||'', d.phone||'', d.homePhone||'', d.clientEmail||'', d.caregiverId||'',
    d.clientStatus||'active', d.hasComplex?1:0, d.dob||'', d.gender||'', d.driversLicense||'',
    d.ssn||'', d.startDate||'', d.liveIn?1:0, d.clientNotes||'', d.noBirthdayEmail?1:0,
    d.program||'', d.carrier||'', d.memberId||'', d.preferredLanguage||'',
    d.authorization?JSON.stringify(d.authorization):'',
    d.carrierAuth?JSON.stringify(d.carrierAuth):'',
    d.tasks?JSON.stringify(d.tasks):'',
  ]);
}
// True when the local copy holds changes the server has not confirmed. Drives whether a background
// load may replace it — keeping a dirty copy is what stops a sync reverting unsaved work.
// name: the client's key (or a name from older callers).
function _markClientUnsaved(name, failed){
  try{
    var r=_recOf(name); if(!r)return;
    if(failed)r._unsaved=true; else delete r._unsaved;
    saveClients(getClients());
  }catch(e){ /* storage full — the merge just falls back to server-wins */ }
}
function _profileHasUnsyncedChanges(loc){
  if(!loc) return false;
  // Survives a reload, unlike the _clientSynced comparison below.
  if(loc._unsaved === true) return true;
  try{
    // Only judge client dirtiness against a saved baseline. _clientSynced is memory-only, so on a session's
    // first load the server is authoritative (otherwise the SSN shows blank).
    if(typeof _clientSig==='function' && loc._clientSynced!=null && loc._clientSynced !== _clientSig(loc)) return true;
    var invs = loc.invoices || [];
    for(var i=0;i<invs.length;i++){
      var inv = invs[i]; if(!inv) continue;
      if(!inv.dbId) return true;                                                    // never-synced new invoice
      if(typeof _invoiceSig==='function' && !_invoiceSynced(inv)) return true; // edited since baseline
    }
  }catch(e){ return true; }
  return false;
}
// Name fields a rename changes. A copy here that still has its old name follows the server's new one.
var _NAME_FIELDS = { client_name: 'clientName', first_name: 'firstName', middle_name: 'middleName', last_name: 'lastName' };
// Merges a fresh server list into the local store, matching by database id, never by name. Server wins
// for clean synced clients; unsynced local changes are kept; deletes propagate; a rename elsewhere is
// reported in `renames` (old → new). see DECISIONS.md#load-by-id
function _mergeClientsLoad(server, local, renames, localNames){
  localNames=localNames||{};
  var out={}, srvById={}, claimed={}, k;
  for(k in server){
    if(!_rosterHas(server,k)||!server[k])continue;
    if(server[k]._dbId!=null) srvById[String(server[k]._dbId)]=k; else out[k]=server[k];
  }
  for(k in local){
    if(!_rosterHas(local,k))continue;
    var loc=local[k]; if(!loc)continue;
    var lname=localNames[k]||loc._name||loc.clientName||k;
    var sk=(loc._dbId!=null)?srvById[String(loc._dbId)]:null;
    if(sk&&!claimed[sk]){
      claimed[sk]=1;
      var srv=server[sk], sname=srv._name||srv.clientName||sk;
      if(sname!==lname){
        // Renamed by someone else: unsaved edits here move to the new name. Unless the name was changed here
        // too: then everything typed here is kept, and the save meets a conflict if they renamed it as well.
        var nameEdited=loc._base&&Object.keys(_NAME_FIELDS).some(function(f){
          return _fieldVal(f, loc._base[f]) !== _fieldVal(f, _clientBase(lname, loc)[f]); });
        if(_profileHasUnsyncedChanges(loc)&&nameEdited){ if(!loc.ssn&&srv.ssn) loc.ssn=srv.ssn; loc._name=lname; out[k]=loc; continue; }
        if(renames) renames[lname]=sname;
        if(_profileHasUnsyncedChanges(loc)){
          Object.keys(_NAME_FIELDS).forEach(function(f){ loc[_NAME_FIELDS[f]]=srv[_NAME_FIELDS[f]]; if(loc._base) loc._base[f]=srv._base?srv._base[f]:srv[_NAME_FIELDS[f]]; });
          loc.clientName=sname;
          if(!loc.ssn&&srv.ssn) loc.ssn=srv.ssn;
          loc._name=sname; out[k]=loc;
        } else { srv._name=sname; out[k]=srv; }
      } else if(_profileHasUnsyncedChanges(loc)){
        // Keeping the local copy: backfill SSN from the server copy, since the store never holds it. An
        // in-session SSN edit still wins.
        if(!loc.ssn&&srv.ssn) loc.ssn=srv.ssn;
        loc._name=lname; out[k]=loc;                                     // protect a pending/failed edit
      } else { srv._name=sname; out[k]=srv; }
    } else if(!loc._dbId||_profileHasUnsyncedChanges(loc)){
      loc._name=lname; out[k]=loc;                                       // unsynced add (or edited row deleted elsewhere)
    }
    // else: previously synced, clean, and gone from the server: deleted elsewhere, so dropped.
  }
  // Server clients no local copy claimed are new here; they get their c<id> key.
  for(var id in srvById){ var sk2=srvById[id]; if(claimed[sk2])continue;
    var nk='c'+id; while(out[nk]) nk=_newClientKey({});
    server[sk2]._name=server[sk2]._name||server[sk2].clientName; out[nk]=server[sk2]; }
  // A pattern made here before the server stored it (5.3b) is kept until it saves. Only where the server
  // copy has none.
  for(k in out){ if(out[k]&&local[k]&&local[k].tasks&&!out[k].tasks) out[k].tasks=local[k].tasks; }
  return out;
}
// DHS-1210 authorization JSON may arrive as a string (from SQL) or already-parsed object.
function _parseAuth(v){
  if(!v)return null;
  if(typeof v==='object')return v;
  try{return JSON.parse(v);}catch(e){return null;}
}
// Persist a client's invoices to SQL. New invoices INSERT; existing ones UPDATE with their
// row_version so a concurrent edit 409s instead of silently overwriting.
function _adoptInvoiceConflict(name, period, savedAt, inv, dbId, rowVersion, syncedSig, conflicted, serverVer, why) {
  var apply = function (t) {
    if (!t) return;
    t.dbId = dbId;
    if (conflicted) {
      t._conflict = true;
      if (why) t._refused = String(why); else delete t._refused;
      t._conflictVersion = serverVer || null;   // what an explicit "keep mine" would have to overwrite
      delete t.rowVersion;                      // never send a token this content did not come from
      delete t._synced;
    } else {
      delete t._conflict; delete t._conflictVersion; delete t._refused;
      t.rowVersion = rowVersion || null;
      if (syncedSig) t._synced = syncedSig;     // identical to the server — a lost response, not a conflict
    }
  };
  apply(inv);
  try {
    var rc = _recOf(name);   // name: the client's key (or a name from older callers)
    var list = (rc && rc.invoices) || [];
    var target = list.filter(function (x) { return x && x.dbId === dbId; })[0] ||
                 list.filter(function (x) { return x && !x.dbId && (x.billingPeriod || '') === (period || '') && x.savedAt === savedAt; })[0];
    if (target) { apply(target); saveClients(getClients()); }
  } catch (e) { console.error('invoice conflict writeback failed', e); }
}

// Asks once per invoice per session which copy wins. Until someone picks, the local copy is never sent.
var _invConflictAsked = {};
function _offerInvoiceConflict(ref, periods, clientDbId) {
  var period = (periods || []).filter(function (p) { return !_invConflictAsked[ref + '|' + p]; })[0];
  if (period == null || typeof showConfirm !== 'function') return;
  _invConflictAsked[ref + '|' + period] = true;
  var name = _nameNow(ref); if (!name) return;
  var prof = _recOf(ref) || {};
  var mine = (prof.invoices || []).filter(function (x) { return x && x._conflict && (x.billingPeriod || '') === period; })[0];
  if (!mine) return;
  var when = function (v) { var d = v ? new Date(v) : null; return d && !isNaN(d) ? d.toLocaleString() : 'unknown time'; };
  if (mine._refused) {
    showConfirm(mine._refused + '\n\nYour changes to ' + name + '\u2019s ' + period + ' invoice were not saved. Discard them, or try again once that is settled.',
      function () { resolveInvoiceConflict(ref, period, 'server'); if (typeof loadProfilesAPI === 'function') loadProfilesAPI(); },
      { title: 'Invoice not saved', okText: 'Discard my changes', danger: true, cancelText: 'Decide later',
        extraText: 'Try again', onExtra: function () { delete _invConflictAsked[ref + '|' + period]; resolveInvoiceConflict(ref, period, 'mine'); } });
    return;
  }
  var cap = function (st) { st = String(st || 'draft'); return st.charAt(0).toUpperCase() + st.slice(1); };
  fetch(API_BASE + '/invoices?clientId=' + encodeURIComponent(clientDbId), { headers: apiHeaders() })
    .then(function (r) { return r.ok ? r.json() : []; }).catch(function () { return []; })
    .then(function (rows) {
      var srv = (Array.isArray(rows) ? rows : []).filter(function (x) { return x && x.billing_period === period; })[0];
      var srvLine = srv ? cap(srv.status) + (srv.updated_at ? ', saved ' + when(srv.updated_at) : '') : 'could not be loaded';
      var resolve = function (keep) {
        resolveInvoiceConflict(ref, period, keep);
        if (keep === 'server' && typeof loadProfilesAPI === 'function') loadProfilesAPI();
      };
      showConfirm('Someone else changed ' + name + '\u2019s ' + period + ' invoice after you opened it, so your changes were not saved.\n\n' +
        'Their version: ' + srvLine + '\n' +
        'Your version: ' + cap(mine.status) + ', edited ' + when(mine.savedAt) + '\n\n' +
        'Keep theirs to discard your changes, or use yours to replace theirs.' +
        (srv && srv.status && srv.status !== 'draft' ? '\n\n⚠️ Theirs is marked ' + cap(srv.status) + '. Replacing it may undo that.' : ''),
        function () { resolve('server'); },
        { title: 'Invoice changed by someone else', okText: 'Keep theirs', danger: false,
          extraText: 'Use mine', onExtra: function () { resolve('mine'); }, cancelText: 'Decide later' });
    });
}
// Resolve a flagged invoice conflict, the only way a local copy may overwrite a server row, chosen by a
// person. keep 'mine': adopt the server's version so the next save wins. keep 'server': drop the local copy.
function resolveInvoiceConflict(clientName, billingPeriod, keep) {
  var ref = _clientRef(clientName);   // a key or a name
  clientName = _nameNow(ref);
  var prof = clientName && _recOf(ref);
  if (!prof || !prof.invoices) return false;
  var i = prof.invoices.findIndex(function (x) { return x && x._conflict && (x.billingPeriod || '') === (billingPeriod || ''); });
  if (i < 0) return false;
  if (keep === 'server') {
    prof.invoices.splice(i, 1);
    logActivity('invoice', 'Invoice conflict ' + billingPeriod + ' for ' + clientName + ' resolved: kept the SERVER copy');
  } else if (keep === 'mine') {
    var iv = prof.invoices[i];
    iv.rowVersion = iv._conflictVersion || null;
    delete iv._conflict; delete iv._conflictVersion; delete iv._refused; delete iv._synced;
    logActivity('invoice', 'Invoice conflict ' + billingPeriod + ' for ' + clientName + ' resolved: OVERWROTE the server with the local copy');
  } else { return false; }
  saveClients(getClients());
  saveProfileSP(clientName, prof);
  return true;
}
function syncNewInvoices(name, data) {
  // The record's own id first: the id map is by name, which another client may have taken since.
  var ref = (data && data._key) || _clientRef(name);
  var clientDbId = (data && data._dbId) || _clientIdFor(ref);
  if (!data.invoices) return Promise.resolve();
  if (!clientDbId) {
    // Saying "Saved" here while invoice edits went nowhere is what this used to do.
    var pending = data.invoices.some(function (iv) { return iv && !(iv.dbId && _invoiceSynced(iv)) && !iv._conflict; });
    return pending ? Promise.reject(new Error('The invoice could not be saved because this client has no database record yet. Try again in a moment.')) : Promise.resolve();
  }
  var writeBacks = [];   // {isNew, dbId, period, savedAt, newId, newVersion, sig}
  var conflicts = [];    // billing periods the server rejected as stale (409)
  var refused = [];      // the server's reason, when nobody else's edit was involved
  var hardError = null;  // first non-conflict failure (network / 5xx)
  return Promise.all(data.invoices.map(function (inv) {
    // Dirty-tracking: skip an existing invoice whose persisted fields are unchanged since its last confirmed
    // save, avoiding write amplification and false conflicts. A new invoice always sends.
    var sig = _invoiceSig(inv);
    if (inv.dbId && _invoiceSynced(inv)) return Promise.resolve();
    // A conflicted invoice is never auto-sent: any write would destroy the server's different content. It
    // stays local until resolveInvoiceConflict() picks a winner.
    if (inv._conflict) { conflicts.push(inv.billingPeriod || '(no period)'); return Promise.resolve(); }
    var payload = {
      homecare_client_id: clientDbId,
      billing_period: inv.billingPeriod || '',
      status: inv.status || 'draft',
      invoice_note: inv.invoiceNote || '',
      invoice_data: inv.data ? JSON.stringify(inv.data) : null,
    };
    var isNew = !inv.dbId;
    // An invoice with a server rowVersion but no dbId has lost its id. Sending it as new would skip the
    // version check, so report a conflict and let a reload restore the id.
    if (isNew && inv.rowVersion) { conflicts.push(inv.billingPeriod || '(no period)'); return Promise.resolve(); }
    if (!isNew) {
      payload.id = inv.dbId; // existing -> UPDATE; else INSERT
      // Send the concurrency token when we have one; omit for invoices loaded before this
      // feature (the backend then does an unconditional update and returns a fresh token).
      if (inv.rowVersion) payload.expected_version = inv.rowVersion;
    }
    var period = inv.billingPeriod || '', savedAt = inv.savedAt;
    return fetch(API_BASE + '/invoices', {
      method: 'POST', headers: apiHeaders(), body: JSON.stringify(payload),
    }).then(function (r) {
      if (r.status === 409) {
        // The server already has a row for this client+period: adopt its id and retry as an update instead of
        // duplicating. see DECISIONS.md#invoice-immutability
        return r.json().catch(function(){ return null; }).then(function (bodyJson) {
          // Paid, or being sent: nobody else edited it, so say what the server said.
          // Held like a conflict, so the edit can be tried again or discarded instead of failing every save.
          if (bodyJson && (bodyJson.locked || bodyJson.sendUnresolved)) {
            _adoptInvoiceConflict(ref, period, savedAt, inv, inv.dbId || bodyJson.id, null, null, true, inv.rowVersion, bodyJson.error);
            refused.push('Invoice ' + (period || '(no period)') + ' was not saved. ' + bodyJson.error);
            conflicts.push(period || '(no period)');
            return null;
          }
          if (!(bodyJson && bodyJson.id)) { conflicts.push(period || '(no period)'); return null; }
          var serverId = bodyJson.id, serverVer = bodyJson.row_version || null;
          return fetch(API_BASE + '/invoices?clientId=' + encodeURIComponent(clientDbId), { headers: apiHeaders() })
            .then(function (rr) { return rr.ok ? rr.json() : null; })
            .catch(function () { return null; })
            .then(function (rows) {
              var srv = Array.isArray(rows) ? rows.filter(function (x) { return x && x.id === serverId; })[0] : null;
              // Compare every field this save would have written. If the server could not be read,
              // `srv` is null and we treat it as a conflict — fail closed, never overwrite blind.
              var same = !!srv &&
                String(srv.invoice_data || '')  === String(payload.invoice_data || '') &&
                String(srv.billing_period || '') === String(payload.billing_period || '') &&
                String(srv.status || 'draft')    === String(payload.status || 'draft') &&
                String(srv.invoice_note || '')   === String(payload.invoice_note || '');
              _adoptInvoiceConflict(ref, period, savedAt, inv, serverId,
                                    same ? serverVer : null, same ? sig : null, !same, serverVer);
              if (!same) conflicts.push(period || '(no period)');
              return null;
            });
        });
      }
      if (!r.ok) {
        // The server explains WHY (e.g. an invoice note over the 1000-character limit, naming the
        // length). Throwing the bare status discarded it and the owner saw only "HTTP 400".
        return r.json().catch(function () { return null; }).then(function (eb) {
          var msg = (eb && eb.error) ? String(eb.error) : ('HTTP ' + r.status);
          var er = new Error('Invoice ' + (period || '(no period)') + ': ' + msg); er.status = r.status; throw er;
        });
      }
      return r.json();
    }).then(function (result) {
      if (result) writeBacks.push({ isNew: isNew, dbId: inv.dbId, period: period, savedAt: savedAt, newId: result.id, newVersion: result.row_version, sig: sig });
    }).catch(function (e) {
      console.error('Sync invoice error (' + period + '):', e);
      if (!hardError) hardError = e;
    });
  })).then(function () {
    // One LS pass: persist new dbIds + fresh row_versions by invoice IDENTITY (dbId for
    // existing; period + savedAt for brand-new) so the next save carries the right token.
    if (writeBacks.length) {
      // By key: a rename during the save must not drop the new ids or hand them to whoever has the old
      // name now.
      var r2 = _recOf(ref);
      if (r2 && r2.invoices) {
        writeBacks.forEach(function (w) {
          var cand;
          if (w.isNew) {
            cand = r2.invoices.filter(function (x) { return !x.dbId && (x.billingPeriod || '') === w.period && x.savedAt === w.savedAt; });
            if (cand.length !== 1) cand = r2.invoices.filter(function (x) { return !x.dbId && (x.billingPeriod || '') === w.period; });
            if (cand.length === 1 && w.newId) { cand[0].dbId = w.newId; if (w.newVersion) cand[0].rowVersion = w.newVersion; cand[0]._synced = w.sig; }
          } else {
            cand = r2.invoices.filter(function (x) { return x.dbId === w.dbId; });
            if (cand.length === 1) { if (w.newVersion) cand[0].rowVersion = w.newVersion; cand[0]._synced = w.sig; }
          }
        });
        saveClients(getClients());
      }
    }
    if (conflicts.length && hardError) {
      // Both happened: throw the hard failure, not the conflict, so _markClientUnsaved protects the failed
      // invoice.
      var be = new Error(hardError.message +
        ' (Also: invoice ' + conflicts.join(', ') + ' was changed by someone else.)');
      throw be;
    }
    if (conflicts.length) {
      // Another user changed these invoices since we loaded them. The stale write was rejected, so surface it
      // for a reload.
      var ce = new Error(refused.length === conflicts.length ? refused.join('\n') : 'Invoice ' + conflicts.join(', ') + ' was changed by someone else. Your copy is kept ' +
        'locally and is NOT being sent, so nothing was overwritten. Reload to see the server copy, then either ' +
        're-apply your edit or keep the server version.');
      ce.isConflict = true;
      ce.conflictPeriods = conflicts.slice();
      setTimeout(function () { _offerInvoiceConflict(ref, conflicts.slice(), clientDbId); }, 0);
      throw ce;
    }
    if (hardError) throw hardError;
  });
}

// Restores a client on the server; rejects (with its message) when it wasn't. opts.id: the backup's id
// (only for a backup of this database); opts.targetId: the client the owner chose. A same-name client
// the server can't match by id comes back as {sameName:[candidates]}, with nothing written.
function restoreClientOnServer(name, rec, opts){
  rec=rec||{}; opts=opts||{};   // name: the client's name, never a file or store key
  var client=_clientBody(name, rec, opts.id||undefined);
  var _ssn=String(rec.ssn||'').trim(), _ssnBad=_ssn&&!/^\d{3}-?\d{2}-?\d{4}$/.test(_ssn);
  if(!_ssn||_ssnBad) delete client.ssn;
  if(/[*•]/.test(_ssn)) _ssnBad=false;   // a masked backup: already explained
  var invoices=(Array.isArray(rec.invoices)?rec.invoices:[]).map(function(iv){
    return { billing_period: iv.billingPeriod||'', status: iv.status||'draft', invoice_note: iv.invoiceNote||'',
      invoice_data: iv.data?JSON.stringify(iv.data):null,
      send_state: iv.sendState||'', send_recipient: iv.sendRecipient||'', send_claimed_at: iv.sendClaimedAt||'' };   // an unconfirmed send stays unconfirmed
  });
  var body={client:client,invoices:invoices};
  if(opts.targetId) body.target_id=opts.targetId;
  else if(opts.createNew) body.create_new=true;
  if(opts.id&&opts.databaseId) body.database_id=opts.databaseId;
  if(opts.restoreKey) body.restore_key=opts.restoreKey;
  if(opts.notIds&&opts.notIds.length) body.not_ids=opts.notIds;
  var nl=_backupNotes(rec); if(nl.length) body.notes=nl;
  return apiRequest('POST','/homecare-clients/restore',body).then(function(r){
    if(r.status===409&&r.data&&r.data.code==='same_name') return {sameName:r.data.candidates||[]};
    if(!r.ok) throw new Error(r.error||('HTTP '+r.status));
    return Object.assign({}, r.data||{}, _ssnBad?{ssnIncomplete:true}:{});
  });
}
// Asks, for each backup client that shares a name with a client here, whether they are the same person.
// "Same person" restores into that client (by its id); anything else skips it. One question at a time.
// True or false, however the dialog closes (Escape included), or the restore never finishes.
function _askRestore(text, okText, cancelText, title){
  return new Promise(function(resolve){
    var done=false, modal=document.getElementById('confirmModal'), mo=null;
    var res=function(v){ if(done)return; done=true; if(mo)mo.disconnect(); resolve(v); };
    showConfirm(text,function(){res(true);},{title:title,okText:okText,danger:false,cancelText:cancelText,onCancel:function(){res(false);}});
    if(modal&&typeof MutationObserver==='function'){
      mo=new MutationObserver(function(){ if(!modal.classList.contains('open'))setTimeout(function(){res(false);},0); });
      mo.observe(modal,{attributes:true,attributeFilter:['class']});
    }
  });
}
function _whoLine(dob,mid,city){
  var m=/^(\d{4})-(\d{2})-(\d{2})/.exec(String(dob||'')); if(m)dob=m[2]+'/'+m[3]+'/'+m[1];
  var parts=[]; if(dob)parts.push('Date of birth '+dob); if(mid)parts.push('Medicaid '+mid); if(city)parts.push(city);
  return parts.length?parts.join(' \u00b7 '):'(no date of birth, Medicaid ID or city on file)';
}
function _askSameRestore(name, rec, cand){
  return _askRestore('The backup has a client named \u201c'+name+'\u201d, and a client with that name is already here. '+
    'The backup can\u2019t show they are the same person.\n\n'+
    'In the backup: '+_whoLine(rec.dob,rec.medicaidId,rec.city)+'\n'+
    'Here now: '+_whoLine(cand.dob,cand.medicaid_id,cand.city)+'\n\n'+
    'If they are the same person, the backup fills in only this client\u2019s empty fields and missing notes and months. '+
    'If not, you can add this one as a separate client next.','Same person','Not the same','Same name \u2014 same person?');
}
function _askSeparateRestore(name, rec){
  return _askRestore('Add \u201c'+name+'\u201d from the backup as a separate client?\n\n'+
    _whoLine(rec.dob,rec.medicaidId,rec.city)+'\n\nYou will then have more than one client with this name.','Add separate client','Skip','Not the same person');
}
// ref: the client's key (or, from older callers, its name). The id comes from that record, so a rename
// or a namesake can't make this delete someone else.
// What a delete was about: the client and invoices as the person saw them when the dialog opened.
function _seenForDelete(ref){
  var rec=_recOf(ref)||{};
  return { version: rec._rowVersion||'', invoices: (rec.invoices||[]).filter(function(iv){return iv&&iv.dbId;})
    .map(function(iv){return iv.dbId+'.'+(iv.rowVersion||'');}).join(',') };
}
async function deleteClientOnServer(ref, seen) {
  // Still being added: wait, or the server would keep a client this page says is gone.
  var adding=_createInFlight[ref];
  if (adding) { try { await adding; } catch (e) {} seen=_seenForDelete(ref); }
  var dbId = _clientIdFor(ref);
  if (!dbId) return { ok: true, status: 200, data: null };   // never reached the server
  seen = seen || _seenForDelete(ref);
  var r = await apiRequest('DELETE', '/homecare-clients/' + encodeURIComponent(dbId) +
    '?expected_version=' + encodeURIComponent(seen.version) + '&invoices=' + encodeURIComponent(seen.invoices));
  if (r.status === 404 && !r.stale) return { ok: true, status: 404, data: r.data };   // already gone
  if (r.conflict && r.data && r.data.changed) loadProfilesAPI();   // show what changed
  return r;
}

// ── INVOICE status update via API ───────────────────────────
// No separate status call: status persists through the invoice upsert (a PATCH double-wrote the row and
// self-conflicted). The backend PATCH route still exists but is unused.
// version: the copy the owner was looking at. A changed, sent or unconfirmed invoice is refused; that is final,
// so it is explained (onRefused, or a message) instead of offering Retry.
function deleteInvoiceAPI(dbId, clientName, billingPeriod, onDeleted, version, onRefused) {
  if (!dbId) { if (onDeleted) onDeleted(); return; }
  aiTrack('InvoiceDeleted',{invoiceDbId:dbId,clientName:clientName||'',billingPeriod:billingPeriod||''});
  // D10: onDeleted runs only on a confirmed 2xx, so a failed delete never removes the row locally while it
  // lives on the server.
  var doDel=function(){return surfaceSaveFailure(
    fetch(API_BASE + '/invoices/' + dbId + '?expected_version=' + encodeURIComponent(version || ''), { method: 'DELETE', headers: apiHeaders() })
      .then(async function(r){
        var j=null; try{ j=await r.json(); }catch(e){}
        if(r.status===409||r.status===428||r.status===403){
          var why=(j&&j.error)||'The invoice changed after this page loaded.';
          if(onRefused) onRefused(why); else showAlert('The '+(billingPeriod||'')+' invoice for '+(clientName||'this client')+' was not deleted. '+why,{title:'Not deleted',danger:true});
          if(typeof loadProfilesAPI==='function') loadProfilesAPI();
          return r;
        }
        // 404 means already gone (another device, or a double click), which is the goal: treat it as done.
        if(!r.ok && r.status!==404)throw new Error((j&&j.error)||('HTTP '+r.status));
        if(onDeleted) onDeleted(!!(j&&j.audited));
        return r;
      }),
    'Delete invoice',doDel);};
  doDel();
}

// ── Roster load merge ── the server is authoritative for rows it knows. Kept locally: an unsynced
// addition (no _rowVersion) and a row whose save failed (_unsaved). A synced row now absent was deleted.
function _rosterHas(o, k){ return Object.prototype.hasOwnProperty.call(o, k); }
function _rosterKeepLocal(row){ return !!row && (!row._rowVersion || row._unsaved === true); }
function _mergeRosterMap(serverMap, localMap){   // caregivers, supervisors (id-keyed objects)
  var out = {}, k;
  for (k in serverMap) if (_rosterHas(serverMap, k)) out[k] = serverMap[k];
  for (k in localMap){
    if (!_rosterHas(localMap, k) || !localMap[k]) continue;
    if (_rosterHas(out, k)) { if (localMap[k]._unsaved === true) out[k] = localMap[k]; }  // failed save wins
    else if (_rosterKeepLocal(localMap[k])) out[k] = localMap[k];                          // unsynced add
  }
  return out;
}
function _mergeRosterArr(serverArr, localArr){   // caseworkers (array of {id,…})
  var idx = {}; (serverArr || []).forEach(function(x, i){ if (x && x.id != null) idx[x.id] = i; });
  var out = (serverArr || []).slice();
  (localArr || []).forEach(function(x){
    if (!x || x.id == null) return;
    if (idx[x.id] != null) { if (x._unsaved === true) out[idx[x.id]] = x; }   // failed save wins
    else if (_rosterKeepLocal(x)) out.push(x);                                 // unsynced add
  });
  return out;
}
// A 409 isn't a failed save: the server holds a newer row, so let its copy through. Only genuine failures
// (network, 5xx) keep the local copy, or every retry re-sends the same stale version.
function _isConflict(e){ return !!(e && e.isConflict); }
// Flag/clear the "this row's save failed" marker used by the merges above.
function _rosterMarkUnsaved(kind, id, failed){
  try{
    if (kind === 'task'){
      var tds = getTodos(); var t = tds.find(function(x){ return x && String(x.id) === String(id); });
      if (!t) return; if (failed) t._unsaved = true; else delete t._unsaved; saveTodos(tds);
      return;
    }
    if (kind === 'caseworker'){
      var cws = getCaseworkers(); var c = cws.find(function(x){ return x && String(x.id) === String(id); });
      if (!c) return; if (failed) c._unsaved = true; else delete c._unsaved; saveCaseworkersLS(cws);
    } else if (kind === 'supervisor'){
      var sups = getSupervisors(); if (!sups[id]) return;
      if (failed) sups[id]._unsaved = true; else delete sups[id]._unsaved; saveSupervisorsLS(sups);
    } else {
      var cgs = getCaregivers(); if (!cgs[id]) return;
      if (failed) cgs[id]._unsaved = true; else delete cgs[id]._unsaved; saveCaregiversLS(cgs);
    }
  }catch(e){ /* storage full / parse error — the merge just falls back to server-wins */ }
}
function loadCaregiversAPI() {
  syncStart();
  var _t = _loadTicket();
  return fetch(API_BASE + '/caregivers', { headers: apiHeaders() })
    .then(function (r) {
      if (!r.ok) throw new Error('HTTP ' + r.status);
      return r.json();
    })
    .then(function (cgs) {
      if (!Array.isArray(cgs)) { console.warn('Caregivers API returned non-array:', cgs); syncEnd(); return; }
      var obj = {};
      cgs.forEach(function (cg) {
        obj[cg.id] = {
          name: cg.name, firstName: cg.first_name || '', lastName: cg.last_name || '',
          middleName: cg.middle_name || '', nickname: cg.nickname || '',
          status: cg.status, phone: cg.phone, email: cg.email,
          hireDate: cg.hire_date || cg.start_date || '',
          emptype: cg.emptype || cg.role || '',
          payRate: cg.pay_rate || '', maxHours: cg.max_hours || '',
          certs: cg.certifications || '',
          ecName: cg.ec_name || '', ecPhone: cg.ec_phone || '',
          champsId: cg.champs_id || '', gender: cg.gender || '',
          miloginUsername: cg.milogin_username || '', miloginPassword: cg.milogin_password || '',
          street: cg.street || '', city: cg.city || '',
          state: cg.state || '', zip: cg.zip || '', county: cg.county || '',
          dob: cg.dob || '', driversLicense: cg.drivers_license || '',
          noBirthdayEmail: !!cg.no_birthday_email,
          // The list endpoint no longer returns the full SSN (minimum necessary) — only the last 4,
          // which is what the masked export needs. The full value is fetched when the field is focused.
          ssn: cg.ssn || '', ssnLast4: cg.ssn_last4 || '',
          ssnOnFile: !!cg.ssn_present, miloginOnFile: !!cg.milogin_present,   // stored, even if it can't be read
          notes: cg.notes || '',
          _rowVersion: cg.row_version_hex || null   // optimistic-concurrency token
        };
        obj[cg.id]._base = _rosterBaseOf(_cgBody(cg.id, obj[cg.id]));
      });
      // A save may have started DURING this fetch — its writes aren't in this response, so merging
      // now would show pre-save data (mirrors the guard in loadProfilesAPI).
      if (_loadStale(_t)) { syncEnd(); return; }
      // Merge so an unsynced local addition survives. A synced row missing from the response counts as deleted,
      // so a transient empty response empties the roster until the next load.
      saveCaregiversLS(_mergeRosterMap(obj, getCaregivers()));
      _loadOk.caregivers++;
      // Repaint now that data is in, or a cold cache renders an empty grid that never refreshes.
      if (typeof renderCaregiverGrid === 'function' && document.getElementById('cgTableBody')) renderCaregiverGrid();
      // Also refresh the dashboard count + client table caregiver column, so a cold load
      // never shows a false "0 caregivers" or blank caregiver names once the data lands.
      if (typeof updateStats === 'function') updateStats();
      if (typeof renderClientTable === 'function' && document.getElementById('clientTableBody')) renderClientTable();
      _restoreRouteAfterLoad();
      syncEnd();
    }).catch(function (e) { console.error('Load caregivers error:', e); showDbError('caregivers'); syncEnd(); });
}
// Roster saves join the same in-flight counter as client saves, so a background reload can't briefly show
// pre-save data.
function _trackRosterSave(p){
  _savesInFlight++; _saveGen++;
  Promise.resolve(p).then(function(){_savesInFlight--;_saveGen++;},function(){_savesInFlight--;_saveGen++;});
  return p;
}
// ── Roster saves: only the fields that changed ── _base is the record as last read or saved. After a
// version clash the save re-sends on the current version if the other person changed none of its fields.
var _ROSTER_SECRET = { ssn: 1, milogin_password: 1 };   // sent only when typed; never compared
function _rosterNorm(v){
  if (v === true) return '1'; if (v === false) return '0'; if (v == null) return '';
  var t = String(v).trim(); return /^\d{4}-\d{2}-\d{2}T/.test(t) ? t.slice(0, 10) : t;
}
function _rosterBaseOf(full){ var b = {}; Object.keys(full).forEach(function(k){ if (!_ROSTER_SECRET[k]) b[k] = full[k]; }); return b; }
// always: fields sent even when unchanged (the server needs them).
function _rosterDiff(full, base, always){
  if (!base) return { body: full, changed: null };
  var out = { id: full.id }, changed = [];
  Object.keys(full).forEach(function(k){
    if (k === 'id') return;
    if (_ROSTER_SECRET[k]) { if (full[k]) { out[k] = full[k]; changed.push(k); } return; }
    if (_rosterNorm(full[k]) !== _rosterNorm(base[k]) || (always && always[k])) { out[k] = full[k]; changed.push(k); }
  });
  return { body: out, changed: changed };
}
// POST, and after a 409 retry once on the current version if none of `changed` was changed by the other
// person. Resolves the response body (with _rebased when retried); throws a conflict otherwise.
function _rosterPost(path, body, changed, base, conflictMsg){
  var post = function(b){ return fetch(API_BASE + path, { method: 'POST', headers: apiHeaders(), body: JSON.stringify(b), keepalive: true }); };
  var conflict = function(){ var ce = new Error(conflictMsg); ce.isConflict = true; return ce; };
  return post(body).then(function(r){
    if (r.status !== 409) return r;
    if (!changed || !base || changed.some(function(k){ return _ROSTER_SECRET[k]; })) throw conflict();
    return fetch(API_BASE + path, { headers: apiHeaders() })
      .then(function(rl){ return rl.ok ? rl.json() : null; }).catch(function(){ return null; })
      .then(function(list){
        var row = (list || []).find(function(x){ return x && String(x.id) === String(body.id); });
        var ver = row && row.row_version_hex;
        if (!ver || changed.some(function(k){ return _rosterNorm(row[k]) !== _rosterNorm(base[k]); })) throw conflict();
        return post(Object.assign({}, body, { expected_version: ver })).then(function(r2){
          if (r2.status === 409) throw conflict();
          r2._rebased = true; return r2;
        });
      });
  }).then(function(r){
    if (r.status === 404) return r;
    if (!r.ok) throw new Error('HTTP ' + r.status);
    var rb = !!r._rebased;
    return r.json().then(function(j){ if (rb && j) j._rebased = true; return j; });
  });
}
// After a merged save, reload the list so the other person's changes show here too.
function _rosterReloadSoon(load){ setTimeout(function(){ if (typeof load === 'function') load(); }, 50); }
function _cgBody(id, cg){
  return {
        id: id, name: cg.name || '',
        first_name: cg.firstName || '', last_name: cg.lastName || '',
        middle_name: cg.middleName || '', nickname: cg.nickname || '',
        role: cg.emptype || '', emptype: cg.emptype || '',
        phone: cg.phone || '', email: cg.email || '',
        start_date: cg.hireDate || '', hire_date: cg.hireDate || '',
        status: cg.status || 'active', notes: cg.notes || '',
        street: cg.street || cg.address || '', city: cg.city || '',
        state: cg.state || '', zip: cg.zip || '', county: cg.county || '',
        pay_rate: cg.payRate || '', max_hours: cg.maxHours || '',
        certifications: cg.certs || cg.certifications || '',
        ec_name: cg.ecName || '', ec_phone: cg.ecPhone || '',
        champs_id: cg.champsId || '', gender: cg.gender || '',
        milogin_username: cg.miloginUsername || '', milogin_password: cg.miloginPassword || '',
        // Identity (sensitive — these fields are masked in exports too)
        dob: cg.dob || '', drivers_license: cg.driversLicense || '', ssn: cg.ssn || '',
        no_birthday_email: cg.noBirthdayEmail ? 1 : 0
  };
}
function saveCaregiverAPI(id, cg, quiet) {
  var _doSave = function(){
    var full = _cgBody(id, cg);
    // S8: only send ssn when present; omitting it makes the backend keep the stored value.
    if (!full.ssn || /^\*+-\*+-/.test(full.ssn)) delete full.ssn;
    if (!full.milogin_password) delete full.milogin_password;
    var base = cg._rowVersion ? cg._base : null;
    var d = _rosterDiff(full, base), body = d.body;
    if (d.changed && !d.changed.length) return Promise.resolve({ id: id, row_version: cg._rowVersion, unchanged: true });
    // Optimistic concurrency: a stale save is refused (409), then merged if the edits don't overlap.
    if (cg._rowVersion) body.expected_version = cg._rowVersion;
    // keepalive (in _rosterPost) survives tab close, so the pagehide note flush can deliver.
    return _rosterPost('/caregivers', body, d.changed, base,
      "This caregiver's info was changed by someone else, in the same fields you changed. Reload to get the latest, then re-apply your edit.")
    .then(function(r){
      if (r && r.status === 404) {
        // The server refuses to quietly re-add a record someone deleted. Reload to see the current list.
        var de = new Error("This caregiver was deleted by someone else, so your edit was not saved. Reload to see the current list.");
        de.isConflict = true; throw de;
      }
      return r;
    }).then(function(result){
      // Refresh the concurrency token so the NEXT save carries the current one, and the base it compares to.
      if (result && result.row_version) {
        cg._rowVersion = result.row_version; cg._base = _rosterBaseOf(full);
        var cgs = getCaregivers(); if (cgs[id]) { cgs[id]._rowVersion = result.row_version; cgs[id]._base = cg._base; saveCaregiversLS(cgs); }
      }
      if (result && result.links_revoked) showToast('The email or date of birth changed, so '+(result.links_revoked===1?'the open signing link was':result.links_revoked+' open signing links were')+' cancelled. Send a new one from Documents.', 9000);
      if (result && result._rebased) _rosterReloadSoon(loadCaregiversAPI);
      // The server now holds this SSN: drop it from memory so later saves don't send it again.
      if (body.ssn) {
        cg.ssnLast4 = String(body.ssn).replace(/\D/g, '').slice(-4); cg.ssnOnFile = true;
        var held = getCaregivers(); if (held[id]) { held[id].ssnLast4 = cg.ssnLast4; held[id].ssnOnFile = true; saveCaregiversLS(held); }
      }
      if (body.milogin_password) { var hm = getCaregivers(); cg.miloginOnFile = true; if (hm[id]) { hm[id].miloginOnFile = true; saveCaregiversLS(hm); } }
      if (body.ssn && _cgSsnMem[id] === body.ssn) { delete _cgSsnMem[id]; delete cg.ssn; }
      return result;
    });
  };
  var _pr = quiet ? _doSave() : trackSave(cg.name||id, _doSave);
  _pr.then(function(){ _rosterMarkUnsaved('caregiver', id, false); },
           function(e){ _rosterMarkUnsaved('caregiver', id, !_isConflict(e)); });  // handled here; caller keeps _pr
  return _trackRosterSave(_pr);
}
var _ROSTER={
  caregiver:{path:'/caregivers/',reload:function(){return Promise.all([loadCaregiversAPI(),loadProfilesAPI()]);},
    get:function(id){return getCaregivers()[id];},drop:function(id){var m=getCaregivers();delete m[id];saveCaregiversLS(m);}},
  caseworker:{path:'/caseworkers/',reload:function(){return Promise.all([loadCaseworkersAPI(),loadProfilesAPI()]);},
    get:function(id){return getCaseworkers().find(function(c){return c&&String(c.id)===String(id);});},drop:function(id){saveCaseworkersLS(getCaseworkers().filter(function(c){return !c||String(c.id)!==String(id);}));}},
  supervisor:{path:'/supervisors/',reload:function(){return Promise.all([loadSupervisorsAPI(),loadCaseworkersAPI()]);},
    get:function(id){return getSupervisors()[id];},drop:function(id){var m=getSupervisors();delete m[id];saveSupervisorsLS(m);}}
};
// The records as seen when the delete dialog opened.
function _rosterSeen(kind,ids){
  return ids.map(function(id){var x=_ROSTER[kind].get(id);return x?{id:id,name:x.name||String(id),version:x._rowVersion||''}:null;}).filter(Boolean);
}
// Deletes them on the server, then here. Resolves to the names deleted and the ones that were not, with why.
async function _deleteRoster(kind,seen){
  var K=_ROSTER[kind], out={deleted:[],failed:[]}, reload=false;
  for(var i=0;i<seen.length;i++){
    var x=seen[i], r={ok:true,data:null};
    if(x.version){   // no version: it never reached the server
      r=await apiRequest('DELETE',K.path+encodeURIComponent(x.id)+'?expected_version='+encodeURIComponent(x.version));
      if(r.stale)return out;
    }
    if(!r.ok&&r.status!==404){
      out.failed.push(x.name+': '+(r.error||'the server did not answer')); if(r.conflict||r.network)reload=true; continue;
    }
    K.drop(x.id); out.deleted.push(x.name);
    // The server clears the links itself. The one before this release answers without `detached`.
    if(r.data&&r.data.detached!=null)reload=true; else _detachDeletedRoster(kind,x.id,x.name);
  }
  if(reload){ try{ await K.reload(); }catch(e){} }
  if(out.failed.length)showAlert((out.deleted.length?out.deleted.length+' deleted.\n\n':'')+'Not deleted:\n• '+out.failed.join('\n• '),{title:'Not deleted',danger:true});
  return out;
}

// ── TASKS API ────────────────────────────────────────────────
function loadTasksAPI() {
  var _t = _loadTicket();
  return fetch(API_BASE + '/tasks?source=homecare', { headers: apiHeaders() })
    .then(function (r) { if (!r.ok) throw new Error('HTTP ' + r.status); return r.json(); })
    .then(function (tasks) {
      var todos = (Array.isArray(tasks) ? tasks : []).map(function (t) {
        // CRITICAL: id must be a string like todoId()'s ('td_xxx_yyy'), or every task button's strict-equality
        // lookup silently fails.
        return {
          id: String(t.id), dbId: t.id, text: t.task_text, done: !!t.done, doneAt: t.done_at || null,
          due: t.due_date ? t.due_date.split('T')[0] : '',
          client: (t.record_type === 'client' && _clientNameById(t.record_id)) || t.client_name || '',
          priority: t.priority || 'normal', note: t.note || '',
          parentId: t.parent_id ? String(t.parent_id) : null,
          status: t.status || 'open', waitingOn: t.waiting_on || '', assignee: t.assigned_to || '',
          category: t.category || '', recordType: t.record_type || '', recordId: t.record_id || '',
          sourceKey: t.source_key || '', autoReason: t.auto_reason || '',
          rowVersion: t.row_version || null,
        };
      });
      // Merge so a task created during the load survives; a task with a dbId that's gone from the server was
      // deleted elsewhere. Skip merging while a save is in flight, or the just-ticked task reverts.
      if(_loadStale(_t))return;
      // A server without the task-workflow update returns no key; keep ours, or every load would
      // re-create the same automatic task.
      var _keys={}; getTodos().forEach(function(t){if(t&&t.dbId&&t.sourceKey)_keys[t.dbId]=t.sourceKey;});
      var _keyless=0;
      todos.forEach(function(t){if(!t.sourceKey&&_keys[t.dbId]){t.sourceKey=_keys[t.dbId];_keyless++;}});
      saveTodos(_mergeByIdKeepUnsynced(todos, getTodos(), 'dbId'));
      _loadOk.tasks++;
      _tasksLoadedOnce=!_keyless; setTimeout(function(){runAutoTasks();},1500);
      // Re-render if user is currently on the tasks page so DB-loaded tasks become clickable
      if(document.getElementById('page-tasks')&&document.getElementById('page-tasks').classList.contains('active')){
        renderTodos();updateTaskBadge();
      }
    }).catch(function (e) { console.error('Load tasks error:', e); showDbError('tasks'); });
}
// A task about a client carries the client's id, so it follows a rename. The name the person sees and
// picked wins; a name no longer in the list (renamed elsewhere) is taken from the id.
function _linkTaskClient(t){
  if(!t||(t.recordType&&t.recordType!=='client'))return false;
  var before=(t.recordType||'')+'|'+(t.recordId||'')+'|'+(t.client||'');
  // A task already linked to a client that still exists stays with that client; the name is only
  // a label. Linking by name is for tasks that have no id yet.
  var linked=(t.recordType==='client'&&t.recordId)?_clientNameById(t.recordId):null;
  if(linked){ t.client=linked; }
  // Linked by id to a client not here (not loaded yet, or deleted): never relink it to whoever has the name.
  else if(t.recordType==='client'&&/^\d+$/.test(String(t.recordId||''))){ /* keep */ }
  else if(!t.client){ t.recordType=''; t.recordId=''; }
  else{
    var id=_clientIdFor(t.client);
    if(id){ t.recordType='client'; t.recordId=String(id); }
  }
  return before!==(t.recordType||'')+'|'+(t.recordId||'')+'|'+(t.client||'');
}
// After the client list loads: tasks linked by id show the client's current name.
function _relabelTasksById(){
  var td=getTodos(), ch=false;
  td.forEach(function(t){
    if(t&&t.recordType==='client'&&t.recordId){ var n=_clientNameById(t.recordId); if(n&&n!==t.client){ t.client=n; ch=true; } }
  });
  if(ch)saveTodos(td);
  return ch;
}
function saveTaskAPI(todo) {
  if (_linkTaskClient(todo)) {
    var _all = getTodos(), _i = _all.findIndex(function (x) { return x && x.id === todo.id; });
    if (_i >= 0) { _all[_i].recordType = todo.recordType; _all[_i].recordId = todo.recordId; _all[_i].client = todo.client; saveTodos(_all); }
  }
  // If this task has no server row yet and a create is already in flight for it, wait for that one
  // to assign the id and then save AGAINST it — instead of racing it into a second INSERT.
  if (todo && !todo.dbId && _taskCreateInFlight[todo.id]) {
    return _taskCreateInFlight[todo.id].then(function () { return saveTaskAPI(todo); });
  }
  var _isCreate = !!(todo && !todo.dbId);
  // Edits of one task go out one at a time, each carrying the version the previous one returned.
  // Sent together, a quick tick-then-untick would carry the same version and the second would 409.
  var _key = todo && todo.id;
  var _prev = _key != null && _taskSaveChain[_key];
  var _p = _prev ? _prev.then(function () { return _saveTaskAPIInner(todo); }) : _saveTaskAPIInner(todo);
  if (_key != null) {
    var _tail = Promise.resolve(_p).catch(function () {});
    _taskSaveChain[_key] = _tail;
    _tail.then(function () { if (_taskSaveChain[_key] === _tail) delete _taskSaveChain[_key]; });
  }
  if (_isCreate && todo && todo.id != null) {
    _taskCreateInFlight[todo.id] = Promise.resolve(_p).catch(function () {})
      .then(function () { delete _taskCreateInFlight[todo.id]; });
  }
  return _p;
}
function _saveTaskAPIInner(todo) {
  // Join the in-flight counter the loaders gate on. _rosterSaveMarked adds the durable dirty flag, so a
  // failed edit to a synced task isn't reverted by the next load.
  return _trackRosterSave(_rosterSaveMarked('task', todo.id, trackSave('task: '+(todo.text||'').slice(0,32), function(){
    return fetch(API_BASE + '/tasks', {
      method: 'POST', headers: apiHeaders(),
      body: JSON.stringify({
        id: todo.dbId || undefined, text: todo.text, done: todo.done ? 1 : 0,
        due: todo.due || null, client: todo.client || '', priority: todo.priority || 'normal', source: 'homecare',
        parent_id: _taskParentDbId(todo), note: todo.note || null, done_at: todo.doneAt || null,
        status: todo.status || 'open', waiting_on: todo.waitingOn || null, assigned_to: todo.assignee || null,
        category: todo.category || null, record_type: todo.recordType || null, record_id: todo.recordId || null,
        source_key: todo.sourceKey || null, auto_reason: todo.autoReason || null,
        // An edit only applies if the task is still the one this browser last read.
        expected_version: (todo.dbId && _taskVersion(todo)) || undefined,
      }),
    }).then(function (r) {
      if (r.status === 409 || (r.status === 404 && todo.dbId)) {
        // Not retried: the next load shows the server's copy (or drops a deleted task).
        var ce = new Error(r.status === 409
          ? 'This task was changed by someone else, so your edit was not saved. Showing their version.'
          : 'This task was deleted by someone else, so your edit was not saved.');
        ce.isConflict = true;
        setTimeout(function () { if (typeof loadTasksAPI === 'function') loadTasksAPI(); }, 0);
        throw ce;
      }
      if (!r.ok) throw new Error('HTTP ' + r.status);
      return r.json();
    }).then(function (result) {
      if (result && result.row_version) {
        todo.rowVersion = result.row_version;
        try{ var _v=getTodos(); var _vi=_v.findIndex(function(x){return x && x.id===todo.id;});
             if(_vi>=0){ _v[_vi].rowVersion=result.row_version; saveTodos(_v); } }catch(e){}
      }
      // Another browser already made this automatic task: keep theirs, drop our copy.
      if (result && result.existing && !todo.dbId) {
        try{ var _a=getTodos(); if(_a.some(function(x){return x && String(x.dbId)===String(result.id);})){
          saveTodos(_a.filter(function(x){return !(x && x.id===todo.id);})); return result; } }catch(e){}
      }
      if (!todo.dbId && result.id) {
        todo.dbId = result.id;
        // Persist the new dbId: callers run saveTodos() before this resolves, so without the write-back the next
        // load keeps both copies, a duplicate task.
        try{ var _t=getTodos(); var _i=_t.findIndex(function(x){return x && x.id===todo.id;});
             if(_i>=0 && !_t[_i].dbId){ _t[_i].dbId=result.id; saveTodos(_t); } }catch(e){}
      }
      return result;
    });
  })));
}
// The newest version this browser holds for a task: the stored copy, which a finished save updated.
function _taskVersion(todo){
  try{ var cur=getTodos().find(function(x){return x && x.id===todo.id;}); if(cur&&cur.rowVersion)return cur.rowVersion; }catch(e){}
  return todo.rowVersion || null;
}
// A follow-up stores its parent's LOCAL id (td_...), meaningless to the server, so send the parent's DB id.
// If the parent isn't created yet, send null; the link is restored on the child's next save.
function _taskParentDbId(todo){
  var pid=todo&&todo.parentId; if(!pid)return null;
  try{
    var parent=getTodos().find(function(x){return x&&String(x.id)===String(pid);});
    if(parent&&parent.dbId)return parent.dbId;
    if(/^\d+$/.test(String(pid)))return pid;   // already a DB id (a task loaded from the server)
  }catch(e){}
  return null;
}
// One create in flight per task: dbId exists only after the first POST resolves, so a quick second save
// would INSERT a duplicate.
var _taskCreateInFlight = Object.create(null);
function deleteTaskAPI(dbId, version) {
  if (!dbId) return;
  // Sends the version it read, so a task someone else changed meanwhile isn't deleted (409). A 404 means
  // it is already gone.
  var url = API_BASE + '/tasks/' + encodeURIComponent(dbId) + (version ? '?expected_version=' + encodeURIComponent(version) : '');
  // D10: surface a failure/retry so a "deleted" task can't reappear on next sync.
  var doDel=function(){return surfaceSaveFailure(
    fetch(url, { method: 'DELETE', headers: apiHeaders() })
      .then(function(r){
        if(r.status===404)return r;
        if(r.status===409){
          showToast('A task was changed by someone else, so it was not removed. It is back on the list.',6000);
          if(typeof loadTasksAPI==='function')loadTasksAPI();
          return r;
        }
        if(!r.ok)throw new Error('HTTP '+r.status);return r;}),
    'Delete task',doDel);};
  doDel();
}

//  CASEWORKERS — Azure SQL is the source of truth; the local copy is a cache refilled on sign-in.
// A client's caseworker is found by linked id; by name only without a working id link, and only when
// exactly one caseworker has that name.
function _cwNameKey(n){ return String(n||'').replace(/\s+/g,' ').trim().toLowerCase(); }
function _cwByUniqueName(name,cws){
  var k=_cwNameKey(name); if(!k)return null;
  var hits=(cws||[]).filter(function(c){ return c&&_cwNameKey(c.name)===k; });
  return hits.length===1?hits[0]:null;
}
function _clientCaseworker(prof,cws,nameOverride){
  cws=cws||getCaseworkers()||[];
  if(prof&&prof.caseworkerId!=null&&prof.caseworkerId!==''){
    // Linked to someone who is gone: nobody, never whoever shares the name.
    return cws.find(function(c){ return c&&String(c.id)===String(prof.caseworkerId); })||null;
  }
  return _cwByUniqueName(nameOverride||(prof&&prof.worker),cws);
}
// Is cw this client's caseworker (by the same rule)?
function _isClientsCaseworker(prof,cw,cws){ var c=_clientCaseworker(prof,cws); return !!(c&&cw&&String(c.id)===String(cw.id)); }
function getCaseworkers(){try{return JSON.parse(_store.getItem('lhca_caseworkers')||'[]');}catch(e){return[];}}
function saveCaseworkersLS(arr){_store.setItem('lhca_caseworkers',JSON.stringify(arr));}
function loadCaseworkersAPI(){
  syncStart();
  var _t = _loadTicket();
  return fetch(API_BASE + '/caseworkers', { headers: apiHeaders() })
    .then(function(r){ if(!r.ok)throw new Error('HTTP '+r.status); return r.json(); })
    .then(function(rows){
      var arr = (rows||[]).map(function(c){
        // D7: map middle_name/nickname back so they survive a reload (was dropping both).
        return { id:c.id, name:c.name||'', title:c.title||'', first_name:c.first_name||'', middle_name:c.middle_name||'', last_name:c.last_name||'', nickname:c.nickname||'',
                 agency:c.agency||'', org:c.org||'', phone:c.phone||'', email:c.email||'', fax:c.fax||'',
                 street:c.street||'', city:c.city||'', state:c.state||'', zip:c.zip||'', county:c.county||'',
                 notes:c.notes||'', supervisor_id:c.supervisor_id||'',
                 _rowVersion:c.row_version_hex||null };   // optimistic-concurrency token
      });
      arr.forEach(function(x){ x._base = _rosterBaseOf(_cwBody(x)); });
      if (_loadStale(_t)) { syncEnd(); return; }   // signed out, or a save raced this fetch
      // D11: merge so a transient empty/partial response can't wipe the cache and an unsynced local addition
      // survives. A synced row missing from the server is dropped.
      saveCaseworkersLS(_mergeRosterArr(arr, getCaseworkers()));
      _cwLoadOk++;
      if (typeof renderCaseworkerList === 'function' && document.getElementById('cwList')) renderCaseworkerList();
      _restoreRouteAfterLoad();
      syncEnd();
    })
    .catch(function(e){ console.error('Load caseworkers error:', e); showDbError('caseworkers'); syncEnd(); });
}
// What a caseworker save sends: the record without the app's own markers.
function _cwBody(cw){ var b = Object.assign({}, cw); delete b._rowVersion; delete b._unsaved; delete b._base; return b; }
function saveCaseworkerAPI(cw, quiet){
  var _doSave = function(){
    var full = _cwBody(cw), base = cw._rowVersion ? cw._base : null;
    var d = _rosterDiff(full, base), body = d.body;
    if (d.changed && !d.changed.length) return Promise.resolve({ id: cw.id, row_version: cw._rowVersion, unchanged: true });
    // Optimistic concurrency: a stale save is refused (409), then merged if the edits don't overlap.
    if (cw._rowVersion) body.expected_version = cw._rowVersion;
    return _rosterPost('/caseworkers', body, d.changed, base,
      "This caseworker's info was changed by someone else, in the same fields you changed. Reload to get the latest, then re-apply your edit.")
    .then(function(r){
      if (r && r.status === 404) {
        // The server refuses to quietly re-add a record someone deleted. Reload to see the current list.
        var de = new Error("This caseworker was deleted by someone else, so your edit was not saved. Reload to see the current list.");
        de.isConflict = true; throw de;
      }
      return r;
    }).then(function(result){
      if (result && result.row_version) {
        cw._rowVersion = result.row_version; cw._base = _rosterBaseOf(full);
        var cws = getCaseworkers(); var c = cws.find(function(x){return x.id===cw.id;});
        if (c) { c._rowVersion = result.row_version; c._base = cw._base; saveCaseworkersLS(cws); }
      }
      if (result && result._rebased) _rosterReloadSoon(loadCaseworkersAPI);
      return result;
    });
  };
  var _pr = quiet ? _doSave() : trackSave(cw.name||cw.id||'caseworker', _doSave);
  _pr.then(function(){ _rosterMarkUnsaved('caseworker', cw.id, false); },
           function(e){ _rosterMarkUnsaved('caseworker', cw.id, !_isConflict(e)); });
  return _trackRosterSave(_pr);
}
function cwId(){return 'cw_'+Date.now()+'_'+Math.random().toString(36).slice(2,7);}

//  SUPERVISORS — managed inline via caseworker form dropdown
//  (no dedicated page; CC'd on monthly invoice emails when assigned)
function getSupervisors(){try{return JSON.parse(_store.getItem('lhca_supervisors')||'{}');}catch(e){return{};}}
function saveSupervisorsLS(map){_store.setItem('lhca_supervisors',JSON.stringify(map));}
function supId(){return 'sup_'+Date.now()+'_'+Math.random().toString(36).slice(2,7);}
function loadSupervisorsAPI(){
  syncStart();
  var _t = _loadTicket();
  return fetch(API_BASE+'/supervisors',{headers:apiHeaders()})
    .then(function(r){if(!r.ok)throw new Error('HTTP '+r.status);return r.json();})
    .then(function(rows){
      var map={};
      (rows||[]).forEach(function(s){
        map[s.id]={id:s.id,name:s.name||'',title:s.title||'',phone:s.phone||'',email:s.email||'',notes:s.notes||'',
          _rowVersion:s.row_version_hex||null};   // optimistic-concurrency token
        map[s.id]._base=_rosterBaseOf(_cwBody(map[s.id]));
      });
      if (_loadStale(_t)) { syncEnd(); return; }   // signed out, or a save raced this fetch
      // Merge so an unsynced addition survives and a transient empty response doesn't wipe the cache. Synced
      // supervisors carry _rowVersion, so deletes propagate.
      saveSupervisorsLS(_mergeRosterMap(map, getSupervisors()));
      _loadOk.supervisors++;
      // If a caseworker form is open, refresh its dropdown
      refreshSupervisorDropdowns();
      syncEnd();
    })
    .catch(function(e){console.error('Load supervisors error:',e);showDbError('supervisors');syncEnd();});
}
function saveSupervisorAPI(sup){
  return _trackRosterSave(_rosterSaveMarked('supervisor', sup.id, trackSave('supervisor: '+(sup.name||sup.id||''), function(){
    // Optimistic concurrency (mirror of caseworkers): send the row_version we last read so a stale
    // save is rejected (409) instead of silently overwriting another device's edit.
    var full=_cwBody(sup), base=sup._rowVersion?sup._base:null;
    // The server needs the name on every save, so it is always sent (and compared on a clash).
    var d=_rosterDiff(full, base, {name:1}), body=d.body;
    if(sup._rowVersion) body.expected_version=sup._rowVersion;
    return _rosterPost('/supervisors', body, d.changed, base,
      "This supervisor was changed by someone else, in the same fields you changed. Reload to get the latest, then re-apply your edit.")
    .then(function(r){
      if(r&&r.status===404){ var de=new Error("This supervisor was deleted by someone else, so your edit was not saved. Reload to see the current list."); de.isConflict=true; throw de; }
      return r;
    }).then(function(result){
      if(result&&result.row_version){
        sup._rowVersion=result.row_version; sup._base=_rosterBaseOf(full);
        var sups=getSupervisors(); if(sups[sup.id]){ sups[sup.id]._rowVersion=result.row_version; sups[sup.id]._base=sup._base; saveSupervisorsLS(sups); }
      }
      if(result&&result._rebased) _rosterReloadSoon(loadSupervisorsAPI);
      return result;
    });
  })));
}
// Attach the failed/succeeded marker to a save promise without changing what the caller receives.
function _rosterSaveMarked(kind, id, pr){
  pr.then(function(){ _rosterMarkUnsaved(kind, id, false); },
          function(e){ _rosterMarkUnsaved(kind, id, !_isConflict(e)); });
  return pr;
}
function populateSupervisorDropdown(selectEl,currentId){
  if(!selectEl)return;
  var sups=getSupervisors();
  var ids=Object.keys(sups).sort(function(a,b){return (sups[a].name||'').localeCompare(sups[b].name||'');});
  selectEl.innerHTML='<option value="">— None —</option>'+ids.map(function(id){
    var s=sups[id];
    return '<option value="'+esc(id)+'"'+(id===currentId?' selected':'')+'>'+esc(s.name)+(s.email?' ('+esc(s.email)+')':'')+'</option>';
  }).join('');
  // Show/hide the Edit button next to the dropdown based on selection
  var editBtn=document.getElementById(selectEl.id+'-edit-btn');
  if(editBtn)editBtn.style.display=selectEl.value?'inline-block':'none';
  selectEl.onchange=function(){
    var eb=document.getElementById(selectEl.id+'-edit-btn');
    if(eb)eb.style.display=selectEl.value?'inline-block':'none';
  };
}
function refreshSupervisorDropdowns(){
  // Re-derive the selection from the RECORD, not the select's value: the supervisor roster loads async, so
  // the select may still be empty and would drop the assignment.
  var _cwRec=null;
  try{ var _eid=(document.getElementById('cw-editing-id')||{}).value||activeCwId;
       if(_eid)_cwRec=getCaseworkers().find(function(c){return c&&c.id===_eid;})||null; }catch(e){}
  var sel1=document.getElementById('cw-supervisor');
  if(sel1)populateSupervisorDropdown(sel1,sel1.value||(_cwRec&&_cwRec.supervisor_id)||'');
  var sel2=document.getElementById('cwi-supervisor');
  if(sel2)populateSupervisorDropdown(sel2,sel2.value||(_cwRec&&_cwRec.supervisor_id)||'');
}
// ── Supervisor profile (detail page) ─────────────────────────
// Mirrors the caseworker profile: header + tabs. A supervisor's clients are their caseworkers' clients.
var activeSupId=null;
var supUnsavedChanges=false;
function _supName(s){ return (s.title?s.title+' ':'')+(s.name||''); }
function _supCaseworkers(id){
  return getCaseworkers().filter(function(c){return String(c.supervisor_id||'')===String(id);})
    .sort(function(a,b){return (a.name||'').localeCompare(b.name||'');});
}
// Same match the caseworker profile uses (caseworkerId, or the legacy `worker` name).
function _supClientNames(id){
  var cws=_supCaseworkers(id), ids={}, names={};
  cws.forEach(function(c){ ids[c.id]=c; if(c.name)names[c.name]=c; });
  var profiles=getClients();   // every client by key: a same-name pair counts as two
  return Object.keys(profiles).filter(function(k){var p=profiles[k]||{};return ids[p.caseworkerId]||names[p.worker];}).sort(_byClientName)
    .map(function(k){var p=profiles[k]||{};return {key:k,name:clientNameOf(k)||'',prof:p,cw:ids[p.caseworkerId]||names[p.worker]};});
}
function openSupDetail(id){
  var sups=getSupervisors(); var s=sups[id]; if(!s)return;
  var pg=document.getElementById('page-caseworkers');
  if(pg && !pg.classList.contains('active')) showPage('caseworkers');   // e.g. opened from global search
  activeSupId=id; activeCwId=null; supUnsavedChanges=false;
  bc([{l:'Supervisors',fn:backToSupList},{l:s.name||''}]);
  ['cwGridView','cwFormWrap','cwDetailView'].forEach(function(v){var el=document.getElementById(v);if(el)el.style.display='none';});
  var det=document.getElementById('supDetailView'); if(det)det.style.display='block';
  _fillSupHeader(s);
  _fillSupProfileForm(s);
  var form=document.getElementById('supProfileForm');
  if(form && !form._dirtyHooked){   // static form, reused for every supervisor: hook once
    var mark=function(){ supUnsavedChanges=true; };
    form.addEventListener('input',mark); form.addEventListener('change',mark); form._dirtyHooked=true;
  }
  switchSupTab('overview');
}
function _fillSupHeader(s){
  var ini=(s.name||'?').split(/\s+/).map(function(w){return w[0]||'';}).slice(0,2).join('').toUpperCase();
  var av=document.getElementById('supDetailAvatar'); if(av)av.textContent=ini||'?';
  var nm=document.getElementById('supDetailName'); if(nm)nm.textContent=_supName(s);
  var n=_supCaseworkers(s.id).length;
  var meta=document.getElementById('supDetailMeta');
  if(meta)meta.textContent=['Supervisor',s.phone||'',s.email||'',n+' caseworker'+(n===1?'':'s')].filter(Boolean).join(' · ');
}
function _fillSupProfileForm(s){
  document.getElementById('supd-id').value=s.id;
  // Static <select> in index.html holds only 7 honorifics; assigning an unlisted stored title
  // selects nothing, so .value reads '' and saving DESTROYS it. Rebuild the options to fit.
  var _supdT=document.getElementById('supd-title');
  if(_supdT)_supdT.innerHTML=_selOpts([['',''],['Mr.','Mr.'],['Mrs.','Mrs.'],['Ms.','Ms.'],['Miss','Miss'],['Dr.','Dr.'],['Mx.','Mx.']],s.title);
  if(_supdT)_supdT.value=s.title||'';
  document.getElementById('supd-name').value=s.name||'';
  document.getElementById('supd-phone').value=s.phone||'';
  document.getElementById('supd-email').value=s.email||'';
}
function switchSupTab(tab){
  if(supUnsavedChanges && tab!=='info'){
    showConfirm('You have unsaved changes on the supervisor Profile tab. Leave anyway?',function(){
      supUnsavedChanges=false;
      var s=getSupervisors()[activeSupId]; if(s)_fillSupProfileForm(s);
      _doSwitchSupTab(tab);
    },{title:'Unsaved Changes',okText:'Discard & Leave',danger:true});
    return;
  }
  _doSwitchSupTab(tab);
}
function _doSwitchSupTab(tab){
  ['overview','info','caseworkers','clients','notes','docs','audit'].forEach(function(t){
    var tb=document.getElementById('suptab-'+t), pn=document.getElementById('suppane-'+t);
    if(tb)tb.classList.toggle('active',t===tab);
    if(pn)pn.classList.toggle('active',t===tab);
  });
  if(tab==='overview')renderSupOverviewPane();
  if(tab==='caseworkers')renderSupCaseworkers(activeSupId);
  if(tab==='clients')renderSupClientsPane();
  if(tab==='notes')renderSupNotesPane();
  if(tab==='docs')renderSupDocsPane();
  if(tab==='audit')renderSupAuditPane();
}
function renderSupOverviewPane(){
  var s=getSupervisors()[activeSupId]; var pane=document.getElementById('suppane-overview');
  if(!s||!pane)return;
  var cws=_supCaseworkers(s.id), clients=_supClientNames(s.id);
  var cwHtml=cws.length?cws.map(function(c){
      return '<div onclick="openCwDetail(\''+escJsAttr(c.id)+'\')" style="display:flex;align-items:center;gap:8px;padding:6px 8px;background:#FDFDEF;border:1px solid #DDDDDD;border-radius:5px;cursor:pointer;font-size:12px;margin-top:4px;">'+
        '<span style="flex:1;color:#55232C;font-weight:500;">'+esc(c.name||'')+'</span>'+
        (c.agency?'<span style="color:#5B5B5B;">'+esc(c.agency)+'</span>':'')+'</div>';
    }).join(''):'<div style="font-size:12px;color:#5B5B5B;margin-top:6px;">No caseworkers assigned.</div>';
  pane.innerHTML='<div class="overview-grid">'+
    '<div class="ov-card"><h4>Contact Info</h4>'+
      (s.phone?'<div class="ov-row"><span class="ov-label">Phone</span><span class="ov-value">'+esc(s.phone)+'</span></div>':'')+
      (s.email?'<div class="ov-row"><span class="ov-label">Email</span><span class="ov-value">'+esc(s.email)+'</span></div>':'')+
      (!s.phone&&!s.email?'<div style="font-size:12px;color:#5B5B5B;">No contact details yet — add them on the Profile tab.</div>':'')+
      '<div class="ov-row"><span class="ov-label">Clients</span><span class="ov-value">'+clients.length+' (through their caseworkers)</span></div>'+
      '<div style="font-size:11px;color:#5B5B5B;margin-top:8px;">CC\'d on monthly invoice emails for their caseworkers\' clients.</div>'+
    '</div>'+
    '<div class="ov-card"><h4>Caseworkers ('+cws.length+')</h4>'+cwHtml+'</div>'+
  '</div>';
}
function renderSupCaseworkers(id){
  var host=document.getElementById('supd-caseworkers'); if(!host)return;
  var cws=_supCaseworkers(id);
  if(!cws.length){ host.innerHTML='<div class="empty-state"><h3>No caseworkers assigned</h3><p style="font-size:13px;">Pick this supervisor on a caseworker\'s Profile tab.</p></div>'; return; }
  host.innerHTML=cws.map(function(c){
    var nm=(c.title?c.title+' ':'')+(c.name||'');
    var sub=[c.agency||'',c.email||''].filter(Boolean).map(esc).join(' · ');
    return '<div style="display:flex;align-items:center;justify-content:space-between;gap:10px;padding:8px 10px;border:1px solid #E8E8E8;border-radius:6px;margin-bottom:6px;">'+
      '<div style="min-width:0;"><div style="font-size:13px;font-weight:600;color:#222222;">'+esc(nm)+'</div>'+
      '<div style="font-size:11px;color:#5B5B5B;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;">'+sub+'</div></div>'+
      '<button class="btn btn-secondary btn-sm" onclick="openCwDetail(\''+escJsAttr(c.id)+'\')" style="white-space:nowrap;">Open ↗</button>'+
    '</div>';
  }).join('');
}
function renderSupClientsPane(){
  var c=document.getElementById('supClientsContent'); if(!c||!activeSupId)return;
  var rows=_supClientNames(activeSupId);
  if(!rows.length){c.innerHTML='<div class="empty-state"><h3>No clients</h3><p style="font-size:13px;">Clients appear here once one of this supervisor\'s caseworkers is assigned to them.</p></div>';return;}
  c.innerHTML='';
  rows.forEach(function(r){
    var st=r.prof.clientStatus||'active';
    var ini=r.name.split(' ').map(function(w){return w[0]||'';}).slice(0,2).join('').toUpperCase();
    var row=document.createElement('div');
    row.style.cssText='display:flex;align-items:center;gap:12px;padding:11px 14px;background:#fff;border:1px solid #DDDDDD;border-radius:8px;margin-bottom:8px;cursor:pointer;max-width:560px;';
    row.innerHTML='<div class="cc-avatar" style="width:36px;height:36px;font-size:13px;">'+esc(ini)+'</div>'+
      '<div style="flex:1;min-width:0;">'+
        '<div style="font-size:13px;font-weight:600;color:#222222;">'+esc(r.name)+'</div>'+
        '<div style="font-size:11px;color:#5B5B5B;">Caseworker: '+esc((r.cw&&r.cw.name)||'')+(r.prof.medicaidId?' · '+esc(r.prof.medicaidId):'')+'</div>'+
      '</div>'+
      '<span class="cs-badge cs-'+esc(st)+'">'+esc(clientStatusLabel(st))+'</span>'+
      '<span style="font-size:11px;color:#55232C;font-weight:500;">Open →</span>';
    row.addEventListener('click',function(){openClient(r.key);});
    c.appendChild(row);
  });
}
function renderSupNotesPane(){
  var s=getSupervisors()[activeSupId]; var c=document.getElementById('supNotesContent');
  if(!c||!s)return;
  c.innerHTML='<div style="margin-bottom:6px;font-size:11px;color:#5B5B5B;">Auto-saves as you type <span id="supNotesSavedFlash" style="display:none;color:#166534;font-weight:600;">· Saved ✓</span></div>'+
    '<textarea id="supNotesArea" aria-label="Supervisor notes" style="width:100%;min-height:200px;padding:12px;border:1px solid #C8C8C8;border-radius:6px;font-size:13px;font-family:inherit;outline:none;resize:vertical;max-width:620px;">'+esc(s.notes||'')+'</textarea>';
  var ta=document.getElementById('supNotesArea');
  ta.addEventListener('input',function(){
    // Write LS now so a tab close inside the debounce can't lose the note (mirrors renderCwNotesPane).
    var supId=activeSupId, val=ta.value;
    var mapNow=getSupervisors();
    if(mapNow[supId]){ mapNow[supId].notes=val; mapNow[supId]._unsaved=true; saveSupervisorsLS(mapNow); }
    _scheduleNoteSave('supervisor:'+supId, function(){
      var findSup=function(){return getSupervisors()[supId];};
      if(!findSup())return;
      var doSave=function(){
        var rec=findSup();
        if(!rec)return Promise.resolve();
        var flash=stillOn('supervisor',supId)?'supNotesSavedFlash':null, sent=rec.notes;
        var pr=saveSupervisorAPI(rec).then(function(r){
          var now=findSup();
          if(now&&now.notes!==sent)_rosterMarkUnsaved('supervisor',supId,true);
          return r;
        });
        return flashQuietSave(pr,flash,'Supervisor note ('+(rec.name||supId)+')',doSave);
      };
      doSave();
    });
  });
}
function renderSupDocsPane(){
  if(!activeSupId)return;
  var _supDocsFor=activeSupId;   // captured now; activeSupId may have moved on by the time this resolves
  var s=getSupervisors()[activeSupId]; var c=document.getElementById('supDocsContent');
  if(!c||!s)return;
  c.innerHTML=docUploaderHtml({title:'Documents for '+(s.name||'Supervisor'),subtitle:'Letters, contact sheets, etc.',hasCategory:true,catId:'supDocCategory',fileId:'supDocFileInput',scanId:'supDocScanInput',scanFn:'handleSupDocScan(this)',uploadFn:'uploadSupDoc()',statusId:'supDocUploadStatus',listId:'supDocListAzure'});
  fetch(API_BASE+'/documents?clientType=supervisor&clientId='+encodeURIComponent(_supDocsFor),{headers:apiHeaders()})
    .then(function(r){ if(!r.ok)throw new Error('HTTP '+r.status); return r.json(); })
    .then(function(docs){ if(!_docListStillCurrent('supervisor',_supDocsFor))return;
      renderDocGrid(document.getElementById('supDocListAzure'),Array.isArray(docs)?docs:[],{clientType:'supervisor',clientId:_supDocsFor,refresh:function(){renderSupDocsPane();}}); })
    .catch(function(err){ if(!_docListStillCurrent('supervisor',_supDocsFor))return; _renderDocLoadError('supDocListAzure', 'renderSupDocsPane()', err); });
}
async function uploadSupDoc(){
  var input=document.getElementById('supDocFileInput');
  if(!input||!input.files||!input.files.length){showAlert('Please select a file first.');return;}
  var supId=activeSupId;
  var status=document.getElementById('supDocUploadStatus');status.textContent='Uploading...';
  var res=await _uploadDocsOneByOne({clientType:'supervisor',clientId:supId,category:(document.getElementById('supDocCategory')||{}).value||'Other'},
    Array.from(input.files));
  if(!stillOn('supervisor',supId))return;
  if(res.failed.length){ status.textContent=_docUploadFailText(res); if(res.ok.length)renderSupDocsPane(); return; }
  status.textContent='';input.value='';renderSupDocsPane();
}
function handleSupDocScan(input){
  if(!activeSupId){showAlert('Open a supervisor first.');return;}
  if(!input||!input.files||!input.files.length)return;
  var supId=activeSupId;
  var status=document.getElementById('supDocUploadStatus');
  if(status)status.textContent='Uploading scanned image…';
  var fd=new FormData();fd.append('clientType','supervisor');fd.append('clientId',supId);fd.append('category',(document.getElementById('supDocCategory')||{}).value||'Other');
  fd.append('file',input.files[0]);
  var _uk=_addUploadId(fd,'scan:'+fd.get('clientType')+':'+fd.get('clientId'),input.files[0]);
  fetch(API_BASE+'/documents',{method:'POST',headers:authUploadHeaders(),body:fd})
    .then(function(r){if(!r.ok)throw new Error('Upload failed ('+r.status+')');_uploadIdDone(_uk);return r;})
    .then(function(){if(!stillOn('supervisor',supId))return;if(status)status.textContent='';input.value='';renderSupDocsPane();})
    .catch(function(e){if(!stillOn('supervisor',supId))return;if(status)status.textContent='Upload failed: '+e;});
}
function renderSupAuditPane(){
  var pane=document.getElementById('suppane-audit'); var s=getSupervisors()[activeSupId];
  if(!pane||!s)return;
  if(!spToken){ pane.innerHTML='<div style="color:#5B5B5B;font-size:13px;padding:16px 0;">Sign in to view audit log.</div>'; return; }
  var supId=activeSupId;
  pane.innerHTML='<div style="color:#5B5B5B;font-size:13px;padding:8px 0;">Loading…</div>';
  fetch(API_BASE+'/audit/search',{method:'POST',headers:apiHeaders(),body:JSON.stringify({client:s.name||supId,limit:100})})
    .then(function(r){return r.ok?r.json():Promise.reject();})
    .then(function(rows){
      if(!stillOn('supervisor',supId))return;
      if(!rows.length){pane.innerHTML='<div style="color:#5B5B5B;font-size:13px;padding:16px 0;">No audit entries yet.</div>';return;}
      pane.innerHTML='';
      var wrap=document.createElement('div');wrap.style.cssText='max-width:600px;';
      rows.forEach(function(e){
        var row=document.createElement('div');row.className='audit-row';
        var ts=e.created_at?new Date(e.created_at).toLocaleString():e.ts||'';
        row.innerHTML='<span class="audit-icon">—</span><div><div class="audit-text">'+esc(e.action)+'</div><div class="audit-who">'+esc(e.who)+' · '+esc(ts)+'</div></div>';
        wrap.appendChild(row);
      });
      pane.appendChild(wrap);
    })
    .catch(function(){ if(stillOn('supervisor',supId))pane.innerHTML='<div style="color:#5B5B5B;font-size:13px;padding:16px 0;">No audit entries yet.</div>'; });
}
function saveSupDetail(){
  if(!ffCheck('supd-'))return;
  var id=document.getElementById('supd-id').value;
  var name=(document.getElementById('supd-name').value||'').trim();
  if(!name){ showAlert('Name is required.'); return; }
  var sups=getSupervisors();
  // MERGE onto the stored record: rebuilding from these five fields would drop _rowVersion and degrade the
  // 409 guard to last-write-wins.
  var sup=Object.assign({}, sups[id]||{}, { id:id, name:name,
    title:document.getElementById('supd-title').value||'',
    phone:(document.getElementById('supd-phone').value||'').trim(),
    email:(document.getElementById('supd-email').value||'').trim() });
  sups[id]=sup; saveSupervisorsLS(sups);
  saveSupervisorAPI(sup);
  supUnsavedChanges=false;
  _fillSupHeader(sup);
  bc([{l:'Supervisors',fn:backToSupList},{l:sup.name}]);
  if(typeof refreshSupervisorDropdowns==='function') refreshSupervisorDropdowns();
}
function backToSupList(){
  activeSupId=null; supUnsavedChanges=false;
  var det=document.getElementById('supDetailView'); if(det)det.style.display='none';
  var gv=document.getElementById('cwGridView'); if(gv)gv.style.display='';
  bc([{l:'Caseworkers',fn:navCaseworkers},{l:'Supervisors'}]);
  showCwView('supervisors');
}
// Clear every reference to a roster record that is being deleted. ONE function, called from all
// seven delete paths, so they cannot drift apart again — that drift is the whole bug.
function _detachDeletedRoster(kind, id, name){
  try{
    if(kind==='caregiver'||kind==='caseworker'){
      var p=getClients(), touched=[];   // by key: a hidden namesake is detached too
      Object.keys(p).forEach(function(n){
        var pr=p[n]; if(!pr)return; var hit=false;
        if(kind==='caregiver' && String(pr.caregiverId||'')===String(id)){ pr.caregiverId=''; hit=true; }
        if(kind==='caseworker'){
          if(String(pr.caseworkerId||'')===String(id)){ pr.caseworkerId=''; hit=true; }
          // The name goes with the link, or it would match a namesake. A client linked to that namesake keeps both.
          if(name && (hit||!pr.caseworkerId) && String(pr.worker||'').trim()===String(name).trim()){ pr.worker=''; hit=true; }
        }
        if(hit) touched.push(n);
      });
      if(touched.length){
        saveClients(p);
        touched.forEach(function(k){ try{ if(typeof saveProfileSP==='function')saveProfileSP(clientNameOf(k),p[k],true); }catch(e){} });
      }
    } else if(kind==='supervisor'){
      var arr=getCaseworkers(), any=false;
      arr.forEach(function(c){
        if(c && String(c.supervisor_id||'')===String(id)){
          c.supervisor_id=''; any=true;
          try{ if(typeof saveCaseworkerAPI==='function')saveCaseworkerAPI(c,true); }catch(e){}
        }
      });
      if(any) saveCaseworkersLS(arr);
    }
  }catch(e){ console.error('detach-after-delete failed for '+kind+' '+id, e); }
}
function deleteSupervisorFromDetail(){
  var id=document.getElementById('supd-id').value;
  var sups=getSupervisors(); var name=(sups[id]&&sups[id].name)||'this supervisor';
  var seen=_rosterSeen('supervisor',[id]);
  showConfirm('Delete supervisor "'+name+'"? Caseworkers assigned to them will show no supervisor.',async function(){
    var out=await _deleteRoster('supervisor',seen); if(!out.deleted.length)return;
    backToSupList();
  },{title:'Delete Supervisor',okText:'Delete'});
}
function openSupervisorModal(){_openSupervisorModal(null);}
function editSelectedSupervisor(){
  var sel=document.getElementById('cw-supervisor')||document.getElementById('cwi-supervisor');
  if(sel && sel.value)_openSupervisorModal(sel.value);
}
function _openSupervisorModal(editId){
  var sups=getSupervisors();
  var sup=editId?(sups[editId]||{}):{};
  var existing=document.getElementById('supModal');
  if(existing)existing.remove();
  var overlay=document.createElement('div');
  overlay.id='supModal';
  overlay.className='modal-overlay open';
  overlay.innerHTML=
    '<div class="modal-box" style="max-width:420px;">'+
      '<h3>'+(editId?'Edit Supervisor':'New Supervisor')+'</h3>'+
      '<div style="display:flex;gap:8px;margin-top:8px;">'+
        '<div class="ff" style="flex:0 0 110px;"><label for="sup-title">Title</label>'+
          '<select id="sup-title">'+_selOpts([['',''],['Mr.','Mr.'],['Mrs.','Mrs.'],['Ms.','Ms.'],['Miss','Miss'],['Dr.','Dr.'],['Mx.','Mx.']],sup.title)+'</select></div>'+
        '<div class="ff" style="flex:1;"><label for="sup-name">Name *</label><input id="sup-name" value="'+esc(sup.name||'')+'" placeholder="Full name" maxlength="120"></div>'+
      '</div>'+
      '<div class="ff" style="margin-top:8px;"><label for="sup-phone">Phone</label><input id="sup-phone" value="'+esc(sup.phone||'')+'" placeholder="(555) 555-5555" maxlength="30"></div>'+
      '<div class="ff" style="margin-top:8px;"><label for="sup-email">Email <span style="font-weight:400;font-size:10px;color:#5B5B5B;">(used for CC on monthly invoice emails)</span></label><input id="sup-email" type="email" value="'+esc(sup.email||'')+'" placeholder="supervisor@michigan.gov" maxlength="120"></div>'+
      '<div class="modal-row" style="justify-content:space-between;">'+
        (editId?'<button class="btn btn-danger btn-sm" onclick="_deleteSupervisorFromModal(\''+escJsAttr(editId)+'\')">Delete</button>':'<span></span>')+
        '<div style="display:flex;gap:8px;">'+
          '<button class="btn btn-secondary" onclick="document.getElementById(\'supModal\').remove()">Cancel</button>'+
          '<button class="btn btn-primary" onclick="_saveSupervisorFromModal(\''+(editId||'')+'\')">Save</button>'+
        '</div>'+
      '</div>'+
    '</div>';
  document.body.appendChild(overlay);
  setTimeout(function(){var n=document.getElementById('sup-name');if(n)n.focus();},80);
}
function _saveSupervisorFromModal(editId){
  if(!ffCheck('sup-'))return;
  var name=(document.getElementById('sup-name').value||'').trim();
  if(!name){showAlert('Supervisor name is required.');return;}
  var phone=(document.getElementById('sup-phone').value||'').trim();
  var email=(document.getElementById('sup-email').value||'').trim();
  var titleEl=document.getElementById('sup-title');
  var title=titleEl?(titleEl.value||''):'';
  var sups=getSupervisors();
  var id=editId||supId();
  // MERGE, don't replace: rebuilding from these five fields discarded _rowVersion (and anything
  // else stored), so a later save carried no expected_version and the concurrency guard was lost.
  sups[id]=Object.assign({}, sups[id]||{}, {id:id,name:name,title:title,phone:phone,email:email});
  saveSupervisorsLS(sups);
  saveSupervisorAPI(sups[id]);
  document.getElementById('supModal').remove();
  // Refresh both dropdowns + select the newly added/edited one if we were in a form context
  ['cw-supervisor','cwi-supervisor'].forEach(function(selId){
    var sel=document.getElementById(selId);
    if(sel){
      populateSupervisorDropdown(sel,id);
      sel.value=id;
      var eb=document.getElementById(selId+'-edit-btn');
      if(eb)eb.style.display='inline-block';
    }
  });
  // If on the Supervisors view, refresh that table too
  if(typeof renderSupervisorList==='function' && document.getElementById('cwViewSupervisors') && document.getElementById('cwViewSupervisors').style.display!=='none')renderSupervisorList();
  // No manual showToast here — saveSupervisorAPI (wrapped in trackSave since Phase 4) already
  // shows a "✓ Saved supervisor: …" toast on success. A second one caused the overlap.
}
function _deleteSupervisorFromModal(id){
  var sups=getSupervisors();
  var name=sups[id]?sups[id].name:'this supervisor';
  // Close the edit modal FIRST so the confirm isn't hidden behind it — both share
  // z-index:9000 so the later-appended supModal was stacking on top of showConfirm.
  var m=document.getElementById('supModal');if(m)m.remove();
  var seen=_rosterSeen('supervisor',[id]);
  // Warn about caseworker assignments that would be orphaned
  var assigned=getCaseworkers().filter(function(c){return c.supervisor_id===id;});
  var warn=assigned.length?'\n\n'+assigned.length+' caseworker'+(assigned.length>1?'s':'')+' assigned to this supervisor will be unassigned.':'';
  showConfirm(
    'Delete '+name+'?'+warn+'\n\nThis cannot be undone.',
    async function(){
      var out=await _deleteRoster('supervisor',seen); if(!out.deleted.length)return;
      refreshSupervisorDropdowns();
      if(typeof renderCaseworkerList==='function')renderCaseworkerList();
      if(typeof renderSupervisorList==='function' && document.getElementById('cwViewSupervisors') && document.getElementById('cwViewSupervisors').style.display!=='none')renderSupervisorList();
      showToast('Supervisor deleted',3000);
    },
    {title:'Delete Supervisor',okText:'Delete',danger:true}
  );
}
function navCaseworkers(){
  showPage('caseworkers');bc([{l:'Caseworkers'}]);document.getElementById('topbarActions').innerHTML='';
  showCwGrid();
  // Default back to Caseworkers view when arriving at the page
  showCwView('caseworkers');
  // Cold cache: fetch directly, bypassing the 30s revalidate throttle.
  if(typeof spToken!=='undefined'&&spToken&&getCaseworkers().length===0&&typeof loadCaseworkersAPI==='function')loadCaseworkersAPI();
  if(typeof revalidate==='function')revalidate();
}

// Pill toggle on the Caseworkers page — flips between Caseworkers list and Supervisors list
function showCwView(view){
  var isSup = view === 'supervisors';
  var cwView=document.getElementById('cwViewCaseworkers');
  var supView=document.getElementById('cwViewSupervisors');
  // Always leave the supervisor profile page when switching pills.
  var supDet=document.getElementById('supDetailView'); if(supDet)supDet.style.display='none';
  var pillCw=document.getElementById('pillCaseworkers');
  var pillSup=document.getElementById('pillSupervisors');
  var addBtn=document.getElementById('cwAddBtn');
  var title=document.getElementById('cwPageTitle');
  var sub=document.getElementById('cwPageSub');
  if(cwView)cwView.style.display=isSup?'none':'';
  if(supView)supView.style.display=isSup?'':'none';
  if(pillCw)pillCw.classList.toggle('active',!isSup);
  if(pillSup)pillSup.classList.toggle('active',isSup);
  if(addBtn){
    addBtn.textContent=isSup?'+ Add Supervisor':'+ Add Caseworker';
    addBtn.onclick=isSup?function(){openSupervisorModal();}:function(){showCaseworkerForm();};
  }
  if(title)title.textContent=isSup?'Supervisors':'Caseworkers';
  if(sub)sub.textContent=isSup?'Manage supervisors — assigned to caseworkers as the CC on monthly invoice emails.':'Manage caseworkers and their client assignments.';
  if(isSup)renderSupervisorList();
}

// ── Supervisors list (within Caseworkers page) ──────────────
var supBulkSelected={};
// Sort / pagination / column-width state for Supervisors table — mirrors Clients pattern
var _supSort={key:'name',dir:'asc'};
// Widths sum to ~90; Supervisor column trimmed from 26 → 22.
var _supColDefaults={name:22,phone:20,email:32,caseworkers:16};
var _supColumnWidths=null;
var _supPage=1;
var _supPageSize=25;
(function loadSupPrefs(){
  try{
    var w=localStorage.getItem('lhca_sup_col_widths');if(w)_supColumnWidths=JSON.parse(w);
    var ps=localStorage.getItem('lhca_sup_page_size');
    if(ps==='all')_supPageSize=Infinity;else if(ps){var n=parseInt(ps);if(n>0)_supPageSize=n;}
  }catch(e){}
})();
function sortSupBy(key){if(_supSort.key===key)_supSort.dir=_supSort.dir==='asc'?'desc':'asc';else{_supSort.key=key;_supSort.dir='asc';}renderSupervisorList();}
function _supSortCompare(a,b,sups,countBySup){
  var sa=sups[a],sb=sups[b];
  var key=_supSort.key,dir=_supSort.dir==='asc'?1:-1;
  function val(k,s,id){
    if(k==='name')return (s.name||'').toLowerCase();
    if(k==='phone')return (s.phone||'').toLowerCase();
    if(k==='email')return (s.email||'').toLowerCase();
    if(k==='caseworkers')return countBySup[id]||0;
    return 0;
  }
  var va=val(key,sa,a),vb=val(key,sb,b);
  if(typeof va==='string')return va.localeCompare(vb)*dir;
  return (va<vb?-1:va>vb?1:0)*dir;
}
function applySupColWidths(){var headers=document.querySelectorAll('#supTable thead th[data-col]');headers.forEach(function(th){var col=th.dataset.col;var w=(_supColumnWidths&&_supColumnWidths[col])||_supColDefaults[col];if(w)th.style.width=w+'%';});}
function startSupColResize(e,col){
  e.preventDefault();e.stopPropagation();
  var th=e.target.closest('th');if(!th)return;
  var startX=e.pageX,startWidth=th.offsetWidth,tableWidth=th.closest('table').offsetWidth;
  document.body.style.cursor='col-resize';document.body.style.userSelect='none';
  function onMove(ev){var d=ev.pageX-startX;var nx=Math.max(60,startWidth+d);var pct=(nx/tableWidth)*100;th.style.width=pct+'%';if(!_supColumnWidths)_supColumnWidths={};_supColumnWidths[col]=pct;}
  function onUp(){document.removeEventListener('mousemove',onMove);document.removeEventListener('mouseup',onUp);document.body.style.cursor='';document.body.style.userSelect='';try{localStorage.setItem('lhca_sup_col_widths',JSON.stringify(_supColumnWidths||{}));}catch(e){}}
  document.addEventListener('mousemove',onMove);document.addEventListener('mouseup',onUp);
}
function supPageSizeChange(){var s=document.getElementById('supPageSize');var v=s.value;if(v==='all')_supPageSize=Infinity;else _supPageSize=parseInt(v)||25;_supPage=1;try{localStorage.setItem('lhca_sup_page_size',v);}catch(e){}renderSupervisorList();}
function goToSupPage(n){_supPage=n;renderSupervisorList();}

function renderSupervisorList(){
  var sups=getSupervisors();
  var q=(document.getElementById('supSearch')?document.getElementById('supSearch').value:'').toLowerCase();
  var cws=getCaseworkers();
  var countBySup={};
  cws.forEach(function(c){if(c.supervisor_id){countBySup[c.supervisor_id]=(countBySup[c.supervisor_id]||0)+1;}});

  var allIds=Object.keys(sups);
  var ids=allIds.filter(function(id){
    if(!q)return true;
    var s=sups[id];
    return (s.name||'').toLowerCase().includes(q)||(s.email||'').toLowerCase().includes(q)||(s.phone||'').includes(q)||_phoneMatch(s.phone,q);
  });
  ids.sort(function(a,b){return _supSortCompare(a,b,sups,countBySup);});

  var headers=document.querySelectorAll('#supTable thead th.sortable');
  headers.forEach(function(h){h.classList.remove('sort-asc','sort-desc');if(h.dataset.sortkey===_supSort.key)h.classList.add(_supSort.dir==='asc'?'sort-asc':'sort-desc');});
  applySupColWidths();

  var totalMatched=ids.length;
  var totalPages=Math.max(1,Math.ceil(totalMatched/_supPageSize));
  if(_supPage>totalPages)_supPage=totalPages;
  var startIdx=(_supPage-1)*_supPageSize;
  var endIdx=Math.min(startIdx+_supPageSize,totalMatched);
  var visibleIds=ids.slice(startIdx,endIdx);
  var countEl=document.getElementById('supTableCount');
  if(countEl){
    if(!totalMatched)countEl.textContent='';
    else if(_supPageSize===Infinity||totalMatched<=_supPageSize)countEl.textContent=totalMatched+' supervisor'+(totalMatched===1?'':'s');
    else countEl.textContent='Showing '+(startIdx+1)+'–'+endIdx+' of '+totalMatched;
  }
  var pageControls=document.getElementById('supPageControls');
  if(pageControls){
    if(totalPages<=1)pageControls.innerHTML='';
    else {
      var html='<button class="pg-btn" onclick="goToSupPage('+(_supPage-1)+')"'+(_supPage===1?' disabled':'')+'>‹</button>';
      var startPg=Math.max(1,_supPage-2),endPg=Math.min(totalPages,startPg+4);
      if(endPg-startPg<4)startPg=Math.max(1,endPg-4);
      for(var p=startPg;p<=endPg;p++)html+='<button class="pg-btn'+(p===_supPage?' active':'')+'" onclick="goToSupPage('+p+')">'+p+'</button>';
      html+='<button class="pg-btn" onclick="goToSupPage('+(_supPage+1)+')"'+(_supPage===totalPages?' disabled':'')+'>›</button>';
      pageControls.innerHTML=html;
    }
  }

  var tbody=document.getElementById('supTableBody');if(!tbody)return;tbody.innerHTML='';
  var empty=document.getElementById('supTableEmpty');
  if(!ids.length){if(empty)empty.style.display='block';return;}
  if(empty)empty.style.display='none';
  visibleIds.forEach(function(id){
    var s=sups[id];
    var cwCount=countBySup[id]||0;
    var tr=document.createElement('tr');
    var checked=supBulkSelected[id]?'checked':'';
    tr.innerHTML=
      '<td style="width:26px;" onclick="event.stopPropagation()"><input type="checkbox" class="sup-select" data-id="'+esc(id)+'" '+checked+' onchange="toggleBulkSupervisor(\''+escJsAttr(id)+'\',this)" style="width:12px;height:12px;cursor:pointer;"></td>'+
      '<td><div class="ct-name">'+esc((s.title?s.title+' ':'')+(s.name||''))+'</div></td>'+
      '<td style="color:var(--text-muted);font-size:12px;">'+esc(fmtPhone(s.phone)||'—')+'</td>'+
      '<td style="color:var(--text-muted);font-size:12px;">'+esc(s.email||'—')+'</td>'+
      '<td style="color:var(--text);font-size:12px;">'+cwCount+'</td>';
    tr.addEventListener('click',function(e){
      if(e.target.closest('a')||e.target.tagName==='BUTTON'||e.target.tagName==='INPUT')return;
      openSupDetail(id);
    });
    tbody.appendChild(tr);
  });

  var sel=document.getElementById('supPageSize');
  if(sel){var savedPs=_supPageSize===Infinity?'all':String(_supPageSize);if(sel.value!==savedPs)sel.value=savedPs;}
}
function toggleBulkSupervisor(id,cb){
  if(cb.checked)supBulkSelected[id]=true;else delete supBulkSelected[id];
  var count=Object.keys(supBulkSelected).length;
  var bar=document.getElementById('supBulkBar');
  if(bar){bar.classList.toggle('visible',count>0);var lbl=document.getElementById('supBulkCount');if(lbl)lbl.textContent=count+' selected';}
}
function clearSupBulkSelect(){supBulkSelected={};var bar=document.getElementById('supBulkBar');if(bar)bar.classList.remove('visible');var sa=document.getElementById('supSelectAll');if(sa)sa.checked=false;renderSupervisorList();}
function toggleAllSupervisors(cb){
  document.querySelectorAll('.sup-select').forEach(function(c){
    c.checked=cb.checked;
    var id=c.dataset.id;
    if(cb.checked)supBulkSelected[id]=true;else delete supBulkSelected[id];
  });
  var count=Object.keys(supBulkSelected).length;
  var bar=document.getElementById('supBulkBar');
  if(bar){bar.classList.toggle('visible',count>0);var lbl=document.getElementById('supBulkCount');if(lbl)lbl.textContent=count+' selected';}
}
function bulkDeleteSupervisors(){
  var ids=Object.keys(supBulkSelected);if(!ids.length){showAlert('No supervisors selected.');return;}
  var sups=getSupervisors();
  var preview=ids.slice(0,5).map(function(id){return '• '+(sups[id]?sups[id].name||id:id);}).join('\n')+(ids.length>5?'\n• …and '+(ids.length-5)+' more':'');
  var seen=_rosterSeen('supervisor',ids);
  // Count caseworker re-assignments that would orphan
  var cws=getCaseworkers();
  var affected=cws.filter(function(c){return ids.indexOf(c.supervisor_id)>=0;}).length;
  var warn=affected?'\n\n'+affected+' caseworker'+(affected>1?'s':'')+' assigned to these supervisors will be unassigned.':'';
  showConfirm(
    'Delete '+ids.length+' supervisor'+(ids.length>1?'s':'')+'?\n\n'+preview+warn+'\n\nThis cannot be undone.',
    async function(){
      var out=await _deleteRoster('supervisor',seen), n=out.deleted.length;
      if(n)logActivity('delete','Bulk supervisor delete: '+n+' removed');
      clearSupBulkSelect();
      if(!out.failed.length)showAlert(n+' supervisor'+(n!==1?'s':'')+' deleted.');
    },
    {title:'Delete '+ids.length+' Supervisors?',okText:'Delete '+ids.length+(ids.length>1?' Supervisors':' Supervisor'),danger:true}
  );
}
// Agency is an MDHHS-only detail (which office). Show it only when Org = MDHHS; a carrier coordinator
// has no MDHHS agency. Used on the caseworker grid form (cw-*) and detail-inline pane (cwi-*).
function cwOrgToggle(){
  var org=(document.getElementById('cw-org')||{}).value||'';
  var w=document.getElementById('cw-agency-wrap'); if(w)w.style.display=(org==='MDHHS')?'':'none';
}
function cwiOrgToggle(){
  var org=(document.getElementById('cwi-org')||{}).value||'';
  var ag=document.getElementById('cwi-agency'); if(!ag)return;
  var wrap=ag.closest('.info-field'); if(wrap)wrap.style.display=(org==='MDHHS')?'':'none';
}
function showCaseworkerForm(id){
  // Hide detail view always; for new caseworker keep grid visible (scroll to form), for edit from detail hide grid
  var dv=document.getElementById('cwDetailView');if(dv)dv.style.display='none';
  if(id&&activeCwId){
    // Editing from detail view — hide grid too
    var gv=document.getElementById('cwGridView');if(gv)gv.style.display='none';
  } else if(!id){
    // New caseworker — keep grid visible so they can see the list
    var gv2=document.getElementById('cwGridView');if(gv2)gv2.style.display='';
  }
  document.getElementById('cwFormWrap').style.display='block';
  document.getElementById('cwFormTitle').textContent=id?'Edit Caseworker':'New Caseworker';
  document.getElementById('cw-editing-id').value=id||'';
  if(id){
    var cw=getCaseworkers().find(function(c){return c.id===id;});
    if(cw){
      var nameParts=(cw.name||'').trim().split(' ');
      var firstName=nameParts[0]||'';
      var lastName=nameParts.slice(1).join(' ')||'';
      // Static <select>s in index.html with fixed lists — rebuild them so an unlisted stored value
      // (a real title like 'ASW', an org from the shared backend) stays selectable and survives.
      var _cwT=document.getElementById('cw-title');
      if(_cwT)_cwT.innerHTML=_selOpts([['',''],['Mr.','Mr.'],['Mrs.','Mrs.'],['Ms.','Ms.'],['Miss','Miss'],['Dr.','Dr.'],['Mx.','Mx.']],cw.title);
      var _cwO=document.getElementById('cw-org');
      if(_cwO)_cwO.innerHTML=_selOpts(['','MDHHS','Humana','Priority Health','Aetna','UnitedHealthcare','HAP','Molina','Meridian','Other'].map(function(o){return [o,o||'— Select —'];}),cw.org);
      document.getElementById('cw-title').value=cw.title||'';
      document.getElementById('cw-first-name').value=cw.first_name||firstName;
      document.getElementById('cw-middle-name').value=cw.middle_name||'';
      document.getElementById('cw-last-name').value=cw.last_name||lastName;
      document.getElementById('cw-nickname').value=cw.nickname||'';
      document.getElementById('cw-agency').value=cw.agency||'';
      var _cwOrgEl=document.getElementById('cw-org');if(_cwOrgEl)_cwOrgEl.value=cw.org||'';
      document.getElementById('cw-phone').value=cw.phone||'';
      document.getElementById('cw-fax').value=cw.fax||'';
      document.getElementById('cw-email').value=cw.email||'';
      // Supervisor dropdown is populated separately by populateSupervisorDropdown() after the form opens
      document.getElementById('cw-street').value=cw.street||'';
      document.getElementById('cw-city').value=cw.city||'';
      document.getElementById('cw-state').value=cw.state||'';
      document.getElementById('cw-zip').value=cw.zip||'';
      document.getElementById('cw-county').value=cw.county||'';
      document.getElementById('cw-notes').value=cw.notes||'';
      // Populate supervisor dropdown with the currently assigned one selected
      populateSupervisorDropdown(document.getElementById('cw-supervisor'),cw.supervisor_id||'');
    }
    document.getElementById('cwDeleteBtn').style.display='inline-block';
  } else {
    ['cw-title','cw-first-name','cw-middle-name','cw-last-name','cw-nickname','cw-agency','cw-org','cw-phone','cw-fax','cw-email','cw-street','cw-city','cw-state','cw-zip','cw-county','cw-notes'].forEach(function(fid){var e=document.getElementById(fid);if(e)e.value='';});
    // Fresh form — populate dropdown with no selection
    populateSupervisorDropdown(document.getElementById('cw-supervisor'),'');
    document.getElementById('cwDeleteBtn').style.display='none';
  }
  cwOrgToggle();   // show the Agency field only when Org = MDHHS
  wireCopyableFields('cwFormWrap');
  document.getElementById('cwFormWrap').scrollIntoView({behavior:'smooth'});
}
function hideCaseworkerForm(){
  document.getElementById('cwFormWrap').style.display='none';
  // If no detail view active and grid is hidden, show grid
  var dv=document.getElementById('cwDetailView');
  var gv=document.getElementById('cwGridView');
  if(gv&&gv.style.display==='none'&&(!dv||dv.style.display==='none')){
    gv.style.display='';
  }
}
function saveCaseworker(){
  if(!ffCheck('cw-'))return;
  var firstName=document.getElementById('cw-first-name').value.trim();
  var middleName=document.getElementById('cw-middle-name').value.trim();
  var lastName=document.getElementById('cw-last-name').value.trim();
  var nickname=document.getElementById('cw-nickname').value.trim();
  var name=(firstName+(middleName?' '+middleName:'')+' '+lastName).trim();
  if(!name){showAlert('Name is required.');return;}
  var cws=getCaseworkers();
  var editingId=document.getElementById('cw-editing-id').value;
  var _prevCw=editingId?(cws.find(function(c){return c&&c.id===editingId;})||{}):{};
  var _newOrg=(document.getElementById('cw-org')||{}).value||'';
  var rec={
    id:editingId||cwId(),name:name,title:document.getElementById('cw-title').value,first_name:firstName,middle_name:middleName,last_name:lastName,nickname:nickname,
    // Agency shows only when Org = MDHHS. Take it from the form only when visible, otherwise keep the stored
    // value, or the invoice Bill To is destroyed.
    agency:(_newOrg==='MDHHS')?document.getElementById('cw-agency').value:(_prevCw.agency||''),
    org:_newOrg,
    phone:document.getElementById('cw-phone').value,
    fax:document.getElementById('cw-fax').value,
    email:document.getElementById('cw-email').value,
    street:document.getElementById('cw-street').value,
    city:document.getElementById('cw-city').value,
    state:document.getElementById('cw-state').value,
    zip:document.getElementById('cw-zip').value,
    county:document.getElementById('cw-county').value,
    notes:document.getElementById('cw-notes').value,
    supervisor_id:(function(){
      // The dropdown fills from a roster that loads asynchronously; an unpopulated select reports ''
      // and would silently unassign the supervisor (who is CC'd on the monthly invoice emails).
      var _s=document.getElementById('cw-supervisor');
      if(_s&&_s.options&&_s.options.length>1)return _s.value||'';
      return _prevCw.supervisor_id||'';
    })()
  };
  if(editingId){
    var idx=cws.findIndex(function(c){return c.id===editingId;});
    // MERGE onto the stored record: a straight replace discarded _rowVersion (losing the 409
    // concurrency guard) and every field this form does not carry.
    if(idx>=0){cws[idx]=Object.assign({},cws[idx],rec);}
  } else {
    cws.push(rec);
  }
  saveCaseworkersLS(cws);
  // Save the stored record, which carries the version and base; rec alone has neither.
  saveCaseworkerAPI(cws.find(function(c){return c.id===rec.id;})||rec);
  hideCaseworkerForm();
  if(editingId&&activeCwId===editingId){
    // Return to detail view if we were editing from the detail view
    document.getElementById('cwGridView').style.display='none';
    openCwDetail(editingId);
  } else {
    showCwGrid();
  }
}
function deleteCaseworker(){
  var id=document.getElementById('cw-editing-id').value;if(!id)return;
  var cws=getCaseworkers().find(function(c){return c.id===id;});if(!cws)return;
  var seen=_rosterSeen('caseworker',[id]);
  showConfirm('Delete caseworker "'+cws.name+'"? This cannot be undone.',async function(){
    var out=await _deleteRoster('caseworker',seen); if(!out.deleted.length)return;
    addAuditEntry('','Caseworker DELETED: '+out.deleted[0]+' by '+currentUserEmail());
    activeCwId=null;
    hideCaseworkerForm();
    showCwGrid();
  },{title:'Delete Caseworker',okText:'Delete'});
}
function deleteCaseworkerFromDetail(){
  if(!activeCwId)return;
  var cw=getCaseworkers().find(function(c){return c.id===activeCwId;});if(!cw)return;
  var idToDelete=activeCwId;
  var seen=_rosterSeen('caseworker',[idToDelete]);
  showConfirm('Delete caseworker "'+cw.name+'"? This cannot be undone.',async function(){
    var out=await _deleteRoster('caseworker',seen); if(!out.deleted.length)return;
    addAuditEntry('','Caseworker DELETED: '+out.deleted[0]+' by '+currentUserEmail());
    aiTrack('CaseworkerDeleted',{caseworkerId:idToDelete,caseworkerName:cw.name||idToDelete});
    showCwGrid();
  },{title:'Delete Caseworker',okText:'Delete'});
}
var cwBulkSelected={};
// Sort / pagination / column-width state for Caseworkers table — mirrors Clients pattern
var _cwSort={key:'name',dir:'asc'};
// Widths sum to ~92; Caseworker column trimmed from 20 → 17.
var _cwColDefaults={name:17,phone:14,email:22,county:12,supervisor:16,clients:12};
var _cwColumnWidths=null;
var _cwPage=1;
var _cwPageSize=25;
(function loadCwPrefs(){
  try{
    var w=localStorage.getItem('lhca_cw_col_widths');if(w)_cwColumnWidths=JSON.parse(w);
    var ps=localStorage.getItem('lhca_cw_page_size');
    if(ps==='all')_cwPageSize=Infinity;else if(ps){var n=parseInt(ps);if(n>0)_cwPageSize=n;}
  }catch(e){}
})();
function sortCwBy(key){if(_cwSort.key===key)_cwSort.dir=_cwSort.dir==='asc'?'desc':'asc';else{_cwSort.key=key;_cwSort.dir='asc';}renderCaseworkerList();}
function _cwSortCompare(a,b,profiles,sups){
  var key=_cwSort.key,dir=_cwSort.dir==='asc'?1:-1;
  function clientCount(cw){return Object.keys(profiles).filter(function(k){return _isClientsCaseworker(profiles[k],cw) && (profiles[k].clientStatus||'active')==='active';}).length;}
  function val(k,c){
    if(k==='name')return (c.name||'').toLowerCase();
    if(k==='phone')return (c.phone||'').toLowerCase();
    if(k==='email')return (c.email||'').toLowerCase();
    if(k==='county')return (c.county||'').toLowerCase();
    if(k==='supervisor'){var s=c.supervisor_id&&sups[c.supervisor_id]?sups[c.supervisor_id].name:'';return s.toLowerCase();}
    if(k==='clients')return clientCount(c);
    return 0;
  }
  var va=val(key,a),vb=val(key,b);
  if(typeof va==='string')return va.localeCompare(vb)*dir;
  return (va<vb?-1:va>vb?1:0)*dir;
}
function applyCwColWidths(){var headers=document.querySelectorAll('#cwTable thead th[data-col]');headers.forEach(function(th){var col=th.dataset.col;var w=(_cwColumnWidths&&_cwColumnWidths[col])||_cwColDefaults[col];if(w)th.style.width=w+'%';});}
function startCwColResize(e,col){
  e.preventDefault();e.stopPropagation();
  var th=e.target.closest('th');if(!th)return;
  var startX=e.pageX,startWidth=th.offsetWidth,tableWidth=th.closest('table').offsetWidth;
  document.body.style.cursor='col-resize';document.body.style.userSelect='none';
  function onMove(ev){var d=ev.pageX-startX;var nx=Math.max(60,startWidth+d);var pct=(nx/tableWidth)*100;th.style.width=pct+'%';if(!_cwColumnWidths)_cwColumnWidths={};_cwColumnWidths[col]=pct;}
  function onUp(){document.removeEventListener('mousemove',onMove);document.removeEventListener('mouseup',onUp);document.body.style.cursor='';document.body.style.userSelect='';try{localStorage.setItem('lhca_cw_col_widths',JSON.stringify(_cwColumnWidths||{}));}catch(e){}}
  document.addEventListener('mousemove',onMove);document.addEventListener('mouseup',onUp);
}
function cwPageSizeChange(){var s=document.getElementById('cwPageSize');var v=s.value;if(v==='all')_cwPageSize=Infinity;else _cwPageSize=parseInt(v)||25;_cwPage=1;try{localStorage.setItem('lhca_cw_page_size',v);}catch(e){}renderCaseworkerList();}
function goToCwPage(n){_cwPage=n;renderCaseworkerList();}

function renderCaseworkerList(){
  var cws=getCaseworkers();
  var q=(document.getElementById('cwSearch')?document.getElementById('cwSearch').value:'').toLowerCase();
  var profiles=getClients();   // every client by key: a same-name pair counts as two
  var sups=getSupervisors();

  var filtered=cws.filter(function(cw){return !q||(cw.name||'').toLowerCase().includes(q)||(cw.agency||'').toLowerCase().includes(q)||(cw.email||'').toLowerCase().includes(q)||_phoneMatch(cw.phone,q);});
  filtered.sort(function(a,b){return _cwSortCompare(a,b,profiles,sups);});

  var headers=document.querySelectorAll('#cwTable thead th.sortable');
  headers.forEach(function(h){h.classList.remove('sort-asc','sort-desc');if(h.dataset.sortkey===_cwSort.key)h.classList.add(_cwSort.dir==='asc'?'sort-asc':'sort-desc');});
  applyCwColWidths();

  var totalMatched=filtered.length;
  var totalPages=Math.max(1,Math.ceil(totalMatched/_cwPageSize));
  if(_cwPage>totalPages)_cwPage=totalPages;
  var startIdx=(_cwPage-1)*_cwPageSize;
  var endIdx=Math.min(startIdx+_cwPageSize,totalMatched);
  var visible=filtered.slice(startIdx,endIdx);
  var countEl=document.getElementById('cwTableCount');
  if(countEl){
    if(!totalMatched)countEl.textContent='';
    else if(_cwPageSize===Infinity||totalMatched<=_cwPageSize)countEl.textContent=totalMatched+' caseworker'+(totalMatched===1?'':'s');
    else countEl.textContent='Showing '+(startIdx+1)+'–'+endIdx+' of '+totalMatched;
  }
  var pageControls=document.getElementById('cwPageControls');
  if(pageControls){
    if(totalPages<=1)pageControls.innerHTML='';
    else {
      var html='<button class="pg-btn" onclick="goToCwPage('+(_cwPage-1)+')"'+(_cwPage===1?' disabled':'')+'>‹</button>';
      var startPg=Math.max(1,_cwPage-2),endPg=Math.min(totalPages,startPg+4);
      if(endPg-startPg<4)startPg=Math.max(1,endPg-4);
      for(var p=startPg;p<=endPg;p++)html+='<button class="pg-btn'+(p===_cwPage?' active':'')+'" onclick="goToCwPage('+p+')">'+p+'</button>';
      html+='<button class="pg-btn" onclick="goToCwPage('+(_cwPage+1)+')"'+(_cwPage===totalPages?' disabled':'')+'>›</button>';
      pageControls.innerHTML=html;
    }
  }

  var tbody=document.getElementById('cwTableBody');if(!tbody)return;tbody.innerHTML='';
  var empty=document.getElementById('cwTableEmpty');
  if(!filtered.length){if(empty)empty.style.display='block';return;}
  if(empty)empty.style.display='none';
  visible.forEach(function(cw){
    var clientCount=Object.keys(profiles).filter(function(k){return _isClientsCaseworker(profiles[k],cw) && (profiles[k].clientStatus||'active')==='active';}).length;
    var hrefCw=buildCaseworkerUrl(cw.id);
    var supName=cw.supervisor_id && sups[cw.supervisor_id] ? sups[cw.supervisor_id].name : '';
    var tr=document.createElement('tr');
    var checked=cwBulkSelected[cw.id]?'checked':'';
    tr.innerHTML=
      '<td style="width:26px;" onclick="event.stopPropagation()"><input type="checkbox" class="cw-select" data-id="'+esc(cw.id)+'" '+checked+' onchange="toggleBulkCaseworker(\''+escJsAttr(cw.id)+'\',this)" style="width:12px;height:12px;cursor:pointer;"></td>'+
      '<td><a href="'+hrefCw+'" class="link-plain" style="display:block;" onclick="return navClick(event,this.getAttribute(\'href\'))"><div class="ct-name">'+esc(cw.name||'')+'</div><div class="ct-id">'+esc(cw.agency||'No agency')+' '+_cwOrgBadge(cw)+'</div></a></td>'+
      '<td style="color:var(--text-muted);font-size:12px;">'+esc(fmtPhone(cw.phone)||'—')+'</td>'+
      '<td style="color:var(--text-muted);font-size:12px;">'+esc(cw.email||'—')+'</td>'+
      '<td style="color:var(--text-muted);font-size:12px;">'+esc(cw.county||'—')+'</td>'+
      '<td style="color:var(--text-muted);font-size:12px;">'+esc(supName||'—')+'</td>'+
      '<td style="color:var(--text);font-size:12px;">'+clientCount+'</td>';
    tr.addEventListener('click',function(e){
      if(e.target.closest('a')||e.target.closest('button')||e.target.closest('input'))return;
      openCwDetail(cw.id);
    });
    tbody.appendChild(tr);
  });

  var sel=document.getElementById('cwPageSize');
  if(sel){var savedPs=_cwPageSize===Infinity?'all':String(_cwPageSize);if(sel.value!==savedPs)sel.value=savedPs;}
}
function toggleBulkCaseworker(id,cb){
  if(cb.checked)cwBulkSelected[id]=true;else delete cwBulkSelected[id];
  var count=Object.keys(cwBulkSelected).length;
  var bar=document.getElementById('cwBulkBar');
  if(bar){bar.classList.toggle('visible',count>0);var lbl=document.getElementById('cwBulkCount');if(lbl)lbl.textContent=count+' selected';}
}
function clearCwBulkSelect(){cwBulkSelected={};var bar=document.getElementById('cwBulkBar');if(bar)bar.classList.remove('visible');var sa=document.getElementById('cwSelectAll');if(sa)sa.checked=false;renderCaseworkerList();}
function toggleAllCaseworkers(cb){
  document.querySelectorAll('.cw-select').forEach(function(c){
    c.checked=cb.checked;
    var id=c.dataset.id;
    if(cb.checked)cwBulkSelected[id]=true;else delete cwBulkSelected[id];
  });
  var count=Object.keys(cwBulkSelected).length;
  var bar=document.getElementById('cwBulkBar');
  if(bar){bar.classList.toggle('visible',count>0);var lbl=document.getElementById('cwBulkCount');if(lbl)lbl.textContent=count+' selected';}
}
function bulkDeleteCaseworkers(){
  var ids=Object.keys(cwBulkSelected);if(!ids.length){showAlert('No caseworkers selected.');return;}
  var cws=getCaseworkers();
  var byId={};cws.forEach(function(c){byId[c.id]=c;});
  var seen=_rosterSeen('caseworker',ids);
  var preview=ids.slice(0,5).map(function(id){return '• '+(byId[id]?byId[id].name||id:id);}).join('\n')+(ids.length>5?'\n• …and '+(ids.length-5)+' more':'');
  showConfirm(
    'Delete '+ids.length+' caseworker'+(ids.length>1?'s':'')+'?\n\n'+preview+'\n\nClients assigned to these caseworkers will be left without a caseworker. This cannot be undone.',
    async function(){
      var out=await _deleteRoster('caseworker',seen), n=out.deleted.length;
      if(n)logActivity('delete','Bulk caseworker delete: '+n+' removed');
      clearCwBulkSelect();
      if(!out.failed.length)showAlert(n+' caseworker'+(n!==1?'s':'')+' deleted.');
    },
    {title:'Delete '+ids.length+' Caseworkers?',okText:'Delete '+ids.length+(ids.length>1?' Caseworkers':' Caseworker'),danger:true}
  );
}

//  CASEWORKER DETAIL VIEW
var activeCwId=null;
function openCwDetail(id){
  var cw=getCaseworkers().find(function(c){return c.id===id;});
  if(!cw)return;
  activeCwId=id; activeSupId=null;
  var _sv=document.getElementById('supDetailView');if(_sv)_sv.style.display='none';
  _dashRemember('caseworker',id);
  // Same topbar breadcrumb pattern as Client + Caregiver detail: "Caseworkers > [name]".
  bc([{l:'Caseworkers',fn:navCaseworkers},{l:cw.name||''}]);
  document.getElementById('cwGridView').style.display='none';
  document.getElementById('cwFormWrap').style.display='none';
  document.getElementById('cwDetailView').style.display='block';
  var ini=(cw.name||'?').split(' ').map(function(w){return w[0]||'';}).slice(0,2).join('').toUpperCase();
  document.getElementById('cwDetailAvatar').textContent=ini;
  document.getElementById('cwDetailName').textContent=(cw.title?cw.title+' ':'')+(cw.name||'');
  document.getElementById('cwDetailMeta').innerHTML=esc(cw.agency||'')+(cw.phone?' · '+esc(cw.phone):'')+(cw.org?' &nbsp;'+_cwOrgBadge(cw):'');
  switchCwTab('overview');
}
function showCwGrid(){
  activeCwId=null; activeSupId=null;
  var sv=document.getElementById('supDetailView');if(sv)sv.style.display='none';
  var dv=document.getElementById('cwDetailView');if(dv)dv.style.display='none';
  var gv=document.getElementById('cwGridView');if(gv)gv.style.display='';
  hideCaseworkerForm();
  renderCaseworkerList();
}
var cwUnsavedChanges=false;
function switchCwTab(tab){
  if(cwUnsavedChanges && tab!=='info'){
    showConfirm('You have unsaved changes on the caseworker Info tab. Leave anyway?',function(){
      cwUnsavedChanges=false;
      _doSwitchCwTab(tab);
    },{title:'Unsaved Changes',okText:'Discard & Leave',danger:true});
    return;
  }
  _doSwitchCwTab(tab);
}
function _doSwitchCwTab(tab){
  ['overview','info','clients','notes','docs','audit'].forEach(function(t){
    var tb=document.getElementById('cwtab-'+t);
    var pn=document.getElementById('cwpane-'+t);
    if(tb)tb.classList.toggle('active',t===tab);
    if(pn)pn.classList.toggle('active',t===tab);
  });
  if(tab==='overview')renderCwOverviewPane();
  if(tab==='info')renderCwInfoPane();
  if(tab==='clients')renderCwClientsPane();
  if(tab==='notes')renderCwNotesPane();
  if(tab==='docs')renderCwDocsPane();
  if(tab==='audit')renderCwAuditPane();
}
function renderCwOverviewPane(){
  if(!activeCwId)return;
  var cw=getCaseworkers().find(function(c){return c.id===activeCwId;});
  var pane=document.getElementById('cwpane-overview');
  if(!cw||!pane)return;
  var profiles=getClients();   // every client by key: a same-name pair counts as two
  var assignedNames=Object.keys(profiles).filter(function(k){return _isClientsCaseworker(profiles[k],cw);}).sort(_byClientName);
  var addrParts=[cw.street,cw.city?(cw.city+(cw.state?' '+cw.state:'')+(cw.zip?' '+cw.zip:'')):''].filter(Boolean);
  var addrStr=addrParts.join(', ');
  var clientListHtml='';
  if(assignedNames.length){
    clientListHtml='<div style="display:flex;flex-direction:column;gap:4px;margin-top:6px;">'+
      assignedNames.map(function(key){
        var p=profiles[key]||{}, name=clientNameOf(key)||'';
        var st=p.clientStatus||'active';
        var stColor=st==='active'?'#166534':st==='inactive'?'#888':'#a83232';
        return '<div onclick="openClient(\''+escJsAttr(key)+'\')" style="display:flex;align-items:center;gap:8px;padding:6px 8px;background:#FDFDEF;border:1px solid #DDDDDD;border-radius:5px;cursor:pointer;font-size:12px;" onmouseover="this.style.borderColor=\'#DDDDDD\'" onmouseout="this.style.borderColor=\'#DDDDDD\'">'+
          '<span style="flex:1;color:#55232C;font-weight:500;">'+esc(name)+'</span>'+
          (p.medicaidId?'<span style="color:#5B5B5B;">'+esc(p.medicaidId)+'</span>':'')+
          '<span style="color:'+stColor+';font-size:10px;font-weight:600;text-transform:uppercase;">'+(st==='inactive'?'In Progress':st)+'</span>'+
        '</div>';
      }).join('')+
    '</div>';
  } else {
    clientListHtml='<div style="font-size:12px;color:#5B5B5B;margin-top:6px;">No clients assigned.</div>';
  }
  pane.innerHTML='<div class="overview-grid">'+
    '<div class="ov-card"><h4>Contact Info</h4>'+
      (cw.phone?'<div class="ov-row"><span class="ov-label">Phone</span><span class="ov-value">'+esc(cw.phone)+'</span></div>':'')+
      (cw.fax?'<div class="ov-row"><span class="ov-label">Fax</span><span class="ov-value">'+esc(cw.fax)+'</span></div>':'')+
      (cw.email?'<div class="ov-row"><span class="ov-label">Email</span><span class="ov-value">'+esc(cw.email)+'</span></div>':'')+
      (cw.agency?'<div class="ov-row"><span class="ov-label">Agency</span><span class="ov-value">'+esc(cw.agency)+'</span></div>':'')+
      (addrStr?'<div class="ov-row"><span class="ov-label">Address</span><span class="ov-value">'+esc(addrStr)+'</span></div>':'')+
    '</div>'+
    '<div class="ov-card"><h4>Assigned Clients ('+assignedNames.length+')</h4>'+
      clientListHtml+
    '</div>'+
  '</div>';
}
function renderCwInfoPane(){
  if(!activeCwId)return;
  var cw=getCaseworkers().find(function(c){return c.id===activeCwId;});
  var c=document.getElementById('cwInfoContent');c.innerHTML='';
  if(!cw)return;
  cwUnsavedChanges=false;
  c.oninput=function(){cwUnsavedChanges=true;};
  c.onchange=function(){cwUnsavedChanges=true;};

  var g=document.createElement('div');g.className='info-grid';c.appendChild(g);

  function mkF(id,label,val,full,attrs){
    var d=document.createElement('div');d.className='info-field'+(full?' full':'');
    d.innerHTML='<label for="'+id+'">'+label+'</label><input id="'+id+'" value="'+esc(val||'')+'"'+(attrs||'')+'>';g.appendChild(d);
  }
  function mkDiv(label){var d=document.createElement('div');d.className='form-section-divider full';d.innerHTML='<span>'+label+'</span>';g.appendChild(d);}
  function mkRow(html){var d=document.createElement('div');d.className='info-field-row full';d.innerHTML=html;g.appendChild(d);}

  var firstName=cw.first_name||(cw.name||'').split(' ')[0]||'';
  var lastName=cw.last_name||(cw.name||'').split(' ').slice(1).join(' ')||'';
  var dName=document.createElement('div');dName.className='info-field-row full';dName.style.gridTemplateColumns='84px 1fr 1fr 1fr';
  // Carry a stored title that isn't a fixed option (e.g. 'ASW') into the list, or the select reports '' and
  // saving destroys it.
  var _cwTitles=['','Mr.','Mrs.','Ms.','Miss','Dr.','Mx.'];
  if(cw.title&&_cwTitles.indexOf(String(cw.title))<0)_cwTitles.push(String(cw.title));
  dName.innerHTML='<div class="info-field"><label for="cwi-title">Title</label><select id="cwi-title">'+_cwTitles.map(function(t){return '<option'+(String(cw.title||'')===t?' selected':'')+'>'+esc(t)+'</option>';}).join('')+'</select></div>'+
    '<div class="info-field"><label for="cwi-first">First Name *</label><input id="cwi-first" value="'+esc(firstName)+'"></div>'+
    '<div class="info-field"><label for="cwi-middle">Middle Name</label><input id="cwi-middle" value="'+esc(cw.middle_name||'')+'"></div>'+
    '<div class="info-field"><label for="cwi-last">Last Name *</label><input id="cwi-last" value="'+esc(lastName)+'"></div>';
  g.appendChild(dName);

  mkF('cwi-agency','Agency',cw.agency,true);
  var _cwOrgOpts=['','MDHHS','Humana','Priority Health','Aetna','UnitedHealthcare','HAP','Molina','Meridian','Other'];
  var dCwOrg=document.createElement('div');dCwOrg.className='info-field full';
  dCwOrg.innerHTML='<label for="cwi-org">Organization <span style="font-weight:400;font-size:10px;color:#5B5B5B;">(MDHHS, or the carrier for a managed-care coordinator)</span></label>'+
    '<select id="cwi-org" onchange="cwiOrgToggle()">'+_selOpts(_cwOrgOpts.map(function(o){return [o,o||'— Select —'];}),cw.org)+'</select>';
  g.appendChild(dCwOrg);
  cwiOrgToggle();   // Agency (MDHHS office) shows only when Org = MDHHS
  mkRow('<div class="info-field"><label for="cwi-phone">Phone</label><input id="cwi-phone" value="'+esc(cw.phone||'')+'"></div>'+
    '<div class="info-field"><label for="cwi-fax">Fax</label><input id="cwi-fax" value="'+esc(cw.fax||'')+'"></div>');
  mkF('cwi-email','Email',cw.email,true,'');
  // Supervisor dropdown + Add/Edit buttons (CC'd on monthly invoice emails when set)
  var supDiv=document.createElement('div');supDiv.className='info-field full';
  supDiv.innerHTML='<label for="cwi-supervisor">Supervisor <span style="font-weight:400;font-size:10px;color:#5B5B5B;">(CC\'d on monthly invoice emails when set)</span></label>'+
    '<div style="display:flex;gap:6px;align-items:center;">'+
      '<select id="cwi-supervisor" style="flex:1;"></select>'+
      '<button type="button" class="btn btn-secondary btn-sm" onclick="openSupervisorModal()" style="white-space:nowrap;">+ Add</button>'+
      '<button type="button" id="cwi-supervisor-edit-btn" class="btn btn-secondary btn-sm" onclick="editSelectedSupervisor()" style="white-space:nowrap;display:none;">Edit</button>'+
    '</div>';
  g.appendChild(supDiv);
  // Populate after element is attached so the populate fn can find #cwi-supervisor
  setTimeout(function(){populateSupervisorDropdown(document.getElementById('cwi-supervisor'),cw.supervisor_id||'');},0);

  mkDiv('Address');
  mkF('cwi-street','Street',cw.street,true);
  mkRow('<div class="info-field"><label for="cwi-zip">ZIP</label><input id="cwi-zip" value="'+esc(cw.zip||'')+'" oninput="lookupZip(\'cwi-zip\',\'cwi-city\',\'cwi-state\',\'cwi-county\')"></div>'+
    '<div class="info-field"><label for="cwi-city">City</label><input id="cwi-city" value="'+esc(cw.city||'')+'"></div>');
  mkRow('<div class="info-field"><label for="cwi-state">State</label><input id="cwi-state" value="'+esc(cw.state||'')+'"></div>'+
    '<div class="info-field"><label for="cwi-county">County</label><input id="cwi-county" value="'+esc(cw.county||'')+'"></div>');

  var actions=document.createElement('div');actions.style.cssText='margin-top:16px;display:flex;gap:8px;';
  actions.innerHTML='<button class="btn btn-primary" id="cwSaveInfoBtn" onclick="saveCwInfoPane()">Save Changes</button>'+
    '<button class="btn btn-danger btn-sm" onclick="deleteCaseworkerFromDetail()" style="padding:6px 14px;">Delete Caseworker</button>';
  c.appendChild(actions);
  _formOpened('caseworker',activeCwId,cw);
}
function saveCwInfoPane(mine){
  if(!activeCwId)return;
  if(!ffCheck('cwi-'))return;
  var arr=getCaseworkers();var cw=arr.find(function(c){return c.id===activeCwId;});if(!cw)return;
  var first=(document.getElementById('cwi-first').value||'').trim();
  var last=(document.getElementById('cwi-last').value||'').trim();
  if(!first||!last){showAlert('First and last name are required.');return;}
  var _snap=Object.assign({},cw), _id=activeCwId;
  var titleEl=document.getElementById('cwi-title');cw.title=titleEl?(titleEl.value||''):(cw.title||'');
  cw.first_name=first;cw.middle_name=document.getElementById('cwi-middle').value;cw.last_name=last;
  var _cwiOrg=document.getElementById('cwi-org');if(_cwiOrg)cw.org=_cwiOrg.value;
  // Take the agency from the form ONLY when that input is really on screen — otherwise a hidden or
  // absent field reads as blank and wipes the stored value.
  if((cw.org||'')==='MDHHS'){
    var _ag=document.getElementById('cwi-agency'); if(_ag)cw.agency=_ag.value;
  }
  cw.phone=document.getElementById('cwi-phone').value;cw.fax=document.getElementById('cwi-fax').value;
  cw.email=document.getElementById('cwi-email').value;
  cw.street=document.getElementById('cwi-street').value;cw.city=document.getElementById('cwi-city').value;
  cw.state=document.getElementById('cwi-state').value;cw.zip=document.getElementById('cwi-zip').value;cw.county=document.getElementById('cwi-county').value;
  // The supervisor dropdown fills on a later tick from a roster that may still be loading. Trust its '' only
  // once it has options, or the supervisor (CC'd on invoices) is silently unassigned.
  var cwiSup=document.getElementById('cwi-supervisor');
  if(cwiSup&&cwiSup.options&&cwiSup.options.length>1)cw.supervisor_id=cwiSup.value||'';
  var _clash=_formClash('caseworker',_id,_snap,cw,['name']);
  if(_clash.length&&mine!==true){
    var _mine=Object.assign({},cw); _putBack(cw,_snap);
    _askFormClash(_clash,_snap,_mine,function(){ if(activeCwId===_id)saveCwInfoPane(true); });
    return;
  }
  cw.name=(cw.first_name+(cw.middle_name?' '+cw.middle_name:'')+' '+cw.last_name).trim();
  saveCaseworkersLS(arr);var _cwSave=saveCaseworkerAPI(cw);
  var _asSaved=Object.assign({},cw);
  Promise.resolve(_cwSave).then(function(){ if((_formOpen.caseworker||{}).key===_id)_formOpened('caseworker',_id,_asSaved); },function(){ if(activeCwId===_id)cwUnsavedChanges=true; });
  document.getElementById('cwDetailName').textContent=(cw.title?cw.title+' ':'')+cw.name;
  document.getElementById('cwDetailMeta').innerHTML=esc(cw.agency||'')+(cw.phone?' · '+esc(cw.phone):'')+(cw.org?' &nbsp;'+_cwOrgBadge(cw):'');
  _savedWhenDone(document.getElementById('cwSaveInfoBtn'),_cwSave,'Save Changes');
  addAuditEntry(cw.name,'Caseworker profile updated','staff');
  cwUnsavedChanges=false;
  renderCaseworkerList();
}
function renderCwClientsPane(){
  if(!activeCwId)return;
  var cw=getCaseworkers().find(function(c){return c.id===activeCwId;});
  var c=document.getElementById('cwClientsContent');
  if(!c||!cw)return;
  var profiles=getClients();   // every client by key: a same-name pair counts as two
  var assigned=Object.keys(profiles).filter(function(k){return _isClientsCaseworker(profiles[k],cw);});
  if(!assigned.length){c.innerHTML='<div class="empty-state"><h3>No clients assigned</h3><p style="font-size:13px;">Assign this caseworker from a client\'s Profile tab.</p></div>';return;}
  c.innerHTML='';
  assigned.forEach(function(key){
    var prof=profiles[key], name=clientNameOf(key)||'';
    var st=prof.clientStatus||'active';
    var ini=name.split(' ').map(function(w){return w[0]||'';}).slice(0,2).join('').toUpperCase();
    var row=document.createElement('div');
    row.style.cssText='display:flex;align-items:center;gap:12px;padding:11px 14px;background:#fff;border:1px solid #DDDDDD;border-radius:8px;margin-bottom:8px;cursor:pointer;transition:border-color 0.15s;max-width:500px;';
    row.innerHTML='<div class="cc-avatar" style="width:36px;height:36px;font-size:13px;">'+ini+'</div>'+
      '<div style="flex:1;min-width:0;">'+
        '<div style="font-size:13px;font-weight:600;color:#222222;">'+esc(name)+'</div>'+
        '<div style="font-size:11px;color:#5B5B5B;">'+esc(prof.medicaidId||'No Medicaid ID')+(prof.phone?' · '+esc(prof.phone):'')+'</div>'+
      '</div>'+
      '<span class="cs-badge cs-'+cssToken(st)+'">'+esc(clientStatusLabel(st))+'</span>'+
      '<span style="font-size:11px;color:#55232C;font-weight:500;">Open →</span>';
    row.addEventListener('mouseenter',function(){this.style.borderColor='#DDDDDD';});
    row.addEventListener('mouseleave',function(){this.style.borderColor='#DDDDDD';});
    row.addEventListener('click',function(){openClient(key);});
    c.appendChild(row);
  });
}
function renderCwNotesPane(){
  if(!activeCwId)return;
  var cw=getCaseworkers().find(function(c){return c.id===activeCwId;});
  var c=document.getElementById('cwNotesContent');
  if(!c||!cw)return;
  c.innerHTML='<div style="margin-bottom:6px;font-size:11px;color:#5B5B5B;">Auto-saves as you type <span id="cwNotesSavedFlash" style="display:none;color:#166534;font-weight:600;">· Saved ✓</span></div>'+
    '<textarea id="cwNotesArea" style="width:100%;min-height:200px;padding:12px;border:1px solid #C8C8C8;border-radius:6px;font-size:13px;font-family:inherit;outline:none;resize:vertical;max-width:620px;">'+esc(cw.notes||'')+'</textarea>';
  var ta=document.getElementById('cwNotesArea');
  ta.addEventListener('input',function(){
    // Capture the caseworker and text now, and write LS synchronously so a tab close or switch inside the
    // 600ms debounce can't lose the note. Mirrors renderNotesPane.
    var cwId=activeCwId, val=ta.value;
    var arrNow=getCaseworkers();
    var recNow=arrNow.find(function(x){return x.id===cwId;});
    if(recNow){ recNow.notes=val; recNow._unsaved=true; saveCaseworkersLS(arrNow); }   // see renderCgNotesPane
    // Debounce the backend save, but register it so a tab-close can flush it (F4).
    _scheduleNoteSave('caseworker:'+cwId, function(){
      var findCw=function(){return getCaseworkers().find(function(x){return x.id===cwId;});};
      if(!findCw())return;
      var doSave=function(){
        var rec=findCw();
        if(!rec)return Promise.resolve();
        var flash=stillOn('caseworker',cwId)?'cwNotesSavedFlash':null, sent=rec.notes;
        var pr=saveCaseworkerAPI(rec,true).then(function(r){
          var now=findCw();
          if(now&&now.notes!==sent)_rosterMarkUnsaved('caseworker',cwId,true);
          return r;
        });
        return flashQuietSave(pr,flash,'Caseworker note ('+(rec.name||cwId)+')',doSave);
      };
      doSave();
    });
  });
}
function renderCwDocsPane(){
  if(!activeCwId)return;
  var _cwDocsFor=activeCwId;   // captured now; activeCwId may have moved on by the time this resolves
  var cw=getCaseworkers().find(function(c){return c.id===activeCwId;});
  var c=document.getElementById('cwDocsContent');
  if(!c||!cw)return;
  c.innerHTML=docUploaderHtml({title:'Documents for '+esc(cw.name||'Caseworker'),subtitle:'Letters, authorization docs, etc.',hasCategory:true,catId:'cwDocCategory',fileId:'cwDocFileInput',scanId:'cwDocScanInput',scanFn:'handleCwDocScan(this)',uploadFn:'uploadCwDoc()',statusId:'cwDocUploadStatus',listId:'cwDocListAzure'});
  fetch(API_BASE+'/documents?clientType=caseworker&clientId='+activeCwId,{headers:apiHeaders()})
    .then(function(r){ if(!r.ok)throw new Error('HTTP '+r.status); return r.json(); })
    .then(function(docs){ if(!_docListStillCurrent('caseworker',_cwDocsFor))return; renderCwDocListAzure(_cwDocsFor, Array.isArray(docs)?docs:[]); })
    .catch(function(err){ if(!_docListStillCurrent('caseworker',_cwDocsFor))return; _renderDocLoadError('cwDocListAzure', 'renderCwDocsPane()', err); });
}
function renderCwDocListAzure(cwId,docs){
  renderDocGrid(document.getElementById('cwDocListAzure'),docs,{clientType:'caseworker',clientId:cwId,refresh:function(){renderCwDocsPane();}});
}
async function uploadCwDoc(){
  var input=document.getElementById('cwDocFileInput');
  if(!input||!input.files||!input.files.length){showAlert('Please select a file first.');return;}
  var status=document.getElementById('cwDocUploadStatus');status.textContent='Uploading...';
  var res=await _uploadDocsOneByOne({clientType:'caseworker',clientId:activeCwId,category:(document.getElementById('cwDocCategory')||{}).value||'Other'},
    Array.from(input.files));
  if(res.failed.length){ status.textContent=_docUploadFailText(res); if(res.ok.length)renderCwDocsPane(); return; }
  status.textContent='';input.value='';renderCwDocsPane();
}
function deleteCwDoc(cwId,encodedName){
  showConfirm('Delete this document?',function(){
    fetch(API_BASE+'/documents?clientType=caseworker&clientId='+cwId,{method:'DELETE',headers:apiHeaders(),body:JSON.stringify({name:decodeURIComponent(encodedName)})})
      .then(function(r){if(!r.ok)throw new Error('HTTP '+r.status);renderCwDocsPane();}).catch(function(e){showAlert('Delete failed: '+e);});
  },{title:'Delete Document',okText:'Delete'});
}
function handleCwDocScan(input){
  if(!activeCwId){showAlert('Open a caseworker first.');return;}
  if(!input||!input.files||!input.files.length)return;
  var status=document.getElementById('cwDocUploadStatus');
  if(status)status.textContent='Uploading scanned image…';
  var fd=new FormData();fd.append('clientType','caseworker');fd.append('clientId',activeCwId);fd.append('category',(document.getElementById('cwDocCategory')||{}).value||'Other');
  fd.append('file',input.files[0]);
  var _uk=_addUploadId(fd,'scan:'+fd.get('clientType')+':'+fd.get('clientId'),input.files[0]);
  fetch(API_BASE+'/documents',{method:'POST',headers:authUploadHeaders(),body:fd})
    .then(function(r){if(!r.ok)throw new Error('Upload failed ('+r.status+')');_uploadIdDone(_uk);return r;})
    .then(function(){if(status)status.textContent='';input.value='';renderCwDocsPane();})
    .catch(function(e){if(status)status.textContent='Upload failed: '+e;});
}
function renderCwAuditPane(){
  if(!activeCwId)return;
  var pane=document.getElementById('cwpane-audit');
  var cw=getCaseworkers().find(function(c){return c.id===activeCwId;});
  if(!pane||!cw)return;
  pane.innerHTML='<div style="color:#5B5B5B;font-size:13px;padding:8px 0;">Loading…</div>';
  if(spToken){
    fetch(API_BASE+'/audit/search',{method:'POST',headers:apiHeaders(),body:JSON.stringify({client:cw.name||activeCwId,limit:100})})
      .then(function(r){return r.ok?r.json():Promise.reject();})
      .then(function(rows){
        pane.innerHTML='';
        if(!rows.length){pane.innerHTML='<div style="color:#5B5B5B;font-size:13px;padding:16px 0;">No audit entries yet.</div>';return;}
        var wrap=document.createElement('div');wrap.style.cssText='max-width:600px;';
        rows.forEach(function(e){
          var row=document.createElement('div');row.className='audit-row';
          var ts=e.created_at?new Date(e.created_at).toLocaleString():e.ts||'';
          row.innerHTML='<span class="audit-icon">—</span><div><div class="audit-text">'+esc(e.action)+'</div><div class="audit-who">'+esc(e.who)+' · '+esc(ts)+'</div></div>';
          wrap.appendChild(row);
        });
        pane.appendChild(wrap);
      })
      .catch(function(){pane.innerHTML='<div style="color:#5B5B5B;font-size:13px;padding:16px 0;">No audit entries yet.</div>';});
  } else {
    pane.innerHTML='<div style="color:#5B5B5B;font-size:13px;padding:16px 0;">Sign in to view audit log.</div>';
  }
}

//  DIALOG FOCUS — every pop-up is a .modal-overlay.open. Focus moves in on open, Tab stays inside the
// topmost, and returns to the opener on close. One observer covers static and built-on-the-fly modals.
var _dlgStack=[];
function _dlgOpenList(){
  return [].slice.call(document.querySelectorAll('.modal-overlay.open')).filter(function(m){return getComputedStyle(m).display!=='none';});
}
function _dlgFocusables(m){
  return [].slice.call(m.querySelectorAll('a[href],button:not([disabled]),input:not([disabled]):not([type=hidden]),select:not([disabled]),textarea:not([disabled]),[tabindex]:not([tabindex="-1"])'))
    .filter(function(el){return el.getClientRects().length>0;});
}
function _dlgFocusInto(m){
  if(m.contains(document.activeElement))return;
  var f=_dlgFocusables(m);
  var pick=m.querySelector('[autofocus]')||f.filter(function(el){return /^(INPUT|SELECT|TEXTAREA)$/.test(el.tagName);})[0]||f[0];
  if(pick){try{pick.focus();}catch(e){}}
  else{var box=m.querySelector('[role=dialog]')||m; if(!box.hasAttribute('tabindex'))box.setAttribute('tabindex','-1'); try{box.focus();}catch(e){}}
}
function _dlgSync(){
  var open=_dlgOpenList();
  // Closed since last time: drop them, and hand focus back if it was left stranded.
  for(var i=_dlgStack.length-1;i>=0;i--){
    var e=_dlgStack[i];
    if(open.indexOf(e.m)>=0)continue;
    _dlgStack.splice(i,1);
    var ae=document.activeElement;
    var stranded=!ae||ae===document.body||!ae.isConnected||e.m.contains(ae);
    if(stranded&&e.ret&&e.ret.isConnected){try{e.ret.focus();}catch(x){}}
  }
  open.forEach(function(m){
    if(_dlgStack.some(function(e){return e.m===m;}))return;
    _dlgStack.push({m:m,ret:document.activeElement});
    _dlgFocusInto(m);
  });
}
// The dialog on top is the one opened last (the stack), not the one last in the page.
function _dlgTop(){
  _dlgSync();
  for(var i=_dlgStack.length-1;i>=0;i--){ if(_dlgStack[i].m.isConnected&&_dlgStack[i].m.classList.contains('open'))return _dlgStack[i].m; }
  var open=_dlgOpenList(); return open[open.length-1]||null;
}
var _dlgPending=false;
function _dlgSchedule(){ if(_dlgPending)return; _dlgPending=true; setTimeout(function(){_dlgPending=false;_dlgSync();},0); }
if(typeof MutationObserver!=='undefined'){
  new MutationObserver(_dlgSchedule).observe(document.body,{subtree:true,childList:true,attributes:true,attributeFilter:['class']});
}
document.addEventListener('keydown',function(e){
  if(e.key!=='Tab')return;
  var top=_dlgTop(); if(!top)return;
  var f=_dlgFocusables(top);
  if(!f.length){e.preventDefault();_dlgFocusInto(top);return;}
  var first=f[0], last=f[f.length-1], ae=document.activeElement, inside=top.contains(ae);
  if(e.shiftKey&&(ae===first||!inside)){e.preventDefault();last.focus();}
  else if(!e.shiftKey&&(ae===last||!inside)){e.preventDefault();first.focus();}
},true);

//  KEYBOARD SHORTCUTS & NAVIGATION GUARD
document.addEventListener('keydown',function(e){
  // a11y: Escape dismisses the topmost open modal (keyboard users had no way to close one).
  if(e.key==='Escape'){
    var top=_dlgTop();
    if(top){ top.classList.remove('open'); e.preventDefault(); return; }
  }
  if((e.ctrlKey||e.metaKey)&&e.key==='s'){
    e.preventDefault();
    // Save whichever context is active
    var activePage=document.querySelector('.page.active');
    if(!activePage)return;
    var id=activePage.id;
    if(id==='page-invoice'){saveInvoiceToClient();}
    else if(id==='page-detail'){
      var activeTab=document.querySelector('.dtab.active');
      if(activeTab&&activeTab.id==='dtab-info')saveClientInfo();
    }
  }
});
window.addEventListener('beforeunload',function(e){
  if(!_locking&&_hasUnsavedWork()){e.preventDefault();e.returnValue='';}
});
// HIPAA: wipe cached PHI (lhca_* and in-memory SSN/signature caches) on a real unload, so the roster
// doesn't sit in the browser after the session. Hash navigation doesn't fire pagehide; skip bfcache.
window.addEventListener('pagehide',function(e){
  if(e&&e.persisted)return;
  try{clearPHIFromStorage();}catch(_){}
});

//  AUTO SESSION TIMEOUT (HIPAA — 45 min inactivity)
var SESSION_TIMEOUT_MS  = 45 * 60 * 1000; // sign out after 45 min idle
var SESSION_WARN_MS     = 43 * 60 * 1000; // warn at 43 min
var _sessionTimer, _sessionWarnTimer;
// Last activity in any tab of this browser: work in one tab keeps the others open.
var _activeAt=0;
function _idleFor(){
  var t=0; try{t=Number(localStorage.getItem('lhca_active'))||0;}catch(e){}
  t=Math.min(Math.max(t,_activeAt),Date.now());
  return t?Date.now()-t:0;
}
function _signedIn(){ return !!(spToken||_apiToken); }

function resetSessionTimer(){
  if(!_signedIn())return;   // client data opens with either token, so either one starts the clock
  _activeAt=Date.now();
  try{localStorage.setItem('lhca_active',String(_activeAt));}catch(e){}
  _armSessionTimer();
}
function _armSessionTimer(){
  clearTimeout(_sessionTimer);
  clearTimeout(_sessionWarnTimer);
  var idle=_idleFor();
  if(idle<SESSION_WARN_MS)_sessionWarnTimer=setTimeout(function(){
    if(_signedIn()&&_idleFor()>=SESSION_WARN_MS-1000)showToast('Warning: Session expiring in 2 minutes due to inactivity. Click anywhere to stay signed in.', 9000);
  },SESSION_WARN_MS-idle);
  _sessionTimer=setTimeout(_checkIdle,Math.max(0,SESSION_TIMEOUT_MS-idle));
}
// Locks when the time is really up. Returns true if it did. Another tab may have been in use; a computer
// that slept stopped the timer but not the clock.
function _checkIdle(){
  if(!_signedIn())return false;
  if(_idleFor()<SESSION_TIMEOUT_MS-1000){ _armSessionTimer(); return false; }
  aiTrack('SessionTimeout',{reason:'inactivity'});
  _lockApp('idle');
  _reloadPage();
  return true;
}
// Restart the timer on GENUINE interaction only: cursor drift or an animated element must not keep an
// unattended session alive. The first click after a sleep locks instead of extending.
['mousedown','keydown','touchstart','click'].forEach(function(ev){
  document.addEventListener(ev, function(){ if(!_checkIdle())resetSessionTimer(); }, {passive:true,capture:true});
});
document.addEventListener('visibilitychange',function(){ if(!document.hidden)_checkIdle(); });
window.addEventListener('focus',function(){ _checkIdle(); });
// A lock or sign-out in one tab ends the others.
window.addEventListener('storage',function(e){
  if(e&&e.key==='lhca_locked'&&e.newValue&&_signedIn()){ _lockApp(e.newValue); _reloadPage(); }
});

//  INIT
var T=today();
document.getElementById('dateSubmitted').value=T;document.getElementById('sigDate1').value=T;document.getElementById('sigDate2').value=T;
rebuild(31);
// Legacy sig migration: if old single sig exists, port to new array
try{
  var oldSig=_store.getItem('lhca_sig');
  if(oldSig){var sigs=getSigs();if(!sigs.length){sigs.push({id:sigId(),label:'Thomas Jaboro',data:oldSig});saveSigsLS(sigs);_store.removeItem('lhca_sig');}}
}catch(e){}
try{initMSAL();}catch(e){console.log('MSAL init:',e);}
renderActivityFeed();
updateTaskBadge();
// If the URL has a hash route (e.g. #/client/Adnan), navigate there; else default to home.
if(window.location.hash){routeFromHash();}else{navDashboard();}

//  SESSION 2 — FORMS TAB
var activeFormType='';
// The client the state form is filled for: a store key (a name from older callers).
var activeFormClientName='';

function navForms(){
  showPage('forms');
  bc([{l:'Forms'}]);
  document.getElementById('topbarActions').innerHTML='';
  renderFormsClientDropdown();
}
// A picker label: the name, plus the Medicaid ID when another client has the same name.
function _formClientLabel(key){ var n=clientNameOf(key)||''; if(!_namesakes(key))return n; var r=getClients()[key]||{}; return n+' ('+(r.medicaidId||'no Medicaid ID')+')'; }
function renderFormsClientDropdown(){
  var profiles=getClients();   // by key: namesakes are separate choices
  var sel=document.getElementById('formClientSelect');if(!sel)return;
  var prev=activeFormClientName||sel.value;
  sel.innerHTML='<option value="">— Select a client to pre-fill —</option>';
  Object.keys(profiles).sort(_byClientName).forEach(function(key){
    var o=document.createElement('option');o.value=key;o.textContent=_formClientLabel(key);sel.appendChild(o);
  });
  if(prev)sel.value=_clientRef(prev);
  activeFormClientName=sel.value;
}
function openStateForm(type){
  activeFormType=type;
  var selEl=document.getElementById('formClientSelect');
  activeFormClientName=selEl?selEl.value:'';
  var titles={msa4676:'MSA-4676 — Home Help Services Agreement',
              dhs390:'DHS-390 — Application for Home Help / Adult Services',
              dhs4771:'DHS-4771 — Authorization for Withholding of FICA Tax',
              bphasa2421:'BPHASA-2421 — Live-In Caregiver Attestation'};
  showPage('form-fill');
  bc([{l:'Forms',fn:navForms},{l:titles[type]||type}]);
  ['sb-home','sb-caregivers','sb-settings','sb-tasks','sb-reports','sb-caseworkers','sb-forms'].forEach(function(id){var el=document.getElementById(id);if(el)el.classList.remove('active');});
  var fb=document.getElementById('sb-forms');if(fb)fb.classList.add('active');
  document.getElementById('formFillTitle').textContent=titles[type]||'';
  // Single-pane PDF view — auto-fill from CRM on load, user can switch clients here
  var profsForPicker=getClients();
  // Show every client regardless of status: In Progress clients are the ones who need state forms (matches
  // the Forms-page picker).
  var clientNames=Object.keys(profsForPicker).sort(_byClientName);
  if(activeFormClientName)activeFormClientName=_clientRef(activeFormClientName);
  var clientOpts='<option value=""'+(!activeFormClientName?' selected':'')+'>— Pick a client —</option>'+
    clientNames.map(function(n){return '<option value="'+esc(n)+'"'+(n===activeFormClientName?' selected':'')+'>'+esc(_formClientLabel(n))+'</option>';}).join('');
  document.getElementById('formFillContent').innerHTML=
    '<div style="max-width:1100px;margin:0 auto;">'+
      '<div style="font-size:12px;color:#5B5B5B;margin-bottom:8px;display:flex;align-items:center;justify-content:space-between;flex-wrap:wrap;gap:8px;">'+
        '<div style="display:flex;align-items:center;gap:8px;flex-wrap:wrap;">'+
          '<label style="font-size:12px;font-weight:600;color:#222222;white-space:nowrap;" for="sfClientPicker">Pre-fill for:</label>'+
          '<select id="sfClientPicker" onchange="changeStateFormClient(this.value)" style="padding:5px 8px;border:1px solid #C8C8C8;border-radius:5px;font-size:12px;background:#fff;min-width:220px;">'+clientOpts+'</select>'+
          (activeFormClientName?'<span style="color:#166534;font-size:11px;">✓ pre-filled</span>':'<span style="color:#92400E;font-size:11px;">type directly, or pick a client to auto-fill</span>')+
        '</div>'+
        '<span id="sfPreviewStatusText" style="font-size:11px;color:#5B5B5B;">Loading…</span>'+
      '</div>'+
      '<iframe id="sfPreviewFrame" style="width:100%;height:calc(100vh - 130px);border:1px solid #C8C8C8;border-radius:8px;background:#F3F3F3;" title="Form"></iframe>'+
    '</div>';
  scheduleSfPreview(0);
  var topbar=document.querySelector('.form-topbar');
  if(topbar){
    var titleSpan=document.getElementById('formFillTitle');
    topbar.innerHTML='';
    var back=document.createElement('button');back.className='btn btn-secondary btn-sm';back.textContent='← Back to Forms';back.onclick=navForms;
    topbar.appendChild(back);
    if(titleSpan)topbar.appendChild(titleSpan);
    var spacer=document.createElement('div');spacer.style.flex='1';topbar.appendChild(spacer);
    // "Fillable" is offered for templates that really have form fields (the DHS-390 does; the
    // MSA-4676's template has none, so an unflattened copy of it would be no more editable).
    if(_formHasAcroFields(activeFormType)){
      var dlf=document.createElement('button');dlf.className='btn btn-secondary';dlf.textContent='⬇ Download fillable';
      dlf.title='Download with the PDF form fields still editable — for the sections the client fills in themselves.';
      dlf.onclick=function(){downloadStateFormPdf(true);};
      topbar.appendChild(dlf);
    }
    var dl=document.createElement('button');dl.className='btn btn-primary';dl.textContent='⬇ Download PDF';dl.title='Download the auto-filled PDF, flattened for printing and signature. Upload the signed scan via the Documents tab.';dl.onclick=function(){downloadStateFormPdf(false);};
    topbar.appendChild(dl);
  }
}

// True when the form's TEMPLATE is a real AcroForm (fillable). Seeded for the DHS-390 and corrected
// from the last render, so it stays right if a template is swapped for a fillable revision.
var _sfAcroForms={dhs390:true};
function _formHasAcroFields(type){ return _sfAcroForms[type]===true; }
// Re-render with a different client without leaving the form view
function changeStateFormClient(name){
  activeFormClientName=name||'';
  var statusEl=document.querySelector('#sfClientPicker').nextElementSibling;
  if(statusEl){
    statusEl.style.color=name?'#166534':'#92400E';
    statusEl.style.fontSize='11px';
    statusEl.textContent=name?'✓ pre-filled':'type directly, or pick a client to auto-fill';
  }
  // Keep the Forms-page picker in sync
  var formsPagePicker=document.getElementById('formClientSelect');
  if(formsPagePicker)formsPagePicker.value=name||'';
  scheduleSfPreview(0);
}

// Re-render the PDF in the iframe whenever an input changes (debounced)
var _sfPreviewTimer=null,_sfPreviewBlobUrl=null;
function scheduleSfPreview(delay){
  clearTimeout(_sfPreviewTimer);
  var ms=(delay==null||typeof delay==='object')?350:delay;
  var s=document.querySelector('.sf-preview-status');var t=document.getElementById('sfPreviewStatusText');
  if(s){s.classList.remove('idle');}if(t)t.textContent='Updating preview…';
  _sfPreviewTimer=setTimeout(renderSfPreview,ms);
}
// Each state form's left-pane input IDs → dict keys, so live edits flow into the PDF. Only the MSA-4676
// has left-pane inputs.
var STATE_FORM_INPUT_MAPS={
  msa4676:{
    msa_cname:'client_name', msa_mid:'medicaid_id',
    msa_addr:'client_address', msa_city:'client_city', msa_st:'client_state', msa_zip:'client_zip',
    msa_phone:'client_phone', msa_county:'client_county',
    msa_cgname:'caregiver_full_name', msa_cgphone:'caregiver_phone',
    msa_start:'start_date', msa_date:'today_date'
  }
};
// Checkboxes to tick by exact field name, only for facts the FORM establishes (the DHS-390 applies for
// Home Help). Anything the client attests to is left for them, since they sign it.
var STATE_FORM_CHECKS={
  dhs390:{ 'Home Help':true }
};
// Convert YYYY-MM-DD (HTML date-input format) → MM/DD/YYYY (state-form format)
function _normalizeDate(v){
  if(!v)return '';
  var m=String(v).match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if(m)return m[2]+'/'+m[3]+'/'+m[1];
  return v;
}

// Agency (provider) defaults stamped onto state forms; live values are editable in Settings
// (lhca_agency). Not PHI, so lhca_agency survives the wipe. A hoisted function so it's available
// regardless of file position, including in test harnesses.
function _agencyDefaults(){
  return {
    agency_provider_name:'Thomas Jaboro',
    agency_provider_id:'6221933',
    agency_address:'2741 Balsam Way Dr',
    agency_city:'Sterling Heights',
    agency_state:'MI',
    agency_zip:'48314',
    agency_phone:'(248) 291-4106',
    agency_relationship:'N/A - Agency'
  };
}
function getAgencyInfo(){
  var D=_agencyDefaults();
  var saved={}; try{ saved=JSON.parse(localStorage.getItem('lhca_agency')||'{}')||{}; }catch(e){ saved={}; }
  // Merge over defaults so a partially-filled/older saved object still yields every field.
  var out={}; for(var k in D){ out[k]=(saved[k]!==undefined&&saved[k]!=='')?saved[k]:D[k]; }
  return out;
}
var _agencyLastPush=null;
function saveAgencyInfo(obj){
  var D=_agencyDefaults();
  var clean={}; for(var k in D){ clean[k]=(obj&&obj[k]!=null)?String(obj[k]):D[k]; }
  localStorage.setItem('lhca_agency', JSON.stringify(clean));
  // Report the real outcome: a failed push would be silently reverted by the next load, and these details
  // are stamped onto the MSA-4676.
  var _agencyPush=(typeof _pushSettings==='function')?_pushSettings({agency:clean}):null;
  _agencyLastPush=_agencyPush;
  if(_agencyPush&&_agencyPush.catch)_agencyPush.catch(function(e){
    if(e&&e.notSignedIn)return;   // local-only until sign-in — expected, not a failure
    showAlert('The agency details were saved on this device, but the server did not accept them ('+((e&&e.message)||'error')+').\n\nThey will revert on the next reload and forms will use the old details. Try saving again.',{title:'Agency details not synced'});
  });   // sync across devices
  return clean;
}
// Settings > Agency Information — populate the inputs from the stored/default values.
function renderAgencySettings(){
  var a=getAgencyInfo();
  var set=function(id,v){var e=document.getElementById(id);if(e)e.value=v||'';};
  set('ag-name',a.agency_provider_name); set('ag-id',a.agency_provider_id); set('ag-phone',a.agency_phone);
  set('ag-address',a.agency_address); set('ag-city',a.agency_city); set('ag-state',a.agency_state); set('ag-zip',a.agency_zip);
}
function saveAgencyFromSettings(){
  if(!ffCheck('ag-'))return;
  var g=function(id){var e=document.getElementById(id);return e?e.value.trim():'';};
  saveAgencyInfo({
    agency_provider_name:g('ag-name'), agency_provider_id:g('ag-id'), agency_phone:g('ag-phone'),
    agency_address:g('ag-address'), agency_city:g('ag-city'), agency_state:g('ag-state'), agency_zip:g('ag-zip'),
    agency_relationship:getAgencyInfo().agency_relationship
  });
  // Not signed in: kept on this device until sign-in, which is the expected outcome here.
  var pr=_agencyLastPush&&_agencyLastPush.catch?_agencyLastPush.catch(function(e){ if(e&&e.notSignedIn)return; throw e; }):null;
  _savedWhenDone(document.getElementById('agencyStatus'),pr,'');
}
// Set of dict keys that hold dates and should be normalized to MM/DD/YYYY
var _DATE_DICT_KEYS={client_dob:1,caregiver_dob:1,signature_date:1,today_date:1,last_seen:1,resolved_date:1,start_date:1};

// Build the data dictionary for AcroForm fields: CRM data by default, overridden by any non-empty
// left-pane value. clientName defaults to the Forms-tab selection; the Assistant passes one explicitly.
function _buildFormDataDict(clientName){
  if(clientName==null)clientName=activeFormClientName;
  // clientName: a store key or a name; the form prints the client's current name.
  var prof=clientName?(_recOf(clientName)||{}):{};
  if(clientName)clientName=_nameNow(_clientRef(clientName))||clientName;
  var cw=_clientCaseworker(prof)||{};
  var cgs=getCaregivers();
  var assignedCg=(prof.caregiverId&&cgs[prof.caregiverId])||{};
  var td=today();
  var _agency=getAgencyInfo();
  var fullName=clientName||'';
  var fParts=fullName.split(' ');
  var firstN=fParts[0]||'',lastN=fParts.slice(1).join(' ')||'';
  var cgFull=assignedCg.name||'';
  var cgParts=cgFull.split(' ');
  var cgFirst=assignedCg.firstName||cgParts[0]||'';
  var cgLast=assignedCg.lastName||cgParts.slice(1).join(' ')||'';
  var dict={
    client_name:fullName, client_first_name:firstN, client_last_name:lastN,
    client_dob:_normalizeDate(prof.dob||''), medicaid_id:prof.medicaidId||'', case_number:'', recipient_id:prof.medicaidId||'',
    // The MSA-4676 map asks for start_date (msa_start); without it every generated form has a blank Start of
    // Service.
    start_date:_normalizeDate(prof.startDate||''),
    client_address:prof.street||prof.address||'', client_city:prof.city||'', client_state:prof.state||'MI', client_zip:prof.zip||'',
    client_phone:prof.phone||'', client_email:prof.clientEmail||prof.cemail||'', client_county:prof.county||'',
    worker_name:cw.name||prof.worker||'', worker_phone:cw.phone||'', worker_email:cw.email||'', worker_fax:'',
    caregiver_first_name:cgFirst, caregiver_last_name:cgLast, caregiver_full_name:cgFull,
    caregiver_dob:_normalizeDate(assignedCg.dob||''), caregiver_address:assignedCg.street||assignedCg.address||'',
    caregiver_city:assignedCg.city||'', caregiver_state:assignedCg.state||'MI', caregiver_zip:assignedCg.zip||'',
    caregiver_phone:assignedCg.phone||'', caregiver_email:assignedCg.email||'',
    caregiver_champs_id:assignedCg.champsId||assignedCg.champs_id||'',
    // Agency (editable in Settings — used as Section 2 on MSA-4676, etc.)
    agency_provider_name:_agency.agency_provider_name,
    agency_provider_id:_agency.agency_provider_id,
    agency_address:_agency.agency_address,
    agency_city:_agency.agency_city,
    agency_state:_agency.agency_state,
    agency_zip:_agency.agency_zip,
    agency_phone:_agency.agency_phone,
    agency_relationship:_agency.agency_relationship,
    today_date:td, signature_date:td, log_number:''
  };
  // Final pass: normalize any date-key in the dict that's still YYYY-MM-DD (defensive)
  Object.keys(_DATE_DICT_KEYS).forEach(function(k){if(dict[k])dict[k]=_normalizeDate(dict[k]);});
  return dict;
}
// Per-form explicit field maps (Adobe's field name → data-dict key), for when the fuzzy matcher can't
// read a field name (e.g. the MSA-4676's garbled font encoding).
var STATE_FORM_FIELD_MAPS={
  // DHS-390: names carry the printed item numbers, mapped explicitly so a renumbered template fails loudly.
  // Client-answered sections (household, benefits, interpreter, signature) stay blank.
  dhs390:{
    'Full Name':'client_name',
    '9 Date of Birth MMDDYYYY':'client_dob',
    '10 MedicaidRecipient ID':'medicaid_id',
    '11 Street Address':'client_address',
    'City':'client_city',
    'State':'client_state',
    'Zip Code':'client_zip',
    '12 Phone Number':'client_phone',
    '14 Email Address':'client_email',
    'Date':'today_date'
    // 'Client Signature X' — left blank on purpose; the client signs it.
  },
  // DHS-4771 (FICA withholding): the beneficiary employs the caregiver, so the address and printed name are
  // the client's. Signature is handwritten.
  dhs4771:{
    'Client Name':'client_name',
    'Case Number':'case_number',            // not held in the CRM — left blank for the owner to type
    'Client ID':'medicaid_id',
    'County':'client_county',
    'Adult Services Worker ASW':'worker_name',
    'ASW Telephone Number':'worker_phone',
    'Printed Name':'client_name',           // the client signs; this prints their own name
    'Date':'today_date',
    'Address':'client_address',
    'City':'client_city',
    'State':'client_state',
    'Zip Code':'client_zip'
  },
  // BPHASA-2421 (live-in attestation): Section 1 (…Row1) is the CAREGIVER, Section 2 (…Row1_2) the
  // BENEFICIARY. Program checkboxes are left for the client.
  bphasa2421:{
    'First NameRow1':'caregiver_first_name',
    'Last NameRow1':'caregiver_last_name',
    'Street AddressRow1':'caregiver_address',
    'CityRow1':'caregiver_city',
    'StateRow1':'caregiver_state',
    'Zip CodeRow1':'caregiver_zip',
    'Email AddressRow1':'caregiver_email',
    'Phone NumberRow1':'caregiver_phone',
    'CHAMPS Provider ID NumberRow1':'caregiver_champs_id',
    'First NameRow1_2':'client_first_name',
    'Last NameRow1_2':'client_last_name',
    'Medicaid ID NumberRow1':'medicaid_id',
    'Street AddressRow1_2':'client_address',
    'CityRow1_2':'client_city',
    'StateRow1_2':'client_state',
    'Zip CodeRow1_2':'client_zip'
  },
  msa4676:{
    // Caseworker / MDHHS office block (top of form)
    'Caseworker Name':'worker_name',
    'Caseworker County':'client_county',
    'Caseworker Phone #':'worker_phone',
    // Client / Beneficiary block
    'Client Name':'client_name',
    'Medicaid #':'medicaid_id',
    'Client Street':'client_address',
    'Client Date of Birth':'client_dob',
    'Client City':'client_city',
    'Client State':'client_state',
    'Client Zip Code':'client_zip',
    'Client Phone # with area code':'client_phone',
    // Section 2 — AGENCY PROVIDER (hardcoded — Liberty Home Care, Thomas Jaboro)
    'Agnecy Provider Name':'agency_provider_name',
    'Agency Provider Name':'agency_provider_name',
    'Provider ID #':'agency_provider_id',
    'Agency Street':'agency_address',
    'Agency City':'agency_city',
    'Agency State':'agency_state',
    'Agency Zip':'agency_zip',
    'Phone #':'agency_phone',
    'RelationShip':'agency_relationship',
    // Manual-fill: per-case start date
    'Start Date':'start_date'
  }
};
// Match Adobe's auto-detected field names (which use the form's printed labels)
// to a key in our data dict. Returns the matching value, or '' if no match.
function _matchAcroFormField(fieldName,dict,formType){
  // 1. The per-form explicit map wins even when its value is EMPTY, so the keyword guesser can't fill a
  // deliberately blank box.
  var _map=STATE_FORM_FIELD_MAPS[formType]||{};
  if(Object.prototype.hasOwnProperty.call(_map,fieldName))return dict[_map[fieldName]]||'';
  var n=(fieldName||'').toLowerCase().replace(/[^a-z0-9]+/g,' ').trim();
  // direct exact match by our convention
  var exactKey=fieldName.toLowerCase().replace(/[^a-z0-9_]/g,'');
  if(dict.hasOwnProperty(exactKey))return dict[exactKey];
  // Fuzzy match by keywords. ORDER MATTERS — more specific rules come first
  // so "Email Address" doesn't get caught by the generic /address/ rule.
  var rules=[
    // Email FIRST (before address) so "Email Address" doesn't trip the address rule
    [/email/, 'client_email'],
    // Phone variants
    [/(phone number|telephone|^phone$|phone\s*#|cell)/, 'client_phone'],
    [/tty/, 'client_tty'],
    // ID-like
    [/case name/, 'client_name'],
    [/log number/, 'log_number'],
    [/recipient id/, 'recipient_id'],
    [/medicaid/, 'medicaid_id'],
    [/(date of birth|dob|birth date)/, 'client_dob'],
    // Names
    [/patient.*name/, 'client_name'],
    [/full name/, 'client_name'],
    [/client.*name/, 'client_name'],
    [/beneficiary.*name/, 'client_name'],
    // Caregiver / provider fields BEFORE generic address (so "Caregiver Address" doesn't grab client)
    [/(caregiver|provider).*first/, 'caregiver_first_name'],
    [/(caregiver|provider).*last/, 'caregiver_last_name'],
    [/champs/, 'caregiver_champs_id'],
    // Worker
    [/worker name/, 'worker_name'],
    [/worker phone/, 'worker_phone'],
    [/worker email/, 'worker_email'],
    [/(return fax|fax number|fax$)/, 'worker_fax'],
    // Address (after email/name catches)
    [/(street|^address)/, 'client_address'],
    [/^city$/, 'client_city'],
    [/^state$/, 'client_state'],
    [/(zip|postal)/, 'client_zip'],
    [/county/, 'client_county'],
    // Caregiver name (broad — last because it catches anything with "caregiver/provider")
    [/(caregiver|provider).*name/, 'caregiver_full_name'],
    // Generic dates
    [/sig.*date|date.*sig/, 'signature_date'],
    [/^date$/, 'today_date'],
    [/today/, 'today_date']
  ];
  for(var i=0;i<rules.length;i++){
    if(rules[i][0].test(n)){var k=rules[i][1];if(dict[k])return dict[k];}
  }
  return '';
}

// Shared render path. Used by live preview (flatten:false) and exports (flatten:true).
async function _renderStateFormBytes(opts){
  opts=opts||{};
  var def=STATE_FORM_OVERLAYS[activeFormType];
  if(!def)throw new Error('Form not configured: '+activeFormType);
  if(!window.PDFLib)throw new Error('PDF library still loading');
  var resp=await fetch(def.file);
  if(!resp.ok)throw new Error('Cannot load template ('+resp.status+')');
  var bytes=new Uint8Array(await resp.arrayBuffer());
  var pdfDoc=await PDFLib.PDFDocument.load(bytes);
  var helv=await pdfDoc.embedFont(PDFLib.StandardFonts.Helvetica);
  var pages=pdfDoc.getPages();
  var acroForm=pdfDoc.getForm();
  var acroFields=acroForm.getFields();
  var usedAcroForm=false;
  _sfAcroForms[activeFormType]=acroFields.length>0;   // drives the "Download fillable" button
  if(acroFields.length>0){
    usedAcroForm=true;
    var dict=_buildFormDataDict();
    acroFields.forEach(function(field){
      var fname=field.getName();
      try{
        if(typeof field.setText==='function'){
          var v=_matchAcroFormField(fname,dict,activeFormType);
          if(v)field.setText(String(v));
          // Force black text on every text field
          try{
            var da='0 0 0 rg /Helv 10 Tf';
            field.acroField.dict.set(PDFLib.PDFName.of('DA'),PDFLib.PDFString.of(da));
          }catch(e){}
        } else if(typeof field.check==='function'){
          // Checkboxes: only the per-form allowlist above is ticked; everything else stays as-is.
          if((STATE_FORM_CHECKS[activeFormType]||{})[fname]===true){try{field.check();}catch(e){}}
        } else if(typeof field.select==='function'){
          var v2=_matchAcroFormField(fname,dict,activeFormType);
          if(v2){try{field.select(String(v2));}catch(e){}}
        }
      }catch(e){console.warn('[StateForm] field "'+fname+'" set failed:',e.message);}
    });
    try{acroForm.updateFieldAppearances(helv);}
    catch(e){
      try{acroForm.acroForm.dict.set(PDFLib.PDFName.of('NeedAppearances'),PDFLib.PDFBool.True);}catch(e2){}
    }
    // Flatten on export — bakes field values into the page so recipient can't edit
    if(opts.flatten){try{acroForm.flatten();}catch(e){console.warn('[StateForm] flatten failed:',e.message);}}
  }
  // Coord-stamping fallback for flat PDFs
  if(!usedAcroForm)(def.fields||[]).forEach(function(f){
    var el=document.getElementById(f.inputId);if(!el)return;
    var v=(el.type==='checkbox')?(el.checked?(f.checkedText||'X'):''):((el.value||'').trim());
    if(!v)return;
    var page=pages[f.page||0];if(!page)return;
    if(f.coverRect){
      page.drawRectangle({x:f.coverRect.x,y:f.coverRect.y,width:f.coverRect.w,height:f.coverRect.h,color:PDFLib.rgb(1,1,1),borderColor:PDFLib.rgb(1,1,1),borderWidth:0});
    }
    var size=f.size||10;
    if(f.maxWidth){while(size>6&&helv.widthOfTextAtSize(v,size)>f.maxWidth)size-=0.5;}
    page.drawText(v,{x:f.x,y:f.y,size:size,font:helv,color:PDFLib.rgb(0,0,0)});
  });
  return await pdfDoc.save();
}

async function renderSfPreview(){
  try{
    var def=STATE_FORM_OVERLAYS[activeFormType];
    var iframe=document.getElementById('sfPreviewFrame');
    if(!def||!iframe)return;
    if(!window.PDFLib){setTimeout(renderSfPreview,400);return;}
    // Flattened on purpose: the preview shows what will be produced, and on-screen typing would be discarded
    // by Download. Forms the client must complete use "Download (fillable)".
    var out=await _renderStateFormBytes({flatten:true});
    var blob=new Blob([out],{type:'application/pdf'});
    if(_sfPreviewBlobUrl)URL.revokeObjectURL(_sfPreviewBlobUrl);
    _sfPreviewBlobUrl=URL.createObjectURL(blob);
    iframe.src=_sfPreviewBlobUrl+'#toolbar=0&navpanes=0&view=FitH';
    var s=document.querySelector('.sf-preview-status');var t=document.getElementById('sfPreviewStatusText');
    if(s)s.classList.add('idle');if(t)t.textContent='Preview up to date';
  }catch(e){
    console.error('[StateForm] preview render failed',e);
    var t2=document.getElementById('sfPreviewStatusText');
    if(t2)t2.textContent='Preview error: '+(e.message||e);
  }
}

// keepFillable:true leaves fields editable for forms the client still completes. The default export stays
// flattened: a signed agreement shouldn't be editable.
async function downloadStateFormPdf(keepFillable){
  try{
    showToast(keepFillable?'Generating fillable PDF…':'Generating final (flattened) PDF…',2000);
    var bytes=await _renderStateFormBytes({flatten:!keepFillable});
    var def=STATE_FORM_OVERLAYS[activeFormType]||{};
    var clientTag=((activeFormClientName&&_nameNow(activeFormClientName))||activeFormClientName||'client').replace(/[^a-z0-9]/gi,'_');
    var fname=(def.title||activeFormType)+'_'+clientTag+(keepFillable?'_fillable':'')+'_'+today().replace(/\//g,'-')+'.pdf';
    var blob=new Blob([bytes],{type:'application/pdf'});
    var url=URL.createObjectURL(blob);
    var a=document.createElement('a');a.href=url;a.download=fname;a.style.display='none';document.body.appendChild(a);a.click();
    setTimeout(function(){document.body.removeChild(a);URL.revokeObjectURL(url);},2000);
    showToast('✓ Downloaded '+fname,4000);
  }catch(e){
    console.error('[StateForm] download failed',e);
    showAlert('Could not generate the PDF: '+(e.message||e));
  }
}

//  STATE-FORM PDF OVERLAY — typed text stamped on the official PDF at calibrated points (pdf-lib,
// bottom-left origin, Letter 612×792): STATE_FORM_OVERLAYS[type] = {file, fields:[{inputId,page,x,y,size,
// maxWidth?}], signature?}. AcroForm templates (DHS-390) fill by field name: STATE_FORM_FIELD_MAPS/CHECKS.
var STATE_FORM_OVERLAYS={
  dhs390:{
    file:'/forms/DHS-390.pdf',
    title:'DHS-390_Application_for_Home_Help',
    fields:[],            // AcroForm template — filled by field name, not by coordinates
    signature:null        // the CLIENT signs the DHS-390; never auto-sign it
  },
  dhs4771:{
    file:'/forms/DHS-4771.pdf',
    title:'DHS-4771_FICA_Withholding_Authorization',
    fields:[],            // AcroForm template — filled by field name
    signature:null        // the CLIENT signs this one; never auto-sign it
  },
  bphasa2421:{
    file:'/forms/BPHASA-2421.pdf',
    title:'BPHASA-2421_Live-In_Caregiver_Attestation',
    fields:[],            // AcroForm template — filled by field name
    signature:null        // the CAREGIVER signs, and MDHHS countersigns
  },
  msa4676:{
    file:'/forms/MSA-4676.pdf',
    title:'MSA-4676_Home_Help_Agreement',
    fields:[
      {inputId:'msa_cname',       page:0, x:120, y:660, size:10, maxWidth:240},
      {inputId:'msa_mid',         page:0, x:380, y:660, size:10, maxWidth:140},
      {inputId:'msa_addr',        page:0, x:60,  y:625, size:10, maxWidth:480},
      {inputId:'msa_city',        page:0, x:60,  y:600, size:10, maxWidth:160},
      {inputId:'msa_st',          page:0, x:240, y:600, size:10, maxWidth:30},
      {inputId:'msa_zip',         page:0, x:280, y:600, size:10, maxWidth:80},
      {inputId:'msa_phone',       page:0, x:380, y:600, size:10, maxWidth:140},
      {inputId:'msa_cgname',      page:0, x:60,  y:560, size:10, maxWidth:240},
      {inputId:'msa_cgphone',     page:0, x:320, y:560, size:10, maxWidth:160},
      {inputId:'msa_start',       page:0, x:60,  y:530, size:10, maxWidth:140},
      {inputId:'msa_county',      page:0, x:240, y:530, size:10, maxWidth:140},
      {inputId:'msa_date',        page:0, x:430, y:160, size:10, maxWidth:120}
    ],
    // No auto-signature: beneficiary + caregiver sign MSA-4676
    signature:null
  }
};

// Build a state-form PDF for ANY client without the Forms UI, from the same CRM dict; returns the bytes.
// Lets the Assistant generate and attach a form on command.
async function buildStateFormBytes(formType, clientName){
  if(!window.PDFLib) throw new Error('PDF library still loading — try again in a moment.');
  var def=STATE_FORM_OVERLAYS[formType];
  if(!def) throw new Error('Form not configured: '+formType);
  var inputMap=STATE_FORM_INPUT_MAPS[formType]||{};
  var dict=_buildFormDataDict(clientName);
  var resp=await fetch(def.file);
  if(!resp.ok) throw new Error('HTTP '+resp.status+' fetching '+def.file);
  var bytes=new Uint8Array(await resp.arrayBuffer());
  var pdfDoc=await PDFLib.PDFDocument.load(bytes);
  var helv=await pdfDoc.embedFont(PDFLib.StandardFonts.Helvetica);
  var pages=pdfDoc.getPages();
  var _acro=null, _acroFields=[];
  try{ _acro=pdfDoc.getForm(); _acroFields=_acro.getFields(); }catch(e){ _acroFields=[]; }
  if(_acroFields.length){
    // Fill the REAL form fields, exactly as the Forms UI download does.
    _acroFields.forEach(function(field){
      var fname=field.getName();
      try{
        if(typeof field.setText==='function'){
          var av=_matchAcroFormField(fname,dict,formType);
          if(av)field.setText(String(av));
          try{ field.acroField.dict.set(PDFLib.PDFName.of('DA'),PDFLib.PDFString.of('0 0 0 rg /Helv 10 Tf')); }catch(e){}
        } else if(typeof field.check==='function'){
          if((STATE_FORM_CHECKS[formType]||{})[fname]===true){ try{field.check();}catch(e){} }
        } else if(typeof field.select==='function'){
          var av2=_matchAcroFormField(fname,dict,formType);
          if(av2){ try{field.select(String(av2));}catch(e){} }
        }
      }catch(e){ console.warn('[StateForm] field "'+fname+'" set failed:',e.message); }
    });
    try{ _acro.updateFieldAppearances(helv); }
    catch(e){ try{ _acro.acroForm.dict.set(PDFLib.PDFName.of('NeedAppearances'),PDFLib.PDFBool.True); }catch(e2){} }
    // Deliberately NOT flattened: this copy is emailed for the caregiver to sign.
  }
  (_acroFields.length ? [] : (def.fields||[])).forEach(function(f){
    var v=dict[inputMap[f.inputId]]; v=(v==null?'':String(v)).trim();
    if(!v)return;
    var page=pages[f.page||0]; if(!page)return;
    var size=f.size||10;
    if(f.maxWidth){ while(size>6&&helv.widthOfTextAtSize(v,size)>f.maxWidth)size-=0.5; }
    page.drawText(v,{x:f.x,y:f.y,size:size,font:helv,color:PDFLib.rgb(0,0,0)});
  });
  if(def.signature){
    var sigs=(typeof getSigs==='function')?getSigs():[];
    if(sigs.length){
      var sigBytes=_dataUrlToUint8(sigs[0].data);
      if(sigBytes){
        var img=sigs[0].data.indexOf('image/png')>=0?await pdfDoc.embedPng(sigBytes):await pdfDoc.embedJpg(sigBytes);
        var p=pages[def.signature.page||0];
        if(p)p.drawImage(img,{x:def.signature.x,y:def.signature.y,width:def.signature.w,height:def.signature.h});
      }
    }
  }
  return await pdfDoc.save();
}
async function generateStateFormPdf(){
  if(!window.PDFLib){showAlert('PDF library still loading. Please try again in a moment.');return;}
  var def=STATE_FORM_OVERLAYS[activeFormType];
  if(!def){
    showAlert('Official PDF overlay for this form is not configured yet. Use "Print HTML preview" for now — overlay coming soon.');
    return;
  }
  try{
    showToast('Loading '+def.title+'…',2000);
    var resp=await fetch(def.file);
    if(!resp.ok)throw new Error('HTTP '+resp.status+' fetching '+def.file);
    var bytes=new Uint8Array(await resp.arrayBuffer());
    var pdfDoc=await PDFLib.PDFDocument.load(bytes);
    var helv=await pdfDoc.embedFont(PDFLib.StandardFonts.Helvetica);
    var pages=pdfDoc.getPages();
    (def.fields||[]).forEach(function(f){
      var el=document.getElementById(f.inputId);
      if(!el)return;
      var v=(el.value||'').trim();
      if(!v)return;
      var page=pages[f.page||0];if(!page)return;
      // Auto-shrink size if value would overflow maxWidth
      var size=f.size||10;
      if(f.maxWidth){
        while(size>6&&helv.widthOfTextAtSize(v,size)>f.maxWidth)size-=0.5;
      }
      page.drawText(v,{x:f.x,y:f.y,size:size,font:helv,color:PDFLib.rgb(0,0,0)});
    });
    // Signature placement (if a sig is saved and the user opted to include)
    if(def.signature){
      var sigOptIn=true;
      if(def.signature.checkboxId){
        var cb=document.getElementById(def.signature.checkboxId);
        sigOptIn=cb?cb.checked:true;
      }
      if(sigOptIn){
        var sigs=(typeof getSigs==='function')?getSigs():[];
        if(sigs.length){
          var sigBytes=_dataUrlToUint8(sigs[0].data);
          if(sigBytes){
            var img=sigs[0].data.indexOf('image/png')>=0?
              await pdfDoc.embedPng(sigBytes):
              await pdfDoc.embedJpg(sigBytes);
            var p=pages[def.signature.page||0];
            p.drawImage(img,{x:def.signature.x,y:def.signature.y,width:def.signature.w,height:def.signature.h});
          }
        }
      }
    }
    var out=await pdfDoc.save();
    var blob=new Blob([out],{type:'application/pdf'});
    var url=URL.createObjectURL(blob);
    var clientTag=((activeFormClientName&&_nameNow(activeFormClientName))||activeFormClientName||'client').replace(/[^a-z0-9]/gi,'_');
    var fname=def.title+'_'+clientTag+'_'+today().replace(/\//g,'-')+'.pdf';
    // Open in a new tab so user can print or save
    var w=_openPhiWindow(url);
    var a=document.createElement('a');a.href=url;a.download=fname;a.style.display='none';document.body.appendChild(a);a.click();setTimeout(function(){document.body.removeChild(a);URL.revokeObjectURL(url);},2000);
    showToast('✓ Generated '+fname,5000);
  }catch(e){
    console.error('[StateForm] Generate failed:',e);
    showAlert('Could not generate the PDF: '+(e.message||e));
  }
}
function _dataUrlToUint8(dataUrl){
  if(!dataUrl||dataUrl.indexOf(',')<0)return null;
  var b64=dataUrl.split(',')[1];
  try{var bin=atob(b64);var arr=new Uint8Array(bin.length);for(var i=0;i<bin.length;i++)arr[i]=bin.charCodeAt(i);return arr;}catch(e){return null;}
}

//  SESSION 3 — MONTHLY INVOICE EMAILS
function openMonthlyInvModal(){
  if(!isInvoiceAdmin()){showAlert('Only the account owner can send monthly emails.');return;}
  var modal=document.getElementById('monthlyInvModal');if(!modal)return;
  modal.classList.add('open');
  // Force-refresh caseworkers + clients from DB so "No email on file" doesn't show against
  // a stale LS cache. Force=true bypasses the 30-sec SWR throttle since this is user-initiated.
  if(typeof revalidate==='function')revalidate(true);
  // Default to previous month. C2: pin the day to 1 FIRST — otherwise on the 31st,
  // setMonth overflows (e.g. Jul 31 → "Jun 31" → Jul 1) and defaults to the wrong month.
  var d=new Date();d.setDate(1);d.setMonth(d.getMonth()-1);
  var m=String(d.getMonth()+1).padStart(2,'0'),y=d.getFullYear();
  var inp=document.getElementById('monthlyInvPeriod');
  if(inp&&!inp.value)inp.value=m+'/'+y;
  document.getElementById('monthlyInvResults').innerHTML='<div style="color:#5B5B5B;font-size:13px;text-align:center;padding:24px 0;">Enter a billing period and click <b>Preview</b> to see caseworker email groups.</div>';
}
function closeMonthlyInvModal(){
  var modal=document.getElementById('monthlyInvModal');if(modal)modal.classList.remove('open');
}
// Generate the vector PDF for one client's invoice and open in new tab
async function previewClientInvoice(clientName,period){
  var ref=_clientRef(clientName);   // a key or a name
  clientName=_nameNow(ref)||clientName;
  var prof=_recOf(ref);
  if(!prof){showAlert('Client not found.');return;}
  var inv=_findInv(prof.invoices,period);
  if(!inv){showAlert('No invoice found for '+clientName+' in '+period+'.');return;}
  // Stage current state so we can restore (loadInvoiceForCapture mutates the form)
  var savedActive=document.querySelector('.page.active')&&document.querySelector('.page.active').id;
  var invPage=document.getElementById('page-invoice');
  // Briefly activate invoice page off-screen to populate data
  invPage.style.position='fixed';invPage.style.left='-9999px';invPage.style.top='0';invPage.style.zIndex='-1';
  invPage.classList.add('active');
  try{
    var base64=await _captureInvoiceFor(ref,inv,period);
    var bin=atob(base64);
    var bytes=new Uint8Array(bin.length);
    for(var i=0;i<bin.length;i++)bytes[i]=bin.charCodeAt(i);
    var blob=new Blob([bytes],{type:'application/pdf'});
    var url=URL.createObjectURL(blob);
    _openPhiWindow(url);
    // Cleanup blob after a delay so the new tab can render
    setTimeout(function(){URL.revokeObjectURL(url);},10000);
  }catch(e){showAlert('Preview failed: '+e.message);console.error(e);}
  finally{
    invPage.classList.remove('active');
    invPage.style.position='';invPage.style.left='';invPage.style.top='';invPage.style.zIndex='';
    document.querySelectorAll('.page').forEach(function(el){el.classList.remove('active');});
    if(savedActive){var p=document.getElementById(savedActive);if(p)p.classList.add('active');}
  }
}

function _idKey(v){ return String(v==null?'':v).replace(/[^a-z0-9]/gi,'').toUpperCase(); }
// Every invoice bills the state rate. One that differs is held until the rate is fixed or the owner says
// it is right for that month (a rate change lands between billing and sending).
function _rateOkKey(period,rate){ return 'lhca_rate_ok_'+_periodNorm(period).replace('/','_')+'_'+rate.toFixed(2); }
function _rateIssue(v,period){
  var t=String(v==null?'':v).replace(/[$,\s]/g,''); if(t==='')return '';   // blank prints the Settings rate
  var n=/^\d*\.?\d+$|^\d+\.$/.test(t)?parseFloat(t):NaN;
  if(!(n>0))return 'The hourly rate “'+v+'” is not a valid amount.';
  if(Math.round(n*100)===Math.round(parseFloat(stateRate())*100)||_store.getItem(_rateOkKey(period,n)))return '';
  return 'The invoice bills $'+n.toFixed(2)+'/hr, but the rate in Settings is $'+stateRate()+'.';
}
function billingAcceptRate(period,rate){
  if(!isInvoiceAdmin())return;
  showConfirm('Is $'+rate+'/hr the right state rate for '+period+'?\n\nInvoices for '+period+' that bill $'+rate+' will no longer be held. The rate in Settings stays $'+stateRate()+'.',function(){
    _store.setItem(_rateOkKey(period,parseFloat(rate)),'1');
    logActivity('invoice','Rate $'+rate+'/hr accepted for '+period+' (Settings: $'+stateRate()+')');
    renderBillingPage();
  },{title:'Accept this rate?',okText:'It’s right',danger:false});
}
// Per-invoice validation — returns array of issue strings (empty = ready)
function validateInvoiceForSend(name,prof,inv,cwRec){
  var issues=[];
  if(!inv)return ['No invoice for this period — fill out the invoice first'];
  // Submitted/paid invoices are already done — no point flagging issues on them
  if(inv.status==='submitted'||inv.status==='paid')return [];
  var d=inv.data||{};
  if(inv._refused)issues.push('This invoice has changes the server refused. Open the client and save it to settle them first.');
  else if(inv._conflict)issues.push('Someone else changed this invoice. Open the client and choose which version to keep first.');
  if(!prof.medicaidId)issues.push('Missing Medicaid ID');
  // The PDF prints the ID saved on the invoice, so it has to be this client's.
  else if(_idKey(d.medicaidId)&&_idKey(d.medicaidId)!==_idKey(prof.medicaidId))
    issues.push('The invoice prints Medicaid ID '+d.medicaidId+', but the client’s file says '+prof.medicaidId+'. Correct whichever is wrong, then save.');
  if(d.billingPeriod&&inv.billingPeriod&&!_samePeriod(d.billingPeriod,inv.billingPeriod))
    issues.push('The invoice form says '+d.billingPeriod+' but it is filed under '+inv.billingPeriod+'. Open it and save it again.');
  var _rate=_rateIssue(d.hourlyRate,inv.billingPeriod); if(_rate)issues.push(_rate);
  if(!cwRec||!cwRec.agency)issues.push('Caseworker has no Agency set (Bill To will be empty)');
  if(!cwRec||!cwRec.email)issues.push('Caseworker has no email');
  if(!prof.worker&&!prof.caseworkerId)issues.push('No caseworker assigned');
  else if(!cwRec||!cwRec.name)
    issues.push('Assigned caseworker "'+(prof.worker||prof.caseworkerId)+'" no longer exists — reassign this client, or Send All will skip it silently.');
  // Total Time HH must be present
  if(!d.svcHH||String(d.svcHH).trim()===''){
    var hasTask=d.tasks&&d.tasks.svc&&d.tasks.svc.some(function(r){return r&&r.some(function(c){return c;});});
    if(!hasTask)issues.push('Total Time empty AND no tasks checked');
    else issues.push('Total Time hours blank');
  }
  // Sanity-check the billed time itself, not just its presence: a typo would otherwise print onto the
  // certified MSA-1904 and go to MDHHS as a claim.
  var _hm=function(hhKey,mmKey,label){
    var hh=String(d[hhKey]==null?'':d[hhKey]).trim(), mm=String(d[mmKey]==null?'':d[mmKey]).trim();
    if(hh===''&&mm==='')return;
    if(hh!==''&&!/^\d{1,3}$/.test(hh))issues.push(label+' hours is not a plain number ("'+hh+'")');
    if(mm!==''&&!/^\d{1,2}$/.test(mm))issues.push(label+' minutes is not a plain number ("'+mm+'")');
    if(/^\d{1,2}$/.test(mm)&&parseInt(mm,10)>59)issues.push(label+' minutes is '+mm+' — minutes must be 0-59');
    if(/^\d{1,3}$/.test(hh)&&parseInt(hh,10)>744)issues.push(label+' hours is '+hh+' — more than a full month');
  };
  _hm('svcHH','svcMM','Total Time'); _hm('cplxHH','cplxMM','Complex care time'); _hm('grandHH','grandMM','Billing-period total');
  _hm('p1HH','p1MM','Previous-page total');   // also printed on the certified form (see the vector renderer)
  // Cross-check against the authorization: billing more than MDHHS approved is the error that costs the
  // agency a recoupment, and nothing else in the app compares these two numbers.
  try{
    var a=inv.billingPeriod?authForPeriod(prof,inv.billingPeriod):(prof&&prof.authorization);
    // Compare what is CERTIFIED, 'Total Time for Billing Period' (service + complex care), not service alone.
    var _mins=function(hh,mm){ hh=String(hh==null?'':hh).trim();
      return /^\d{1,3}$/.test(hh) ? (parseInt(hh,10)*60+(parseInt(mm,10)||0)) : -1; };
    var _svc=_mins(d.svcHH,d.svcMM), _cplx=_mins(d.cplxHH,d.cplxMM), _grand=_mins(d.grandHH,d.grandMM);
    // The largest figure the form could carry: grandHH (in the hidden complex-care section) can be stale while
    // svcHH holds the real edited value, so check both.
    var billed=Math.max(_svc, _grand, (_svc>=0?_svc:0)+(_cplx>=0?_cplx:0));
    var _bh=Math.floor(billed/60), _bm=billed%60;
    if(a&&a.hours!=null&&String(a.hours).trim()!==''&&billed>=0){
      var appr=parseInt(a.hours,10)*60+(parseInt(a.minutes,10)||0);
      if(appr>0&&billed>appr)
        issues.push('Billed time ('+_bh+':'+_padMin(_bm)+') exceeds the authorized '+a.hours+':'+_padMin(a.minutes||0));
      // Complex care marked but no billing-period total typed: the form certifies svc + cplx across
      // two pages while grand is blank, so nothing downstream shows the real total.
      if(_cplx>0&&_grand<0)
        issues.push('Complex care is filled in but "Total Time for Billing Period" is blank — enter the combined total so the certified form and the authorization check agree.');
    }
  }catch(e){}
  // A CHAMPS client is billed to MDHHS. If their caseworker sits under a CARRIER org, this Medicaid claim
  // would be emailed to a private insurer. An unset org is 'unknown', not 'wrong', and is left alone.
  if(!isCarrierClient(prof) && cwRec && cwRec.org && cwRec.org!=='MDHHS'){
    issues.push('Caseworker '+(cwRec.name||'')+' is listed under '+cwRec.org+', not MDHHS — a Medicaid '+
      'invoice must not be emailed to a carrier. Fix the caseworker\'s Organization, or assign this client to an MDHHS caseworker.');
  }
  // No authorization at all means the over-bill cross-check never ran, so flag it. Not flagged when an
  // authorization exists but its hours didn't parse: issues block the send, and a failed OCR read
  // shouldn't stop billing a client who is authorised.
  if(!hasAuthorization(prof))
    issues.push('No DHS-1210 on file — nothing authorises this billing, and the hours could not be checked against anything.');
  else if(inv.billingPeriod&&!authForPeriod(prof,inv.billingPeriod))
    issues.push('No approval on file covers '+inv.billingPeriod+'. The one on file starts '+prof.authorization.effectiveDate+'.');
  // Signature: at least one must exist locally so the PDF auto-places it
  if(!getSigs().length)issues.push('Missing signature — PDF will export with no signature on it');
  return issues;
}

function previewMonthlyInvoices(){
  if(_billingPageOpen()){renderBillingPage(true);return;}
  var period=(document.getElementById('monthlyInvPeriod').value||'').trim();
  if(!period||period.length<7){showAlert('Enter a billing period in MM/YYYY format.');return;}
  // Force a fresh fetch before rendering so "No email on file" never shows against stale LS. Past 200ms,
  // show the real preview; on failure fall back to LS.
  var resultsEl=document.getElementById('monthlyInvResults');
  if(resultsEl)resultsEl.innerHTML='<div style="color:#5B5B5B;font-size:13px;text-align:center;padding:24px 0;">Refreshing caseworker + client data…</div>';
  var freshFetch=Promise.all([
    (typeof loadCaseworkersAPI==='function'?loadCaseworkersAPI():Promise.resolve()),
    (typeof loadProfilesAPI==='function'?loadProfilesAPI():Promise.resolve()),
  ]).catch(function(e){console.warn('Fresh fetch failed, using LS cache:',e);});
  freshFetch.then(function(){_previewMonthlyInvoicesRender(period);});
}
function _previewMonthlyInvoicesRender(period,target,invoicedOnly){
  target=target||document.getElementById('monthlyInvResults');
  var profiles=getClients();   // by key: namesakes are separate clients in the send
  var cws=getCaseworkers();
  // Group ALL active clients by worker name
  var groups={};
  Object.keys(profiles).sort(_byClientName).forEach(function(key){
    var prof=profiles[key], name=clientNameOf(key);
    if(!isInvoiceableStatus(prof))return;   // In Progress / Lost / Terminated are never invoiced
    if(isCarrierClient(prof))return;   // managed-care clients are billed by the carrier — never invoiced here
    // Skip clients whose service started AFTER this billing period
    if(!clientWasActiveInPeriod(prof,period))return;
    // Resolve the caseworker identity. Prefer caseworkerId; fall back to fuzzy name match.
    var rawWorker=(prof.worker||'').trim();
    var cwRec=cws.find(function(c){return c.id&&prof.caseworkerId&&String(c.id)===String(prof.caseworkerId);})||
              cws.find(function(c){return (c.name||'').trim().toLowerCase()===rawWorker.toLowerCase()&&rawWorker;})||
              {};
    // Group key: stable caseworker ID if known, else normalized name. Display name comes from the caseworker record so typo'd `prof.worker` strings still merge.
    var groupKey=cwRec.id?'cw:'+cwRec.id:(rawWorker?'nm:'+rawWorker.toLowerCase():'(No Worker Assigned)');
    var displayName=(cwRec.name||rawWorker||'(No Worker Assigned)').trim();
    var inv=_findInv(prof.invoices,period);
    if(invoicedOnly&&!inv)return;   // the Billing page lists those on its Generate tab
    if(!groups[groupKey])groups[groupKey]={clients:[],cwName:displayName,cwRec:cwRec,email:cwRec.email||''};
    var issues=validateInvoiceForSend(name,prof,inv,cwRec);
    groups[groupKey].clients.push({key:key,name:name,prof:prof,inv:inv,issues:issues});
  });
  var groupKeys=Object.keys(groups).sort(function(a,b){return (groups[a].cwName||'').localeCompare(groups[b].cwName||'');});
  if(!groupKeys.length){
    target.innerHTML='<div style="color:#5B5B5B;font-size:13px;text-align:center;padding:20px;">'+(invoicedOnly?'No invoices for '+esc(period)+' yet. Generate them on the Generate tab.':'No active clients found.')+'</div>';
    return;
  }
  // Pre-compute global "send all" eligibility
  var totalReady=0,totalIssues=0,totalSent=0,totalEmpty=0,totalCaseworkersSendable=0;
  groupKeys.forEach(function(gk){
    var g=groups[gk];if(!g.email)return;
    var ready=g.clients.filter(function(c){return c.inv && c.inv.status!=='submitted' && c.inv.status!=='paid' && (!c.issues||c.issues.length===0);}).length;
    var iss=g.clients.filter(function(c){return c.inv && c.inv.status!=='submitted' && c.inv.status!=='paid' && c.issues && c.issues.length;}).length;
    var sent=g.clients.filter(function(c){return c.inv && (c.inv.status==='submitted'||c.inv.status==='paid');}).length;
    var none=g.clients.filter(function(c){return !c.inv;}).length;
    totalReady+=ready;totalIssues+=iss;totalSent+=sent;totalEmpty+=none;
    if(ready>0)totalCaseworkersSendable++;
  });
  // Count eligible auto-gen clients (active, missing invoice for period, have prior invoice)
  var eligibleAutoGen=findClientsEligibleForAutoGen(period).length;
  var html='<div style="font-size:12px;color:#5B5B5B;margin-bottom:14px;display:flex;align-items:center;gap:14px;flex-wrap:wrap;">'+
    '<span><b>'+groupKeys.length+'</b> caseworker group'+(groupKeys.length!==1?'s':'')+' for billing period <b>'+esc(period)+'</b></span>'+
    '<span style="color:#166534;">✓ '+totalReady+' ready</span>'+
    (totalIssues?'<span style="color:#92400E;">⚠ '+totalIssues+' issues</span>':'')+
    (totalSent?'<span style="color:#55232C;">✓ '+totalSent+' already sent</span>':'')+
    (totalEmpty?'<span style="color:#888;">— '+totalEmpty+' missing</span>':'')+
    '<div style="margin-left:auto;display:flex;gap:8px;">'+
      (eligibleAutoGen>0?'<button class="btn btn-secondary btn-sm" onclick="autoGenerateMonthlyInvoices(\''+escJsAttr(period)+'\')" style="white-space:nowrap;" title="Copy each missing client\'s last invoice into '+esc(period)+' with day-shifted patterns">🔄 Auto-Generate '+eligibleAutoGen+'</button>':'')+
      (totalCaseworkersSendable>1?'<button class="btn btn-primary btn-sm" id="sendAllCwBtn" onclick="sendAllCaseworkerEmails(\''+escJsAttr(period)+'\')" style="white-space:nowrap;">Send All ('+totalCaseworkersSendable+' caseworkers)</button>':'')+
    '</div>'+
  '</div>';
  groupKeys.forEach(function(gk){
    var g=groups[gk];
    var wname=g.cwName||gk;
    var email=g.email||'';
    var hasInv=g.clients.filter(function(c){return c.inv;}).length;
    var missingInv=g.clients.length-hasInv;
    html+='<div class="cw-email-card">';
    html+='<div class="cw-email-hdr">';
    html+='<div style="width:34px;height:34px;border-radius:50%;background:#FDFDEF;color:#55232C;font-size:12px;font-weight:700;display:flex;align-items:center;justify-content:center;flex-shrink:0;">'+
      esc((wname.split(' ').map(function(w){return w[0]||'';}).slice(0,2).join('').toUpperCase()||'?'))+
    '</div>';
    html+='<div><div class="cw-email-name">'+esc(wname)+'</div>';
    if(email)html+='<div style="font-size:11px;color:#5B5B5B;">'+esc(email)+'</div>';
    html+='</div>';
    html+='<div style="flex:1;"></div>';
    if(missingInv>0)html+='<span style="font-size:11px;color:#92400E;font-weight:600;margin-right:8px;">'+missingInv+' missing invoice'+(missingInv>1?'s':'')+'</span>';
    if(email){
      var clientsJson=JSON.stringify(g.clients.map(function(c){return {key:c.key,name:c.name,medicaidId:c.prof.medicaidId||'',invStatus:c.inv?(c.inv.status||'draft'):'none',hasIssues:(c.issues||[]).length>0,issues:c.issues||[]};}));
      html+='<button class="btn btn-primary btn-sm" style="white-space:nowrap;" onclick=\'sendMonthlyEmail('+esc(JSON.stringify(email))+','+esc(JSON.stringify(wname))+','+esc(clientsJson)+','+esc(JSON.stringify(period))+')\'>Send Email</button>';
    } else {
      html+='<span style="font-size:11px;color:#B91C1C;font-style:italic;margin-right:8px;">No email on file</span>';
      html+='<button class="btn btn-secondary btn-sm" onclick="closeMonthlyInvModal();navCaseworkers()">Add Email</button>';
    }
    html+='</div>';
    html+='<div class="cw-client-list">';
    g.clients.forEach(function(c){
      var st=c.inv?(c.inv.status||'draft'):'none';
      var stColor=st==='paid'?'#166534':st==='submitted'?'#55232C':st==='none'?'#B91C1C':'#888';
      var stLabel=st==='none'?'No invoice':st.charAt(0).toUpperCase()+st.slice(1);
      var hasIssues=c.issues&&c.issues.length>0;
      var issueTitle=hasIssues?c.issues.join('\n• '):'';
      html+='<div class="cw-client-row" style="display:flex;align-items:center;gap:6px;">';
      // Warning indicator if validation issues
      if(hasIssues){
        html+='<span title="• '+esc(issueTitle)+'" style="color:#92400E;font-size:14px;cursor:help;flex-shrink:0;" aria-label="Has issues">⚠</span>';
      } else if(c.inv){
        html+='<span title="Looks complete" style="color:#166534;font-size:13px;flex-shrink:0;">✓</span>';
      } else {
        html+='<span style="display:inline-block;width:14px;flex-shrink:0;"></span>';
      }
      html+='<span style="flex:1;font-weight:500;color:#222222;">'+esc(c.name)+'</span>'+
        (c.prof.medicaidId?'<span style="color:#5B5B5B;font-size:11px;margin-right:6px;">ID: '+esc(c.prof.medicaidId)+'</span>':'');
      // Preview button (only if invoice exists)
      if(c.inv){
        html+='<button class="btn btn-secondary btn-sm" style="font-size:10px;padding:2px 8px;margin-right:6px;" onclick=\'previewClientInvoice('+esc(JSON.stringify(c.key))+','+esc(JSON.stringify(period))+')\'>Preview</button>';
      }
      html+='<span style="font-size:11px;font-weight:600;color:'+stColor+';min-width:80px;text-align:right;">'+esc(stLabel)+'</span>';
      html+='</div>';
      // Issues detail line below row when present
      if(hasIssues){
        html+='<div style="font-size:10px;color:#92400E;padding:2px 22px 4px;line-height:1.4;">'+
          c.issues.map(function(s){return '• '+esc(s);}).join('<br>')+'</div>';
      }
    });
    html+='</div>';
    html+='</div>';
  });
  target.innerHTML=html;
}
// ── MDHHS Billing page (owner only) ── Generate → Review → Send → Payments, on the same functions as
// the old Monthly Emails modal, so every send keeps its checks. No initializers: navBilling may run first.
var _billPeriod, _billTab, _billFetching, _billFetchedAt;
function _billingPageOpen(){var pg=document.getElementById('page-billing');return !!(pg&&pg.classList.contains('active'));}
function navBilling(){
  showPage('billing');bc([{l:'Billing'}]);document.getElementById('topbarActions').innerHTML='';
  if(!_billPeriod)_billPeriod=defaultGenInvPeriod();
  renderBillingPage(true);
}
function setBillingTab(t){_billTab=t;renderBillingPage();}
function setBillingPeriod(el){
  onMonthlyPeriodBlur(el);
  var v=(el.value||'').trim();
  if(!/^\d{2}\/\d{4}$/.test(v)){showAlert('Enter a billing period as MM/YYYY.');el.value=_billPeriod;return;}
  _billPeriod=v;renderBillingPage(true);
}
// Every active MDHHS client billed for the period, with its invoice and what (if anything) blocks it.
function _billingRows(period){
  // By store key: two clients with one name are two rows, billed apart.
  var profiles=getClients(), cws=getCaseworkers(), gen={};
  findClientsEligibleForAutoGen(period).forEach(function(e){gen[e.key]=e;});
  return Object.keys(profiles).sort(_byClientName).filter(function(n){
    var p=profiles[n];
    return isInvoiceableStatus(p)&&!isCarrierClient(p)&&clientWasActiveInPeriod(p,period);
  }).map(function(n){
    var p=profiles[n], inv=_findInv(p.invoices,period);
    var cw=_billingCaseworker(p,cws)||null, blocker='';
    if(!hasBillableAuthorization(p))blocker='No authorized hours';
    else if(!hasBillableAuthorization(p,period))blocker='Approval starts '+_effectivePeriod(p.authorization);
    else if(gen[n]&&gen[n].partialMonth)blocker='Starts mid-month';
    else if(!cw||!cw.email)blocker='No caseworker email';
    return {key:n,name:clientNameOf(n),prof:p,inv:inv,cw:cw,blocker:blocker,canGen:!inv&&!!gen[n]};
  });
}
function _billHours(inv){
  var d=(inv&&inv.data)||{}, hh=d.grandHH||d.svcHH||'', mm=d.grandHH?(d.grandMM||''):(d.svcMM||'');
  if(hh===''&&mm==='')return null;
  return (parseInt(hh,10)||0)+(parseInt(mm,10)||0)/60;
}
function _billAmount(inv){
  var h=_billHours(inv); if(h==null)return '—';
  var d=(inv&&inv.data)||{}, r=parseFloat(String(d.hourlyRate!=null&&String(d.hourlyRate).trim()!==''?d.hourlyRate:stateRate()).replace(/[^0-9.]/g,''));
  return isNaN(r)?'—':'$'+(h*r).toFixed(2).replace(/\B(?=(\d{3})+(?!\d))/g,',');
}
function _billHM(h){if(h==null)return '—';var t=Math.round(h*60);return Math.floor(t/60)+':'+String(t%60).padStart(2,'0');}
function _billBadge(st){st=st||'draft';return '<span class="inv-badge st-'+esc(st)+'">'+esc(st.charAt(0).toUpperCase()+st.slice(1))+'</span>';}
function _billNote(txt,tone){return '<span class="bill-note'+(tone?' bill-'+tone:'')+'">'+esc(txt)+'</span>';}
// Two clients can share a name, so money questions name the client by ID too.
function _billId(key){ var r=_recOf(key)||{}; return r.medicaidId?'Medicaid ID '+r.medicaidId:(r._dbId?'client no. '+r._dbId:'no Medicaid ID'); }
function _billClientCell(key){ return _billClientLink(key)+'<div class="page-subtitle" style="margin:0;font-size:11px;">'+esc(_billId(key))+'</div>'; }
function _billTable(head,rows,empty){
  if(!rows.length)return '<div class="bill-empty">'+esc(empty)+'</div>';
  return '<div class="client-table-wrap bill-table"><table class="client-table"><thead><tr>'+
    head.map(function(h){return '<th>'+esc(h)+'</th>';}).join('')+'</tr></thead><tbody>'+rows.join('')+'</tbody></table></div>';
}
// k: the client's key (or a name from older callers).
function _billClientLink(k){return '<a class="link-plain" href="'+buildClientUrl(k)+'">'+esc(_nameNow(k)||k)+'</a>';}
function billingOpenInvoice(n,period){
  var p=_recOf(n); if(!p){showToast('That client is no longer in the list.',3000);return;}
  var inv=p&&_findInv(p.invoices,period);
  _setActiveClient(p._key||n); navInvoice(inv?inv.data:undefined,period);
}
function billingGenerateOne(n){
  var k=_clientRef(n);
  var e=findClientsEligibleForAutoGen(_billPeriod).filter(function(x){return x.key===k;});
  if(!e.length){renderBillingPage();return;}
  _doAutoGenerateInvoices(e,_billPeriod);
}
// Sends whose outcome is unknown: the owner checks Outlook's Sent Items and settles each one here.
function _billSendChecks(){
  var out=[], p=getClients();
  Object.keys(p).forEach(function(n){
    ((p[n]&&p[n].invoices)||[]).forEach(function(inv){ if(invoiceSendNeedsCheck(inv))out.push({key:n,name:clientNameOf(n),inv:inv}); });
  });
  return out.sort(function(a,b){return String(a.inv.billingPeriod).localeCompare(String(b.inv.billingPeriod))||a.name.localeCompare(b.name);});
}
function _billSendChecksHtml(){
  var rows=_billSendChecks(); if(!rows.length)return '';
  return '<div class="bill-checks" role="region" aria-label="Sends to check">'+
    '<div class="bill-checks-title">⚠ '+rows.length+' invoice send'+(rows.length>1?'s':'')+' not confirmed</div>'+
    '<div class="bill-hint">The connection dropped while these were being emailed. Look in Outlook → Sent Items, then say what happened. They can’t be sent again until you do.</div>'+
    _billTable(['Client','Period','Sent to','',''],rows.map(function(x){
      var a='\''+escJsAttr(x.key)+'\',\''+escJsAttr(x.inv.billingPeriod)+'\'';
      return '<tr><td>'+_billClientCell(x.key)+'</td><td>'+esc(x.inv.billingPeriod)+'</td><td>'+esc(x.inv.sendRecipient||'—')+'</td>'+
        '<td>'+_billNote('Check Sent Items','warn')+'</td><td class="bill-actions">'+
        '<button class="btn btn-primary btn-sm" onclick="billingResolveSend('+a+',\'sent\')">It was sent</button>'+
        '<button class="btn btn-secondary btn-sm" onclick="billingResolveSend('+a+',\'not_sent\')">It wasn’t sent</button></td></tr>';
    }),'')+'</div>';
}
function billingResolveSend(n,period,resolution){
  var inv=_findInv((_recOf(n)||{}).invoices,period);
  if(!inv||!inv.dbId){renderBillingPage();return;}
  var who='\n\n'+_billId(n)+'\nSent to: '+(inv.sendRecipient||'—');
  n=_nameNow(n)||n;   // n arrives as the client's key; messages show the name
  var msg=resolution==='sent'
    ? 'Mark the '+period+' invoice for '+n+' as sent?'+who+'\n\nOnly do this if you found the email in Outlook’s Sent Items. It will be set to Submitted.'
    : 'Mark the '+period+' invoice for '+n+' as NOT sent?'+who+'\n\nOnly do this if the email is not in Outlook’s Sent Items. It stays Draft and can be sent again.';
  var seen=inv.rowVersion||'';   // the attempt this question is about; a later one is refused
  showConfirm(msg,async function(){
    var r=await apiRequest('POST','/invoices/'+encodeURIComponent(inv.dbId)+'/send-resolve',{resolution:resolution,expected_version:seen});
    if(r.stale)return;
    if(!r.ok){
      showAlert('Nothing changed: '+(r.conflict?'this send was already settled, or the invoice was sent again since. The latest is being loaded; check it before you answer again':(r.error||'the server did not answer'))+'.',{title:'Not saved',danger:true});
      if(r.conflict||r.status===428)_refreshBillingData().then(function(){if(_billingPageOpen())renderBillingPage();}).catch(function(){});
      return;
    }
    applyInvoiceSendRows([r.data]);
    showToast(resolution==='sent'?'✓ Marked as sent: '+n+' is Submitted':'✓ Marked as not sent: '+n+' can be sent again');
    if(_billingPageOpen())renderBillingPage();
  },{title:resolution==='sent'?'Mark as sent':'Mark as not sent',okText:resolution==='sent'?'Mark as sent':'Mark as not sent',danger:resolution!=='sent'});
}
function billingMarkPaid(n,period){setInvoiceStatus(n,period,'paid',null,function(){renderBillingPage();});}
function renderBillingPage(fresh){
  var body=document.getElementById('billingBody'); if(!body)return;
  if(!isInvoiceAdmin()){body.innerHTML='<div class="home-title">Billing</div><div class="bill-empty">Only the account owner can use billing.</div>';return;}
  // One refresh at a time; the router re-runs this as each roster finishes loading.
  if(fresh&&!_billFetching&&typeof spToken!=='undefined'&&spToken&&Date.now()-(_billFetchedAt||0)>20000){
    _billFetching=true;
    Promise.all([loadProfilesAPI(),loadCaseworkersAPI()]).catch(function(){}).then(function(){
      _billFetching=false;_billFetchedAt=Date.now();if(_billingPageOpen())renderBillingPage();
    });
  }
  if(!_billTab)_billTab='generate';
  var period=_billPeriod||defaultGenInvPeriod(), rows=_billingRows(period);
  var missing=rows.filter(function(r){return !r.inv;}), drafts=rows.filter(function(r){return r.inv&&(r.inv.status||'draft')==='draft';});
  var sent=rows.filter(function(r){return r.inv&&(r.inv.status==='submitted'||r.inv.status==='paid');});
  function card(tab,n,label,sub,tone){
    return '<button type="button" class="dash-big'+(n>0&&tone?' dash-'+tone:'')+'" onclick="setBillingTab(\''+tab+'\')">'+
      '<span class="dash-l">'+esc(label)+'</span><span class="dash-n">'+n+'</span><span class="dash-s">'+esc(sub)+'</span></button>';
  }
  var html='<div class="bill-head"><div><div class="home-title">MDHHS Billing</div>'+
      '<div class="page-subtitle">Month-end invoicing · managed-care clients are billed by their carrier and never appear here.</div></div>'+
      '<label class="bill-period">Billing period <input id="billPeriodInput" value="'+esc(period)+'" maxlength="7" placeholder="MM/YYYY" '+
      'oninput="onMonthlyPeriodInput(this)" onchange="setBillingPeriod(this)" onkeydown="if(event.key===\'Enter\')this.blur()"></label></div>'+
    '<div class="dash-cards">'+
      card('generate',rows.length,'Clients to bill','Active MDHHS in '+period)+
      card('generate',missing.length,'Missing invoices','Not generated yet','warn')+
      card('review',drafts.length,'Drafts to review','Check, then send')+
      card('payments',sent.length,'Sent','Submitted or paid')+
    '</div>'+_billSendChecksHtml()+
    '<div class="tk-tabs" role="tablist" aria-label="Billing steps">'+
      [['generate','Generate'],['review','Review'],['send','Send'],['payments','Payments']].map(function(t){
        return '<button type="button" role="tab" class="tk-tab'+(_billTab===t[0]?' active':'')+'" aria-selected="'+(_billTab===t[0])+'" onclick="setBillingTab(\''+t[0]+'\')">'+t[1]+'</button>';
      }).join('')+'</div><div id="billTabBody"></div>';
  body.innerHTML=html;
  var tb=document.getElementById('billTabBody');
  if(_billTab==='generate'){
    var nGen=rows.filter(function(r){return r.canGen&&r.blocker!=='Starts mid-month';}).length;
    tb.innerHTML='<div class="bill-bar"><span class="bill-hint">Drafts are built from each client’s authorization. Clients with no authorized hours can’t be generated; fix them on their Authorization tab.</span>'+
        (nGen?'<button class="btn btn-primary btn-sm" onclick="autoGenerateMonthlyInvoices(\''+escJsAttr(period)+'\')">Generate '+nGen+' draft'+(nGen>1?'s':'')+'</button>':'')+'</div>'+
      _billTable(['Client','Authorized / month','Caseworker','Prerequisites','Invoice'],rows.map(function(r){
        var a=authForPeriod(r.prof,period)||{}, auth=(a.hours||a.minutes)?(a.hours||0)+':'+String(a.minutes||0).padStart(2,'0'):'—';
        var act=r.inv?'<button class="btn btn-secondary btn-sm" onclick="billingOpenInvoice(\''+escJsAttr(r.key)+'\',\''+escJsAttr(period)+'\')">Open</button> '+_billBadge(r.inv.status)
          :r.canGen?'<button class="btn btn-primary btn-sm" onclick="billingGenerateOne(\''+escJsAttr(r.key)+'\')">Generate</button>'
          :'<button class="btn btn-secondary btn-sm" onclick="billingOpenInvoice(\''+escJsAttr(r.key)+'\',\''+escJsAttr(period)+'\')">Create manually</button>';
        return '<tr><td>'+_billClientLink(r.key)+'</td><td>'+esc(auth)+'</td><td>'+esc(r.cw?r.cw.name:'—')+'</td><td>'+
          (r.blocker?_billNote(r.blocker,'warn'):_billNote('Ready','ok'))+'</td><td>'+act+'</td></tr>';
      }),'No active MDHHS clients were in service during '+period+'.');
  } else if(_billTab==='review'){
    var odd={}; drafts.forEach(function(r){var v=(r.inv.data||{}).hourlyRate; if(/^The invoice bills/.test(_rateIssue(v,period))){var k=parseFloat(String(v).replace(/[$,\s]/g,'')).toFixed(2);odd[k]=(odd[k]||0)+1;}});
    tb.innerHTML=Object.keys(odd).map(function(k){
      return '<div class="bill-bar"><span class="bill-hint">⚠ '+odd[k]+' draft'+(odd[k]>1?'s bill':' bills')+' $'+k+'/hr; Settings says $'+esc(stateRate())+'.</span>'+
        '<button class="btn btn-secondary btn-sm" onclick="billingAcceptRate(\''+escJsAttr(period)+'\',\''+k+'\')">$'+k+' is right for '+esc(period)+'</button></div>';
    }).join('')+_billTable(['Client','Caseworker','Hours','Amount','Problems',''],drafts.map(function(r){
      var iss=validateInvoiceForSend(r.name,r.prof,r.inv,r.cw||{});
      return '<tr><td>'+_billClientLink(r.key)+'</td><td>'+esc(r.cw?r.cw.name:'—')+'</td><td>'+_billHM(_billHours(r.inv))+'</td><td>'+_billAmount(r.inv)+'</td><td>'+
        (iss.length?iss.map(function(s){return '<div class="bill-issue">'+esc(s)+'</div>';}).join(''):_billNote('Ready to send','ok'))+'</td><td class="bill-actions">'+
        '<button class="btn btn-secondary btn-sm" onclick="previewClientInvoice(\''+escJsAttr(r.key)+'\',\''+escJsAttr(period)+'\')">Preview</button>'+
        '<button class="btn btn-secondary btn-sm" onclick="billingOpenInvoice(\''+escJsAttr(r.key)+'\',\''+escJsAttr(period)+'\')">Edit</button></td></tr>';
    }),'No drafts for '+period+'. Generate them on the Generate tab.');
  } else if(_billTab==='send'){
    tb.innerHTML='<div class="bill-bar"><span class="bill-hint">One email per caseworker with all their clients’ invoices attached. Right before sending, each client is checked again against the latest data.</span></div><div id="billSendGroups"></div>';
    _previewMonthlyInvoicesRender(period,document.getElementById('billSendGroups'),true);
  } else {
    var all=[];
    var _all=getClients();
    Object.keys(_all).forEach(function(n){
      var p=_all[n]; if(isCarrierClient(p))return;
      (p.invoices||[]).forEach(function(i){
        if(i&&(i.status==='submitted'||(i.status==='paid'&&_samePeriod(i.billingPeriod,period))))all.push({key:n,name:clientNameOf(n),inv:i});
      });
    });
    all.sort(function(a,b){return (a.inv.status===b.inv.status?0:a.inv.status==='submitted'?-1:1)||String(b.inv.billingPeriod).localeCompare(String(a.inv.billingPeriod))||a.name.localeCompare(b.name);});
    tb.innerHTML='<div class="bill-bar"><span class="bill-hint">Every invoice still waiting for payment (any month), plus those paid for '+esc(period)+'.</span></div>'+
      _billTable(['Client','Period','Amount','Status',''],all.map(function(x){
        return '<tr><td>'+_billClientCell(x.key)+'</td><td>'+esc(x.inv.billingPeriod)+'</td><td>'+_billAmount(x.inv)+'</td><td>'+_billBadge(x.inv.status)+'</td><td class="bill-actions">'+
          '<button class="btn btn-secondary btn-sm" onclick="previewClientInvoice(\''+escJsAttr(x.key)+'\',\''+escJsAttr(x.inv.billingPeriod)+'\')">View</button>'+
          (x.inv.status==='submitted'?'<button class="btn btn-primary btn-sm" onclick="billingMarkPaid(\''+escJsAttr(x.key)+'\',\''+escJsAttr(x.inv.billingPeriod)+'\')">Mark paid</button>':'')+'</td></tr>';
      }),'Nothing is waiting for payment.');
  }
}
// Monthly Emails period input: accepts shorthand (0526, 052026, 5/26, etc.)
function onMonthlyPeriodInput(el){
  // Allow auto-format as user types digits
  var raw=el.value.replace(/\D/g,'');
  if(raw.length<=2){el.value=raw;return;}
  var formatted=raw.slice(0,2)+'/'+raw.slice(2,6);
  el.value=formatted;
}
function onMonthlyPeriodBlur(el){
  var v=el.value.trim();
  // Already in correct MM/YYYY form
  if(/^\d{2}\/\d{4}$/.test(v))return;
  var raw=v.replace(/\D/g,'');
  var mm,yyyy;
  if(raw.length===4){
    // MMYY → MM/YYYY (assume 20YY for YY<50, else 19YY)
    mm=raw.slice(0,2);
    var yy=raw.slice(2);
    yyyy=parseInt(yy)<50?'20'+yy:'19'+yy;
  } else if(raw.length===6){
    // MMYYYY
    mm=raw.slice(0,2);yyyy=raw.slice(2,6);
  } else if(raw.length===5){
    // MYYYY (single-digit month) — not strictly valid but try
    mm='0'+raw.slice(0,1);yyyy=raw.slice(1,5);
  } else if(raw.length===3){
    // MYY (single-digit month, 2-digit year)
    mm='0'+raw.slice(0,1);
    var yy3=raw.slice(1);
    yyyy=parseInt(yy3)<50?'20'+yy3:'19'+yy3;
  }
  if(mm&&yyyy){el.value=mm+'/'+yyyy;}
}

function defaultGenInvPeriod(){
  // Default to the previous month — user typically generates last month's invoices
  var d=new Date();d.setDate(1);d.setMonth(d.getMonth()-1);
  return String(d.getMonth()+1).padStart(2,'0')+'/'+d.getFullYear();
}
// Lists the active clients missing an invoice for a period, with a jump to each client or straight to
// its new invoice.
function showMissingInvoicesModal(period){
  var existing=document.getElementById('missingInvModal');if(existing)existing.remove();
  var profiles=getClients();   // by key
  var missing=Object.keys(profiles).filter(function(name){
    var st=profiles[name].clientStatus||'active';
    if(st!=='active')return false;
    if(!clientDueForInvoice(profiles[name],period))return false; // #10: respect the service start date
    return !((profiles[name].invoices)||[]).some(function(i){return i&&_samePeriod(i.billingPeriod,period);});
  }).sort(_byClientName);
  var ov=document.createElement('div');
  ov.id='missingInvModal';ov.className='modal-overlay open';
  var rows=missing.map(function(key){
    var prof=profiles[key], name=clientNameOf(key)||'';
    return '<div style="display:flex;align-items:center;justify-content:space-between;gap:12px;padding:8px 0;border-bottom:1px solid var(--border);">'+
      '<a href="'+buildClientUrl(key)+'" class="link-plain" style="font-size:13px;font-weight:600;" onclick="closeMissingInvModal()">'+esc(name)+(prof.medicaidId?' <span style="font-weight:400;color:var(--text-muted);font-size:11px;">'+esc(prof.medicaidId)+'</span>':'')+'</a>'+
      '<button class="btn btn-primary btn-sm" style="font-size:11px;padding:4px 10px;white-space:nowrap;" onclick="_setActiveClient(_recOf(\''+escJsAttr(key)+'\')?\''+escJsAttr(key)+'\':null);closeMissingInvModal();navInvoice(null,\''+escJsAttr(period)+'\')">+ Invoice</button>'+
    '</div>';
  }).join('');
  ov.innerHTML='<div class="modal-box" style="max-width:520px;">'+
    '<h3>Missing invoices for '+esc(period)+'</h3>'+
    (missing.length?
      '<div style="font-size:11px;color:var(--text-muted);margin:4px 0 12px;">'+missing.length+' active client'+(missing.length>1?'s':'')+'</div>'+
      '<div style="max-height:340px;overflow-y:auto;">'+rows+'</div>':
      '<div style="font-size:13px;color:var(--text-muted);padding:16px 0;">✓ All active clients have an invoice for this period.</div>'
    )+
    '<div class="modal-row" style="display:flex;gap:8px;justify-content:space-between;margin-top:16px;">'+
      (missing.length?'<button class="btn btn-secondary" onclick="closeMissingInvModal();openGenerateInvoicesModal();">Generate for all →</button>':'<span></span>')+
      '<button class="btn btn-secondary" onclick="closeMissingInvModal()">Close</button>'+
    '</div>'+
  '</div>';
  document.body.appendChild(ov);
}
function closeMissingInvModal(){var m=document.getElementById('missingInvModal');if(m)m.remove();}

function openGenerateInvoicesModal(){
  if(!isInvoiceAdmin()){showAlert('Only the account owner can generate invoices.');return;}
  var existing=document.getElementById('genInvModal');if(existing)existing.remove();
  var ov=document.createElement('div');
  ov.id='genInvModal';ov.className='modal-overlay open';
  ov.innerHTML='<div class="modal-box" style="max-width:480px;">'+
    '<h3>Generate Invoices</h3>'+
    '<label style="display:block;font-size:11px;color:#5B5B5B;font-weight:600;text-transform:uppercase;letter-spacing:.4px;margin-top:12px;margin-bottom:4px;" for="genInvPeriod">Billing Period</label>'+
    '<input id="genInvPeriod" type="text" placeholder="MM/YYYY" maxlength="7" '+
      'style="padding:8px 10px;border:1px solid #C8C8C8;border-radius:5px;font-size:14px;width:140px;outline:none;" '+
      'oninput="onMonthlyPeriodInput(this)" onblur="onMonthlyPeriodBlur(this);refreshGenInvCount();" '+
      'onkeydown="if(event.key===\'Enter\'){onMonthlyPeriodBlur(this);refreshGenInvCount();doGenerateInvoices();}">'+
    '<div style="font-size:11px;color:#5B5B5B;margin-top:6px;">e.g. <b>04/2026</b>, <b>0426</b>, or <b>042026</b></div>'+
    '<div id="genInvCount" style="margin-top:14px;font-size:13px;color:#5B5B5B;min-height:18px;"></div>'+
    '<div class="modal-row" style="display:flex;gap:8px;justify-content:flex-end;margin-top:16px;">'+
      '<button class="btn btn-secondary" onclick="closeGenInvModal()">Cancel</button>'+
      '<button id="genInvDoBtn" class="btn btn-primary" onclick="doGenerateInvoices()">Generate</button>'+
    '</div>'+
  '</div>';
  document.body.appendChild(ov);
  var inp=document.getElementById('genInvPeriod');
  inp.value=defaultGenInvPeriod();
  refreshGenInvCount();
  setTimeout(function(){inp.focus();inp.select();},50);
}
function closeGenInvModal(){var m=document.getElementById('genInvModal');if(m)m.remove();}
function refreshGenInvCount(){
  var inp=document.getElementById('genInvPeriod');var lbl=document.getElementById('genInvCount');var btn=document.getElementById('genInvDoBtn');
  if(!inp||!lbl||!btn)return;
  var period=(inp.value||'').trim();
  if(!/^\d{2}\/\d{4}$/.test(period)){lbl.textContent='';btn.disabled=true;btn.textContent='Generate';return;}
  var eligible=findClientsEligibleForAutoGen(period);
  if(!eligible.length){lbl.innerHTML='<span style="color:#92400E;">No clients need invoices for '+period+' (already generated, or no prior invoice to copy).</span>';btn.disabled=true;btn.textContent='Generate';}
  else{lbl.innerHTML='<b>'+eligible.length+'</b> client'+(eligible.length>1?'s':'')+' will get a new draft invoice for <b>'+period+'</b>.';btn.disabled=false;btn.textContent='Generate '+eligible.length;}
}
function doGenerateInvoices(){
  var inp=document.getElementById('genInvPeriod');if(!inp)return;
  onMonthlyPeriodBlur(inp);
  var period=(inp.value||'').trim();
  if(!/^\d{2}\/\d{4}$/.test(period)){showAlert('Enter a valid billing period (MM/YYYY).');return;}
  var eligible=findClientsEligibleForAutoGen(period);
  if(!eligible.length){refreshGenInvCount();return;}
  closeGenInvModal();
  _doAutoGenerateInvoices(eligible,period);
}
// ── Persistent undo for auto-generated invoices ──────────────────
// Kept in localStorage: each batch records the created invoice IDs plus a data snapshot (to detect
// manual edits). Batches expire after 24 hours.
var AUTOGEN_UNDO_TTL_MS=24*60*60*1000;
function _getAutoGenUndoStack(){
  try{
    var arr=JSON.parse(_store.getItem('lhca_autogen_undo')||'[]');
    if(!Array.isArray(arr))return [];
    var now=Date.now();
    arr=arr.filter(function(b){return b&&b.when&&(now-b.when)<AUTOGEN_UNDO_TTL_MS;});
    return arr;
  }catch(e){return [];}
}
function _setAutoGenUndoStack(arr){
  try{_store.setItem('lhca_autogen_undo',JSON.stringify(arr||[]));}catch(e){}
}
function _pushAutoGenUndoBatch(batch){
  var arr=_getAutoGenUndoStack();arr.push(batch);_setAutoGenUndoStack(arr);renderUndoBanner();
}
// Per-batch eligibility — must still be pristine draft, otherwise refuse
// The client an undo record was made for: by id, then key; older records hold only the name.
function _undoClient(rec){
  if(rec.clientId!=null){ var k=_clientKeyById(rec.clientId); return k?getClients()[k]:null; }
  if(rec.clientKey) return _recOf(rec.clientKey);
  return _recOf(rec.clientName);
}
function _autoGenBatchStatus(batch){
  var ok=0,sent=0,edited=0,missing=0;
  (batch.invoices||[]).forEach(function(rec){
    var prof=_undoClient(rec);if(!prof||!prof.invoices){missing++;return;}
    // Match by billing period (survives the DB round-trip, which drops the client-side
    // 'id' in favour of 'dbId'); fall back to the original id before the first reload.
    var inv=prof.invoices.find(function(i){return (batch.period&&i.billingPeriod===batch.period)||i.id===rec.invoiceId;});
    if(!inv){missing++;return;}
    if(inv.status&&inv.status!=='draft'){sent++;return;}
    // Compare data hash with snapshot — if user edited the invoice, refuse undo
    if((rec.dataHash&&rec.dataHash!==_quickInvoiceHash(inv.data))||(inv.invoiceNote||'')){edited++;return;}
    ok++;
  });
  return {ok:ok,sent:sent,edited:edited,missing:missing};
}
function _quickInvoiceHash(data){
  if(!data)return '';
  // EVERY editable field, not just the likely ones: undo is irreversible, so anything the owner can
  // change must count as a change or undo deletes their corrections.
  var s=[data.svcHH||'',data.svcMM||'',data.cplxHH||'',data.cplxMM||'',
         data.p1HH||'',data.p1MM||'',data.grandHH||'',data.grandMM||'',
         data.hourlyRate||'',data.dateSubmitted||'',data.sigDate1||'',data.sigDate2||'',
         data.billTo||'',data.worker||'',data.medicaidId||'',data.clientName||'',
         data.hasComplex?'1':'0',data.sigId||'',
         JSON.stringify((data.tasks&&data.tasks.svc)||[]),
         JSON.stringify((data.tasks&&data.tasks.cplx)||[])].join('|');
  // Fast 32-bit hash
  var h=0;for(var i=0;i<s.length;i++){h=((h<<5)-h+s.charCodeAt(i))|0;}
  return String(h);
}
function undoAutoGenBatch(batchId){
  var arr=_getAutoGenUndoStack();
  var idx=arr.findIndex(function(b){return b.id===batchId;});
  if(idx<0){showAlert('That undo entry has expired or already been used.');renderUndoBanner();return;}
  var batch=arr[idx];
  var status=_autoGenBatchStatus(batch);
  if(status.ok===0){
    showAlert('Cannot undo — none of the invoices are still in their original draft state. They may have been sent, edited, or deleted.');
    return;
  }
  var warnExtras='';
  if(status.sent)warnExtras+='\n• '+status.sent+' already sent (will skip)';
  if(status.edited)warnExtras+='\n• '+status.edited+' edited since generation (will skip)';
  if(status.missing)warnExtras+='\n• '+status.missing+' already removed (will skip)';
  showConfirm(
    'Remove '+status.ok+' auto-generated invoice'+(status.ok!==1?'s':'')+' for '+batch.period+'?'+
    (warnExtras?'\n\nNote — the following will not be undone:'+warnExtras:''),
    function(){
      // Collect the invoices still eligible to remove (pristine draft, unedited, present).
      var targets=[]; // {clientName, dbId, billingPeriod, invoiceId}
      batch.invoices.forEach(function(rec){
        var prof=_undoClient(rec);if(!prof||!prof.invoices)return;
        var inv=prof.invoices.find(function(iv){return (batch.period&&iv.billingPeriod===batch.period)||iv.id===rec.invoiceId;});
        if(!inv)return;
        if(inv.status&&inv.status!=='draft')return;
        if((rec.dataHash&&rec.dataHash!==_quickInvoiceHash(inv.data))||(inv.invoiceNote||''))return;   // a note is someone's work too
        targets.push({clientName:rec.clientName,clientKey:prof._key,dbId:inv.dbId,version:inv.rowVersion,billingPeriod:inv.billingPeriod,invoiceId:inv.id});
      });
      if(!targets.length){renderUndoBanner();return;}
      // Delete server-side via deleteInvoiceAPI (syncNewInvoices never deletes, so a local splice resurrects
      // on reload). finalize() runs once every delete confirms; a failed one keeps its row, a Retry toast,
      // and the batch on the stack.
      var removed=0,settled=0,refused=[];
      var finalize=function(){
        if(settled<targets.length)return;
        var arr2=_getAutoGenUndoStack().filter(function(b){return b.id!==batchId;});
        _setAutoGenUndoStack(arr2);
        logActivity('invoice','Undid auto-generation: removed '+removed+' invoice'+(removed!==1?'s':'')+' for '+batch.period);
        showAlert((removed?'✓ ':'')+'Removed '+removed+' auto-generated invoice'+(removed!==1?'s':'')+' for '+batch.period+'.'+
          (refused.length?'\n\nKept, because they changed after this page loaded:\n• '+refused.join('\n• '):''),{title:refused.length?'Some invoices were kept':'Undo Complete'});
        if(typeof previewMonthlyInvoices==='function')previewMonthlyInvoices();
        updateStats();renderUndoBanner();
      };
      targets.forEach(function(t){
        deleteInvoiceAPI(t.dbId,t.clientName,t.billingPeriod,function(){
          var prof=_recOf(t.clientKey);
          if(prof&&prof.invoices){
            var j=t.dbId
              ? prof.invoices.findIndex(function(iv){return iv.dbId===t.dbId;})
              : prof.invoices.findIndex(function(iv){return !iv.dbId && iv.id===t.invoiceId;});
            if(j>=0){prof.invoices.splice(j,1);saveClients(getClients());}
          }
          removed++;settled++;renderUndoBanner();finalize();
        },t.version,function(){ refused.push(t.clientName); settled++; finalize(); });
      });
    },
    {title:'Undo Auto-Generation',okText:'Remove '+status.ok,danger:true}
  );
}
function dismissAutoGenUndoBatch(batchId){
  var arr=_getAutoGenUndoStack().filter(function(b){return b.id!==batchId;});
  _setAutoGenUndoStack(arr);renderUndoBanner();
}
function renderUndoBanner(){
  var host=document.getElementById('autogenUndoBanner');if(!host)return;
  var arr=_getAutoGenUndoStack();
  if(!arr.length){host.innerHTML='';host.style.display='none';return;}
  host.style.display='';
  host.innerHTML=arr.slice().reverse().map(function(b){
    var status=_autoGenBatchStatus(b);
    var minsAgo=Math.max(0,Math.floor((Date.now()-b.when)/60000));
    var ageLabel=minsAgo<60?(minsAgo+'m ago'):(Math.floor(minsAgo/60)+'h '+(minsAgo%60)+'m ago');
    var canUndo=status.ok>0;
    var tooltip=canUndo
      ?(status.ok+' still pristine'+(status.sent||status.edited?' — '+(status.sent?status.sent+' sent, ':'')+(status.edited?status.edited+' edited':'')+' will be skipped':''))
      :'Cannot undo — '+(status.sent?status.sent+' already sent':'')+(status.edited?(status.sent?', ':'')+status.edited+' edited':'');
    return '<div style="background:#fff8e6;border:1px solid #f0d18a;border-radius:6px;padding:10px 14px;margin-bottom:10px;display:flex;align-items:center;gap:10px;">'+
      '<span style="font-size:18px;">↩</span>'+
      '<div style="flex:1;font-size:13px;color:#5a4a1a;">'+
        '<b>'+(b.invoices||[]).length+' invoice'+((b.invoices||[]).length!==1?'s':'')+'</b> auto-generated for <b>'+esc(b.period)+'</b> · '+ageLabel+
        (canUndo?'':'<div style="font-size:11px;color:#8a6f1a;margin-top:2px;">'+esc(tooltip)+'</div>')+
      '</div>'+
      (canUndo?'<button class="btn btn-secondary btn-sm" title="'+esc(tooltip)+'" onclick="undoAutoGenBatch(\''+escJsAttr(b.id)+'\')">Undo</button>':'')+
      '<button class="btn btn-secondary btn-sm" onclick="dismissAutoGenUndoBatch(\''+escJsAttr(b.id)+'\')" title="Dismiss this undo entry">&times;</button>'+
    '</div>';
  }).join('');
}

// ── First invoice from a DHS-1210 authorization ────────────────────────────────
// The invoice's 15 service columns (order matters — it's the grid column order).
function _dhsSvcColNames(){
  return ['Bathing','Dressing','Eating','Grooming','Mobility','Toileting','Transferring','Housework',
    'Laundry','Travel Time for Laundry','Medication','Meal Preparation','Shopping','Travel Time for Shopping',
    'Hospital/Nursing Facility Stay'];
}
// Map a DHS-1210 task name to a service-column index (-1 if none). Exact match first, then the
// known DHS aliases, then a loose contains — so a task is never put in the WRONG column silently.
function _dhsMapTaskToCol(taskName){
  var cols=_dhsSvcColNames(); var t=String(taskName||'').toLowerCase().trim(); if(!t)return -1;
  for(var i=0;i<cols.length;i++){ if(cols[i].toLowerCase()===t)return i; }
  if(/travel.*laundry/.test(t))return cols.indexOf('Travel Time for Laundry');
  if(/travel.*shop/.test(t))return cols.indexOf('Travel Time for Shopping');
  if(/^shopping|shopping for (food|meds)/.test(t))return cols.indexOf('Shopping');
  for(var j=0;j<cols.length;j++){ var c=cols[j].toLowerCase(); if(c===t)continue; if(c.indexOf(t)>=0||t.indexOf(c)>=0)return j; }
  return -1;
}
// Turn a frequency phrase into the day indices to check across `days`. The form gives frequency,
// not calendar days — this is a reviewable starting pattern (the provider adjusts), not a claim.
function _dhsFreqToDays(freq, days){
  // Delegates to _dhsFreqSpec so there's ONE reader of the Number of Days column; a second, narrower
  // parser read "Twice per week" as one day a month.
  var spec=_dhsFreqSpec(freq), out=[], i;
  if(!spec)return [0];                        // unknown frequency → 1st day only, provider adjusts
  if(spec.per==='day'){ for(i=0;i<days;i++)out.push(i); return out; }
  if(spec.per==='week'){
    var n=Math.max(1,Math.min(7,spec.n));
    for(i=0;i<days;i++)if((i%7)<n)out.push(i);
    return out;
  }
  var m=Math.max(1,spec.n), step=Math.max(1,Math.floor(days/m));
  for(i=0;i<m&&i*step<days;i++)out.push(i*step);
  return out;
}
// "HH:MM" → minutes (e.g. "02:00" → 120). 0 if unparseable.
function _dhsHmToMin(s){ var m=String(s||'').match(/(\d+):(\d+)/); return m?(parseInt(m[1],10)*60+parseInt(m[2],10)):0; }
// Weekday (0=Sunday) of the 1st of month m, by Sakamoto's method: `new Date(...)` reads as UTC and
// lands a day early in zones behind UTC.
function _dhsFirstWeekday(y, m){
  if(!y||!m)return -1;
  var t=[0,3,2,5,0,3,5,1,4,6,2,4], yy=y;
  if(m<3)yy-=1;
  return (yy+Math.floor(yy/4)-Math.floor(yy/100)+Math.floor(yy/400)+t[m-1]+1)%7;
}
function _dhsPeriodSeed(period){ var p=String(period||'').split('/'); var mm=parseInt(p[0],10)||1, yy=parseInt(p[1],10)||2000; return yy*12+(mm-1); }
// Travel time is transport FOR another task, so it goes on the same days as that task. Everything else
// gets its own group, so two tasks never share identical days by default.
function _dhsTaskGroupKey(name){
  var n=String(name||'').toLowerCase().trim();
  if(/shop/.test(n))return 'shopping';        // "Shopping for Food/Meds" + "Travel For Shopping"
  if(/laundry/.test(n))return 'laundry';      // "Laundry" + "Travel Time for Laundry"
  return n;
}
// Days for one task, anchored to weekdays so the sheet reads like a real schedule (laundry Tuesdays,
// shopping Fridays). `variant` separates groups; returns exactly `count` distinct in-range indices.
function _dhsWeekdaySpread(count, days, firstWeekday, variant, seed){
  count=Math.max(0,Math.min(days,count|0)); if(count<=0)return [];
  if(count>=days){var all=[];for(var i=0;i<days;i++)all.push(i);return all;}
  var perWeek=count/(days/7);
  var anchorCount=Math.max(1,Math.min(7,Math.round(perWeek)));
  // Each group starts on a different weekday; within a group the anchors are spread across the week
  // (two-a-week lands ~3 days apart, not back to back).
  var start=(((variant*3)+(seed|0))%7+7)%7, anchors=[];
  for(var j=0;j<anchorCount;j++)anchors.push((start+Math.round(j*7/anchorCount))%7);
  var cand=[];
  for(var d=0;d<days;d++)if(anchors.indexOf((firstWeekday+d)%7)>=0)cand.push(d);
  var out=[];
  if(cand.length>=count){
    for(var k=0;k<count;k++){
      var pos=cand[count===1?Math.floor(cand.length/2):Math.round(k*(cand.length-1)/(count-1))];
      if(out.indexOf(pos)<0)out.push(pos);
    }
  } else out=cand.slice();
  // Top up (or trim) so the authorized number of days is always what lands on the form.
  for(var f=0;out.length<count&&f<days;f++){var c=(f+start)%days; if(out.indexOf(c)<0)out.push(c);}
  return out.slice(0,count).sort(function(a,b){return a-b;});
}
function _dhsSpreadDays(count, days, seed){
  count=Math.max(0,Math.min(days, count|0)); if(count<=0)return [];
  if(count>=days){ var all=[]; for(var i=0;i<days;i++)all.push(i); return all; }
  var offset=(((seed|0)%days)+days)%days, used={}, out=[];
  for(var k=0;k<count;k++){
    var pos=(Math.round(k*days/count)+offset)%days;
    while(used[pos])pos=(pos+1)%days;   // resolve a rare post-rotation collision
    used[pos]=1; out.push(pos);
  }
  return out.sort(function(a,b){return a-b;});
}
// What the "Number of Days" column authorizes. MDHHS fills the day grid from this, not monthly time ÷
// daily time (owner, 2026-09-01), so it's read first; the times are only a fallback.
function _dhsFreqSpec(freq){
  var f=String(freq||'').toLowerCase().trim();
  if(/7 days? per week|daily|every day/.test(f))return {per:'day'};
  var wk=f.match(/(\d+)\s*(?:days?|times?)\s*(?:per|a)\s*week/);
  if(wk)return {per:'week',n:Math.max(1,Math.min(7,parseInt(wk[1],10)||1))};
  if(/\btwice\b[^.]*week/.test(f))return {per:'week',n:2};
  if(/(?:three\s*times|\bthrice\b)[^.]*week/.test(f))return {per:'week',n:3};
  if(/four\s*times[^.]*week/.test(f))return {per:'week',n:4};
  if(/\bonce\b[^.]*week|\bweekly\b/.test(f))return {per:'week',n:1};
  var mo=f.match(/(\d+)\s*(?:days?|times?)\s*(?:per|a)\s*month/);
  if(mo)return {per:'month',n:Math.max(1,parseInt(mo[1],10)||1)};
  if(/\btwice\b[^.]*month/.test(f))return {per:'month',n:2};
  if(/(?:three\s*times|\bthrice\b)[^.]*month/.test(f))return {per:'month',n:3};
  if(/four\s*times[^.]*month/.test(f))return {per:'month',n:4};
  if(/\bonce\b[^.]*month|\bmonthly\b/.test(f))return {per:'month',n:1};
  return null;
}
// The weekdays a group is scheduled on: n distinct weekdays, spread across the week, starting on a
// weekday that differs per task group and walks forward one per month.
function _dhsAnchors(n, variant, seed){
  var start=(((variant*3)+(seed|0))%7+7)%7, a=[];
  for(var j=0;j<Math.max(1,Math.min(7,n));j++)a.push((start+Math.round(j*7/Math.max(1,n)))%7);
  return a;
}
function _dhsTaskDays(task, days, seed, variant, firstWeekday){
  var freq=String((task&&task.freq)||'').toLowerCase();
  if(/7 days? per week|daily|every day/.test(freq)){ var all=[]; for(var i=0;i<days;i++)all.push(i); return all; }
  var pd=_dhsHmToMin(task&&task.perDay), pm=_dhsHmToMin(task&&task.perMonth);
  // FLOOR so days×Time/Day never EXCEEDS the authorized Time/Month (never document more than
  // authorized); at least 1 day for any task that has a frequency at all.
  var spec=_dhsFreqSpec(task&&task.freq), i;
  if(spec&&spec.per==='day'){var all2=[];for(i=0;i<days;i++)all2.push(i);return all2;}
  if(spec&&firstWeekday!=null&&firstWeekday>=0){
    if(spec.per==='week'){
      // N days a week means EVERY occurrence of N weekdays in this month — so a 31-day month
      // yields the 9 or 10 visits it actually contains, not a figure divided down from the times.
      var anch=_dhsAnchors(spec.n, variant|0, seed), wk=[];
      for(i=0;i<days;i++)if(anch.indexOf((firstWeekday+i)%7)>=0)wk.push(i);
      return wk;
    }
    return _dhsWeekdaySpread(spec.n, days, firstWeekday, variant|0, seed);   // N times a month
  }
  // Frequency unreadable: fall back to the authorized time, floored so the grid cannot certify
  // more service than the monthly total allows.
  var count=(pd>0&&pm>0)?Math.max(1,Math.floor(pm/pd)):_dhsFreqToDays(task&&task.freq, days).length;
  if(firstWeekday==null||firstWeekday<0)return _dhsSpreadDays(count, days, seed+(variant|0));
  return _dhsWeekdaySpread(count, days, firstWeekday, variant|0, seed);
}
// Minutes are printed as the ".MM" half of "HH.MM" on the certified form, so a bare "5" reads as
// 50 minutes: "20 hours 5 minutes" printed "20.5" — 45 minutes of over-billed time. Always 2 digits.
function _padMin(v){ v=(v==null?'':String(v)).trim(); return /^\d$/.test(v)?('0'+v):v; }
// Parse a stored date into {y,m,d} WITHOUT a Date object: `new Date('2026-07-21')` is UTC midnight, so
// behind UTC .getDate() is a day early, certifying a day of service that never happened.
function _ymd(v){
  var t=String(v||'').trim(); if(!t)return null;
  var m=t.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);          // YYYY-MM-DD (what the app stores)
  if(m)return {y:+m[1],m:+m[2],d:+m[3]};
  m=t.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/);             // MM/DD/YYYY (legacy / OCR)
  if(m)return {y:+m[3],m:+m[1],d:+m[2]};
  return null;
}
function _dhsBuildFirstInvoice(res, prof, period){
  var pp=String(period||'').split('/'); if(pp.length!==2||pp[1].length!==4)return null;
  var days=daysIn(pp[0],pp[1]); var cols=_dhsSvcColNames();
  var grid=[]; for(var d=0;d<days;d++){ var row=[]; for(var c=0;c<cols.length;c++)row.push(false); grid.push(row); }
  var unmapped=[]; var seed=_dhsPeriodSeed(period);
  // Weekday of the 1st, so each task can be anchored to real weekdays. Computed from the period
  // arithmetically (no Date parsing — see _ymd for why that matters here).
  var _fw=_dhsFirstWeekday(parseInt(pp[1],10), parseInt(pp[0],10));
  // One variant per task GROUP, in the order the form lists them, so distinct tasks never share a
  // day pattern while a task and its travel time still do.
  var _groups=[]; (res.tasks||[]).forEach(function(t){
    var g=_dhsTaskGroupKey(t.task); if(_groups.indexOf(g)<0)_groups.push(g);
  });
  // The day grid certifies service on each marked day, so mark nothing before a mid-month start. Done here
  // so the manual and auto-generate paths both get it.
  var _firstDay=1;
  try{
    var _sd=_ymd(prof&&prof.startDate);
    if(_sd && _sd.y===parseInt(pp[1],10) && _sd.m===parseInt(pp[0],10))
      _firstDay=Math.max(1,_sd.d);
  }catch(e){}
  (res.tasks||[]).forEach(function(t){
    var col=_dhsMapTaskToCol(t.task);
    if(col<0){ unmapped.push(t.task); return; }
    _dhsTaskDays(t, days, seed, _groups.indexOf(_dhsTaskGroupKey(t.task)), _fw).forEach(function(di){
      if(di>=(_firstDay-1)&&di<days)grid[di][col]=true;   // never before the first day of service
    });
  });
  var hours=res.hours!=null?String(res.hours):'', mins=res.minutes!=null?_padMin(res.minutes):'';
  var rate=stateRate();  // invoices always bill the flat state rate ($27), not the form's printed rate
  // Freeze Bill To, like the rate and the caseworker name: an invoice states who was billed, it is
  // not recomputed later. see DECISIONS.md#invoice-immutability
  var _cwBill=_clientCaseworker(prof||{})||{};
  var billTo=_cwBill.agency||_cwBill.county||'';
  var T=today();
  return {
    data:{
      clientName:(prof&&prof.clientName)||'', medicaidId:(prof&&prof.medicaidId)||'', worker:(prof&&prof.worker)||'',
      billingPeriod:period, hourlyRate:rate, billTo:billTo,
      svcHH:hours, svcMM:mins, cplxHH:'', cplxMM:'', p1HH:'', p1MM:'', grandHH:hours, grandMM:mins,
      dateSubmitted:T, sigDate1:T, sigDate2:T, hasComplex:false, tasks:{svc:grid, cplx:[]}
    },
    unmapped:unmapped
  };
}

// Prorate a monthly authorization for a partial first month: authorized minutes × (days served ÷
// days in month), rounded to the nearest minute. Returns {hours, minutes, daysServed, daysInMonth}.
function _proratedFirstMonth(a, effectiveDate){
  var eff=String(effectiveDate||'').split('/');
  if(eff.length!==3)return null;
  var mm=parseInt(eff[0],10), dd=parseInt(eff[1],10), yyyy=parseInt(eff[2],10);
  if(!mm||!dd||!yyyy)return null;
  var inMonth=daysIn(String(mm).padStart(2,'0'),String(yyyy));
  // dd comes from OCR, so '02/31/2026' is realistic. Without the upper bound `served` goes
  // negative and the dialog offered to "Prorate to -2:-26"; dd===inMonth+1 offered 0:00.
  if(dd<=1||dd>inMonth)return null;           // started on the 1st (or an impossible day) — don't prorate
  var served=inMonth-dd+1;
  var totalMin=(parseInt(a.hours,10)||0)*60+(parseInt(a.minutes,10)||0);
  // Nearest minute, not ceiling: the billed number must be exactly the time authorized for the days
  // served — rounding up would bill time the agency did not earn (owner's rule, 2026-09-01).
  var proMin=Math.round(totalMin*served/inMonth);
  if(proMin<=0)return null;                   // never offer a certified invoice with no billed time
  return { hours:Math.floor(proMin/60), minutes:proMin%60, daysServed:served, daysInMonth:inMonth, day:dd };
}
// Create a first invoice (Draft) for the active client from their DHS-1210 authorization.
function createFirstInvoiceFromAuth(){
  if(!activeProfileName)return;
  var ref=_curRef(), p=getClients(), prof=curClient();
  if(!prof||!hasAuthorization(prof)){ showAlert('No DHS-1210 authorization on file for this client.'); return; }
  // Approved hours are the billed amount — without them the invoice would certify a blank Total Time.
  if(!hasBillableAuthorization(prof)){ showAlert('This authorization has no approved HOURS on file, so an invoice built from it would have a blank Total Time.\n\nAdd the approved hours on the Authorization tab (or re-import the DHS-1210), then generate.'); return; }
  var a=prof.authorization;
  var period=_effectivePeriod(a);
  if(!period){ showAlert('The authorization has no valid effective date, so the billing period can’t be set. Add one on the Authorization tab first.'); return; }
  if((prof.invoices||[]).some(function(i){return i&&_samePeriod(i.billingPeriod,period);})){ showAlert('An invoice for '+period+' already exists for this client.'); return; }
  // A mid-month start can be billed either way, so ASK; billing the full month silently over-bills MDHHS
  // when service didn't cover it.
  var _pro=_proratedFirstMonth(a, a.effectiveDate);
  if(_pro){
    var _full=a.hours+':'+_padMin(a.minutes||0);
    var _part=_pro.hours+':'+_padMin(_pro.minutes);
    showConfirm(
      activeProfileName+'’s service starts on day '+_pro.day+' of '+period+', so this first month is partial.\n\n'+
      'How should it be billed?\n\n'+
      '• Full month — the whole authorized '+_full+' (correct when MDHHS pays the monthly amount regardless of start day)\n'+
      '• Prorate — '+_part+', for the '+_pro.daysServed+' of '+_pro.daysInMonth+' days actually served\n\n'+
      'Either way the invoice is created as a Draft you can edit before sending.',
      function(){ _createFirstInvoice(p,prof,a,period,null,ref); },
      { title:'Partial first month', okText:'Bill full month', danger:false,
        extraText:'Prorate to '+_part, onExtra:function(){ _createFirstInvoice(p,prof,a,period,_pro,ref); } }
    );
    return;
  }
  _createFirstInvoice(p,prof,a,period,null,ref);
}
// `pro` is null for a full month, or the _proratedFirstMonth result to bill only the days served.
// ref: the client's key, held across the proration prompt; the record is re-read after it.
function _createFirstInvoice(store,prof,a,period,pro,ref){
  if(ref){
    prof=_recOf(ref);
    if(!prof){ showAlert('That client is no longer in the list, so no invoice was created.'); return; }
    if((prof.invoices||[]).some(function(i){return i&&_samePeriod(i.billingPeriod,period);})){ showAlert('An invoice for '+period+' already exists for this client.'); return; }
  }
  var _nm=ref?_nameNow(ref):activeProfileName;
  var built=_dhsBuildFirstInvoice({hours:(pro?pro.hours:a.hours), minutes:(pro?pro.minutes:a.minutes),
                                   rate:a.rate, tasks:a.tasks||[]}, prof, period);
  if(!built){ showAlert('Could not build the invoice from this authorization.'); return; }
  var inv={ id:'dhs_'+Date.now()+'_'+Math.random().toString(36).slice(2,7), billingPeriod:period,
    savedAt:new Date().toLocaleString(), status:'draft', invoiceNote:'', data:built.data };
  if(!prof.invoices)prof.invoices=[];
  prof.invoices.unshift(inv);
  saveClients(getClients());   // prof is the stored record itself
  var _saved=saveProfileSP(_nm, prof);
  if(typeof logActivity==='function')logActivity('invoice','First invoice created from DHS-1210 for '+_nm+' ('+period+')');
  var msg='✓ Draft invoice created for '+period+' from the authorization.'+
    (pro?('\n\nPRORATED to '+pro.hours+':'+_padMin(pro.minutes)+' for the '+pro.daysServed+' of '+pro.daysInMonth+' days served.'):'')+
    '\n\nIt is a Draft — review the day grid (the checked days are a starting pattern from each task’s frequency) before sending.';
  if(built.unmapped.length)msg+='\n\n⚠ These tasks didn’t match a service column and were left OFF — add them manually: '+built.unmapped.join(', ');
  Promise.resolve(_saved).then(function(){ showAlert(msg,{title:'First Invoice Created'}); },function(e){
    showAlert('The '+period+' draft for '+_nm+' is NOT saved on the server: '+((e&&e.message)||'no answer')+'\n\nIt is on this screen only. Keep the page open and press Retry on the red notice.',{title:'Invoice not saved',danger:true});
  });
  if(!ref||_isCurClient(ref)){
    if(typeof renderAuthPane==='function')renderAuthPane(false);
    if(typeof switchTab==='function')switchTab('history');
  }
}

// True when the service start falls INSIDE the billing period (a partial first month).
function _startsInsidePeriod(prof,period){
  try{
    var sd=String((prof&&prof.startDate)||'').trim(); if(!sd)return false;
    var pp=String(period||'').split('/'); if(pp.length!==2)return false;
    var pm=parseInt(pp[0],10), py=parseInt(pp[1],10); if(!pm||!py)return false;
    // _ymd, not new Date(): 'YYYY-MM-DD' parses as UTC midnight — the PREVIOUS day in any timezone
    // behind UTC, which once shifted a service start date back a day.
    var d=_ymd(sd); if(!d)return false;
    return (d.y===py) && (d.m===pm) && (d.d>1);
  }catch(e){ return false; }
}
function findClientsEligibleForAutoGen(period){
  var profiles=getClients();var out=[];   // by key: entries carry key (who) and name (shown)
  Object.keys(profiles).forEach(function(name){
    var p=profiles[name];
    if(!isInvoiceableStatus(p))return;   // In Progress / Lost / Terminated are never invoiced
    if(isCarrierClient(p))return;     // managed-care clients are billed by the carrier — never auto-generate
    if(!clientWasActiveInPeriod(p,period))return;
    if(!hasBillableAuthorization(p,period))return;   // need HOURS approved for THIS month — never a blank total or a later approval
    var hasCurrent=(p.invoices||[]).some(function(i){return i&&_samePeriod(i.billingPeriod,period);});
    if(hasCurrent)return;
    // Service STARTS inside this period → partial month → the owner must choose full-month or
    // prorate. Never make that call automatically in either direction.
    if(_startsInsidePeriod(p,period)){ out.push({key:name,name:clientNameOf(name),partialMonth:true}); return; }
    // Most recent prior invoice (if any) — kept only as a fallback signal; the grid is built fresh
    // from the authorization, not copied from it.
    var prior=(p.invoices||[]).slice().sort(function(a,b){return new Date(b.savedAt||0)-new Date(a.savedAt||0);})[0];
    out.push({key:name,name:clientNameOf(name),prevInv:prior});
  });
  return out;
}

// Bulk auto-generate: confirm, then create new draft invoices for all eligible clients
function autoGenerateMonthlyInvoices(period){
  var eligible=findClientsEligibleForAutoGen(period);
  if(!eligible.length){
    showAlert('No clients need auto-generation. Either everyone active already has an invoice for '+period+', or the active clients don’t have a DHS authorization with approved hours to build from (skipped when no hours were read, or when the approval on file starts after '+period+' — fix it on the Authorization tab).',{title:'Nothing to Generate'});
    return;
  }
  var names=eligible.map(function(e){return '• '+e.name;}).join('\n');
  // Say it here, where a wrong rate would be stamped onto real invoices, not only in Settings.
  var rateNote=stateRateIsDefault()
    ? '⚠ No state rate has been saved on this device, so these will bill at the built-in default $'+
      STATE_RATE_DEFAULT+'/hr. Confirm it in Settings if MDHHS has changed the rate.\n\n'
    : 'They will bill at $'+stateRate()+'/hr, the rate in Settings.\n\n';
  showConfirm(
    'Auto-generate '+eligible.length+' invoice'+(eligible.length>1?'s':'')+' for '+period+'?\n\n'+
    names+'\n\n'+rateNote+
    'For each client WITH a DHS authorization, this builds the grid from the authorized tasks:\n'+
    '• Daily tasks (7 days/week) checked every day of the month\n'+
    '• Weekly/monthly tasks get their authorized count, spread out and varied so each month differs\n'+
    '• Only authorized tasks are checked (others stay empty)\n'+
    '(Clients without an authorization fall back to copying last month.)\n'+
    '• Sets Date Submitted to today\n\n'+
    'All generated invoices are marked Draft — review before sending.',
    function(){_doAutoGenerateInvoices(eligible,period);},
    {title:'Auto-Generate Invoices',okText:'Generate '+eligible.length}
  );
}
function _doAutoGenerateInvoices(eligible,period){
  if(!isInvoiceAdmin()){showAlert('Only the account owner can generate invoices.');return;}
  var profiles=getClients();   // by key
  var _k=function(e){ return e.key||_clientRef(e.name); };
  var generated=0,skipped=0,unmappedBy={},partialMonth=[];
  var undoBatch={id:'b_'+Date.now()+'_'+Math.random().toString(36).slice(2,8),period:period,when:Date.now(),invoices:[]};
  // Re-check eligibility against the roster as it is NOW: the dialog can sit open for minutes while a
  // reload or another device adds this period's invoice, and generating a second one re-sends the client.
  var alreadyHas=[];
  eligible=eligible.filter(function(e){
    var p2=profiles[_k(e)];
    if(p2&&(p2.invoices||[]).some(function(i){return i&&_samePeriod(i.billingPeriod,period);})){ alreadyHas.push(e.name); return false; }
    return true;
  });
  if(!eligible.length&&alreadyHas.length){
    showAlert('Nothing generated — '+(alreadyHas.length===1?'that client':'those clients')+' already had an invoice for '+period+
      ' by the time you confirmed:\n\n• '+alreadyHas.join('\n• '),{title:'Already Invoiced'});
    return;
  }
  eligible.forEach(function(e){
    // Partial first month: held back so the owner makes the full-month-or-prorate call on the
    // Authorization tab.
    if(e.partialMonth){ partialMonth.push(e.name); return; }
    var prof=profiles[_k(e)], a=authForPeriod(prof,period), newInv=null;
    var built=_authHasHours(a) ? _dhsBuildFirstInvoice({hours:a.hours,minutes:a.minutes,rate:a.rate,tasks:a.tasks||[]}, prof, period) : null;
    if(built) newInv={ billingPeriod:period, savedAt:new Date().toLocaleString(), status:'draft', invoiceNote:'', data:built.data };
    if(!newInv){skipped++;return;}
    // Surface tasks that matched no service column — parity with createFirstInvoiceFromAuth. Silently
    // dropping them yields a certified form with billed hours and an empty grid.
    if(built.unmapped&&built.unmapped.length)unmappedBy[e.name]=built.unmapped.slice();
    if(!newInv.id)newInv.id='auto_'+Date.now()+'_'+Math.random().toString(36).slice(2,9);
    if(!prof.invoices)prof.invoices=[];
    prof.invoices.unshift(newInv);
    undoBatch.invoices.push({clientName:e.name,clientKey:_k(e),clientId:prof._dbId||null,invoiceId:newInv.id,dataHash:_quickInvoiceHash(newInv.data)});
    generated++;
  });
  saveClients(profiles);
  var _batch=batchSaveWithSummary('Auto-generate', eligible.filter(function(e){return profiles[_k(e)];}).map(function(e){var k=_k(e);var th=function(){var r=_recOf(k);return r?saveProfileSP(_nameNow(k),r,true):Promise.resolve();};th._label=e.name;return th;}));
  if(undoBatch.invoices.length)_pushAutoGenUndoBatch(undoBatch);
  logActivity('invoice','Auto-generated '+generated+' invoice'+(generated!==1?'s':'')+' for '+period);
  var _unNames=Object.keys(unmappedBy);
  var _unMsg=_unNames.length?('\n\n⚠ Some tasks didn’t match a service column and were left OFF the grid — add them manually:\n'+
    _unNames.slice(0,10).map(function(n){return '• '+n+': '+unmappedBy[n].join(', ');}).join('\n')+
    (_unNames.length>10?('\n…and '+(_unNames.length-10)+' more client(s).'):'')):'';
  _batch.then(function(res){
  var _bad=(res&&res.failed||[]).filter(Boolean), _good=generated-_bad.length;
  showAlert(
    (_good>0||!_bad.length?'✓ ':'')+'Auto-generated '+_good+' invoice'+(_good!==1?'s':'')+' for '+period+(skipped>0?' ('+skipped+' skipped — missing data)':'')+'.\n\n'+
    (_bad.length?'⚠ NOT saved on the server, so only on this screen. Open each client and save again before closing the page:\n• '+_bad.join('\n• ')+'\n\n':'')+
    // Say who was dropped between the confirm and the write, rather than quietly generating fewer.
    (alreadyHas.length?('Skipped — an invoice for '+period+' already existed by the time you confirmed:\n• '+alreadyHas.join('\n• ')+'\n\n'):'')+
    (partialMonth.length?('⚠ NOT generated — service starts partway through '+period+', so these are a PARTIAL month and\nyou need to choose full-month or prorated:\n• '+partialMonth.join('\n• ')+
      '\n\nCreate each from the client’s Authorization tab, which asks. Auto-generating would have billed\nthe FULL authorized hours for a month that was only partly served.\n\n'):'')+
    'All new invoices are marked Draft. An Undo banner will stay on the Clients page for 24 hours — use it if you change your mind.'+_unMsg,
    {title:_bad.length?'Some invoices were not saved':'Auto-Generation Complete',danger:!!_bad.length}
  );
  });
  if(typeof previewMonthlyInvoices==='function')previewMonthlyInvoices();
  updateStats();
}

// Send to ALL caseworkers (one email per caseworker, sequentially) — for monthly batch day
async function sendAllCaseworkerEmails(period){
  if(!isInvoiceAdmin()){showAlert('Only the account owner can send monthly emails.');return;}
  if(!spToken){
    showConfirm('You need to sign in with your Microsoft account to send emails. Click Sign In to be redirected.',function(){signIn();},{title:'Sign In Required',okText:'Sign In',danger:false});
    return;
  }
  // Build the same groups previewMonthlyInvoices uses
  var profiles=getClients();var cws=getCaseworkers();   // by key
  var groups={};
  Object.keys(profiles).sort(_byClientName).forEach(function(key){
    var prof=profiles[key], name=clientNameOf(key);
    if(!isInvoiceableStatus(prof))return;   // In Progress / Lost / Terminated are never invoiced
    if(isCarrierClient(prof))return;   // managed-care clients are billed by the carrier — never invoiced here
    if(!clientWasActiveInPeriod(prof,period))return;
    var rawWorker=(prof.worker||'').trim();
    var cwRec=cws.find(function(c){return c.id&&prof.caseworkerId&&String(c.id)===String(prof.caseworkerId);})||
              cws.find(function(c){return (c.name||'').trim().toLowerCase()===rawWorker.toLowerCase()&&rawWorker;})||
              {};
    if(!cwRec.email)return; // skip groups with no email
    var groupKey=cwRec.id?'cw:'+cwRec.id:(rawWorker?'nm:'+rawWorker.toLowerCase():'(No Worker Assigned)');
    var displayName=(cwRec.name||rawWorker||'(No Worker Assigned)').trim();
    if(!groups[groupKey])groups[groupKey]={email:cwRec.email,cwName:displayName,clients:[]};
    var inv=_findInv(prof.invoices,period);
    var issues=validateInvoiceForSend(name,prof,inv,cwRec);
    groups[groupKey].clients.push({key:key,name:name,medicaidId:prof.medicaidId||'',invStatus:inv?(inv.status||'draft'):'none',hasIssues:issues.length>0,issues:issues});
  });
  // Determine which groups have anything sendable
  var sendable=[];
  Object.keys(groups).forEach(function(gk){
    var g=groups[gk];
    var ready=g.clients.filter(function(c){return c.invStatus==='draft' && !c.hasIssues;});
    if(ready.length)sendable.push({wname:g.cwName,group:g,readyCount:ready.length});
  });
  if(!sendable.length){
    showConfirm('No caseworkers have invoices ready to send for '+period+'. Use the per-caseworker Send Email button to see what\'s missing.',function(){},{title:'Nothing to Send',okText:'OK',danger:false});
    return;
  }
  var totalInvoices=sendable.reduce(function(s,x){return s+x.readyCount;},0);
  showConfirm(
    'Ready to send '+totalInvoices+' invoice'+(totalInvoices>1?'s':'')+' to '+sendable.length+' caseworker'+(sendable.length>1?'s':'')+' for billing period '+period+'.\n\n'+
    sendable.map(function(x){return '• '+x.wname+' — '+x.readyCount+' invoice'+(x.readyCount>1?'s':'');}).join('\n')+
    '\n\nThis will send the emails one after another. Continue?',
    async function(){
      var sentCount=0, failedWorkers=[], unsureWorkers=[], unrecorded=[];
      var BULK_THROTTLE_MS=3000; // 3-sec delay between caseworker sends — avoids burst-send pattern that trips spam filters
      for(var i=0;i<sendable.length;i++){
        var item=sendable[i];
        // CRITICAL: only send the READY clients. Bucket the same way sendMonthlyEmail does.
        var allClients=item.group.clients;
        var alreadySent=allClients.filter(function(c){return c.invStatus==='submitted'||c.invStatus==='paid';});
        var hasIssues=allClients.filter(function(c){return c.invStatus==='draft'&&c.hasIssues;});
        var missingInvoice=allClients.filter(function(c){return !c.invStatus||c.invStatus==='none';});
        var readyToSend=allClients.filter(function(c){return c.invStatus==='draft'&&!c.hasIssues;});
        if(!readyToSend.length)continue;
        try{
          // Await DIRECTLY so each caseworker's PDF capture finishes before the next worker starts.
          // (Earlier bug: sendMonthlyEmail did fire-and-forget, causing parallel page-invoice usage and PDFs going to wrong worker.)
          var _res=await _doMonthlyEmailSend(item.group.email,item.wname,period,readyToSend,alreadySent.length,hasIssues,missingInvoice);
          // Count a caseworker as SENT only when the send reported success, or the closing toast counts failures.
          // Unconfirmed is neither: that email may have gone out, so it must not be run again.
          if(_res&&_res.ok){ sentCount++; if(_res.recorded===false)unrecorded.push(item.wname); }
          else if(_res&&_res.uncertain)unsureWorkers.push(item.wname);
          else failedWorkers.push(item.wname);
          // Throttle between sends (skip after the last one)
          if(i<sendable.length-1){
            await new Promise(function(r){setTimeout(r,BULK_THROTTLE_MS);});
          }
        }catch(e){console.error('Send to '+item.wname+' failed:',e); unsureWorkers.push(item.wname);}   // may have failed after Outlook took it
      }
      showToast('✓ Sent batches to '+sentCount+' caseworker'+(sentCount===1?'':'s')+'.',5000);
      var _sum=[];
      if(failedWorkers.length)_sum.push('NOT sent. Their clients are still Draft; run Send All again, or send them one at a time:\n• '+failedWorkers.join('\n• '));
      if(unsureWorkers.length)_sum.push('NOT CONFIRMED. These emails may have gone out, so do not send them again yet. Check Outlook’s Sent Items, then settle each one on the Billing page:\n• '+unsureWorkers.join('\n• '));
      if(unrecorded.length)_sum.push('Emailed, but not recorded as Submitted. Do not send again; use Retry on the red notice:\n• '+unrecorded.join('\n• '));
      if(_sum.length)showAlert(_sum.join('\n\n'),{title:'Some batches need attention',danger:true});
      // Refresh preview
      previewMonthlyInvoices();
    },
    {title:'Send All Caseworker Emails',okText:'Send All',danger:false}
  );
}

async function sendMonthlyEmail(email,workerName,clients,period){
  if(!isInvoiceAdmin()){showAlert('Only the account owner can send monthly emails.');return;}
  if(!spToken){
    showConfirm('You need to sign in with your Microsoft account to send emails. Click Sign In to be redirected.',
      function(){signIn();},
      {title:'Sign In Required',okText:'Sign In',danger:false}
    );
    return;
  }
  // Buckets: alreadySent (submitted/paid), readyToSend (draft, no issues), hasIssues (draft with
  // validation issues), missingInvoice (none for this period).
  var alreadySent=[],readyToSend=[],hasIssues=[],missingInvoice=[];
  clients.forEach(function(c){
    if(!c.invStatus||c.invStatus==='none'){missingInvoice.push(c);return;}
    if(c.invStatus==='submitted'||c.invStatus==='paid'){alreadySent.push(c);return;}
    if(c.hasIssues){hasIssues.push(c);return;}
    readyToSend.push(c);
  });

  var allWithInvoice=readyToSend.concat(hasIssues);

  function sendReadyOnly(){
    return _doMonthlyEmailSend(email,workerName,period,readyToSend,alreadySent.length,hasIssues,missingInvoice);
  }

  // Case 1: nothing has an invoice for this period at all
  if(!allWithInvoice.length){
    if(alreadySent.length===clients.length){
      showConfirm('All '+alreadySent.length+' invoice'+(alreadySent.length>1?'s':'')+' for '+period+' have already been submitted to '+workerName+'.\n\nNo new invoices to send.',function(){},{title:'Already Sent',okText:'OK',danger:false});
      return;
    }
    showConfirm('No invoices exist for '+period+' yet. Fill out the invoices on each client page first.',function(){},{title:'Nothing to Send',okText:'OK',danger:false});
    return;
  }

  // Case 2: ALL invoices have issues — block. User must fix before sending.
  if(readyToSend.length===0&&hasIssues.length>0){
    var allProblemNames=hasIssues.map(function(c){return c.name+(c.issues&&c.issues.length?' ('+c.issues[0]+')':'');}).join('\n• ');
    showConfirm(
      'Cannot send — all '+hasIssues.length+' invoice'+(hasIssues.length>1?'s have':' has')+' validation issues that must be fixed first:\n\n• '+allProblemNames+'\n\nUse the Preview button on each client to see the specific issue, or open the client and fix the missing fields.',
      function(){},
      {title:'Cannot Send',okText:'OK',danger:false}
    );
    return;
  }

  // Case 3: SOME ready + SOME with issues — push through the ready ones; the others stay queued for follow-up
  if(hasIssues.length>0){
    var problemNames=hasIssues.map(function(c){return c.name+(c.issues&&c.issues.length?' ('+c.issues[0]+')':'');}).join('\n• ');
    var readyNames=readyToSend.map(function(c){return c.name;}).join('\n• ');
    var extraInfo='';
    if(alreadySent.length)extraInfo+='\n\nAlready submitted ('+alreadySent.length+' — will not re-send):\n• '+alreadySent.map(function(c){return c.name;}).join('\n• ');
    if(missingInvoice.length)extraInfo+='\n\nNo invoice yet ('+missingInvoice.length+'):\n• '+missingInvoice.map(function(c){return c.name;}).join('\n• ');
    showConfirm(
      readyToSend.length+' of '+allWithInvoice.length+' invoices are ready to send to '+workerName+'.\n\n'+
      'Will send ('+readyToSend.length+'):\n• '+readyNames+'\n\n'+
      'Skipping for issues ('+hasIssues.length+'):\n• '+problemNames+
      extraInfo+
      '\n\nSend the '+readyToSend.length+' ready one'+(readyToSend.length>1?'s':'')+' now?',
      sendReadyOnly,
      {title:'Send Ready Invoices?',okText:'Send '+readyToSend.length+' Now',danger:false}
    );
    return;
  }

  // Case 4: all ready, no issues — send straight through
  sendReadyOnly();
}

var _monthlyEmailSendInProgress=false;
async function _doMonthlyEmailSend(email,workerName,period,readyToSend,alreadySentCount,hasIssues,missingInvoice){
  if(_monthlyEmailSendInProgress){
    console.warn('Monthly email send already in progress — refusing to start a parallel send');
    showAlert('Another email send is already running. Please wait for it to finish before sending again.');
    return {ok:false,err:'concurrent_send_blocked'};
  }
  _monthlyEmailSendInProgress=true;
  try{
    return await _doMonthlyEmailSendInner(email,workerName,period,readyToSend,alreadySentCount,hasIssues,missingInvoice);
  } finally {
    _monthlyEmailSendInProgress=false;
  }
}
// Bumped each time a load from the server lands, so a send can tell a fresh read from a failed one.
var _profilesLoadOk=0, _cwLoadOk=0;
// True only when clients, caseworkers and supervisors (the CC) all came back fresh.
async function _refreshBillingData(){
  var p0=_profilesLoadOk, c0=_cwLoadOk, s0=_loadOk.supervisors;
  try{ await Promise.all([loadProfilesAPI(), loadCaseworkersAPI(), loadSupervisorsAPI()]); }catch(e){ return false; }
  return _profilesLoadOk>p0 && _cwLoadOk>c0 && _loadOk.supervisors>s0;
}
function _billingCaseworker(prof,cws){
  return _clientCaseworker(prof||{},cws);
}
// Why this client can no longer go in this email, or '' when it still can.
function _billingRecheck(prof,name,period,email,cws){
  if(!prof)return 'no longer in the client list';
  if(isCarrierClient(prof))return 'now a managed-care (carrier) client';
  if(!isInvoiceableStatus(prof))return 'no longer Active';
  if(!clientWasActiveInPeriod(prof,period))return 'not active in '+period;
  var inv=_findInv(prof.invoices,period);
  if(inv&&(inv.status==='submitted'||inv.status==='paid'))return 'already sent';
  if(inv&&(inv.sendState==='sending'||inv.sendState==='uncertain'))return 'its last send is unconfirmed; settle it on the Billing page first';
  // Billing reads only what the server holds (ENGINEERING-RULES.md #4). A copy edited on this device but
  // not saved could carry a caseworker or address the server never accepted.
  if(inv&&inv._conflict)return 'someone else changed its invoice; open the client and choose which version to keep';
  // No saved baseline or version means the server never confirmed this copy.
  var _dirtyInv=inv&&(!inv.dbId||!inv.rowVersion||!_invoiceSynced(inv));
  if(prof._unsaved===true||(prof._clientSynced!=null&&prof._clientSynced!==_clientSig(prof))||_dirtyInv)
    return 'has changes on this device that are not saved; open the client, save, then send';
  var cw=_billingCaseworker(prof,cws);
  if(cw&&cw._unsaved===true)return 'the caseworker has changes that are not saved';
  if(!cw||(cw.email||'').trim().toLowerCase()!==(email||'').trim().toLowerCase())return 'caseworker or caseworker email changed';
  var issues=inv?validateInvoiceForSend(name,prof,inv,cw):[];
  if(issues.length)return 'needs fixing: '+issues[0];
  return '';
}
async function _doMonthlyEmailSendInner(email,workerName,period,readyToSend,alreadySentCount,hasIssues,missingInvoice){
  // The preview can be minutes old. Re-read the server and re-check each client before anything goes out.
  if(!(await _refreshBillingData())){
    showAlert('Couldn’t load the latest clients and caseworkers from the server, so nothing was sent to '+workerName+
      '.\n\nCheck your connection and try again.',{title:'Nothing sent',danger:true});
    return {ok:false,err:'stale'};
  }
  // Each client by key (older callers: name). A namesake's invoice never goes in this email.
  var profiles=getClients(), _pk=function(c){ return c.key||_clientRef(c.name); };
  var _cwsNow=getCaseworkers();
  var _changed=[];
  var withInv=readyToSend.filter(function(c){
    var why=_billingRecheck(profiles[_pk(c)],c.name,period,email,_cwsNow);
    if(why){_changed.push(c.name+' ('+why+')');return false;}
    return true;
  });
  if(_changed.length){
    showAlert('These clients changed since the preview, so they were NOT included in '+workerName+'’s email:\n\n• '+
      _changed.join('\n• ')+'\n\nCheck the Billing page to see where they belong now.',
      {title:'Some clients were left out',danger:true});
  }
  if(!withInv.length)return {ok:false,err:'changed'};

  var po=document.getElementById('monthlyProgressOverlay');
  var pb=document.getElementById('monthlyProgressBar');
  var pl=document.getElementById('monthlyProgressLabel');
  var ps=document.getElementById('monthlyProgressSub');
  if(po)po.classList.add('open');
  if(ps)ps.textContent='Generating PDFs for '+withInv.length+' client'+(withInv.length>1?'s':'')+'…';

  // Save current invoice page state to restore later
  var savedPage=document.querySelector('.page.active');
  var savedActive=savedPage?savedPage.id:'page-home';
  var invPage=document.getElementById('page-invoice');
  // Make invoice page off-screen but renderable
  invPage.classList.add('active');
  invPage.style.position='fixed';invPage.style.left='-9999px';invPage.style.top='0';invPage.style.zIndex='-1';

  var attachments=[];
  var _skippedNoInvoice=[];
  var _pdfFailed=[];
  for(var i=0;i<withInv.length;i++){
    var c=withInv[i];
    if(pb)pb.style.width=Math.round(((i)/withInv.length)*100)+'%';
    if(pl)pl.textContent='Processing: '+c.name+' ('+(i+1)+' of '+withInv.length+')';
    var prof=profiles[_pk(c)]||{};
    var inv=_findInv(prof.invoices,period);
    if(!inv||!inv.data){
      // No invoice for this period any more (deleted, or its period was edited after the preview
      // was built). Substituting {} here produced a signed, certified, COMPLETELY BLANK MSA-1904.
      console.error('Send All: no invoice for '+c.name+' '+period+' — skipped');
      _skippedNoInvoice.push(c.name);
      continue;
    }
    try{
      var _pin=_sendPin(inv,prof);   // before the PDF, so a change made while it renders refuses the claim
      var base64=await _captureInvoiceFor(_pk(c),inv,period);
      var fname=c.name.replace(/[^a-z0-9]/gi,'_')+(_namesakes(_pk(c))?'_'+String(prof.medicaidId||_pk(c)).replace(/[^a-z0-9]/gi,''):'')+'_'+period.replace('/','_')+'.pdf';
      attachments.push({name:fname,base64:base64,clientName:c.name,clientKey:_pk(c),pin:_pin});
    }catch(e){console.error('PDF capture failed',e);_pdfFailed.push(c.name+' ('+(e&&e.message||'PDF failed')+')');}
  }

  invPage.classList.remove('active');
  invPage.style.position='';invPage.style.left='';invPage.style.top='';invPage.style.zIndex='';
  document.querySelectorAll('.page').forEach(function(el){el.classList.remove('active');});
  var restorePage=document.getElementById(savedActive);
  if(restorePage)restorePage.classList.add('active');

  if(pb)pb.style.width='100%';
  if(pl)pl.textContent='Sending email to '+workerName+'…';

  if(_pdfFailed.length){
    showAlert('These invoices could not be turned into a PDF, so they were NOT included in '+workerName+
      '’s email and are still Draft:\n\n• '+_pdfFailed.join('\n• '),{title:'Some invoices were left out',danger:true});
  }
  if(!attachments.length){
    if(po)po.classList.remove('open');
    if(_pdfFailed.length)return {ok:false,err:'no_pdfs'};
    showAlert(_skippedNoInvoice.length
      ? ('No invoice exists for '+period+' for:\n\n• '+_skippedNoInvoice.join('\n• ')+
         '\n\nNothing was sent to '+workerName+'. Create the invoices, then run Send All again.')
      : 'No PDFs could be generated. Please check the console for errors.');
    return {ok:false,err:_skippedNoInvoice.length?'no_invoice':'no_pdfs'};
  }
  // A skip must never be silent — the owner would otherwise believe these clients were billed.
  if(_skippedNoInvoice.length){
    showAlert('These clients have no invoice for '+period+', so they were NOT included in '+
      workerName+'’s email:\n\n• '+_skippedNoInvoice.join('\n• ')+
      '\n\nThey are still unbilled. Create the invoices and send them separately.',
      {title:'Some clients were skipped',danger:true});
  }

  var workerDisplay=workerName&&workerName!=='(No Worker Assigned)'?workerName:'Caseworker';
  // First name only for friendly subject/greeting
  var workerFirst=(workerDisplay.split(/\s+/)[0]||'').replace(/[^a-zA-Z\-']/g,'')||workerDisplay;
  // Period "05/2026" → "May 2026" for readability
  var _months=['January','February','March','April','May','June','July','August','September','October','November','December'];
  var _pParts=(period||'').split('/');
  var periodLabel=(_pParts.length===2 && parseInt(_pParts[0],10)>=1 && parseInt(_pParts[0],10)<=12)
    ? _months[parseInt(_pParts[0],10)-1]+' '+_pParts[1]
    : period;
  var isFollowUp=alreadySentCount>0;
  // Subject is exactly "INVOICE" (agency direction — caseworkers file/match on that word). The
  // month/year and the client list live in the email body, not the subject.
  var subj='INVOICE';
  // Two clients with one name are told apart the way their file names are: by Medicaid ID.
  var _list='<ul>'+attachments.map(function(a){return '<li>'+esc(a.clientKey?_formClientLabel(a.clientKey)||a.clientName:a.clientName)+'</li>';}).join('')+'</ul>';
  var multi=attachments.length>1;
  var _seed=(email||'')+'|'+(period||'');
  var _apprec=_apprecLine(_seed,multi);  // plural matches count: "these" (multi) / "this" (one)
  var body;
  if(isFollowUp){
    body='<p>Hi '+esc(workerFirst)+',</p>'+
      '<p>A quick follow-up to my earlier note — attached '+(multi?'are a few additional invoices':'is one additional invoice')+' for '+periodLabel+' that I wanted to be sure reached you, listed below. Please let me know if you have any questions.'+_apprec+'</p>'+
      _list+_emailSig();
  } else {
    // Opener rotated per caseworker so a batch doesn't read identically. It names the month it's SENT in
    // (August's invoice goes out in September); the billing period is stated in the same sentence.
    var _now=new Date();
    var _nowWord=['January','February','March','April','May','June','July','August','September',
      'October','November','December'][_now.getMonth()];
    var _inv=(multi?'are the ':'is the ')+periodLabel+' invoice'+(multi?'s':'')+
      ' for our shared client'+(multi?'s':'')+', listed below.';
    var _openers=[
      'Hope '+_nowWord+' is off to a good start. Attached '+_inv,
      'Now that '+_nowWord+' is underway, here '+_inv,
      'Attached '+_inv
    ];
    // "off to a good start" / "underway" only make sense early in the month; later on, use the
    // plain opener rather than commenting on a month that is half over.
    var _pick=(_now.getDate()<=10)?_emailSeed(_seed,_openers.length):(_openers.length-1);
    body='<p>Hi '+esc(workerFirst)+',</p>'+
      '<p>'+_openers[_pick]+' Please review at your convenience and let me know if anything needs to be adjusted.'+_apprec+'</p>'+
      _list+_emailSig();
  }

  // Resolve supervisor CC — caseworker → supervisor_id → supervisor.email
  var cwRec=_billingCaseworker(profiles[attachments[0].clientKey]||{},getCaseworkers())||{};
  var sups=getSupervisors();
  var sup=cwRec.supervisor_id?(sups[cwRec.supervisor_id]||null):null;
  var ccEmails=(sup && sup.email)?[sup.email]:[];

  // Reserve these invoices on the server before Outlook is asked to send. A second tab, a double click or
  // a crash can then never email them twice.
  var _nameById={}, _ids=attachments.map(function(a){
    if(a.pin.id)_nameById[a.pin.id]=a.clientName;
    return a.pin.id;
  });
  if(_ids.some(function(x){return !x;})){
    if(po)po.classList.remove('open');
    showAlert('Some of these invoices are not saved on the server yet, so nothing was sent to '+workerName+
      '.\n\nOpen each invoice, save it, then send again.',{title:'Nothing sent',danger:true});
    return {ok:false,err:'unsaved'};
  }
  var claim=await claimInvoiceSend(attachments.map(function(a){return a.pin;}),email,false,ccEmails[0]||'');
  if(!claim.ok){
    if(po)po.classList.remove('open');
    showAlert('Nothing was sent to '+workerName+'.\n\n'+claimRefusalText(claim,_nameById),{title:'Nothing sent',danger:true});
    return {ok:false,err:'claim'};
  }

  var result=await sendMailWithPDF(email,subj,body,attachments,function(done,total,label){
    if(pb)pb.style.width=Math.round((done/Math.max(total,1))*100)+'%';
    if(pl)pl.textContent=label||('Sending '+done+' of '+total+'…');
  },ccEmails);
  if(po)po.classList.remove('open');

  // HIPAA audit: log every PHI email send (success OR failure)
  logEmailSend({
    type:'mass',
    recipient:email,
    cc:ccEmails,
    caseworkerName:workerName||'(none)',
    billingPeriod:period,
    clientNames:attachments.map(function(a){return a.clientName;}),
    attachmentCount:attachments.length,
    success:!!result.ok,
    errorMsg:result.ok?null:(result.err||result.status||'unknown')
  });

  var _outcome=mailOutcome(result);
  var _names=attachments.map(function(a){return a.clientName;});
  var _rows=await recordSendOutcome(claim.attemptId,_outcome,result,_names,period,email);
  if(_outcome==='uncertain'){
    closeMonthlyInvModal();
    _alertSendUncertain(_names,period,workerDisplay);
    return {ok:false,uncertain:true};
  }
  if(result.ok){
    // The server marked them Submitted when it recorded the send; a lost recording is already flagged.
    if(_rows===null)_alertEmailedNotRecorded(_names,period,email);
    closeMonthlyInvModal();
    updateStats();
    var toastMsg='✓ '+attachments.length+(isFollowUp?' additional':'')+' invoice'+(attachments.length>1?'s':'')+' emailed to '+workerDisplay+(_rows===null?' — NOT recorded yet, see the red notice':' — status set to Submitted');
    if(hasIssues&&hasIssues.length){
      toastMsg+=' ('+hasIssues.length+' still need'+(hasIssues.length>1?'':'s')+' fixing)';
    }
    showToast(toastMsg,6000);
    // The batch caller reads this to decide sent-vs-failed, so both branches must return a result.
    return {ok:true,sent:attachments.length,recorded:_rows!==null};
  }else{
    var msg2='Email failed to send.';
    if(result.status===401)msg2='Authentication error (401) — please sign out and sign back in.';
    else if(result.status===403)msg2='Permission denied (403) — sign out, sign back in, and accept the Mail.Send permission when prompted.';
    else if(result.err)msg2='Error ('+(result.status||'?')+'):\n'+result.err.slice(0,300);
    showAlert(msg2);
    return {ok:false,status:result.status,err:result.err};
  }
}

// ✨ ASSISTANT: one AI chat that looks up clients, runs roster reports and assembles emails/forms. The
// backend model picks the TOOL; tools run here because they read localStorage and use the user's
// Microsoft token. Nothing is sent without the owner reviewing it in the compose modal.
var _asstMessages=[], _asstBusy=false, _asstOpen=false;
// One assistant confirmation at a time — see update_client for why.
var _asstConfirmPending=false;

// The non-PHI facts the model needs to sign emails + greet by time of day. Sent each turn.
function _asstContext(){
  var ag=getAgencyInfo()||{};
  var hr=(new Date()).getHours(), tod=hr<12?'morning':(hr<17?'afternoon':'evening');
  return { agency:{ agency_provider_name:ag.agency_provider_name, agency_name:ag.agency_name,
    agency_phone:ag.agency_phone, agency_fax:ag.agency_fax }, today:today(), time_of_day:tod };
}

// Parse a stored date ('YYYY-MM-DD' or 'M/D/YYYY') → {y,m} for start-date filters/aggregation.
function _asstParseDate(v){
  if(!v)return null; v=String(v).trim();
  // d = day of month (1 when the value carries no day, e.g. "2026-05"). before/after compare it, so
  // an intra-month range ("started after 05/15/2026") is answered correctly instead of by month only.
  var m=v.match(/^(\d{4})-(\d{1,2})(?:-(\d{1,2}))?/); if(m)return {y:+m[1],m:+m[2],d:+(m[3]||1)};
  m=v.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/); if(m)return {y:+m[3],m:+m[1],d:+m[2]};
  return null;
}
// Sortable YYYYMMDD number for a parsed date — one comparison for y/m/d.
function _asstDateNum(d){ return d?(d.y*10000+d.m*100+(d.d||1)):0; }
// Turn "May" / "5" / "2026-05" into a month number 1-12 (0 = couldn't tell).
function _asstMonthNum(s){
  s=String(s||'').trim().toLowerCase();
  var m=s.match(/(\d{4})-(\d{1,2})/); if(m)return +m[2];
  if(/^\d{1,2}$/.test(s))return +s;
  var names=['jan','feb','mar','apr','may','jun','jul','aug','sep','oct','nov','dec'];
  var i=names.indexOf(s.slice(0,3)); return i>=0?i+1:0;
}
// The assistant names clients by text. Two clients with one name are told apart by Medicaid ID, written
// "Jane Doe (Medicaid ID 1234)"; every client list the assistant gets uses that label for them.
function _asstLabel(k){ var n=clientNameOf(k)||''; if(!_namesakes(k))return n; return n+' (Medicaid ID '+((getClients()[k]||{}).medicaidId||'none')+')'; }
// Text → one client: {key,name,rec}, or {error} naming the candidates when it could be more than one.
// exact: whole name only (case ignored); otherwise every word must appear, and the first such name is
// taken, as before.
function _asstResolveClient(text,opts){
  opts=opts||{};
  var q=String(text||'').trim(), mid=null;
  var c=getClients(), keys=Object.keys(c).sort(_byClientName);
  var exactOf=function(t){ var l=t.toLowerCase(); return keys.filter(function(k){ return String(clientNameOf(k)||'').toLowerCase()===l; }); };
  var hits=exactOf(q);
  if(!hits.length){
    // "Name (Medicaid ID 1234)" or "Name (1234)": the label namesakes are given.
    var m=q.match(/^(.*?)\s*\((?:medicaid(?:\s*id)?[:\s#]*([A-Za-z0-9-]+)|(\d[\d-]*))\)\s*$/i);
    if(m){ q=m[1].trim(); mid=m[2]||m[3]; hits=exactOf(q); }
  }
  if(!hits.length&&!opts.exact){
    var toks=q.toLowerCase().split(/\s+/).filter(Boolean);
    var first=keys.find(function(k){ var h=String(clientNameOf(k)||'').toLowerCase(); return toks.length&&toks.every(function(t){return h.indexOf(t)>=0;}); });
    if(first) hits=keys.filter(function(k){ return clientNameOf(k)===clientNameOf(first); });
  }
  if(!hits.length) return {error:'No client named "'+q+'" was found.'};
  if(mid){
    hits=hits.filter(function(k){ return String((c[k]||{}).medicaidId||'').toLowerCase()===mid.toLowerCase(); });
    if(!hits.length) return {error:'No client "'+q+'" has Medicaid ID '+mid+'.'};
  }
  if(hits.length>1) return {error:'More than one client is named "'+clientNameOf(hits[0])+'": '+hits.map(_asstLabel).join('; ')+
    '. Ask the user which one, then use that label exactly as the client name.'};
  return {key:hits[0], name:clientNameOf(hits[0]), rec:c[hits[0]]};
}
// ── Tool: find_client ── resolve a client by (partial) name → full record + caregiver + caseworker.
function _asstFindClient(args){
  var q=((args&&args.name)||'').trim().toLowerCase();
  var toks=q.split(/\s+/).filter(Boolean);
  var profs=getClients(), cgs=getCaregivers(), cws=getCaseworkers();   // by key: namesakes too
  var out=[];
  Object.keys(profs).sort(_byClientName).forEach(function(key){
    var p=profs[key]; var hay=String(clientNameOf(key)||'').toLowerCase();
    if(toks.length && !toks.every(function(t){return hay.indexOf(t)>=0;})) return;
    var cg=(p.caregiverId&&cgs[p.caregiverId])?cgs[p.caregiverId]:null;
    var cw=_clientCaseworker(p,cws);
    // clientStatusLabel, not the raw value: 'inactive' is DISPLAYED as "In Progress", so the raw
    // string told the owner five mid-onboarding clients had been dropped.
    out.push({ client_name:_asstLabel(key), status:clientStatusLabel(p.clientStatus||'active'),
      county:p.county||'', address:p.street||p.address||'', city:p.city||'', state:p.state||'', zip:p.zip||'',
      phone:p.phone||'', email:p.clientEmail||p.cemail||'', dob:p.dob||'', medicaid_id:p.medicaidId||'',
      caregiver: cg?{name:cg.name||'',email:cg.email||'',phone:cg.phone||''}:null,
      caseworker: cw?{name:cw.name||'',email:cw.email||'',phone:cw.phone||''}:(p.worker?{name:p.worker,email:'',phone:''}:null) });
  });
  var capped=out.slice(0,8);
  return { matches:capped, count:out.length, truncated: out.length>capped.length };
}

// Flatten one client profile into a flat field map the query engine filters/groups over. This is the
// single place fields are exposed — add a line here and every query gets the new field for free.
function _asstClientFields(p, cgs, cws){
  var cg=(p.caregiverId&&cgs[p.caregiverId])?cgs[p.caregiverId]:null;
  var cwRec=p.caseworkerId?cws.find(function(c){return c.id===p.caseworkerId;}):null;
  var cwn=cwRec?cwRec.name:(p.worker||'');
  return {
    status:clientStatusLabel(p.clientStatus||'active'), county:(p.county||''), city:(p.city||''), state:(p.state||''),
    zip:(p.zip||''), address:(p.street||p.address||''), caregiver:(cg?cg.name:''), caseworker:(cwn||''),
    caregiver_email:(cg?(cg.email||''):''), caseworker_email:(cwRec?(cwRec.email||''):''),
    medicaid_id:(p.medicaidId||''), medicare:(p.medicare||''), dob:(p.dob||''),
    phone:(p.phone||p.homePhone||''), email:(p.clientEmail||p.cemail||''), start_date:(p.startDate||''),
    hourly_rate:(p.hourlyRate||''), live_in:(p.liveIn?'yes':'no'),
    program:(p.program==='carrier'?'carrier':'champs'), carrier:(p.carrier||'')
  };
}
function _asstFieldAlias(f){
  f=String(f||'').toLowerCase().replace(/\s+/g,'_');
  if(f==='medicaid'||f==='medicaid_number'||f==='medicaid_#')return 'medicaid_id';
  if(f==='worker'||f==='case_worker')return 'caseworker';
  if(f==='name')return 'client';
  return f;
}
// Apply one {field, op, value} filter to a flat field map. Deterministic — this is where accuracy comes from.
function _asstMatchFilter(fields, flt){
  if(!flt||!flt.field)return true;
  var field=_asstFieldAlias(flt.field);
  var op=String(flt.op||'eq').toLowerCase();
  var raw=(field in fields)?fields[field]:'';
  var s=String(raw==null?'':raw).toLowerCase().trim();
  var v=String(flt.value==null?'':flt.value).toLowerCase().trim();
  // The UI shows "In Progress" for a client STORED as 'inactive' (see the status dropdown), so a
  // filter typed as "in progress" matched nothing. Normalize both sides to the stored value.
  if(field==='status'){ var _st=function(x){ return /^in[\s-]?progress$/.test(x)?'inactive':x; }; s=_st(s); v=_st(v); }
  switch(op){
    case 'present': case 'has': case 'exists': return s!=='' && s!=='no';
    case 'missing': case 'empty': case 'none': return s==='' || s==='no';
    case 'eq': case 'is': case 'equals': return s===v;
    case 'ne': case 'not_eq': case 'not': return s!==v;
    case 'contains': case 'like': return v===''||s.indexOf(v)>=0;
    case 'in_month': case 'month': { var d=_asstParseDate(raw); return !!d && d.m===_asstMonthNum(flt.value); }
    case 'in_year': case 'year': { var d2=_asstParseDate(raw); return !!d2 && String(d2.y)===String(flt.value).replace(/\D/g,''); }
    case 'before': { var d3=_asstParseDate(raw), t3=_asstParseDate(flt.value); return !!d3&&!!t3 && _asstDateNum(d3)<_asstDateNum(t3); }
    case 'after': { var d4=_asstParseDate(raw), t4=_asstParseDate(flt.value); return !!d4&&!!t4 && _asstDateNum(d4)>_asstDateNum(t4); }
    case 'gt': return parseFloat(s)>parseFloat(v);
    case 'lt': return parseFloat(s)<parseFloat(v);
    default: return v===''?true:s.indexOf(v)>=0;
  }
}
function _asstGroupValue(fields, g){
  g=_asstFieldAlias(g);
  if(g==='start_month'||g==='month'){ var d=_asstParseDate(fields.start_date); return d?(d.y+'-'+String(d.m).padStart(2,'0')):'(no start date)'; }
  var v=(g in fields)?fields[g]:'';
  return (v===''||v==null)?'(none)':v;
}
// ── Tool: query_roster ── one deterministic query engine over the roster. The model composes
// {action, filters, group_by}; CODE computes the count/list/group, so the AI never counts in its head.
function _asstQueryRoster(args){
  args=args||{};
  var action=String(args.action||'list').toLowerCase();
  var filters=Array.isArray(args.filters)?args.filters:[];
  var groupBy=args.group_by||'';
  var profs=getClients(), cgs=getCaregivers(), cws=getCaseworkers();   // by key: namesakes too
  var matched=[];
  Object.keys(profs).sort(_byClientName).forEach(function(key){
    var f=_asstClientFields(profs[key],cgs,cws);
    if(filters.every(function(flt){return _asstMatchFilter(f,flt);})) matched.push({name:_asstLabel(key),f:f});
  });
  if(action==='count'){
    return { action:'count', count:matched.length, matched_names:matched.slice(0,150).map(function(m){return m.name;}),
      truncated:matched.length>150 };
  }
  if(action==='group'){
    var groups={};
    matched.forEach(function(m){ var k=String(_asstGroupValue(m.f,groupBy)); groups[k]=(groups[k]||0)+1; });
    var arr=Object.keys(groups).map(function(k){return {value:k,count:groups[k]};}).sort(function(a,b){return b.count-a.count;});
    return { action:'group', group_by:_asstFieldAlias(groupBy), total:matched.length, groups:arr };
  }
  // The 80-row cap keeps the model's context small. export_data passes no_cap:true so a downloaded file
  // holds every matched row.
  var rowsAll=(args.no_cap===true)?matched:matched.slice(0,80);
  var cap=rowsAll.map(function(m){ return { name:m.name, status:m.f.status, county:m.f.county,
    caregiver:m.f.caregiver, caseworker:m.f.caseworker, medicaid_id:m.f.medicaid_id, start_date:m.f.start_date }; });
  return { action:'list', count:matched.length, clients:cap, truncated:matched.length>cap.length };
}
// ── Tool: onboarding_status ── deterministic checklist of what's left to onboard/transfer a client.
function _asstOnboardingStatus(args){
  args=args||{};
  var cname=(args.client_name||'').trim();
  var _r=_asstResolveClient(cname); if(_r.error)return {error:_r.error};
  var key=_r.name, ref=_r.key, p=_r.rec, cid=_clientIdFor(ref), uniq=_nameIsUnique(ref);
  var cgs=getCaregivers(), cws=getCaseworkers();
  var cg=(p.caregiverId&&cgs[p.caregiverId])?cgs[p.caregiverId]:null;
  var cwRec=p.caseworkerId?cws.find(function(c){return c.id===p.caseworkerId;}):null;
  var cwName=cwRec?cwRec.name:(p.worker||'');
  var cwEmail=cwRec?(cwRec.email||''):'';
  var carrier=(p.program==='carrier');
  // The checklist swaps by program: a managed-care (carrier) client needs the carrier + member # +
  // a care coordinator (a caseworker record), and does NOT need a caseworker email or an MSA-4676.
  var checks = carrier ? [
    {item:'Carrier', ok:!!(p.carrier&&String(p.carrier).trim())},
    {item:'Member #', ok:!!(p.memberId&&String(p.memberId).trim())},
    {item:'Care coordinator assigned', ok:!!cwName},
    {item:'Caregiver assigned', ok:!!cg},
    {item:'Date of birth', ok:!!p.dob},
    {item:'Address', ok:!!((p.street||p.address)&&p.city&&p.zip)},
    {item:'Phone', ok:!!(p.phone||p.homePhone)},
    {item:'Start date', ok:!!p.startDate}
  ] : [
    {item:'Medicaid ID', ok:!!(p.medicaidId&&String(p.medicaidId).trim())},
    {item:'Caregiver assigned', ok:!!cg},
    {item:'Caseworker assigned', ok:!!cwName},
    {item:'Caseworker email', ok:!!cwEmail},
    {item:'Date of birth', ok:!!p.dob},
    {item:'Address', ok:!!((p.street||p.address)&&p.city&&p.zip)},
    {item:'Phone', ok:!!(p.phone||p.homePhone)},
    {item:'Start date', ok:!!p.startDate}
  ];
  // "4676 sent?" (CHAMPS only) — best-effort: scan the activity log for a 4676 email for this client.
  var sent4676=false;
  if(!carrier){ try{ var log=(typeof getAuditLog==='function')?getAuditLog():[];
    sent4676=log.some(function(e){return e && (e.cid!=null?(cid!=null&&String(e.cid)===String(cid)):(uniq&&e.client===key)) && /4676/i.test(e.action||'');}); }catch(e){} }
  var missing=checks.filter(function(c){return !c.ok;}).map(function(c){return c.item;});
  var present=checks.filter(function(c){return c.ok;}).map(function(c){return c.item;});
  return { client:_asstLabel(ref), program:(carrier?'carrier (managed care)':'champs'), carrier:(p.carrier||''),
    missing_fields:missing, present_fields:present,
    msa_4676_sent:(carrier?'N/A — managed care':sent4676),
    all_fields_complete: missing.length===0 };
}
// ── Tool: open_email ── resolve recipient, generate/attach a form if asked, open the compose modal.
function _asstOpenEmail(args){
  args=args||{};
  var cname=(args.client_name||'').trim();
  var _r=_asstResolveClient(cname,{exact:true}); if(_r.error)return Promise.resolve({error:_r.error});
  var key=_r.name, ref=_r.key, p=_r.rec;   // the email and its audit entry go by ref
  // The MSA-4676 doesn't apply to managed-care (carrier) clients — their authorizations go via the carrier.
  if(p.program==='carrier' && /4676/i.test(args.attach_form||''))
    return Promise.resolve({error:key+' is a managed-care (carrier) client — the MSA-4676 doesn’t apply to them.'});
  var cgs=getCaregivers(), cws=getCaseworkers();
  var recipient=(args.recipient||'').trim(), toEmail='', recipLabel='';
  var _is4676=/4676/i.test(args.attach_form||'');
  // MSA-4676 is caregiver-signs-first, then on to the caseworker — the unsigned form goes to the
  // caregiver, the signed one is filed and forwarded.
  if(_is4676 && !recipient)
    return Promise.resolve({error:'Say who the MSA-4676 goes to: "caregiver" (step 1 — they sign the blank form) or "caseworker" (step 2 — send the SIGNED copy from the client\u2019s Documents instead). I will not guess on a form that carries PHI.'});
  if(/@/.test(recipient)){
    toEmail=recipient; recipLabel='recipient';
    // A literal address is neither the caregiver nor the caseworker on file. Say so loudly — this is
    // the one path where a model-chosen address could send PHI off-site on a single misread click.
    var _known=(function(){
      var cgm=(p.caregiverId&&cgs[p.caregiverId])?cgs[p.caregiverId]:null;
      var cwm=(p.caseworkerId&&cws.find(function(c){return c.id===p.caseworkerId;}))||null;
      var e=recipient.toLowerCase();
      return (cgm&&(cgm.email||'').toLowerCase()===e)||(cwm&&(cwm.email||'').toLowerCase()===e);
    })();
    if(!_known) recipLabel='\u26a0 '+recipient+' — NOT the caregiver or caseworker on file';
  }
  else if(/case|worker|coordinator/i.test(recipient)){
    var cw=_clientCaseworker(p,cws);
    toEmail=cw?(cw.email||''):''; recipLabel='caseworker'+(cw&&cw.name?(' '+cw.name):'');
    if(!toEmail)return Promise.resolve({error:'No email on file for '+key+'’s caseworker'+(cw&&cw.name?(' ('+cw.name+')'):'')+'. Add it on the client, then try again.'});
  } else {
    var cg=(p.caregiverId&&cgs[p.caregiverId])?cgs[p.caregiverId]:null;
    toEmail=cg?(cg.email||''):''; recipLabel='caregiver'+(cg&&cg.name?(' '+cg.name):'');
    if(!toEmail)return Promise.resolve({error:'No email on file for '+key+'’s caregiver'+(cg&&cg.name?(' ('+cg.name+')'):'')+'. Add it on the client, then try again.'});
  }
  var subject=(args.subject||'').trim(), body=(args.body||'').trim();
  var attach=(args.attach_form||'none');
  var _recipWarn=/^\u26a0/.test(recipLabel)
    ? (recipLabel+'. Check this address before sending — it is not on this client\u2019s record.') : '';
  var openIt=function(d){ _openDocEmailModal(d,toEmail,subject,body,{auditClient:ref,warn:_recipWarn});
    var out={opened:true, to:toEmail, recipient:recipLabel, attached:(d?(d.displayName||d.name):'nothing')};
    // Tell the model what happens next so it can say it, rather than inventing a next step.
    if(_is4676&&/^caregiver/.test(recipLabel))
      out.workflow_note='This is the UNSIGNED MSA-4676 going to the caregiver to sign. Once they return it signed, file it on the client’s Documents tab and use the ✉ caseworker action there to send it on to the caseworker.';
    return out; };
  if(attach&&attach!=='none'){
    var ft=/4676/.test(attach)?'msa4676':null;
    if(!ft)return Promise.resolve({error:'I can only attach the MSA-4676 right now.'});
    return buildStateFormBytes(ft,ref).then(function(bytes){
      var url=URL.createObjectURL(new Blob([bytes],{type:'application/pdf'}));
      var fname='MSA-4676_'+key.replace(/[^a-z0-9]/gi,'_')+'.pdf';
      return openIt({displayName:fname,name:fname,url:url});
    }).catch(function(e){ return {error:'Could not generate the MSA-4676: '+((e&&e.message)||e)}; });
  }
  return Promise.resolve(openIt(null));
}

// ── Tool: find_caregiver ── resolve a CAREGIVER by name → contact + the clients they serve (with
// live-in status). Live-in is stored on the CLIENT, so this is how "is <caregiver> live-in" is answered.
function _asstFindCaregiver(args){
  var q=((args&&args.name)||'').trim().toLowerCase();
  var toks=q.split(/\s+/).filter(Boolean);
  var cgs=getCaregivers(), profs=getClients();   // by key
  var out=[];
  Object.keys(cgs).forEach(function(id){
    var cg=cgs[id]; var nm=(cg.name||((cg.firstName||'')+' '+(cg.lastName||''))).trim();
    if(toks.length && !toks.every(function(t){return nm.toLowerCase().indexOf(t)>=0;})) return;
    var clients=Object.keys(profs).sort(_byClientName).filter(function(k){return profs[k].caregiverId===id;}).map(function(k){
      var p=profs[k];
      return { name:_asstLabel(k), live_in:(p.liveIn?'yes':'no'), status:clientStatusLabel(p.clientStatus||'active'),
        program:(p.program==='carrier'?'carrier':'champs') };
    });
    out.push({ caregiver_name:nm, email:cg.email||'', phone:cg.phone||'', champs_id:cg.champsId||cg.champs_id||'',
      client_count:clients.length, any_client_live_in:(clients.some(function(c){return c.live_in==='yes';})?'yes':'no'),
      clients:clients });
  });
  var capped=out.slice(0,8);
  return { matches:capped, count:out.length, truncated: out.length>capped.length };
}
// Only the PREVIOUS month can be "missing": invoices are generated on the 1st of the next month, so the
// current month is never overdue.
function _asstPrevPeriod(){
  var t=today().split('/'); var d=new Date(+t[2], (+t[0])-2, 1);
  return String(d.getMonth()+1).padStart(2,'0')+'/'+d.getFullYear();
}
// Normalize a billing period to MM/YYYY from "MM/YYYY", "YYYY-MM", a month name, or "this month".
function _asstBillingPeriodNorm(v){
  v=String(v||'').trim();
  var tParts=today().split('/');
  if(/last month|previous month|prior month/i.test(v)) return _asstPrevPeriod();
  if(!v||/this month|current/i.test(v)) return tParts[0]+'/'+tParts[2];
  var m=v.match(/^(\d{1,2})\/(\d{4})$/); if(m) return m[1].padStart(2,'0')+'/'+m[2];
  m=v.match(/^(\d{4})-(\d{1,2})$/); if(m) return m[2].padStart(2,'0')+'/'+m[1];
  var mn=_asstMonthNum(v); if(mn){ var yr=(v.match(/(\d{4})/)||[])[1]||tParts[2]; return String(mn).padStart(2,'0')+'/'+yr; }
  return v;
}
// ── Tool: query_billing ── invoice questions, computed in code. Carriers excluded (billed elsewhere).
function _asstQueryBilling(args){
  args=args||{};
  var what=String(args.what||'invoices').toLowerCase();
  var status=String(args.status||'').toLowerCase();
  var period=args.period?_asstBillingPeriodNorm(args.period):'';
  var profs=getClients();   // by key: namesakes are billed apart
  if(what==='client'){
    var cname=(args.client_name||'').trim();
    var _r=_asstResolveClient(cname,{exact:true}); if(_r.error)return {error:_r.error};
    var key=_asstLabel(_r.key), p=_r.rec;
    if(isCarrierClient(p))return {client:key, note:'Managed-care (carrier) client — billed through the carrier; no CRM invoices.', invoices:[]};
    var invs=(p.invoices||[]).map(function(i){return {period:i.billingPeriod||'', status:(i.status||'draft')};});
    return {client:key, count:invs.length, invoices:invs};
  }
  if(what==='unbilled'){
    // Default to the PREVIOUS month, matching the attention panel: the current month isn't billed
    // until the 1st of the next month, so defaulting to it flagged nearly every active client.
    var per=period||_asstPrevPeriod(); var missing=[];
    Object.keys(profs).forEach(function(k){ var p=profs[k];
      if(!clientDueForInvoice(p,per))return;   // excludes carriers, inactive, and pre-start-date
      if(!((p.invoices||[]).some(function(i){return i&&_samePeriod(i.billingPeriod,per);}))) missing.push(_asstLabel(k));
    });
    var mrows=(args.no_cap===true)?missing:missing.slice(0,80);
    return {what:'unbilled', period:per, count:missing.length, clients:mrows, truncated:missing.length>mrows.length};
  }
  // 'invoices': list/count invoices matching period and/or status (carrier clients excluded)
  var rows=[], byStatus={draft:0,submitted:0,paid:0};
  Object.keys(profs).forEach(function(k){ var p=profs[k]; if(isCarrierClient(p))return;
    (p.invoices||[]).forEach(function(i){ var st=(i.status||'draft').toLowerCase();
      if(period && i.billingPeriod!==period)return;
      if(status && st!==status)return;
      byStatus[st]=(byStatus[st]||0)+1;
      rows.push({client:_asstLabel(k), period:i.billingPeriod||'', status:st});
    });
  });
  var irows=(args.no_cap===true)?rows:rows.slice(0,80);
  return {what:'invoices', period:period||'any', status:status||'any', count:rows.length,
    by_status:byStatus, invoices:irows, truncated:rows.length>irows.length};
}
// ── Tool: find_caseworker ── caseworker/coordinator by name → org, contact, and clients served.
function _asstFindCaseworker(args){
  var q=((args&&args.name)||'').trim().toLowerCase();
  var toks=q.split(/\s+/).filter(Boolean);
  var cws=getCaseworkers(), profs=getClients();   // by key
  var out=[];
  cws.forEach(function(cw){
    var nm=(cw.name||'').trim();
    if(toks.length && !toks.every(function(t){return nm.toLowerCase().indexOf(t)>=0;})) return;
    var clients=Object.keys(profs).filter(function(k){return _isClientsCaseworker(profs[k],cw,cws);})
      .map(function(k){return {name:_asstLabel(k), status:(profs[k].clientStatus||'active'), program:(profs[k].program==='carrier'?'carrier':'champs')};});
    out.push({ caseworker_name:nm, org:cw.org||'', agency:cw.agency||'', email:cw.email||'', phone:cw.phone||'',
      client_count:clients.length, clients:clients });
  });
  var capped=out.slice(0,8);
  return { matches:capped, count:out.length, truncated:out.length>capped.length };
}
// ── Tool: create_task ── opens the task form pre-filled for the user to review + save (not auto-saved).
function _asstCreateTask(args){
  args=args||{};
  var text=(args.task||args.text||'').trim(); if(!text)return {error:'What should the task say?'};
  var clientName=(args.client_name||'').trim(), _cref='';
  if(clientName){ var _r=_asstResolveClient(clientName,{exact:true}); if(_r.error)return {error:_r.error}; _cref=_r.key; clientName=_r.name; }
  if(typeof showTaskEditModal!=='function')return {error:'Task UI is unavailable.'};
  showTaskEditModal({
    title:'Add Task', subtitle:(clientName?('For client: '+clientName):'General task'),
    name:text, due:(args.due||''), note:(args.note||''), okText:'Add Task',
    onSave:function(vals){
      var todos=getTodos();
      var _cf=_taskClientFields(_cref); clientName=_cf.client;
      todos.unshift(Object.assign({id:todoId(),text:vals.name,due:vals.due||'',note:vals.note||'',done:false,created:new Date().toLocaleString()},_cf));
      saveTodos(todos); if(typeof saveTaskAPI==='function')saveTaskAPI(todos[0]); if(typeof updateTaskBadge==='function')updateTaskBadge();
      if(typeof renderOverviewPane==='function'){try{renderOverviewPane();}catch(e){}}
      if(typeof logActivity==='function')logActivity('client','Task added'+(clientName?(' for '+clientName):'')+': '+vals.name);
    }
  });
  return { opened:true, note:'Opened a task, pre-filled, for the user to review and save.' };
}
// ── Tool: update_client ── change ONE whitelisted field on a client, AFTER a confirm dialog.
var _ASST_UPDATABLE={ phone:'phone', home_phone:'homePhone', email:'clientEmail', client_email:'clientEmail',
  street:'street', address:'street', city:'city', state:'state', zip:'zip', county:'county',
  medicaid_id:'medicaidId', medicare:'medicare', dob:'dob', hourly_rate:'hourlyRate', start_date:'startDate',
  status:'clientStatus', client_status:'clientStatus', carrier:'carrier', member_id:'memberId', program:'program' };
function _asstUpdateClient(args){
  args=args||{};
  var cname=(args.client_name||'').trim();
  var _r=_asstResolveClient(cname,{exact:true}); if(_r.error)return {error:_r.error};
  // ref: the client's store key, held across the dialog. key is only the name shown.
  var ref=_r.key, key=_asstLabel(ref), p=_r.rec;
  var fieldRaw=String(args.field||'').toLowerCase().replace(/\s+/g,'_');
  // hasOwnProperty: a plain-object lookup lets INHERITED keys through, so field:'constructor' or
  // '__proto__' passed the whitelist and wrote a stringified junk key onto the client record.
  var prop=Object.prototype.hasOwnProperty.call(_ASST_UPDATABLE, fieldRaw) ? _ASST_UPDATABLE[fieldRaw] : null;
  if(!prop)return {error:'I can only update: phone, email, address, city, state, zip, county, medicaid ID, medicare, DOB, hourly rate, start date, status, program, carrier, or member #. (SSN and license must be edited on the client page.)'};
  var value=(args.value==null?'':String(args.value)).trim();
  if(prop==='dob'||prop==='startDate'){
    // Both render as <input type="date">, which reports '' for anything not YYYY-MM-DD, so free text is
    // blanked on the next save (and a blank startDate drops the client from billing). Refuse it here.
    if(value!==''){
      var _pd=_asstParseDate(value);
      // _asstParseDate doesn't range-check, so '13/05/2026' or '02/31/2026' would parse. Verify the date is real.
      var _ok=!!_pd && _pd.m>=1 && _pd.m<=12 && _pd.d>=1 &&
              _pd.d<=(new Date(_pd.y,_pd.m,0).getDate()) && _pd.y>=1900 && _pd.y<=2200;
      if(!_ok) return {error:'That is not a date I can store ("'+value+'"). Give it as YYYY-MM-DD, e.g. 2026-05-12.'};
      value=_pd.y+'-'+String(_pd.m).padStart(2,'0')+'-'+String(_pd.d).padStart(2,'0');
    }
  }
  if(prop==='clientStatus'){
    var sv=value.toLowerCase(); value=(sv==='in progress')?'inactive':sv;
    if(['active','inactive','lost','terminated'].indexOf(value)<0)
      return {error:'Status must be one of: Active, In Progress, Lost, Terminated.'};
    // Same gate as saveClientInfo: a CHAMPS client can't go Active without a DHS-1210, or invoice generation
    // picks them up.
    if(value==='active' && p.program!=='carrier' && !hasAuthorization(p))
      return {error:key+' has no DHS-1210 authorization on file, so they can\'t be set Active. Import the authorization on their Authorization tab first.'};
    if(value==='active' && !(p.startDate&&String(p.startDate).trim()))
      return {error:key+' has no service start date, which is required before they can be Active.'};
  }
  if(prop==='program'){
    var pv=value.toLowerCase().replace(/[^a-z]/g,'');
    value=/^(carrier|managedcare|managed|carriermanagedcare)$/.test(pv)?'carrier':(/^(champs|mdhhs|mdhhschamps|medicaid|homehelp)$/.test(pv)?'champs':'');
    if(!value)return {error:'Program must be CHAMPS (MDHHS) or Carrier (managed care).'};
  }
  // The open Profile form would be redrawn from the changed record, losing what is typed in it.
  if(_isCurClient(ref)&&unsavedChanges)return {error:key+'’s Profile form has changes that are not saved. Ask the user to save or discard them first, then try again.'};
  var label=(args.field||prop);
  if(typeof showConfirm!=='function')return {error:'Confirm UI unavailable.'};
  // showConfirm is ONE modal and replaces its handler on each call, so back-to-back update_client calls
  // would swap dialogs under the owner. Allow one at a time.
  if(_asstConfirmPending)
    return {error:'A confirmation is already open. Ask the user to answer it, then request the next change — they can only be reviewed one at a time.'};
  _asstConfirmPending=true;
  showConfirm('Set '+key+'’s '+label+' to “'+(value||'(blank)')+'”?', function(){
    _asstConfirmPending=false;
    // Re-read: `profs` was captured before this dialog, and writing it back reverted anything
    // changed while it sat open — another tab, or a background load.
    var pNow=_recOf(ref);
    if(!pNow){ if(typeof showAlert==='function')showAlert('“'+key+'” is no longer available, so the change was NOT applied.'); return; }
    if(_isCurClient(ref)&&unsavedChanges){ showAlert('The Profile form has changes that are not saved, so '+label+' was NOT updated. Save or discard them first.'); return; }
    pNow[prop]=value; saveClients(getClients());
    if(_isCurClient(ref) && typeof renderInfoPane==='function'){try{renderInfoPane();}catch(e){}}
    _whenSaved(ref,saveProfileSP(_nameNow(ref),pNow),function(){
      _auditClientRef(ref,'Updated '+label+' via Assistant');
      if(typeof showToast==='function')showToast('✓ Updated '+_nameNow(ref)+'’s '+label,3000);
    },function(e){ showAlert(label+' for '+_nameNow(ref)+' was NOT saved: '+((e&&e.message)||'no answer')+'.',{title:'Not saved',danger:true}); });
  },{title:'Update Client',okText:'Update',onCancel:function(){_asstConfirmPending=false;}});
  return { opened:true, note:'Asked the user to confirm the change (not applied until they click Update).' };
}
// ── Export helpers ── build + download a file from a list of rows.
function _asstTriggerDownload(blob, fname){
  var url=URL.createObjectURL(blob); var a=document.createElement('a'); a.href=url; a.download=fname;
  document.body.appendChild(a); a.click(); setTimeout(function(){if(a.parentNode)a.parentNode.removeChild(a); URL.revokeObjectURL(url);}, 2000);
}
// Today's date in LOCAL time. toISOString() is UTC, so an evening export filed under tomorrow.
// see DECISIONS.md#backup-and-restore
function _ymdOf(d){
  return d.getFullYear()+'-'+String(d.getMonth()+1).padStart(2,'0')+'-'+String(d.getDate()).padStart(2,'0');
}
function _localYmd(){
  var d=new Date();
  return d.getFullYear()+'-'+String(d.getMonth()+1).padStart(2,'0')+'-'+String(d.getDate()).padStart(2,'0');
}
function _asstDownloadCsv(cols, rows, fname){
  // A cell starting = + - @ runs as a formula in Excel/Sheets, and names/notes come from OCR'd forms.
  var q=function(v){ var t=String(v==null?'':v);
    if(/^[=+\-@\t\r]/.test(t))t="'"+t;
    return /[",\n]/.test(t)?'"'+t.replace(/"/g,'""')+'"':t; };
  var lines=[cols.map(q).join(',')].concat(rows.map(function(r){return r.map(q).join(',');}));
  _asstTriggerDownload(new Blob([lines.join('\r\n')],{type:'text/csv'}), fname);
}
function _asstDownloadXlsx(cols, rows, fname, sheet){
  if(typeof XLSX==='undefined')throw new Error('Excel library not loaded yet — try again in a moment.');
  var ws=XLSX.utils.aoa_to_sheet([cols].concat(rows)); var wb=XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, (sheet||'Export').replace(/[^\w ]/g,'').slice(0,28)||'Export');
  XLSX.writeFile(wb, fname);   // XLSX triggers the download itself
}
async function _asstDownloadPdf(cols, rows, title, fname){
  if(!window.PDFLib)throw new Error('PDF library still loading — try again in a moment.');
  var doc=await PDFLib.PDFDocument.create();
  var font=await doc.embedFont(PDFLib.StandardFonts.Helvetica), bold=await doc.embedFont(PDFLib.StandardFonts.HelveticaBold);
  // Landscape + an 8pt face: the portrait/9pt layout clipped most cells to ~15 characters, which
  // truncated ordinary client names and dates in a file the user keeps as a record.
  var pageW=792, pageH=612, margin=36, size=8, lineH=13, colW=(pageW-2*margin)/cols.length, page=null, y=0;
  var cap=Math.max(8,Math.floor(colW/4.4));
  var header=function(){ page=doc.addPage([pageW,pageH]); y=pageH-margin;
    page.drawText(String(title||'Export'),{x:margin,y:y,size:13,font:bold}); y-=22;
    cols.forEach(function(c,i){ page.drawText(String(c),{x:margin+i*colW,y:y,size:size,font:bold}); }); y-=lineH; };
  header();
  rows.forEach(function(r){ if(y<margin+lineH)header();
    r.forEach(function(v,i){ var s=(v==null?'':String(v)); if(s.length>cap)s=s.slice(0,cap-1)+'…';
      page.drawText(s,{x:margin+i*colW,y:y,size:size,font:font}); }); y-=lineH; });
  _asstTriggerDownload(new Blob([await doc.save()],{type:'application/pdf'}), fname);
}
// ── Tool: export_data ── turn a roster/billing list into a downloadable Excel/CSV/PDF.
function _asstExportData(args){
  args=args||{};
  var source=String(args.source||'clients').toLowerCase();
  var format=String(args.format||'excel').toLowerCase();
  var cols=[], rows=[], title='';
  if(source==='invoices'||source==='billing'){
    var r=_asstQueryBilling({what:'invoices', status:args.status, period:args.period, no_cap:true});
    cols=['Client','Period','Status']; rows=(r.invoices||[]).map(function(i){return [i.client,i.period,i.status];});
    title='Invoices'+(args.period?(' '+args.period):'')+(args.status?(' - '+args.status):'');
  } else if(source==='unbilled'){
    var u=_asstQueryBilling({what:'unbilled', period:args.period, no_cap:true});
    cols=['Client']; rows=(u.clients||[]).map(function(n){return [n];}); title='Unbilled '+(u.period||'');
  } else {
    var q=_asstQueryRoster({action:'list', filters:(Array.isArray(args.filters)?args.filters:[]), no_cap:true});
    cols=['Name','Status','County','Caregiver','Caseworker','Medicaid ID','Start Date'];
    rows=(q.clients||[]).map(function(c){return [c.name,c.status,c.county,c.caregiver,c.caseworker,c.medicaid_id,c.start_date];});
    title='Clients';
  }
  if(!rows.length)return {error:'Nothing to export — the query returned no rows.'};
  // Gate it like every other side-effecting tool: it runs uncapped, so one model decision could drop a
  // full roster with Medicaid IDs into Downloads, outside the idle PHI wipe.
  if(typeof showConfirm==='function'){
    return new Promise(function(resolve){
      // Escape closes the modal without running onCancel, which would leave this Promise pending
      // forever and hang the assistant. Settle on ANY dismissal.
      var _settled=false;
      var _finish=function(v){ if(_settled)return; _settled=true; resolve(v); };
      var _esc=function(ev){ if(ev.key==='Escape'){ document.removeEventListener('keydown',_esc,true);
        _finish({cancelled:true, note:'The user dismissed the export. Do not retry it.'}); } };
      document.addEventListener('keydown',_esc,true);
      showConfirm('Export '+rows.length+' '+source+' row'+(rows.length===1?'':'s')+' as '+format.toUpperCase()+'?\n\n'+
        'This writes a file to your Downloads folder. It may contain PHI (names, Medicaid IDs), and files there are NOT covered by the app\'s automatic sign-out wipe.',
        function(){ document.removeEventListener('keydown',_esc,true); _finish(_asstDoExport(cols,rows,title,source,format)); },
        { title:'Export data?', okText:'Export', danger:true,
          onCancel:function(){ document.removeEventListener('keydown',_esc,true);
            _finish({cancelled:true, note:'The user declined the export. Do not retry it.'}); } });
    });
  }
  return _asstDoExport(cols,rows,title,source,format);
}
function _asstDoExport(cols,rows,title,source,format){
  var fname=(title.replace(/[^a-z0-9]+/gi,'_').replace(/^_|_$/g,'')||'export')+'_'+today().replace(/\//g,'-');
  try{
    if(format==='csv'){ _asstDownloadCsv(cols,rows,fname+'.csv'); }
    else if(format==='pdf'){ return _asstDownloadPdf(cols,rows,title,fname+'.pdf').then(function(){return {exported:true,format:'pdf',count:rows.length,file:fname+'.pdf'};},function(e){return {error:'PDF export failed: '+((e&&e.message)||e)};}); }
    else { _asstDownloadXlsx(cols,rows,fname+'.xlsx',title); format='excel'; }
  }catch(e){ return {error:'Export failed: '+((e&&e.message)||e)}; }
  return {exported:true, format:format, count:rows.length, file:fname};
}
// ── Tool: roster_digest ── a "what needs my attention" scan: deterministic data-gap + billing checks.
function _asstRosterDigest(){
  var profs=getClients(), cgs=getCaregivers(), cws=getCaseworkers();   // by key
  var period=_asstPrevPeriod();   // the month that can actually be overdue (see _asstPrevPeriod)
  var active=0, champs=0, carrier=0;
  var missingMedicaid=[], noCaregiver=[], noCaseworker=[], noCwEmail=[], unbilled=[], carrierGaps=[], missingDob=[];
  Object.keys(profs).sort(_byClientName).forEach(function(sk){ var p=profs[sk], k=_asstLabel(sk);
    var st=(p.clientStatus||'active'); var isActive=(st==='active'); if(isActive)active++;
    var isCarrier=(p.program==='carrier'); if(isCarrier)carrier++; else champs++;
    var cg=(p.caregiverId&&cgs[p.caregiverId])?cgs[p.caregiverId]:null;
    if(!cg && isActive) noCaregiver.push(k);
    var cwRec=p.caseworkerId?cws.find(function(c){return c.id===p.caseworkerId;}):null;
    var cwn=cwRec?cwRec.name:(p.worker||'');
    if(!cwn && isActive) noCaseworker.push(k);
    if(isActive && !p.dob) missingDob.push(k);
    if(!isCarrier){
      if(isActive && !(p.medicaidId&&String(p.medicaidId).trim())) missingMedicaid.push(k);
      if(isActive && cwRec && !(cwRec.email||'')) noCwEmail.push(k);
      if(clientDueForInvoice(p,period) && !((p.invoices||[]).some(function(i){return i&&_samePeriod(i.billingPeriod,period);}))) unbilled.push(k);
    } else if(isActive && (!(p.carrier&&String(p.carrier).trim()) || !(p.memberId&&String(p.memberId).trim()))){
      carrierGaps.push(k);
    }
  });
  var g=function(a){return {count:a.length, clients:a.slice(0,25), truncated:a.length>25};};
  return { period:period, active_clients:active, champs_clients:champs, carrier_clients:carrier,
    missing_medicaid_id:g(missingMedicaid), no_caregiver:g(noCaregiver), no_caseworker_or_coordinator:g(noCaseworker),
    caseworker_missing_email:g(noCwEmail), unbilled_this_period:g(unbilled),
    carrier_missing_carrier_or_member:g(carrierGaps), missing_dob:g(missingDob) };
}
function _asstRunTool(name,args){
  try{
    if(name==='find_client')return Promise.resolve(_asstFindClient(args));
    if(name==='query_roster')return Promise.resolve(_asstQueryRoster(args));
    if(name==='roster_digest')return Promise.resolve(_asstRosterDigest());
    if(name==='find_caregiver')return Promise.resolve(_asstFindCaregiver(args));
    if(name==='find_caseworker')return Promise.resolve(_asstFindCaseworker(args));
    if(name==='query_billing')return Promise.resolve(_asstQueryBilling(args));
    if(name==='onboarding_status')return Promise.resolve(_asstOnboardingStatus(args));
    if(name==='create_task')return Promise.resolve(_asstCreateTask(args));
    if(name==='update_client')return Promise.resolve(_asstUpdateClient(args));
    if(name==='export_data')return Promise.resolve(_asstExportData(args));
    if(name==='open_email')return Promise.resolve(_asstOpenEmail(args));
    return Promise.resolve({error:'Unknown tool: '+name});
  }catch(e){ return Promise.resolve({error:(e&&e.message)||String(e)}); }
}

// ── The chat loop: send → model → (run tools → loop) → show reply ──
async function _asstSend(text){
  text=(text||'').trim(); if(!text||_asstBusy)return;
  if(typeof spToken==='undefined'||!spToken){ _asstRenderMsg('assistant','Please sign in first (Settings) so I can look up clients and send email.'); return; }
  // The backend rejects conversations over 40 turns (ai-chat.js). Keep a recent window starting on a user
  // turn so tool_call/tool_result pairs stay valid.
  if(_asstMessages.length>28){
    var _cut=_asstMessages.length-24;
    while(_cut<_asstMessages.length && _asstMessages[_cut].role!=='user')_cut++;
    if(_cut<_asstMessages.length)_asstMessages=_asstMessages.slice(_cut);
  }
  _asstMessages.push({role:'user',content:text});
  _asstRenderMsg('user',text);
  _asstBusy=true; _asstSetTyping(true);
  var gen=_authGen;   // after a lock or sign-out nothing more is asked, kept or shown
  try{
    var guard=0, answered=false;
    while(guard++<6){
      var resp=await fetch(API_BASE+'/ai-chat',{method:'POST',headers:apiHeaders(),
        body:JSON.stringify({messages:_asstMessages,context:_asstContext()})});
      if(!resp.ok){ var je=await resp.json().catch(function(){return{};}); throw new Error(je.error||('HTTP '+resp.status)); }
      var msg=(await resp.json()).message;
      if(gen!==_authGen)return;
      _asstMessages.push(msg);
      if(msg.tool_calls&&msg.tool_calls.length){
        if(msg.content)_asstRenderMsg('assistant',msg.content);
        for(var i=0;i<msg.tool_calls.length;i++){
          var tc=msg.tool_calls[i], a={}; try{a=JSON.parse(tc.function.arguments||'{}');}catch(e){a={};}
          _asstToolNote(tc.function.name,a);
          var result=await _asstRunTool(tc.function.name,a);
          if(gen!==_authGen)return;
          _asstMessages.push({role:'tool',tool_call_id:tc.id,name:tc.function.name,content:JSON.stringify(result)});
        }
        continue;
      }
      _asstRenderMsg('assistant',msg.content||'(no response)');
      answered=true;
      break;
    }
    // The loop can hit its turn limit while the model is still calling tools — say so rather than
    // leaving the user staring at a typing indicator that resolved into nothing.
    if(!answered)_asstRenderMsg('assistant','I ran several steps but didn’t reach a final answer. Try asking for one thing at a time, or narrowing the question.');
  }catch(e){ if(gen===_authGen)_asstRenderMsg('assistant','⚠️ '+((e&&e.message)||e)); }
  finally{ _asstBusy=false; _asstSetTyping(false); }
}

// ── UI ──
function _asstScroll(){ var m=document.getElementById('asst-msgs'); if(m)m.scrollTop=m.scrollHeight; }
function _asstRenderMsg(role,text){
  var m=document.getElementById('asst-msgs'); if(!m)return;
  var b=document.createElement('div'); b.className='asst-msg asst-'+role;
  b.innerHTML=esc(text||'').replace(/\n/g,'<br>');
  m.appendChild(b); _asstScroll();
}
function _asstToolNote(name,args){
  var m=document.getElementById('asst-msgs'); if(!m)return;
  var label=name==='find_client'?('Looking up '+((args&&args.name)||'client')+'…')
    :name==='query_roster'?'Checking the roster…'
    :name==='roster_digest'?'Scanning for anything that needs attention…'
    :name==='find_caregiver'?('Looking up caregiver '+((args&&args.name)||'')+'…')
    :name==='find_caseworker'?('Looking up caseworker '+((args&&args.name)||'')+'…')
    :name==='query_billing'?'Checking invoices…'
    :name==='create_task'?'Setting up a task…'
    :name==='update_client'?('Preparing an update'+((args&&args.client_name)?(' for '+args.client_name):'')+'…')
    :name==='export_data'?'Building your file…'
    :name==='onboarding_status'?('Checking onboarding'+((args&&args.client_name)?(' for '+args.client_name):'')+'…')
    :name==='open_email'?('Preparing an email'+((args&&args.client_name)?(' for '+args.client_name):'')+'…')
    :('Working…');
  var b=document.createElement('div'); b.className='asst-tool'; b.textContent='⚙ '+label;
  m.appendChild(b); _asstScroll();
}
function _asstSetTyping(on){
  var m=document.getElementById('asst-msgs'); if(!m)return;
  var ex=document.getElementById('asst-typing');
  if(on){ if(!ex){ var t=document.createElement('div'); t.id='asst-typing'; t.className='asst-msg asst-assistant asst-typing'; t.innerHTML='<span></span><span></span><span></span>'; m.appendChild(t); _asstScroll(); } }
  else if(ex){ ex.parentNode.removeChild(ex); }
  var send=document.getElementById('asst-send'); if(send)send.disabled=on;
}
function _asstToggle(){
  var p=document.getElementById('asst-panel'); if(!p)return;
  _asstOpen=!_asstOpen; p.classList.toggle('open',_asstOpen);
  if(_asstOpen){ var i=document.getElementById('asst-input'); if(i)setTimeout(function(){i.focus();},60); }
}
function _asstInit(){
  try{
    if(typeof document==='undefined'||!document.body||document.getElementById('asst-fab'))return;
    var css=''
      +'#asst-fab{position:fixed;right:20px;bottom:20px;z-index:9998;width:56px;height:56px;border:none;border-radius:50%;'
      +'background:#55232C;color:#fff;font-size:24px;cursor:pointer;box-shadow:0 6px 20px rgba(0,0,0,.2);transition:transform .15s;}'
      +'#asst-fab:hover{transform:scale(1.07);}'
      +'#asst-panel{position:fixed;right:20px;bottom:88px;z-index:9999;width:390px;max-width:calc(100vw - 32px);height:560px;max-height:calc(100vh - 120px);'
      +'background:#fff;border:1px solid #F3F3F3;border-radius:14px;box-shadow:0 18px 50px rgba(20,50,90,.28);display:flex;flex-direction:column;overflow:hidden;'
      +'opacity:0;pointer-events:none;transform:translateY(12px);transition:opacity .18s,transform .18s;}'
      +'#asst-panel.open{opacity:1;pointer-events:auto;transform:translateY(0);}'
      +'.asst-head{background:#55232C;color:#fff;padding:12px 14px;display:flex;align-items:center;gap:8px;}'
      +'.asst-head b{font-size:15px;} .asst-head .asst-sub{font-size:11px;opacity:.85;font-weight:400;}'
      +'.asst-x{margin-left:auto;background:none;border:none;color:#fff;font-size:20px;cursor:pointer;opacity:.85;line-height:1;}'
      +'#asst-msgs{flex:1;overflow-y:auto;padding:14px;background:#FDFDEF;display:flex;flex-direction:column;gap:8px;}'
      +'.asst-msg{max-width:85%;padding:9px 12px;border-radius:12px;font-size:13.5px;line-height:1.45;white-space:normal;word-wrap:break-word;}'
      +'.asst-user{align-self:flex-end;background:#55232C;color:#fff;border-bottom-right-radius:4px;}'
      +'.asst-assistant{align-self:flex-start;background:#fff;border:1px solid #FDFDEF;color:#222222;border-bottom-left-radius:4px;}'
      +'.asst-tool{align-self:flex-start;font-size:11.5px;color:#5B5B5B;font-style:italic;padding:1px 4px;}'
      +'.asst-typing{display:flex;gap:4px;align-items:center;} .asst-typing span{width:6px;height:6px;border-radius:50%;background:#DDDDDD;animation:asstb 1s infinite;}'
      +'.asst-typing span:nth-child(2){animation-delay:.2s;} .asst-typing span:nth-child(3){animation-delay:.4s;}'
      +'@keyframes asstb{0%,60%,100%{opacity:.3;}30%{opacity:1;}}'
      +'.asst-chips{display:flex;flex-wrap:wrap;gap:6px;padding:0 14px 8px;background:#FDFDEF;}'
      +'.asst-chip{font-size:11.5px;border:1px solid #DDDDDD;background:#fff;color:#5B5B5B;border-radius:14px;padding:4px 9px;cursor:pointer;}'
      +'.asst-chip:hover{background:#F3F3F3;}'
      +'.asst-inbar{display:flex;gap:8px;padding:10px;border-top:1px solid #F3F3F3;background:#fff;}'
      +'#asst-input{flex:1;resize:none;border:1px solid #DDDDDD;border-radius:10px;padding:9px 11px;font-size:13.5px;font-family:inherit;max-height:96px;}'
      +'#asst-send{border:none;background:#55232C;color:#fff;border-radius:10px;padding:0 15px;font-size:14px;cursor:pointer;}'
      +'#asst-send:disabled{opacity:.5;cursor:default;}'
      +'@media(max-width:480px){#asst-panel{right:8px;left:8px;width:auto;bottom:80px;height:calc(100vh - 100px);}}';
    var st=document.createElement('style'); st.textContent=css; document.head.appendChild(st);

    var fab=document.createElement('button'); fab.id='asst-fab'; fab.type='button'; fab.title='Assistant'; fab.textContent='✨';
    var ag=getAgencyInfo()||{}; var first=((ag.agency_provider_name||'').split(' ')[0])||'there';
    var panel=document.createElement('div'); panel.id='asst-panel';
    panel.innerHTML=''
      +'<div class="asst-head"><b>✨ Assistant</b><span class="asst-sub">looks up clients · drafts forms · reports</span>'
      +'<button class="asst-x" id="asst-close" title="Close">×</button></div>'
      +'<div id="asst-msgs"></div>'
      +'<div class="asst-chips">'
      +'<button class="asst-chip" data-q="Send the MSA-4676 for ">Send a 4676…</button>'
      +'<button class="asst-chip" data-q="How many active clients do I have?">Active clients?</button>'
      +'<button class="asst-chip" data-q="Which clients have no caregiver assigned?">No caregiver?</button>'
      +'</div>'
      +'<div class="asst-inbar"><textarea id="asst-input" rows="1" placeholder="Ask me anything… e.g. “send the 4676 for Jane Doe to her caseworker”"></textarea>'
      +'<button id="asst-send" type="button">Send</button></div>';
    document.body.appendChild(fab); document.body.appendChild(panel);

    _asstRenderMsg('assistant','Hi '+first+'! I can pull up a client, generate & send their forms (like the MSA-4676), or answer quick roster questions. What do you need?');

    fab.addEventListener('click',_asstToggle);
    document.getElementById('asst-close').addEventListener('click',_asstToggle);
    var input=document.getElementById('asst-input'), send=document.getElementById('asst-send');
    var submit=function(){ var v=input.value; input.value=''; input.style.height='auto'; _asstSend(v); };
    send.addEventListener('click',submit);
    input.addEventListener('keydown',function(e){ if(e.key==='Enter'&&!e.shiftKey){ e.preventDefault(); submit(); } });
    input.addEventListener('input',function(){ input.style.height='auto'; input.style.height=Math.min(input.scrollHeight,96)+'px'; });
    Array.prototype.forEach.call(panel.querySelectorAll('.asst-chip'),function(c){
      c.addEventListener('click',function(){ input.value=c.getAttribute('data-q'); input.focus(); input.dispatchEvent(new Event('input')); });
    });
  }catch(e){ if(typeof console!=='undefined')console.warn('[Assistant] init skipped:',e&&e.message); }
}
// app.js runs at the end of <body>, so the DOM is ready; init immediately (guarded for the jsdom tests).
_asstInit();

// One request per dataset at a time. A load asked for while the same one is already on its way (and nothing
// was saved or signed in/out since it started) joins it: sign-in used to fetch the caseworker list 3 times.
function _joinInFlight(fn){
  var cur=null, key='';
  var wrapped=function(){
    var k=_authGen+':'+_saveGen;
    if(cur&&k===key)return cur;
    var p=fn.apply(this,arguments);
    if(!p||typeof p.then!=='function')return p;
    cur=p; key=k;
    var clear=function(){ if(cur===p)cur=null; };
    p.then(clear,clear);
    return p;
  };
  wrapped._joins=fn;
  return wrapped;
}
['loadProfilesAPI','loadCaregiversAPI','loadCaseworkersAPI','loadSupervisorsAPI','loadSettingsAPI','loadTasksAPI',
 'loadClientNotesAPI','loadSignaturesAPI'].forEach(function(n){
  if(typeof window[n]==='function'&&!window[n]._joins)window[n]=_joinInFlight(window[n]);
});
