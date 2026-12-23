'use strict';
// Loads the real app.js into a jsdom window so its functions can be smoke-tested in Node.
// No copying of logic — we exercise the SAME code that ships.
const { JSDOM } = require('jsdom');
const fs = require('fs');
const path = require('path');

let _win = null;

function loadApp() {
  if (_win) return _win;
  const src = fs.readFileSync(path.join(__dirname, '..', 'app.js'), 'utf8');
  // The INIT block partway through app.js touches real page elements. When it throws, execution of
  // the REST of the file stops — function declarations still hoist, but every `var x = {...}` after
  // that point (e.g. _ASST_UPDATABLE, STATE_FORM_* maps) is left undefined, which silently hid whole
  // areas from the tests. Providing the handful of elements INIT needs lets the file finish.
  const initDom = `
    <input id="dateSubmitted"><input id="sigDate1"><input id="sigDate2">
    <input id="billingPeriod"><input id="billingPeriod2">
    <table><tbody id="svcBody"></tbody><tbody id="cplxBody"></tbody>
           <tfoot><tr id="svcAllRow"><td></td><td></td></tr>
                  <tr id="cplxAllRow"><td></td><td></td></tr></tfoot></table>
    <div id="activityFeed"></div><span id="taskBadge"></span>
    <div id="page-home" class="page"></div><div id="breadcrumb"></div>
    <div id="topbarActions"></div><div id="clientTableBody"></div>
    <div id="sidebarClients"></div>
    <div id="sbClientList"></div><div id="clientGrid"></div><div id="clientCount"></div>
    <div id="statTotal"></div><div id="statActive"></div><div id="statInvoices"></div>
    <div id="statOutstanding"></div><div id="lastSyncedLabel"></div><div id="activityList"></div>
    <div id="taskBadgeWrap"></div><div id="undoBanner"></div><div id="oneDriveBanner"></div>`;
  const dom = new JSDOM('<!doctype html><html><head></head><body>' + initDom + '</body></html>', {
    url: 'http://localhost/',        // hostname=localhost → app picks the dev API base (never called here)
    runScripts: 'outside-only',
    pretendToBeVisual: true,
  });
  const { window } = dom;
  // CDN globals app.js references aren't loaded in jsdom; stub the few its startup might touch.
  window.msal = window.msal || {};
  window.appInsights = window.appInsights || {
    trackEvent() {}, trackException() {}, trackPageView() {}, trackTrace() {},
  };
  // Run app.js in global scope, and let ANY top-level exception fail the suite.
  //
  // This used to be wrapped in `try { ... } catch (e) {}` on the theory that the INIT block always
  // throws in jsdom and every function is hoisted anyway. Neither half held up. app.js evaluates
  // cleanly against the initDom above (its own init paths are internally guarded), so the catch
  // caught nothing real — it just stood ready to swallow the next genuine startup regression. And
  // hoisting only covers function declarations: a `var X = {...}` after the throw point is left
  // undefined, which is exactly how whole areas of the file silently stopped being tested before.
  // If app.js cannot be loaded, that IS the failure — do not hide it behind 249 green checkmarks.
  window.eval(src);
  // Belt and braces: a sentinel from the LAST few hundred lines of the file. If evaluation ever
  // stops early without throwing, this is undefined and every suite fails loudly instead of
  // quietly testing a half-loaded app.
  if (typeof window._ASST_UPDATABLE === 'undefined') {
    throw new Error('harness: app.js did not evaluate to completion — late declarations are missing');
  }
  // Most suites act as the owner, who alone may bill. Owner-only tests set this back to false.
  window.isInvoiceAdmin = () => true;
  // The monthly send re-reads the server first; suites that test that refresh replace this.
  // A backup or restore first reloads everything; most tests have no server.
  window._realRefreshForBackup = window._refreshForBackup;
  window._refreshForBackup = async () => [];
  window._realRefreshBillingData = window._refreshBillingData;
  window._refreshBillingData = async () => true;
  // Email Worker first checks the state rate with the server.
  window._realConfirmStateRate = window._confirmStateRate;
  window._confirmStateRate = async () => true;
  // Email Worker asks who it is going to; suites that test that question put the real one back.
  window._realConfirmInvoiceTo = window._confirmInvoiceTo;
  window._confirmInvoiceTo = async () => true;
  // Many suites send from a bare form; pre-billing.test.js puts the real blank-box check back.
  window._realBlankBoxes = window._blankBoxes;
  window._blankBoxes = () => [];
  window._realHoursNoTasks = window._hoursNoTasks;   // same: most suites' invoices have no task grid
  window._hoursNoTasks = () => false;
  // Release 7.14 retired the app's name-keyed client view and name→id map. Older suites still set up
  // and read clients by name, so the harness (never the app) supplies those helpers over the key store.
  // A name held by two clients shows the first, as the old view did.
  window.eval(`
    function getProfiles(){ var c=getClients(), view={}; for(var k in c){ var n=clientNameOf(k); if(!Object.prototype.hasOwnProperty.call(view,n)) view[n]=c[k]; } return view; }
    function saveProfilesLS(p){
      _clientCacheOk=null;
      var old=_readClientStore(), byId={}, byName={}, used={}, out={};
      for(var k0 in old){ var o=old[k0]; if(!o)continue; if(o._dbId)byId[String(o._dbId)]=k0; byName[o._name||o.clientName||k0]=k0; }
      for(var name in p){
        var prof=p[name]; if(!prof||typeof prof!=='object')continue;
        var key=prof._key;
        if(!key||used[key]) key=(prof._dbId&&byId[String(prof._dbId)])||null;
        if(!key||used[key]) key=byName[name]||null;
        if(!key||used[key]||(old[key]&&old[key]._dbId&&prof._dbId&&String(old[key]._dbId)!==String(prof._dbId))) key=_newClientKey(prof);
        while(used[key]) key=_newClientKey({});
        used[key]=1;
        out[key]=_clientForStore(key,prof,name);
      }
      for(var k1 in old){
        if(out[k1]||!old[k1])continue;
        var n1=old[k1]._name||old[k1].clientName||k1;
        if(Object.prototype.hasOwnProperty.call(p,n1)&&p[n1]&&p[n1]._key&&p[n1]._key!==k1) out[k1]=old[k1];
      }
      return _writeClients(out);
    }
    // The client load's merge, for name-keyed copies: names in, names out.
    function _mergeProfilesLoad(serverProfiles, localProfiles, renames){
      var s={}, l={}, ln={}, n, i=0;
      for(n in serverProfiles){ if(!_rosterHas(serverProfiles,n)||!serverProfiles[n])continue;
        var sp=serverProfiles[n]; sp._name=n; s[sp._dbId!=null?'c'+sp._dbId:'s'+(i++)]=sp; }
      for(n in localProfiles){ if(!_rosterHas(localProfiles,n)||!localProfiles[n])continue;
        var lp=localProfiles[n], lk=lp._key||('l'+(i++)); l[lk]=lp; ln[lk]=n; }
      // A server copy with no id (never from the real server) pairs with the local copy of that name.
      var pre={};
      for(var sk in s){ if(s[sk]._dbId!=null)continue;
        for(var lk2 in l){ if(ln[lk2]===s[sk]._name){
          pre[s[sk]._name]=_profileHasUnsyncedChanges(l[lk2])?l[lk2]:s[sk]; delete l[lk2]; break; } }
        if(pre[s[sk]._name]) delete s[sk]; }
      var out=_mergeClientsLoad(s,l,renames,ln), res={};
      for(var pn in pre){ delete pre[pn]._name; res[pn]=pre[pn]; }
      for(var k in out){ var r=out[k]; var nm2=r._name||r.clientName||k; delete r._name; res[nm2]=r; }
      for(n in serverProfiles){ if(serverProfiles[n]) delete serverProfiles[n]._name; }
      return res;
    }
    function getIdMap(){ var c=getClients(), m={}; for(var k in c){ if(c[k]&&c[k]._dbId!=null) m[clientNameOf(k)]=c[k]._dbId; } return m; }
  `);
  // Older suites clear the read cache under its old name.
  Object.defineProperty(window, '_profilesCache', { configurable: true,
    get() { return window._clientCacheOk; }, set(v) { if (v == null) window._clientCacheOk = null; } });
  // Telemetry is defined by index.html in the real page.
  if (typeof window.aiTrack !== 'function') window.aiTrack = () => {};
  _win = window;
  return window;
}

// Fresh localStorage per test group. Also null the tick-scoped profiles read-cache so a test
// never gets a stale {} from a previous test's read (the cache normally clears on a microtask).
function resetStorage(win) {
  win.localStorage.clear();
  win._store.clear();
  win._clientCacheOk = null;
  // A wiped store is a fresh browser: no client is open.
  try { win.eval('_activeKey = null;'); } catch (e) {}
  try { win.eval('_formOpen = {}; _authOpen = null; _saveFails = {}; _afterSave = {}; _invForm = null; _saveStatusEl = null; unsavedChanges = false; _databaseId = ""; _restoreRunning = false; _taskMade = Object.create(null); _taskSaveChain = Object.create(null); _auditWaiting = {}; _pickedSig = ""; _apiEverOk = false;'); } catch (e) {}
  // loadApp() caches ONE window, so module-scope state survives between tests. The SSN overlays are
  // the dangerous ones: a value cached by an earlier test reappears through getProfiles/getCaregivers
  // and can make a later test pass for the wrong reason (this masked two vacuous tests).
  try { win.eval('_ssnMem = Object.create(null); _clientSyncedMem = Object.create(null); if (typeof _cgSsnMem !== "undefined") _cgSsnMem = Object.create(null);'); } catch (e) {}
}

// Realm-safe deep compare. Objects/arrays returned from app.js live in the jsdom realm, so
// assert.deepStrictEqual fails on prototype identity vs a Node-realm literal. Compare by value.
function jsonEqual(a, b) { return JSON.stringify(a) === JSON.stringify(b); }

// Marks every stored invoice as the server holds it (id, version, saved baseline), as a load would.
// Billing refuses to email anything else.
function serverSaved(win) {
  let n = 900;
  const p = win.getClients();
  Object.keys(p).forEach((k) => (p[k].invoices || []).forEach((i) => {
    if (i.dbId == null) i.dbId = ++n;
    if (!i.rowVersion) i.rowVersion = 'v' + i.dbId;
    i._synced = win._invoiceSig(i);
  }));
  win.saveClients(p);
}

module.exports = { loadApp, resetStorage, jsonEqual, serverSaved };
