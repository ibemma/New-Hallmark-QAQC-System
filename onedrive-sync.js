/* Hallmark QAQC - OneDrive sync module
 * ---------------------------------------------------------------------------
 * Self-contained. Talks to Microsoft Entra ID (OAuth 2.0 Authorization Code + PKCE, NO client secret)
 * and Microsoft Graph (OneDrive). Purely additive: every hook in index.html is wrapped in try/catch,
 * so if this file fails to load or throws, the app keeps working exactly as before.
 *
 * OneDrive layout (Hallmark is the contractor, so it is the root; the client is the first level):
 *   HGP QAQC / <Client> / <Platform> / <Line ID> /
 *       inspection.json
 *       <Ref>.pdf , <Ref>.docx            (uploaded when the report is generated)
 *       Photos / Pre-Repair | During-Repair | Post-Repair /
 *
 * Guarantees:
 *   - Photos go up as the ORIGINAL bytes the browser handed the app. They are never re-encoded.
 *   - This module never deletes anything from OneDrive.
 *   - Local copies are only freed after OneDrive confirmed the upload (file size verified).
 *   - Offline or failing: work is queued in IndexedDB and retried automatically.
 *   - Dormant (does nothing, stores nothing) until an Azure Client ID + Tenant ID are configured.
 */
(function (root) {
  'use strict';

  var VERSION = '1.0.0';
  var ROOT_FOLDER = 'HGP QAQC';
  var GRAPH = 'https://graph.microsoft.com/v1.0';
  var SCOPES = 'Files.ReadWrite offline_access openid profile';
  var LS_CONFIG = 'qaqc_od_config';      // {clientId, tenant}
  var LS_AUTH = 'qaqc_od_auth';          // tokens + account
  var LS_PENDING = 'qaqc_od_pending';    // sign-in in progress (PKCE verifier, state)
  var LS_RETURN = 'qaqc_od_return';      // where to put the user back after sign-in
  var LS_SILENT = 'qaqc_od_silent';      // outcome of the last automatic (silent) renewal attempt
  var LS_AUTO = 'qaqc_od_auto';          // automatic renewal on/off (default on)
  var RENEW_AFTER_MS = 20 * 3600 * 1000; // renew ahead of Microsoft's 24 h limit
  var SILENT_COOLDOWN_MS = 5 * 60 * 1000;
  var META_INTERVAL_MS = 10000;          // inspection.json refreshed at most every 10 s
  var SIMPLE_MAX = 4 * 1024 * 1024;      // simple PUT up to 4 MiB, upload session above that
  var CHUNK = 320 * 1024 * 16;           // 5 MiB (must be a multiple of 320 KiB)
  var DEFAULT_CONFIG = { clientId: '', tenant: '' };   // optional: bake the IDs in here once registered

  // Photo spaces: key = key of the app's `photos` object. Unknown keys are still uploaded (folder "Other").
  var SLOTS = {
    preRepair:        { phase: 'Pre-Repair',    label: 'Pre-Repair Pipe' },
    defect:           { phase: 'Pre-Repair',    label: 'Defect' },
    blast:            { phase: 'During-Repair', label: 'Blasted Surface' },
    chemical:         { phase: 'During-Repair', label: 'Resin A-B Batch' },
    chemicalApply:    { phase: 'During-Repair', label: 'Putty-Resin Application' },
    hardness:         { phase: 'During-Repair', label: 'Hardness 4 Layers' },
    hardnessInterval: { phase: 'During-Repair', label: 'Hardness Interval Shore A80' },
    sleeve:           { phase: 'During-Repair', label: 'Composite Sleeve' },
    final:            { phase: 'Post-Repair',   label: 'Final Repair' }
  };

  var A = null;   // adapter supplied by the host app (see init)
  var state = {
    online: true, pumping: false, lastError: '', needsReconnect: false, failed: 0, pending: 0,
    metaDirty: {}, lastMetaAt: 0, ensured: {}, timer: null, kick: null, refreshing: null, started: false, leaving: false, lastHtml: ''
  };

  // ------------------------------------------------------------------ helpers
  function now() { return Date.now(); }
  function lsGet(k) { try { return JSON.parse(root.localStorage.getItem(k)); } catch (e) { return null; } }
  function lsSet(k, v) { try { root.localStorage.setItem(k, JSON.stringify(v)); return true; } catch (e) { return false; } }
  function lsDel(k) { try { root.localStorage.removeItem(k); } catch (e) {} }
  function toast(msg, type) { try { if (A && A.toast) A.toast(msg, type); } catch (e) {} }
  function esc(s) { return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]; }); }
  function hex(n) { var a = new Uint8Array(n); root.crypto.getRandomValues(a); return Array.prototype.map.call(a, function (b) { return ('0' + b.toString(16)).slice(-2); }).join(''); }
  function b64url(buf) {
    var s = '', b = new Uint8Array(buf);
    for (var i = 0; i < b.length; i++) s += String.fromCharCode(b[i]);
    return btoa(s).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
  }
  function fnv(str) { var h = 0x811c9dc5; for (var i = 0; i < str.length; i++) { h ^= str.charCodeAt(i); h = (h * 0x01000193) >>> 0; } return ('00000000' + h.toString(16)).slice(-8); }
  function stamp(iso) {
    var d = iso ? new Date(iso) : new Date(); if (isNaN(d.getTime())) d = new Date();
    function p(n) { return ('0' + n).slice(-2); }
    return d.getFullYear() + p(d.getMonth() + 1) + p(d.getDate()) + '-' + p(d.getHours()) + p(d.getMinutes()) + p(d.getSeconds());
  }
  function mkErr(code, msg, extra) { var e = new Error(msg); e.code = code; if (extra) for (var k in extra) e[k] = extra[k]; return e; }

  // ------------------------------------------------------------------ OneDrive-safe names
  // OneDrive rejects  " * : < > ? / \ |  in names. A double quote becomes TWO SINGLE QUOTES
  // (4"-8A FLOWLINE  ->  4''-8A FLOWLINE), as specified by Hallmark. The other characters get a
  // readable replacement. The ORIGINAL text is always kept in inspection.json.
  var RESERVED = /^(con|prn|aux|nul|com[0-9]|lpt[0-9])(\..*)?$/i;
  function safeName(s, fallback) {
    var t = String(s == null ? '' : s)
      .replace(/"/g, "''")
      .replace(/[\/\\:|]/g, '-')
      .replace(/[*?<>]/g, '_')
      .replace(/[\u0000-\u001f\u007f]/g, '')
      .replace(/\s+/g, ' ')
      .trim()
      .replace(/^[.\s]+/, '')
      .replace(/[.\s]+$/, '');
    if (t.length > 100) t = t.slice(0, 100).replace(/[.\s]+$/, '');
    if (!t) t = fallback || 'Unnamed';
    if (RESERVED.test(t) || /^_vti_/i.test(t) || /^desktop\.ini$/i.test(t) || /^\.lock$/i.test(t)) t = t + '_';
    return t;
  }
  function encPath(segments) { return segments.map(encodeURIComponent).join('/'); }
  function itemUrl(segments, tail) { return GRAPH + '/me/drive/root:/' + encPath(segments) + (tail != null ? ':' + tail : ''); }

  // ------------------------------------------------------------------ IndexedDB (own database; the app's media DB is untouched)
  var DB = { name: 'hallmark_qaqc_sync', ver: 1, p: null };
  function db() {
    if (!DB.p) DB.p = new Promise(function (res, rej) {
      if (!root.indexedDB) return rej(new Error('IndexedDB unavailable'));
      var rq = root.indexedDB.open(DB.name, DB.ver);
      rq.onupgradeneeded = function () {
        var d = rq.result;
        ['originals', 'queue', 'inspections'].forEach(function (s) { if (!d.objectStoreNames.contains(s)) d.createObjectStore(s); });
      };
      rq.onsuccess = function () { res(rq.result); };
      rq.onerror = function () { rej(rq.error); };
    });
    return DB.p;
  }
  function idbGet(s, k) {
    return db().then(function (d) { return new Promise(function (res, rej) {
      var r = d.transaction(s, 'readonly').objectStore(s).get(k);
      r.onsuccess = function () { res(r.result === undefined ? null : r.result); };
      r.onerror = function () { rej(r.error); };
    }); });
  }
  function idbPut(s, k, v) {
    return db().then(function (d) { return new Promise(function (res, rej) {
      var t = d.transaction(s, 'readwrite'); t.objectStore(s).put(v, k);
      t.oncomplete = function () { res(true); }; t.onerror = t.onabort = function () { rej(t.error || new Error('write failed')); };
    }); });
  }
  function idbDel(s, k) {
    return db().then(function (d) { return new Promise(function (res, rej) {
      var t = d.transaction(s, 'readwrite'); t.objectStore(s).delete(k);
      t.oncomplete = function () { res(true); }; t.onerror = t.onabort = function () { rej(t.error || new Error('delete failed')); };
    }); });
  }
  function idbAll(s) {
    return db().then(function (d) { return new Promise(function (res, rej) {
      var out = [], r = d.transaction(s, 'readonly').objectStore(s).openCursor();
      r.onsuccess = function () { var c = r.result; if (c) { out.push({ key: c.key, value: c.value }); c.continue(); } else res(out); };
      r.onerror = function () { rej(r.error); };
    }); });
  }
  function newRec(id) { return { id: id, binding: null, photos: {}, reports: {}, jsonHash: '', jsonAt: 0, dirty: false }; }
  function getRec(id) { return idbGet('inspections', id).then(function (r) { return r || newRec(id); }); }
  // Atomic read-modify-write of one inspection record (fn must be synchronous). Prevents the upload
  // loop and the app's save hook from overwriting each other's changes.
  function mutateRec(id, fn) {
    return db().then(function (d) { return new Promise(function (res, rej) {
      var t = d.transaction('inspections', 'readwrite'), st = t.objectStore('inspections'), out, g = st.get(id);
      g.onsuccess = function () {
        var rec = g.result || newRec(id);
        try { out = fn(rec); } catch (e) { try { t.abort(); } catch (x) {} rej(e); return; }
        st.put(rec, id);
      };
      t.oncomplete = function () { res(out); };
      t.onerror = t.onabort = function () { rej(t.error || new Error('record update failed')); };
    }); });
  }

  // ------------------------------------------------------------------ configuration & authentication (PKCE)
  function config() {
    var c = lsGet(LS_CONFIG) || {};
    return { clientId: String(c.clientId || DEFAULT_CONFIG.clientId || '').trim(), tenant: String(c.tenant || DEFAULT_CONFIG.tenant || '').trim() };
  }
  function configured() { var c = config(); return !!(c.clientId && c.tenant); }
  // The app's own address (folder URL). This exact value must be registered in Azure as a SPA redirect URI.
  function redirectUri() { var l = root.location; return l.origin + l.pathname.replace(/index\.html$/i, ''); }
  function authority() { return 'https://login.microsoftonline.com/' + encodeURIComponent(config().tenant) + '/oauth2/v2.0'; }
  function auth() { return lsGet(LS_AUTH); }
  function signedIn() { var a = auth(); return !!(a && a.refresh_token); }
  function jwtClaims(t) { try { var p = t.split('.')[1].replace(/-/g, '+').replace(/_/g, '/'); return JSON.parse(decodeURIComponent(escape(atob(p)))); } catch (e) { return {}; } }

  // silent = true: ask Microsoft to renew using the existing Microsoft session WITHOUT showing a sign-in page
  // (prompt=none). If Microsoft needs the user, it comes straight back with an error and nothing is shown.
  function startSignIn(opts) {
    var silent = !!(opts && opts.silent);
    if (!configured()) return Promise.reject(new Error('OneDrive is not configured'));
    var verifier = hex(32) + hex(32), st = hex(16);
    return root.crypto.subtle.digest('SHA-256', new TextEncoder().encode(verifier)).then(function (h) {
      lsSet(LS_PENDING, { verifier: verifier, state: st, at: now(), redirect: redirectUri(), silent: silent });
      if (silent) lsSet(LS_SILENT, { at: now(), failed: false, started: true });
      try { lsSet(LS_RETURN, A && A.getReturnState ? A.getReturnState() : null); } catch (e) {}
      var q = [
        'client_id=' + encodeURIComponent(config().clientId),
        'response_type=code',
        'redirect_uri=' + encodeURIComponent(redirectUri()),
        'response_mode=query',
        'scope=' + encodeURIComponent(SCOPES),
        'state=' + st,
        'code_challenge=' + b64url(h),
        'code_challenge_method=S256'
      ];
      var hint = (auth() && auth().account && auth().account.username) || '';
      if (silent) q.push('prompt=none');
      if (hint) q.push('login_hint=' + encodeURIComponent(hint));
      var url = authority() + '/authorize?' + q.join('&');
      // Everything typed so far is committed to the device before the page navigates away.
      return Promise.resolve(A && A.flush ? A.flush() : null).catch(function () {}).then(function () {
        if (A && A.navigate) { A.navigate(url); return; }          // optional hook (used by the offline test page)
        state.leaving = true; root.location.assign(url);
      });
    });
  }

  function tokenRequest(params) {
    return root.fetch(authority() + '/token', { method: 'POST', headers: { 'Content-Type': 'application/x-www-form-urlencoded' }, body: new URLSearchParams(params).toString() })
      .then(function (r) { return r.json().catch(function () { return {}; }).then(function (j) { return { ok: r.ok, status: r.status, json: j }; }); });
  }
  function saveTokens(j, prev) {
    var claims = j.id_token ? jwtClaims(j.id_token) : {}, pa = prev && prev.account || {};
    var a = {
      access_token: j.access_token,
      expires_at: now() + (parseInt(j.expires_in, 10) || 3600) * 1000,
      refresh_token: j.refresh_token || (prev && prev.refresh_token) || null,
      account: { name: claims.name || pa.name || '', username: claims.preferred_username || claims.email || pa.username || '' },
      signedInAt: (prev && prev.signedInAt) || now()
    };
    lsSet(LS_AUTH, a);
    return a;
  }

  // Runs on every page load: finishes a sign-in if this load is the return trip from Microsoft.
  function handleRedirect(searchOverride) {
    var l = root.location, qs = new URLSearchParams(searchOverride != null ? searchOverride : l.search);
    if (!qs.has('code') && !qs.has('error')) return Promise.resolve(false);
    var pend = lsGet(LS_PENDING);
    function clean() { try { root.history.replaceState(null, '', l.pathname); } catch (e) {} }
    if (!pend || !qs.get('state') || qs.get('state') !== pend.state) { clean(); lsDel(LS_PENDING); return Promise.resolve(false); }
    var err = qs.get('error'), desc = qs.get('error_description'), code = qs.get('code');
    clean(); lsDel(LS_PENDING);
    if (err && pend.silent) {   // the automatic renewal needs the user: stay quiet, the Reconnect chip remains and one tap fixes it
      lsSet(LS_SILENT, { at: now(), failed: true, error: err });
      return Promise.resolve(false);
    }
    if (err) {
      state.lastError = String(desc || err).split(/\r|\n/)[0];
      var consent = /AADSTS65001|AADSTS90094|AADSTS650|admin/i.test(String(desc));
      return alertBox('OneDrive sign-in did not complete', consent
        ? 'Your organisation requires an administrator to approve this app before it can use OneDrive. Ask your Microsoft 365 administrator to grant consent for the Hallmark QAQC app registration.'
        : esc(state.lastError)).then(function () { return false; });
    }
    return tokenRequest({ client_id: config().clientId, grant_type: 'authorization_code', code: code, redirect_uri: pend.redirect, code_verifier: pend.verifier, scope: SCOPES })
      .then(function (r) {
        if (!r.ok || !r.json.access_token) {
          state.lastError = String(r.json.error_description || r.json.error || ('Sign-in failed (' + r.status + ')')).split(/\r|\n/)[0];
          return alertBox('OneDrive sign-in failed', esc(state.lastError)).then(function () { return false; });
        }
        saveTokens(r.json, null);
        state.needsReconnect = false; state.lastError = '';
        if (pend.silent) lsSet(LS_SILENT, { at: now(), failed: false }); else { lsDel(LS_SILENT); toast('OneDrive connected', 'success'); }
        return true;
      }, function () {
        state.lastError = 'Could not reach Microsoft to finish sign-in. Check the connection and try again.';
        return alertBox('OneDrive sign-in failed', esc(state.lastError)).then(function () { return false; });
      });
  }

  // Resolves to a valid access token, or rejects with code AUTH (must sign in again) / OFFLINE / RETRY.
  function getToken(force) {
    var a = auth();
    if (!a || !a.refresh_token) return Promise.reject(mkErr('AUTH', 'Not signed in'));
    if (!force && a.access_token && a.expires_at - now() > 120000) return Promise.resolve(a.access_token);
    if (state.refreshing) return state.refreshing;
    state.refreshing = tokenRequest({ client_id: config().clientId, grant_type: 'refresh_token', refresh_token: a.refresh_token, scope: SCOPES })
      .then(function (r) {
        if (r.ok && r.json.access_token) { var n = saveTokens(r.json, a); state.needsReconnect = false; return n.access_token; }
        var e = r.json && r.json.error;
        if (e === 'invalid_grant' || e === 'interaction_required' || e === 'consent_required' || e === 'login_required' || r.status === 400 || r.status === 401) {
          // Refresh token expired (Microsoft limits browser apps to about 24 hours) or was revoked. Queued data is kept.
          var keep = lsGet(LS_AUTH); if (keep) { keep.refresh_token = null; keep.access_token = null; lsSet(LS_AUTH, keep); }
          state.needsReconnect = true;
          throw mkErr('AUTH', 'Sign-in expired');
        }
        throw mkErr('RETRY', 'Token service error ' + r.status);
      }, function () { throw mkErr('OFFLINE', 'Offline'); })
      .then(function (t) { state.refreshing = null; return t; }, function (e) { state.refreshing = null; throw e; });
    return state.refreshing;
  }
  function signOut() { lsDel(LS_AUTH); state.needsReconnect = false; state.lastError = ''; state.ensured = {}; render(); }

  // ------------------------------------------------------------------ Graph transport
  function graph(method, url, opt) {
    opt = opt || {};
    function attempt(forceToken) {
      return getToken(forceToken).then(function (tok) {
        var h = { Authorization: 'Bearer ' + tok }, k;
        if (opt.headers) for (k in opt.headers) h[k] = opt.headers[k];
        var init = { method: method, headers: h };
        if (opt.json !== undefined) { h['Content-Type'] = 'application/json'; init.body = JSON.stringify(opt.json); }
        else if (opt.body !== undefined) init.body = opt.body;
        return root.fetch(url, init).then(function (r) {
          return r.text().then(function (t) {
            var j = null; try { j = t ? JSON.parse(t) : null; } catch (e) {}
            return { status: r.status, ok: r.ok, json: j, retryAfter: parseInt(r.headers && r.headers.get && r.headers.get('Retry-After'), 10) || 0 };
          });
        }, function () { throw mkErr('OFFLINE', 'Network unreachable'); });
      });
    }
    return attempt(false).then(function (r) { return r.status === 401 ? attempt(true) : r; });
  }
  function httpFail(r, what) {
    var code = (r.json && r.json.error && r.json.error.code) || '';
    var msg = (r.json && r.json.error && r.json.error.message) || ('HTTP ' + r.status);
    if (r.status === 401) return mkErr('AUTH', 'Sign-in expired');
    if (r.status === 403) return mkErr('FORBIDDEN', 'OneDrive refused access (' + (code || '403') + ')');
    if (r.status === 404) return mkErr('NOTFOUND', what + ': not found');
    if (r.status === 429 || r.status === 500 || r.status === 502 || r.status === 503 || r.status === 504) return mkErr('RETRY', msg, { retryAfter: r.retryAfter });
    if (r.status === 507) return mkErr('QUOTA', 'OneDrive storage is full');
    if (r.status === 409 || r.status === 423 || r.status === 412) return mkErr('RETRY', msg);
    return mkErr('PERMANENT', what + ' rejected: ' + msg + ' [' + r.status + ']');
  }

  // Creates each folder level if needed; "already exists" (409) is success.
  function ensureFolder(segments) {
    var chain = Promise.resolve();
    segments.forEach(function (seg, i) {
      chain = chain.then(function () {
        var k = segments.slice(0, i + 1).join('\u0001');
        if (state.ensured[k]) return;
        var parent = segments.slice(0, i);
        var url = parent.length ? itemUrl(parent, '/children') : GRAPH + '/me/drive/root/children';
        return graph('POST', url, { json: { name: seg, folder: {}, '@microsoft.graph.conflictBehavior': 'fail' } }).then(function (r) {
          if (r.ok || r.status === 409) { state.ensured[k] = true; return; }
          throw httpFail(r, 'Create folder "' + seg + '"');
        });
      });
    });
    return chain;
  }

  function putSimple(segments, name, bytes, contentType) {
    return graph('PUT', itemUrl(segments.concat([name]), '/content?@microsoft.graph.conflictBehavior=replace'), { body: bytes, headers: { 'Content-Type': contentType || 'application/octet-stream' } })
      .then(function (r) { if (!r.ok) throw httpFail(r, 'Upload ' + name); return r.json; });
  }
  function putSession(segments, name, bytes) {
    return graph('POST', itemUrl(segments.concat([name]), '/createUploadSession'), { json: { item: { '@microsoft.graph.conflictBehavior': 'replace', name: name } } })
      .then(function (r) {
        if (!r.ok || !r.json || !r.json.uploadUrl) throw httpFail(r, 'Start upload ' + name);
        var url = r.json.uploadUrl, total = bytes.byteLength, pos = 0, last = null;
        function next() {
          if (pos >= total) return Promise.resolve(last);
          var end = Math.min(pos + CHUNK, total), part = bytes.slice(pos, end), from = pos;
          // The upload URL is pre-authorised: sending our bearer token to it makes it fail, so none is sent.
          return root.fetch(url, { method: 'PUT', headers: { 'Content-Range': 'bytes ' + from + '-' + (end - 1) + '/' + total }, body: part })
            .then(function (x) {
              if (x.status === 200 || x.status === 201) return x.json().then(function (j) { last = j; pos = total; });
              if (x.status === 202) { pos = end; return; }
              return x.text().then(function (t) {
                var j = null; try { j = JSON.parse(t); } catch (e) {}
                throw httpFail({ status: x.status, json: j, retryAfter: parseInt(x.headers.get('Retry-After'), 10) || 0 }, 'Upload ' + name);
              });
            }, function () { throw mkErr('NETERR', 'Upload connection failed'); })
            .then(next);
        }
        return next();
      });
  }
  // Uploads bytes (ArrayBuffer) and returns the OneDrive item once its stored size equals what was sent.
  function uploadFile(segments, name, bytes, contentType) {
    var size = bytes.byteLength;
    var p = size <= SIMPLE_MAX ? putSimple(segments, name, bytes, contentType)
      : putSession(segments, name, bytes).catch(function (e) {
          if (e && e.code === 'NETERR') return putSimple(segments, name, bytes, contentType);   // upload host unreachable: fall back to the single-request upload
          throw e;
        });
    return p.then(function (item) {
      if (!item || item.size == null) throw mkErr('RETRY', 'Upload not confirmed for ' + name);
      if (Number(item.size) !== size) throw mkErr('RETRY', 'Upload size mismatch for ' + name);
      return item;
    });
  }

  // ------------------------------------------------------------------ per-inspection logic
  function dataFor(id) {
    var m = state.metaDirty[id];
    if (m && m.data) return Promise.resolve(m.data);
    try { return Promise.resolve(A.getInspectionData(id)); } catch (e) { return Promise.resolve(null); }
  }

  // Chooses the OneDrive folder for an inspection ONCE and remembers it. If a different inspection
  // already owns Client/Platform/Line, " (2)", " (3)" ... is used, so two repairs on one line can never
  // overwrite each other. A tiny inspection.json "claim" is written immediately to reserve the folder.
  function bind(id, data) {
    return getRec(id).then(function (rec) {
      if (rec.binding) return rec.binding;
      var client = safeName(data.client, 'Unknown Client'), plat = safeName(data.platform, 'Unknown Platform'), base = safeName(data.lineId, 'Unknown Line');
      function readOwner(segs) {
        return graph('GET', itemUrl(segs.concat(['inspection.json']), '/content')).then(function (r) { return (r.ok && r.json && r.json.inspectionId) || null; }, function () { return null; });
      }
      function tryN(n) {
        if (n > 50) throw mkErr('PERMANENT', 'Too many inspections on one line');
        var segs = [ROOT_FOLDER, client, plat, n === 1 ? base : safeName(base + ' (' + n + ')')];
        return ensureFolder(segs.slice(0, 3))
          .then(function () { return graph('GET', itemUrl(segs.concat(['inspection.json']))); })
          .then(function (r) {
            if (r.status === 404) return { segs: segs, claim: true };
            if (!r.ok) throw httpFail(r, 'Check folder');
            return readOwner(segs).then(function (owner) { return owner === id ? { segs: segs, claim: false } : tryN(n + 1); });
          });
      }
      return tryN(1).then(function (pick) {
        return ensureFolder(pick.segs).then(function () {
          if (!pick.claim) return;
          var stub = new TextEncoder().encode(JSON.stringify({ schema: 'hallmark-qaqc-inspection/1', inspectionId: id, claimedAt: new Date().toISOString() })).buffer;
          return uploadFile(pick.segs, 'inspection.json', stub, 'application/json');
        }).then(function () {
          return mutateRec(id, function (r) { if (!r.binding) r.binding = { segments: pick.segs }; return r.binding; });
        });
      });
    });
  }

  // Deterministic id for photos taken before this feature existed, so a retry can never create a duplicate.
  function legacyId(slot, p) { return 'L' + fnv(slot + '|' + (p.timestamp || '') + '|' + (p.name || '') + '|' + (p.data ? p.data.length : 0)); }
  // Synchronous snapshot of a photos object: gives every photo an id (on the live object, so it is saved with
  // the report) and returns plain data. Taken at save time because the app reuses the same `photos` object
  // when the user switches inspections; reading it later could mix up two inspections.
  function snapshotPhotos(photos) {
    var snap = {}, assigned = false;
    Object.keys(photos || {}).forEach(function (slot) {
      snap[slot] = (photos[slot] || []).filter(Boolean).map(function (p) {
        if (!p.id) { p.id = legacyId(slot, p); assigned = true; }
        return { id: p.id, name: p.name || '', timestamp: p.timestamp || '' };
      });
    });
    return { snap: snap, assigned: assigned };
  }
  // Gives every snapshot photo a sync record (idempotent; never touches existing records).
  function reconcile(rec, snap) {
    Object.keys(snap || {}).forEach(function (slot) {
      var info = SLOTS[slot] || { phase: 'Other', label: slot };
      snap[slot].forEach(function (p, i) {
        if (!rec.photos[p.id]) {
          rec.photos[p.id] = { id: p.id, slot: slot, label: info.label, phase: info.phase, index: i + 1, capturedAt: p.timestamp || new Date().toISOString(), originalName: p.name, status: 'pending', removed: false, legacy: String(p.id).charAt(0) === 'L' };
        }
      });
    });
  }
  function findPhotoData(media, photoId) {
    var photos = media && media.photos || {}, keys = Object.keys(photos);
    for (var k = 0; k < keys.length; k++) {
      var list = photos[keys[k]] || [];
      for (var i = 0; i < list.length; i++) { var p = list[i]; if (p && (p.id || legacyId(keys[k], p)) === photoId) return p.data || null; }
    }
    return null;
  }
  // Puts an upload job in the queue for every pending photo that does not have one (never resets an existing job).
  function ensureJobs(rec) {
    var ids = Object.keys(rec.photos).filter(function (pid) { return rec.photos[pid].status === 'pending'; });
    return Promise.all(ids.map(function (pid) {
      return idbGet('queue', 'photo:' + pid).then(function (j) {
        if (!j) return idbPut('queue', 'photo:' + pid, { id: 'photo:' + pid, type: 'photo', inspectionId: rec.id, photoId: pid, attempts: 0, next: 0, createdAt: now() });
      });
    }));
  }
  function extFor(type, name) {
    var t = String(type || '').toLowerCase();
    if (t.indexOf('jpeg') >= 0 || t.indexOf('jpg') >= 0) return 'jpg';
    if (t.indexOf('png') >= 0) return 'png';
    if (t.indexOf('heic') >= 0) return 'heic';
    if (t.indexOf('heif') >= 0) return 'heif';
    if (t.indexOf('webp') >= 0) return 'webp';
    var m = /\.([A-Za-z0-9]{2,5})$/.exec(name || ''); return m ? m[1].toLowerCase() : 'jpg';
  }

  // ------------------------------------------------------------------ public hooks called by the app
  function newPhotoId() { return 'P' + hex(6); }

  // Keeps the untouched original bytes on the device the moment a photo is chosen. Resolves false when dormant.
  function stashOriginal(photoId, file) {
    if (!configured()) return Promise.resolve(false);
    return new Promise(function (res, rej) {
      var fr = new FileReader();
      fr.onerror = function () { rej(fr.error || new Error('read failed')); };
      fr.onload = function () { res(fr.result); };
      fr.readAsArrayBuffer(file);
    }).then(function (buf) {
      return idbPut('originals', photoId, { bytes: buf, type: file.type || '', name: file.name || '', size: buf.byteLength, lastModified: file.lastModified || 0 }).then(function () { return true; });
    });
  }

  // After every successful local save: marks the inspection dirty and queues any new photo. Cheap.
  // Everything read from the app is copied synchronously here (see snapshotPhotos).
  function noteSaved(id, data, photos, signatures) {
    if (!id || !configured()) return;
    var copy; try { copy = JSON.parse(JSON.stringify(data || {})); } catch (e) { return; }
    var sigs = {};
    ['preparedBy', 'reviewedBy', 'approvedBy'].forEach(function (k) { var s = signatures && signatures[k]; sigs[k] = s ? { timestamp: s.timestamp || null } : null; });
    var ps = snapshotPhotos(photos);
    if (ps.assigned && A && A.persistMedia) { try { A.persistMedia(); } catch (e) {} }   // same tick: the new ids are saved with the report
    state.metaDirty[id] = { data: copy, signatures: sigs, at: now() };
    mutateRec(id, function (rec) { reconcile(rec, ps.snap); rec.dirty = true; return rec; })
      .then(function (rec) { return ensureJobs(rec); })
      .then(function () { schedule(1500); render(); })
      .catch(function (e) { console.warn('[OneDrive] noteSaved', e); });
  }
  // A photo was taken out of a space. The copy on OneDrive is NOT deleted: it is flagged in inspection.json.
  function photoRemoved(id, photoId) {
    if (!id || !photoId || !configured()) return;
    mutateRec(id, function (rec) {
      var ph = rec.photos[photoId]; if (!ph) return false;
      ph.removed = true; ph.removedAt = new Date().toISOString(); rec.dirty = true; return true;
    }).then(function (hit) { if (hit) { state.metaDirty[id] = state.metaDirty[id] || { data: null, signatures: null, at: now() }; schedule(1500); } })
      .catch(function () {});
  }
  // The finished PDF / Word file: queued for upload to the inspection folder.
  function reportGenerated(id, blob, fileName, mime) {
    if (!id || !blob || !configured()) return;
    blob.arrayBuffer().then(function (buf) {
      var key = 'file:' + id + ':' + fileName;
      return idbPut('originals', key, { bytes: buf, type: mime || blob.type || '', name: fileName, size: buf.byteLength })
        .then(function () { return idbPut('queue', key, { id: key, type: 'file', inspectionId: id, fileName: fileName, mime: mime || blob.type || '', attempts: 0, next: 0, createdAt: now() }); });
    }).then(function () { schedule(500); render(); toast('Report queued for OneDrive'); },
      function (e) { console.warn('[OneDrive] reportGenerated', e); toast('Could not queue the report for OneDrive on this device', 'error'); });
  }

  // ------------------------------------------------------------------ queue processing
  function schedule(ms) { if (state.kick) return; state.kick = setTimeout(function () { state.kick = null; pump(); }, ms || 0); }
  function backoffAt(attempts, retryAfter) {
    var s = Math.min(900, Math.pow(2, Math.min(attempts, 10)) * 5);   // 10 s, 20 s, 40 s ... capped at 15 min
    return now() + Math.max(s, retryAfter || 0) * 1000;
  }
  function counts() {
    return idbAll('queue').then(function (all) {
      var p = 0, f = 0; all.forEach(function (x) { if (x.value.failed) f++; else p++; });
      state.pending = p; state.failed = f; return { pending: p, failed: f };
    });
  }

  function runPhoto(job) {
    return getRec(job.inspectionId).then(function (rec0) {
      var ph0 = rec0.photos[job.photoId];
      if (!ph0 || ph0.status === 'uploaded') return;          // already done (e.g. app closed before the job was cleared)
      return dataFor(job.inspectionId).then(function (data) {
        return bind(job.inspectionId, data || {}).then(function (binding) {
          return idbGet('originals', job.photoId).then(function (orig) {
            if (orig) return { bytes: orig.bytes, type: orig.type, legacy: false };
            // No original on this device (photo pre-dates this feature, or storage was full): upload the copy
            // the app kept and label it honestly as 1600px.
            return Promise.resolve(A.getMedia(job.inspectionId)).then(function (media) {
              var uri = findPhotoData(media, job.photoId);
              var m = /^data:([^;]+);base64,(.*)$/.exec(uri || '');
              if (!m) throw mkErr('PERMANENT', 'Photo data missing on this device');
              var bin = atob(m[2]), u = new Uint8Array(bin.length); for (var i = 0; i < bin.length; i++) u[i] = bin.charCodeAt(i);
              return { bytes: u.buffer, type: m[1], legacy: true };
            });
          }).then(function (src) {
            var fileName = ph0.fileName || (safeName(ph0.label.replace(/ /g, '-') + '_' + stamp(ph0.capturedAt) + '_' + ph0.id.slice(1, 7) + (src.legacy ? '_1600px' : '')) + '.' + extFor(src.type, ph0.originalName));
            var folder = binding.segments.concat(['Photos', ph0.phase]);
            return ensureFolder(folder).then(function () { return uploadFile(folder, fileName, src.bytes, src.type); }).then(function (item) {
              return mutateRec(job.inspectionId, function (rec) {
                var ph = rec.photos[job.photoId]; if (!ph) return;
                ph.status = 'uploaded'; ph.uploadedAt = new Date().toISOString(); ph.fileName = fileName; ph.size = item.size; ph.mimeType = src.type;
                ph.driveItemId = item.id || null; ph.resolution = src.legacy ? 'app-compressed-1600px' : 'original'; ph.folder = folder.join('/');
                rec.dirty = true;
              }).then(function () { if (!src.legacy) return idbDel('originals', job.photoId); });   // free phone storage only after OneDrive confirmed
            });
          });
        });
      });
    });
  }

  function runFile(job) {
    return idbGet('originals', job.id).then(function (orig) {
      if (!orig) return;
      return dataFor(job.inspectionId).then(function (data) {
        return bind(job.inspectionId, data || {}).then(function (binding) {
          return uploadFile(binding.segments, safeName(job.fileName), orig.bytes, job.mime).then(function (item) {
            return mutateRec(job.inspectionId, function (rec) { rec.reports[job.fileName] = { fileName: job.fileName, uploadedAt: new Date().toISOString(), size: item.size }; rec.dirty = true; })
              .then(function () { return idbDel('originals', job.id); });
          });
        });
      });
    });
  }

  function buildJson(rec, data, signatures) {
    var photos = Object.keys(rec.photos).map(function (k) { return rec.photos[k]; })
      .sort(function (a, b) { return String(a.capturedAt).localeCompare(String(b.capturedAt)); })
      .map(function (p) { return { id: p.id, slot: p.slot, label: p.label, phase: p.phase, fileName: p.fileName || null, folder: p.folder || null, originalName: p.originalName, capturedAt: p.capturedAt, uploadStatus: p.status, uploadedAt: p.uploadedAt || null, sizeBytes: p.size || null, mimeType: p.mimeType || null, resolution: p.resolution || null, removedFromReport: !!p.removed, removedAt: p.removedAt || null }; });
    var sigs = {};
    ['preparedBy', 'reviewedBy', 'approvedBy'].forEach(function (k) { var s = signatures && signatures[k]; sigs[k] = { captured: !!s, capturedAt: s ? s.timestamp || null : null }; });
    return JSON.stringify({
      schema: 'hallmark-qaqc-inspection/1',
      inspectionId: rec.id,
      syncedAt: new Date().toISOString(),
      syncModuleVersion: VERSION,
      oneDriveFolder: rec.binding ? rec.binding.segments.join('/') : null,
      contractor: data.contractor || 'HALLMARK',
      client: data.client || '', platform: data.platform || '', lineId: data.lineId || '', refNumber: data.refNumber || '',
      stepLocked: data.stepLocked || [],
      data: data, signatures: sigs, photos: photos,
      reports: Object.keys(rec.reports).map(function (k) { return rec.reports[k]; })
    }, null, 2);
  }

  function syncMeta(id) {
    var meta = state.metaDirty[id];
    var src = meta && meta.data ? Promise.resolve({ data: meta.data, sigs: meta.signatures || {} })
      : Promise.all([dataFor(id), Promise.resolve(A.getMedia ? A.getMedia(id) : null).catch(function () { return null; })]).then(function (r) { return { data: r[0], sigs: r[1] && r[1].signatures || {} }; });
    return src.then(function (s) {
      if (!s.data) { if (state.metaDirty[id] === meta) delete state.metaDirty[id]; return; }   // inspection no longer on this device
      return bind(id, s.data).then(function (binding) {
        return getRec(id).then(function (rec) {
          var json = buildJson(rec, s.data, s.sigs);
          var cmp = json.replace(/"syncedAt": "[^"]*"/, '');          // an unchanged inspection is not re-uploaded every 10 s
          var h = fnv(cmp) + ':' + cmp.length;
          var clear = function () { if (state.metaDirty[id] === meta) delete state.metaDirty[id]; };
          if (rec.jsonHash === h) { return mutateRec(id, function (r) { if (state.metaDirty[id] === meta) r.dirty = false; }).then(clear); }
          return uploadFile(binding.segments, 'inspection.json', new TextEncoder().encode(json).buffer, 'application/json').then(function () {
            return mutateRec(id, function (r) { r.jsonHash = h; r.jsonAt = now(); if (state.metaDirty[id] === meta) r.dirty = false; });
          }).then(clear);
        });
      });
    });
  }

  function pump() {
    if (state.pumping) return Promise.resolve();
    if (!configured() || !signedIn()) { render(); return Promise.resolve(); }
    if (root.navigator && root.navigator.onLine === false) { state.online = false; render(); return Promise.resolve(); }
    state.online = true; state.pumping = true; render();
    var stop = false;
    function handle(e, job) {
      var c = e && e.code;
      if (c === 'AUTH') { state.needsReconnect = true; state.lastError = 'OneDrive sign-in expired. Tap to reconnect; nothing is lost.'; stop = true; return; }
      if (c === 'OFFLINE' || c === 'NETERR') { state.online = false; stop = true; return; }
      if (c === 'FORBIDDEN' || c === 'QUOTA') { state.lastError = e.message; stop = true; return; }
      if (c === 'NOTFOUND') state.ensured = {};          // a folder was removed on OneDrive: re-create it on the next try
      if (!job) { state.lastError = String(e && e.message || e); return; }
      job.attempts = (job.attempts || 0) + 1; job.lastError = String(e && e.message || e);
      if (c === 'PERMANENT') { job.failed = true; state.lastError = job.lastError; } else job.next = backoffAt(job.attempts, e && e.retryAfter);
      return idbPut('queue', job.id, job);
    }
    function loop() {
      if (stop) return Promise.resolve();
      return idbAll('queue').then(function (all) {
        var due = all.map(function (x) { return x.value; }).filter(function (j) { return !j.failed && (j.next || 0) <= now(); })
          .sort(function (a, b) { return (a.type === b.type ? 0 : a.type === 'photo' ? -1 : 1) || a.createdAt - b.createdAt; });
        if (!due.length) return;
        var job = due[0];
        return (job.type === 'photo' ? runPhoto(job) : runFile(job))
          .then(function () { return idbDel('queue', job.id).then(function () { if (!state.metaDirty[job.inspectionId]) state.metaDirty[job.inspectionId] = { data: null, signatures: null, at: now() }; }); },
                function (e) { return handle(e, job); })
          .then(counts).then(function () { render(); return loop(); });
      });
    }
    return loop().then(function () {
      if (stop) return;
      var ids = Object.keys(state.metaDirty);
      if (!ids.length) return;
      var wait = META_INTERVAL_MS - (now() - state.lastMetaAt);
      if (wait > 0) { schedule(wait + 50); return; }
      state.lastMetaAt = now();
      return ids.reduce(function (p, id) { return p.then(function () { return stop ? null : syncMeta(id).catch(function (e) { handle(e, null); }); }); }, Promise.resolve());
    }).catch(function (e) { handle(e, null); }).then(function () {
      state.pumping = false;
      return counts().catch(function () {}).then(function () {
        if (!stop && !state.failed && !state.needsReconnect) state.lastError = '';
        render();
        if (!stop && (state.pending > 0 || Object.keys(state.metaDirty).length)) schedule(META_INTERVAL_MS / 2);
      });
    });
  }

  // Looks for work that a previous session left unfinished (crash, closed app) and resumes it.
  function recover() {
    return idbAll('inspections').then(function (all) {
      return Promise.all(all.map(function (x) {
        var rec = x.value;
        if (rec.dirty && !state.metaDirty[rec.id]) state.metaDirty[rec.id] = { data: null, signatures: null, at: now() };
        return ensureJobs(rec);
      }));
    });
  }

  // Uploads every inspection already stored on this device (done once, by the user, from Settings).
  function syncAllExisting() {
    return Promise.resolve(A.listInspections()).then(function (ids) {
      return ids.reduce(function (p, id) {
        return p.then(function () {
          return Promise.resolve(A.getMedia(id)).then(function (media) {
            var data = A.getInspectionData(id); if (!data) return;
            var ps = snapshotPhotos(media && media.photos || {});
            return mutateRec(id, function (rec) { reconcile(rec, ps.snap); rec.dirty = true; return rec; })
              .then(function (rec) { return ensureJobs(rec); })
              .then(function () { state.metaDirty[id] = { data: data, signatures: media && media.signatures || {}, at: now() }; });
          });
        });
      }, Promise.resolve());
    }).then(function () { schedule(200); });
  }

  function retryFailed() {
    return idbAll('queue').then(function (all) {
      return Promise.all(all.filter(function (x) { return x.value.failed; }).map(function (x) { x.value.failed = false; x.value.next = 0; return idbPut('queue', x.key, x.value); }));
    }).then(function () { state.lastError = ''; schedule(100); });
  }

  // ------------------------------------------------------------------ connection self-test (Settings > Run connection test)
  function selfTest() {
    var seg = [ROOT_FOLDER, '_System', "Connection Test 4''-8A"], name = "test-4''.txt", text = 'Hallmark QAQC connection test ' + new Date().toISOString(), steps = [];
    function step(label, fn, soft) {
      return fn().then(function (v) { steps.push('OK    ' + label); return v; }, function (e) {
        steps.push((soft ? 'WARN  ' : 'FAIL  ') + label + ' - ' + (e && e.message));
        if (!soft) throw e;
      });
    }
    return step('Signed in', function () { return getToken(false); })
      .then(function () { return step('Create folders (names with two single quotes)', function () { return ensureFolder(seg); }); })
      .then(function () { return step('Upload a test file', function () { return uploadFile(seg, name, new TextEncoder().encode(text).buffer, 'text/plain'); }); })
      .then(function () { return step('Read the file back', function () { return graph('GET', itemUrl(seg.concat([name]), '/content')).then(function (r) { if (!r.ok) throw httpFail(r, 'Read back'); }); }, true); })
      .then(function () { return { ok: true, steps: steps }; }, function (e) { return { ok: false, steps: steps, error: e && e.message }; });
  }

  // ------------------------------------------------------------------ automatic renewal (no manual daily sign-in)
  // Microsoft limits browser sign-ins to 24 h. Before that happens (or right after it has), while the app is on its
  // home screen, the sign-in is renewed through the existing Microsoft session. If that is not possible the Reconnect
  // chip stays and one tap fixes it. Never runs while an inspection is open, uploads are running, or offline.
  function autoEnabled() { return lsGet(LS_AUTO) !== false; }
  function autoReconnectCheck() {
    try {
      if (!configured() || !autoEnabled() || state.leaving || state.pumping) return false;
      var a = auth(); if (!a || !a.account || !(a.account.username || a.account.name)) return false;   // never signed in, or disconnected on purpose
      var lapsed = state.needsReconnect || !a.refresh_token;
      var aging = !lapsed && a.signedInAt && now() - a.signedInAt > RENEW_AFTER_MS && state.pending === 0;
      if (!lapsed && !aging) return false;
      if (root.navigator && root.navigator.onLine === false) return false;
      var last = lsGet(LS_SILENT) || {};
      if (last.failed && last.at > (a.signedInAt || 0)) return false;            // Microsoft needs the user: wait for the tap
      if (now() - (last.at || 0) < SILENT_COOLDOWN_MS) return false;            // never loop
      if (!A || !A.safeToLeave || !A.safeToLeave()) return false;
      lsSet(LS_SILENT, { at: now(), failed: false, started: true });   // recorded NOW (synchronously) so a second trigger can never start a second attempt
      startSignIn({ silent: true }).catch(function () {});
      return true;
    } catch (e) { return false; }
  }

  // ------------------------------------------------------------------ UI
  function alertBox(title, html) { return A && A.alert ? Promise.resolve(A.alert(title, html)) : Promise.resolve(); }

  function status() {
    if (!configured()) return { kind: 'off', text: '' };
    if (!signedIn() || state.needsReconnect) return state.needsReconnect ? { kind: 'reconnect', text: 'Reconnect OneDrive' } : { kind: 'signedout', text: 'OneDrive not connected' };
    if (state.failed) return { kind: 'error', text: state.failed + ' upload' + (state.failed === 1 ? '' : 's') + ' need attention' };
    if (!state.online) return { kind: 'offline', text: 'Offline' + (state.pending ? ' \u00b7 ' + state.pending + ' queued' : '') };
    if (state.pumping || state.pending) return { kind: 'syncing', text: 'Syncing\u2026' + (state.pending ? ' ' + state.pending + ' pending' : '') };
    if (Object.keys(state.metaDirty).length) return { kind: 'syncing', text: 'Syncing\u2026' };
    return { kind: 'ok', text: '\u2713 Synced' };
  }

  function render() {
    try {
      var s = status(), d = root.document;
      var chip = d.getElementById('odChip');
      if (chip) {
        if (s.kind === 'off') chip.style.display = 'none';
        else { chip.style.display = 'inline-flex'; chip.className = 'od-chip od-' + s.kind; chip.setAttribute('role', 'status'); chip.innerHTML = '<i></i><span>' + esc(s.text) + '</span>'; }
      }
      var box = d.getElementById('odSettings');
      if (box) {
        var h = settingsHtml(s);
        if (h !== state.lastHtml || !box.firstChild) {     // do not rebuild identical markup (keeps taps from being lost)
          state.lastHtml = h; box.innerHTML = h;
          Array.prototype.forEach.call(box.querySelectorAll('[data-od]'), function (b) { b.onclick = function () { action(b.getAttribute('data-od')); }; });
        }
      }
    } catch (e) { /* UI problems must never affect syncing or the app */ }
  }

  function settingsHtml(s) {
    var a = auth(), h = '';
    h += '<div class="settings-info-row"><span>Status</span><span class="od-st od-' + s.kind + '">' + esc(s.kind === 'off' ? 'Not set up' : s.text) + '</span></div>';
    if (signedIn() && a && a.account && (a.account.username || a.account.name)) h += '<div class="settings-info-row"><span>Account</span><span style="max-width:170px;overflow:hidden;text-overflow:ellipsis;">' + esc(a.account.username || a.account.name) + '</span></div>';
    if (configured()) h += '<div class="settings-info-row"><span>Queued uploads</span><span>' + state.pending + '</span></div>';
    if (state.lastError) h += '<div class="od-err">' + esc(state.lastError) + '</div>';
    if (!configured()) {
      h += '<div class="od-note">OneDrive sync is not set up on this device. An administrator enters the Azure Client ID and Tenant ID once.</div>';
      h += '<button class="btn-admin-action" data-od="setup">Set up OneDrive (Admin)</button>';
    } else if (!signedIn()) {
      h += '<button class="btn-admin-action" data-od="signin">' + (state.needsReconnect ? 'Reconnect OneDrive' : 'Connect to OneDrive') + '</button>';
      h += '<button class="btn-admin-action" data-od="setup">Change Client / Tenant ID (Admin)</button>';
    } else {
      h += '<button class="btn-admin-action" data-od="now">Sync now</button>';
      h += '<button class="btn-admin-action" data-od="all">Upload inspections already on this device</button>';
      if (state.failed) h += '<button class="btn-admin-action" data-od="retry">Retry ' + state.failed + ' failed upload' + (state.failed === 1 ? '' : 's') + '</button>';
      h += '<button class="btn-admin-action" data-od="auto">Automatic sign-in renewal: ' + (autoEnabled() ? 'ON' : 'OFF') + '</button>';
      h += '<button class="btn-admin-action" data-od="test">Run connection test</button>';
      h += '<button class="btn-admin-action" data-od="signout">Disconnect this device</button>';
    }
    return h;
  }

  function action(name) {
    if (name === 'signin') return startSignIn().catch(function (e) { toast(e.message, 'error'); });
    if (name === 'now') { state.lastMetaAt = 0; schedule(0); toast('Syncing\u2026'); return; }
    if (name === 'retry') return retryFailed();
    if (name === 'auto') { lsSet(LS_AUTO, !autoEnabled()); state.lastHtml = ''; render(); return; }
    if (name === 'signout') {
      return Promise.resolve(A.confirm('Disconnect OneDrive?', 'Queued uploads stay on this device and resume when you connect again. Nothing already on OneDrive is removed.', 'Cancel', 'Disconnect')).then(function (ok) { if (ok) signOut(); });
    }
    if (name === 'all') {
      return Promise.resolve(A.confirm('Upload existing inspections?', 'Every inspection stored on this device will be uploaded to OneDrive. Photos taken before this update are uploaded at the size the app stored them (1600 px).', 'Cancel', 'Upload')).then(function (ok) {
        if (!ok) return; toast('Queuing inspections\u2026');
        return syncAllExisting().then(function () { toast('Inspections queued', 'success'); }, function (e) { toast('Could not queue: ' + (e && e.message), 'error'); });
      });
    }
    if (name === 'test') {
      toast('Testing OneDrive\u2026');
      return selfTest().then(function (r) {
        return alertBox(r.ok ? 'OneDrive test passed' : 'OneDrive test failed', '<pre style="white-space:pre-wrap;text-align:left;font-size:12px;margin:0;">' + esc(r.steps.join('\n') + (r.error ? '\n\n' + r.error : '')) + '</pre>');
      });
    }
    if (name === 'setup') return openSetup();
  }

  function openSetup() {
    var c = config();
    return Promise.resolve(A.admin ? A.admin() : true).then(function (ok) {
      if (!ok) return;
      A.openModal(
        '<div class="modal-title">OneDrive set-up</div>' +
        '<div class="modal-message">Enter the values from the Azure app registration (platform: Single-page application). There is no client secret.<br><br>Redirect URI to register in Azure:<br><b style="word-break:break-all;user-select:text;-webkit-user-select:text;">' + esc(redirectUri()) + '</b></div>' +
        '<input class="modal-input" id="odClient" placeholder="Application (client) ID" autocomplete="off" autocapitalize="off" spellcheck="false" value="' + esc(c.clientId) + '">' +
        '<input class="modal-input" id="odTenant" placeholder="Directory (tenant) ID" autocomplete="off" autocapitalize="off" spellcheck="false" value="' + esc(c.tenant) + '">' +
        '<div class="modal-error" id="odSetupErr" style="display:none;"></div>' +
        '<div class="modal-btn-row"><button class="modal-btn cancel" id="odCancel">Cancel</button><button class="modal-btn confirm" id="odSave">Save</button></div>');
      var d = root.document;
      d.getElementById('odCancel').onclick = function () { A.closeModal(); };
      d.getElementById('odSave').onclick = function () {
        var cid = d.getElementById('odClient').value.trim(), tid = d.getElementById('odTenant').value.trim(), er = d.getElementById('odSetupErr');
        var guid = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
        if (!guid.test(cid)) { er.textContent = 'Client ID must look like 00000000-0000-0000-0000-000000000000.'; er.style.display = 'block'; return; }
        if (!(guid.test(tid) || /^[a-z0-9-]+(\.[a-z0-9-]+)+$/i.test(tid))) { er.textContent = 'Tenant must be the Directory (tenant) ID, or a domain such as company.onmicrosoft.com.'; er.style.display = 'block'; return; }
        var changed = cid.toLowerCase() !== c.clientId.toLowerCase() || tid.toLowerCase() !== c.tenant.toLowerCase();
        lsSet(LS_CONFIG, { clientId: cid, tenant: tid });
        if (changed) { lsDel(LS_AUTH); state.ensured = {}; state.needsReconnect = false; }
        A.closeModal(); render(); toast('Saved. Tap "Connect to OneDrive" in Settings.', 'success');
      };
    });
  }

  function injectStyles() {
    if (root.document.getElementById('odStyles')) return;
    var st = root.document.createElement('style'); st.id = 'odStyles';
    st.textContent =
      '.od-chip{align-items:center;gap:6px;height:36px;padding:0 11px;border-radius:18px;font-size:12px;font-weight:700;border:1px solid var(--line);background:var(--surface-2);color:var(--text);cursor:pointer;white-space:nowrap;max-width:46vw;}' +
      '.od-chip span{overflow:hidden;text-overflow:ellipsis;}.od-chip i{width:8px;height:8px;border-radius:50%;background:var(--text-dim);flex-shrink:0;}' +
      '.od-ok i{background:var(--success);}.od-syncing i{background:#2F6FE4;animation:odp 1s ease-in-out infinite;}.od-offline i,.od-signedout i{background:var(--warning);}.od-reconnect i,.od-error i{background:var(--error);}' +
      '.od-reconnect,.od-error{border-color:rgba(239,68,68,.45);}' +
      '@keyframes odp{0%,100%{opacity:.35}50%{opacity:1}}@media (prefers-reduced-motion:reduce){.od-syncing i{animation:none}}' +
      '.od-st.od-ok{color:var(--success)}.od-st.od-reconnect,.od-st.od-error{color:var(--error)}.od-st.od-offline,.od-st.od-signedout{color:var(--warning)}' +
      '.od-err{font-size:12px;color:var(--error);margin:8px 0;line-height:1.4}.od-note{font-size:12px;color:var(--text-dim);margin:8px 0 10px;line-height:1.45}' +
      '@media (max-width:420px){.od-chip{padding:0 9px;max-width:40vw}}';
    root.document.head.appendChild(st);
  }

  // ------------------------------------------------------------------ lifecycle
  // adapter = { toast, alert, confirm, admin, openModal, closeModal, openSettings, flush, persistMedia,
  //             getReturnState, restore, getInspectionData(id), getMedia(id), listInspections(), safeToLeave(), navigate(url) [optional] }
  function init(adapter) {
    if (state.started) return; state.started = true;
    A = adapter;
    injectStyles();
    var chip = root.document.getElementById('odChip');
    if (chip) chip.onclick = function () {
      var s = status();
      if (s.kind === 'reconnect' || s.kind === 'signedout') action('signin'); else { try { A.openSettings(); } catch (e) {} }
    };
    root.addEventListener('online', function () { state.online = true; schedule(500); render(); setTimeout(autoReconnectCheck, 2000); });
    root.addEventListener('offline', function () { state.online = false; render(); });
    root.document.addEventListener('visibilitychange', function () { if (!root.document.hidden) { schedule(300); setTimeout(autoReconnectCheck, 1500); } });
    state.timer = setInterval(function () {
      if (root.document.hidden) return;
      counts().then(function () { if (autoReconnectCheck()) return; if (state.pending || Object.keys(state.metaDirty).length) schedule(0); else render(); }).catch(function () {});
    }, META_INTERVAL_MS);
    root.addEventListener('beforeunload', function (e) { if (state.pumping && !state.leaving) { e.preventDefault(); e.returnValue = ''; } });
    handleRedirect().then(function (signedNow) {
      return Promise.resolve(configured() ? recover() : null).catch(function () {}).then(counts).then(function () {
        render();
        if (signedNow) {
          var ret = lsGet(LS_RETURN); lsDel(LS_RETURN);
          if (ret && A.restore) { try { A.restore(ret); } catch (e) {} }
        }
        if (autoReconnectCheck()) return;      // a silent renewal is starting: the page is about to hand over to Microsoft and come straight back
        if (configured() && (state.needsReconnect || (!signedIn() && state.pending))) toast('OneDrive needs to be reconnected (Settings)', 'warning');
        schedule(1000);
      });
    }).catch(function (e) { console.warn('[OneDrive] init', e); });
  }

  root.OneDriveSync = {
    version: VERSION, init: init, newPhotoId: newPhotoId, stashOriginal: stashOriginal, noteSaved: noteSaved,
    photoRemoved: photoRemoved, reportGenerated: reportGenerated, sync: function () { schedule(0); },
    syncAllExisting: syncAllExisting, selfTest: selfTest, render: render,
    _safeName: safeName, _status: status, _state: state, _pump: pump, _handleRedirect: handleRedirect, _startSignIn: startSignIn,
    _redirectUri: redirectUri, _signOut: signOut, _config: config, _autoCheck: autoReconnectCheck
  };
})(typeof window !== 'undefined' ? window : globalThis);
