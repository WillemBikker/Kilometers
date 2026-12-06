/* Lokale koppelingen voor de Kilometerregistratie-app.
   Vervangt wat de app op claude.ai van Claude kreeg:
   - opslag: localStorage (in de app zelf), foto's in IndexedDB
   - downloads: gewoon downloaden via de browser
   - foto uitlezen: Anthropic API met eigen sleutel (optioneel)
   - Outlook-agenda: Microsoft Graph met eigen app-registratie */
(function(){
  window.KM_LOCAL = true;
  window.KM_BLOB = './_blob/';
  var MODEL = 'claude-haiku-5-5';

  try { if (navigator.storage && navigator.storage.persist) navigator.storage.persist(); } catch (e) {}
  if ('serviceWorker' in navigator) {
    window.addEventListener('load', function(){ navigator.serviceWorker.register('./sw.js').catch(function(){}); });
  }

  /* ---------- foto's in IndexedDB ---------- */
  function idb(){
    return new Promise(function(ok, no){
      var r = indexedDB.open('km-fotos', 1);
      r.onupgradeneeded = function(){ r.result.createObjectStore('blobs'); };
      r.onsuccess = function(){ ok(r.result); };
      r.onerror = function(){ no(r.error); };
    });
  }
  window.KM_gedeeld = function(){
    return idb().then(function(db){
      return new Promise(function(ok){
        var tx = db.transaction('blobs', 'readwrite'), st = tx.objectStore('blobs'), g = st.get('__gedeeld');
        g.onsuccess = function(){ var b = g.result || null; if (b) st.delete('__gedeeld'); tx.oncomplete = function(){ ok(b); }; };
        g.onerror = function(){ ok(null); };
      });
    }).catch(function(){ return null; });
  };
  var assets = {
    upload: function(blob){
      var id = 'f' + Date.now().toString(36) + Math.random().toString(36).slice(2, 6);
      return idb().then(function(db){
        return new Promise(function(ok, no){
          var tx = db.transaction('blobs', 'readwrite');
          tx.objectStore('blobs').put(blob, id);
          tx.oncomplete = function(){ ok({ id: id }); };
          tx.onerror = function(){ no(tx.error); };
        });
      });
    }
  };

  /* ---------- downloaden ---------- */
  var downloads = {
    save: function(o){
      var blob = o.data instanceof Blob ? o.data : new Blob([o.data], {type: /\.json$/i.test(o.filename||'') ? 'application/json' : 'application/octet-stream'});
      var url = URL.createObjectURL(blob), a = document.createElement('a');
      a.href = url; a.download = o.filename; document.body.appendChild(a); a.click(); a.remove();
      setTimeout(function(){ URL.revokeObjectURL(url); }, 10000);
      return Promise.resolve(true);
    }
  };

  /* ---------- foto uitlezen via Anthropic ---------- */
  function key(){ try { return localStorage.getItem('km-key') || ''; } catch (e) { return ''; } }
  function b64(blob){
    return new Promise(function(ok, no){
      var fr = new FileReader();
      fr.onload = function(){ ok(String(fr.result).split(',')[1]); };
      fr.onerror = function(){ no(fr.error); };
      fr.readAsDataURL(blob);
    });
  }
  async function ask(k, content, signal, maxTokens){
    var res = await fetch('https://api.anthropic.com/v1/messages', {
      method: 'POST', signal: signal,
      headers: {
        'content-type': 'application/json',
        'x-api-key': k,
        'anthropic-version': '2023-06-01',
        'anthropic-dangerous-direct-browser-access': 'true'
      },
      body: JSON.stringify({ model: MODEL, max_tokens: maxTokens || 600, messages: [{ role: 'user', content: content }] })
    });
    var j = await res.json().catch(function(){ return null; });
    if (!res.ok) {
      var m = j && j.error && j.error.message || ('HTTP ' + res.status);
      var code = res.status === 401 ? 'not_granted' : res.status === 429 ? 'rate_limited' : 'api';
      throw { code: code, message: m };
    }
    return (j.content || []).filter(function(c){ return c.type === 'text'; }).map(function(c){ return c.text; }).join('');
  }
  var sample = {
    limits: async function(){ return { images: !!key() }; },
    json: async function(prompt, opts){
      var k = key(); if (!k) throw { code: 'not_granted' };
      var content = [];
      for (var i = 0; opts && opts.images && i < opts.images.length; i++) {
        var b = opts.images[i];
        content.push({ type: 'image', source: { type: 'base64', media_type: b.type && /^image\/(jpeg|png|webp|gif)$/.test(b.type) ? b.type : 'image/jpeg', data: await b64(b) } });
      }
      content.push({ type: 'text', text: prompt });
      var t = await ask(k, content, opts && opts.signal);
      var m = t.match(/\{[\s\S]*\}/); if (!m) throw { code: 'parse' };
      return JSON.parse(m[0]);
    }
  };
  window.KM_testKey = async function(k){
    if (!k) throw new Error('vul eerst een sleutel in');
    try { await ask(k, [{ type: 'text', text: 'Antwoord alleen met: ok' }], null, 5); }
    catch (e) { throw new Error(e && e.message || 'onbekende fout'); }
  };


  /* ---------- Outlook-agenda via Microsoft Graph (OAuth met PKCE) ---------- */
  var MS = {
    get: function(k){ try { return localStorage.getItem('km-ms-' + k) || ''; } catch (e) { return ''; } },
    set: function(k, v){ try { if (v === null) localStorage.removeItem('km-ms-' + k); else localStorage.setItem('km-ms-' + k, v); } catch (e) {} }
  };
  var fout = '';
  function redirectUri(){ return location.origin + location.pathname.replace(/index\.html$/, ''); }
  function authBase(t){ return 'https://login.microsoftonline.com/' + encodeURIComponent(t || 'organizations') + '/oauth2/v2.0/'; }
  function rnd(n){ var a = new Uint8Array(n); crypto.getRandomValues(a); return b64url(a); }
  function b64url(buf){ var s = ''; var a = new Uint8Array(buf); for (var i = 0; i < a.length; i++) s += String.fromCharCode(a[i]); return btoa(s).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, ''); }
  var SCOPE = 'openid profile offline_access User.Read Calendars.Read Files.ReadWrite';
  async function tokenCall(params){
    var c = MS.get('client'), t = MS.get('tenant');
    params.client_id = c; params.scope = SCOPE;
    var res = await fetch(authBase(t) + 'token', { method: 'POST', headers: { 'content-type': 'application/x-www-form-urlencoded' }, body: new URLSearchParams(params) });
    var j = await res.json().catch(function(){ return {}; });
    if (!res.ok || !j.access_token) throw { code: 'ms_login', message: j.error_description || j.error || ('HTTP ' + res.status) };
    MS.set('at', j.access_token); MS.set('exp', String(Date.now() + (j.expires_in - 120) * 1000));
    if (j.refresh_token) MS.set('rt', j.refresh_token);
    try { var pl = JSON.parse(atob((j.id_token || '').split('.')[1].replace(/-/g, '+').replace(/_/g, '/'))); if (pl.name || pl.preferred_username) MS.set('naam', pl.name || pl.preferred_username); } catch (e) {}
    return j.access_token;
  }
  var klaar = (async function(){
    var q = new URLSearchParams(location.search);
    if (!q.get('code') && !q.get('error')) return;
    var st = sessionStorage.getItem('km-ms-state'), ver = sessionStorage.getItem('km-ms-ver');
    history.replaceState(null, '', redirectUri() + location.hash);
    if (q.get('error')) { fout = q.get('error_description') || q.get('error'); return; }
    if (!st || q.get('state') !== st) { fout = 'ongeldige terugkeer van Microsoft'; return; }
    try { await tokenCall({ grant_type: 'authorization_code', code: q.get('code'), redirect_uri: redirectUri(), code_verifier: ver }); fout = ''; }
    catch (e) { fout = e.message || 'onbekende fout'; }
    sessionStorage.removeItem('km-ms-state'); sessionStorage.removeItem('km-ms-ver');
    try { sessionStorage.setItem('km-ms-terug', '1'); } catch (e) {}
  })();
  async function token(){
    await klaar;
    if (MS.get('at') && +MS.get('exp') > Date.now()) return MS.get('at');
    if (MS.get('rt')) { try { return await tokenCall({ grant_type: 'refresh_token', refresh_token: MS.get('rt') }); } catch (e) { MS.set('rt', null); } }
    throw { code: 'ms_login' };
  }
  window.KM_ms = {
    config: function(){ return { client: MS.get('client'), tenant: MS.get('tenant') || 'organizations', redirect: redirectUri() }; },
    status: function(){ return { verbonden: !!MS.get('rt') || (!!MS.get('at') && +MS.get('exp') > Date.now()), naam: MS.get('naam'), fout: fout }; },
    login: async function(client, tenant){
      MS.set('client', client); MS.set('tenant', tenant || 'organizations');
      var ver = rnd(48), st = rnd(16);
      var ch = b64url(await crypto.subtle.digest('SHA-256', new TextEncoder().encode(ver)));
      sessionStorage.setItem('km-ms-state', st); sessionStorage.setItem('km-ms-ver', ver);
      location.href = authBase(tenant) + 'authorize?' + new URLSearchParams({ client_id: client, response_type: 'code', redirect_uri: redirectUri(), response_mode: 'query', scope: SCOPE, state: st, code_challenge: ch, code_challenge_method: 'S256', prompt: 'select_account' });
    },
    klaar: klaar,
    graph: async function(path, opts){
      var at = await token(); opts = opts || {}; opts.headers = Object.assign({ Authorization: 'Bearer ' + at }, opts.headers || {});
      var res = await fetch(path.indexOf('https://') === 0 ? path : 'https://graph.microsoft.com/v1.0' + path, opts);
      if (res.status === 401) { MS.set('at', null); throw { code: 'ms_login' }; }
      return res;
    },
    logout: function(){ ['at', 'exp', 'rt', 'naam'].forEach(function(k){ MS.set(k, null); }); }
  };
  var mcp = {
    callTool: async function(server, tool, args){
      var at = await token();
      var u = 'https://graph.microsoft.com/v1.0/me/calendarView?' + new URLSearchParams({
        startDateTime: new Date(args.afterDateTime).toISOString(), endDateTime: new Date(args.beforeDateTime).toISOString(),
        '$top': String(args.limit || 25), '$orderby': 'start/dateTime',
        '$select': 'subject,location,attendees,organizer,isAllDay,isCancelled,start,end'
      });
      var res = await fetch(u, { headers: { Authorization: 'Bearer ' + at, Prefer: 'outlook.timezone="Europe/Amsterdam"' } });
      if (res.status === 401) { MS.set('at', null); throw { code: 'ms_login' }; }
      if (!res.ok) throw { code: 'ms_fout' };
      var j = await res.json();
      var ev = (j.value || []).map(function(e){
        var loc = e.location || {}, adr = loc.address || {};
        var adres = [adr.street, [adr.postalCode, adr.city].filter(Boolean).join(' ')].filter(Boolean).join(', ');
        return {
          subject: e.subject || '', isAllDay: !!e.isAllDay, isCancelled: !!e.isCancelled,
          location: [loc.displayName, adres && (loc.displayName || '').indexOf(adres) < 0 ? adres : ''].filter(Boolean).join(', '),
          attendees: (e.attendees || []).map(function(a){ return a.emailAddress && a.emailAddress.address || ''; }).filter(Boolean),
          organizer: e.organizer && e.organizer.emailAddress && e.organizer.emailAddress.address || '',
          start: { dateTime: e.start && e.start.dateTime || '' }, end: { dateTime: e.end && e.end.dateTime || '' }
        };
      });
      return { content: [{ type: 'text', text: JSON.stringify(ev) }] };
    }
  };

  window.claude = {
    use: function(n){
      if (n === 'downloads') return Promise.resolve(downloads);
      if (n === 'assets') return Promise.resolve(assets);
      if (n === 'sample') return Promise.resolve(sample);
      if (n === 'mcp') return klaar.then(function(){ return MS.get('client') && (MS.get('rt') || MS.get('at')) ? mcp : null; });
      return Promise.resolve(null); // db, user: niet lokaal
    }
  };
})();
