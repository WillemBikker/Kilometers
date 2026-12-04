/* Lokale koppelingen voor de Kilometerregistratie-app.
   Vervangt wat de app op claude.ai van Claude kreeg:
   - opslag: localStorage (in de app zelf), foto's in IndexedDB
   - downloads: gewoon downloaden via de browser
   - foto uitlezen: Anthropic API met eigen sleutel (optioneel)
   - Outlook: niet beschikbaar */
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
      var blob = o.data instanceof Blob ? o.data : new Blob([o.data]);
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

  window.claude = {
    use: function(n){
      if (n === 'downloads') return Promise.resolve(downloads);
      if (n === 'assets') return Promise.resolve(assets);
      if (n === 'sample') return Promise.resolve(sample);
      return Promise.resolve(null); // db, user, mcp: niet lokaal
    }
  };
})();
