/* SAFIM Insight — accesso Microsoft e lettura dati da SharePoint (Microsoft Graph).
   Nessun dato finanziario è contenuto in questa pagina né salvato sul telefono:
   i numeri vengono letti a ogni apertura, solo in memoria, con i permessi dell'utente. */
(function () {
  'use strict';
  const CFG = {
    clientId: 'd95bdee2-0966-4d04-8ed1-1c98089bcdb8',
    tenant: 'b81f5519-54a2-4ba4-99fa-d372bf5a1a82',
    site: 'safimspa365.sharepoint.com,cc6e3936-6e1e-4e14-9989-491d6422ac5d,9a182206-b9c8-4cb0-a47a-4c4ed25e6c01',
    lists: {
      dati: '77f68906-fe35-4511-9380-e690684ea818',
      voci: '7b1d8505-534c-442c-99db-4f9e7e117d16',
      cdc: 'd6645e31-cef0-4aec-b2f3-cd53ea6abd98',
      accessi: '4a512412-9500-496c-a5d0-fa20c362ef84'
    },
    scopes: ['Sites.Read.All']
  };
  const $ = id => document.getElementById(id);
  const redirectUri = location.origin + location.pathname.replace(/index\.html$/, '');

  /* ---------- animazione di apertura (identica all'anteprima) ---------- */
  window.intro = function (ready) {
    const sp = $('splash'), ph = $('app');
    ph.classList.add('intro'); ph.classList.remove('reveal'); sp.classList.remove('map', 'run', 'out');
    sp.style.display = 'grid'; $('scr').setAttribute('width', '0'); void sp.offsetWidth; sp.classList.add('map');
    let done = false, asked = false; const timers = []; const T0 = 9.2; try { window.tour && window.tour(); } catch (e) {}
    timers.push(setTimeout(() => { sp.classList.add('run'); timers.push(setTimeout(() => { try { document.getElementById('sca').beginElement() } catch (e) { $('scr').setAttribute('width', '490') } }, 350)) }, T0 * 1000));
    const finish = () => { if (done) return; done = true; timers.forEach(clearTimeout); $('loadmsg').classList.remove('on'); sp.classList.add('out'); ph.classList.remove('intro'); ph.classList.add('reveal'); setTimeout(() => { sp.style.display = 'none' }, 560) };
    const end = () => { if (asked) return; asked = true; const t = setTimeout(() => $('loadmsg').classList.add('on'), 400); ready.then(() => { clearTimeout(t); finish() }, () => { clearTimeout(t) }) };
    sp.onclick = end; timers.push(setTimeout(end, (T0 + 4.6) * 1000));
  };

  /* ---------- schermata di accesso / messaggi ---------- */
  function gate(title, text, btnLabel, onBtn, showSwitch) {
    $('splash').style.display = 'none';
    $('gateT').textContent = title; $('gateP').textContent = text;
    $('gateBtnL').textContent = btnLabel || 'Accedi con Microsoft';
    $('gateBtn').style.display = onBtn ? 'flex' : 'none';
    $('gateBtn').onclick = onBtn;
    $('gateBtn2').style.display = showSwitch ? 'flex' : 'none';
    $('gateBtn2').onclick = () => logout();
    $('gate').classList.add('on');
  }

  if (!window.msal) { gate('Impossibile avviare', 'Il componente di accesso Microsoft non si è caricato. Controlla la connessione e riapri l\'app.', 'Riprova', () => location.reload()); return; }
  const pca = new msal.PublicClientApplication({
    auth: { clientId: CFG.clientId, authority: 'https://login.microsoftonline.com/' + CFG.tenant, redirectUri, postLogoutRedirectUri: redirectUri, navigateToLoginRequestUrl: false },
    cache: { cacheLocation: 'localStorage' } // solo i "gettoni" di accesso Microsoft, mai i dati
  });
  let account = null;

  const login = () => pca.loginRedirect({ scopes: CFG.scopes, prompt: 'select_account' });
  function logout() { try { pca.logoutRedirect({ account }) } catch (e) { localStorage.clear(); location.reload() } }
  window.__logout = logout;

  async function token() {
    try { return (await pca.acquireTokenSilent({ scopes: CFG.scopes, account })).accessToken; }
    catch (e) { await pca.acquireTokenRedirect({ scopes: CFG.scopes, account }); throw e; }
  }

  async function graphAll(tok, path) {
    let url = 'https://graph.microsoft.com/v1.0' + path, out = [];
    while (url) {
      const r = await fetch(url, { headers: { Authorization: 'Bearer ' + tok }, cache: 'no-store' });
      if (!r.ok) { const e = new Error('graph ' + r.status); e.status = r.status; throw e; }
      const j = await r.json(); out = out.concat(j.value || []); url = j['@odata.nextLink'];
    }
    return out;
  }
  const items = (tok, list, fields) => graphAll(tok, `/sites/${CFG.site}/lists/${list}/items?$top=999&$expand=fields($select=${fields})`).then(v => v.map(x => x.fields));

  async function load() {
    const tok = await token();
    const email = (account.username || '').toLowerCase();
    const acc = await items(tok, CFG.lists.accessi, 'Title,Nome,Ruolo,CDC');
    const me = acc.find(a => String(a.Title || '').trim().toLowerCase() === email);
    if (!me) { const e = new Error('noaccess'); e.noaccess = true; throw e; }
    const [voci, cdc, dati] = await Promise.all([
      items(tok, CFG.lists.voci, 'Title,Codice,Ordine,Totale'),
      items(tok, CFG.lists.cdc, 'Title,Ordine'),
      items(tok, CFG.lists.dati, 'Scenario,Anno,MeseNum,CDC,Valori')
    ]);
    voci.sort((a, b) => a.Ordine - b.Ordine); cdc.sort((a, b) => a.Ordine - b.Ordine);
    const anno = Math.max(...dati.filter(d => d.Scenario === 'Consuntivo').map(d => d.Anno));
    const SC = { ['Consuntivo' + anno]: 'A', ['Budget' + anno]: 'B', ['Consuntivo' + (anno - 1)]: 'H' };
    const all = String(me.CDC || '').trim().toUpperCase() === 'TUTTI';
    const allowed = all ? null : String(me.CDC || '').split(/[;,\n]+/).map(s => s.trim().toUpperCase()).filter(Boolean);
    const ok = c => all || allowed.includes(c.toUpperCase());
    const n = voci.length, data = { A: {}, B: {}, H: {} };
    let last = 0;
    for (const d of dati) {
      const k = SC[d.Scenario + d.Anno]; if (!k || !ok(d.CDC)) continue;
      const M = data[k][d.CDC] || (data[k][d.CDC] = Array.from({ length: 12 }, () => new Array(n).fill(0)));
      let v = []; try { v = JSON.parse(d.Valori || '[]') } catch (e) {}
      M[d.MeseNum - 1] = Array.from({ length: n }, (_, i) => +v[i] || 0);
      if (k === 'A' && d.MeseNum > last) last = d.MeseNum;
    }
    const D = {
      voci: voci.map(v => [v.Codice, v.Title, v.Totale ? 1 : 0]),
      cdc: cdc.map(c => c.Title).filter(c => ok(c) && data.A[c]),
      last, data
    };
    if (!D.cdc.length || !last) { const e = new Error('nodata'); e.nodata = true; throw e; }
    const nome = me.Nome || account.name || email;
    const w = nome.trim().split(/\s+/);
    const USER = { nome, email, ruolo: me.Ruolo || '', siti: all ? 'TUTTI' : D.cdc.slice(), iniziali: ((w[0] || '')[0] + ((w[1] || '')[0] || '')).toUpperCase() };
    return { D, USER };
  }
  window.__reload = load;

  function fail(e) {
    if (e && e.noaccess) gate('Accesso non abilitato', `L'account ${account.username} non è ancora abilitato a SAFIM Insight. Chiedi l'abilitazione al controllo di gestione.`, null, null, true);
    else if (e && e.nodata) gate('Nessun dato disponibile', 'Per i siti a te abilitati non ci sono ancora dati pubblicati.', 'Riprova', () => location.reload(), true);
    else if (e && (e.status === 401 || e.status === 403)) gate('Permessi insufficienti', 'Il tuo account non ha i permessi di lettura sui dati. Chiedi l\'abilitazione al controllo di gestione.', 'Riprova', () => location.reload(), true);
    else if (e && /interaction_in_progress|redirect/i.test(String(e.errorCode || e.message))) { /* reindirizzamento in corso */ }
    else gate('Impossibile caricare i dati', 'Controlla la connessione e riprova.', 'Riprova', () => location.reload(), true);
  }

  (async () => {
    try {
      await pca.initialize();
      const r = await pca.handleRedirectPromise();
      account = (r && r.account) || pca.getAllAccounts()[0] || null;
    } catch (e) { gate('Accesso non riuscito', 'Riprova ad accedere con il tuo account aziendale.', 'Accedi con Microsoft', login); return; }
    if (!account) { gate('Conto economico SAFIM', 'Accedi con il tuo account aziendale Microsoft per vedere i dati dei siti a te abilitati.', 'Accedi con Microsoft', login); return; }
    pca.setActiveAccount(account);
    try { const n = String(account.name || '').trim().split(/\s+/)[0]; if (n) { $('welc').textContent = n; $('welcG').textContent = n; } } catch (e) {}
    const p = load();
    intro(p);
    try { const { D, USER } = await p; window.__boot(D, USER); }
    catch (e) { fail(e); }
  })();
})();
