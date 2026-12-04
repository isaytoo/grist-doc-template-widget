// Outils communs des essais de la bibliothèque : un vrai Grist (Docker local, GRIST_TEST_LOGIN=1), un Chrome sans écran
// piloté par le protocole DevTools, de vrais clics dans le cadre du widget, et le relevé de TOUTES les requêtes du widget
// (pour vérifier qu'il n'appelle rien hors du serveur Grist) et de ses erreurs JavaScript.
const { spawn } = require('child_process'), http = require('http'), fs = require('fs'), path = require('path'), os = require('os');
const GRIST = process.env.GRIST || 'http://127.0.0.1:8586', CLE = process.env.GRIST_CLE;
const TMP = fs.mkdtempSync(path.join(os.tmpdir(), 'bibliotheque-'));
const TYPES = { '.html': 'text/html; charset=utf-8', '.js': 'text/javascript; charset=utf-8', '.css': 'text/css', '.json': 'application/json', '.svg': 'image/svg+xml', '.png': 'image/png' };
const pause = ms => new Promise(r => setTimeout(r, ms));
let ko = 0;
const ok = (c, m, detail) => { console.log((c ? '✓ ' : '✗ ') + m + (c || detail === undefined ? '' : ' — ' + JSON.stringify(detail))); if (!c) ko++; };
const api = async (chemin, corps, methode) => {
  const r = await fetch(GRIST + '/api' + chemin, { method: methode || (corps ? 'POST' : 'GET'), headers: { Authorization: 'Bearer ' + CLE, 'Content-Type': 'application/json' }, body: corps ? JSON.stringify(corps) : undefined });
  const t = await r.text(); if (!r.ok) throw new Error(chemin + ' : ' + r.status + ' ' + t.slice(0, 200)); return t ? JSON.parse(t) : null;
};
const sql = async (doc, q) => (await api('/docs/' + doc + '/sql?q=' + encodeURIComponent(q))).records.map(r => r.fields);

// Le dossier du widget, servi en local : renvoie son origine
function servir(racine) {
  const serveur = http.createServer((q, r) => {
    const f = path.join(racine, decodeURIComponent(q.url.split('?')[0]));
    if (!f.startsWith(racine)) { r.writeHead(403); r.end(); return; }
    fs.readFile(f, (e, d) => { if (e) { r.writeHead(404); r.end(); return; } r.writeHead(200, { 'Content-Type': TYPES[path.extname(f)] || 'application/octet-stream' }); r.end(d); });
  });
  return new Promise(ok => serveur.listen(0, '127.0.0.1', () => ok({ origine: 'http://127.0.0.1:' + serveur.address().port, fermer: () => serveur.close() })));
}

// Un document neuf avec, sur sa propre page, le widget à cette adresse (accès complet) ; partagé avec ces comptes.
// tables : { Table: { colonnes: [[id, type]], lignes: [{...}] } } ajoutées avant le widget (données d'essai).
async function nouveauDoc(nom, url, partages, tables, reglage) {
  reglage = reglage || {};
  const wsp = (await api('/orgs/docs/workspaces'))[0].id;
  const doc = await api('/workspaces/' + wsp + '/docs', { name: nom + ' (' + new Date().toISOString().slice(11, 19) + ')' });
  for (const [t, def] of Object.entries(tables || {})) {
    await api('/docs/' + doc + '/apply', [['AddTable', t, def.colonnes.map(([id, type]) => ({ id, type }))]]);
    if (def.lignes && def.lignes.length) await api('/docs/' + doc + '/tables/' + t + '/records', { records: def.lignes.map(fields => ({ fields })) });
  }
  // le widget, sur sa page, lié à Table1 (ou à la table voulue), avec l'accès complet (ou celui demandé)
  const t1 = (await api('/docs/' + doc + '/tables/_grist_Tables/records')).records.find(t => t.fields.tableId === (reglage.table || 'Table1')).id;
  const r = (await api('/docs/' + doc + '/apply', [['CreateViewSection', t1, 0, 'custom', null, null]])).retValues[0];
  await api('/docs/' + doc + '/apply', [['UpdateRecord', '_grist_Views_section', r.sectionRef, { options: JSON.stringify({ customView: JSON.stringify({ mode: 'url', url, access: reglage.acces || 'full', renderAfterReady: false }) }) }]]);
  if (partages) await api('/docs/' + doc + '/access', { delta: { users: partages } }, 'PATCH');
  return { doc, page: GRIST + '/doc/' + doc + '/p/' + r.viewRef, vueWidget: r.viewRef };
}

async function navigateur(origine) {
  const port = 9300 + Math.floor(Math.random() * 600);
  const chrome = spawn('/Applications/Google Chrome.app/Contents/MacOS/Google Chrome', ['--headless=new', '--window-size=1400,900', '--remote-debugging-port=' + port, '--user-data-dir=' + path.join(TMP, 'c' + port), 'about:blank'], { stdio: 'ignore' });
  let c; for (let i = 0; i < 60; i++) { try { c = await (await fetch('http://127.0.0.1:' + port + '/json/list')).json(); if (c.length) break; } catch (e) {} await pause(200); }
  const ws = new WebSocket(c.find(t => t.type === 'page').webSocketDebuggerUrl); let id = 0;
  const att = {}, ctx = [], origines = {}, cadres = {}, requetes = [], erreurs = [];
  let glisse = null;   // les données d'un glisser-déposer HTML5 intercepté par Chrome
  const env = (method, params) => new Promise(r => { const i = ++id; att[i] = r; ws.send(JSON.stringify({ id: i, method, params })); });
  ws.onmessage = m => {
    const d = JSON.parse(m.data), p = d.params || {};
    if (d.method === 'Runtime.executionContextCreated') { ctx.push(p.context); origines[p.context.id] = p.context.origin; }
    if (d.method === 'Runtime.executionContextsCleared') ctx.length = 0;
    if (d.method === 'Page.javascriptDialogOpening') env('Page.handleJavaScriptDialog', { accept: true });
    if (d.method === 'Page.frameNavigated') cadres[p.frame.id] = p.frame.url;
    if (d.method === 'Input.dragIntercepted') glisse = p.data;
    if (d.method === 'Network.requestWillBeSent') requetes.push({ url: p.request.url, cadre: p.frameId });
    // les erreurs du widget seulement (pas celles de Grist)
    if (d.method === 'Runtime.exceptionThrown' && origines[p.exceptionDetails.executionContextId] === origine)
      erreurs.push(((p.exceptionDetails.exception || {}).description || p.exceptionDetails.text || '').slice(0, 200));
    if (d.method === 'Runtime.consoleAPICalled' && p.type === 'error' && origines[p.executionContextId] === origine)
      erreurs.push('console.error : ' + (p.args || []).map(a => a.value || a.description || '').join(' ').slice(0, 200));
    if (d.id && att[d.id]) { att[d.id](d); delete att[d.id]; }
  };
  await new Promise(r => { ws.onopen = r; });
  await env('Page.enable'); await env('Runtime.enable'); await env('Network.enable');
  const widget = () => ctx.filter(k => k.origin === origine && k.auxData && k.auxData.isDefault).pop();
  const js = async e => { const x = widget(); if (!x) return null; const r = await env('Runtime.evaluate', { expression: e, returnByValue: true, awaitPromise: true, contextId: x.id }); if (!r.result || r.result.exceptionDetails) return null; return r.result.result.value; };
  const haut = async e => { const r = await env('Runtime.evaluate', { expression: e, returnByValue: true }); return r.result && r.result.result ? r.result.result.value : null; };
  const attendre = async (e, max = 30000) => { const t0 = Date.now(); for (;;) { const v = await js(e); if (v) return v; if (Date.now() - t0 > max) return null; await pause(150); } };
  const CADRE = `Array.from(document.querySelectorAll('iframe')).find(x => x.src.startsWith(${JSON.stringify(origine)}))`;
  // la visite guidée d'un nouveau compte couvre le widget : on la ferme (Échap, sinon sa croix) avant tout clic
  const degager = async () => {
    for (let k = 0; k < 6; k++) {
      const libre = await haut(`(() => { const i = ${CADRE}; if (!i) return false; const r = i.getBoundingClientRect(); const t = document.elementFromPoint(r.left + r.width / 2, r.top + r.height / 2); return !!t && t.tagName === 'IFRAME'; })()`);
      if (libre) return true;
      await env('Input.dispatchKeyEvent', { type: 'keyDown', key: 'Escape', code: 'Escape', windowsVirtualKeyCode: 27 });
      await env('Input.dispatchKeyEvent', { type: 'keyUp', key: 'Escape', code: 'Escape', windowsVirtualKeyCode: 27 });
      await haut(`(() => { const b = Array.from(document.querySelectorAll('[data-test-id*="close"], [class*="close"], button')).find(x => /onboarding|tour|close/i.test(x.getAttribute('data-test-id') || '') && x.offsetParent); if (b) b.click(); return true; })()`);
      await pause(400);
    }
    return false;
  };
  // un vrai clic : l'élément doit être celui qu'on voit à cet endroit (rien ne le couvre), puis souris au-dessus, enfoncée, relâchée
  const cliquer = async expr => {
    if (!(await degager())) return 'voilé';
    // la souris survole d'abord l'élément (des boutons n'apparaissent qu'au survol) ; une fenêtre qui se referme, une
    // animation : on attend jusqu'à 3 s que l'élément soit celui qu'on voit à cet endroit
    let b = null, f = null;
    for (let k = 0; k < 15; k++) {
      b = await js(`(() => { const el = ${expr}; if (!el) return null; el.scrollIntoView({ block: 'center', inline: 'center' }); const r = el.getBoundingClientRect(); const x = r.left + Math.min(r.width / 2, 20), y = r.top + r.height / 2; const t = document.elementFromPoint(x, y); return { x, y, dessus: !!t && (t === el || el.contains(t)), sur: t ? t.tagName + '.' + t.className : null }; })()`);
      if (!b) return 'absent';
      f = await haut(`(() => { const i = ${CADRE}; const r = i.getBoundingClientRect(); return { x: r.left + i.clientLeft, y: r.top + i.clientTop }; })()`);
      if (b.dessus) break;
      await env('Input.dispatchMouseEvent', { type: 'mouseMoved', x: f.x + b.x, y: f.y + b.y });
      await pause(200);
    }
    if (!b.dessus) return 'couvert par ' + b.sur;
    const x = f.x + b.x, y = f.y + b.y;
    await env('Input.dispatchMouseEvent', { type: 'mouseMoved', x, y });
    await env('Input.dispatchMouseEvent', { type: 'mousePressed', x, y, button: 'left', clickCount: 1 });
    await env('Input.dispatchMouseEvent', { type: 'mouseReleased', x, y, button: 'left', clickCount: 1 });
    await pause(250);
    return 'ok';
  };
  const taper = async texte => env('Input.insertText', { text: texte });
  // un vrai glisser-déposer HTML5 : la souris saisit l'élément et part vers la cible ; Chrome intercepte le glisser
  // (dragstart réel, ses données), puis on le dépose sur la cible (dragenter, dragover, drop)
  const centre = async expr => {
    const b = await js(`(() => { const el = ${expr}; if (!el) return null; el.scrollIntoView({ block: 'center' }); const r = el.getBoundingClientRect(); return { x: r.left + r.width / 2, y: r.top + r.height / 2 }; })()`);
    const f = await haut(`(() => { const i = ${CADRE}; const r = i.getBoundingClientRect(); return { x: r.left + i.clientLeft, y: r.top + i.clientTop }; })()`);
    return b && f ? { x: f.x + b.x, y: f.y + b.y } : null;
  };
  const glisserDeposer = async (source, cible) => {
    if (!(await degager())) return 'voilé';
    const a = await centre(source); if (!a) return 'source absente';
    await env('Input.setInterceptDrags', { enabled: true }); glisse = null;
    await env('Input.dispatchMouseEvent', { type: 'mouseMoved', x: a.x, y: a.y });
    await env('Input.dispatchMouseEvent', { type: 'mousePressed', x: a.x, y: a.y, button: 'left', clickCount: 1 });
    const b = await centre(cible); if (!b) return 'cible absente';
    for (let k = 1; k <= 10 && !glisse; k++) { await env('Input.dispatchMouseEvent', { type: 'mouseMoved', x: a.x + (b.x - a.x) * k / 10, y: a.y + (b.y - a.y) * k / 10, button: 'left', buttons: 1 }); await pause(40); }
    if (!glisse) { await env('Input.dispatchMouseEvent', { type: 'mouseReleased', x: b.x, y: b.y, button: 'left', clickCount: 1 }); return 'pas de glisser'; }
    for (const type of ['dragEnter', 'dragOver', 'drop']) await env('Input.dispatchDragEvent', { type, x: b.x, y: b.y, data: glisse });
    await env('Input.dispatchMouseEvent', { type: 'mouseReleased', x: b.x, y: b.y, button: 'left', clickCount: 1 });
    await env('Input.setInterceptDrags', { enabled: false });
    await pause(300);
    return 'ok';
  };
  // les adresses appelées par le widget (ses cadres), hors du serveur Grist et du serveur du widget
  const exterieurs = () => {
    const miens = Object.keys(cadres).filter(k => String(cadres[k]).startsWith(origine));
    return [...new Set(requetes.filter(q => miens.includes(q.cadre) && /^https?:/.test(q.url))
      .map(q => new URL(q.url)).filter(u => !['127.0.0.1', 'localhost'].includes(u.hostname)).map(u => u.origin))];
  };
  const adresses = () => { const miens = Object.keys(cadres).filter(k => String(cadres[k]).startsWith(origine)); return requetes.filter(q => miens.includes(q.cadre)).map(q => q.url); };
  const nbRequetes = () => { const miens = Object.keys(cadres).filter(k => String(cadres[k]).startsWith(origine)); return requetes.filter(q => miens.includes(q.cadre)).length; };
  return { env, js, attendre, cliquer, taper, glisserDeposer, erreurs, exterieurs, adresses, nbRequetes, aller: url => { ctx.length = 0; return env('Page.navigate', { url }); },
    fermer: () => new Promise(r => { try { ws.close(); } catch (e) {} chrome.once('exit', r); chrome.kill(); setTimeout(r, 3000); }) };
}


// Un compte connecté (connexion d'essai de Grist) dans son propre navigateur
async function connecter(origine, email, nom) {
  const n = await navigateur(origine);
  await n.aller(GRIST + '/test/login?username=' + encodeURIComponent(email) + '&name=' + encodeURIComponent(nom) + '&next=' + encodeURIComponent(GRIST + '/'));
  await pause(3000);
  return n;
}
// Ce que le widget a appelé hors de Grist, et ses erreurs
function bilanReseau(n, nom) {
  ok(n.nbRequetes() > 0 && !n.exterieurs().length, nom + ' : aucun appel hors du serveur Grist (' + n.nbRequetes() + ' requêtes du widget)', n.exterieurs());
  ok(!n.erreurs.length, nom + ' : aucune erreur JavaScript', n.erreurs.slice(0, 3));
}
function fin() {
  try { fs.rmSync(TMP, { recursive: true, force: true, maxRetries: 5, retryDelay: 300 }); } catch (e) {}
  console.log(ko ? `\n${ko} vérification(s) en échec` : '\nToutes les vérifications passent.');
  process.exit(ko ? 1 : 0);
}
module.exports = { GRIST, CLE, pause, ok, api, sql, servir, nouveauDoc, navigateur, connecter, bilanReseau, fin };
