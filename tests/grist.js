// v2 dans un vrai Grist (Docker local), par de vrais clics :
// - un navigateur qui contient des modèles de la v1 (stockage du navigateur, commun à tous les documents) : à l'ouverture
//   du document, le widget propose une fois de les recopier dans CE document ; accepté, ils sont rangés dans PUB_Modeles ;
//   rouvert, rien n'est reproposé ni dupliqué ;
// - un collègue, dans un autre navigateur, retrouve ces modèles, en écrit et en enregistre un nouveau, que le premier
//   retrouve à son tour ;
// - Jodit ne télécharge plus js-beautify ni Ace (mode « source ») ; aucune erreur JavaScript.
//   GRIST=http://127.0.0.1:8586 GRIST_CLE=… node tests/grist.js
const path = require('path');
const { pause, ok, sql, servir, nouveauDoc, connecter: connexion, fin } = require('./outils');
const SUFFIXE = Date.now().toString(36);
const PROPRIO = 'test@exemple.fr', EDITEUR = 'editeur.' + SUFFIXE + '@exemple.fr';
const CONTACTS = { colonnes: [['Nom', 'Text'], ['Ville', 'Text']], lignes: [{ Nom: "N'Diaye", Ville: 'Lyon' }, { Nom: 'Martin', Ville: 'Vénissieux' }] };
const ANCIEN = 'Convocation (v1)', NOUVEAU = 'Attestation';

(async () => {
  const srv = await servir(path.join(__dirname, '..')), ouverts = [];
  const connecter = async (email, nom) => { const n = await connexion(srv.origine, email, nom); ouverts.push(n); return n; };
  const PRET = `typeof editorInstance !== 'undefined' && !!editorInstance && !!document.querySelector('#table-select option[value="Contacts"]')`;
  const choisirTable = n => n.js(`(() => { const s = document.getElementById('table-select'); s.value = 'Contacts'; s.dispatchEvent(new Event('change', { bubbles: true })); return true; })()`);
  const LISTE = `Array.from(document.querySelectorAll('#template-list option')).map(o => o.textContent)`;
  const modeles = async doc => { const l = await sql(doc, "select Valeur from PUB_Modeles where Cle = 'templateIndex'").catch(() => []); return l.length ? JSON.parse(l[0].Valeur).templates.map(t => t.name) : null; };
  try {
    const { doc, page } = await nouveauDoc('Publipostage v1 → v2', srv.origine + '/index.html', { [EDITEUR]: 'editors' }, { Contacts: CONTACTS });

    console.log('— propriétaire, navigateur qui contient des modèles de la v1');
    const p = await connecter(PROPRIO, 'Propriétaire');
    await p.aller(srv.origine + '/favicon.svg'); await pause(500);
    await p.env('Runtime.evaluate', { expression: `localStorage.setItem('grist_doc_template_index', JSON.stringify({ templates: [{ name: ${JSON.stringify(ANCIEN)}, html: '<p>Vous êtes convoqué.</p>' }] }))` });
    await p.aller(page);
    ok(await p.attendre(PRET, 40000), 'le publipostage s\'ouvre');
    await choisirTable(p);
    let m = null;
    for (let k = 0; k < 40 && !m; k++) { await pause(250); m = await modeles(doc); }
    ok(m && m.length === 1 && m[0] === ANCIEN, 'proposition acceptée : le modèle du navigateur est recopié dans le document', m);
    ok(await p.attendre(`${LISTE}.includes(${JSON.stringify(ANCIEN)})`, 10000), 'il est dans la liste des modèles');
    await p.aller(page);
    ok(await p.attendre(PRET, 40000), 'réouverture');
    await choisirTable(p); await pause(2500);
    m = await modeles(doc);
    ok(m && m.length === 1, 'rien n\'est reproposé ni dupliqué', m);

    console.log('— éditeur, autre navigateur');
    const e = await connecter(EDITEUR, 'Éditeur');
    await e.aller(page);
    ok(await e.attendre(PRET, 40000), 'le publipostage s\'ouvre');
    await choisirTable(e);
    ok(await e.attendre(`${LISTE}.includes(${JSON.stringify(ANCIEN)})`, 10000), 'il retrouve le modèle repris', await e.js(LISTE));
    await e.js(`(() => { const s = document.getElementById('save-target-select'); if (s) { s.value = 'new'; s.dispatchEvent(new Event('change', { bubbles: true })); } return true; })()`);
    ok(await e.cliquer(`document.querySelector('.jodit-wysiwyg')`) === 'ok', 'clic dans l\'éditeur');
    await e.taper(' Attestation de présence.');
    ok(await e.cliquer(`document.getElementById('template-name-input')`) === 'ok', 'clic dans le nom du modèle');
    await e.js(`document.getElementById('template-name-input').value = ''`);
    await e.taper(NOUVEAU);
    ok(await e.cliquer(`Array.from(document.querySelectorAll('button')).find(b => b.getAttribute('onclick') === 'saveTemplate()')`) === 'ok', 'clic sur « Enregistrer »');
    for (let k = 0; k < 40; k++) { m = await modeles(doc); if (m && m.includes(NOUVEAU)) break; await pause(250); }
    ok(m && m.includes(NOUVEAU) && m.includes(ANCIEN), 'son modèle est enregistré dans le document, à côté de l\'ancien', m);
    const c4 = await e.cliquer(`document.querySelector('.jodit-toolbar-button_source button, .jodit-toolbar-button_source .jodit-toolbar-button__button')`);
    ok(c4 === 'ok', 'mode « source » de Jodit', c4);
    await pause(2000);

    console.log('— le propriétaire retrouve le modèle du collègue');
    await p.aller(page);
    ok(await p.attendre(PRET, 40000), 'réouverture');
    await choisirTable(p);
    ok(await p.attendre(`${LISTE}.includes(${JSON.stringify(NOUVEAU)})`, 10000), 'il voit « ' + NOUVEAU + ' »', await p.js(LISTE));

    for (const [n, nom] of [[p, 'propriétaire'], [e, 'éditeur']]) {
      const telecharges = n.adresses().filter(u => /beautify|\/ace\//.test(u));
      ok(!telecharges.length, nom + ' : Jodit ne télécharge ni js-beautify ni Ace', telecharges);
      ok(!n.erreurs.length, nom + ' : aucune erreur JavaScript', n.erreurs.slice(0, 3));
    }
  } catch (err) { ok(false, 'le test s\'est arrêté : ' + err.message); }
  finally {
    for (const n of ouverts) await n.fermer();
    srv.fermer();
    fin();
  }
})();
