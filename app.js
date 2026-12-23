{
'use strict';
const E = window.Engine, X = window.Exporter;
const $ = id => document.getElementById(id);
const esc = s => String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const SEMC = ['#017EA6', '#2E8B57', '#C0711A', '#7B4BA8', '#B5465B', '#3D6E8F'];
const SEMB = ['light-dark(#e3f1f7,#12313f)', 'light-dark(#e6f3ec,#15301f)', 'light-dark(#fef1e1,#3a2a14)', 'light-dark(#efe8f6,#2a1f38)', 'light-dark(#f8e6ea,#3a1d24)', 'light-dark(#e6eef4,#1b2833)'];
const sidx = s => Math.max(0, (parseInt(String(s).replace(/\D/g, '')) || 1) - 1) % 6;
const semStyle = s => `--sc:${SEMC[sidx(s)]};--sb:${SEMB[sidx(s)]}`;

let P = E.defaultProject();
let R = null;           // résultat calculé
let view = 'accueil';
let dataTab = 'salles';
let selSlot = null, selEp = null, survTab = 'personnes', survFilter = '';

/* ---------- utilitaires ---------- */
function toast(msg, ms) { const t = $('toast'); t.textContent = msg; t.classList.add('show'); clearTimeout(t._h); t._h = setTimeout(() => t.classList.remove('show'), ms || 3500); }
function busy(on, msg) { $('busy').textContent = msg || 'Calcul en cours…'; $('busy').classList.toggle('open', !!on); }
const later = fn => new Promise(r => setTimeout(() => r(fn()), 30));
function logo() { return P.logo || window.DEFAULT_LOGO; }

/* ---------- stockage (IndexedDB, confort uniquement) ---------- */
const DB = { name: 'planif-examens', store: 'kv' };
function idb() { return new Promise((res, rej) => { try { const r = indexedDB.open(DB.name, 1); r.onupgradeneeded = () => r.result.createObjectStore(DB.store); r.onsuccess = () => res(r.result); r.onerror = () => rej(r.error); } catch (e) { rej(e); } }); }
async function saveLocal() { try { const db = await idb(); const tx = db.transaction(DB.store, 'readwrite'); tx.objectStore(DB.store).put(JSON.stringify(P), 'projet'); } catch (e) { /* stockage indisponible */ } }
async function loadLocal() { try { const db = await idb(); return await new Promise(res => { const r = db.transaction(DB.store).objectStore(DB.store).get('projet'); r.onsuccess = () => res(r.result ? JSON.parse(r.result) : null); r.onerror = () => res(null); }); } catch (e) { return null; } }
let saveT = null; function persist() { clearTimeout(saveT); saveT = setTimeout(saveLocal, 400); }

/* ---------- téléchargements ---------- */
let dl = null; (async () => { try { dl = await window.claude?.use?.('downloads'); } catch (e) { dl = null; } })();
async function download(filename, data, mime) {
  try {
    if (dl) { await dl.save({ filename, data: data instanceof Blob ? data : new Blob([data], { type: mime || 'application/octet-stream' }) }); toast('Fichier prêt : ' + filename); return; }
  } catch (e) { if (e && /declin|cancel|abort/i.test(String(e.message || e))) { toast('Téléchargement annulé.'); return; } }
  try {
    const blob = data instanceof Blob ? data : new Blob([data], { type: mime || 'application/octet-stream' });
    const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = filename; document.body.appendChild(a); a.click(); setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 2000);
    toast('Téléchargement lancé : ' + filename);
  } catch (e) { toast('Le téléchargement n\'est pas disponible dans cette vue.'); }
}
const XLSX = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
const DOCX = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';

/* ---------- calcul ---------- */
async function compute(mode) {
  busy(true, mode === 'replan' ? 'Planification en cours…' : 'Mise à jour…');
  await later(() => {
    try {
      R = mode === 'recompute' && Object.keys(P.plan || {}).length ? E.recompute(P) : E.run(P, { replan: mode === 'replan' });
      if (R && !R.errors.length && R.plan) P.plan = Object.fromEntries(Object.entries(R.plan).map(([k, v]) => [k, { slot: v.slot, locked: !!v.locked }]));
    } catch (e) { console.error(e); R = { errors: ['Erreur de calcul : ' + e.message] }; }
  });
  busy(false); persist(); render();
}
function hasData() { return P.salles.length && P.modules.length && P.etudiants.length && (P.params.jours || []).length; }
function horaire(n) { const s = P.params.seances.find(x => +x.n === +n); return s ? s.debut.replace(':', 'h') + ' – ' + s.fin.replace(':', 'h') : 'Séance ' + n; }

/* ---------- navigation ---------- */
function route() { $('panel').classList.remove('open'); selEp = null; const h = (location.hash || '#accueil').slice(1); view = ['accueil', 'parametres', 'donnees', 'calendrier', 'salles', 'surveillance', 'exports', 'etudiant'].includes(h) ? h : 'accueil'; render(); }
addEventListener('hashchange', route);

function render() {
  document.querySelectorAll('#nav a').forEach(a => a.classList.toggle('on', a.dataset.v === view));
  $('sub').textContent = P.params.faculte + ' · ' + P.params.session + ' ' + P.params.annee;
  $('logoTop').src = logo();
  $('st1').textContent = (P.params.jours || []).length ? '✓' : '';
  $('st2').textContent = hasData() ? '✓' : '';
  $('st3').textContent = R && R.alloc ? '✓' : '';
  const m = $('main');
  ({ accueil: vAccueil, parametres: vParams, donnees: vDonnees, calendrier: vCal, salles: vSalles, surveillance: vSurv, exports: vExports, etudiant: vEtu })[view](m);
  if (!window.ExcelJS || !window.docx) m.insertAdjacentHTML('afterbegin', '<div class="alert bad">Les bibliothèques Excel/Word n\'ont pas pu se charger : vérifiez la connexion internet puis rechargez la page.</div>');
}

/* ---------- vue : tableau de bord ---------- */
function vAccueil(m) {
  const prep = R && R.prep;
  const nE = P.etudiants.length, nM = P.modules.length, nS = P.salles.filter(s => s.dispo !== false).length, cap = P.salles.filter(s => s.dispo !== false).reduce((a, s) => a + (+s.cap || 0), 0);
  const steps = [
    ['Paramètres', (P.params.jours || []).length + ' jour(s) · ' + P.params.seances.length + ' séances/jour', (P.params.jours || []).length > 0, '#parametres'],
    ['Données', nS + ' salles · ' + nM + ' modules · ' + nE + ' étudiants · ' + P.surveillants.length + ' surveillants', !!hasData(), '#donnees'],
    ['Calendrier', R && R.alloc ? R.alloc.slots.length + ' séances occupées' : 'à générer', !!(R && R.alloc), '#calendrier'],
    ['Surveillance', R && R.surv ? R.surv.extras.length + ' surveillant(s) à ajouter' : 'calculée avec le calendrier', !!(R && R.surv), '#surveillance']];
  m.innerHTML = `
  <section class="hero">
    <div>
      <h1>Calendrier d'examens, salles et surveillance en un clic</h1>
      <p>Téléchargez les canevas, remplissez-les dans Excel, importez-les, puis générez le calendrier complet selon la capacité des salles. Tout est modifiable et exportable en Excel et en Word.</p>
      <div class="row"><button class="btn o" id="go" ${hasData() ? '' : 'disabled'}>Générer le calendrier</button><a class="btn" href="#donnees" style="color:var(--ink)">Importer les données</a></div>
      ${hasData() ? '' : '<p class="small" style="margin-top:10px">Commencez par les dates (Paramètres) et les quatre canevas (Données).</p>'}
    </div>
    <div class="steps">${steps.map((s, i) => `<a class="step ${s[2] ? 'done' : ''}" href="${s[3]}" style="color:#fff;text-decoration:none"><i>${s[2] ? '✓' : i + 1}</i><div><b>${s[0]}</b><small>${esc(s[1])}</small></div></a>`).join('')}</div>
  </section>
  <div class="grid g4">
    <div class="card kpi"><b>${nE.toLocaleString('fr')}</b><span>étudiants inscrits</span></div>
    <div class="card kpi"><b>${nM}</b><span>modules</span></div>
    <div class="card kpi ok"><b>${cap.toLocaleString('fr')}</b><span>places dans ${nS} salles</span></div>
    <div class="card kpi or"><b>${R && R.surv ? R.surv.extras.length : '—'}</b><span>surveillants à ajouter</span></div>
  </div>
  <div class="card" style="margin-top:16px"><h2>Contrôles</h2><div id="alerts"></div></div>`;
  $('go') && ($('go').onclick = () => compute(R && R.alloc ? 'run' : 'replan').then(() => location.hash = '#calendrier'));
  renderAlerts($('alerts'));
}
function renderAlerts(el) {
  const out = [];
  if (!R) { el.innerHTML = '<p class="mute">Les contrôles apparaissent après la génération du calendrier.</p>'; return; }
  (R.errors || []).forEach(x => out.push(['bad', x]));
  if (R.prep) R.prep.warnings.forEach(x => out.push(['', x]));
  (R.unplaced || []).forEach(u => out.push(['bad', 'Non planifié : ' + u.ep.titre + ' (' + u.ep.mods.join(', ') + ') — ' + u.raison + '. Ajoutez une séance ou une date, ou déplacez une autre épreuve.']));
  (R.alloc ? R.alloc.issues : []).forEach(u => out.push(['bad', slotName(u.slot) + ' : ' + u.msg]));
  if (R.surv) {
    R.surv.missingResp.forEach(n => out.push(['', 'Responsable de module absent de la liste des surveillants : ' + n]));
    if (R.surv.sousCharge.length) out.push(['', R.surv.sousCharge.length + ' surveillant(s) n\'atteignent pas leur nombre de séances (l\'offre dépasse le besoin).']);
    if (R.surv.warnLead.length) out.push(['', R.surv.warnLead.length + ' séance(s) sans assez de responsables de salle possibles.']);
  }
  (R.violations || []).forEach(x => out.push(['bad', 'Chevauchement : ' + x]));
  if (!out.length) out.push(['ok', 'Aucun chevauchement : un seul module et une seule filière par salle, aucun étudiant ni surveillant à deux endroits à la même séance, capacités respectées.']);
  el.innerHTML = out.map(([c, t]) => `<div class="alert ${c}">${esc(t)}</div>`).join('');
}
function slotName(sk) { if (!R || !R.prep) return sk; const [d, s] = sk.split('|').map(Number); return R.prep.days[d].label + ' · ' + horaire(s); }

/* ---------- programmation d'une journée : séance -> semestre ---------- */
function dayCells(j) {
  const p = P.params; if (String(j.seances).trim() === '-') return p.seances.map(() => '');
  const sc = String(j.seances || '').split(/[,\s;]+/).map(Number).filter(Boolean);
  const ov = E.parseSemMap(j.override || ''), rule = E.parseSemMap(p.semSeances), useOv = Object.keys(ov).length;
  return p.seances.map(s => {
    const n = +s.n; if (sc.length && !sc.includes(n)) return '';
    const map = useOv ? ov : rule; return Object.keys(map).find(k => map[k].includes(n)) || '';
  });
}
function setDayCells(j, cells) {
  const p = P.params, by = {};
  cells.forEach((x, k) => { if (x) (by[x] = by[x] || []).push(p.seances[k].n); });
  j.seances = cells.map((x, k) => x ? p.seances[k].n : 0).filter(Boolean).join(',') || '-';
  j.override = Object.keys(by).sort().map(k => k + ':' + by[k].join(',')).join('; ');
}

/* ---------- vue : paramètres ---------- */
function vParams(m) {
  const p = P.params;
  m.innerHTML = `
  <div class="sp"><div><h1>Paramètres</h1><p class="mute">Établissement, dates d'examen, séances et règles de calcul.</p></div></div>
  <div class="grid g2">
    <div class="card"><h2>Établissement</h2>
      <div class="grid" style="gap:10px">
        <label class="f">Université<input type="text" id="p_etablissement" value="${esc(p.etablissement)}"></label>
        <label class="f">Faculté / établissement<input type="text" id="p_faculte" value="${esc(p.faculte)}"></label>
        <div class="grid g2" style="gap:10px"><label class="f">Année universitaire<input type="text" id="p_annee" value="${esc(p.annee)}"></label>
        <label class="f">Session<input type="text" id="p_session" value="${esc(p.session)}"></label></div>
        <div class="row"><img src="${logo()}" alt="Logo" style="height:54px;background:#fff;border-radius:6px;padding:2px"><label class="btn s">Changer le logo (PNG/JPG)<input type="file" id="fLogo" accept="image/png,image/jpeg" hidden></label>${P.logo ? '<button class="btn s" id="bLogoReset">Logo par défaut</button>' : ''}</div>
      </div></div>
    <div class="card"><h2>Règles de calcul</h2>
      <div class="grid g2" style="gap:10px">
        <label class="f">Taux de remplissage max. des salles (%)<input type="number" id="p_tauxMax" min="30" max="100" value="${p.tauxMax}"></label>
        <label class="f">Effectif minimum par amphi<input type="number" id="p_minAmphi" min="0" value="${p.minAmphi}"></label>
        <label class="f">Effectif minimum par salle<input type="number" id="p_minSalle" min="0" value="${p.minSalle}"></label>
        <div class="small" style="margin-top:22px"><b>Règles fixes :</b> une salle = un seul module (donc une seule filière) ; aucun étudiant ni surveillant à deux endroits à la même séance.</div>
        <label class="f">Séances par surveillant (défaut)<input type="number" id="p_survSeancesDefaut" min="1" value="${p.survSeancesDefaut}"></label>
        <label class="f">Jours max. par surveillant (défaut)<input type="number" id="p_survJoursDefaut" min="0" value="${p.survJoursDefaut}"></label>
        <label class="f">Séances max. par jour et par surveillant<input type="number" id="p_survMaxParJour" min="1" value="${p.survMaxParJour}"></label>
        <label class="f" style="flex-direction:row;align-items:center;gap:10px;margin-top:22px"><input type="checkbox" id="p_respPresent" ${p.respPresent ? 'checked' : ''}>Responsable de module présent à sa séance</label>
      </div>
      <p class="small mute">Le choix des salles minimise le nombre de surveillants, dans la limite du taux de remplissage.</p></div>
  </div>
  <div class="card" style="margin-top:16px"><h2>Convocations et procès-verbaux</h2>
    <div class="grid g2" style="gap:10px">
      <label class="f">Ville (« Fait à … »)<input type="text" id="p_ville" value="${esc(p.ville || '')}" placeholder="ex. Errachidia"></label>
      <label class="f">Signataire<input type="text" id="p_signataire" value="${esc(p.signataire || '')}" placeholder="ex. Le Doyen"></label>
      <label class="f">Nom de l'établissement en arabe (en-tête, facultatif)<input type="text" id="p_nomArabe" dir="auto" value="${esc(p.nomArabe || '')}"></label>
    </div>
    <label class="f" style="margin-top:10px">Consignes imprimées sur les convocations (une par ligne)<textarea id="p_consignes" rows="4">${esc(p.consignes || X.DEF_CONSIGNES.join('\n'))}</textarea></label></div>
  <div class="grid g2" style="margin-top:16px">
    <div class="card"><h2>Séances de la journée</h2>
      <div class="scroll"><table><thead><tr><th>N°</th><th>Début</th><th>Fin</th><th></th></tr></thead><tbody id="tSeances"></tbody></table></div>
      <button class="btn s" id="addSeance" style="margin-top:10px">+ Ajouter une séance</button>
      <h3 style="margin-top:18px">Séances autorisées par semestre</h3>
      <input type="text" id="p_semSeances" value="${esc(p.semSeances)}">
      <p class="small mute">Format : <code>S1:1,2; S3:3,4; S5:5,6</code> — S1 passe aux séances 1 et 2, etc.</p></div>
    <div class="card"><h2>Modèles de journée</h2>
      <p class="small mute">Ajoutez une date en un clic, puis ajustez chaque séance dans la grille ci-dessous.</p>
      <div class="row"><button class="btn s" data-model="full">+ Journée complète (règle par semestre)</button><button class="btn s" data-model="empty">+ Journée vide</button></div>
      <div class="row" style="margin-top:10px"><button class="btn s" data-tpl="calendrier">Canevas dates & séances</button>
        <label class="btn s">Importer dates & séances<input type="file" accept=".xlsx" data-imp="calendrier" hidden></label></div>
      <div id="semCheck" style="margin-top:12px"></div></div>
  </div>
  <div class="card" style="margin-top:16px"><h2>Programmation des journées d'examen</h2>
    <p class="mute small">Pour chaque date, choisissez le semestre qui passe à chaque séance (« — » = pas d'examen). Exemple : une journée réduite où seule la dernière séance est utilisée pour le S5.</p>
    <div class="scroll"><table id="tPlan"></table></div></div>`;
  const tS = $('tSeances');
  tS.innerHTML = p.seances.map((s, i) => `<tr><td><b>${s.n}</b></td><td><input type="time" data-se="${i}" data-k="debut" value="${esc(s.debut)}"></td><td><input type="time" data-se="${i}" data-k="fin" value="${esc(s.fin)}"></td><td><button class="btn s d" data-rmse="${i}" aria-label="Supprimer">✕</button></td></tr>`).join('');
  const sems = [...new Set(P.modules.map(x => E.normSem(x.sem)).filter(Boolean))].sort();
  const semList = sems.length ? sems : ['S1', 'S2', 'S3', 'S4', 'S5', 'S6'];
  $('tPlan').innerHTML = `<thead><tr><th>Date</th>${p.seances.map(sc => `<th style="text-align:center">Séance ${sc.n}<div class="small" style="font-weight:400">${esc(sc.debut)}–${esc(sc.fin)}</div></th>`).join('')}<th></th></tr></thead><tbody>` +
    ((p.jours || []).map((j, i) => {
      const d = E.parseDate(j.date), val = d ? E.iso(d) : '', cells = dayCells(j);
      return `<tr><td style="min-width:170px"><input type="date" data-jo="${i}" data-k="date" value="${val}"><div class="small mute">${d ? esc(E.dayLabel(val)) : 'date à saisir'}</div></td>` +
        p.seances.map((sc, k) => `<td style="text-align:center;min-width:92px;background:${cells[k] ? SEMB[sidx(cells[k])] : 'transparent'}"><select data-cell="${i}" data-sc="${sc.n}" aria-label="Séance ${sc.n}" style="min-width:76px;font-weight:700;color:${cells[k] ? SEMC[sidx(cells[k])] : 'inherit'}"><option value="">—</option>${semList.map(x => `<option ${cells[k] === x ? 'selected' : ''}>${x}</option>`).join('')}</select></td>`).join('') +
        `<td style="white-space:nowrap"><button class="btn s" data-dupjo="${i}" title="Dupliquer cette journée">Dupliquer</button> <button class="btn s d" data-rmjo="${i}" aria-label="Supprimer">✕</button></td></tr>`;
    }).join('') || `<tr><td colspan="${p.seances.length + 2}" class="mute">Aucune date. Utilisez les modèles de journée ou importez le canevas.</td></tr>`) + '</tbody>';
  // contrôle : séances disponibles par semestre vs nombre de modules d'un étudiant
  const avail = {}; (p.jours || []).forEach(j => dayCells(j).forEach(x => { if (x) avail[x] = (avail[x] || 0) + 1; }));
  const need = {}; P.etudiants.forEach(st => { const sm = E.normSem(st.sem); const n = new Set((st.mods || []).map(c => { const md = P.modules.find(x => x.code === c); return md && md.groupe ? 'G' + md.groupe : c; })).size; need[sm] = Math.max(need[sm] || 0, n); });
  $('semCheck').innerHTML = '<h3>Séances par semestre</h3>' + (semList.map(x => { const a = avail[x] || 0, n = need[x]; if (!a && !n) return ''; const ok = n == null || a >= n;
    return `<div class="alert ${ok ? 'ok' : 'bad'}" style="margin:4px 0"><b>${x}</b> : ${a} séance(s) programmée(s)${n != null ? ' pour ' + n + ' examen(s) au maximum par étudiant' : ''} ${ok ? '✓' : '— il manque ' + (n - a) + ' séance(s)'}</div>`; }).join('') || '<p class="small mute">Importez les données pour vérifier.</p>');
  const changed = () => { P.plan = P.plan || {}; persist(); };
  m.querySelectorAll('[id^=p_]').forEach(el => el.addEventListener('change', () => {
    const k = el.id.slice(2); p[k] = el.type === 'checkbox' ? el.checked : el.type === 'number' ? +el.value : el.value; changed(); render();
  }));
  m.querySelectorAll('[data-se]').forEach(el => el.addEventListener('change', () => { p.seances[+el.dataset.se][el.dataset.k] = el.value; changed(); }));
  m.querySelectorAll('[data-rmse]').forEach(el => el.onclick = () => { p.seances.splice(+el.dataset.rmse, 1); p.seances.forEach((s, i) => s.n = i + 1); changed(); render(); });
  $('addSeance').onclick = () => { const l = p.seances[p.seances.length - 1]; p.seances.push({ n: p.seances.length + 1, debut: l ? l.fin : '08:00', fin: '' }); changed(); render(); };
  m.querySelectorAll('[data-jo]').forEach(el => el.addEventListener('change', () => { p.jours[+el.dataset.jo][el.dataset.k] = el.value; changed(); render(); }));
  m.querySelectorAll('[data-cell]').forEach(el => el.addEventListener('change', () => {
    const i = +el.dataset.cell, j = p.jours[i], cells = dayCells(j); cells[p.seances.findIndex(x => +x.n === +el.dataset.sc)] = el.value;
    setDayCells(j, cells); P.plan = {}; changed(); render();
  }));
  m.querySelectorAll('[data-rmjo]').forEach(el => el.onclick = () => { p.jours.splice(+el.dataset.rmjo, 1); P.plan = {}; changed(); render(); });
  m.querySelectorAll('[data-dupjo]').forEach(el => el.onclick = () => { const j = p.jours[+el.dataset.dupjo]; const d = E.parseDate(j.date); let nd = ''; if (d) { d.setDate(d.getDate() + 1); nd = E.iso(d); } p.jours.splice(+el.dataset.dupjo + 1, 0, { date: nd, seances: j.seances, override: j.override }); P.plan = {}; changed(); render(); });
  m.querySelectorAll('[data-model]').forEach(el => el.onclick = () => {
    const last = (p.jours || []).map(j => E.parseDate(j.date)).filter(Boolean).pop(); let nd = ''; if (last) { last.setDate(last.getDate() + 1); nd = E.iso(last); }
    const j = { date: nd, seances: '', override: '' };
    if (el.dataset.model === 'full') { const rule = E.parseSemMap(p.semSeances); setDayCells(j, p.seances.map(sc => Object.keys(rule).find(k => rule[k].includes(+sc.n)) || '')); }
    else setDayCells(j, p.seances.map(() => ''));
    (p.jours = p.jours || []).push(j); P.plan = {}; changed(); render();
  });
  $('fLogo').onchange = e => { const f = e.target.files[0]; if (!f) return; const r = new FileReader(); r.onload = () => { P.logo = r.result; persist(); render(); }; r.readAsDataURL(f); };
  $('bLogoReset') && ($('bLogoReset').onclick = () => { P.logo = null; persist(); render(); });
  bindTemplates(m);
}

/* ---------- vue : données ---------- */
const DATA = {
  salles: { t: 'Salles et amphis', d: 'Nom, type, capacité, nombre de surveillants', count: () => P.salles.length },
  modules: { t: 'Modules', d: 'Code, intitulé, filière, semestre, option, responsable, épreuve commune', count: () => P.modules.length },
  etudiants: { t: 'Étudiants', d: 'Listes par filière / semestre / option, avec X par module', count: () => P.etudiants.length },
  surveillants: { t: 'Surveillants', d: 'Professeurs, doctorants… nombre de séances, jours, rôle', count: () => P.surveillants.length }
};
function vDonnees(m) {
  m.innerHTML = `
  <div class="sp"><div><h1>Données</h1><p class="mute">Pour chaque élément : téléchargez le canevas, remplissez-le dans Excel, puis importez-le (ou déposez le fichier sur la carte).</p></div></div>
  <div class="grid g2">${Object.entries(DATA).map(([k, d]) => `
    <div class="card dcard" data-drop="${k}">
      <h3>${d.t}<span class="cnt">${d.count().toLocaleString('fr')}</span></h3>
      <p class="small mute" style="margin-top:0">${d.d}</p>
      <div class="row">
        <button class="btn s" data-tpl="${k}">Canevas vierge</button>
        ${k === 'etudiants' ? `<button class="btn s" data-tpl="etudiants-mods" ${P.modules.length ? '' : 'disabled title="Importez d\'abord les modules"'}>Canevas avec mes modules</button>` : ''}
        ${d.count() && k !== 'etudiants' ? `<button class="btn s" data-tplf="${k}">Exporter mes données</button>` : ''}
        <label class="btn s p">Importer .xlsx<input type="file" accept=".xlsx" data-imp="${k}" hidden></label>
        ${d.count() ? `<button class="btn s d" data-clear="${k}">Vider</button>` : ''}
      </div>
      <div class="drop" style="margin-top:10px">ou déposez le fichier Excel ici</div>
    </div>`).join('')}</div>
  <div class="tabs" id="dtabs">${Object.entries(DATA).map(([k, d]) => `<button data-tab="${k}" class="${dataTab === k ? 'on' : ''}">${d.t}</button>`).join('')}</div>
  <div class="card"><div class="row" style="margin-bottom:10px"><input type="search" id="dq" placeholder="Rechercher…" style="max-width:320px"><span class="small mute" id="dinfo"></span></div><div class="scroll" id="dtable"></div></div>`;
  bindTemplates(m);
  m.querySelectorAll('[data-clear]').forEach(b => b.onclick = () => { const k = b.dataset.clear; if (!b.dataset.ok) { b.dataset.ok = 1; b.textContent = 'Confirmer ?'; return; } P[k] = []; P.plan = {}; R = null; persist(); render(); });
  m.querySelectorAll('[data-tab]').forEach(b => b.onclick = () => { dataTab = b.dataset.tab; render(); });
  m.querySelectorAll('[data-drop]').forEach(c => {
    c.addEventListener('dragover', e => { e.preventDefault(); c.querySelector('.drop').classList.add('over'); });
    c.addEventListener('dragleave', () => c.querySelector('.drop').classList.remove('over'));
    c.addEventListener('drop', e => { e.preventDefault(); c.querySelector('.drop').classList.remove('over'); const f = e.dataTransfer.files[0]; if (f) importKind(c.dataset.drop, f); });
  });
  const draw = () => drawData($('dtable'), dataTab, $('dq').value);
  $('dq').addEventListener('input', draw); draw();
}
function drawData(el, k, q) {
  q = (q || '').toLowerCase();
  let head, rows;
  if (k === 'salles') { head = ['Salle', 'Type', 'Capacité', 'Surveillants', 'Disponible']; rows = P.salles.map(r => [r.nom, r.type, r.cap, r.surv, r.dispo === false ? 'Non' : 'Oui']); }
  if (k === 'modules') { head = ['Code', 'Intitulé', 'Filière', 'Sem.', 'Parcours', 'Responsable', 'Épreuve commune', 'Inscrits']; const cnt = {}; P.etudiants.forEach(s => (s.mods || []).forEach(c => cnt[c] = (cnt[c] || 0) + 1)); rows = P.modules.map(r => [r.code, r.titre, r.filiere, r.sem, r.parcours, r.resp, r.groupe, cnt[r.code] || 0]); }
  if (k === 'etudiants') { head = ['CNE', 'Nom et prénom', 'Filière', 'Sem.', 'Parcours', 'Modules']; rows = P.etudiants.map(r => [r.cne, r.nom, r.filiere, r.sem, r.parcours, (r.mods || []).length]); }
  if (k === 'surveillants') { head = ['Nom', 'Statut', 'Séances', 'Jours max', 'Resp. de salle', 'Indisponible']; rows = P.surveillants.map(r => [r.nom, r.statut, r.seances || P.params.survSeancesDefaut, r.joursMax === '' ? '—' : r.joursMax, r.responsable ? 'Oui' : 'Non', r.indispo]); }
  const f = q ? rows.filter(r => r.join(' ').toLowerCase().includes(q)) : rows;
  $('dinfo').textContent = f.length.toLocaleString('fr') + ' ligne(s)' + (f.length > 300 ? ' — 300 premières affichées' : '');
  el.innerHTML = rows.length ? `<table class="stack"><thead><tr>${head.map(h => `<th>${h}</th>`).join('')}</tr></thead><tbody>${f.slice(0, 300).map(r => `<tr>${r.map(v => `<td>${esc(v)}</td>`).join('')}</tr>`).join('')}</tbody></table>` : '<p class="mute">Aucune donnée importée.</p>';
}
function bindTemplates(m) {
  m.querySelectorAll('[data-tpl]').forEach(b => b.onclick = async () => {
    const k = b.dataset.tpl;
    try {
      if (k === 'etudiants-mods') return download('Canevas_Etudiants_avec_modules.xlsx', await X.templateEtudiants(ExcelJS, P), XLSX);
      download(X.TEMPLATES[k].fichier, await X.template(ExcelJS, k), XLSX);
    } catch (e) { toast('Erreur : ' + e.message); }
  });
  m.querySelectorAll('[data-tplf]').forEach(b => b.onclick = async () => {
    const k = b.dataset.tplf; let rows;
    if (k === 'salles') rows = P.salles.map((r, i) => [i + 1, r.nom, r.type, r.cap, r.surv, r.dispo === false ? 'Non' : 'Oui']);
    if (k === 'modules') rows = P.modules.map(r => [r.code, r.titre, r.filiere, r.sem, r.parcours, r.resp, r.groupe, r.dateImp || '', r.seanceImp || '']);
    if (k === 'surveillants') rows = P.surveillants.map(r => [r.nom, r.statut, r.seances, r.joursMax, r.responsable ? 'Oui' : 'Non', r.indispo || '']);
    download(X.TEMPLATES[k].fichier.replace('Canevas_', 'Donnees_'), await X.template(ExcelJS, k, rows), XLSX);
  });
  m.querySelectorAll('[data-imp]').forEach(inp => inp.onchange = e => { const f = e.target.files[0]; if (f) importKind(inp.dataset.imp, f); e.target.value = ''; });
}
async function importKind(k, file) {
  busy(true, 'Import de ' + file.name + '…');
  try {
    const buf = await file.arrayBuffer();
    const r = await X.importFile(ExcelJS, k, buf);
    if (k === 'calendrier') {
      if (!r.rows.length) throw new Error('aucune date trouvée');
      P.params.jours = r.rows; if (r.seances && r.seances.length) P.params.seances = r.seances;
    } else {
      if (!r.rows.length) throw new Error('aucune ligne lue — vérifiez que vous utilisez le bon canevas');
      P[k] = r.rows;
    }
    P.plan = {}; R = null; persist();
    busy(false); render();
    toast((k === 'calendrier' ? r.rows.length + ' date(s)' : r.rows.length.toLocaleString('fr') + ' ligne(s)') + ' importée(s)' + (r.warnings.length ? ' — ' + r.warnings.join(' ') : '.'), 6000);
  } catch (e) { busy(false); toast('Import impossible : ' + e.message, 6000); }
}

/* ---------- vue : calendrier ---------- */
function vCal(m) {
  if (!hasData()) { m.innerHTML = '<h1>Calendrier</h1><div class="alert">Saisissez les dates (Paramètres) et importez les salles, modules et étudiants (Données) avant de générer.</div>'; return; }
  if (!R || !R.alloc) {
    m.innerHTML = `<h1>Calendrier</h1><div class="card"><p>Le calendrier n'est pas encore généré.</p><button class="btn p" id="gen">Générer le calendrier</button></div>${R && R.errors && R.errors.length ? R.errors.map(e => `<div class="alert bad">${esc(e)}</div>`).join('') : ''}`;
    $('gen').onclick = () => compute('replan'); return;
  }
  const prep = R.prep, days = prep.days;
  const slotMap = {}; R.alloc.slots.forEach(sl => slotMap[sl.key] = sl);
  m.innerHTML = `
  <div class="sp"><div><h1>Calendrier des examens</h1><p class="mute">Cliquez sur une épreuve pour la déplacer ou la verrouiller. Les épreuves verrouillées 🔒 sont conservées lors d'une nouvelle génération.</p></div>
    <div class="row"><button class="btn" id="regen">Regénérer (garder les verrous)</button><button class="btn" id="reset">Tout replanifier</button></div></div>
  <div id="calAlerts"></div>
  <div class="scroll"><div class="cal" style="grid-template-columns:130px repeat(${days.length},minmax(190px,1fr));min-width:${130 + days.length * 200}px">
    <div class="h">Séance</div>${days.map(d => `<div class="h">${esc(d.label)}</div>`).join('')}
    ${P.params.seances.map(sc => `<div class="s">${esc(horaire(sc.n))}<span class="small mute">Séance ${sc.n}</span></div>` + days.map(d => {
      const sl = slotMap[E.key(d.i, sc.n)];
      const avail = d.seances.includes(+sc.n);
      if (!sl) return `<div class="c ${avail ? '' : 'off'}"></div>`;
      return `<div class="c">${sl.eps.map(e => chip(e, sl)).join('')}<div class="small mute">${sl.demand.toLocaleString('fr')} étud. · ${Math.round(100 * sl.demand / Math.max(1, sl.cap))} % · ${sl.surv} surv.</div></div>`;
    }).join('')).join('')}
  </div></div>
  <div class="row small mute" style="margin-top:10px">${[...new Set(R.alloc.slots.map(s => s.sem))].sort().map(s => `<span class="pill" style="background:${SEMB[sidx(s)]};color:${SEMC[sidx(s)]}">${s}</span>`).join('')}</div>`;
  const al = []; (R.violations || []).forEach(x => al.push(['bad', 'Chevauchement : ' + x])); if (!(R.violations || []).length) al.push(['ok', 'Contrôle : aucun chevauchement (salles, étudiants, surveillants).']); (R.unplaced || []).forEach(u => al.push(['bad', 'Non planifié : ' + u.ep.titre + ' — ' + u.raison])); R.alloc.issues.forEach(u => al.push(['bad', slotName(u.slot) + ' : ' + u.msg]));
  $('calAlerts').innerHTML = al.map(([c, t]) => `<div class="alert ${c}">${esc(t)}</div>`).join('') + (R.unplaced.length ? `<div class="card" style="margin:10px 0"><h3>Épreuves non planifiées</h3>${R.unplaced.map(u => chip(u.ep, null)).join('')}</div>` : '');
  m.querySelectorAll('.chip').forEach(c => c.onclick = () => openEp(c.dataset.ep));
  $('regen').onclick = () => compute('run');
  $('reset').onclick = () => { Object.values(P.plan).forEach(v => v.locked = false); compute('replan'); };
}
function chip(e, sl) {
  const prep = R.prep;
  const lines = e.mods.map(c => { const md = prep.mods[c]; return (md.parcours === 'Tronc commun' ? md.filiere : md.parcours); });
  const locked = P.plan[e.id] && P.plan[e.id].locked;
  return `<button class="chip ${locked ? 'lock' : ''} ${selEp === e.id ? 'sel' : ''}" style="${semStyle(e.sem)}" data-ep="${esc(e.id)}"><b>${esc(e.titre)}</b><span class="m">${esc([...new Set(lines)].join(' · '))} · ${e.n} étud.${e.joint ? ' · commune' : ''}</span></button>`;
}
function openEp(id) {
  selEp = id; const prep = R.prep, e = prep.ep[id]; const cur = P.plan[id] || {};
  const slots = prep.semSlots[e.sem] || [];
  const pan = $('panel');
  pan.innerHTML = `<div class="sp"><h2>${esc(e.titre)}</h2><button class="btn s" id="pClose">Fermer</button></div>
    <p><span class="pill" style="background:${SEMB[sidx(e.sem)]};color:${SEMC[sidx(e.sem)]}">${e.sem}</span> ${e.joint ? '<span class="pill or">Épreuve commune</span>' : ''} <b>${e.n}</b> étudiants</p>
    <table><thead><tr><th>Code</th><th>Filière / option</th><th>Inscrits</th></tr></thead><tbody>${e.mods.map(c => { const md = prep.mods[c]; return `<tr><td>${esc(c)}</td><td>${esc(md.filiere)} · ${esc(md.parcours)}<div class="small mute">${esc(md.resp)}</div></td><td>${md.etu.length}</td></tr>`; }).join('')}</tbody></table>
    <h3 style="margin-top:16px">Séance</h3>
    <p class="small mute">Actuelle : ${cur.slot ? esc(slotName(cur.slot)) : 'non planifiée'}. Choisissez une autre séance. ⚠ = chevauchement : l'application propose alors un échange, seulement s'il ne crée aucun chevauchement.</p>
    <div class="slotpick">${slots.map(sk => { const why = whyNot(e, sk); return `<button data-sk="${sk}" class="${cur.slot === sk ? 'on' : ''}" title="${esc(why || 'Possible')}">${esc(prep.days[+sk.split('|')[0]].short)} ${esc(horaire(+sk.split('|')[1]).slice(0, 5))}${why ? ' ⚠' : ''}</button>`; }).join('')}</div>
    <div id="pWhy" class="small"></div>
    <label class="f" style="flex-direction:row;align-items:center;gap:10px;margin-top:12px"><input type="checkbox" id="pLock" ${cur.locked ? 'checked' : ''}>Verrouiller cette épreuve à sa séance</label>`;
  pan.classList.add('open');
  $('pClose').onclick = () => { pan.classList.remove('open'); selEp = null; render(); };
  pan.querySelectorAll('[data-sk]').forEach(b => {
    b.onmouseenter = () => $('pWhy').textContent = b.title;
    b.onclick = () => {
      const sk = b.dataset.sk; if (sk === cur.slot) return;
      const why = whyNot(e, sk);
      const move = async (swap) => {
        if (swap && cur.slot) { const tgt = R.alloc.slots.find(x => x.key === sk); (tgt ? tgt.eps : []).filter(o => o.id !== id && (e.conf.has(o.k) || o.resp.some(r => e.resp.includes(r)))).forEach(o => P.plan[o.id] = { slot: cur.slot, locked: true }); }
        P.plan[id] = { slot: sk, locked: true }; await compute('recompute'); openEp(id);
        toast(swap ? 'Épreuves échangées et verrouillées. Salles et surveillance recalculées.' : 'Épreuve déplacée et verrouillée. Salles et surveillance recalculées.');
      };
      if (!why) return move(false);
      // échange : les épreuves en conflit dans la séance visée viennent à la séance actuelle ; on vérifie que cela ne crée aucun chevauchement
      const tgt = R.alloc.slots.find(x => x.key === sk), here = R.alloc.slots.find(x => x.key === cur.slot);
      const moving = (tgt ? tgt.eps : []).filter(o => o.id !== id && (e.conf.has(o.k) || o.resp.some(r => e.resp.includes(r))));
      const stay = (here ? here.eps : []).filter(o => o.id !== id);
      const stayT = (tgt ? tgt.eps : []).filter(o => o.id !== id && !moving.includes(o));
      const bad = !cur.slot || moving.some(o => o.sem !== e.sem) || moving.some(o => stay.some(x => o.conf.has(x.k) || o.resp.some(r => x.resp.includes(r))))
        || stayT.some(x => e.conf.has(x.k) || e.resp.some(r => x.resp.includes(r)));
      $('pWhy').innerHTML = `<div class="alert ${bad ? 'bad' : ''}">${esc(why)}.${bad ? ' Échange impossible sans créer de chevauchement : choisissez une autre séance.' : ''}</div>${bad ? '' : '<div class="row"><button class="btn s p" id="pSwap">Échanger les deux séances</button></div>'}`;
      $('pSwap') && ($('pSwap').onclick = () => move(true));
    };
  });
  $('pLock').onchange = async ev => { if (!P.plan[id]) return; P.plan[id].locked = ev.target.checked; persist(); render(); };
  render();
}
function whyNot(e, sk) {
  const prep = R.prep; const others = R.alloc.slots.find(s => s.key === sk);
  if (!others) return '';
  const eps = others.eps.filter(o => o.id !== e.id);
  const c = eps.find(o => e.conf.has(o.k)); if (c) return 'Conflit : étudiants communs avec « ' + c.titre + ' »';
  const r = eps.find(o => o.resp.some(x => e.resp.includes(x))); if (r) return 'Responsable déjà mobilisé (' + r.titre + ')';
  const dem = eps.reduce((a, o) => a + o.n, 0) + e.n; if (dem > prep.capTotal) return 'Capacité insuffisante (' + dem + ' > ' + prep.capTotal + ')';
  return '';
}

/* ---------- vue : salles & étudiants ---------- */
function vSalles(m) {
  if (!R || !R.alloc) { m.innerHTML = '<h1>Salles &amp; étudiants</h1><div class="alert">Générez d\'abord le calendrier.</div>'; return; }
  const prep = R.prep, slots = R.alloc.slots;
  if (!selSlot || !slots.find(s => s.key === selSlot)) selSlot = slots[0] && slots[0].key;
  const sl = slots.find(s => s.key === selSlot);
  const st = R.surv.roomStaff[sl.key];
  m.innerHTML = `
  <div class="sp"><div><h1>Salles &amp; étudiants</h1><p class="mute">Répartition par séance : salles retenues, effectifs, plages alphabétiques et équipe de surveillance.</p></div></div>
  <div class="card"><h3>Vue d'ensemble</h3><div class="scroll"><table class="stack"><thead><tr><th>Séance</th><th>Sem.</th><th>Épreuves</th><th>Étudiants</th><th>Places</th><th>Remplissage</th><th>Salles</th><th>Surveillants</th></tr></thead><tbody>
  ${slots.map(s => { const t = Math.round(100 * s.demand / Math.max(1, s.cap)); return `<tr data-go="${s.key}" style="cursor:pointer${s.key === selSlot ? ';outline:2px solid var(--or)' : ''}"><td>${esc(slotName(s.key))}</td><td>${s.sem}</td><td>${s.eps.length}</td><td>${s.demand}</td><td>${s.cap}</td><td><div class="row" style="gap:6px"><div class="bar ${t > 90 ? 'hi' : ''}" style="width:80px"><i style="width:${Math.min(100, t)}%"></i></div>${t} %</div></td><td>${s.rooms.length}</td><td>${s.surv}</td></tr>`; }).join('')}
  </tbody></table></div></div>
  <div class="card" style="margin-top:16px"><div class="sp"><div><h2>${esc(slotName(sl.key))}</h2><p class="mute">${sl.sem} · ${sl.demand} étudiants · ${sl.rooms.length} salles · ${sl.surv} surveillants</p></div>
    <select id="selS" style="max-width:340px">${slots.map(s => `<option value="${s.key}" ${s.key === selSlot ? 'selected' : ''}>${esc(slotName(s.key))}</option>`).join('')}</select></div>
  <div class="scroll"><table class="stack"><thead><tr><th>Salle</th><th>Filière</th><th>Module(s)</th><th>Effectif / capacité</th><th>Plage alphabétique</th><th>Surveillance</th><th></th></tr></thead><tbody>
  ${sl.rooms.map((rm, j) => { const t = Math.round(100 * rm.n / rm.room.cap); const s2 = st[j]; return `<tr><td><b>${esc(rm.room.nom)}</b><div class="small mute">${rm.room.type}</div></td><td>${esc(rm.fil)}</td>
    <td>${rm.parts.map(pt => `<div>${esc(prep.mods[pt.code].titre)} <span class="small mute">(${esc(pt.code)}) · ${pt.etu.length}</span></div>`).join('')}</td>
    <td><div class="row" style="gap:6px"><div class="bar ${t > 90 ? 'hi' : ''}" style="width:70px"><i style="width:${Math.min(100, t)}%"></i></div>${rm.n}/${rm.room.cap}</div></td>
    <td class="small">${rm.parts.map(pt => esc(prep.etu[pt.etu[0]].nom) + ' → ' + esc(prep.etu[pt.etu[pt.etu.length - 1]].nom)).join('<br>')}</td>
    <td><div class="who">${s2.chef ? `<span class="ch">★ ${esc(s2.chef.nom)}</span>` : '<span>—</span>'}${s2.autres.map(x => `<span class="${/doct/i.test(x.statut) ? 'dc' : ''}">${esc(x.nom)}</span>`).join('')}</div></td>
    <td><button class="btn s" data-list="${j}">Liste</button></td></tr>`; }).join('')}
  </tbody></table></div></div>`;
  m.querySelectorAll('[data-go]').forEach(tr => tr.onclick = () => { selSlot = tr.dataset.go; render(); });
  $('selS').onchange = e => { selSlot = e.target.value; render(); };
  m.querySelectorAll('[data-list]').forEach(b => b.onclick = () => showList(sl, +b.dataset.list));
}
function showList(sl, j) {
  const prep = R.prep, rm = sl.rooms[j];
  const rows = []; rm.parts.forEach(pt => pt.etu.forEach(i => rows.push([prep.etu[i].cne, prep.etu[i].nom, prep.etu[i].filiere + ' · ' + prep.etu[i].parcours, pt.code])));
  $('mbox').innerHTML = `<div class="sp"><div><h2>${esc(rm.room.nom)} — ${esc(slotName(sl.key))}</h2><p class="mute">${rm.n} étudiants</p></div><div class="row"><button class="btn s" id="mCopy">Copier la liste</button><button class="btn s" id="mClose">Fermer</button></div></div>
  <div class="scroll"><table class="stack"><thead><tr><th>N°</th><th>CNE</th><th>Nom et prénom</th><th>Filière</th><th>Module</th></tr></thead><tbody>${rows.map((r, i) => `<tr><td>${i + 1}</td>${r.map(v => `<td>${esc(v)}</td>`).join('')}</tr>`).join('')}</tbody></table></div>`;
  $('modal').classList.add('open');
  $('mClose').onclick = () => $('modal').classList.remove('open');
  $('mCopy').onclick = async () => { try { await navigator.clipboard.writeText(rows.map((r, i) => [i + 1].concat(r).join('\t')).join('\n')); toast('Liste copiée : collez-la dans Excel.'); } catch (e) { toast('Copie refusée par le navigateur.'); } };
}
$('modal').addEventListener('click', e => { if (e.target.id === 'modal') $('modal').classList.remove('open'); });

/* ---------- vue : surveillance ---------- */
function vSurv(m) {
  if (!R || !R.surv) { m.innerHTML = '<h1>Surveillance</h1><div class="alert">Générez d\'abord le calendrier : la surveillance est calculée en même temps.</div>'; return; }
  const S = R.surv, prep = R.prep;
  const det = X.survDetails(R);
  const byP = new Map(); det.forEach(e => { if (!byP.has(e.p)) byP.set(e.p, []); byP.get(e.p).push(e); });
  m.innerHTML = `
  <div class="sp"><div><h1>Surveillance</h1><p class="mute">Chaque responsable de module est convoqué le jour et à la séance de son module. Les doctorants ne sont jamais responsables de salle.</p></div><button class="btn" id="reSurv">Recalculer la surveillance</button></div>
  <div class="grid g4">
    <div class="card kpi"><b>${S.besoin}</b><span>surveillances nécessaires</span></div>
    <div class="card kpi ok"><b>${S.assure}</b><span>assurées par ${S.people.length} surveillants saisis</span></div>
    <div class="card kpi or"><b>${S.extras.length}</b><span>surveillants à ajouter (${P.params.survSeancesDefaut} séances, ${P.params.survJoursDefaut} jours max.)</span></div>
    <div class="card kpi"><b>${S.lb}</b><span>minimum théorique à ajouter</span></div>
  </div>
  <div class="tabs"><button data-st="personnes" class="${survTab === 'personnes' ? 'on' : ''}">Par surveillant</button><button data-st="salles" class="${survTab === 'salles' ? 'on' : ''}">Par séance et par salle</button></div>
  <div class="card" id="survBody"></div>`;
  $('reSurv').onclick = () => compute('recompute');
  m.querySelectorAll('[data-st]').forEach(b => b.onclick = () => { survTab = b.dataset.st; render(); });
  const body = $('survBody');
  if (survTab === 'personnes') {
    body.innerHTML = `<div class="row" style="margin-bottom:10px"><input type="search" id="sq" placeholder="Rechercher un surveillant…" value="${esc(survFilter)}" style="max-width:320px"></div><div class="scroll" id="sTab"></div>`;
    const draw = () => {
      const q = $('sq').value.toLowerCase(); survFilter = $('sq').value;
      const list = S.all.filter(pp => !q || pp.nom.toLowerCase().includes(q) || pp.statut.toLowerCase().includes(q));
      $('sTab').innerHTML = `<table class="stack"><thead><tr><th>Surveillant</th><th>Statut</th><th>Séances</th><th>Planning (salle · ★ responsable de salle)</th></tr></thead><tbody>${list.map(pp => { const es = byP.get(pp) || [];
        return `<tr><td><b>${esc(pp.nom)}</b></td><td><span class="pill ${pp.extra ? 'or' : /doct/i.test(pp.statut) ? '' : 'ok'}">${esc(pp.statut)}</span></td><td>${es.length}${pp.q ? ' / ' + pp.q : ''}</td>
        <td><div class="who">${es.map(e => `<span class="${e.chef ? 'ch' : ''}" title="${esc(e.mods)}">${esc(prep.days[e.sl.d].short)} ${esc(horaire(e.sl.s).slice(0, 5))} · ${e.chef ? '★ ' : ''}${esc(e.room.room.nom)}</span>`).join('')}</div></td></tr>`; }).join('')}</tbody></table>`;
    };
    $('sq').addEventListener('input', draw); draw();
  } else {
    body.innerHTML = R.alloc.slots.map(sl => `<h3 style="margin-top:14px">${esc(slotName(sl.key))} <span class="pill">${sl.sem}</span></h3><div class="scroll"><table class="stack"><thead><tr><th>Salle</th><th>Module(s)</th><th>Responsable de salle</th><th>Surveillants</th></tr></thead><tbody>${sl.rooms.map((rm, j) => { const s2 = S.roomStaff[sl.key][j];
      return `<tr><td><b>${esc(rm.room.nom)}</b><div class="small mute">${esc(rm.fil)}</div></td><td class="small">${rm.parts.map(pt => esc(prep.mods[pt.code].titre)).join('<br>')}</td><td><b>${s2.chef ? esc(s2.chef.nom) : '—'}</b></td><td><div class="who">${s2.autres.map(x => `<span class="${/doct/i.test(x.statut) ? 'dc' : ''}">${esc(x.nom)}</span>`).join('')}</div></td></tr>`; }).join('')}</tbody></table></div>`).join('');
  }
}

/* ---------- vue : exports ---------- */
function vExports(m) {
  const ok = R && R.alloc;
  m.innerHTML = `
  <div class="sp"><div><h1>Exports</h1><p class="mute">Documents prêts à imprimer, partager ou afficher.</p></div></div>
  ${ok ? '' : '<div class="alert">Générez d\'abord le calendrier pour activer les exports.</div>'}
  ${ok && (R.violations || []).length ? '<div class="alert bad">Attention : ' + R.violations.length + ' chevauchement(s) détecté(s) — corrigez-les dans le Calendrier avant d\'exporter.</div>' : ''}
  <div class="grid g2">
    <div class="card"><h2>Programme des examens (Word)</h2><p class="mute">Calendrier général puis une page par filière, semestre et option, avec le logo. Tient lieu de convocation.</p>
      <label class="f" style="flex-direction:row;align-items:center;gap:10px;margin-bottom:10px"><input type="checkbox" id="xEff">Afficher les effectifs</label>
      <button class="btn p" id="xProg" ${ok ? '' : 'disabled'}>Télécharger le programme .docx</button></div>
    <div class="card"><h2>Classeur complet (Excel)</h2><p class="mute">Calendrier, programme par filière, répartition des salles, étudiants par semestre, affectation nominative, surveillance (tableau, grille, bilan) et contrôles.</p>
      <button class="btn p" id="xXls" ${ok ? '' : 'disabled'}>Télécharger le classeur .xlsx</button></div>
    <div class="card"><h2>Planning de surveillance (Word)</h2><p class="mute">Une page par jour : chaque salle avec son responsable et ses surveillants.</p>
      <button class="btn p" id="xSurv" ${ok ? '' : 'disabled'}>Télécharger le planning .docx</button></div>
    <div class="card"><h2>Convocations des surveillants (Word)</h2><p class="mute">Une page par surveillant : ses séances, modules et salles, (*) quand il est responsable de salle, et les consignes.</p>
      <div class="grid g2" style="gap:10px;margin-bottom:10px">
        <label class="f">Date d'édition<input type="date" id="cDate" value="${todayIso()}"></label>
        <label class="f">Surveillant<select id="cWho"><option value="">Tous</option>${ok ? R.surv.all.filter(x => !x.extra).map(x => `<option>${esc(x.nom)}</option>`).join('') : ''}</select></label>
      </div>
      <label class="f" style="flex-direction:row;align-items:center;gap:10px;margin-bottom:10px"><input type="checkbox" id="cExtra">Inclure les « surveillants à ajouter »</label>
      <button class="btn p" id="xConv" ${ok ? '' : 'disabled'}>Télécharger les convocations .docx</button></div>
    <div class="card"><h2>Procès-verbaux par salle (Word)</h2><p class="mute">Un PV de deux pages par salle et par séance : page 1 (filière, module, code, horaire, surveillants à signer, présence), page 2 (déroulement de l'épreuve, incidents, signatures).</p>
      <div class="grid g2" style="gap:10px;margin-bottom:10px">
        <label class="f">Langue<select id="pvLang"><option value="fr">Français</option><option value="ar">العربية</option></select></label>
        <label class="f">Jour<select id="pvDay"><option value="">Tous les jours</option>${ok ? R.prep.days.map(d => `<option value="${d.i}">${esc(d.label)}</option>`).join('') : ''}</select></label>
      </div>
      <label class="f" style="flex-direction:row;align-items:center;gap:10px;margin-bottom:10px"><input type="checkbox" id="pvEm" checked>Joindre la liste d'émargement de la salle</label>
      <button class="btn p" id="xPV" ${ok ? '' : 'disabled'}>Télécharger les PV .docx</button>
      <p class="small mute">Toute la session avec les listes d'émargement représente plus de 1 000 pages : préférez une génération par jour.</p></div>
    <div class="card"><h2>Étiquettes d'enveloppes (Word, A4)</h2><p class="mute">Une page A4 par enveloppe d'épreuve : salle, date, horaire, module, code, filière, semestre, responsable du module, nombre de sujets, équipe de surveillance et cases à remplir après l'épreuve.</p>
      <div class="grid g2" style="gap:10px;margin-bottom:10px">
        <label class="f">Une étiquette par<select id="etPar"><option value="salle">Salle (une enveloppe par salle)</option><option value="module">Module (une enveloppe par module, toutes salles)</option></select></label>
        <label class="f">Jour<select id="etDay"><option value="">Tous les jours</option>${ok ? R.prep.days.map(d => `<option value="${d.i}">${esc(d.label)}</option>`).join('') : ''}</select></label>
      </div>
      <button class="btn p" id="xEtq" ${ok ? '' : 'disabled'}>Télécharger les étiquettes .docx</button></div>
    <div class="card"><h2>Sauvegarde du projet</h2><p class="mute">Un fichier .json contenant tout le projet (paramètres, données, calendrier et verrous), à rouvrir plus tard avec « Ouvrir un projet ».</p>
      <button class="btn" id="xJson">Télécharger la sauvegarde .json</button></div>
  </div>`;
  const stamp = () => (P.params.annee || '').replace(/\W+/g, '-');
  $('xProg').onclick = async () => { busy(true, 'Préparation du Word…'); try { const b = await X.wordProgramme(docx, R, logo(), { effectifs: $('xEff').checked }); busy(false); download('Programme_examens_' + stamp() + '.docx', b, DOCX); } catch (e) { busy(false); toast('Erreur : ' + e.message); } };
  $('xXls').onclick = async () => { busy(true, 'Préparation du classeur…'); try { const b = await X.excelComplet(ExcelJS, R, logo()); busy(false); download('Calendrier_examens_' + stamp() + '.xlsx', b, XLSX); } catch (e) { busy(false); toast('Erreur : ' + e.message); } };
  $('xSurv').onclick = async () => { busy(true, 'Préparation du Word…'); try { const b = await X.wordSurveillance(docx, R, logo()); busy(false); download('Planning_surveillance_' + stamp() + '.docx', b, DOCX); } catch (e) { busy(false); toast('Erreur : ' + e.message); } };
  $('xJson').onclick = saveProject;
  $('xEtq').onclick = async () => { busy(true, 'Préparation des étiquettes…'); await later(() => 0); try { const dv = $('etDay').value; const b = await X.wordEtiquettes(docx, R, logo(), { par: $('etPar').value, jour: dv === '' ? '' : +dv }); busy(false); download('Etiquettes_enveloppes_' + (dv === '' ? 'session' : R.prep.days[+dv].date) + '.docx', b, DOCX); } catch (e) { busy(false); toast('Erreur : ' + e.message); } };
  $('xConv').onclick = async () => { busy(true, 'Préparation des convocations…'); await later(() => 0); try { const dt = $('cDate').value ? $('cDate').value.split('-').reverse().join('/') : ''; const b = await X.wordConvocations(docx, R, logo(), { dateEdition: dt, extras: $('cExtra').checked, personne: $('cWho').value }); busy(false); download('Convocations_surveillants_' + stamp() + ($('cWho').value ? '_' + $('cWho').value.replace(/[^\w]+/g, '_') : '') + '.docx', b, DOCX); } catch (e) { busy(false); toast('Erreur : ' + e.message); } };
  $('xPV').onclick = async () => { busy(true, 'Préparation des procès-verbaux… (peut prendre jusqu\'à une minute)'); await later(() => 0); try { const dv = $('pvDay').value; const b = await X.wordPV(docx, R, logo(), { lang: $('pvLang').value, jour: dv === '' ? '' : +dv, emargement: $('pvEm').checked }); busy(false); download('PV_salles_' + (dv === '' ? 'session' : R.prep.days[+dv].date) + '.docx', b, DOCX); } catch (e) { busy(false); toast('Erreur : ' + e.message); } };
}
function todayIso() { const d = new Date(); return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0'); }
function saveProject() { download('Projet_examens_' + (P.params.annee || '').replace(/\W+/g, '-') + '.json', JSON.stringify(P), 'application/json'); }

/* ---------- vue : recherche étudiant ---------- */
function vEtu(m) {
  m.innerHTML = `<h1>Recherche étudiant</h1><p class="mute">Tapez un nom ou un CNE pour afficher sa convocation : date, séance, module et salle.</p>
  <input type="search" id="eq" placeholder="Nom ou CNE…" style="max-width:420px"><div id="eres" style="margin-top:14px"></div>`;
  const draw = () => {
    const q = $('eq').value.trim().toLowerCase(); const el = $('eres');
    if (!R || !R.alloc) { el.innerHTML = '<div class="alert">Générez d\'abord le calendrier.</div>'; return; }
    if (q.length < 2) { el.innerHTML = '<p class="mute">Au moins 2 caractères.</p>'; return; }
    const prep = R.prep;
    const hits = prep.etu.map((s, i) => [s, i]).filter(([s]) => s.nom.toLowerCase().includes(q) || s.cne.toLowerCase().includes(q)).slice(0, 20);
    const where = i => { const out = []; R.alloc.slots.forEach(sl => sl.rooms.forEach(rm => rm.parts.forEach(pt => { if (pt.etu.includes(i)) out.push([sl, pt.code, rm.room.nom]); }))); return out; };
    el.innerHTML = hits.length ? hits.map(([s, i]) => `<div class="card" style="margin-bottom:10px"><h3>${esc(s.nom)} <span class="small mute">${esc(s.cne)} · ${esc(s.filiere)} ${esc(s.sem)} · ${esc(s.parcours)}</span></h3>
      <div class="scroll"><table class="stack"><thead><tr><th>Date</th><th>Horaire</th><th>Module</th><th>Salle</th></tr></thead><tbody>${where(i).map(([sl, c, r]) => `<tr><td>${esc(prep.days[sl.d].label)}</td><td>${esc(horaire(sl.s))}</td><td>${esc(prep.mods[c].titre)} <span class="small mute">(${esc(c)})</span></td><td><b>${esc(r)}</b></td></tr>`).join('')}</tbody></table></div></div>`).join('') : '<p class="mute">Aucun étudiant trouvé.</p>';
  };
  $('eq').addEventListener('input', draw); draw();
}

/* ---------- projet : ouvrir / sauvegarder ---------- */
$('bSave').onclick = saveProject;
$('fOpen').onchange = async e => {
  const f = e.target.files[0]; if (!f) return;
  try { const o = JSON.parse(await f.text()); if (!o.params || !Array.isArray(o.salles)) throw new Error('fichier non reconnu'); P = Object.assign(E.defaultProject(), o); P.params = Object.assign(E.defaultProject().params, o.params); persist(); R = null; if (Object.keys(P.plan || {}).length && hasData()) await compute('recompute'); else render(); toast('Projet ouvert.'); }
  catch (err) { toast('Ouverture impossible : ' + err.message); }
  e.target.value = '';
};
addEventListener('keydown', e => { if (e.key === 'Escape') { $('modal').classList.remove('open'); $('panel').classList.remove('open'); } });

/* ---------- démarrage ---------- */
(async () => {
  const saved = await loadLocal();
  if (saved && saved.params) { P = Object.assign(E.defaultProject(), saved); P.params = Object.assign(E.defaultProject().params, saved.params); }
  route();
  if (Object.keys(P.plan || {}).length && hasData()) compute('recompute');
})();
}
