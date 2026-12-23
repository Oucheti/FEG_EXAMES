/* Moteur de planification des examens — pur JavaScript, sans dépendance.
   Utilisable dans le navigateur (window.Engine) et dans Node (module.exports). */
(function (root) {
  'use strict';

  const JOURS = ['Dimanche', 'Lundi', 'Mardi', 'Mercredi', 'Jeudi', 'Vendredi', 'Samedi'];
  const norm = s => String(s == null ? '' : s).trim();
  const up = s => norm(s).toUpperCase();
  const key = (d, s) => d + '|' + s;

  function parseDate(v) {
    if (v instanceof Date && !isNaN(v)) return new Date(v.getFullYear(), v.getMonth(), v.getDate());
    const t = norm(v);
    let m = t.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
    if (m) return new Date(+m[1], +m[2] - 1, +m[3]);
    m = t.match(/^(\d{1,2})[\/.-](\d{1,2})[\/.-](\d{2,4})$/);
    if (m) return new Date(+(m[3].length === 2 ? '20' + m[3] : m[3]), +m[2] - 1, +m[1]);
    return null;
  }
  const pad = n => String(n).padStart(2, '0');
  const iso = d => d.getFullYear() + '-' + pad(d.getMonth() + 1) + '-' + pad(d.getDate());
  const frDate = d => pad(d.getDate()) + '/' + pad(d.getMonth() + 1) + '/' + d.getFullYear();
  function dayLabel(dateStr, short) {
    const d = parseDate(dateStr); if (!d) return norm(dateStr);
    return short ? JOURS[d.getDay()].slice(0, 3) + '. ' + pad(d.getDate()) + '/' + pad(d.getMonth() + 1)
                 : JOURS[d.getDay()] + ' ' + frDate(d);
  }
  const semNum = s => { const m = up(s).match(/(\d+)/); return m ? +m[1] : 0; };
  const normSem = s => { const n = semNum(s); return n ? 'S' + n : up(s); };
  const yes = v => /^(o|oui|y|yes|1|x|vrai|true)$/i.test(norm(v));

  function defaultProject() {
    return {
      version: 1,
      params: {
        etablissement: 'Université Moulay Ismaïl',
        faculte: "Faculté d'Économie et de Gestion – Errachidia",
        annee: '2026-2027',
        session: "Session d'automne (ordinaire)",
        seances: [
          { n: 1, debut: '08:00', fin: '09:30' }, { n: 2, debut: '10:00', fin: '11:30' },
          { n: 3, debut: '12:00', fin: '13:30' }, { n: 4, debut: '14:00', fin: '15:30' },
          { n: 5, debut: '16:00', fin: '17:30' }, { n: 6, debut: '18:00', fin: '19:30' }],
        jours: [],
        semSeances: 'S1:1,2; S2:1,2; S3:3,4; S4:3,4; S5:5,6; S6:5,6',
        tauxMax: 100, minAmphi: 70, minSalle: 25, sansMixite: true,
        survMaxParJour: 5, survSeancesDefaut: 8, survJoursDefaut: 2, respPresent: true,
        ville: '', signataire: 'Le Doyen', nomArabe: '', consignes: ''
      },
      salles: [], modules: [], etudiants: [], surveillants: [],
      plan: {}, logo: null
    };
  }

  // "S1:1,2; S3:3,4" -> {S1:[1,2], S3:[3,4]}
  function parseSemMap(txt) {
    const out = {};
    norm(txt).split(/[;\n]+/).forEach(part => {
      const m = part.split(':'); if (m.length < 2) return;
      const s = normSem(m[0]); const list = m[1].split(/[,\s]+/).map(Number).filter(Boolean);
      if (s && list.length) out[s] = list;
    });
    return out;
  }

  /* ---------- préparation & validation ---------- */
  function prepare(P) {
    const p = P.params, errors = [], warnings = [];
    const seanceNums = p.seances.map(s => +s.n);
    const semMap = parseSemMap(p.semSeances);
    const days = (p.jours || []).map((j, i) => {
      const d = parseDate(j.date);
      const sc = (Array.isArray(j.seances) ? j.seances : String(j.seances || '').split(/[,\s;]+/)).map(Number).filter(n => seanceNums.includes(n));
      const none = String(j.seances).trim() === '-';
      return { i, date: d ? iso(d) : norm(j.date), label: dayLabel(j.date), short: dayLabel(j.date, true),
        seances: none ? [] : (sc.length ? sc : seanceNums.slice()), override: parseSemMap(j.override || '') };
    });
    if (!days.length) errors.push("Aucune date d'examen n'est saisie (Paramètres).");

    const salles = P.salles.filter(r => r.dispo !== false && +r.cap > 0).map((r, i) => ({
      i, nom: norm(r.nom), type: /amph/i.test(r.type || r.nom) ? 'Amphi' : 'Salle', cap: +r.cap, surv: Math.max(1, +r.surv || 1) }));
    if (!salles.length) errors.push('Aucune salle disponible (Données › Salles).');

    const mods = {}, modList = [];
    P.modules.forEach(m => {
      const code = up(m.code); if (!code) return;
      if (mods[code]) { warnings.push('Module en double : ' + code); return; }
      const o = { code, titre: norm(m.titre) || code, filiere: norm(m.filiere), sem: normSem(m.sem), parcours: norm(m.parcours) || 'Tronc commun',
        resp: norm(m.resp), groupe: up(m.groupe), dateImp: m.dateImp ? (parseDate(m.dateImp) ? iso(parseDate(m.dateImp)) : '') : '', seanceImp: +m.seanceImp || 0, etu: [] };
      mods[code] = o; modList.push(o);
    });
    if (!modList.length) errors.push('Aucun module (Données › Modules).');

    const etu = [], seen = {};
    const unknown = new Set();
    P.etudiants.forEach(s => {
      const cne = norm(s.cne) || norm(s.nom); if (!cne) return;
      const idx = etu.length;
      etu.push({ cne, nom: norm(s.nom), filiere: norm(s.filiere), sem: normSem(s.sem), parcours: norm(s.parcours) || 'Tronc commun' });
      (s.mods || []).forEach(c => {
        const code = up(c);
        if (!mods[code]) { unknown.add(code); return; }
        mods[code].etu.push(idx);
      });
    });
    if (unknown.size) warnings.push('Codes de module inconnus dans les listes d\'étudiants (ignorés) : ' + [...unknown].slice(0, 12).join(', ') + (unknown.size > 12 ? '…' : ''));
    modList.forEach(m => { if (!m.etu.length) warnings.push('Aucun étudiant inscrit au module ' + m.code + ' — il ne sera pas planifié.'); });
    modList.forEach(m => m.etu.sort((a, b) => etu[a].nom.localeCompare(etu[b].nom, 'fr')));

    // épreuves = modules regroupés (épreuve commune) ou seuls
    const ep = {}, epList = [];
    modList.filter(m => m.etu.length).forEach(m => {
      const id = m.groupe ? 'G:' + m.groupe : 'M:' + m.code;
      if (!ep[id]) { ep[id] = { id, mods: [], sem: m.sem, joint: !!m.groupe, label: m.groupe || m.code }; epList.push(ep[id]); }
      ep[id].mods.push(m.code);
      if (ep[id].sem !== m.sem) warnings.push('Épreuve commune ' + m.groupe + ' : modules de semestres différents.');
      m.ep = id;
    });
    epList.forEach(e => {
      const set = new Set(); e.mods.forEach(c => mods[c].etu.forEach(i => set.add(i)));
      e.etu = set; e.n = set.size;
      e.resp = [...new Set(e.mods.map(c => mods[c].resp).filter(Boolean))];
      e.filieres = [...new Set(e.mods.map(c => mods[c].filiere))];
      e.titre = e.joint ? mods[e.mods[0]].titre : mods[e.mods[0]].titre;
      const imp = e.mods.map(c => mods[c]).find(m => m.dateImp || m.seanceImp);
      e.imp = imp ? { date: imp.dateImp, seance: imp.seanceImp } : null;
    });
    // incompatibilités (étudiants communs)
    const byStu = etu.map(() => []);
    epList.forEach((e, k) => e.etu.forEach(i => byStu[i].push(k)));
    const conflict = epList.map(() => new Set());
    byStu.forEach(list => { for (let a = 0; a < list.length; a++) for (let b = a + 1; b < list.length; b++) { conflict[list[a]].add(list[b]); conflict[list[b]].add(list[a]); } });
    epList.forEach((e, k) => { e.k = k; e.conf = conflict[k]; });

    // créneaux autorisés par semestre
    const slotsFor = sem => {
      const out = [];
      days.forEach(d => {
        let allowed = Object.keys(d.override).length ? (d.override[sem] || []) : (semMap[sem] || seanceNums);
        allowed.filter(n => d.seances.includes(n)).forEach(n => out.push(key(d.i, n)));
      });
      return out;
    };
    const sems = [...new Set(epList.map(e => e.sem))];
    const semSlots = {}; sems.forEach(s => semSlots[s] = slotsFor(s));
    sems.forEach(s => { if (!semSlots[s].length) errors.push('Aucune séance autorisée pour ' + s + ' (Paramètres › séances par semestre).'); });

    const capTotal = salles.reduce((a, r) => a + Math.floor(r.cap * p.tauxMax / 100), 0);
    const survTotal = salles.reduce((a, r) => a + r.surv, 0);
    return { P, p, days, salles, mods, modList, etu, ep, epList, semSlots, byStu, capTotal, survTotal, errors, warnings, seanceNums };
  }

  /* ---------- répartition des salles pour un créneau ---------- */
  function minOcc(r, p) { return r.type === 'Amphi' ? +p.minAmphi || 0 : +p.minSalle || 0; }

  function knapCandidates(rooms, avail, demand, p, k) {
    // best[sv] = [capacité max, indices] ; minimise le nombre de surveillants
    let best = new Map([[0, [0, []]]]);
    avail.forEach(i => {
      const r = rooms[i], c = Math.floor(r.cap * p.tauxMax / 100);
      const next = new Map(best);
      best.forEach(([cp, ids], sv) => {
        const nsv = sv + r.surv, ncp = cp + c, cur = next.get(nsv);
        if (!cur || cur[0] < ncp) next.set(nsv, [ncp, ids.concat(i)]);
      });
      best = next;
    });
    return [...best.entries()].filter(([, v]) => v[0] >= demand).sort((a, b) => a[0] - b[0] || b[1][0] - a[1][0]).slice(0, k || 8).map(([sv, v]) => ({ sv, cap: v[0], ids: v[1] }));
  }
  function fillRooms(rooms, ids, demand, p) {
    const chosen = ids.map(i => rooms[i]);
    const caps = chosen.map(r => Math.floor(r.cap * p.tauxMax / 100));
    const tot = caps.reduce((a, b) => a + b, 0);
    const q = caps.map(c => Math.floor(c * demand / tot));
    let i = 0, guard = 0;
    while (q.reduce((a, b) => a + b, 0) < demand && guard++ < 100000) { const j = i % q.length; if (q[j] < caps[j]) q[j]++; i++; }
    const ok = chosen.length === 1 || chosen.every((r, j) => q[j] >= minOcc(r, p));
    return ok ? chosen.map((r, j) => ({ room: r, n: q[j] })) : null;
  }
  // groups: [{fil, demand}] -> {fil: [{room,n}]} ou null
  function chooseRooms(rooms, groups, p) {
    const perms = groups.length <= 1 ? [groups] : groups.length === 2 ? [groups, groups.slice().reverse()] :
      [groups.slice().sort((a, b) => b.demand - a.demand), groups.slice().sort((a, b) => a.demand - b.demand)];
    const maxTry = groups.length > 3 ? 2 : 3;
    let best = null;
    for (const order of perms) {
      const rec = (gi, avail, acc, sv) => {
        if (gi === order.length) { if (!best || sv < best.sv) best = { sv, plan: Object.assign({}, acc) }; return; }
        if (best && sv >= best.sv) return;
        const g = order[gi];
        if (!g.demand) { acc[g.fil] = []; rec(gi + 1, avail, acc, sv); return; }
        const cands = knapCandidates(rooms, avail, g.demand, p, gi === order.length - 1 ? 4 : 6);
        let tried = 0;
        for (const c of cands) {
          let f = fillRooms(rooms, c.ids, g.demand, p);
          if (!f) continue;
          acc[g.fil] = f;
          rec(gi + 1, avail.filter(i => !c.ids.includes(i)), acc, sv + c.sv);
          if (++tried >= maxTry) break;
        }
        // repli : une salle seule trop peu remplie pour un petit effectif
        if (!tried) {
          const single = avail.filter(i => Math.floor(rooms[i].cap * p.tauxMax / 100) >= g.demand).sort((a, b) => rooms[a].surv - rooms[b].surv || rooms[a].cap - rooms[b].cap)[0];
          if (single !== undefined) { acc[g.fil] = [{ room: rooms[single], n: g.demand }]; rec(gi + 1, avail.filter(i => i !== single), acc, sv + rooms[single].surv); }
        }
      };
      rec(0, rooms.map((r, i) => i), {}, 0);
    }
    return best;
  }
  // une salle = un seul module (donc une seule filière) ; un étudiant inscrit deux fois à une épreuve commune n'est compté qu'une fois
  function slotGroups(prep, eps) {
    const seen = new Set(), out = [];
    const codes = [];
    eps.forEach(e => e.mods.forEach(c => codes.push(c)));
    codes.sort((a, b) => prep.mods[b].etu.length - prep.mods[a].etu.length || a.localeCompare(b));
    codes.forEach(c => {
      const list = prep.mods[c].etu.filter(i => !seen.has(i)); list.forEach(i => seen.add(i));
      out.push({ fil: c, code: c, filiere: prep.mods[c].filiere || '—', codes: [c], etu: list, demand: list.length });
    });
    return out;
  }
  /* ---------- planification des épreuves ---------- */
  function schedule(prep, current, opts) {
    opts = opts || {};
    const p = prep.p, plan = {}, unplaced = [];
    const slotEps = {};
    const resps = {};
    const place = (e, sk) => { plan[e.id] = { slot: sk, locked: !!(current && current[e.id] && current[e.id].locked) }; (slotEps[sk] = slotEps[sk] || []).push(e); e.resp.forEach(r => (resps[sk] = resps[sk] || new Set()).add(r)); };
    const stuDay = new Map(); // élève -> Map(jour -> nb)
    const respDays = {};
    const survIdx = {}; (prep.P.surveillants || []).forEach(x => survIdx[norm(x.nom).toLowerCase()] = x);
    const respMax = r => { const x = survIdx[r.toLowerCase()]; const v = x && x.joursMax !== '' && x.joursMax != null ? +x.joursMax : +p.survJoursDefaut; return v || 99; };
    const markResp = (e, sk) => { const d = sk.split('|')[0]; e.resp.forEach(r => (respDays[r] = respDays[r] || new Set()).add(d)); };
    const addStu = (e, sk) => { const d = sk.split('|')[0]; e.etu.forEach(i => { let m = stuDay.get(i); if (!m) stuDay.set(i, m = new Map()); m.set(d, (m.get(d) || 0) + 1); }); };
    const feasible = (e, sk) => {
      const others = slotEps[sk] || [];
      if (others.some(o => e.conf.has(o.k))) return 'conflit étudiants';
      if (e.resp.some(r => resps[sk] && resps[sk].has(r))) return 'responsable déjà mobilisé';
      const groups = slotGroups(prep, others.concat([e]));
      if (!chooseRooms(prep.salles, groups, p)) return 'capacité des salles insuffisante';
      return '';
    };
    // 1) verrouillés / imposés
    const fixed = [], free = [];
    prep.epList.forEach(e => {
      const cur = current && current[e.id];
      if (opts.keepLocked !== false && cur && cur.locked && cur.slot) fixed.push([e, cur.slot]);
      else if (e.imp && (e.imp.date || e.imp.seance)) {
        const cand = prep.semSlots[e.sem].concat(prep.days.flatMap(d => d.seances.map(s => key(d.i, s))))
          .filter((v, i, a) => a.indexOf(v) === i)
          .filter(sk => { const [d, s] = sk.split('|'); return (!e.imp.date || prep.days[+d].date === e.imp.date) && (!e.imp.seance || +s === e.imp.seance); });
        if (cand.length) fixed.push([e, cand[0]]); else free.push(e);
      } else free.push(e);
    });
    const released = [];
    fixed.forEach(([e, sk]) => {
      const others = slotEps[sk] || [];
      if (others.some(o => e.conf.has(o.k)) || e.resp.some(r => resps[sk] && resps[sk].has(r))) { released.push(e); free.push(e); return; }
      place(e, sk); addStu(e, sk); markResp(e, sk); plan[e.id].locked = true;
    });
    // 2) les autres, des plus contraintes aux plus souples
    free.sort((a, b) => (b.joint - a.joint) || (b.conf.size - a.conf.size) || (b.n - a.n));
    const slotLoad = sk => (slotEps[sk] || []).reduce((a, e) => a + e.n, 0);
    free.forEach(e => {
      const slots = prep.semSlots[e.sem] || [];
      let best = null, why = {};
      slots.forEach((sk, order) => {
        const r = feasible(e, sk); if (r) { why[r] = 1; return; }
        const d = sk.split('|')[0];
        let same = 0; e.etu.forEach(i => { const m = stuDay.get(i); if (m) same += m.get(d) || 0; });
        const newRespDays = e.resp.filter(r => respDays[r] && respDays[r].size >= respMax(r) && !respDays[r].has(d)).length;
        const cost = newRespDays * 5000 + same * 1000 / Math.max(1, e.n) + slotLoad(sk) / Math.max(1, prep.capTotal) * 100 + order * 0.01;
        if (!best || cost < best.cost) best = { sk, cost };
      });
      if (best) { place(e, best.sk); addStu(e, best.sk); markResp(e, best.sk); }
      else unplaced.push({ ep: e, raison: Object.keys(why).join(', ') || 'aucune séance autorisée' });
    });
    return { plan, unplaced, released };
  }

  /* ---------- répartition salles + étudiants ---------- */
  function allocate(prep, plan) {
    const p = prep.p, slots = [], issues = [];
    const bySlot = {};
    prep.epList.forEach(e => { const pl = plan[e.id]; if (pl && pl.slot) (bySlot[pl.slot] = bySlot[pl.slot] || []).push(e); });
    // contrôles (utile après déplacements manuels)
    Object.entries(bySlot).forEach(([sk, eps]) => {
      for (let a = 0; a < eps.length; a++) for (let b = a + 1; b < eps.length; b++)
        if (eps[a].conf.has(eps[b].k)) issues.push({ slot: sk, msg: 'Conflit : des étudiants passent « ' + eps[a].titre + ' » et « ' + eps[b].titre + ' » à la même séance.' });
      const rs = {}; eps.forEach(e => e.resp.forEach(r => { if (rs[r] && rs[r] !== e.id) issues.push({ slot: sk, msg: r + ' est responsable de deux épreuves différentes à la même séance.' }); rs[r] = e.id; }));
    });
    Object.keys(bySlot).sort((a, b) => { const [d1, s1] = a.split('|').map(Number), [d2, s2] = b.split('|').map(Number); return d1 - d2 || s1 - s2; }).forEach(sk => {
      const eps = bySlot[sk]; const [d, s] = sk.split('|').map(Number);
      const groups = slotGroups(prep, eps);
      const ch = chooseRooms(prep.salles, groups, p);
      const rooms = [];
      if (!ch) { issues.push({ slot: sk, msg: 'Capacité insuffisante : ' + groups.reduce((a, g) => a + g.demand, 0) + ' étudiants pour ' + prep.capTotal + ' places.' }); }
      groups.forEach(g => {
        const flat = g.etu.map(i => [g.code, i]);
        const list = ch ? ch.plan[g.fil] : [];
        let pos = 0;
        list.forEach(({ room, n }) => {
          const part = flat.slice(pos, pos + n); pos += n;
          const parts = []; part.forEach(([c, i]) => { let q = parts.find(x => x.code === c); if (!q) parts.push(q = { code: c, etu: [] }); q.etu.push(i); });
          rooms.push({ room, fil: g.filiere, n, parts });
        });
        if (ch && pos < flat.length) issues.push({ slot: sk, msg: (flat.length - pos) + ' étudiants non placés (' + g.code + ').' });
      });
      rooms.sort((a, b) => a.room.i - b.room.i);
      const sem = eps[0].sem;
      slots.push({ key: sk, d, s, sem, eps, rooms, demand: groups.reduce((a, g) => a + g.demand, 0),
        cap: rooms.reduce((a, r) => a + r.room.cap, 0), surv: rooms.reduce((a, r) => a + r.room.surv, 0) });
    });
    return { slots, issues };
  }

  /* ---------- surveillance ---------- */
  function surveillance(prep, alloc) {
    const p = prep.p, M = Math.max(1, +p.survMaxParJour || 5);
    const slots = alloc.slots; const need = {}; slots.forEach(sl => need[sl.key] = sl.surv);
    const dayIdx = [...new Set(slots.map(sl => sl.d))].sort((a, b) => a - b);
    const slotsOfDay = d => slots.filter(sl => sl.d === d).map(sl => sl.key);
    const dayCap = d => Math.min(M, slotsOfDay(d).length);
    // responsables -> créneaux de leurs modules
    const respSlots = {};
    slots.forEach(sl => sl.eps.forEach(e => e.mods.forEach(c => { const r = prep.mods[c].resp; if (r) (respSlots[r.toLowerCase()] = respSlots[r.toLowerCase()] || new Set()).add(sl.key); })));
    const seenNames = new Set();
    const people = (prep.P.surveillants || []).filter(x => { const k = norm(x.nom).toLowerCase(); if (!k || seenNames.has(k)) { if (k) prep.warnings.push('Surveillant en double ignoré : ' + norm(x.nom)); return false; } seenNames.add(k); return true; }).map((x, i) => {
      const nom = norm(x.nom);
      const q = +x.seances || +p.survSeancesDefaut || 8;
      const jm = x.joursMax === '' || x.joursMax == null ? (/doct/i.test(x.statut) ? 0 : (+p.survJoursDefaut || 0)) : +x.joursMax;
      const indispo = new Set(String(x.indispo || '').split(/[;,]+/).map(t => { const dd = parseDate(t.trim()); return dd ? iso(dd) : ''; }).filter(Boolean));
      const mand = p.respPresent ? [...(respSlots[nom.toLowerCase()] || [])] : [];
      return { i, nom, statut: norm(x.statut) || 'Professeur', q, joursMax: jm, lead: x.responsable === undefined ? !/doct/i.test(x.statut) : (x.responsable === true || yes(x.responsable)),
        indispo, mand: new Set(mand), assign: new Set(), extra: false };
    });
    // responsables de module absents de la liste des surveillants
    const known = new Set(people.map(x => x.nom.toLowerCase()));
    const missingResp = Object.keys(respSlots).filter(r => !known.has(r));

    const Q = +p.survSeancesDefaut || 8, J = +p.survJoursDefaut || 2;
    const peak = {}; dayIdx.forEach(d => peak[d] = Math.max(0, ...slotsOfDay(d).map(k => need[k])));
    const loadNeed = {}; dayIdx.forEach(d => loadNeed[d] = slotsOfDay(d).reduce((a, k) => a + need[k], 0));
    function rng(seed) { let x = seed * 2654435761 % 4294967296 || 1; return () => (x = (x * 1664525 + 1013904223) % 4294967296) / 4294967296; }

    function attempt(seed) {
      const rnd = rng(seed + 1), noise = seed ? 0.35 : 0;
      const rem = Object.assign({}, need);
      const pres = {}, planned = {}; dayIdx.forEach(d => { pres[d] = 0; planned[d] = 0; });
      const A = new Map(); people.forEach(pp => A.set(pp, new Set(pp.mand)));
      people.forEach(pp => pp.mand.forEach(k => rem[k]--));
      const okDay = (pp, d) => !pp.indispo.has(prep.days[d].date);
      const dayScore = d => ((peak[d] - pres[d]) / Math.max(1, peak[d])) * 2 + (loadNeed[d] - planned[d]) / Math.max(1, loadNeed[d]) + (noise ? (rnd() - 0.5) * noise : 0);
      // 1) choix des jours et de la charge par jour
      const order = people.slice().sort((a, b) => (b.mand.size - a.mand.size) || ((a.joursMax || 99) - (b.joursMax || 99)) || (noise ? rnd() - 0.5 : 0));
      const loads = new Map(), daysMap = new Map();
      const planPerson = (pp, q, jm, mandSet) => {
        const ds = new Set([...mandSet].map(k => +k.split('|')[0]));
        const maxDays = jm || dayIdx.length;
        const capOf = set => [...set].reduce((a, d) => a + dayCap(d), 0);
        const wantDays = jm ? jm : Math.min(dayIdx.length, Math.ceil(q / 2));
        while (ds.size < maxDays && (capOf(ds) < q || ds.size < wantDays)) {
          const maxCap = Math.max(0, ...dayIdx.map(dayCap));
          let cand = dayIdx.filter(d => !ds.has(d) && okDay(pp, d)).sort((a, b) => dayScore(b) - dayScore(a));
          // garder seulement les jours qui permettent encore d'atteindre le quota
          const reach = cand.filter(d => capOf(new Set([...ds, d])) + (maxDays - ds.size - 1) * maxCap >= q);
          if (reach.length) cand = reach; else cand.sort((a, b) => dayCap(b) - dayCap(a) || dayScore(b) - dayScore(a));
          if (!cand.length) break; ds.add(cand[0]);
        }
        const l = {}; [...ds].forEach(d => { l[d] = slotsOfDay(d).filter(k => mandSet.has(k)).length; });
        let left = q - mandSet.size;
        [...ds].forEach(d => { if (l[d] === 0 && left > 0) { l[d] = 1; left--; } });
        while (left > 0) {
          const cand = [...ds].filter(d => l[d] < dayCap(d)).sort((a, b) => ((loadNeed[b] - planned[b]) / dayCap(b) - l[b]) - ((loadNeed[a] - planned[a]) / dayCap(a) - l[a]));
          if (!cand.length) break; l[cand[0]]++; left--;
        }
        [...ds].forEach(d => { pres[d]++; planned[d] += l[d]; });
        return { ds, l };
      };
      order.forEach(pp => { const r = planPerson(pp, pp.q, pp.joursMax, pp.mand); daysMap.set(pp, r.ds); loads.set(pp, r.l); });
      // 2) affectation séance par séance (glouton de Gale–Ryser), jour par jour
      const realize = (list) => {
        dayIdx.forEach(d => {
          const ks = slotsOfDay(d);
          list.filter(pp => daysMap.get(pp).has(d)).map(pp => ({ pp, l: loads.get(pp)[d] - ks.filter(k => A.get(pp).has(k)).length }))
            .filter(x => x.l > 0).sort((a, b) => b.l - a.l)
            .forEach(({ pp, l }) => ks.filter(k => !A.get(pp).has(k) && rem[k] > 0).sort((a, b) => rem[b] - rem[a]).slice(0, l).forEach(k => { A.get(pp).add(k); rem[k]--; }));
        });
      };
      realize(order);
      // 3) compléter les personnes encore sous leur quota
      people.forEach(pp => {
        const set = A.get(pp); let left = pp.q - set.size; if (left <= 0) return;
        const ds = daysMap.get(pp);
        const cand = [...ds].concat(dayIdx.filter(d => !ds.has(d) && okDay(pp, d)));
        for (const d of cand) {
          if (left <= 0) break;
          if (!ds.has(d) && pp.joursMax && ds.size >= pp.joursMax) continue;
          const ks = slotsOfDay(d); let used = ks.filter(k => set.has(k)).length;
          ks.filter(k => !set.has(k) && rem[k] > 0).sort((a, b) => rem[b] - rem[a]).forEach(k => { if (left > 0 && used < dayCap(d)) { set.add(k); rem[k]--; used++; left--; ds.add(d); } });
        }
      });
      // 4) surveillants à ajouter
      const extras = [];
      const peakR = d => Math.max(0, ...slotsOfDay(d).map(k => rem[k]));
      const sumR = d => slotsOfDay(d).reduce((a, k) => a + Math.max(0, rem[k]), 0);
      let guard = 0;
      while (Object.values(rem).some(v => v > 0) && guard++ < 2000) {
        const pp = { nom: 'Surveillant(e) à ajouter ' + pad(extras.length + 1), statut: 'À recruter', q: Q, joursMax: J, lead: true, indispo: new Set(), mand: new Set(), extra: true };
        const set = new Set(); let left = Q;
        const ds = dayIdx.filter(d => sumR(d) > 0).sort((a, b) => (peakR(b) * 3 + sumR(b) / dayCap(b)) - (peakR(a) * 3 + sumR(a) / dayCap(a)) || (noise ? rnd() - 0.5 : 0)).slice(0, J);
        // répartir la charge entre les jours choisis au prorata du besoin
        const tot = ds.reduce((a, d) => a + Math.min(dayCap(d), sumR(d)), 0);
        ds.forEach((d, j) => {
          const share = j === ds.length - 1 ? left : Math.min(left, Math.round(Q * Math.min(dayCap(d), sumR(d)) / Math.max(1, tot)));
          slotsOfDay(d).filter(k => rem[k] > 0).sort((a, b) => rem[b] - rem[a]).slice(0, Math.min(dayCap(d), share)).forEach(k => { set.add(k); rem[k]--; left--; });
        });
        if (!set.size) break;
        extras.push(Object.assign(pp, { assign: set }));
      }
      // 5) réparation : vider les derniers surveillants ajoutés peu chargés vers ceux qui ont encore de la place
      const dOf = k => +k.split('|')[0];
      const canTake = (x, k) => {
        if (x.assign.has(k) || x.assign.size >= Q) return false;
        const ds = new Set([...x.assign].map(dOf)); const d = dOf(k);
        if (!ds.has(d) && ds.size >= J) return false;
        return [...x.assign].filter(q => dOf(q) === d).length < dayCap(d);
      };
      let changed = true;
      while (changed) {
        changed = false;
        extras.sort((a, b) => a.assign.size - b.assign.size);
        const x = extras[0]; if (!x || extras.length < 2) break;
        const moves = [];
        const ok = [...x.assign].every(k => { const y = extras.slice(1).find(y => canTake(y, k) && !moves.some(m => m[1] === y && m[0] === k)); if (y) { moves.push([k, y]); y.assign.add(k); return true; } return false; });
        if (ok) { extras.shift(); changed = true; }
        else moves.forEach(([k, y]) => y.assign.delete(k));
      }
      extras.forEach((x, i) => x.nom = 'Surveillant(e) à ajouter ' + pad(i + 1));
      return { A, extras, rem };
    }
    let best = null;
    for (let seed = 0; seed < (p.survEssais || 150); seed++) {
      const r = attempt(seed);
      const score = r.extras.length * 1000 + r.extras.filter(x => x.assign.size < Q).length;
      if (!best || score < best.score) best = Object.assign(r, { score, seed });
    }
    people.forEach(pp => { pp.assign = best.A.get(pp); });
    const extras = best.extras.map((x, i) => Object.assign(x, { i: people.length + i }));
    const all = people.concat(extras);
    // 6) répartition dans les salles : responsable de salle puis surveillants
    const roomStaff = {};
    const warnLead = [];
    slots.forEach(sl => {
      const here = all.filter(pp => pp.assign.has(sl.key));
      const staff = sl.rooms.map(() => []), chef = sl.rooms.map(() => null);
      const used = new Set();
      // responsable de module -> chef d'une salle de son module
      here.filter(pp => pp.mand.has(sl.key)).forEach(pp => {
        const cand = sl.rooms.map((r, j) => [r, j]).filter(([r, j]) => !chef[j] && r.parts.some(pt => (prep.mods[pt.code].resp || '').toLowerCase() === pp.nom.toLowerCase())).sort((a, b) => b[0].n - a[0].n)[0];
        if (cand && pp.lead) { chef[cand[1]] = pp; staff[cand[1]].push(pp); used.add(pp); }
      });
      const leaders = here.filter(pp => !used.has(pp) && pp.lead).sort((a, b) => (a.extra - b.extra));
      sl.rooms.map((r, j) => [r, j]).sort((a, b) => b[0].room.cap - a[0].room.cap).forEach(([r, j]) => {
        if (!chef[j] && leaders.length) { const pp = leaders.shift(); chef[j] = pp; staff[j].push(pp); used.add(pp); }
      });
      if (chef.some(c => !c)) warnLead.push(sl.key);
      const pool = here.filter(pp => !used.has(pp)).sort((a, b) => (a.lead - b.lead));
      sl.rooms.map((r, j) => [r, j]).sort((a, b) => b[0].room.cap - a[0].room.cap).forEach(([r, j]) => {
        while (staff[j].length < r.room.surv && pool.length) staff[j].push(pool.shift());
      });
      // surplus éventuel (personnes affectées en trop) : salle la plus grande
      while (pool.length) staff[0].push(pool.shift());
      roomStaff[sl.key] = sl.rooms.map((r, j) => ({ chef: chef[j], autres: staff[j].filter(x => x !== chef[j]) }));
    });
    const besoin = Object.values(need).reduce((a, b) => a + b, 0);
    const assure = people.reduce((a, pp) => a + pp.assign.size, 0);
    const sousCharge = people.filter(pp => pp.assign.size < pp.q).map(pp => ({ nom: pp.nom, fait: pp.assign.size, q: pp.q }));
    // borne inférieure du nombre de surveillants à ajouter
    const lb = Math.max(0, Math.ceil((besoin - people.reduce((a, pp) => a + pp.q, 0)) / Q));
    return { people, extras, all, roomStaff, besoin, assure, sousCharge, lb, missingResp, warnLead };
  }

  /* ---------- contrôle final : aucun chevauchement ---------- */
  function verify(prep, alloc, surv) {
    const v = [], name = sk => { const [d, s] = sk.split('|').map(Number); return (prep.days[d] ? prep.days[d].label : d) + ' · séance ' + s; };
    alloc.slots.forEach(sl => {
      const seen = new Map();
      for (let a = 0; a < sl.eps.length; a++) for (let b = a + 1; b < sl.eps.length; b++)
        if (sl.eps[a].conf.has(sl.eps[b].k)) v.push(name(sl.key) + ' : des étudiants passent « ' + sl.eps[a].titre + ' » et « ' + sl.eps[b].titre + ' » en même temps.');
      sl.rooms.forEach(rm => {
        if (rm.parts.length > 1) v.push(name(sl.key) + ' : ' + rm.room.nom + ' contient plusieurs modules.');
        if (new Set(rm.parts.map(pt => prep.mods[pt.code].filiere)).size > 1) v.push(name(sl.key) + ' : ' + rm.room.nom + ' mélange plusieurs filières.');
        if (rm.n > rm.room.cap) v.push(name(sl.key) + ' : ' + rm.room.nom + ' dépasse sa capacité.');
        rm.parts.forEach(pt => pt.etu.forEach(i => { if (seen.has(i)) v.push(name(sl.key) + ' : ' + prep.etu[i].nom + ' est placé(e) deux fois.'); seen.set(i, 1); }));
      });
      if (surv && surv.roomStaff[sl.key]) {
        const who = new Map();
        surv.roomStaff[sl.key].forEach((st, j) => [st.chef].concat(st.autres).filter(Boolean).forEach(pp => {
          const k = pp.nom.toLowerCase();
          if (who.has(k)) v.push(name(sl.key) + ' : ' + pp.nom + ' est affecté(e) à deux salles en même temps.');
          who.set(k, j);
        }));
      }
    });
    return v;
  }

  function run(P, opts) {
    const prep = prepare(P);
    if (prep.errors.length) return { prep, errors: prep.errors };
    const sch = schedule(prep, opts && opts.replan ? null : P.plan, opts);
    const alloc = allocate(prep, sch.plan);
    const surv = surveillance(prep, alloc);
    if (sch.released.length) prep.warnings.push('Épreuves verrouillées déplacées car elles créaient un chevauchement : ' + sch.released.map(e => e.titre).join(', ') + '.');
    return { prep, plan: sch.plan, unplaced: sch.unplaced, alloc, surv, violations: verify(prep, alloc, surv), errors: [] };
  }
  function recompute(P) { // à partir du plan existant (après déplacement manuel)
    const prep = prepare(P);
    if (prep.errors.length) return { prep, errors: prep.errors };
    const plan = {}; const unplaced = [];
    prep.epList.forEach(e => { const pl = P.plan[e.id]; if (pl && pl.slot) plan[e.id] = pl; else unplaced.push({ ep: e, raison: 'non planifiée' }); });
    const alloc = allocate(prep, plan);
    const surv = surveillance(prep, alloc);
    return { prep, plan, unplaced, alloc, surv, violations: verify(prep, alloc, surv), errors: [] };
  }

  const Engine = { verify, defaultProject, prepare, schedule, allocate, surveillance, run, recompute, parseDate, iso, frDate, dayLabel, parseSemMap, normSem, key, yes };
  if (typeof module !== 'undefined' && module.exports) module.exports = Engine; else root.Engine = Engine;
})(typeof window !== 'undefined' ? window : globalThis);
