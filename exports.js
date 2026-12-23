/* Canevas, import et exports (Excel via ExcelJS, Word via docx). Navigateur : window.Exporter ; Node : module.exports */
(function (root) {
  'use strict';
  const BLUE = '017EA6', ORANGE = 'F7941F', INK = '2B2B2B', GREY = '6B6B6B', LIGHT = 'EEF6F9', LINE = 'C9DCE4';
  const SEMCOL = ['017EA6', '2E8B57', 'C0711A', '7B4BA8', 'B5465B', '3D6E8F'];
  const SEMBG = ['E3F1F7', 'E6F3EC', 'FEF1E1', 'EFE8F6', 'F8E6EA', 'E6EEF4'];
  const semIdx = s => Math.max(0, (parseInt(String(s).replace(/\D/g, '')) || 1) - 1) % SEMCOL.length;
  const norm = s => String(s == null ? '' : s).trim();
  const fold = s => norm(s).toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/[^a-z0-9]+/g, ' ').trim();

  /* ---------- définition des canevas ---------- */
  const TEMPLATES = {
    salles: {
      titre: 'Salles et amphis', fichier: 'Canevas_Salles.xlsx', feuille: 'Salles',
      cols: [['N°', 6], ['Salle / Amphi', 30], ['Type (Amphi / Salle)', 18], ['Capacité (places)', 14], ['Nb de surveillants', 16], ['Disponible (Oui / Non)', 18]],
      exemple: [1, 'Amphi EXEMPLE', 'Amphi', 250, 5, 'Oui'],
      aide: ['Une ligne par salle ou amphi.', 'Type : « Amphi » ou « Salle » (les règles de remplissage minimum diffèrent).', 'Nb de surveillants : nombre de surveillants requis dans la salle à chaque séance.', 'Disponible = Non : la salle est ignorée sans la supprimer.'],
      valid: { 3: ['Amphi', 'Salle'], 6: ['Oui', 'Non'] }
    },
    modules: {
      titre: 'Modules', fichier: 'Canevas_Modules.xlsx', feuille: 'Modules',
      cols: [['Code module', 14], ['Intitulé du module', 42], ['Filière', 14], ['Semestre (S1…S6)', 12], ['Parcours / Option', 32], ['Responsable du module', 28], ['Épreuve commune (code groupe)', 22], ['Date imposée (jj/mm/aaaa)', 16], ['Séance imposée (n°)', 12]],
      exemple: ['EXEMPLE1', 'Module EXEMPLE (Comptabilité générale)', 'Gestion', 'S1', 'Tronc commun', 'Pr. Prénom NOM', 'COMPTA-S1', '', ''],
      aide: ['Une ligne par module. Le code doit être identique à l\'en-tête de colonne utilisé dans les listes d\'étudiants.', 'Parcours / Option : « Tronc commun » ou le nom de l\'option (S5, S6…).', 'Épreuve commune : donnez le même code (ex. COMPTA-S1) aux modules qui doivent se passer en même temps (ex. Comptabilité Économie et Gestion).', 'Date / séance imposée : facultatif, pour fixer un module à une date et/ou une séance précise.'],
      valid: { 4: ['S1', 'S2', 'S3', 'S4', 'S5', 'S6'] }
    },
    etudiants: {
      titre: 'Listes des étudiants', fichier: 'Canevas_Etudiants.xlsx', feuille: 'Liste 1',
      cols: [['CNE', 14], ['Nom et prénom', 34], ['Filière', 12], ['Semestre', 10], ['Parcours / Option', 30], ['EC11G', 9], ['EC12G', 9], ['EC13G', 9]],
      exemple: ['A000000000', 'EXEMPLE Prénom', 'Gestion', 'S1', 'Tronc commun', 'X', 'X', 'X'],
      aide: ['Une feuille par liste (par filière / semestre / option) — autant de feuilles que nécessaire.', 'Colonnes A à E : CNE, nom et prénom, filière, semestre, parcours / option.', 'À partir de la colonne F : une colonne par CODE de module ; mettez X si l\'étudiant passe ce module.', 'Astuce : une fois les modules importés, téléchargez depuis l\'application le canevas « avec mes modules » : les feuilles et colonnes sont déjà prêtes.']
    },
    surveillants: {
      titre: 'Surveillants', fichier: 'Canevas_Surveillants.xlsx', feuille: 'Surveillants',
      cols: [['Nom et prénom', 30], ['Statut (Professeur / Doctorant / Administratif / Autre)', 26], ['Nb de séances', 12], ['Nb de jours max (vide = sans limite)', 18], ['Responsable de salle possible (Oui / Non)', 20], ['Jours indisponibles (jj/mm/aaaa ; …)', 28]],
      exemple: ['Pr. EXEMPLE Prénom', 'Professeur', 8, 2, 'Oui', ''],
      aide: ['Une ligne par surveillant (professeurs, doctorants, administratifs…).', 'Écrivez le nom des responsables de module exactement comme dans le canevas Modules : ils seront convoqués le jour de leur module.', 'Nb de séances : charge visée (ex. 8). Nb de jours max : ex. 2 pour les professeurs ; laisser vide pour les doctorants.', 'Responsable de salle possible = Non pour les doctorants.'],
      valid: { 2: ['Professeur', 'Doctorant', 'Administratif', 'Autre'], 5: ['Oui', 'Non'] }
    },
    calendrier: {
      titre: 'Dates et séances', fichier: 'Canevas_Dates_Seances.xlsx', feuille: 'Dates',
      cols: [['Date (jj/mm/aaaa)', 16], ['Séances disponibles (ex : 1,2,3,4,5,6)', 26], ['Répartition spéciale de ce jour (ex : S1:1; S3:2; S5:3)', 40]],
      exemple: ['05/01/2027', '1,2,3,4,5,6', 'EXEMPLE – ligne à remplacer'],
      aide: ['Une ligne par jour d\'examen.', 'Séances disponibles : numéros des séances utilisables ce jour-là (voir la feuille Séances).', 'Répartition spéciale : facultatif ; sinon la règle générale « séances par semestre » des Paramètres s\'applique.'],
      extra: { feuille: 'Séances', cols: [['N°', 6], ['Début (hh:mm)', 14], ['Fin (hh:mm)', 14]], rows: [[1, '08:00', '09:30'], [2, '10:00', '11:30'], [3, '12:00', '13:30'], [4, '14:00', '15:30'], [5, '16:00', '17:30'], [6, '18:00', '19:30']] }
    }
  };

  function styleHeader(row, color) {
    row.eachCell(c => { c.font = { name: 'Arial', bold: true, color: { argb: 'FFFFFFFF' }, size: 10 }; c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF' + (color || BLUE) } };
      c.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true }; c.border = border(); });
    row.height = 34;
  }
  const border = () => { const s = { style: 'thin', color: { argb: 'FFBFCFD8' } }; return { top: s, left: s, bottom: s, right: s }; };
  const F = (o) => Object.assign({ name: 'Arial', size: 10 }, o || {});

  function addHelpSheet(wb, t) {
    const ws = wb.addWorksheet('Mode d\'emploi', { properties: { tabColor: { argb: 'FF' + ORANGE } } });
    ws.getColumn(1).width = 110;
    ws.getCell('A1').value = 'Canevas — ' + t.titre; ws.getCell('A1').font = F({ bold: true, size: 14, color: { argb: 'FF' + BLUE } });
    ws.getCell('A2').value = 'Remplissez la feuille « ' + t.feuille + ' » (ne modifiez pas les en-têtes), enregistrez, puis importez le fichier dans l\'application.'; ws.getCell('A2').font = F({ italic: true });
    t.aide.forEach((a, i) => { const c = ws.getCell('A' + (4 + i)); c.value = '• ' + a; c.font = F(); c.alignment = { wrapText: true }; });
    ws.getCell('A' + (6 + t.aide.length)).value = 'La ligne d\'exemple (en italique gris, contenant le mot EXEMPLE) est ignorée à l\'import : remplacez-la ou supprimez-la.'; ws.getCell('A' + (6 + t.aide.length)).font = F({ color: { argb: 'FF' + GREY } });
  }
  function addDataSheet(wb, name, cols, rows, opts) {
    opts = opts || {};
    const ws = wb.addWorksheet(name, { views: [{ state: 'frozen', ySplit: 1 }] });
    cols.forEach(([h, w], i) => ws.getColumn(i + 1).width = w);
    styleHeader(ws.addRow(cols.map(c => c[0])));
    rows.forEach(r => { const row = ws.addRow(r); row.eachCell({ includeEmpty: true }, c => { c.font = F(opts.example ? { italic: true, color: { argb: 'FF8A8A8A' } } : {}); c.border = border(); }); });
    if (opts.valid) Object.entries(opts.valid).forEach(([col, list]) => {
      for (let r = 2; r <= Math.max(400, rows.length + 200); r++) ws.getCell(r, +col).dataValidation = { type: 'list', allowBlank: true, formulae: ['"' + list.join(',') + '"'] };
    });
    return ws;
  }
  // canevas vierge (ou pré-rempli si rows fourni)
  async function template(ExcelJS, kind, rows) {
    const t = TEMPLATES[kind], wb = new ExcelJS.Workbook();
    wb.creator = 'Planification des examens';
    addDataSheet(wb, t.feuille, t.cols, rows && rows.length ? rows : [t.exemple], { example: !(rows && rows.length), valid: t.valid });
    if (t.extra) addDataSheet(wb, t.extra.feuille, t.extra.cols, t.extra.rowsData || t.extra.rows);
    addHelpSheet(wb, t);
    return wb.xlsx.writeBuffer();
  }
  // canevas étudiants avec une feuille par filière/semestre/parcours et les codes de modules en colonnes
  async function templateEtudiants(ExcelJS, P) {
    const wb = new ExcelJS.Workbook(); const groups = {};
    (P.modules || []).forEach(m => { const k = [norm(m.filiere), norm(m.sem).toUpperCase(), norm(m.parcours) || 'Tronc commun'].join('|'); (groups[k] = groups[k] || []).push(norm(m.code).toUpperCase()); });
    const used = new Set();
    Object.entries(groups).forEach(([k, codes]) => {
      const [fil, sem, parc] = k.split('|');
      let name = (fil.slice(0, 10) + ' ' + sem + ' ' + (parc === 'Tronc commun' ? 'TC' : parc)).replace(/[\\\/\?\*\[\]:]/g, ' ').slice(0, 31).trim();
      let n = 2; while (used.has(name)) name = name.slice(0, 28) + ' ' + n++; used.add(name);
      const studs = (P.etudiants || []).filter(s => norm(s.filiere) === fil && norm(s.sem).toUpperCase() === sem && (norm(s.parcours) || 'Tronc commun') === parc);
      const rows = studs.map(s => [s.cne, s.nom, fil, sem, parc].concat(codes.map(c => (s.mods || []).map(x => String(x).toUpperCase()).includes(c) ? 'X' : '')));
      addDataSheet(wb, name, [['CNE', 14], ['Nom et prénom', 34], ['Filière', 12], ['Semestre', 10], ['Parcours / Option', 30]].concat(codes.map(c => [c, 11])),
        rows.length ? rows : [['', '', fil, sem, parc].concat(codes.map(() => ''))]);
    });
    addHelpSheet(wb, TEMPLATES.etudiants);
    return wb.xlsx.writeBuffer();
  }

  /* ---------- import ---------- */
  function cellText(v) {
    if (v == null) return '';
    if (v instanceof Date) return ('0' + v.getUTCDate()).slice(-2) + '/' + ('0' + (v.getUTCMonth() + 1)).slice(-2) + '/' + v.getUTCFullYear();
    if (typeof v === 'object') {
      if (v.richText) return v.richText.map(r => r.text).join('');
      if ('result' in v) return cellText(v.result);
      if (v.text) return String(v.text);
      if (v.hyperlink) return String(v.text || v.hyperlink);
      return '';
    }
    return String(v).trim();
  }
  function sheetRows(ws) {
    const rows = [];
    ws.eachRow({ includeEmpty: false }, (row) => { const r = []; row.eachCell({ includeEmpty: true }, (c, col) => { r[col - 1] = cellText(c.value); }); rows.push(r.map(x => x == null ? '' : x)); });
    return rows;
  }
  function findCol(header, ...keys) {
    const h = header.map(fold);
    for (const k of keys) { const i = h.findIndex(x => x.includes(k)); if (i >= 0) return i; }
    return -1;
  }
  async function importFile(ExcelJS, kind, buffer) {
    const wb = new ExcelJS.Workbook(); await wb.xlsx.load(buffer);
    const sheets = wb.worksheets.filter(ws => !/mode d.emploi/i.test(ws.name));
    const isEx = r => r.some(v => /EXEMPLE/.test(String(v)));
    const out = { kind, rows: [], warnings: [] };
    if (kind === 'etudiants') {
      sheets.forEach(ws => {
        const rows = sheetRows(ws); if (!rows.length) return;
        const h = rows[0];
        const iC = findCol(h, 'cne', 'code massar', 'apogee', 'matricule'), iN = findCol(h, 'nom'), iF = findCol(h, 'filiere'), iS = findCol(h, 'semestre'), iP = findCol(h, 'parcours', 'option');
        if (iN < 0) { out.warnings.push('Feuille « ' + ws.name + ' » ignorée : colonne « Nom » introuvable.'); return; }
        const fixed = new Set([iC, iN, iF, iS, iP].filter(i => i >= 0));
        const modCols = h.map((x, i) => [x, i]).filter(([x, i]) => !fixed.has(i) && norm(x) && !/^(n°|no|num|numero|#)$/i.test(fold(x)));
        // déduire filière / semestre / parcours du nom de feuille si absents
        rows.slice(1).forEach(r => {
          if (!norm(r[iN])) return;
          if (isEx(r)) return;
          out.rows.push({ cne: norm(r[iC] || ''), nom: norm(r[iN]), filiere: iF >= 0 ? norm(r[iF]) : '', sem: iS >= 0 ? norm(r[iS]) : '', parcours: iP >= 0 ? norm(r[iP]) : '',
            mods: modCols.filter(([, i]) => norm(r[i]) && !/^(0|non|-)$/i.test(norm(r[i]))).map(([x]) => norm(x).toUpperCase()) });
        });
      });
      return out;
    }
    if (kind === 'calendrier') {
      const wsD = sheets.find(w => /date/i.test(w.name)) || sheets[0];
      const wsS = sheets.find(w => /s[ée]ance/i.test(w.name));
      const rd = sheetRows(wsD).slice(1).filter(r => norm(r[0]) && !isEx(r));
      out.rows = rd.map(r => ({ date: norm(r[0]), seances: norm(r[1]), override: norm(r[2]) }));
      if (wsS) out.seances = sheetRows(wsS).slice(1).filter(r => norm(r[0])).map(r => ({ n: +r[0], debut: hhmm(r[1]), fin: hhmm(r[2]) }));
      return out;
    }
    const ws = sheets[0]; const rows = sheetRows(ws); if (!rows.length) return out;
    const h = rows[0], body = rows.slice(1).filter(r => r.some(norm) && !isEx(r));
    if (kind === 'salles') {
      const iN = findCol(h, 'salle', 'nom', 'amphi'), iT = findCol(h, 'type'), iC = findCol(h, 'capacite', 'places'), iS = findCol(h, 'surveillant'), iD = findCol(h, 'disponible');
      out.rows = body.filter(r => norm(r[iN])).map(r => ({ nom: norm(r[iN]), type: iT >= 0 && norm(r[iT]) ? (/amph/i.test(r[iT]) ? 'Amphi' : 'Salle') : (/amph/i.test(r[iN]) ? 'Amphi' : 'Salle'),
        cap: +String(r[iC]).replace(/\s/g, '') || 0, surv: +r[iS] || 1, dispo: iD < 0 || !/^n/i.test(norm(r[iD])) }));
    } else if (kind === 'modules') {
      const iC = findCol(h, 'code'), iT = findCol(h, 'intitule', 'module'), iF = findCol(h, 'filiere'), iS = findCol(h, 'semestre'), iP = findCol(h, 'parcours', 'option'),
        iR = findCol(h, 'responsable', 'professeur'), iG = findCol(h, 'commune', 'groupe'), iDI = findCol(h, 'date'), iSI = findCol(h, 'seance');
      out.rows = body.filter(r => norm(r[iC])).map(r => ({ code: norm(r[iC]).toUpperCase(), titre: norm(r[iT]), filiere: norm(r[iF]), sem: norm(r[iS]), parcours: norm(r[iP]) || 'Tronc commun',
        resp: norm(r[iR]), groupe: iG >= 0 ? norm(r[iG]).toUpperCase() : '', dateImp: iDI >= 0 ? norm(r[iDI]) : '', seanceImp: iSI >= 0 ? norm(r[iSI]) : '' }));
    } else if (kind === 'surveillants') {
      const iN = findCol(h, 'nom'), iSt = findCol(h, 'statut'), iQ = findCol(h, 'nb de seances', 'seances'), iJ = findCol(h, 'jours max', 'nb de jours'), iR = findCol(h, 'responsable'), iI = findCol(h, 'indisponible');
      out.rows = body.filter(r => norm(r[iN])).map(r => ({ nom: norm(r[iN]), statut: norm(r[iSt]) || 'Professeur', seances: +r[iQ] || '', joursMax: norm(r[iJ]) === '' ? '' : +r[iJ],
        responsable: iR >= 0 && norm(r[iR]) ? !/^n/i.test(norm(r[iR])) : !/doct/i.test(r[iSt]), indispo: iI >= 0 ? norm(r[iI]) : '' }));
    }
    return out;
  }
  function hhmm(v) { const t = norm(v); const m = t.match(/(\d{1,2})\D?(\d{2})?/); return m ? ('0' + m[1]).slice(-2) + ':' + (m[2] || '00') : t; }

  /* ---------- modèle de présentation (partagé UI / exports) ---------- */
  function model(R) {
    const prep = R.prep, p = prep.p;
    const hor = n => { const s = p.seances.find(x => +x.n === +n); return s ? s.debut.replace(':', 'h') + ' – ' + s.fin.replace(':', 'h') : 'Séance ' + n; };
    const slotOf = {}; R.alloc.slots.forEach(sl => sl.eps.forEach(e => slotOf[e.id] = sl));
    const groups = {};
    prep.modList.filter(m => m.ep && slotOf[m.ep]).forEach(m => {
      const k = m.filiere + '|' + m.sem + '|' + m.parcours; (groups[k] = groups[k] || []).push(m);
    });
    const pages = Object.entries(groups).map(([k, ms]) => {
      const [fil, sem, parc] = k.split('|');
      const rows = ms.map(m => {
        const sl = slotOf[m.ep], e = prep.ep[m.ep];
        const rooms = sl.rooms.filter(r => r.parts.some(pt => pt.code === m.code)).map(r => ({ nom: r.room.nom, n: r.parts.find(pt => pt.code === m.code).etu.length }));
        return { m, sl, d: sl.d, s: sl.s, date: prep.days[sl.d], hor: hor(sl.s), joint: e.joint ? jointLabel(prep, e) : '', rooms };
      }).sort((a, b) => a.d - b.d || a.s - b.s || a.m.code.localeCompare(b.m.code));
      return { fil, sem, parc, rows };
    }).sort((a, b) => a.fil.localeCompare(b.fil, 'fr') || a.sem.localeCompare(b.sem) || (a.parc === 'Tronc commun' ? -1 : b.parc === 'Tronc commun' ? 1 : a.parc.localeCompare(b.parc, 'fr')));
    return { prep, p, hor, pages, slotOf };
  }
  function jointLabel(prep, e) {
    const f = [...new Set(e.mods.map(c => prep.mods[c].filiere))];
    const pc = [...new Set(e.mods.map(c => prep.mods[c].parcours))];
    if (f.length > 1 && pc.every(x => x === 'Tronc commun')) return 'Épreuve commune ' + f.join(' / ');
    return 'Épreuve commune ' + pc.join(' / ');
  }

  /* ---------- Excel complet ---------- */
  async function excelComplet(ExcelJS, R, logo) {
    const M = model(R), prep = M.prep, p = M.p, S = R.surv;
    const wb = new ExcelJS.Workbook(); wb.creator = p.faculte;
    const fillS = s => ({ type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF' + SEMBG[semIdx(s)] } });
    const put = (ws, r, vals, o) => { const row = ws.getRow(r); vals.forEach((v, i) => { const c = row.getCell(i + 1); c.value = v; c.font = F(o && o.bold ? { bold: true } : {}); c.border = border(); c.alignment = { vertical: 'middle', wrapText: true, horizontal: o && o.center && o.center.includes(i) ? 'center' : 'left' }; if (o && o.fill) c.fill = o.fill; }); return row; };
    const head = (ws, cols, r) => { cols.forEach(([h, w], i) => ws.getColumn(i + 1).width = w); const row = ws.getRow(r || 1); cols.forEach(([h], i) => row.getCell(i + 1).value = h); styleHeader(row); };
    const label = (d) => prep.days[d].label;
    const logoId = logo ? wb.addImage({ base64: logo.split(',')[1], extension: 'png' }) : null;

    // 1. Calendrier général
    let ws = wb.addWorksheet('Calendrier général', { views: [{ state: 'frozen', ySplit: 5, xSplit: 1 }] });
    ws.getCell('A1').value = 'Programme des examens — ' + p.session + ' — ' + p.annee; ws.getCell('A1').font = F({ bold: true, size: 14, color: { argb: 'FF' + BLUE } });
    ws.getCell('A2').value = p.etablissement + ' — ' + p.faculte; ws.getCell('A2').font = F({ italic: true });
    if (logoId != null) ws.addImage(logoId, { tl: { col: prep.days.length + 0.2, row: 0 }, ext: { width: 120, height: 74 } });
    head(ws, [['Séance', 18]].concat(prep.days.map(d => [d.label, 46])), 5);
    p.seances.forEach((sc, si) => {
      const vals = [hor(sc.n)].concat(prep.days.map(d => {
        const sl = R.alloc.slots.find(x => x.d === d.i && x.s === +sc.n); if (!sl) return '—';
        return '[' + sl.sem + ']\n' + sl.eps.map(e => e.mods.map(c => { const m = prep.mods[c]; return (m.parcours === 'Tronc commun' ? m.filiere : m.parcours) + ' : ' + m.titre + ' (' + c + ')'; }).join('\n')).join('\n');
      }));
      const row = put(ws, 6 + si, vals); row.height = 120;
      prep.days.forEach((d, j) => { const sl = R.alloc.slots.find(x => x.d === d.i && x.s === +sc.n); if (sl) row.getCell(j + 2).fill = fillS(sl.sem); });
      row.getCell(1).font = F({ bold: true });
    });
    function hor(n) { return M.hor(n); }

    // 2. Programme par filière
    const fils = [...new Set(M.pages.map(pg => pg.fil))];
    fils.forEach(fil => {
      ws = wb.addWorksheet(('Programme ' + fil).slice(0, 31), { views: [{ state: 'frozen', ySplit: 4 }] });
      ws.getCell('A1').value = "Programme des examens — Filière " + fil; ws.getCell('A1').font = F({ bold: true, size: 14, color: { argb: 'FF' + BLUE } });
      ws.getCell('A2').value = p.session + ' — Année universitaire ' + p.annee; ws.getCell('A2').font = F({ italic: true });
      head(ws, [['Semestre', 10], ['Parcours / Option', 28], ['Code', 12], ['Module', 40], ['Date', 20], ['Horaire', 16], ['Responsable', 28], ['Effectif', 9], ['Salles (effectif)', 70]], 4);
      let r = 5;
      M.pages.filter(pg => pg.fil === fil).forEach(pg => {
        pg.rows.forEach(x => { put(ws, r++, [pg.sem, pg.parc, x.m.code, x.m.titre + (x.joint ? '  ★ ' + x.joint : ''), x.date.label, x.hor, x.m.resp, x.m.etu.length, x.rooms.map(o => o.nom + ' (' + o.n + ')').join(' ; ')], { fill: fillS(pg.sem), center: [0, 2, 5, 7] }); });
        r++;
      });
    });

    // 3. Répartition salles
    ws = wb.addWorksheet('Répartition salles', { views: [{ state: 'frozen', ySplit: 1 }] });
    head(ws, [['Date', 20], ['Horaire', 16], ['Semestre', 9], ['Salle', 22], ['Capacité', 9], ['Filière', 12], ['Code', 12], ['Module', 36], ['Effectif', 9], ['Du (nom)', 26], ['Au (nom)', 26], ['Responsable de salle', 26], ['Surveillants', 60], ['Nb surv.', 8]]);
    let r = 2;
    R.alloc.slots.forEach(sl => sl.rooms.forEach((rm, j) => {
      const st = S.roomStaff[sl.key][j];
      rm.parts.forEach((pt, q) => {
        put(ws, r++, [label(sl.d), hor(sl.s), sl.sem, rm.room.nom, rm.room.cap, rm.fil, pt.code, prep.mods[pt.code].titre, pt.etu.length, prep.etu[pt.etu[0]].nom, prep.etu[pt.etu[pt.etu.length - 1]].nom,
          q ? '' : (st.chef ? st.chef.nom : '—'), q ? '' : st.autres.map(x => x.nom).join(' ; '), q ? '' : rm.room.surv], { fill: fillS(sl.sem), center: [2, 4, 8, 13] });
      });
    }));
    ws.autoFilter = { from: 'A1', to: 'N1' };

    // 4. Étudiants par semestre (une colonne par séance)
    const sems = [...new Set(R.alloc.slots.map(sl => sl.sem))].sort();
    const where = new Map(); // etuIdx -> Map(slotKey -> [code, salle])
    R.alloc.slots.forEach(sl => sl.rooms.forEach(rm => rm.parts.forEach(pt => pt.etu.forEach(i => { let m = where.get(i); if (!m) where.set(i, m = new Map()); m.set(sl.key, [pt.code, rm.room.nom]); }))));
    // élèves inscrits deux fois à une épreuve commune : retrouver la salle via l'épreuve
    sems.forEach(sem => {
      const sls = R.alloc.slots.filter(sl => sl.sem === sem);
      ws = wb.addWorksheet(('Étudiants ' + sem).slice(0, 31), { views: [{ state: 'frozen', ySplit: 1, xSplit: 2 }] });
      head(ws, [['CNE', 14], ['Nom et prénom', 32], ['Filière', 12], ['Parcours', 26], ['Nb examens', 10]].concat(sls.map(sl => [prep.days[sl.d].short + ' ' + hor(sl.s).slice(0, 5), 34])));
      const list = prep.etu.map((s, i) => [s, i]).filter(([s]) => s.sem === sem).sort((a, b) => a[0].filiere.localeCompare(b[0].filiere) || a[0].parcours.localeCompare(b[0].parcours) || a[0].nom.localeCompare(b[0].nom, 'fr'));
      let rr = 2;
      list.forEach(([s, i]) => {
        const m = where.get(i) || new Map();
        const cells = sls.map(sl => { const w = m.get(sl.key); return w ? prep.mods[w[0]].titre + ' (' + w[0] + ') → ' + w[1] : ''; });
        const row = ws.getRow(rr++); [s.cne, s.nom, s.filiere, s.parcours, cells.filter(Boolean).length].concat(cells).forEach((v, k) => { const c = row.getCell(k + 1); c.value = v; c.font = F({ size: 9 }); });
      });
      ws.autoFilter = { from: { row: 1, column: 1 }, to: { row: 1, column: 5 + sls.length } };
    });

    // 5. Affectation étudiants (liste longue)
    ws = wb.addWorksheet('Affectation étudiants', { views: [{ state: 'frozen', ySplit: 1 }] });
    head(ws, [['Date', 20], ['Horaire', 16], ['Semestre', 9], ['Filière', 12], ['Parcours', 26], ['Code', 12], ['Module', 36], ['CNE', 14], ['Nom et prénom', 32], ['Salle', 22]]);
    r = 2;
    R.alloc.slots.forEach(sl => sl.rooms.forEach(rm => rm.parts.forEach(pt => pt.etu.forEach(i => {
      const s = prep.etu[i], row = ws.getRow(r++);
      [label(sl.d), hor(sl.s), sl.sem, s.filiere, s.parcours, pt.code, prep.mods[pt.code].titre, s.cne, s.nom, rm.room.nom].forEach((v, k) => { const c = row.getCell(k + 1); c.value = v; c.font = F({ size: 9 }); });
    }))));
    ws.autoFilter = { from: 'A1', to: 'J1' };

    // 6. Surveillance — tableau
    const det = survDetails(R);
    ws = wb.addWorksheet('Surveillance - tableau', { views: [{ state: 'frozen', ySplit: 1 }] });
    head(ws, [['Surveillant', 30], ['Statut', 14], ['N°', 7], ['Date', 20], ['Horaire', 16], ['Semestre', 9], ['Salle', 22], ['Filière', 12], ['Module(s)', 50], ['Rôle', 26]]);
    r = 2;
    det.forEach(e => put(ws, r++, [e.p.nom, e.p.statut, e.n + '/' + e.tot, label(e.sl.d), hor(e.sl.s), e.sl.sem, e.room.room.nom, e.room.fil, e.mods, e.chef ? 'Responsable de salle' + (e.own ? ' (son module)' : '') : 'Surveillant'],
      { center: [2, 5], fill: e.own ? { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFCE4D6' } } : undefined }));
    ws.autoFilter = { from: 'A1', to: 'J1' };

    // 7. Surveillance — grille
    ws = wb.addWorksheet('Surveillance - grille', { views: [{ state: 'frozen', ySplit: 1, xSplit: 1 }] });
    head(ws, [['Surveillant', 30], ['Statut', 13], ['Nb', 6], ['Jours', 22]].concat(R.alloc.slots.map(sl => [prep.days[sl.d].short + ' ' + hor(sl.s).slice(0, 5), 13])));
    r = 2;
    S.all.forEach(pp => {
      const ds = [...new Set([...pp.assign].map(k => +k.split('|')[0]))].sort((a, b) => a - b).map(d => prep.days[d].short).join(' + ');
      const row = put(ws, r++, [pp.nom, pp.statut, pp.assign.size, ds].concat(R.alloc.slots.map(sl => { const e = det.find(x => x.p === pp && x.sl === sl); return e ? (e.chef ? '★ ' : '') + e.room.room.nom : ''; })), { center: [2] });
      R.alloc.slots.forEach((sl, j) => { const c = row.getCell(5 + j); c.font = F({ size: 8 }); c.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true }; if (c.value) c.fill = fillS(sl.sem); });
    });
    const tr = r;
    put(ws, tr, ['Total par séance', '', '', ''].concat(R.alloc.slots.map((sl, j) => ({ formula: 'COUNTA(' + col(5 + j) + '2:' + col(5 + j) + (tr - 1) + ')' }))), { bold: true, center: [] });
    put(ws, tr + 1, ['Besoin', '', '', ''].concat(R.alloc.slots.map(sl => sl.surv)), { bold: true });

    // 8. Bilan
    ws = wb.addWorksheet('Bilan surveillance');
    head(ws, [['Indicateur', 70], ['Valeur', 14]]);
    const nProf = S.people.filter(x => !/doct/i.test(x.statut)).length, nDoc = S.people.length - nProf;
    [['Besoin total en surveillances (séances × surveillants par salle)', S.besoin],
     ['Surveillants saisis (professeurs, administratifs…)', nProf], ['Doctorants saisis', nDoc],
     ['Surveillances assurées par les surveillants saisis', S.assure],
     ['Surveillances restant à couvrir', S.besoin - S.assure],
     ['SURVEILLANTS À AJOUTER (' + p.survSeancesDefaut + ' séances max., ' + p.survJoursDefaut + ' jours max.)', S.extras.length],
     ['Minimum théorique de surveillants à ajouter', S.lb],
     ['Surveillants saisis sous leur quota (offre supérieure au besoin)', S.sousCharge.length]].forEach((v, i) => put(ws, 2 + i, v, { bold: i === 5 }));

    // 9. Contrôles
    ws = wb.addWorksheet('Contrôles');
    head(ws, [['Type', 16], ['Message', 120]]);
    r = 2;
    prep.warnings.forEach(w => put(ws, r++, ['Données', w]));
    R.unplaced.forEach(u => put(ws, r++, ['Non planifié', u.ep.titre + ' (' + u.ep.mods.join(', ') + ') : ' + u.raison]));
    R.alloc.issues.forEach(u => put(ws, r++, ['Calendrier', u.msg]));
    S.missingResp.forEach(n => put(ws, r++, ['Surveillance', 'Responsable de module absent de la liste des surveillants : ' + n]));
    S.sousCharge.forEach(x => put(ws, r++, ['Surveillance', x.nom + ' : ' + x.fait + ' séances sur ' + x.q]));
    if (r === 2) put(ws, r, ['OK', 'Aucune anomalie détectée.']);
    return wb.xlsx.writeBuffer();
  }
  const col = n => { let s = ''; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; };

  function survDetails(R) {
    const prep = R.prep, S = R.surv, out = [];
    R.alloc.slots.forEach(sl => sl.rooms.forEach((rm, j) => {
      const st = S.roomStaff[sl.key][j]; const codes = rm.parts.map(pt => pt.code);
      const mods = codes.map(c => prep.mods[c].titre + ' (' + c + ')').join(' ; ');
      [st.chef].concat(st.autres).filter(Boolean).forEach(pp => out.push({ p: pp, sl, room: rm, chef: pp === st.chef, mods, own: codes.some(c => (prep.mods[c].resp || '').toLowerCase() === pp.nom.toLowerCase()) }));
    }));
    const order = new Map(S.all.map((pp, i) => [pp, i]));
    out.sort((a, b) => order.get(a.p) - order.get(b.p) || a.sl.d - b.sl.d || a.sl.s - b.sl.s);
    const cnt = new Map(); out.forEach(e => { const n = (cnt.get(e.p) || 0) + 1; cnt.set(e.p, n); e.n = n; });
    out.forEach(e => e.tot = cnt.get(e.p));
    return out;
  }

  /* ---------- Word ---------- */
  function b64ToBytes(b64) { if (typeof atob === 'function') { const s = atob(b64); const u = new Uint8Array(s.length); for (let i = 0; i < s.length; i++) u[i] = s.charCodeAt(i); return u; } return Buffer.from(b64, 'base64'); }
  function wordKit(d, p, logo) {
    const { Paragraph, TextRun, Table, TableRow, TableCell, WidthType, ShadingType, AlignmentType, VerticalAlign, BorderStyle, ImageRun, Header, Footer, PageNumber, TableLayoutType } = d;
    const W = 15398, FONT = 'Arial';
    const none = { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' };
    const NOB = { top: none, bottom: none, left: none, right: none, insideHorizontal: none, insideVertical: none };
    const thin = { style: BorderStyle.SINGLE, size: 4, color: LINE };
    const cellB = { top: thin, bottom: thin, left: thin, right: thin };
    const run = (text, o) => { o = o || {}; return new TextRun({ text: String(text), font: FONT, size: o.size || 18, bold: o.bold, italics: o.italics, color: o.color || INK }); };
    const para = (children, o) => { o = o || {}; return new Paragraph({ children: Array.isArray(children) ? children : [children], alignment: o.align || AlignmentType.LEFT, spacing: { before: o.before || 0, after: o.after || 0 } }); };
    const cell = (children, width, o) => { o = o || {}; return new TableCell({ children: Array.isArray(children) ? children : [children], width: { size: width, type: WidthType.DXA },
      shading: o.fill ? { fill: o.fill, type: ShadingType.CLEAR, color: 'auto' } : undefined, verticalAlign: VerticalAlign.CENTER, borders: o.borders || cellB, verticalMerge: o.vmerge,
      margins: { top: 60, bottom: 60, left: 100, right: 100 } }); };
    const logoBytes = logo ? b64ToBytes(logo.split(',')[1]) : null;
    const header = new Header({ children: [
      new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: [2300, 8898, 4200], borders: NOB, layout: TableLayoutType.FIXED, rows: [new TableRow({ children: [
        cell(logoBytes ? para(new ImageRun({ type: 'png', data: logoBytes, transformation: { width: 118, height: 72 }, altText: { title: 'Logo', description: 'Logo de l\'établissement', name: 'logo' } })) : para(''), 2300, { borders: NOB }),
        cell([para(run(p.etablissement, { size: 26, bold: true })), para(run(p.faculte, { size: 21, color: BLUE })), para(run('Service des examens', { size: 16, color: GREY }))], 8898, { borders: NOB }),
        cell([para(run(p.session, { size: 19, bold: true, color: BLUE }), { align: AlignmentType.CENTER }), para(run('Année universitaire ' + p.annee, { size: 18 }), { align: AlignmentType.CENTER })], 4200, { fill: LIGHT })] })] }),
      new Paragraph({ children: [], spacing: { before: 80 }, border: { bottom: { style: BorderStyle.SINGLE, size: 18, color: BLUE, space: 1 } } })] });
    const footer = (note) => new Footer({ children: [
      new Paragraph({ border: { top: { style: BorderStyle.SINGLE, size: 12, color: ORANGE, space: 4 } }, spacing: { after: 20 }, children: [run(note, { size: 16, bold: true })] }),
      new Paragraph({ tabStops: [{ type: 'right', position: W }], children: [run(p.faculte, { size: 14, color: GREY }), new TextRun({ children: ['\tPage ', PageNumber.CURRENT, ' / ', PageNumber.TOTAL_PAGES], font: FONT, size: 14, color: GREY })] })] });
    const band = (title, subtitle, sem, first) => {
      const tw = sem ? [12398, 3000] : [W];
      const cells = [cell([para(run(title, { size: 30, bold: true, color: 'FFFFFF' })), para(run(subtitle, { size: 19, color: 'FFFFFF' }))], tw[0], { fill: BLUE, borders: NOB })];
      if (sem) cells.push(cell(para(run('SEMESTRE ' + String(sem).replace(/\D/g, ''), { size: 26, bold: true, color: 'FFFFFF' }), { align: AlignmentType.CENTER }), tw[1], { fill: ORANGE, borders: NOB }));
      const out = [];
      if (!first) out.push(new Paragraph({ children: [new d.PageBreak()] }));
      out.push(new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: tw, borders: NOB, layout: TableLayoutType.FIXED, rows: [new TableRow({ children: cells })] }));
      out.push(new Paragraph({ children: [], spacing: { after: 140 } }));
      return out;
    };
    const hdrCell = (t, w, align) => cell(para(run(t, { bold: true, color: 'FFFFFF', size: 18 }), { align: align || AlignmentType.CENTER }), w, { fill: BLUE });
    const section = (children, note) => ({ properties: { page: { size: { width: 11906, height: 16838, orientation: d.PageOrientation.LANDSCAPE }, margin: { top: 1900, bottom: 900, left: 720, right: 720, header: 360, footer: 300 } } },
      headers: { default: header }, footers: { default: footer(note) }, children });
    return { W, run, para, cell, band, hdrCell, section, Table, TableRow, WidthType, TableLayoutType, AlignmentType, HeightRule: d.HeightRule, VerticalMergeType: d.VerticalMergeType, Paragraph };
  }

  async function wordProgramme(d, R, logo, opts) {
    opts = opts || {};
    const M = model(R), prep = M.prep, p = M.p, K = wordKit(d, p, logo);
    const { W, run, para, cell, band, hdrCell, Table, TableRow, WidthType, TableLayoutType, AlignmentType } = K;
    const body = [];
    // page 1 : calendrier général
    body.push(...band('CALENDRIER GÉNÉRAL DES EXAMENS', 'Toutes filières · ' + p.session + ' · ' + p.annee, null, true));
    const nd = prep.days.length, gw0 = 1698, gwi = Math.floor((W - gw0) / nd);
    const gw = [gw0].concat(prep.days.map((x, i) => i === nd - 1 ? W - gw0 - gwi * (nd - 1) : gwi));
    const grows = [new TableRow({ tableHeader: true, children: [hdrCell('Séance', gw[0])].concat(prep.days.map((x, i) => hdrCell(x.label, gw[i + 1]))) })];
    p.seances.forEach(sc => {
      const cells = [cell([para(run(M.hor(sc.n), { bold: true, size: 17 }), { align: AlignmentType.CENTER })], gw[0], { fill: 'F4F7F9' })];
      prep.days.forEach((x, i) => {
        const sl = R.alloc.slots.find(q => q.d === x.i && q.s === +sc.n);
        if (!sl) { cells.push(cell(para(run('—', { color: 'A0A0A0' }), { align: AlignmentType.CENTER }), gw[i + 1], { fill: 'F6F6F6' })); return; }
        const ps = [para([run('[' + sl.sem + '] ', { bold: true, size: 14, color: SEMCOL[semIdx(sl.sem)] })].concat(sl.eps.some(e => e.joint) ? [run('● épreuve(s) commune(s)', { bold: true, size: 14, color: ORANGE })] : []))];
        sl.eps.forEach(e => e.mods.forEach(c => { const m = prep.mods[c]; ps.push(para([run((m.parcours === 'Tronc commun' ? m.filiere : m.parcours) + ' : ', { bold: true, size: 14 }), run(m.titre, { size: 14 })])); }));
        cells.push(cell(ps, gw[i + 1], { fill: SEMBG[semIdx(sl.sem)] }));
      });
      grows.push(new TableRow({ cantSplit: true, height: { value: 1100, rule: K.HeightRule.ATLEAST }, children: cells }));
    });
    body.push(new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: gw, rows: grows, layout: TableLayoutType.FIXED }));
    // une page par filière / semestre / parcours
    const showEff = !!opts.effectifs;
    const cw = showEff ? [1600, 1450, 1350, 4000, 2700, 900, 3398] : [1700, 1500, 1500, 4300, 2900, 3498];
    M.pages.forEach(pg => {
      body.push(...band('PROGRAMME DES EXAMENS FINAUX', 'Filière ' + pg.fil + '  ·  ' + (pg.parc === 'Tronc commun' ? 'Tronc commun' : 'Parcours : ' + pg.parc), pg.sem, false));
      const hd = ['Date', 'Horaire', 'Code', 'Module', 'Responsable du module'].concat(showEff ? ['Effectif'] : []).concat(['Salles']);
      const rows = [new TableRow({ tableHeader: true, children: hd.map((t, i) => hdrCell(t, cw[i], i === 3 ? AlignmentType.LEFT : AlignmentType.CENTER)) })];
      const bg = SEMBG[semIdx(pg.sem)];
      pg.rows.forEach((x, i) => {
        const first = i === 0 || pg.rows[i - 1].d !== x.d, zebra = i % 2 ? LIGHT : 'FFFFFF';
        const mod = [para(run(x.m.titre, { bold: true, size: 19 }))];
        if (x.joint) mod.push(para(run('● ' + x.joint, { italics: true, size: 14, color: ORANGE }), { before: 30 }));
        const parts = x.date.label.split(' ');
        const cells = [
          cell(first ? [para(run(parts[0], { bold: true }), { align: AlignmentType.CENTER }), para(run(parts.slice(1).join(' ')), { align: AlignmentType.CENTER })] : [para('')], cw[0], { fill: bg, vmerge: first ? K.VerticalMergeType.RESTART : K.VerticalMergeType.CONTINUE }),
          cell(para(run(x.hor, { bold: true, color: ORANGE }), { align: AlignmentType.CENTER }), cw[1], { fill: zebra }),
          cell(para(run(x.m.code, { bold: true, size: 17 }), { align: AlignmentType.CENTER }), cw[2], { fill: zebra }),
          cell(mod, cw[3], { fill: zebra }), cell(para(run(x.m.resp || '—')), cw[4], { fill: zebra })];
        if (showEff) cells.push(cell(para(run(x.m.etu.length), { align: AlignmentType.CENTER }), cw[5], { fill: zebra }));
        cells.push(cell(para(run(x.rooms.map(o => o.nom).join(' – '), { size: 16 })), cw[cw.length - 1], { fill: zebra }));
        rows.push(new TableRow({ cantSplit: true, height: { value: 900, rule: K.HeightRule.ATLEAST }, children: cells }));
      });
      body.push(new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: cw, rows, layout: TableLayoutType.FIXED }));
    });
    const doc = new d.Document({ creator: p.faculte, title: 'Programme des examens ' + p.annee, styles: { default: { document: { run: { font: 'Arial', size: 18 } } } },
      sections: [K.section(body, 'Ce programme tient lieu de convocation personnelle pour chaque étudiant(e) inscrit(e) aux modules du semestre – année universitaire ' + p.annee + '.')] });
    return d.Packer.toBlob ? (typeof window !== 'undefined' ? d.Packer.toBlob(doc) : d.Packer.toBuffer(doc)) : d.Packer.toBuffer(doc);
  }

  async function wordSurveillance(d, R, logo) {
    const prep = R.prep, p = prep.p, S = R.surv, K = wordKit(d, p, logo), M = model(R);
    const { W, run, para, cell, band, hdrCell, Table, TableRow, WidthType, TableLayoutType, AlignmentType } = K;
    const body = []; const cw = [1900, 2400, 4200, 3000, 3898];
    prep.days.forEach((day, di) => {
      const sls = R.alloc.slots.filter(sl => sl.d === day.i); if (!sls.length) return;
      body.push(...band('PLANNING DE SURVEILLANCE', day.label, null, body.length === 0));
      const rows = [new TableRow({ tableHeader: true, children: ['Séance', 'Salle', 'Module(s)', 'Responsable de salle', 'Surveillants'].map((t, i) => hdrCell(t, cw[i])) })];
      sls.forEach(sl => sl.rooms.forEach((rm, j) => {
        const st = S.roomStaff[sl.key][j], bg = j % 2 ? LIGHT : 'FFFFFF';
        rows.push(new TableRow({ cantSplit: true, children: [
          cell(j === 0 ? [para(run(M.hor(sl.s), { bold: true, color: ORANGE }), { align: AlignmentType.CENTER }), para(run(sl.sem, { bold: true, color: SEMCOL[semIdx(sl.sem)] }), { align: AlignmentType.CENTER })] : [para('')], cw[0], { fill: SEMBG[semIdx(sl.sem)], vmerge: j === 0 ? K.VerticalMergeType.RESTART : K.VerticalMergeType.CONTINUE }),
          cell([para(run(rm.room.nom, { bold: true })), para(run(rm.fil, { size: 14, color: GREY }))], cw[1], { fill: bg }),
          cell(rm.parts.map(pt => para(run(prep.mods[pt.code].titre + ' (' + pt.code + ')', { size: 16 }))), cw[2], { fill: bg }),
          cell(para(run(st.chef ? st.chef.nom : '—', { bold: true, size: 17 })), cw[3], { fill: bg }),
          cell(st.autres.map(x => para(run(x.nom, { size: 16 }))).concat(st.autres.length ? [] : [para('')]), cw[4], { fill: bg })] }));
      }));
      body.push(new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: cw, rows, layout: TableLayoutType.FIXED }));
    });
    const doc = new d.Document({ creator: p.faculte, title: 'Planning de surveillance ' + p.annee, styles: { default: { document: { run: { font: 'Arial', size: 18 } } } },
      sections: [K.section(body, 'Planning de surveillance – ' + p.session + ' – année universitaire ' + p.annee + '.')] });
    return typeof window !== 'undefined' ? d.Packer.toBlob(doc) : d.Packer.toBuffer(doc);
  }


  /* ---------- documents A4 portrait (convocations, PV) ---------- */
  const DEF_CONSIGNES = [
    'Les surveillants sont priés de se présenter à la salle d\'examen une demi-heure avant le début de l\'épreuve.',
    'Le responsable de la surveillance est prié de : récupérer l\'enveloppe contenant le sujet d\'examen auprès du service des examens une demi-heure avant le début de l\'épreuve ; s\'assurer du bon déroulement de l\'épreuve ; comptabiliser les copies et établir le procès-verbal de déroulement de l\'épreuve ; remettre les listes d\'émargement et le procès-verbal de l\'épreuve à l\'administration.'];
  function portraitKit(d, p, logo, rtl) {
    const { Paragraph, TextRun, Table, TableRow, TableCell, WidthType, ShadingType, AlignmentType, VerticalAlign, BorderStyle, ImageRun, Header, Footer, PageNumber, TableLayoutType } = d;
    const W = 10206, FONT = 'Arial';
    const none = { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' };
    const NOB = { top: none, bottom: none, left: none, right: none, insideHorizontal: none, insideVertical: none };
    const thin = { style: BorderStyle.SINGLE, size: 4, color: '9FB4C0' };
    const cellB = { top: thin, bottom: thin, left: thin, right: thin };
    const START = rtl ? AlignmentType.RIGHT : AlignmentType.LEFT;
    const run = (text, o) => { o = o || {}; return new TextRun({ text: String(text), font: FONT, size: o.size || 20, bold: o.bold, italics: o.italics, color: o.color || INK, rightToLeft: rtl && !o.ltr }); };
    const para = (children, o) => { o = o || {}; return new Paragraph({ children: Array.isArray(children) ? children : [children], alignment: o.align || START, bidirectional: rtl, spacing: { before: o.before || 0, after: o.after == null ? 0 : o.after, line: o.line }, keepNext: o.keepNext,
      border: o.border, indent: o.indent }); };
    const cell = (children, width, o) => { o = o || {}; return new TableCell({ children: Array.isArray(children) ? children : [children], width: { size: width, type: WidthType.DXA },
      shading: o.fill ? { fill: o.fill, type: ShadingType.CLEAR, color: 'auto' } : undefined, verticalAlign: VerticalAlign.CENTER, borders: o.borders || cellB, columnSpan: o.span,
      margins: { top: 70, bottom: 70, left: 110, right: 110 } }); };
    const table = (rows, widths, o) => new Table({ width: { size: widths.reduce((a, b) => a + b, 0), type: WidthType.DXA }, columnWidths: widths, rows, layout: TableLayoutType.FIXED, borders: (o && o.borders) || undefined, visuallyRightToLeft: rtl, alignment: o && o.align });
    const logoBytes = logo ? b64ToBytes(logo.split(',')[1]) : null;
    const header = new Header({ children: [
      new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: [2400, 7806], borders: NOB, layout: TableLayoutType.FIXED, rows: [new TableRow({ children: [
        cell(logoBytes ? new Paragraph({ children: [new ImageRun({ type: 'png', data: logoBytes, transformation: { width: 120, height: 74 }, altText: { title: 'Logo', description: 'Logo de l\'établissement', name: 'logo' } })] }) : new Paragraph(''), 2400, { borders: NOB }),
        cell([new Paragraph({ alignment: AlignmentType.RIGHT, children: [new TextRun({ text: p.etablissement, font: FONT, size: 24, bold: true, color: INK })] }),
              new Paragraph({ alignment: AlignmentType.RIGHT, children: [new TextRun({ text: p.faculte, font: FONT, size: 20, color: BLUE })] })]
          .concat(p.nomArabe ? [new Paragraph({ alignment: AlignmentType.RIGHT, bidirectional: true, children: [new TextRun({ text: p.nomArabe, font: FONT, size: 20, color: GREY, rightToLeft: true })] })] : []), 7806, { borders: NOB })] })] }),
      new Paragraph({ children: [], spacing: { before: 60 }, border: { bottom: { style: BorderStyle.SINGLE, size: 18, color: BLUE, space: 1 } } })] });
    const footer = new Footer({ children: [
      new Paragraph({ border: { top: { style: BorderStyle.SINGLE, size: 10, color: ORANGE, space: 4 } }, tabStops: [{ type: 'right', position: W }],
        children: [new TextRun({ text: p.faculte + ' — ' + p.session + ' ' + p.annee, font: FONT, size: 14, color: GREY }), new TextRun({ children: ['\t', PageNumber.CURRENT, ' / ', PageNumber.TOTAL_PAGES], font: FONT, size: 14, color: GREY })] })] });
    const section = (children) => ({ properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 2000, bottom: 900, left: 850, right: 850, header: 360, footer: 300 } } },
      headers: { default: header }, footers: { default: footer }, children });
    const titleBand = (t, sub) => [table([new TableRow({ children: [cell([para(run(t, { size: 34, bold: true, color: 'FFFFFF' }), { align: AlignmentType.CENTER }),
      para(run(sub, { size: 20, color: 'FFFFFF' }), { align: AlignmentType.CENTER })], W, { fill: BLUE, borders: { top: none, bottom: { style: BorderStyle.SINGLE, size: 24, color: ORANGE }, left: none, right: none } })] })], [W]),
      para('', { after: 160 })];
    const hdr = (t, w) => cell(para(run(t, { bold: true, color: 'FFFFFF', size: 18 }), { align: AlignmentType.CENTER }), w, { fill: BLUE });
    return { W, run, para, cell, table, section, titleBand, hdr, START, AlignmentType, TableRow, PageBreak: d.PageBreak, HeightRule: d.HeightRule, Paragraph };
  }
  const pageBreak = (d) => new d.Paragraph({ children: [new d.PageBreak()] });
  const hhmm2 = (p, n) => { const s = p.seances.find(x => +x.n === +n); return s ? s.debut + ' – ' + s.fin : 'Séance ' + n; };
  const toBlob = (d, doc) => typeof window !== 'undefined' ? d.Packer.toBlob(doc) : d.Packer.toBuffer(doc);

  async function wordConvocations(d, R, logo, opts) {
    opts = opts || {};
    const prep = R.prep, p = prep.p, K = portraitKit(d, p, logo, false), det = survDetails(R);
    const { W, run, para, cell, table, hdr, AlignmentType, TableRow } = K;
    const byP = new Map(); det.forEach(e => { if (!byP.has(e.p)) byP.set(e.p, []); byP.get(e.p).push(e); });
    let people = R.surv.all.filter(pp => byP.has(pp) && (opts.extras || !pp.extra));
    if (opts.personne) people = people.filter(pp => pp.nom === opts.personne);
    const dateEd = opts.dateEdition || '';
    const consignes = (p.consignes && String(p.consignes).trim() ? String(p.consignes).split(/\n+/) : DEF_CONSIGNES).map(t => t.trim()).filter(Boolean);
    const body = [];
    people.forEach((pp, k) => {
      if (k) body.push(pageBreak(d));
      body.push(...K.titleBand('CONVOCATION', 'Surveillance des examens — Année universitaire ' + p.annee));
      body.push(para([run('À M. / Mme : ', { size: 22 }), run(pp.nom, { size: 26, bold: true, color: BLUE })], { after: 200 }));
      body.push(para(run((p.signataire || 'Le Doyen') + ' de la ' + p.faculte + ' a le plaisir de vous informer que vous avez été désigné(e) pour assurer la surveillance des examens de la ' + p.session.toLowerCase().replace(/^session/, 'session') + ' de l\'année universitaire ' + p.annee + ', selon le calendrier suivant :', { size: 21 }), { after: 200, line: 300, align: AlignmentType.JUSTIFIED }));
      const cw = [1500, 1450, 3756, 1300, 1600, 600];
      const rows = [new TableRow({ tableHeader: true, children: ['Date', 'Horaire', 'Module', 'Code', 'Salle', '(*)'].map((t, i) => hdr(t, cw[i])) })];
      byP.get(pp).forEach((e, i) => {
        const bg = i % 2 ? LIGHT : 'FFFFFF';
        const codes = e.room.parts.map(pt => pt.code), titres = [...new Set(codes.map(c => prep.mods[c].titre))];
        rows.push(new TableRow({ cantSplit: true, children: [
          cell(para(run(prep.days[e.sl.d].label.replace(/^(\S+) /, '$1\n').split('\n')[1] || prep.days[e.sl.d].label, { size: 19 }), { align: AlignmentType.CENTER }), cw[0], { fill: bg }),
          cell(para(run(hhmm2(p, e.sl.s), { size: 19, bold: true, color: 'C0711A' }), { align: AlignmentType.CENTER }), cw[1], { fill: bg }),
          cell(titres.map(t => para(run(t, { size: 19 }))), cw[2], { fill: bg }),
          cell(para(run(codes.join(' / '), { size: 17 }), { align: AlignmentType.CENTER }), cw[3], { fill: bg }),
          cell(para(run(e.room.room.nom, { size: 19, bold: true }), { align: AlignmentType.CENTER }), cw[4], { fill: bg }),
          cell(para(run(e.chef ? '(*)' : '', { size: 19, bold: true, color: ORANGE }), { align: AlignmentType.CENTER }), cw[5], { fill: e.chef ? 'FEF1E1' : bg })] }));
      });
      body.push(table(rows, cw));
      body.push(para(run('(*) : Responsable de la surveillance de la salle', { size: 17, italics: true, color: GREY }), { before: 80, after: 240 }));
      body.push(para(run('N.B. :', { bold: true, size: 20 }), { after: 60 }));
      consignes.forEach(t => body.push(para(run('•  ' + t, { size: 19 }), { after: 60, line: 276, indent: { left: 280, hanging: 200 }, align: AlignmentType.JUSTIFIED })));
      body.push(para(run('Fait à ' + (p.ville || '……………') + ', le ' + (dateEd || '……/……/……'), { size: 20 }), { before: 360, align: AlignmentType.RIGHT }));
      body.push(para(run(p.signataire || 'Le Doyen', { size: 20, bold: true }), { before: 120, align: AlignmentType.RIGHT }));
    });
    if (!body.length) body.push(para(run('Aucun surveillant à convoquer.')));
    const doc = new d.Document({ creator: p.faculte, title: 'Convocations des surveillants', styles: { default: { document: { run: { font: 'Arial', size: 20 } } } }, sections: [K.section(body)] });
    return toBlob(d, doc);
  }

  const PVTXT = {
    fr: { titre: 'PROCÈS-VERBAL DE SURVEILLANCE', sous: 'Examen final', annee: 'Année universitaire', sem: 'Semestre', filiere: 'Filière', module: 'Module', lieu: 'Salle', date: 'Date', code: 'Code', seance: 'Séance',
      de: 'de', a: 'à', surv: 'Surveillants :', nom: 'Nom et prénom', sign: 'Signature', obs: 'Observations', respM: 'Responsable du module', l1: '(*) : Responsable de la surveillance', l2: '(**) : Responsable du module',
      s1: '1 — Contrôle de présence des étudiants', prevu: 'Effectif prévu dans la salle', pres: 'Nombre total d\'étudiants présents', presNote: '(voir la liste d\'émargement jointe)', abs: 'Étudiants absents', copie: 'Étudiants n\'ayant pas rendu leur copie',
      s2: '2 — Déroulement de l\'épreuve et incidents', suite: 'Suite au verso : déroulement de l\'épreuve et incidents (page 2).', visa: 'Visa de l\'administration', signR: 'Signature du responsable de la surveillance', note: 'Remarque : en cas d\'incident, le responsable de la surveillance doit rédiger un rapport détaillé joint au présent procès-verbal.',
      em: 'LISTE D\'ÉMARGEMENT', n: 'N°', cne: 'CNE', mod: 'Module', etu: 'étudiants' },
    ar: { titre: 'محضر الضبط', sous: 'المراقبة النهائية', annee: 'السنة الجامعية', sem: 'السداسي', filiere: 'المسلك', module: 'الوحدة', lieu: 'المكان', date: 'التاريخ', code: 'الرمز', seance: 'الحصة',
      de: 'من', a: 'إلى', surv: 'المشرفون على المراقبة :', nom: 'الاسم والنسب', sign: 'التوقيع', obs: 'ملاحظات', respM: 'مسؤول الوحدة', l1: '(*) : المسؤول عن الحراسة', l2: '(**) : مسؤول الوحدة',
      s1: '1 ـ مراقبة حضور الطلبة', prevu: 'العدد المبرمج في القاعة', pres: 'العدد الإجمالي للطلبة الحاضرين', presNote: '(أنظر اللائحة المرفقة بالمحضر)', abs: 'الطلبة المتغيبون', copie: 'الطلبة الذين لم يسلموا ورقة الامتحان',
      s2: '2 ـ سير الامتحان والحوادث', suite: 'تتمة : سير الامتحان والحوادث (الصفحة 2).', visa: 'تأشيرة الإدارة', signR: 'توقيع المسؤول عن الحراسة', note: 'ملاحظة : في حالة وقوع حادث يتعين على الأستاذ المسؤول عن المراقبة كتابة محضر مفصل.',
      em: 'لائحة التوقيعات', n: 'ر.ت', cne: 'رقم الطالب', mod: 'الوحدة', etu: 'طالب' }
  };
  async function wordPV(d, R, logo, opts) {
    opts = opts || {};
    const lang = opts.lang === 'ar' ? 'ar' : 'fr', T = PVTXT[lang], rtl = lang === 'ar';
    const prep = R.prep, p = prep.p, K = portraitKit(d, p, logo, rtl), S = R.surv;
    const { W, run, para, cell, table, hdr, AlignmentType, TableRow } = K;
    const body = [];
    const slots = R.alloc.slots.filter(sl => opts.jour == null || opts.jour === '' || +opts.jour === sl.d);
    slots.forEach(sl => sl.rooms.forEach((rm, j) => {
      if (body.length) body.push(pageBreak(d));
      const st = S.roomStaff[sl.key][j];
      const codes = rm.parts.map(pt => pt.code), mods = codes.map(c => prep.mods[c]);
      const parcours = [...new Set(mods.map(m => m.parcours === 'Tronc commun' ? m.filiere : m.filiere + ' – ' + m.parcours))].join(' / ');
      const s = p.seances.find(x => +x.n === sl.s) || { debut: '', fin: '' };
      body.push(...K.titleBand(T.titre, T.sous));
      body.push(para(run(T.annee + ' : ' + p.annee + '   —   ' + T.sem + ' : ' + sl.sem + '   —   ' + p.session, { size: 19, color: GREY }), { align: AlignmentType.CENTER, after: 160 }));
      const lw = 1500, vw = (W - 2 * lw) / 2;
      const lab = t => cell(para(run(t + ' :', { bold: true, size: 19 })), lw, { fill: 'EEF3F7' });
      const val = (t, b) => cell(para(run(t, { size: 20, bold: b })), vw);
      body.push(table([
        new TableRow({ children: [lab(T.filiere), val(parcours), lab(T.module), cell(mods.map(m => para(run(m.titre, { size: 20, bold: true }))), vw)] }),
        new TableRow({ children: [lab(T.lieu), val(rm.room.nom, true), lab(T.date), val(prep.days[sl.d].label)] }),
        new TableRow({ children: [lab(T.code), val(codes.join(' / ')), lab(T.seance), val(T.de + ' ' + s.debut + ' ' + T.a + ' ' + s.fin)] })], [lw, vw, lw, vw]));
      body.push(para(run(T.surv, { bold: true, size: 21 }), { before: 240, after: 80 }));
      const cw = [4600, 2900, 2706];
      const rows = [new TableRow({ tableHeader: true, children: [hdr(T.nom, cw[0]), hdr(T.sign, cw[1]), hdr(T.obs, cw[2])] })];
      const people = [st.chef].concat(st.autres).filter(Boolean);
      const respNames = new Set(mods.map(m => (m.resp || '').toLowerCase()));
      people.forEach(pp => {
        const isResp = respNames.has(pp.nom.toLowerCase());
        rows.push(new TableRow({ cantSplit: true, height: { value: 560, rule: K.HeightRule.ATLEAST }, children: [
          cell(para([run(pp.nom, { size: 20, bold: pp === st.chef })].concat(pp === st.chef ? [run('  (*)', { bold: true, color: ORANGE, size: 20 })] : []).concat(isResp ? [run('  (**)', { bold: true, color: BLUE, size: 20 })] : [])), cw[0]),
          cell(para(''), cw[1]), cell(para(run(isResp ? T.respM : '', { size: 17, color: GREY })), cw[2])] }));
      });
      body.push(table(rows, cw));
      body.push(para(run(T.l1 + '      ' + T.l2, { size: 16, italics: true, color: GREY }), { before: 60, after: 220 }));
      body.push(para(run(T.s1, { bold: true, size: 21, color: BLUE }), { after: 100 }));
      const line = (t, v, note) => para([run('–  ' + t + ' : ', { size: 20 }), run(v || '………………………', { size: 20, bold: !!v })].concat(note ? [run('  ' + note, { size: 17, color: GREY })] : []), { after: 90 });
      body.push(line(T.prevu, String(rm.n) + ' ' + T.etu));
      body.push(line(T.pres, '', T.presNote));
      body.push(line(T.abs, ''));
      body.push(line(T.copie, ''));
      body.push(para(run(T.suite, { size: 17, italics: true, color: GREY }), { before: 300, align: AlignmentType.CENTER }));
      // page 2 : déroulement de l'épreuve et incidents
      body.push(pageBreak(d));
      body.push(table([new TableRow({ children: [cell(para([run(T.titre + ' — ', { bold: true, size: 19, color: 'FFFFFF' }), run(rm.room.nom + ' · ' + prep.days[sl.d].label + ' · ' + s.debut + '–' + s.fin + ' · ' + codes.join(' / '), { size: 19, color: 'FFFFFF' })]), W, { fill: BLUE })] })], [W]));
      body.push(para(run(T.s2, { bold: true, size: 22, color: BLUE }), { before: 240, after: 160 }));
      for (let i = 0; i < 24; i++) body.push(para(run('……………………………………………………………………………………………………………………………………', { size: 20, color: 'A6A6A6' }), { after: 150 }));
      const sw = [W / 2, W / 2];
      body.push(para('', { after: 200 }));
      body.push(table([new TableRow({ children: [cell(para(run(T.signR, { bold: true, size: 19 }), { align: AlignmentType.CENTER }), sw[0], { fill: 'EEF3F7' }), cell(para(run(T.visa, { bold: true, size: 19 }), { align: AlignmentType.CENTER }), sw[1], { fill: 'EEF3F7' })] }),
        new TableRow({ height: { value: 1300, rule: K.HeightRule.ATLEAST }, children: [cell(para(''), sw[0]), cell(para(''), sw[1])] })], sw));
      body.push(para(run(T.note, { bold: true, size: 17 }), { before: 300, border: { top: { style: d.BorderStyle.SINGLE, size: 6, color: 'BFBFBF', space: 4 } } }));
      if (opts.emargement) {
        body.push(pageBreak(d));
        body.push(...K.titleBand(T.em, rm.room.nom + ' — ' + prep.days[sl.d].label + ' — ' + s.debut + '–' + s.fin));
        const ew = [700, 1700, 3906, 1700, 2200];
        const er = [new TableRow({ tableHeader: true, children: [hdr(T.n, ew[0]), hdr(T.cne, ew[1]), hdr(T.nom, ew[2]), hdr(T.code, ew[3]), hdr(T.sign, ew[4])] })];
        let n = 0;
        rm.parts.forEach(pt => pt.etu.forEach(i => { n++; const et = prep.etu[i];
          er.push(new TableRow({ cantSplit: true, height: { value: 400, rule: K.HeightRule.ATLEAST }, children: [
            cell(para(run(n, { size: 17 }), { align: AlignmentType.CENTER }), ew[0]), cell(para(run(et.cne, { size: 17, ltr: true })), ew[1]),
            cell(para(run(et.nom, { size: 18 })), ew[2]), cell(para(run(pt.code, { size: 16, ltr: true }), { align: AlignmentType.CENTER }), ew[3]), cell(para(''), ew[4])] })); }));
        body.push(table(er, ew));
      }
    }));
    if (!body.length) body.push(para(run('—')));
    const doc = new d.Document({ creator: p.faculte, title: 'Procès-verbaux de surveillance', styles: { default: { document: { run: { font: 'Arial', size: 20 } } } }, sections: [K.section(body)] });
    return toBlob(d, doc);
  }


  /* ---------- étiquettes d'enveloppes (A4) ---------- */
  async function wordEtiquettes(d, R, logo, opts) {
    opts = opts || {};
    const prep = R.prep, p = prep.p, S = R.surv, K = portraitKit(d, p, logo, false);
    const { W, run, para, cell, table, AlignmentType, TableRow } = K;
    const body = [];
    const slots = R.alloc.slots.filter(sl => opts.jour == null || opts.jour === '' || +opts.jour === sl.d);
    const items = [];
    slots.forEach(sl => {
      if (opts.par === 'module') {
        const byCode = {};
        sl.rooms.forEach((rm, j) => rm.parts.forEach(pt => { (byCode[pt.code] = byCode[pt.code] || []).push([rm, j, pt.etu.length]); }));
        Object.entries(byCode).forEach(([code, list]) => items.push({ sl, code, rooms: list }));
      } else sl.rooms.forEach((rm, j) => rm.parts.forEach(pt => items.push({ sl, code: pt.code, rooms: [[rm, j, pt.etu.length]] })));
    });
    items.forEach((it, k) => {
      const { sl, code } = it, m = prep.mods[code], e = prep.ep[m.ep];
      const s = p.seances.find(x => +x.n === sl.s) || { debut: '', fin: '' };
      const n = it.rooms.reduce((a, r) => a + r[2], 0);
      const multi = it.rooms.length > 1;
      if (k) body.push(pageBreak(d));
      body.push(table([new TableRow({ children: [cell([
        para(run('ENVELOPPE D\'ÉPREUVE', { size: 26, bold: true, color: 'FFFFFF' }), { align: AlignmentType.CENTER }),
        para(run(p.session + ' — ' + p.annee, { size: 20, color: 'FFFFFF' }), { align: AlignmentType.CENTER })], W, { fill: BLUE })] })], [W]));
      // bloc principal : salle, date, horaire
      const c3 = [W * 0.4, W * 0.32, W * 0.28].map(Math.round); c3[2] = W - c3[0] - c3[1];
      const big = (lab, val, w, color, size) => cell([para(run(lab, { size: 18, color: GREY }), { align: AlignmentType.CENTER }), para(run(val, { size: size || 44, bold: true, color: color || INK }), { align: AlignmentType.CENTER })], w, { fill: 'F4F8FA' });
      body.push(para('', { after: 160 }));
      body.push(table([new TableRow({ children: [
        big(multi ? 'SALLES' : 'SALLE', multi ? it.rooms.map(r => r[0].room.nom).join(' · ') : it.rooms[0][0].room.nom, c3[0], BLUE, multi ? 26 : 52),
        big('DATE', prep.days[sl.d].label.replace(/^(\S+) /, '$1\n').split('\n')[1], c3[1], INK, 36),
        big('HORAIRE', s.debut + ' – ' + s.fin, c3[2], 'C0711A', 36)] })], c3));
      body.push(para('', { after: 200 }));
      // module
      body.push(para(run('MODULE', { size: 18, color: GREY }), { align: AlignmentType.CENTER }));
      body.push(para(run(m.titre, { size: 48, bold: true }), { align: AlignmentType.CENTER, after: 60 }));
      body.push(para(run(code + (e && e.joint ? '  ·  ' + jointLabel(prep, e) : ''), { size: 22, color: e && e.joint ? ORANGE : GREY, bold: true }), { align: AlignmentType.CENTER, after: 240 }));
      // détails
      const lw = 3300, vw = W - lw;
      const row = (lab, val, b) => new TableRow({ cantSplit: true, height: { value: 560, rule: K.HeightRule.ATLEAST }, children: [cell(para(run(lab, { bold: true, size: 21 })), lw, { fill: 'EEF3F7' }), cell(para(run(val, { size: 23, bold: b })), vw)] });
      const st = it.rooms.map(r => S.roomStaff[sl.key][r[1]]);
      const rows = [
        row('Filière / parcours', m.filiere + (m.parcours && m.parcours !== 'Tronc commun' ? ' — ' + m.parcours : ' — Tronc commun')),
        row('Semestre', sl.sem, true),
        row('Responsable du module', m.resp || '—', true),
        row('Date complète', prep.days[sl.d].label + ' — séance ' + sl.s + ' (' + s.debut + ' – ' + s.fin + ')'),
        row(multi ? 'Effectif total' : 'Effectif prévu dans la salle', n + ' étudiants', true),
        row('Nombre de sujets à prévoir', String(n) + (multi ? '  (' + it.rooms.map(r => r[0].room.nom + ' : ' + r[2]).join(' ; ') + ')' : ''), true)];
      if (!multi) {
        rows.push(row('Responsable de salle', st[0] && st[0].chef ? st[0].chef.nom : '—'));
        rows.push(row('Surveillants', st[0] ? st[0].autres.map(x => x.nom).join(', ') || '—' : '—'));
        const rm = it.rooms[0][0], pt = rm.parts.find(x => x.code === code);
        if (pt && pt.etu.length) rows.push(row('Étudiants (ordre alphabétique)', 'de ' + prep.etu[pt.etu[0]].nom + ' à ' + prep.etu[pt.etu[pt.etu.length - 1]].nom));
      }
      body.push(table(rows, [lw, vw]));
      // à remplir
      body.push(para(run('À remplir après l\'épreuve', { bold: true, size: 21, color: BLUE }), { before: 280, after: 100 }));
      const fw = [Math.round(W / 3), Math.round(W / 3)]; fw.push(W - fw[0] - fw[1]);
      const fill = (t, w) => cell([para(run(t, { size: 18, color: GREY }), { align: AlignmentType.CENTER }), para(run('………………', { size: 26, color: 'A6A6A6' }), { align: AlignmentType.CENTER, before: 120 })], w);
      body.push(table([new TableRow({ height: { value: 1000, rule: K.HeightRule.ATLEAST }, children: [fill('Nombre de copies rendues', fw[0]), fill('Nombre d\'absents', fw[1]), fill(multi ? 'Signature du responsable du module' : 'Signature du responsable de salle', fw[2])] })], fw));
    });
    if (!body.length) body.push(para(run('—')));
    const doc = new d.Document({ creator: p.faculte, title: 'Étiquettes d\'enveloppes', styles: { default: { document: { run: { font: 'Arial', size: 20 } } } }, sections: [K.section(body)] });
    return toBlob(d, doc);
  }

  const Exporter = { wordEtiquettes, DEF_CONSIGNES, wordConvocations, wordPV, TEMPLATES, template, templateEtudiants, importFile, excelComplet, wordProgramme, wordSurveillance, model, survDetails, jointLabel };
  if (typeof module !== 'undefined' && module.exports) module.exports = Exporter; else root.Exporter = Exporter;
})(typeof window !== 'undefined' ? window : globalThis);
