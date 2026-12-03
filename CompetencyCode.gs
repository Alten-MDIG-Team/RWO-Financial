// =====================================================================
//  COMPÉTENCES — niveaux d'équipe, suivi de progression, seuils & règles
//  Fichier à AJOUTER au projet Apps Script (à côté de DashboardCode.gs).
//  Crée 3 onglets : « Niveaux Équipe », « Suivi Progression », « Seuils & Règles »
//  et alimente les 3 vues « Compétences » de la web app.
// =====================================================================

const CP_SHEETS = { team: 'Niveaux Équipe', prog: 'Suivi Progression', rules: 'Seuils & Règles', hist: 'Historique Niveaux' };
const CP_MIN_EVAL = 5;      // nb minimum de livrables pour évaluer un risque de descente
const CP_CC_WEEKS = 26;     // historique utilisé pour les cartes de contrôle
const CP_DEMO_SEED = 2;
const CP_ANOVA_ALPHA = 0.05;  // seuil de significativité de l'ANOVA
const CP_CC_SHOW = 150;     // nb max de points affichés par carte (les anomalies sont comptées sur ces points)

// Positions fixes dans « Seuils & Règles »
const CP_R = { lvlRow: 5, thrRow: 12, parRow: 18, nPar: 8 };

const CP_DEFAULT_LEVELS = [
  [1, 'Beginner', 'Aucune auto-livraison (100 % de cross-check requis) · aucun droit de cross-check',
   'Exécution : Simple & Standard', 'Simple, Standard'],
  [2, 'Functional', 'Auto-livraison : Simple · Cross-check : Standard',
   'Exécution : Simple & Standard', 'Simple, Standard'],
  [3, 'Proficient', 'Auto-livraison : Simple & Standard · Cross-check : Complex',
   'Exécution : Simple, Standard & Complex', 'Simple, Standard, Complex'],
  [4, 'TFP (Technical Focal Point)', 'Auto-livraison : tous types de routings · Cross-check : tous types de routings',
   'Exécution : tous types de routings', 'Tous']
];
// [niveau, RFT min % (pour conserver les privilèges), semaines consécutives < seuil avant descente, semaines consécutives >= seuil pour rétablir, score min. d'évaluation % (montée vers ce niveau)]
const CP_DEFAULT_THR = [
  [1, 97, 2, 2, ''],
  [2, 97, 2, 2, 90],
  [3, 97, 2, 2, 90],
  [4, 97, 2, 2, 90]
];
const CP_DEFAULT_PARAMS = [
  ['Fenêtre d\'évaluation (semaines)', 12, 'Historique hebdomadaire analysé pour le RFT et les rétrogradations'],
  ['Responsable validation', 'Mouad', 'Personne qui valide les montées de niveau (évaluation)'],
  ['Email du responsable', 'mouad@example.com', 'Destinataire des alertes (valeur fictive à remplacer)'],
  ['Notifications email actives', 'NON', 'OUI = les alertes sont réellement envoyées par email'],
  ['Cartes de contrôle : sigma', 3, 'Largeur des limites de contrôle (moyenne ± k × écart-type)'],
  ['Cartes de contrôle : points minimum', 8, 'En dessous, la gamme est « données insuffisantes »'],
  ['Cartes de contrôle : longueur de série', 10, 'N points consécutifs du même côté de la moyenne = anomalie'],
  ['Mode démo (données fictives)', 'NON', 'OUI = indicateurs simulés ; NON = calculés depuis l\'onglet DashBoard']
];
const CP_DUMMY_NAMES = ['Camille Roy', 'Lucas Bernard', 'Sofia Tremblay', 'Karim Haddad', 'Emma Gagnon', 'Noah Lefebvre', 'Inès Moreau', 'Thomas Pelletier'];
const CP_DUMMY_LEVELS = [4, 3, 3, 2, 2, 2, 1, 1];
// profils de démo : rft, otd, ratio (temps réel / target), livrables par semaine
const CP_DEMO_PROFILES = [
  { rft: 0.99, otd: 0.985, ratio: 0.95, perWeek: 5 },
  { rft: 0.965, otd: 0.965, ratio: 1.08, perWeek: 4.5 },
  { rft: 0.86, otd: 0.87, ratio: 1.3, perWeek: 4 },
  { rft: 0.985, otd: 0.99, ratio: 1.05, perWeek: 4.5 },
  { rft: 0.92, otd: 0.93, ratio: 1.25, perWeek: 3.5 },
  { rft: 0.91, otd: 0.94, ratio: 1.2, perWeek: 3 },
  { rft: 0.94, otd: 0.93, ratio: 1.2, perWeek: 3.5 },
  { rft: 0.84, otd: 0.88, ratio: 1.5, perWeek: 2.5 }
];
const CP_DEMO_GAMMES = [
  { name: 'Gamme Simple', target: 2, w: 3, minLevel: 1 },
  { name: 'Gamme Standard', target: 4, w: 3, minLevel: 1 },
  { name: 'Gamme Révisée', target: 5, w: 2, minLevel: 2 },
  { name: 'Gamme Complexe', target: 9, w: 1.5, minLevel: 3 },
  { name: 'Analyse Technique', target: 6, w: 0.12, minLevel: 4 }
];

// ---------------------------------------------------------------------
//  Menu
// ---------------------------------------------------------------------
// Menu « Compétences » : ajouté par l'unique onOpen() de utils.js
function cpAddMenu_() {
  try {
    SpreadsheetApp.getUi().createMenu('Compétences')
      .addItem('Initialiser les 3 onglets (données fictives)', 'menuSetupCompetency')
      .addItem('Actualiser « Suivi Progression »', 'menuRefreshCompetency')
      .addItem('Notifier le responsable (propositions en attente)', 'menuNotifyCompetency')
      .addSeparator()
      .addItem('Appliquer les règles officielles (niveaux 1-4, RFT 97 %)', 'menuApplyRules')
      .addToUi();
  } catch (e) {}
}
function menuSetupCompetency() {
  const r = setupCompetencyTabs();
  SpreadsheetApp.getUi().alert(r);
}
function menuRefreshCompetency() {
  const r = refreshCompetencyTabs();
  SpreadsheetApp.getUi().alert('Suivi Progression actualisé : ' + r.members + ' membre(s), ' + r.pending + ' proposition(s) en attente.' +
    (r.added && r.added.length ? '\n\n' + r.added.length + ' nouveau(x) membre(s) ajouté(s) dans « ' + CP_SHEETS.team + ' » (niveau 1 par défaut, à vérifier) :\n• ' + r.added.join('\n• ') : ''));
}
function menuApplyRules() {
  const ui = SpreadsheetApp.getUi();
  const ok = ui.alert('Appliquer les règles officielles', 'Cet onglet « ' + CP_SHEETS.rules + ' » va être réécrit avec les niveaux Beginner / Functional / Proficient / TFP et la règle RFT ≥ 97 %. Vos paramètres (email, notifications, sigma…) sont conservés. Continuer ?', ui.ButtonSet.YES_NO);
  if (ok !== ui.Button.YES) return;
  ui.alert(cpApplyOfficialRules_());
}
function menuNotifyCompetency() {
  const r = notifyResponsible();
  SpreadsheetApp.getUi().alert(r.message);
}

// ---------------------------------------------------------------------
//  Utilitaires
// ---------------------------------------------------------------------
function cpIso_(d) {
  if (!(d instanceof Date) || isNaN(d.getTime())) return '';
  return d.getFullYear() + '-' + ('0' + (d.getMonth() + 1)).slice(-2) + '-' + ('0' + d.getDate()).slice(-2);
}
function cpParseDate_(v) {
  if (v instanceof Date) return v;
  if (typeof v === 'string' && /^\d{4}-\d{2}-\d{2}/.test(v)) { const d = new Date(v.slice(0, 10) + 'T12:00:00'); return isNaN(d.getTime()) ? null : d; }
  return null;
}
function cpNum_(v) { const n = parseFloat(v); return isNaN(n) ? 0 : n; }
function cpRound_(v, p) { const k = Math.pow(10, p || 1); return Math.round(v * k) / k; }
function cpRng_(seed) {            // générateur pseudo-aléatoire déterministe (mulberry32)
  let a = seed >>> 0;
  return function () {
    a |= 0; a = (a + 0x6D2B79F5) | 0;
    let t = Math.imul(a ^ (a >>> 15), 1 | a);
    t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}
function cpGauss_(rnd) {
  let u = 0, v = 0;
  while (u === 0) u = rnd();
  while (v === 0) v = rnd();
  return Math.sqrt(-2 * Math.log(u)) * Math.cos(2 * Math.PI * v);
}

// ---------------------------------------------------------------------
//  Lecture de la configuration et de l'équipe
// ---------------------------------------------------------------------
function cpReadRules_(ss) {
  const rules = { levels: [], thr: {}, params: {}, exists: false, legacy: false };
  const sh = ss.getSheetByName(CP_SHEETS.rules);
  const lv = CP_DEFAULT_LEVELS.map(r => r.slice());
  const th = CP_DEFAULT_THR.map(r => r.slice());
  const pa = CP_DEFAULT_PARAMS.map(r => r.slice());
  if (sh) {
    rules.exists = true;
    const a = sh.getRange(CP_R.lvlRow, 1, 4, 5).getValues();
    a.forEach((r, i) => { if (r[0] !== '') lv[i] = r; });
    rules.legacy = String(sh.getRange(CP_R.thrRow - 1, 2).getValue()).indexOf('Volume') !== -1;   // ancien format (volume / OTD / efficacité…)
    if (!rules.legacy) {
      const b = sh.getRange(CP_R.thrRow, 1, 4, 5).getValues();
      b.forEach((r, i) => { if (r[0] !== '') th[i] = r; });
    }
    const c = sh.getRange(CP_R.parRow, 1, CP_R.nPar, 3).getValues();
    c.forEach((r, i) => { if (r[1] !== '') pa[i] = r; });
  }
  rules.levels = lv.map(r => ({ level: cpNum_(r[0]), name: String(r[1]), rights: String(r[2]), tasks: String(r[3]), gammes: String(r[4]) }));
  th.forEach(r => {
    rules.thr[cpNum_(r[0])] = { rft: cpNum_(r[1]) || 97, weeksDown: Math.max(1, cpNum_(r[2]) || 2), weeksUp: Math.max(1, cpNum_(r[3]) || 2), assess: r[4] === '' ? null : cpNum_(r[4]) };
  });
  rules.params = {
    window: Math.max(1, cpNum_(pa[0][1]) || 8), resp: String(pa[1][1]), email: String(pa[2][1]),
    notify: String(pa[3][1]).toUpperCase() === 'OUI', sigma: cpNum_(pa[4][1]) || 3,
    minPts: Math.max(3, cpNum_(pa[5][1]) || 8), run: Math.max(3, cpNum_(pa[6][1]) || 10),
    demo: String(pa[7][1]).toUpperCase() === 'OUI'
  };
  return rules;
}

function cpDashboardNames_(ss) {
  const sh = ss.getSheetByName('DashBoard');
  if (!sh) return [];
  const data = sh.getDataRange().getValues();
  if (!data.length) return [];
  const col = data[0].findIndex(h => h && h.toString().trim() === 'Execution');
  if (col < 0) return [];
  const count = {};
  for (let i = 1; i < data.length; i++) {
    const v = data[i][col];
    if (v && typeof v === 'string' && v.trim() !== '') count[v.trim()] = (count[v.trim()] || 0) + 1;
  }
  return Object.keys(count).sort((a, b) => count[b] - count[a]);
}

function cpDefaultTeam_(ss) {
  const real = cpDashboardNames_(ss);
  const names = real.length >= 3 ? real : CP_DUMMY_NAMES;
  return names.map((n, i) => ({
    name: n, team: i % 3 === 2 ? 'BO' : 'FO', level: CP_DUMMY_LEVELS[i] || 1,
    since: '2026-0' + (1 + (i % 6)) + '-01', proposal: '—', decision: '—', comment: '', lastEval: '', row: 0
  }));
}

function cpReadTeam_(ss) {
  const sh = ss.getSheetByName(CP_SHEETS.team);
  if (!sh) return { team: cpDefaultTeam_(ss), exists: false };
  const last = sh.getLastRow();
  const out = [];
  if (last >= 4) {
    const nc = Math.min(12, sh.getMaxColumns());
    const v = sh.getRange(4, 1, last - 3, nc).getValues();
    v.forEach((r, i) => {
      if (String(r[0]).trim() === '') return;
      out.push({
        name: String(r[0]).trim(), team: String(r[1] || '').trim(), level: Math.min(4, Math.max(1, cpNum_(r[2]) || 1)),
        since: cpIso_(r[5] instanceof Date ? r[5] : null) || String(r[5] || ''), proposal: String(r[6] || '—') || '—',
        decision: String(r[7] || '—') || '—', comment: String(r[8] || ''), lastEval: cpIso_(r[9] instanceof Date ? r[9] : null) || String(r[9] || ''), row: i + 4,
        assessScore: (r[10] === '' || r[10] === undefined) ? null : cpNum_(r[10]), assessDate: cpIso_(r[11] instanceof Date ? r[11] : null) || String(r[11] || '')
      });
    });
  }
  return { team: out, exists: true };
}

// ---------------------------------------------------------------------
//  Livrables : lecture réelle (onglet DashBoard) ou génération fictive
// ---------------------------------------------------------------------
function cpLoadItems_(ss) {
  const sh = ss.getSheetByName('DashBoard');
  if (!sh) return [];
  const data = sh.getDataRange().getValues();
  if (data.length < 2) return [];
  const h = data[0];
  const col = n => h.findIndex(x => x && x.toString().trim() === n);
  const c = {
    status: col('Status'), date: col('Delivery Date'), otd: col('OTD'), rft: col('RFT'),
    pT: col('Production Time Target (Hours)'), cT: col('Crosscheck Time Target (Hours)'),
    pA: col('Production Time (Hours)'), cA: col('Crosscheck Time (Hours)'),
    type: col('Type of deliverable'), exec: col('Execution'), rework: col('Rework Time (Hours)')
  };
  const items = [];
  for (let i = 1; i < data.length; i++) {
    const r = data[i];
    if (r[c.status] !== 'Delivered') continue;
    const d = r[c.date];
    if (!(d instanceof Date)) continue;
    const ex = r[c.exec];
    if (!ex || typeof ex !== 'string' || ex.trim() === '') continue;
    const t = r[c.type];
    items.push({
      date: d, exec: ex.trim(), type: (t && t.toString().trim() !== '') ? t.toString().trim() : 'Non défini',
      rft: r[c.rft] === true ? true : (r[c.rft] === false ? false : null),
      otd: r[c.otd] === true ? true : (r[c.otd] === false ? false : null),
      target: (c.pT > -1 ? cpNum_(r[c.pT]) : 0) + (c.cT > -1 ? cpNum_(r[c.cT]) : 0),
      actual: (c.pA > -1 ? cpNum_(r[c.pA]) : 0) + (c.cA > -1 ? cpNum_(r[c.cA]) : 0),
      rework: c.rework > -1 ? cpNum_(r[c.rework]) : 0
    });
  }
  return items;
}

function cpDemoItems_(team, today) {
  const rnd = cpRng_(CP_DEMO_SEED);
  const items = [];
  team.forEach((m, idx) => {
    const p = CP_DEMO_PROFILES[idx % CP_DEMO_PROFILES.length];
    let seq = 0;
    const phR = rnd(), phO = rnd();
    const hit = (p, ph, k) => Math.floor((k + 1) * (1 - p) + ph) === Math.floor(k * (1 - p) + ph);   // taux exact, échecs régulièrement espacés
    const allowed = CP_DEMO_GAMMES.filter(g => g.minLevel <= Math.min(4, m.level + 1));
    const totalW = allowed.reduce((s, g) => s + g.w, 0);
    for (let w = 0; w < CP_CC_WEEKS; w++) {
      const n = Math.max(0, Math.round(p.perWeek + (rnd() - 0.5) * 3));
      for (let k = 0; k < n; k++) {
        let x = rnd() * totalW, g = allowed[0];
        for (let j = 0; j < allowed.length; j++) { x -= allowed[j].w; if (x <= 0) { g = allowed[j]; break; } }
        const d = new Date(today.getTime() - (w * 7 + Math.floor(rnd() * 5)) * 86400000);
        const target = Math.max(0.5, g.target * (0.85 + rnd() * 0.3));
        let ratio = Math.max(0.5, p.ratio + cpGauss_(rnd) * 0.12);
        if (g.name === 'Gamme Complexe' && w <= 2 && rnd() < 0.35) ratio *= 2.1;      // anomalie injectée (démo)
        const rft = hit(p.rft, phR, seq), otd = hit(p.otd, phO, seq);
        seq++;
        items.push({
          date: d, exec: m.name, type: g.name, rft: rft, otd: otd,
          target: target, actual: target * ratio, rework: rft ? 0 : (1 + rnd() * 2.4)
        });
      }
    }
  });
  return items;
}

// ---------------------------------------------------------------------
//  Évaluation
// ---------------------------------------------------------------------
function cpMemberStats_(list) {
  let rftT = 0, rftF = 0, otdT = 0, otdF = 0, tg = 0, ac = 0, rw = 0;
  list.forEach(it => {
    if (it.rft === true) rftT++; else if (it.rft === false) rftF++;
    if (it.otd === true) otdT++; else if (it.otd === false) otdF++;
    tg += it.target; ac += it.actual; rw += it.rework;
  });
  const n = list.length;
  return {
    n: n,
    rftPct: (rftT + rftF) > 0 ? cpRound_(rftT / (rftT + rftF) * 100, 1) : 0,
    otdPct: (otdT + otdF) > 0 ? cpRound_(otdT / (otdT + otdF) * 100, 1) : 0,
    effPct: ac > 0 ? cpRound_(tg / ac * 100, 1) : 0,
    reworkAvg: n > 0 ? cpRound_(rw / n, 2) : 0
  };
}

// RFT hebdomadaire (semaines complètes, lundi → dimanche) sur la fenêtre
function cpWeekStart_(d) {
  const day = (d.getDay() + 6) % 7;
  return new Date(d.getFullYear(), d.getMonth(), d.getDate() - day);
}
function cpIsoWeekNo_(d) {
  const t = new Date(Date.UTC(d.getFullYear(), d.getMonth(), d.getDate()));
  const dn = t.getUTCDay() || 7;
  t.setUTCDate(t.getUTCDate() + 4 - dn);
  const y0 = new Date(Date.UTC(t.getUTCFullYear(), 0, 1));
  return Math.ceil(((t - y0) / 86400000 + 1) / 7);
}
function cpWeeklyRft_(items, today) {
  const cur = cpWeekStart_(today).getTime();
  const by = {};
  items.forEach(it => {
    if (it.rft !== true && it.rft !== false) return;
    const ws = cpWeekStart_(it.date).getTime();
    if (ws >= cur) return;                       // la semaine en cours n'est pas terminée
    if (!by[ws]) by[ws] = { ws: ws, t: 0, f: 0 };
    if (it.rft) by[ws].t++; else by[ws].f++;
  });
  return Object.keys(by).map(Number).sort((a, b) => a - b).map(k => {
    const w = by[k], n = w.t + w.f;
    return { label: 'S' + cpIsoWeekNo_(new Date(k)), rft: cpRound_(w.t / n * 100, 1), n: n };
  });
}

// Règle officielle : RFT < seuil pendant N semaines consécutives → descente d'un niveau ;
// RFT >= seuil pendant M semaines consécutives → niveau rétabli.
function cpEvaluateMember_(m, stats, rules, weeks) {
  const L = m.level;
  const thr = rules.thr[L] || { rft: 97, weeksDown: 2, weeksUp: 2, assess: null };
  const res = { status: 'stable', proposal: { type: 'none', to: L }, gap: '', downgraded: false, restored: false, counter: '—', effLevel: L };
  if (stats.n === 0 || !weeks.length) {
    res.status = 'donnees'; res.gap = 'Aucun livrable sur la fenêtre';
    cpApplyAssessment_(res, m, rules, L, thr);   // une évaluation saisie reste à décider, même sans livrable récent
    return res;
  }
  let state = 'normal', bad = 0, good = 0, restored = false;
  weeks.forEach(w => {
    if (state === 'normal') {
      if (w.rft < thr.rft) { bad++; if (bad >= thr.weeksDown) { state = 'down'; good = 0; restored = false; } }
      else bad = 0;
    } else {
      if (w.rft >= thr.rft) { good++; if (good >= thr.weeksUp) { state = 'normal'; bad = 0; restored = true; } }
      else good = 0;
    }
  });
  const last = weeks[weeks.length - 1];
  if (L === 1) {
    res.gap = 'Niveau 1 : aucun privilège à perdre (100 % de cross-check)';
  } else if (state === 'down') {
    res.downgraded = true; res.effLevel = L - 1; res.status = 'retrograde';
    res.proposal = { type: 'down', to: L - 1 };
    res.counter = 'Récupération ' + good + ' / ' + thr.weeksUp + ' sem.';
    res.gap = 'RFT < ' + thr.rft + ' % sur ' + thr.weeksDown + ' semaines consécutives → niveau ' + (L - 1) + ' appliqué. Rétablissement du niveau ' + L + ' après ' + thr.weeksUp + ' semaines ≥ ' + thr.rft + ' %.';
  } else if (bad > 0) {
    res.status = 'risque';
    res.counter = bad + ' / ' + thr.weeksDown + ' sem. < ' + thr.rft + ' %';
    res.gap = 'Dernière semaine (' + last.label + ') : RFT ' + last.rft + ' % < ' + thr.rft + ' %. Une semaine de plus sous le seuil = descente au niveau ' + (L - 1) + '.';
  } else {
    res.counter = 'OK';
    res.restored = restored;
    res.gap = restored ? 'Niveau ' + L + ' rétabli (RFT ≥ ' + thr.rft + ' % pendant ' + thr.weeksUp + ' semaines)' : 'RFT ≥ ' + thr.rft + ' % sur les dernières semaines';
  }
  cpApplyAssessment_(res, m, rules, L, thr);
  return res;
}

// Évaluation officielle : le score saisi est transmis au responsable, qui décide (monter, descendre ou maintenir)
function cpApplyAssessment_(res, m, rules, L, thr) {
  if (m.assessScore === null || m.assessScore === undefined || isNaN(m.assessScore)) return;
  const ref = (rules.thr[Math.min(4, L + 1)] || thr).assess;
  res.status = 'promotion';
  res.proposal = { type: 'review', to: L };
  res.gap = 'Évaluation : ' + m.assessScore + ' %' + (ref ? ' (référence ' + ref + ' %)' : '') + ' — décision du responsable : monter, descendre ou maintenir';
}

function cpProposalText_(p) {
  return p.type === 'review' ? 'Évaluation à décider' : (p.type === 'down' ? 'Rétrogradation auto → N' + p.to : '—');
}

function cpControlChart_(gamme, items, rules) {
  const k = rules.params.sigma;
  const pts = items.filter(it => it.target > 0 && it.actual > 0).sort((a, b) => a.date - b.date)
    .map(it => ({ date: cpIso_(it.date), exec: it.exec, v: cpRound_(it.actual / it.target * 100, 1), flag: '' }));
  const out = { gamme: gamme, n: pts.length, mean: 0, sd: 0, ucl: 0, lcl: 0, status: 'insuffisant', reasons: [], points: [], outCount: 0, runCount: 0 };
  if (pts.length < rules.params.minPts) { out.points = pts.slice(-CP_CC_SHOW); return out; }
  const stat = arr => {
    const m = arr.reduce((s, x) => s + x, 0) / arr.length;
    const sd = arr.length > 1 ? Math.sqrt(arr.reduce((s, x) => s + (x - m) * (x - m), 0) / (arr.length - 1)) : 0;
    return { m: m, sd: sd };
  };
  let s = stat(pts.map(p => p.v));
  let base = pts.filter(p => Math.abs(p.v - s.m) <= k * s.sd).map(p => p.v);       // 2e passe : limites sans les points aberrants
  if (base.length >= 3) s = stat(base);
  out.mean = cpRound_(s.m, 1); out.sd = cpRound_(s.sd, 1);
  out.ucl = cpRound_(s.m + k * s.sd, 1); out.lcl = cpRound_(Math.max(0, s.m - k * s.sd), 1);
  pts.forEach(p => { if (p.v > out.ucl) { p.flag = 'high'; out.outCount++; } else if (p.v < out.lcl) { p.flag = 'low'; out.outCount++; } });
  let runLen = 0, side = 0;
  pts.forEach((p, i) => {
    const sd = p.v > s.m ? 1 : (p.v < s.m ? -1 : 0);
    if (sd !== 0 && sd === side) runLen++; else { runLen = sd !== 0 ? 1 : 0; side = sd; }
    if (runLen >= rules.params.run) {
      out.runCount++;
      for (let j = i - runLen + 1; j <= i; j++) if (!pts[j].flag) pts[j].flag = 'run';
    }
  });
  out.points = pts.slice(-CP_CC_SHOW);
  // Les anomalies sont comptées sur les points AFFICHÉS, pour que le chiffre corresponde à ce que l'on voit
  out.outCount = out.points.filter(p => p.flag === 'high' || p.flag === 'low').length;
  out.runCount = out.points.filter(p => p.flag === 'run').length;
  if (out.outCount) out.reasons.push(out.outCount + ' point(s) hors limites sur ' + out.points.length);
  if (out.runCount) out.reasons.push('série de ' + rules.params.run + '+ points du même côté de la moyenne (' + out.runCount + ' points)');
  out.status = out.reasons.length ? 'hors' : 'ok';
  return out;
}


// ---------------------------------------------------------------------
//  ANOVA à un facteur : le ratio temps réel ÷ target diffère-t-il entre les types (groupes) de gammes ?
// ---------------------------------------------------------------------
function cpLogGamma_(x) {
  const c = [76.18009172947146, -86.50532032941677, 24.01409824083091, -1.231739572450155, 0.1208650973866179e-2, -0.5395239384953e-5];
  let y = x, t = x + 5.5; t -= (x + 0.5) * Math.log(t);
  let ser = 1.000000000190015;
  for (let j = 0; j < 6; j++) ser += c[j] / ++y;
  return -t + Math.log(2.5066282746310005 * ser / x);
}
function cpBetaCf_(a, b, x) {
  const FPMIN = 1e-30;
  let qab = a + b, qap = a + 1, qam = a - 1, c = 1, d = 1 - qab * x / qap;
  if (Math.abs(d) < FPMIN) d = FPMIN;
  d = 1 / d; let h = d;
  for (let m = 1; m <= 300; m++) {
    const m2 = 2 * m;
    let aa = m * (b - m) * x / ((qam + m2) * (a + m2));
    d = 1 + aa * d; if (Math.abs(d) < FPMIN) d = FPMIN;
    c = 1 + aa / c; if (Math.abs(c) < FPMIN) c = FPMIN;
    d = 1 / d; h *= d * c;
    aa = -(a + m) * (qab + m) * x / ((a + m2) * (qap + m2));
    d = 1 + aa * d; if (Math.abs(d) < FPMIN) d = FPMIN;
    c = 1 + aa / c; if (Math.abs(c) < FPMIN) c = FPMIN;
    d = 1 / d;
    const del = d * c; h *= del;
    if (Math.abs(del - 1) < 3e-12) break;
  }
  return h;
}
function cpIncBeta_(a, b, x) {          // bêta incomplète régularisée I_x(a, b)
  if (x <= 0) return 0;
  if (x >= 1) return 1;
  const bt = Math.exp(cpLogGamma_(a + b) - cpLogGamma_(a) - cpLogGamma_(b) + a * Math.log(x) + b * Math.log(1 - x));
  return x < (a + 1) / (a + b + 2) ? bt * cpBetaCf_(a, b, x) / a : 1 - bt * cpBetaCf_(b, a, 1 - x) / b;
}
function cpFPvalue_(F, d1, d2) { return cpIncBeta_(d2 / 2, d1 / 2, d2 / (d2 + d1 * F)); }
function cpTPvalue_(t, df) { return cpIncBeta_(df / 2, 0.5, df / (df + t * t)); }   // bilatérale

function cpAnova_(ccItems, rules) {
  const minN = Math.max(2, rules.params.minPts);
  const byType = {};
  ccItems.forEach(it => {
    if (!(it.target > 0 && it.actual > 0)) return;
    (byType[it.type] = byType[it.type] || []).push(it.actual / it.target * 100);
  });
  const names = Object.keys(byType);
  const used = names.filter(g => byType[g].length >= minN);
  const excluded = names.filter(g => byType[g].length < minN).map(g => ({ gamme: g, n: byType[g].length }));
  const out = { ok: false, alpha: CP_ANOVA_ALPHA, minN: minN, groups: [], excluded: excluded, k: used.length, N: 0, dfB: 0, dfW: 0,
                F: 0, p: 1, eta2: 0, msb: 0, ssb: 0, ssw: 0, significant: false, grand: 0, mse: 0, pairs: [], varRatio: 1, conclusion: '' };
  if (used.length < 2) { out.conclusion = 'Il faut au moins 2 types de gammes avec ' + minN + ' points chacun pour lancer l’ANOVA.'; return out; }
  let N = 0, sum = 0;
  used.forEach(g => { N += byType[g].length; byType[g].forEach(v => { sum += v; }); });
  const grand = sum / N;
  let ssb = 0, ssw = 0;
  const groups = used.map(g => {
    const a = byType[g], n = a.length, m = a.reduce((x, y) => x + y, 0) / n;
    const ss = a.reduce((x, y) => x + (y - m) * (y - m), 0);
    ssb += n * (m - grand) * (m - grand); ssw += ss;
    return { gamme: g, n: n, mean: m, sd: n > 1 ? Math.sqrt(ss / (n - 1)) : 0 };
  });
  const dfB = used.length - 1, dfW = N - used.length;
  if (dfW <= 0 || ssw <= 0) { out.conclusion = 'Variance intra-groupe nulle : ANOVA impossible.'; return out; }
  const mse = ssw / dfW, F = (ssb / dfB) / mse, pv = cpFPvalue_(F, dfB, dfW);
  groups.forEach(x => { x.se = Math.sqrt(mse / x.n); x.lo = x.mean - 1.96 * x.se; x.hi = x.mean + 1.96 * x.se; });
  // comparaisons deux à deux (t sur la variance résiduelle, correction de Bonferroni)
  const pairs = [], nPairs = used.length * (used.length - 1) / 2;
  for (let i = 0; i < groups.length; i++) for (let j = i + 1; j < groups.length; j++) {
    const a = groups[i], b = groups[j];
    const t = (a.mean - b.mean) / Math.sqrt(mse * (1 / a.n + 1 / b.n));
    const pr = Math.min(1, cpTPvalue_(t, dfW) * nPairs);
    pairs.push({ a: a.gamme, b: b.gamme, diff: cpRound_(a.mean - b.mean, 1), p: pr, significant: pr < CP_ANOVA_ALPHA });
  }
  pairs.sort((x, y) => x.p - y.p);
  const sds = groups.map(x => x.sd).filter(x => x > 0);
  out.ok = true; out.N = N; out.dfB = dfB; out.dfW = dfW; out.F = cpRound_(F, 2); out.p = pv; out.eta2 = cpRound_(ssb / (ssb + ssw), 3);
  out.significant = pv < CP_ANOVA_ALPHA; out.grand = cpRound_(grand, 1); out.mse = cpRound_(mse, 1);
  const sample = a => { if (a.length <= 120) return a.map(v => cpRound_(v, 1)); const o = []; for (let i = 0; i < 120; i++) o.push(cpRound_(a[Math.floor(i * a.length / 120)], 1)); return o; };   // échantillon pour le nuage de points
  out.groups = groups.map(x => ({ gamme: x.gamme, n: x.n, mean: cpRound_(x.mean, 1), sd: cpRound_(x.sd, 1), lo: cpRound_(x.lo, 1), hi: cpRound_(x.hi, 1), pts: sample(byType[x.gamme]) }));
  out.msb = cpRound_(ssb / dfB, 1); out.ssb = cpRound_(ssb, 0); out.ssw = cpRound_(ssw, 0);
  out.pairs = pairs.map(x => ({ a: x.a, b: x.b, diff: x.diff, p: x.p, significant: x.significant }));
  out.varRatio = sds.length > 1 ? cpRound_(Math.max.apply(null, sds) / Math.min.apply(null, sds), 2) : 1;
  const sig = pairs.filter(x => x.significant);
  out.conclusion = out.significant
    ? 'Différence significative entre les types de gammes (p ' + (pv < 0.001 ? '< 0,001' : '= ' + pv.toFixed(3).replace('.', ',')) + ').' + (sig.length ? ' Paires distinctes : ' + sig.map(x => x.a + ' ≠ ' + x.b).join(', ') + '.' : '')
    : 'Pas de différence significative entre les types de gammes (p = ' + pv.toFixed(3).replace('.', ',') + ') : les gammes se comportent de façon comparable.';
  return out;
}

// ---------------------------------------------------------------------
//  Calcul global (utilisé par la feuille ET par la web app)
// ---------------------------------------------------------------------
function cpCompute_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const rules = cpReadRules_(ss);
  const tr = cpReadTeam_(ss);
  const team = tr.team;
  const today = new Date();
  const demo = rules.params.demo || (!rules.exists && !ss.getSheetByName('DashBoard'));
  const all = demo ? cpDemoItems_(team, today) : cpLoadItems_(ss);
  const from = new Date(today.getTime() - rules.params.window * 7 * 86400000);
  const to = new Date(today.getTime() + 86400000);
  const win = all.filter(it => it.date >= from && it.date <= to);
  const key = s => String(s).trim().toLowerCase();

  const counts = {};
  win.forEach(it => { counts[it.type] = (counts[it.type] || 0) + 1; });
  const gammes = Object.keys(counts).sort((a, b) => counts[b] - counts[a]);

  const members = team.map(m => {
    const mine = win.filter(it => key(it.exec) === key(m.name));
    const stats = cpMemberStats_(mine);
    const weeks = cpWeeklyRft_(mine, today);
    const ev = cpEvaluateMember_(m, stats, rules, weeks);
    const newProp = cpProposalText_(ev.proposal);
    let decision = m.decision;
    if (newProp !== m.proposal) decision = newProp === '—' ? '—' : 'En attente';
    if (ev.proposal.type === 'down') decision = 'Automatique';
    else if (decision === 'Automatique') decision = '—';
    const perGamme = {};
    gammes.forEach(g => {
      const sub = mine.filter(it => it.type === g);
      if (sub.length) { const s = cpMemberStats_(sub); perGamme[g] = { n: s.n, rftPct: s.rftPct, effPct: s.effPct }; }
    });
    const lv = rules.levels.filter(l => l.level === ev.effLevel)[0] || { name: '', rights: '', tasks: '', gammes: '' };
    return {
      name: m.name, team: m.team, level: m.level, levelName: lv.name, rights: lv.rights, since: m.since, row: m.row,
      stats: stats, status: ev.status, gap: ev.gap, effLevel: ev.effLevel, downgraded: ev.downgraded, restored: ev.restored, counter: ev.counter,
      weeks: weeks.slice(-6), assessScore: m.assessScore, assessDate: m.assessDate,
      proposal: newProp, proposalType: ev.proposal.type, proposalTo: ev.proposal.to, decision: decision, comment: m.comment, perGamme: perGamme
    };
  });

  const ccFrom = new Date(today.getTime() - CP_CC_WEEKS * 7 * 86400000);
  const ccItems = all.filter(it => it.date >= ccFrom && it.date <= to);
  const ccGammes = {};
  ccItems.forEach(it => { ccGammes[it.type] = true; });
  const control = Object.keys(ccGammes).sort().map(g => cpControlChart_(g, ccItems.filter(it => it.type === g), rules));

  return {
    demo: demo, setupDone: rules.exists && tr.exists, generatedAt: new Date().toISOString(),
    window: rules.params.window, params: rules.params, levels: rules.levels, thresholds: rules.thr, legacyRules: rules.legacy,
    gammes: gammes, members: members, control: control, anova: cpAnova_(ccItems, rules),
    pending: members.filter(m => m.proposalType === 'review' && m.decision === 'En attente').length
  };
}

function getCompetencyData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const lock = LockService.getScriptLock();
  let d = null;
  if (lock.tryLock(10000)) {
    try {
      const added = cpSyncTeam_(ss);
      d = cpCompute_();
      cpHistDetect_(ss, d);
    } catch (e) {} finally { lock.releaseLock(); }
  }
  if (!d) d = cpCompute_();
  d.history = d.demo ? cpDemoHistory_(d.members) : cpHistRead_(ss);
  return d;
}

// ---------------------------------------------------------------------
//  Historique des niveaux (onglet « Historique Niveaux ») : UNE LIGNE PAR CHANGEMENT DE NIVEAU
//  Colonnes : Date | Membre | Équipe | Ancien niveau | Nouveau niveau | Sens | Motif | Par | Commentaire
//  Niveau suivi = niveau effectif (niveau officiel, ou niveau rétrogradé tant que la règle RFT s'applique).
//  Sens  : 'Montée' | 'Descente'
//  Motif : 'Évaluation' (décision du responsable) | 'Règle RFT' (automatique) | 'Modification manuelle' (onglet Niveaux Équipe)
//  (valeurs lues par la web app : ne pas les renommer sans mettre à jour CP_HIST_REASON dans DashboardIndex.html)
//  Le dernier niveau connu de chaque membre est mémorisé dans les propriétés du script (clé CP_HIST_STATE_KEY) :
//  un membre vu pour la première fois n'ajoute aucune ligne.
// ---------------------------------------------------------------------
const CP_HIST_HEAD = ['Date', 'Membre', 'Équipe', 'Ancien niveau', 'Nouveau niveau', 'Sens', 'Motif', 'Par', 'Commentaire'];
const CP_HIST_STATE_KEY = 'cp.levelState.v1';

function cpHistSheet_(ss, create) {
  let sh = ss.getSheetByName(CP_SHEETS.hist);
  if (sh) {
    // Ancien format (10 colonnes, avec « Événement ») : conversion en une ligne par changement
    if (String(sh.getRange(3, 4).getValue()).trim() === 'Événement') cpHistMigrate_(sh);
    return sh;
  }
  if (!create) return null;
  sh = ss.insertSheet(CP_SHEETS.hist);
  cpHistFormat_(sh);
  return sh;
}

function cpHistFormat_(sh) {
  cpTitle_(sh, 'Historique Niveaux — une ligne à chaque changement de niveau', 'Journal écrit par script : décisions de la web app, rétrogradations / rétablissements de la règle RFT, modifications faites dans « ' + CP_SHEETS.team + ' ». Ne pas modifier les lignes existantes.');
  sh.getRange(3, 1, 1, CP_HIST_HEAD.length).setValues([CP_HIST_HEAD]);
  cpHeader_(sh.getRange(3, 1, 1, CP_HIST_HEAD.length));
  sh.setFrozenRows(3);
  sh.setColumnWidths(1, 1, 130); sh.setColumnWidths(2, 1, 200); sh.setColumnWidths(3, 1, 70); sh.setColumnWidths(4, 2, 110);
  sh.setColumnWidths(6, 1, 90); sh.setColumnWidths(7, 1, 170); sh.setColumnWidths(8, 1, 180); sh.setColumnWidths(9, 1, 420);
}

function cpHistMigrate_(sh) {
  const last = sh.getLastRow();
  const old = last >= 4 ? sh.getRange(4, 1, last - 3, 10).getValues() : [];
  const motif = { 'Montée (évaluation)': 'Évaluation', 'Descente (évaluation)': 'Évaluation', 'Rétrogradation auto (RFT)': 'Règle RFT',
                  'Niveau rétabli (RFT)': 'Règle RFT', 'Modification manuelle': 'Modification manuelle' };
  const state = cpHistState_();
  const key = s => String(s).trim().toLowerCase();
  const num = v => { const n = parseInt(v, 10); return isNaN(n) ? null : n; };
  const rows = [];
  old.forEach(r => {
    if (String(r[1]).trim() === '') return;
    if (num(r[6]) !== null) state[key(r[1])] = { off: num(r[6]), eff: num(r[7]) };
    const from = num(r[4]), to = num(r[5]);
    if (!motif[r[3]] || from === null || to === null || from === to) return;   // « Niveau initial » et « Maintien » ne sont pas des changements
    rows.push([r[0], r[1], r[2], from, to, to > from ? 'Montée' : 'Descente', motif[r[3]], r[8], r[9]]);
  });
  cpHistSaveState_(state);
  sh.clear();
  cpHistFormat_(sh);
  if (rows.length) {
    sh.getRange(4, 1, rows.length, CP_HIST_HEAD.length).setValues(rows);
    cpHistStyle_(sh, 4, rows.map(r => r[5]));
  }
}

function cpHistStyle_(sh, r0, dirs) {
  sh.getRange(r0, 1, dirs.length, 1).setNumberFormat('dd/mm/yyyy HH:mm');
  sh.getRange(r0, 4, dirs.length, 3).setHorizontalAlignment('center');
  sh.getRange(r0, 1, dirs.length, CP_HIST_HEAD.length).setBackgrounds(dirs.map(d => Array(CP_HIST_HEAD.length).fill(d === 'Montée' ? '#e6f6ec' : '#fde7e7')));
}

function cpHistState_() {
  try { return JSON.parse(PropertiesService.getScriptProperties().getProperty(CP_HIST_STATE_KEY) || '{}'); } catch (e) { return {}; }
}
function cpHistSaveState_(state) {
  PropertiesService.getScriptProperties().setProperty(CP_HIST_STATE_KEY, JSON.stringify(state));
}

function cpHistRead_(ss) {
  const sh = cpHistSheet_(ss, false);
  if (!sh || sh.getLastRow() < 4) return [];
  const tz = ss.getSpreadsheetTimeZone();
  const lv = v => { const n = parseInt(v, 10); return isNaN(n) ? null : n; };
  return sh.getRange(4, 1, sh.getLastRow() - 3, CP_HIST_HEAD.length).getValues()
    .filter(r => String(r[1]).trim() !== '')
    .map(r => ({
      date: r[0] instanceof Date ? Utilities.formatDate(r[0], tz, "yyyy-MM-dd'T'HH:mm") : String(r[0] || ''),
      name: String(r[1]).trim(), team: String(r[2] || ''), from: lv(r[3]), to: lv(r[4]),
      dir: String(r[5] || ''), reason: String(r[6] || ''), by: String(r[7] || ''), comment: String(r[8] || '')
    }));
}

function cpHistAppend_(ss, entries) {
  if (!entries.length) return;
  const sh = cpHistSheet_(ss, true);
  const r0 = Math.max(4, sh.getLastRow() + 1);
  const dir = e => e.to > e.from ? 'Montée' : 'Descente';
  sh.getRange(r0, 1, entries.length, CP_HIST_HEAD.length).setValues(entries.map(e =>
    [e.date || new Date(), e.name, e.team || '', e.from, e.to, dir(e), e.reason, e.by || '', e.comment || '']));
  cpHistStyle_(sh, r0, entries.map(dir));
}

function cpHistUser_() {
  try { return Session.getActiveUser().getEmail() || ''; } catch (e) { return ''; }
}

// Compare le niveau effectif de chaque membre au dernier niveau mémorisé ; écrit une ligne s'il a changé.
// À appeler sous verrou, après cpCompute_(). Ne fait rien en mode démo ni si « Niveaux Équipe » n'existe pas.
// decided (facultatif) : { name, by, comment } pour attribuer le changement à une décision du responsable.
function cpHistDetect_(ss, d, decided) {
  if (d.demo || !ss.getSheetByName(CP_SHEETS.team)) return [];
  cpHistSheet_(ss, false);   // migre l'ancien format si besoin (initialise aussi l'état mémorisé)
  const key = s => String(s).trim().toLowerCase();
  const state = cpHistState_(), now = new Date(), out = [];
  d.members.forEach(m => {
    const k = key(m.name), p = state[k];
    state[k] = { off: m.level, eff: m.effLevel };
    if (!p || p.eff === m.effLevel) return;   // premier passage ou niveau inchangé : pas de ligne
    let reason, by, comment;
    if (decided && key(decided.name) === k) {
      reason = 'Évaluation'; by = decided.by; comment = decided.comment;
    } else if (p.off !== m.level) {
      reason = 'Modification manuelle'; by = 'Onglet ' + CP_SHEETS.team;
      comment = 'Niveau officiel modifié directement dans l\'onglet « ' + CP_SHEETS.team + ' » (N' + p.off + ' → N' + m.level + ')';
    } else {
      reason = 'Règle RFT'; by = 'Automatique';
      comment = m.effLevel < p.eff ? (m.gap || 'RFT sous le seuil') : 'RFT de nouveau au-dessus du seuil : niveau rétabli';
    }
    out.push({ date: now, name: m.name, team: m.team, from: p.eff, to: m.effLevel, reason: reason, by: by, comment: comment });
  });
  cpHistAppend_(ss, out);
  cpHistSaveState_(state);
  return out;
}

// Historique fictif (mode démo), même forme que cpHistRead_
function cpDemoHistory_(members) {
  const day = 86400000, now = Date.now(), out = [];
  const iso = t => cpIso_(new Date(t)) + 'T09:00';
  members.forEach((m, i) => {
    const e = (t, from, to, reason, by, comment) => out.push({ date: iso(t), name: m.name, team: m.team, from: from, to: to, dir: to > from ? 'Montée' : 'Descente', reason: reason, by: by, comment: comment });
    if (i % 3 === 0 && m.level > 1) e(now - (40 - i) * day, m.level - 1, m.level, 'Évaluation', 'Manager', 'Évaluation 93 % : monter');
    if (i % 4 === 1 && m.level > 1 && !m.downgraded) {
      e(now - (55 - i) * day, m.level, m.level - 1, 'Règle RFT', 'Automatique', 'RFT < 97 % sur 2 semaines consécutives');
      e(now - (30 - i) * day, m.level - 1, m.level, 'Règle RFT', 'Automatique', 'RFT de nouveau au-dessus du seuil : niveau rétabli');
    }
    if (m.downgraded) e(now - 9 * day, m.level, m.effLevel, 'Règle RFT', 'Automatique', m.gap || '');
  });
  return out.sort((a, b) => a.date < b.date ? -1 : 1);
}

// Ajoute dans « Niveaux Équipe » chaque nom de la colonne Execution (DashBoard) qui n'y figure pas encore.
// Nouveau membre : niveau 1, équipe vide, commentaire « à vérifier ». Les lignes existantes ne sont jamais modifiées.
// À appeler sous verrou (LockService). Renvoie la liste des noms ajoutés.
function cpSyncTeam_(ss) {
  const st = ss.getSheetByName(CP_SHEETS.team);
  if (!st) return [];
  const key = s => String(s).trim().toLowerCase();
  const known = {};
  cpReadTeam_(ss).team.forEach(m => { known[key(m.name)] = true; });
  const missing = cpDashboardNames_(ss).filter(n => !known[key(n)]);
  if (!missing.length) return [];
  const tz = ss.getSpreadsheetTimeZone();
  const today = new Date();
  const note = 'Ajouté automatiquement le ' + Utilities.formatDate(today, tz, 'dd/MM/yyyy') + ' : vérifier équipe et niveau';
  let r0 = 4;
  const lastRow = st.getLastRow();
  if (lastRow >= 4) {
    const names = st.getRange(4, 1, lastRow - 3, 1).getValues();
    for (let i = names.length - 1; i >= 0; i--) if (String(names[i][0]).trim() !== '') { r0 = 4 + i + 1; break; }
  }
  const rows = missing.map(n => [n, '', 1, '', '', today, '—', '—', note, '', '', '']);
  st.getRange(r0, 1, rows.length, 12).setValues(rows);
  const rules = "'" + CP_SHEETS.rules + "'!";
  st.getRange(r0, 4, rows.length, 2).setFormulas(missing.map((n, i) => {
    const r = r0 + i;
    return ["=IFERROR(INDEX(" + rules + "$B$5:$B$8,MATCH(C" + r + "," + rules + "$A$5:$A$8,0)),\"\")",
            "=IFERROR(INDEX(" + rules + "$C$5:$C$8,MATCH(C" + r + "," + rules + "$A$5:$A$8,0)),\"\")"];
  }));
  st.getRange(r0, 6, rows.length, 1).setNumberFormat('dd/mm/yyyy');
  st.getRange(r0, 9, rows.length, 1).setBackground('#fff3d1');
  return missing;
}

// ---------------------------------------------------------------------
//  Création des 3 onglets (données fictives)
// ---------------------------------------------------------------------
function cpHeader_(range) {
  range.setBackground('#1c5cab').setFontColor('#ffffff').setFontWeight('bold').setVerticalAlignment('middle').setWrap(true);
}
function cpTitle_(sh, text, sub) {
  sh.getRange(1, 1).setValue(text).setFontSize(16).setFontWeight('bold').setFontColor('#0f172a');
  if (sub !== undefined) sh.getRange(2, 1).setValue(sub).setFontColor('#64748b').setFontStyle('italic');
}
function cpSection_(sh, row, text, width) {
  sh.getRange(row, 1, 1, width).setBackground('#e8f1fc').setFontColor('#1c5cab').setFontWeight('bold');
  sh.getRange(row, 1).setValue(text);
}

function cpBuildRulesSheet_(sh, params) {
  sh.clear();
  cpTitle_(sh, 'Seuils & Règles — niveaux de compétence', 'Règles officielles (niveaux 1-4, RFT ≥ 97 %). Les cellules bleu clair sont modifiables ; la web app lit cet onglet.');
  cpSection_(sh, 3, '1. Définition des niveaux (1 = Beginner, 4 = TFP)', 8);
  sh.getRange(4, 1, 1, 5).setValues([['Niveau', 'Intitulé', 'Auto-livraison (sans CC) · Cross-check', 'Exécution', 'Types de routings exécutables']]);
  cpHeader_(sh.getRange(4, 1, 1, 5));
  sh.getRange(CP_R.lvlRow, 1, 4, 5).setValues(CP_DEFAULT_LEVELS);
  cpSection_(sh, 10, '2. Règle de performance obligatoire (RFT) et évaluation de montée', 8);
  sh.getRange(11, 1, 1, 5).setValues([['Niveau', 'RFT min. % (pour conserver auto-livraison et cross-check)', 'Semaines consécutives sous le seuil → descente (-1)', 'Semaines consécutives ≥ seuil → niveau rétabli', 'Score de référence de l\'évaluation % (indicatif : le responsable décide)']]);
  cpHeader_(sh.getRange(11, 1, 1, 5));
  sh.getRange(CP_R.thrRow, 1, 4, 5).setValues(CP_DEFAULT_THR);
  cpSection_(sh, 17, '3. Paramètres généraux', 8);
  sh.getRange(CP_R.parRow, 1, CP_R.nPar, 3).setValues(params);
  sh.getRange(CP_R.lvlRow, 2, 4, 4).setBackground('#eef5fd').setWrap(true).setVerticalAlignment('top');
  sh.getRange(CP_R.thrRow, 2, 4, 4).setBackground('#eef5fd').setHorizontalAlignment('center');
  sh.getRange(CP_R.parRow, 2, CP_R.nPar, 1).setBackground('#eef5fd');
  sh.getRange(CP_R.parRow + 3, 2).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['OUI', 'NON'], true).build());
  sh.getRange(CP_R.parRow + 7, 2).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['OUI', 'NON'], true).build());
  sh.getRange(27, 1).setValue('Règles d\'évaluation').setFontWeight('bold');
  sh.getRange(28, 1).setValue('• Descente : RFT hebdomadaire < seuil pendant N semaines consécutives → baisse immédiate d\'un niveau (appliquée automatiquement).   • Rétablissement : RFT ≥ seuil pendant M semaines consécutives → niveau d\'origine rétabli.   • Seules les semaines complètes (lundi-dimanche) comptent ; une semaine sans livrable est ignorée.');
  sh.getRange(29, 1).setValue('• Évaluation : saisir le score dans « Niveaux Équipe » (colonne Score évaluation) ; le responsable décide s\'il est suffisant pour monter, descendre ou maintenir le niveau (seuil indicatif : 90 %).   • Cartes de contrôle par gamme : ratio temps réel ÷ target (%) ; limites = moyenne ± k σ ; anomalie = point hors limites ou série de N points du même côté.');
  sh.getRange(28, 1, 2, 1).setWrap(false).setFontColor('#475569');
  sh.setColumnWidths(1, 1, 210); sh.setColumnWidths(2, 1, 220); sh.setColumnWidths(3, 1, 330); sh.setColumnWidths(4, 1, 330); sh.setColumnWidths(5, 4, 200);
  sh.setRowHeight(11, 64);
  sh.setFrozenRows(2);
}

// Migration : réécrit « Seuils & Règles » (conserve les paramètres) et ajoute les colonnes d'évaluation dans « Niveaux Équipe »
function cpApplyOfficialRules_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let params = CP_DEFAULT_PARAMS.map(r => r.slice());
  let sh = ss.getSheetByName(CP_SHEETS.rules);
  if (sh) {
    const c = sh.getRange(CP_R.parRow, 1, CP_R.nPar, 3).getValues();
    c.forEach((r, i) => { if (r[1] !== '' && i !== 0) params[i][1] = r[1]; });      // la fenêtre repasse à 12 semaines
  } else sh = ss.insertSheet(CP_SHEETS.rules);
  cpBuildRulesSheet_(sh, params);
  const st = ss.getSheetByName(CP_SHEETS.team);
  if (st) {
    if (st.getMaxColumns() < 12) st.insertColumnsAfter(st.getMaxColumns(), 12 - st.getMaxColumns());
    st.getRange(3, 11, 1, 2).setValues([['Score évaluation (%)', 'Date évaluation']]);
    cpHeader_(st.getRange(3, 11, 1, 2));
    st.getRange(4, 11, 60, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireNumberBetween(0, 100).setAllowInvalid(false).build()).setBackground('#fff8e6').setHorizontalAlignment('center');
    st.getRange(4, 12, 60, 1).setNumberFormat('dd/mm/yyyy').setBackground('#fff8e6');
    st.setColumnWidths(11, 1, 140); st.setColumnWidths(12, 1, 130);
    st.getRange(1, 1).setValue('Niveaux Équipe — membres et niveaux de compétence');
    st.getRange(2, 1).setValue('Source de vérité des niveaux (1 à 4). « Niveau » = niveau officiel ; une rétrogradation RFT s\'applique automatiquement (voir Suivi Progression). Saisir le score d\'une évaluation en colonne K : le responsable décide ensuite (monter, descendre ou maintenir).');
  }
  const r = refreshCompetencyTabs();
  return 'Règles officielles appliquées.\n' + r.members + ' membre(s) recalculé(s).\nPensez à vérifier le niveau officiel de chaque membre dans « Niveaux Équipe ».';
}

function setupCompetencyTabs() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const created = [];

  // ---- Seuils & Règles ----
  let sh = ss.getSheetByName(CP_SHEETS.rules);
  if (!sh) {
    sh = ss.insertSheet(CP_SHEETS.rules);
    cpBuildRulesSheet_(sh, CP_DEFAULT_PARAMS);
    created.push(CP_SHEETS.rules);
  }

  // ---- Niveaux Équipe ----
  let st = ss.getSheetByName(CP_SHEETS.team);
  if (!st) {
    st = ss.insertSheet(CP_SHEETS.team);
    cpTitle_(st, 'Niveaux Équipe — membres et niveaux de compétence', 'Source de vérité des niveaux (1 à 4). « Proposition » et « Dernière évaluation » sont mises à jour par Suivi Progression ; « Décision » est à renseigner par Mouad.');
    st.getRange(3, 1, 1, 12).setValues([['Membre', 'Équipe', 'Niveau (1-4)', 'Intitulé', 'Droits', 'Niveau depuis le', 'Proposition', 'Décision', 'Commentaire', 'Dernière évaluation', 'Score évaluation (%)', 'Date évaluation']]);
    cpHeader_(st.getRange(3, 1, 1, 12));
    const team = cpDefaultTeam_(ss);
    const rows = team.map((m, i) => [m.name, m.team, m.level, '', '', cpParseDate_(m.since), '—', '—', '', '', '', '']);
    st.getRange(4, 1, rows.length, 12).setValues(rows);
    const lr = rows.length;
    for (let i = 0; i < lr; i++) {
      const r = 4 + i;
      st.getRange(r, 4).setFormula("=IFERROR(INDEX('" + CP_SHEETS.rules + "'!$B$5:$B$8,MATCH(C" + r + ",'" + CP_SHEETS.rules + "'!$A$5:$A$8,0)),\"\")");
      st.getRange(r, 5).setFormula("=IFERROR(INDEX('" + CP_SHEETS.rules + "'!$C$5:$C$8,MATCH(C" + r + ",'" + CP_SHEETS.rules + "'!$A$5:$A$8,0)),\"\")");
    }
    st.getRange(4, 3, 60, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireNumberBetween(1, 4).setAllowInvalid(false).build());
    st.getRange(4, 2, 60, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['FO', 'BO'], true).build());
    st.getRange(4, 8, 60, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['En attente', 'Automatique', '—'], true).build());
    st.getRange(4, 6, 60, 1).setNumberFormat('dd/mm/yyyy');
    st.getRange(4, 10, 60, 1).setNumberFormat('dd/mm/yyyy');
    st.getRange(4, 3, 60, 1).setHorizontalAlignment('center').setFontWeight('bold');
    st.getRange(4, 8, 60, 1).setBackground('#fff8e6');
    st.getRange(4, 9, 60, 1).setBackground('#fff8e6');
    st.setColumnWidths(1, 1, 200); st.setColumnWidths(2, 1, 70); st.setColumnWidths(3, 1, 90); st.setColumnWidths(4, 1, 110);
    st.setColumnWidths(5, 1, 420); st.setColumnWidths(6, 1, 110); st.setColumnWidths(7, 1, 130); st.setColumnWidths(8, 1, 110); st.setColumnWidths(9, 1, 300); st.setColumnWidths(10, 1, 130);
    st.setFrozenRows(3);
    created.push(CP_SHEETS.team);
  }

  // ---- Suivi Progression ----
  let sp = ss.getSheetByName(CP_SHEETS.prog);
  if (!sp) { sp = ss.insertSheet(CP_SHEETS.prog); created.push(CP_SHEETS.prog); }

  const r = refreshCompetencyTabs();
  return (created.length ? 'Onglets créés : ' + created.join(', ') + '.' : 'Les 3 onglets existent déjà (non modifiés).') + '\n' + r.members + ' membre(s) évalué(s).\nMode démo : ' + (r.demo ? 'OUI (données fictives)' : 'NON') + '.';
}

// ---------------------------------------------------------------------
//  Écriture de « Suivi Progression » + mise à jour de « Niveaux Équipe »
// ---------------------------------------------------------------------
const CP_STATUS_LABEL = { promotion: 'Évaluation à décider', risque: 'Vigilance : RFT sous le seuil', retrograde: 'Rétrogradé (−1)', stable: 'OK', donnees: 'Données insuffisantes' };
const CP_STATUS_COLOR = { promotion: '#e6f6e6', risque: '#fff3d1', retrograde: '#fde7e7', stable: '#eef5fd', donnees: '#f1f5f9' };

function refreshCompetencyTabs() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const added = cpSyncTeam_(ss);
    const d = cpCompute_();
    d.added = added;
    cpHistDetect_(ss, d);
    let sp = ss.getSheetByName(CP_SHEETS.prog);
    if (!sp) sp = ss.insertSheet(CP_SHEETS.prog);
    sp.clear();
    const stamp = Utilities.formatDate(new Date(), ss.getSpreadsheetTimeZone(), 'dd/MM/yyyy HH:mm');
    cpTitle_(sp, 'Suivi Progression — RFT hebdomadaire vs seuil', 'Actualisé le ' + stamp + ' · fenêtre : ' + d.window + ' semaines · ' + (d.demo ? 'MODE DÉMO (données fictives)' : 'données réelles (onglet DashBoard)') + ' · valeurs écrites par script (menu Compétences ▸ Actualiser)');

    // Bloc 1 : membres
    cpSection_(sp, 3, '1. RFT hebdomadaire et niveau effectif de chaque membre (règle : RFT ≥ seuil, descente après N semaines en dessous)', 13);
    sp.getRange(4, 1, 1, 13).setValues([['Membre', 'Équipe', 'Niveau', 'Niveau effectif', 'Volume', 'RFT % (fenêtre)', 'OTD %', 'Efficacité %', 'Rework moy. (h)', 'RFT par semaine (dernières semaines)', 'Compteur', 'Statut', 'Détail']]);
    cpHeader_(sp.getRange(4, 1, 1, 13));
    const rows = d.members.map(m => [m.name, m.team, m.level, m.effLevel, m.stats.n, m.stats.rftPct, m.stats.otdPct, m.stats.effPct, m.stats.reworkAvg,
      m.weeks.length ? m.weeks.map(w => w.label + ' ' + w.rft + '%').join(' · ') : '—', m.counter, CP_STATUS_LABEL[m.status], m.gap]);
    if (rows.length) {
      sp.getRange(5, 1, rows.length, 13).setValues(rows);
      sp.getRange(5, 6, rows.length, 3).setNumberFormat('0.0"%"');
      sp.getRange(5, 3, rows.length, 9).setHorizontalAlignment('center');
      d.members.forEach((m, i) => {
        const thr = d.thresholds[m.level] || { rft: 97 };
        sp.getRange(5 + i, 12).setBackground(CP_STATUS_COLOR[m.status]).setFontWeight('bold');
        if (m.stats.n > 0) sp.getRange(5 + i, 6).setFontColor(m.stats.rftPct >= thr.rft ? '#0a7a0a' : '#b42323');
        if (m.downgraded) sp.getRange(5 + i, 4).setFontColor('#b42323').setFontWeight('bold');
      });
    }
    let row = 5 + rows.length + 1;

    // Bloc 2 : matrice membre × gamme
    cpSection_(sp, row, '2. Statistiques par personne et par gamme (volume · RFT %) sur la fenêtre', Math.max(12, d.gammes.length + 1));
    row++;
    const head = ['Membre'].concat(d.gammes);
    sp.getRange(row, 1, 1, head.length).setValues([head]);
    cpHeader_(sp.getRange(row, 1, 1, head.length));
    row++;
    const mrows = d.members.map(m => [m.name].concat(d.gammes.map(g => m.perGamme[g] ? m.perGamme[g].n + ' · ' + m.perGamme[g].rftPct + '%' : '—')));
    if (mrows.length && d.gammes.length) { sp.getRange(row, 1, mrows.length, head.length).setValues(mrows); sp.getRange(row, 2, mrows.length, d.gammes.length).setHorizontalAlignment('center'); }
    row += mrows.length + 1;

    // Bloc 3 : cartes de contrôle
    cpSection_(sp, row, '3. Cartes de contrôle par gamme — ratio temps réel ÷ target (%), ' + CP_CC_WEEKS + ' dernières semaines', 12);
    row++;
    sp.getRange(row, 1, 1, 9).setValues([['Gamme', 'Points', 'Moyenne %', 'Écart-type', 'Limite basse', 'Limite haute', 'Hors limites', 'Statut', 'Anomalies']]);
    cpHeader_(sp.getRange(row, 1, 1, 9));
    row++;
    const crow = d.control.map(c => [c.gamme, c.n, c.n >= d.params.minPts ? c.mean : '—', c.n >= d.params.minPts ? c.sd : '—', c.n >= d.params.minPts ? c.lcl : '—', c.n >= d.params.minPts ? c.ucl : '—',
      c.outCount, c.status === 'ok' ? 'Sous contrôle' : (c.status === 'hors' ? 'Hors contrôle' : 'Données insuffisantes'), c.reasons.join(' ; ') || '—']);
    if (crow.length) {
      sp.getRange(row, 1, crow.length, 9).setValues(crow);
      sp.getRange(row, 2, crow.length, 7).setHorizontalAlignment('center');
      d.control.forEach((c, i) => sp.getRange(row + i, 8).setFontWeight('bold').setBackground(c.status === 'ok' ? '#e6f6e6' : (c.status === 'hors' ? '#fde7e7' : '#f1f5f9')));
    }
    row += crow.length + 1;

    // Bloc 4 : ANOVA entre types de gammes
    const an = d.anova;
    cpSection_(sp, row, '4. Analyse ANOVA sur les types (groupes) de gammes — ratio temps réel ÷ target (%)', 12);
    row++;
    sp.getRange(row, 1).setValue(an.conclusion).setFontWeight('bold').setFontColor(an.ok && an.significant ? '#b42323' : '#334155');
    row++;
    if (an.ok) {
      sp.getRange(row, 1, 1, 6).setValues([['Groupes (k)', 'Observations (N)', 'F', 'p-value', 'η² (effet)', 'Moyenne générale %']]);
      cpHeader_(sp.getRange(row, 1, 1, 6)); row++;
      sp.getRange(row, 1, 1, 6).setValues([[an.k, an.N, an.F, an.p < 0.001 ? '< 0,001' : cpRound_(an.p, 3), an.eta2, an.grand]]).setHorizontalAlignment('center'); row += 2;
      sp.getRange(row, 1, 1, 6).setValues([['Type de gamme', 'Points', 'Moyenne %', 'Écart-type', 'IC 95% bas', 'IC 95% haut']]);
      cpHeader_(sp.getRange(row, 1, 1, 6)); row++;
      const grows = an.groups.map(g => [g.gamme, g.n, g.mean, g.sd, g.lo, g.hi]);
      sp.getRange(row, 1, grows.length, 6).setValues(grows); sp.getRange(row, 2, grows.length, 5).setHorizontalAlignment('center'); row += grows.length + 1;
      sp.getRange(row, 1, 1, 4).setValues([['Paire', 'Écart de moyennes (pts)', 'p ajustée (Bonferroni)', 'Verdict']]);
      cpHeader_(sp.getRange(row, 1, 1, 4)); row++;
      const prow = an.pairs.map(x => [x.a + ' vs ' + x.b, x.diff, x.p < 0.001 ? '< 0,001' : cpRound_(x.p, 3), x.significant ? 'Différent' : 'Comparable']);
      sp.getRange(row, 1, prow.length, 4).setValues(prow); sp.getRange(row, 2, prow.length, 3).setHorizontalAlignment('center');
      an.pairs.forEach((x, i) => sp.getRange(row + i, 4).setFontWeight('bold').setBackground(x.significant ? '#fde7e7' : '#e6f6e6'));
    }
    sp.setColumnWidths(1, 1, 200); sp.setColumnWidths(2, 9, 110); sp.setColumnWidths(10, 1, 300); sp.setColumnWidths(11, 1, 150); sp.setColumnWidths(12, 1, 200); sp.setColumnWidths(13, 1, 420);
    sp.setFrozenRows(2);

    // Mise à jour de « Niveaux Équipe »
    const st = ss.getSheetByName(CP_SHEETS.team);
    if (st) {
      const today = new Date();
      d.members.forEach(m => {
        if (!m.row) return;
        st.getRange(m.row, 7, 1, 2).setValues([[m.proposal, m.decision]]);
        st.getRange(m.row, 10).setValue(today);
        st.getRange(m.row, 7).setBackground(m.proposalType === 'review' ? '#fff3d1' : (m.proposalType === 'down' ? '#fde7e7' : null));
      });
    }
    return { members: d.members.length, pending: d.pending, demo: d.demo, added: d.added || [] };
  } finally {
    lock.releaseLock();
  }
}

// ---------------------------------------------------------------------
//  Notification & décision (web app + menu)
// ---------------------------------------------------------------------
function notifyResponsible() {
  const d = cpCompute_();
  const ups = d.members.filter(m => m.proposalType === 'review' && m.decision === 'En attente');
  const downs = d.members.filter(m => m.downgraded);
  if (!ups.length && !downs.length) return { sent: false, count: 0, message: 'Rien à signaler : aucune évaluation à décider, aucune rétrogradation en cours.' };
  const parts = [];
  if (ups.length) parts.push(ups.length + ' évaluation(s) à décider (monter, descendre ou maintenir) :\n' + ups.map(m => '• ' + m.name + ' (N' + m.level + ') — ' + m.gap).join('\n'));
  if (downs.length) parts.push(downs.length + ' rétrogradation(s) automatique(s) en cours (RFT sous le seuil) :\n' + downs.map(m => '• ' + m.name + ' (N' + m.level + ' → N' + m.effLevel + ') — ' + m.counter + ' · ' + m.gap).join('\n'));
  const body = 'Bonjour ' + d.params.resp + ',\n\n' + parts.join('\n\n') +
    '\n\nLes décisions se prennent dans la web app (Compétences ▸ Équipe & Niveaux) ou en modifiant le niveau dans l\'onglet « Niveaux Équipe ». Les rétrogradations RFT sont appliquées automatiquement et levées après ' + ((d.thresholds[2] || {}).weeksUp || 2) + ' semaines consécutives au-dessus du seuil.';
  const subject = 'Compétences — ' + ups.length + ' évaluation(s) à décider, ' + downs.length + ' rétrogradation(s) en cours';
  const count = ups.length + downs.length;
  if (!d.params.notify) {
    return { sent: false, count: count, message: 'Notifications désactivées (Seuils & Règles ▸ « Notifications email actives » = NON). Simulation : ' + ups.length + ' évaluation(s) et ' + downs.length + ' rétrogradation(s) pour ' + d.params.resp + ' (' + d.params.email + ').' };
  }
  MailApp.sendEmail(d.params.email, subject, body);
  return { sent: true, count: count, message: 'Email envoyé à ' + d.params.resp + ' (' + d.params.email + ') : ' + ups.length + ' évaluation(s), ' + downs.length + ' rétrogradation(s).' };
}

function decideLevelChange(name, decision, comment) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const st = ss.getSheetByName(CP_SHEETS.team);
  if (!st) throw new Error('Onglet « ' + CP_SHEETS.team + ' » introuvable : lancez Compétences ▸ Initialiser les 3 onglets.');
  if (['Monter', 'Descendre', 'Maintenir'].indexOf(decision) === -1) throw new Error('Décision invalide.');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const d = cpCompute_();
    const m = d.members.filter(x => x.name === name)[0];
    if (!m || !m.row) throw new Error('Membre introuvable : ' + name);
    if (m.proposalType !== 'review') throw new Error('Aucune évaluation à décider pour ' + name + '.');
    const stamp = Utilities.formatDate(new Date(), ss.getSpreadsheetTimeZone(), 'dd/MM/yyyy');
    let to = m.level;
    if (decision === 'Monter') to = Math.min(4, m.level + 1);
    if (decision === 'Descendre') to = Math.max(1, m.level - 1);
    const note = (comment ? comment + ' — ' : '') + 'Évaluation ' + (m.assessScore !== null ? m.assessScore + ' %' : '') + ' : ' + decision.toLowerCase() + ' (' + stamp + ', ' + d.params.resp + ')';
    if (to !== m.level) {
      st.getRange(m.row, 3).setValue(to);
      st.getRange(m.row, 6).setValue(new Date());
    }
    st.getRange(m.row, 7, 1, 2).setValues([['—', '—']]);
    if (st.getMaxColumns() >= 12) st.getRange(m.row, 11, 1, 2).clearContent();
    st.getRange(m.row, 9).setValue((to !== m.level ? 'N' + m.level + ' → N' + to + ' · ' : 'N' + m.level + ' maintenu · ') + note);
    // Journal : d'abord l'état d'avant la décision (rattrape d'autres écarts éventuels),
    // puis l'état d'après : si le niveau a changé, la ligne est attribuée à l'évaluation (pas de ligne si « Maintenir »)
    cpHistDetect_(ss, d);
    SpreadsheetApp.flush();
    const d2 = cpCompute_();
    cpHistDetect_(ss, d2, { name: name, by: cpHistUser_() || d.params.resp, comment: note });
    d2.history = d2.demo ? cpDemoHistory_(d2.members) : cpHistRead_(ss);
    return d2;
  } finally {
    lock.releaseLock();
  }
}