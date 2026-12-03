// ==========================================
// CONFIGURATION DU FICHIER EXTERNE
// ==========================================
const RWO_LOG_URL = "https://docs.google.com/spreadsheets/d/1hvrnM1uHMAdHqb0YONetIOtl0_PWUxWJCmVs20GJO2s/edit";
// ==========================================

function doGet() {
  return HtmlService.createHtmlOutputFromFile('DashboardIndex')
      .setTitle('RWO - KPI Dashboard')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// Liste des membres (colonne Execution du DashBoard), triée
function getFilterOptions() {
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("DashBoard");
    if (!sheet) return [];
    const data = sheet.getDataRange().getValues();
    const colExec = data[0].findIndex(h => h && h.toString().trim() === "Execution");
    if (colExec === -1) return [];
    const userMap = {};
    for (let i = 1; i < data.length; i++) {
      const v = (data[i][colExec] || '').toString().trim();
      if (v !== '') userMap[v] = true;
    }
    return Object.keys(userMap).sort();
  } catch (e) {
    return [];
  }
}

function getIsoWeek(date) {
  const target = new Date(date.valueOf());
  const dayNr = (date.getDay() + 6) % 7;
  target.setDate(target.getDate() - dayNr + 3);
  const firstThursday = target.valueOf();
  target.setMonth(0, 1);
  if (target.getDay() !== 4) {
    target.setMonth(0, 1 + ((4 - target.getDay()) + 7) % 7);
  }
  return 1 + Math.ceil((firstThursday - target) / 604800000);
}

// =====================================================================
//  DONNÉES DE LA WEB APP
//  Le serveur envoie les lignes « Delivered » du DashBoard une seule fois ;
//  chaque section de la page calcule ses indicateurs avec ses propres filtres
//  (voir « DATA ENGINE » dans DashboardIndex.html).
// =====================================================================

// Colonnes envoyées pour chaque livrable (ordre = index dans chaque ligne de `rows`)
const DB_FIELDS = ['date', 'prio', 'bo', 'resp', 'exec', 'type', 'zb', 'otd', 'rft', 'rfti',
                   'tgtH', 'actH', 'lead', 'rework', 'ticket', 'rejReason', 'rejRca', 'rejDate',
                   'rftiReason', 'defect', 'comment', 'row'];

function getDashboardData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tz = Session.getScriptTimeZone();
  const sh = ss.getSheetByName("DashBoard");
  if (!sh) throw new Error("DashBoard tab not found.");
  const data = sh.getDataRange().getValues();
  const headers = data[0] || [];
  const col = name => headers.findIndex(h => h && h.toString().trim() === name);
  const c = {
    status: col("Status"), date: col("Delivery Date"), otd: col("OTD"), rft: col("RFT"), rfti: col("RFTi"),
    pT: col("Production Time Target (Hours)"), pA: col("Production Time (Hours)"),
    cT: col("Crosscheck Time Target (Hours)"), cA: col("Crosscheck Time (Hours)"),
    prio: col("Priority"), type: col("Type of deliverable"), lead: col("Lead Time (Hours)"), resp: col("Responsible"),
    rework: col("Rework Time (Hours)"), exec: col("Execution"), bo: col("Back Office"),
    ticket: col("Ticket Reference"), defect: col("Type of default/repair"), comment: col("Comment"),
    rejReason: col("Reject Reason"), rejRca: col("Reject RCA"), rejDate: col("Rejection Date"), rftiReason: col("RFTi False Reason"),
    zb: dbZbCol_(headers)
  };
  const txt = (r, i) => (i > -1 && r[i] !== '' && r[i] != null) ? r[i].toString().trim() : '';
  const num = (r, i) => i > -1 ? (parseFloat(r[i]) || 0) : 0;
  const bool = (r, i) => i > -1 ? (r[i] === true ? 1 : (r[i] === false ? 0 : null)) : null;
  const day = d => Utilities.formatDate(d, tz, 'yyyy-MM-dd');

  const rows = [], execAll = {};
  for (let i = 1; i < data.length; i++) {
    const r = data[i];
    const ex = txt(r, c.exec);
    if (ex) execAll[ex] = true;
    if (r[c.status] !== "Delivered") continue;
    const d = r[c.date];
    if (!(d instanceof Date)) continue;
    const t = txt(r, c.type);
    const rej = c.rejDate > -1 ? r[c.rejDate] : '';
    rows.push([
      day(d), txt(r, c.prio), c.bo > -1 ? (r[c.bo] === true ? 1 : 0) : null, txt(r, c.resp), ex, t || 'Undefined', txt(r, c.zb),
      bool(r, c.otd), bool(r, c.rft), bool(r, c.rfti),
      num(r, c.pT) + num(r, c.cT), num(r, c.pA) + num(r, c.cA), num(r, c.lead), num(r, c.rework),
      txt(r, c.ticket), txt(r, c.rejReason), txt(r, c.rejRca), rej instanceof Date ? day(rej) : txt(r, c.rejDate),
      txt(r, c.rftiReason), txt(r, c.defect), txt(r, c.comment), i + 1
    ]);
  }

  return {
    fields: DB_FIELDS,
    rows: rows,
    execAll: Object.keys(execAll).sort(),
    prices: dbReadPrices_(ss),
    capa: dbReadCapa_(ss),
    shifts: dbReadShifts_(ss, tz),
    po: dbReadPO_(ss),
    finance: dbReadFinance_(ss),
    today: day(new Date()),
    generatedAt: new Date().toISOString()
  };
}

// Colonne « ZB » : en-tête contenant « ZB », sinon colonne F
function dbZbCol_(headers) {
  const i = headers.findIndex(h => h && /\bzb\b/i.test(h.toString()));
  return i > -1 ? i : (headers.length > 5 ? 5 : -1);
}

// Prix unitaire par type de livrable (onglet Parameters)
function dbReadPrices_(ss) {
  const prices = {};
  const sh = ss.getSheetByName("Parameters");
  if (!sh) return prices;
  const pData = sh.getDataRange().getValues();
  if (pData.length < 2) return prices;
  let pColType = 0, pColMoney = 1;
  pData[0].forEach((h, c) => {
    h = (h || '').toString().toLowerCase();
    if (h.includes('livrable') || h.includes('gamme') || h.includes('type')) pColType = c;
    if (h.includes('rate') || h.includes('wu') || h.includes('prix') || h.includes('cost') || h.includes('$') || h.includes('€')) pColMoney = c;
  });
  for (let i = 1; i < pData.length; i++) {
    const g = pData[i][pColType], raw = pData[i][pColMoney];
    const p = typeof raw === 'number' ? raw : parseFloat(String(raw || '').replace(/[^0-9.-]+/g, ''));
    if (g && !isNaN(p)) prices[g.toString().trim()] = p;
  }
  return prices;
}

// Capacité hebdomadaire (onglet RWO-CAPA) : ligne 3 = mois, 4 = semaine, 6 = congés, 9 = global, 10 = réunions, 11 = opérationnel
function dbReadCapa_(ss) {
  const out = [];
  const sh = ss.getSheetByName("RWO-CAPA");
  if (!sh) return out;
  const d = sh.getDataRange().getValues();
  if (d.length < 11) return out;
  const months = d[2], weeks = d[3], vacation = d[5], global = d[8], meeting = d[9], operational = d[10];
  for (let c = 1; c < weeks.length; c++) {
    const w = parseInt(weeks[c], 10), m = parseInt(months[c], 10);
    if (isNaN(w)) continue;
    out.push({ week: w, month: isNaN(m) ? null : m, vacation: parseFloat(vacation[c]) || 0, global: parseFloat(global[c]) || 0,
               meeting: parseFloat(meeting[c]) || 0, operational: parseFloat(operational[c]) || 0 });
  }
  return out;
}
// Planning des shifts (onglet « BO Shift », localement ou dans le fichier AA_ZBZ_RWO_LOG)
// Ligne 1 = nom du shift (à partir de la colonne C), ligne 2 = début, ligne 3 = fin, ligne 4 = pauses ;
// à partir de la ligne 5 : date en colonne B, noms par shift (séparés par « - »).
// Les heures sont lues telles qu'affichées : FO en heure de Montréal, BO en heure de l'Inde (conversion dans la web app).
function dbReadShifts_(ss, tz) {
  const out = { shifts: [], days: [] };
  let sh = ss.getSheetByName("BO Shift");
  if (!sh && RWO_LOG_URL.trim() !== "") {
    try { sh = SpreadsheetApp.openByUrl(RWO_LOG_URL.trim()).getSheetByName("BO Shift"); } catch (e) {}
  }
  if (!sh) return out;
  const last = Math.min(sh.getLastRow(), 400), lastCol = sh.getLastColumn();
  if (last < 5 || lastCol < 3) return out;
  const disp = sh.getRange(1, 1, 4, lastCol).getDisplayValues();
  const vals = sh.getRange(5, 1, last - 4, lastCol).getValues();
  const shTz = sh.getParent().getSpreadsheetTimeZone() || tz;
  const cols = [];
  for (let c = 2; c < lastCol; c++) {
    const name = String(disp[0][c] || '').trim();
    if (!name) continue;
    cols.push(c);
    out.shifts.push({ name: name, start: dbParseHour_(disp[1][c]), end: dbParseHour_(disp[2][c]), breaks: String(disp[3][c] || '').trim(),
                      zone: /\bFO\b/i.test(name) ? 'montreal' : 'india' });
  }
  vals.forEach(r => {
    const d = r[1];
    if (!(d instanceof Date) || d.getFullYear() < 2000) return;   // the time grid below the schedule is ignored
    out.days.push({ date: Utilities.formatDate(d, shTz, 'yyyy-MM-dd'),
      people: cols.map(c => String(r[c] || '').split(/\s+-\s+|\n|,/).map(p => p.trim()).filter(Boolean)) });
  });
  return out;
}

// « 7:30:00 », « 13:00:00 PM », « 0:00:00 », « 12:30 AM », « 11H30 » → heures décimales
function dbParseHour_(s) {
  const m = /^\s*(\d{1,2})\s*[:hH]\s*(\d{2})?/.exec(String(s || ''));
  if (!m) return null;
  let h = parseInt(m[1], 10);
  const min = m[2] ? parseInt(m[2], 10) : 0, ap = /\b(am|pm)\b/i.exec(s);
  if (ap && h <= 12) { if (/pm/i.test(ap[1]) && h < 12) h += 12; if (/am/i.test(ap[1]) && h === 12) h = 0; }
  return (h % 24) + min / 60;
}

// Bons de commande par semestre (onglet « Pivot Table 1 ») : tableau dont l'en-tête contient
// « Deliverables | Tot PO <année> | PO S1 | PO S2 | … | Prix unitaire | Prix total ». Plusieurs tableaux (années) possibles.
function dbReadPO_(ss) {
  let sh = ss.getSheetByName("Pivot Table 1");
  if (!sh) sh = ss.getSheets().filter(s => /pivot/i.test(s.getName()))[0];
  if (!sh) return [];
  const v = sh.getDataRange().getValues(), out = [];
  const low = x => String(x == null ? '' : x).trim().toLowerCase();
  const num = x => typeof x === 'number' ? x : (parseFloat(String(x || '').replace(/[^0-9.,-]/g, '').replace(',', '.')) || 0);
  for (let r = 0; r < v.length; r++) {
    const row = v[r].map(low);
    const sCols = row.map((h, i) => /^po\s*s\d+$/.test(h) ? i : -1).filter(i => i > -1);
    if (!sCols.length) continue;
    const cName = row.findIndex(h => h.indexOf('deliverable') !== -1 || h.indexOf('livrable') !== -1 || h.indexOf('gamme') !== -1);
    const cTot = row.findIndex(h => /^tot(al)?\s*po/.test(h));
    const cUnit = row.findIndex(h => h.indexOf('unitaire') !== -1 || h.indexOf('unit price') !== -1);
    const cVal = row.findIndex(h => h.indexOf('prix total') !== -1 || h.indexOf('total price') !== -1);
    const ym = /(\d{4})/.exec(cTot > -1 ? String(v[r][cTot]) : '');
    const t = { year: ym ? parseInt(ym[1], 10) : new Date().getFullYear(), sheet: sh.getName(), headerRow: r + 1,
                semesters: sCols.map(i => String(v[r][i]).trim().toUpperCase().replace(/\s+/g, ' ')), rows: [] };
    const nameCol = cName > -1 ? cName : 0;
    for (let k = r + 1; k < v.length; k++) {
      const name = String(v[k][nameCol] || '').trim();
      if (!name) break;
      if (/^(grand\s*)?total/i.test(name)) continue;
      t.rows.push({ name: name, total: cTot > -1 ? num(v[k][cTot]) : sCols.reduce((s, i) => s + num(v[k][i]), 0),
                    sem: sCols.map(i => num(v[k][i])), unit: cUnit > -1 ? num(v[k][cUnit]) : 0, value: cVal > -1 ? num(v[k][cVal]) : 0 });
      r = k;
    }
    if (t.rows.length) out.push(t);
  }
  return out;
}

// Suivi financier (même onglet que les PO) :
//  - ligne « Chiffrage » : montant facturé par mois (en-têtes de mois Jan, Feb… sur une ligne au-dessus) → valeur acquise (EV)
//  - tableau « Budget $ » : lignes « Consumed Budget » / « Remaining Budget » ($ en colonne suivante, % ensuite) → BAC = consommé + restant
function dbReadFinance_(ss) {
  let sh = ss.getSheetByName("Pivot Table 1");
  if (!sh) sh = ss.getSheets().filter(s => /pivot/i.test(s.getName()))[0];
  const out = { sheet: sh ? sh.getName() : '', chiffrage: null, budget: null, billing: null };
  if (!sh) return out;
  const v = sh.getDataRange().getValues();
  const low = x => String(x == null ? '' : x).trim().toLowerCase();
  const num = x => typeof x === 'number' ? x : (parseFloat(String(x || '').replace(/[^0-9.,-]/g, '').replace(/,(?=\d{3}\b)/g, '').replace(',', '.')) || 0);
  const month = x => {
    if (x instanceof Date) return x.getMonth() + 1;
    if (typeof x === 'number' && x >= 1 && x <= 12) return x;
    const s = low(x).normalize('NFD').replace(/[\u0300-\u036f]/g, '');
    const map = [['jan', 1], ['feb', 2], ['fev', 2], ['mar', 3], ['apr', 4], ['avr', 4], ['may', 5], ['mai', 5], ['jun', 6], ['juin', 6], ['jul', 7], ['juil', 7], ['aug', 8], ['aou', 8], ['sep', 9], ['oct', 10], ['nov', 11], ['dec', 12]];
    let best = null;
    map.forEach(([k, m]) => { if (s.indexOf(k) === 0 && (!best || k.length > best[0].length)) best = [k, m]; });
    return best ? best[1] : null;
  };
  for (let r = 0; r < v.length; r++) {
    for (let c = 0; c < v[r].length; c++) {
      const cell = low(v[r][c]);
      if (cell === 'chiffrage' && !out.chiffrage) {
        for (let up = r - 1; up >= Math.max(0, r - 3); up--) {
          const months = {};
          let found = 0;
          for (let k = c + 1; k < v[up].length; k++) {
            const m = month(v[up][k]);
            if (m && v[r][k] !== '' && v[r][k] != null) { months[m] = (months[m] || 0) + num(v[r][k]); found++; }
          }
          if (found) { out.chiffrage = { row: r + 1, months: months }; break; }
        }
      }
      // tableau de facturation par gamme : en-tête « Type of deliverable » + mois ; lignes = prix (colonne de gauche) | gamme | quantités par mois
      if (cell === 'type of deliverable' && !out.billing && c > 0 && r + 1 < v.length && typeof v[r + 1][c - 1] === 'number' && v[r + 1][c - 1] > 0) {
        const mCols = [];
        for (let k = c + 1; k < v[r].length; k++) { const m = month(v[r][k]); if (m) mCols.push([k, m]); }
        if (mCols.length) {
          const b = { row: r + 1, gammes: [] };
          for (let k = r + 1; k < v.length; k++) {
            const name = String(v[k][c] || '').trim();
            if (!name || /^(grands*)?total/i.test(name)) break;
            const counts = {};
            mCols.forEach(([col, m]) => { if (v[k][col] !== '' && v[k][col] != null) counts[m] = (counts[m] || 0) + num(v[k][col]); });
            b.gammes.push({ name: name, price: num(v[k][c - 1]), counts: counts });
          }
          if (b.gammes.length) out.billing = b;
        }
      }
      if (cell === 'budget $' && !out.budget) {
        const b = { row: r + 1, consumed: null, remaining: null, consumedPct: null };
        for (let k = r + 1; k <= Math.min(v.length - 1, r + 5); k++) {
          const lab = low(v[k][c]);
          if (/cons|coms/.test(lab)) { b.consumed = num(v[k][c + 1]); b.consumedPct = v[k][c + 2] === '' ? null : num(v[k][c + 2]); }
          else if (/remain|restant/.test(lab)) b.remaining = num(v[k][c + 1]);
        }
        if (b.consumed != null || b.remaining != null) {
          b.bac = (b.consumed || 0) + (b.remaining || 0);
          if (!b.bac && b.consumed && b.consumedPct) b.bac = b.consumed / (b.consumedPct > 1 ? b.consumedPct / 100 : b.consumedPct);
          out.budget = b;
        }
      }
    }
  }
  return out;
}
