/* Salary Verifier engine - runs in browser (global XLSX) and node (require('xlsx')) */
(function (root) {
  'use strict';
  const X = (typeof require !== 'undefined' && typeof module !== 'undefined') ? require('xlsx') : root.XLSX;

  // ---------- small helpers ----------
  const DATE = /^\d{1,2}[\/\-.]\d{1,2}[\/\-.]\d{4}$/;
  const TIME = /^\d{1,2}:\d{2}$/;
  const S = v => (v === null || v === undefined) ? '' : String(v).trim();
  const U = v => S(v).toUpperCase();
  const rnd = x => Math.floor(x + 0.5 + 1e-9);
  const ceil = x => Math.ceil(x - 1e-9);
  const round10 = x => Math.floor(x / 10 + 0.5) * 10;
  const nCode = v => { let s = S(v); if (/^\d+\.0+$/.test(s)) s = s.split('.')[0]; s = s.replace(/^0+(?=\d)/, ''); return s; };
  const isCode = v => /^\d{1,6}$/.test(S(v).replace(/\.0+$/, ''));
  const num = v => { if (typeof v === 'number') return v; const s = S(v).replace(/[^0-9.\-]/g, ''); return s && s !== '-' && s !== '.' ? parseFloat(s) : 0; };
  const xlTime = v => typeof v === 'number' && v >= 0 && v < 1;
  const hm = v => { if (xlTime(v)) return Math.round(v * 1440); const m = S(v).match(/^(\d{1,3}):(\d{2})/); return m ? (+m[1]) * 60 + (+m[2]) : 0; };
  const isTime = v => xlTime(v) || TIME.test(S(v));
  const dmy = s => { const [d, m, y] = S(s).split(/[\/\-.]/).map(Number); return new Date(Date.UTC(y, m - 1, d)); };
  const iso = d => d.toISOString().slice(0, 10);
  const xlDate = n => new Date(Math.round((Math.floor(n) - 25569) * 86400000));
  // a cell holding a date: "DD/MM/YYYY" text or an Excel date serial (1982-2064)
  const isXlSerial = v => typeof v === 'number' && v > 30000 && v < 60000;
  const toDate = v => isXlSerial(v) ? xlDate(v) : (DATE.test(S(v)) ? dmy(v) : null);
  const dateKey = v => { const d = toDate(v); return d ? iso(d) : S(v); };
  const MON3 = ['JAN', 'FEB', 'MAR', 'APR', 'MAY', 'JUN', 'JUL', 'AUG', 'SEP', 'OCT', 'NOV', 'DEC'];
  function monthFromName(fname) {
    const n = U(fname).replace(/[_\-.]+/g, ' ');
    const m = n.match(/\b(JAN|FEB|MAR|APR|MAY|JUN|JUL|AUG|SEP|OCT|NOV|DEC)[A-Z]*\s*'?\s*(\d{4}|\d{2})\b/);
    if (!m) return null; const y = m[2].length === 2 ? 2000 + +m[2] : +m[2];
    return { y, m: MON3.indexOf(m[1]), fromName: true };
  }
  const normDes = s => U(s).replace(/[^A-Z0-9]/g, '');
  const normName = s => U(s).replace(/\b(MR|MRS|MS|SHRI|SMT)\b\.?/g, '').replace(/[^A-Z]/g, '');
  const GRTRE = /(^|[^a-z0-9])grt(?=[^a-z0-9]|$)/i;
  const MONTHS = ['JANUARY', 'FEBRUARY', 'MARCH', 'APRIL', 'MAY', 'JUNE', 'JULY', 'AUGUST', 'SEPTEMBER', 'OCTOBER', 'NOVEMBER', 'DECEMBER'];

  function readBook(u8) { return X.read(u8, { type: 'array', cellDates: false, cellNF: false, cellStyles: false }); }
  function rowsOf(ws) { return X.utils.sheet_to_json(ws, { header: 1, raw: true, defval: '' }); }

  // ---------- file classification ----------
  const ROLES = {
    salreg: 'Salary register (auto: latest month = current)', salreg_cur: 'Salary register - CURRENT month', salreg_prev: 'Salary register - PREVIOUS month', template: 'Verification template (Help, Pre. Month SR)',
    leave: 'Leave report', newjoin: 'New joinee report', muster: 'Muster roll', onduty: 'On-duty report',
    ot: 'Overtime report', late: 'Late report', saldeduct: 'Salary deduction (+NPS / TDS sheets)', nps: 'NPS list', tds: 'TDS list',
    advance: 'Salary advance (petty cash)', suspense: 'Suspense', loan: 'Loan (HR)', bank: 'All bank list', bankpart: 'Bank list (part) - not used when All Bank List present',
    attbonus: 'Attendance bonus list', slab: 'Salary slab / minimum wages (revised salaries)', pcs: 'PCS rate summary (piece rate)', pcsdet: 'PCS rate details (used only without a summary)', prot: 'Piece-rate OT hours', gradesal: 'Grade salary working (PR)', bus: 'Bus allowance list', rent: 'Rent allowance list', fixation: 'Fixation data (CSV / Excel)', fixpdf: 'Fixation form PDF (manual evidence)', master: 'Employee master (DOJ of this month = new joiners)', ignore: 'Ignore'
  };
  function classify(name) {
    const n = name.toLowerCase().replace(/[_\-\.]+/g, ' ');
    if (/\.pdf$/.test(n)) return 'fixpdf';
    if (/fixation|fixaton/.test(name.toLowerCase())) return 'fixation';
    if (/salary verification|verification format/.test(n)) return 'template';
    if (/(\bpcs\b|piece ?rate|\bpc ?rate).*\bdetails?\b|\bdetails?\b.*(\bpcs\b|piece ?rate)/.test(n)) return 'pcsdet';
    if (/\bpcs ?rate ot\b|piece ?rate ot\b|\bpcsrate ot\b/.test(n)) return 'prot';
    if (/\bpcs ?rate muster\b|\bpcsrate muster\b|piece ?rate muster/.test(n)) return 'muster';
    if (/grade salary|grade sal\b/.test(n)) return 'gradesal';
    if (/\bpcs\b|piece ?rate|\bpc ?rate|\bpcsrate\b/.test(n)) return 'pcs';
    if (/salary slab|min(imum)? ?wages?/.test(n)) return 'slab';
    if (/\bbus\b/.test(n)) return 'bus';
    if (/\brent\b/.test(n)) return 'rent';
    if (/all bank/.test(n)) return 'bank';
    if (/\bbank\b/.test(n)) return 'bankpart';
    if (/att(endance)? bonus|att bonus/.test(n)) return 'attbonus';
    if (/new join/.test(n)) return 'newjoin';
    if (/emp(loyee)? ?master|\bmaster\b/.test(n)) return 'master';
    if (/muster/.test(n)) return 'muster';
    if (/on ?duty/.test(n)) return 'onduty';
    if (/over ?time|\bot\b/.test(n)) return 'ot';
    // a "LATE DEDUCTION" summary (loan / canteen / late amount / advance) is a deduction file, not the late minutes report
    if (/salary deduction|sal ded|deduction|id card|\bfines?\b|\bfood\b|canteen/.test(n)) return 'saldeduct';
    if (/\blate\b|late r/.test(n)) return 'late';
    if (/leave/.test(n)) return 'leave';
    if (/\bnps\b/.test(n)) return 'nps';
    if (/\btds\b/.test(n)) return 'tds';
    if (/\badv/.test(n)) return 'advance';
    if (/\bsus/.test(n)) return 'suspense';
    if (/\bloan|\bemi\b/.test(n)) return 'loan';
    if (/sal ?reg|salary reg|register|\bsa ?reg\b/.test(n)) return 'salreg';
    return 'ignore';
  }

  // ---------- parsers ----------
  function monthOf(rows) {
    for (let i = 0; i < Math.min(rows.length, 14); i++) for (const c of rows[i]) {
      const m = U(c).match(/(JANUARY|FEBRUARY|MARCH|APRIL|MAY|JUNE|JULY|AUGUST|SEPTEMBER|OCTOBER|NOVEMBER|DECEMBER)\s+(\d{4})/);
      if (m) return { y: +m[2], m: MONTHS.indexOf(m[1]) };
    }
    return null;
  }
  function parseSalReg(wb, fname) {
    const out = [];
    // PR (piece-rate) register sheets are read too; their employees are marked wage type PR
    const prSheet = n => /^\s*pr\b|pr ?sal|piece/i.test(n);
    const prFile = /(^|[\s_\-.])pr([\s_\-.]|$)|piece/i.test(fname);
    // use the "All sites" sheet when there is one; otherwise read every register sheet (site-wise sheets)
    const found = [];
    for (const sn of wb.SheetNames) {
      const rows = rowsOf(wb.Sheets[sn]);
      const hi = rows.findIndex((r, i) => i < 30 && r.some(c => U(c) === 'EMP CODE'));
      // a register sheet has pay columns; side lists such as "Esic less" / "f less" are not registers
      if (hi < 0 || !rows[hi].some(c => /^(NET PAY|GROSS PAY)$/.test(U(c)))) continue;
      found.push({ sn, rows, hi });
    }
    if (!found.length) return null;
    found.sort((a, b) => b.rows.length - a.rows.length);
    const mr = found.filter(f => !prSheet(f.sn)), pr = found.filter(f => prSheet(f.sn));
    const all = mr.filter(f => /all sites?/i.test(f.sn));
    const use = (all.length ? all.slice(0, 1) : mr).concat(pr);
    const seenCode = new Set(); const notesSR = [];
    const isGRT = GRTRE.test(fname);
    let month = null;
    for (const { rows, hi, sn } of use) {
    month = month || monthOf(rows);
    if (!month) for (const r of rows.slice(0, 3)) for (const c of r) if (!month && isXlSerial(c)) { const d = xlDate(c); month = { y: d.getUTCFullYear(), m: d.getUTCMonth() }; }
    const nh = c => U(c).replace(/_/g, ' ').replace(/\s*([+&\/])\s*/g, ' $1 ').replace(/\s+/g, ' ').trim();
    const H = {}; const allIdx = {}; rows[hi].forEach((c, i) => { const k = nh(c); if (!k) return; (allIdx[k] = allIdx[k] || []).push(i); if (!(k in H)) H[k] = i; });
    // same column under another name in other sites' registers
    const ALIAS_COL = { 'PT': ['PROFESSIONAL TAX', 'PROF. TAX', 'PROF TAX', 'P.TAX', 'P TAX'], 'ATTN. BONUS': ['ATTENDANCE BONUS', 'ATT. BONUS', 'ATT BONUS', 'ATTN BONUS'], 'MISC. INCOME': ['MISC INCOME', 'MISCELLANEOUS INCOME'], 'TOTAL DEDUCTION': ['TOTAL DED', 'TOTAL DEDUCTIONS'], 'PF AMOUNT': ['PF AMT', 'EPF'], 'CANTEEN DEDUCTION': ['CANTEEN'], 'ALL PAID DAYS': ['PAID DAYS'], 'OTHER DEDUCTION': ['OTHER DED', 'OTHER DEDUCTIONS'], 'PRODUCTION INCENTIVE': ['PROD. INCENTIVE', 'PROD INCENTIVE', 'PRODUCTION INC'], 'PERFORMANCE BONUS': ['PERF. BONUS', 'PERF BONUS', 'PERFORMANCE INCENTIVE'] };
    Object.entries(ALIAS_COL).forEach(([k, al]) => { if (!(k in H)) { const a = al.find(x => x in H); if (a) H[k] = H[a]; } });
    // basic with DA: "EARNED BASIC + DA" / "BASIC + DA" is the earned basic, "FIXED BASIC + DA" the fixed basic
    const keys = Object.keys(H);
    const DAPART = '( ([+&\\/]|AND|N) ?(DA|D\\. ?A\\.?))';
    const isDA = k => new RegExp('^(FIXED |EARNED |E\\. ?)?BASIC' + DAPART + '?$').test(k), hasDA = k => new RegExp(DAPART + '$').test(k);
    const fixedK = keys.find(k => isDA(k) && /^FIXED /.test(k)), earnedK = keys.find(k => isDA(k) && /^(EARNED |E\.)/.test(k));
    const plainIdx = keys.filter(k => isDA(k) && !/^(FIXED |EARNED |E\.)/.test(k)).flatMap(k => allIdx[k]).sort((a, b) => a - b);
    let basicNote = '';
    if (!('FIXED BASIC' in H)) { if (fixedK) { H['FIXED BASIC'] = H[fixedK]; basicNote += `fixed basic = "${fixedK}"; `; } else if (plainIdx.length > 1 || (plainIdx.length && earnedK)) { H['FIXED BASIC'] = plainIdx[0]; basicNote += `fixed basic = "${S(rows[hi][plainIdx[0]])}"; `; } }
    if (!('BASIC' in H) || H['BASIC'] === H['FIXED BASIC']) { const ei = earnedK ? H[earnedK] : plainIdx.find(i => i !== H['FIXED BASIC']); if (ei !== undefined) { H['BASIC'] = ei; basicNote += `earned basic = "${S(rows[hi][ei])}"`; } }
    // a "basic + DA" column wins over a plain "BASIC" column (PF / ESI wage is basic + DA)
    const fixDA = keys.find(k => isDA(k) && hasDA(k) && /^FIXED /.test(k));
    if (fixDA && H['FIXED BASIC'] !== H[fixDA]) { H['FIXED BASIC'] = H[fixDA]; basicNote += `fixed basic = "${fixDA}" (DA column used); `; }
    const earnDA = keys.find(k => isDA(k) && hasDA(k) && /^(EARNED |E\.)/.test(k)) || keys.find(k => isDA(k) && hasDA(k) && !/^(FIXED |EARNED |E\.)/.test(k) && H[k] !== H['FIXED BASIC']);
    if (earnDA && H['BASIC'] !== H[earnDA]) { H['BASIC'] = H[earnDA]; basicNote += `earned basic = "${earnDA}" (DA column used)`; }
    if (basicNote) notesSR.push(basicNote.replace(/; $/, ''));
    const g = (r, k, d = 0) => (k in H) ? r[H[k]] : d;
    const netIdx = H['NET PAY'] ?? 1e9; const allowCol = re => Object.keys(H).find(k => H[k] < netIdx && !/[+(]|MISC/.test(k) && re.test(k));
    const busK = allowCol(/^(EARNED )?BUS\b/), rentK = allowCol(/^(EARNED )?RENT\b/);
    // wage type: a "Wage Category" column wins; else a PR sheet / file; else the PR unit list; else production incentive / performance bonus paid
    const sheetPR = prFile || prSheet(sn);
    const wageK = Object.keys(H).find(k => /^(WAGE (CATEGORY|CATEGORIES|TYPE|CAT\.?)|MR \/ PR|PAY TYPE|SALARY TYPE)$/.test(k));
    if (wageK) notesSR.push(`wage type from "${S(rows[hi][H[wageK]])}" column`);
    const wageOf = r => { const w = wageK ? U(r[H[wageK]]) : ''; if (/^P(R\b|IECE)/.test(w)) return ['PR', true]; if (/^M(R\b|ONTH)/.test(w)) return ['MR', true];
      if (sheetPR || PR_UNITS.has(U(g(r, 'UNIT', '')))) return ['PR', false]; return [num(g(r, 'PRODUCTION INCENTIVE')) + num(g(r, 'PERFORMANCE BONUS')) > 0 ? 'PR' : 'MR', false]; };
    for (const r of rows.slice(hi + 1)) {
      const code = nCode(r[H['EMP CODE']]); if (!isCode(code) || seenCode.has(code)) continue;
      seenCode.add(code);
      out.push({
        code, name: S(g(r, 'EMP NAME', '')), unit: S(g(r, 'UNIT', '')) || (isGRT ? S(g(r, 'LOCATION', '')) : ''), location: S(g(r, 'LOCATION', '')) || (isGRT ? 'GRT' : ''), grt: isGRT || GRTRE.test(S(g(r, 'LOCATION', ''))),
        des: S(g(r, 'DESIGNATION', '')), fBasic: num(g(r, 'FIXED BASIC')), fHra: num(g(r, 'FIXED HRA')), fWash: num(g(r, 'FIXED WASHING ALLOWANCE')),
        fOther: num(g(r, 'FIXED OTHER ALLOWANCE')), fg: num(g(r, 'FIXED GROSS')), days: num(g(r, 'ALL PAID DAYS')),
        basic: num(g(r, 'BASIC')), hra: num(g(r, 'HRA')), wash: num(g(r, 'WASHING ALLOWANCE')), other: num(g(r, 'OTHER ALLOWANCE')),
        efg: num(g(r, 'EARNED FIXED GROSS')), ot: num(g(r, 'OT')), bonus: num(g(r, 'ATTN. BONUS')), gp: num(g(r, 'GROSS PAY')),
        pf: num(g(r, 'PF AMOUNT') || g(r, 'PF')), esi: num(g(r, 'ESI')), canteen: num(g(r, 'CANTEEN DEDUCTION')), loan: num(g(r, 'LOAN')),
        pt: num(g(r, 'PT')), lwf: num(g(r, 'LWF')), nps: num(g(r, 'NPS')), otherDed: num(g(r, 'OTHER DEDUCTION')),
        td: num(g(r, 'TOTAL DEDUCTION')), misc: num(g(r, 'MISC. INCOME')), net: num(g(r, 'NET PAY')),
        grade: S(g(r, 'GRADE', '')), gender: S(g(r, 'GENDER', '')), loco: S(g(r, 'LOCOMOTIVE', '')),
        pi: num(g(r, 'PRODUCTION INCENTIVE')), pb: num(g(r, 'PERFORMANCE BONUS')), bus: busK ? num(r[H[busK]]) : 0, rent: rentK ? num(r[H[rentK]]) : 0, hasBus: !!busK, hasRent: !!rentK,
        wage: wageOf(r)[0], wageFixed: wageOf(r)[1]
      });
    }
    }
    // OT "F" list kept as a sheet in the register ("f less" / "F list"): OT at single rate, no fixed-gross ceiling
    const fList = new Set();
    wb.SheetNames.filter(n => /^\s*f[\s\-_]*(less|list|category)\s*$/i.test(n)).forEach(n => {
      const rr = rowsOf(wb.Sheets[n]); const h = rr.findIndex((r, i) => i < 10 && r.some(c => /EMP.*CODE|^CODE$/.test(U(c))));
      const ci = h >= 0 ? rr[h].findIndex(c => /EMP.*CODE|^CODE$/.test(U(c))) : 0;
      rr.slice(h + 1).forEach(r => { const c = nCode(r[ci]); if (isCode(c)) fList.add(c); });
    });
    return { month: month || monthFromName(fname), sheet: use.map(u => u.sn).join(', '), rows: out, fList, basicNote: [...new Set(notesSR)].join(' | '), hasPR: wb.SheetNames.some(n => /pr sal/i.test(n)) };
  }
  function parsePrevFromTemplate(wb) {
    const sn = wb.SheetNames.find(n => /pre\.? ?month/i.test(n)); if (!sn) return null;
    const rows = rowsOf(wb.Sheets[sn]);
    const hi = rows.findIndex((r, i) => i < 10 && r.some(c => U(c) === 'EMP CODE')); if (hi < 0) return null;
    const H = {}; rows[hi].forEach((c, i) => { const k = U(c); if (k && !(k in H)) H[k] = i; });
    const m = new Map();
    for (const r of rows.slice(hi + 1)) { const c = nCode(r[H['EMP CODE']]); if (isCode(c)) m.set(c, { des: S(r[H['DESIGNATION']]), fg: num(r[H['FIXED GROSS']]), name: S(r[H['EMP NAME']]) }); }
    return m;
  }
  function parseTemplateRef(wb) {
    const ref = { fList: new Set(), prev: parsePrevFromTemplate(wb) };
    const sn = wb.SheetNames.find(n => /^ot$/i.test(n));
    if (sn) { const rows = rowsOf(wb.Sheets[sn]); rows.forEach((r, i) => { if (i > 0 && isCode(r[9]) && U(r[11]) === 'F') ref.fList.add(nCode(r[9])); }); }
    return ref;
  }
  function parseLeave(wb) {
    // every sheet is read (site-wise sheets); the same leave appearing in two sheets is counted once
    let raw = [], flat = [];
    for (const sn of wb.SheetNames) {
      const rows = rowsOf(wb.Sheets[sn]); let cur = null;
      for (const r of rows) {
        const x = S(r[0]); if (!x) continue;
        // date row under an employee: date | leave type | full / half day (date as text or Excel serial)
        const d0 = (DATE.test(x) || (isXlSerial(r[0]) && /^[A-Z]{1,6}$/i.test(S(r[1])) && S(r[2]))) ? toDate(r[0]) : null;
        if (d0) { if (cur) raw.push({ code: cur, date: d0, type: U(r[1]), cat: U(r[2]) }); continue; }
        const d2 = isCode(x) ? toDate(r[2]) : null;
        if (d2) { flat.push({ code: nCode(x), date: d2, type: U(r[3]), cat: U(r[4]) }); continue; }
        if (/^LOCATION|^CODE$/i.test(x)) continue;
        if (isCode(x) && !S(r[2])) cur = nCode(x);
      }
    }
    const uniq = a => { const s = new Set(); return a.filter(r => { const k = r.code + '|' + iso(r.date) + '|' + r.type + '|' + r.cat; if (s.has(k)) return false; s.add(k); return true; }); };
    raw = uniq(raw); flat = uniq(flat);
    return { raw, flat, recs: flat.length > raw.length ? flat : raw };
  }
  function parseNewJoin(wb) {
    const m = new Map();
    for (const sn of wb.SheetNames) {
      const rows = rowsOf(wb.Sheets[sn]);
      const hi = rows.findIndex((r, i) => i < 12 && r.some(c => /^DOJ$|DATE OF JOIN/i.test(S(c))));
      if (hi < 0) continue;
      const H = rows[hi].map(c => U(c));
      const di = H.findIndex(c => /^DOJ$|DATE OF JOIN/.test(c));
      let ci = H.findIndex(c => /(E|EMP)\.? ?(CODE|NO)|EMP ID/.test(c));
      if (ci < 0) ci = 2;
      const ni = H.findIndex(c => /NAME/.test(c)), dsi = H.findIndex(c => /DESIGN/.test(c));
      for (const r of rows.slice(hi + 1)) {
        const c = nCode(r[ci]); if (!isCode(c)) continue;
        let d = r[di]; let dt = null;
        if (typeof d === 'number') dt = xlDate(d); else if (DATE.test(S(d))) dt = dmy(d);
        if (dt) m.set(c, { doj: dt, name: S(r[ni]), des: dsi >= 0 ? S(r[dsi]) : '' });
      }
      if (m.size) break;
    }
    return m;
  }
  const TOK = /^[A-Za-z]{1,4}(\/[A-Za-z]{1,4})?$/;
  function parseMuster(wb, month, known) {
    const out = new Map(); const dim = new Date(Date.UTC(month.y, month.m + 1, 0)).getUTCDate();
    for (const sn of wb.SheetNames) {
      if (/dri att/i.test(sn)) continue;
      const rows = rowsOf(wb.Sheets[sn]);
      for (const r of rows) {
        let st = -1;
        for (let i = 0; i + 27 < r.length; i++) { let ok = true; for (let j = 0; j < 28; j++) if (!TOK.test(S(r[i + j]))) { ok = false; break; } if (ok) { st = i; break; } }
        if (st < 0) continue;
        let c = '', doj = null;
        // employee code: a text code, or a numeric cell that is a known register code (so a S.No is not taken as the code)
        for (let k = st - 1; k >= 0; k--) { const v = S(r[k]).replace(/\.0+$/, ''); if (!c && /^\d{1,6}$/.test(v) && (typeof r[k] === 'string' || (known && known.has(nCode(v))))) { c = nCode(v); } else if (c && (DATE.test(v) || isXlSerial(r[k]))) { doj = toDate(r[k]); break; } }
        if (!c) continue;
        const tk = []; for (let j = 0; j < dim; j++) tk.push(U(r[st + j]));
        if (!out.has(c)) out.set(c, { tokens: tk, doj });
      }
    }
    return out;
  }
  function parseGeneric(wb, kind) { // OT & Late
    // rows of the same layout are added across all sheets (site-wise / fortnight sheets);
    // the raw report layout and the flat "working" layout are not mixed, so the same data is not counted twice
    const allA = [], allB = []; const seenSheets = [];
    for (const sn of wb.SheetNames) {
      const rows = rowsOf(wb.Sheets[sn]); const a = [], b = [];
      let H = null;
      for (const r of rows) {
        // raw crystal layout
        if (typeof r[0] === 'number' && isCode(r[1]) && S(r[1]).length > 0) {
          if (kind === 'ot' && toDate(r[5]) && isTime(r[8])) { a.push({ code: nCode(r[1]), date: dateKey(r[5]), in: S(r[6]), out: S(r[7]), min: hm(r[8]) + hm(r[9]) }); continue; }
          if (kind === 'late' && isTime(r[9]) && (typeof r[5] === 'number' || DATE.test(S(r[5])))) { a.push({ code: nCode(r[1]), date: dateKey(r[5]), in: S(r[7]), out: S(r[8]), min: hm(r[9]) }); continue; }
        }
        const hdr = r.map(c => U(c));
        if (hdr.includes('CODE') && (hdr.some(c => /OT TIME/.test(c)) || hdr.some(c => /LATE (MIN|TIME)/.test(c)))) { H = {}; hdr.forEach((c, i) => { if (c && !(c in H)) H[c] = i; }); continue; }
        if (H && isCode(r[H['CODE']])) {
          if (kind === 'ot') { const ot = r[H['OT TIME']], ea = r[H['EARLY OT TIME']]; if (isTime(ot)) b.push({ code: nCode(r[H['CODE']]), date: dateKey(r[H['DATE']]), in: S(r[H['IN TIME']]), out: S(r[H['OUT TIME']]), min: hm(ot) + hm(ea) }); }
          else { const lm = H['LATE MIN'] !== undefined ? num(r[H['LATE MIN']]) : hm(r[H['LATE TIME']]); b.push({ code: nCode(r[H['CODE']]), date: dateKey(r[H['DATE']]), in: S(r[H['IN TIME']]), out: S(r[H['OUT TIME']]), min: Math.round(lm) }); }
        }
      }
      seenSheets.push({ sn, raw: a.length, flat: b.length });
      allA.push(...a); allB.push(...b);
    }
    const recs = allB.length > allA.length ? allB : allA;
    return { recs, seenSheets };
  }
  function sumBy(recs) { const m = new Map(), seen = new Set(); recs.forEach(r => { const k = r.code + '|' + r.date + '|' + r.in + '|' + r.out; if (seen.has(k)) return; seen.add(k); m.set(r.code, (m.get(r.code) || 0) + r.min); }); return m; }

  function findHeader(rows, test, max = 15) { return rows.findIndex((r, i) => i < max && test(r.map(U))); }
  function parseSalDeduct(wb) {
    const res = { rows: new Map(), imp: new Map(), nps: new Map(), tds: new Map(), other: new Map(), cols: {} };
    for (const sn of wb.SheetNames) {
      const rows = rowsOf(wb.Sheets[sn]);
      if (!/^import$|^nps$|^tds$/i.test(sn)) {
        const hi = findHeader(rows, h => h.some(c => /^EMP/.test(c) && /(NO|CODE|ID)\b/.test(c)), 20);
        if (hi < 0) continue;
        const h = rows[hi].map(U); const ci = h.findIndex(c => /^EMP/.test(c) && /(NO|CODE|ID)\b/.test(c));
        const CAT = { id: /^(ID ?CARD|ID)$/, fine: /^FINE/, food: /FOOD|CANTEEN/, ticket: /TICKET/, nps: /^NPS/, tds: /^TDS/, other: /^OTHER( DED\w*)?$/, loan: /^LOAN( AMOUNT| AMT| EMI)?$/, adv: /^(SAL(ARY)?\.? )?ADV(ANCE)?\.?( AMOUNT| AMT)?$/, late: /^LATE( DED\w*| AMOUNT| AMT)$/ };
        const col = {}; Object.keys(CAT).forEach(k => { const x = h.findIndex((c, i) => i !== ci && CAT[k].test(c)); if (x >= 0) col[k] = x; });
        if (!Object.keys(col).length) { // category names in a merged row above the header row
          for (let k = 1; k <= 3 && hi - k >= 0 && !Object.keys(col).length; k++) {
            const up = rows[hi - k].map(U); const pos = [];
            up.forEach((c, j) => { Object.keys(CAT).forEach(key => { if (c && CAT[key].test(c)) pos.push([j, key]); }); });
            pos.forEach(([j, key], n) => { const end = n + 1 < pos.length ? pos[n + 1][0] : h.length; let a = -1; for (let q = j; q < end; q++) if (/AMOUNT|AMT/.test(h[q])) { a = q; break; } if (a >= 0) col[key] = a; });
          }
        }
        ['loan', 'adv', 'late'].forEach(k => { if (k in col) res.cols[k] = true; });
        let single = null;
        if (!Object.keys(col).length) {
          const ai = h.findIndex(c => /AMOUNT|AMT|DEDUCTION/.test(c)); if (ai < 0) continue;
          const title = (sn + ' ' + rows.slice(0, hi + 1).map(r => r.join(' ')).join(' ')).toUpperCase();
          const cat = /\bNPS\b/.test(title) ? 'nps' : /\bTDS\b/.test(title) ? 'tds' : /OTHER DED|\bOTHERS?\b/.test(title) ? 'other' : /TICKET/.test(title) ? 'ticket' : /FINE/.test(title) ? 'fine' : /FOOD|CANTEEN/.test(title) ? 'food' : /ID ?CARD|\bID\b/.test(title) ? 'id' : null;
          if (!cat) continue; single = { ai, cat };
        }
        for (const r of rows.slice(hi + 1)) {
          const c = nCode(r[ci]); if (!isCode(c)) continue;
          const o = res.rows.get(c) || { id: 0, fine: 0, food: 0, ticket: 0, loan: 0, adv: 0, late: 0 };
          const put = (k, v) => { if (k === 'other') { if (v > 0) res.other.set(c, (res.other.get(c) || 0) + v); } else if (k === 'nps' || k === 'tds') { if (v > 0) { const m = res[k], p = m.get(c) || { name: S(r[ci + 1]), amt: 0 }; p.amt += v; m.set(c, p); } } else o[k] += v; };
          if (single) put(single.cat, num(r[single.ai])); else Object.keys(col).forEach(k => put(k, num(r[col[k]])));
          res.rows.set(c, o);
        }
      } else if (/^import$/i.test(sn)) {
        const hi = findHeader(rows, h => h.some(c => /EMP/.test(c))); const h = hi >= 0 ? rows[hi].map(U) : [];
        const ci = h.findIndex(c => /EMP/.test(c)), ai = h.findIndex(c => /AMOUNT|DED/.test(c));
        if (hi >= 0 && ci >= 0 && ai >= 0) rows.slice(hi + 1).forEach(r => { const c = nCode(r[ci]); if (isCode(c)) res.imp.set(c, (res.imp.get(c) || 0) + num(r[ai])); });
      } else if (/^nps$/i.test(sn) || /^tds$/i.test(sn)) {
        const tgt = /nps/i.test(sn) ? res.nps : res.tds;
        for (const r of rows) for (let i = 0; i + 2 < r.length; i++) {
          if (isCode(r[i]) && /[A-Za-z]/.test(S(r[i + 1])) && S(r[i + 2]) !== '' && num(r[i + 2]) > 0) { tgt.set(nCode(r[i]), { name: S(r[i + 1]), amt: num(r[i + 2]) }); break; }
        }
      }
    }
    return res;
  }
  function parseCodeAmount(wb, prefs, month) {
    // sheets with an employee-code + amount header. Sheets named for the salary month (e.g. "Nov Sus") are used alone when present;
    // a sheet that repeats most of an earlier sheet's employees is a newer version of it (e.g. "Verification" after "Sheet1") and replaces it;
    // other sheets are added (site-wise sheets). Column auto-detection is used only when no sheet has a recognisable header.
    let note = ''; const found = [];
    for (const sn of wb.SheetNames) {
      const rows = rowsOf(wb.Sheets[sn]); if (rows.length < 2) continue;
      const hi = findHeader(rows, h => h.some(c => /EMP.*(CODE|NO)/.test(c)));
      if (hi < 0) continue;
      const h = rows[hi].map(U); const ci = h.findIndex(c => /EMP.*(CODE|NO)/.test(c)); let ai = -1;
      for (const p of prefs) { ai = h.findIndex(c => p.test(c)); if (ai >= 0) break; }
      if (ci < 0 || ai < 0) continue;
      const sm = new Map(); for (const r of rows.slice(hi + 1)) { const c = nCode(r[ci]); if (isCode(c)) sm.set(c, (sm.get(c) || 0) + num(r[ai])); }
      if (sm.size) found.push({ sn, m: sm, col: S(rows[hi][ai]) });
    }
    if (found.length) {
      const monRe = month ? new RegExp('\\b(' + MON3[month.m] + '|' + MONTHS[month.m] + ')', 'i') : null;
      let use = monRe && found.some(f => monRe.test(f.sn)) ? found.filter(f => monRe.test(f.sn)) : found;
      const kept = [];
      use.forEach(f => { const prev = kept.findIndex(k => { let same = 0; f.m.forEach((v, c) => { if (k.m.has(c)) same++; }); return same >= 0.8 * Math.min(f.m.size, k.m.size); }); if (prev >= 0) kept[prev] = f; else kept.push(f); });
      const m = new Map(); kept.forEach(f => f.m.forEach((v, c) => m.set(c, (m.get(c) || 0) + v)));
      const left = found.filter(f => !kept.includes(f)).map(f => f.sn);
      return { map: m, note: 'sheets / column: ' + kept.map(f => `${f.sn} [${f.col}]`).join(', ') + (left.length ? `; not used: ${left.join(', ')}` : '') };
    }
    const m = new Map();
    for (const sn of wb.SheetNames) {
      const rows = rowsOf(wb.Sheets[sn]); if (rows.length < 3) continue;
      let ci = -1, ai = -1; const start = 0;
      { // fallback: detect
        const cnt = {}; rows.forEach(r => r.slice(0, 6).forEach((c, i) => { if (/^\d{3,6}$/.test(S(c))) cnt[i] = (cnt[i] || 0) + 1; }));
        const best = Object.entries(cnt).sort((a, b) => b[1] - a[1])[0]; if (!best) continue; ci = +best[0];
        const sums = {}; rows.forEach(r => r.forEach((c, i) => { if (i > ci && typeof c === 'number') sums[i] = (sums[i] || 0) + 1; }));
        const nb = Object.entries(sums).sort((a, b) => b[1] - a[1])[0]; if (!nb) continue; ai = +nb[0]; note = 'auto-detected columns (verify)';
      }
      for (const r of rows.slice(start)) { const c = nCode(r[ci]); if (isCode(c)) m.set(c, (m.get(c) || 0) + num(r[ai])); }
      if (m.size) break;
    }
    return { map: m, note };
  }
  function parseBank(wb, onlySheet) {
    const rows = [];
    for (const sn of wb.SheetNames) {
      if (onlySheet && !onlySheet.test(sn)) continue;
      const rr = rowsOf(wb.Sheets[sn]);
      const hi = findHeader(rr, h => h.some(c => /EMP.*CODE/.test(c)) && h.some(c => /NET PAY|AMOUNT/.test(c)));
      let ci = 2, ai = 5, ni = 3, acc = -1, ifs = -1, nb = -1, start = 0;
      if (hi >= 0) { const h = rr[hi].map(U); ci = h.findIndex(c => /EMP.*CODE/.test(c)); ai = h.findIndex(c => /NET PAY|AMOUNT/.test(c)); ni = h.findIndex(c => /EMP.*NAME/.test(c)); acc = h.findIndex(c => /ACC/.test(c)); ifs = h.findIndex(c => /IFSC/.test(c)); nb = h.findIndex(c => /AS PER BANK/.test(c)); start = hi + 1; }
      for (const r of rr.slice(start)) {
        const c = nCode(r[ci]); if (!isCode(c)) continue;
        // amount as a number, or as text such as "12,340" / "₹ 12,340.00"
        const av = r[ai], amt = typeof av === 'number' ? av : (/^[₹Rs.\s]*[\d,]+(\.\d+)?$/i.test(S(av)) ? num(av) : null);
        if (amt === null) continue;
        rows.push({ code: c, name: S(r[ni]), amt, sheet: sn, acc: acc >= 0 ? S(r[acc]) : '', ifsc: ifs >= 0 ? S(r[ifs]) : '', bname: nb >= 0 ? S(r[nb]) : '' });
      }
    }
    return rows;
  }
  function parseAttBonus(wb) {
    const m = new Map();
    for (const sn of wb.SheetNames) {
      const rr = rowsOf(wb.Sheets[sn]); const hi = findHeader(rr, h => h.some(c => /EMP.*CODE/.test(c)) && h.some(c => /BONUS/.test(c)));
      if (hi < 0) continue; const h = rr[hi].map(U); const ci = h.findIndex(c => /EMP.*CODE/.test(c)), ai = h.findIndex(c => /BONUS/.test(c));
      rr.slice(hi + 1).forEach(r => { const c = nCode(r[ci]); if (isCode(c)) m.set(c, (m.get(c) || 0) + num(r[ai])); });
      if (m.size) break;
    }
    return m;
  }
  function parseFixation(wb) {
    const m = new Map(); const rr = rowsOf(wb.Sheets[wb.SheetNames[0]]);
    const hi = findHeader(rr, h => h.some(c => /EMP.*CODE/.test(c))); if (hi < 0) return m;
    // columns "as per fixation form" win over previous / register columns in a working file
    const h = rr[hi].map(U); const pick = re => { const all = h.map((c, i) => [c, i]).filter(([c]) => re.test(c)); return (all.find(([c]) => /FORM|FIXATION|NEW|REVISED/.test(c)) || all.find(([c]) => !/PREV|OLD|REGISTER|CURRENT/.test(c)) || all[0] || [null, -1])[1]; };
    const ci = h.findIndex(c => /EMP.*CODE/.test(c)), di = pick(/DESIGN/), fi = pick(/FIXED|SALARY/);
    rr.slice(hi + 1).forEach(r => { const c = nCode(r[ci]); if (isCode(c) && (S(r[di]) || num(r[fi]))) m.set(c, { des: S(r[di]), fg: num(r[fi]) }); });
    return m;
  }
  function parseOnDuty(wb) {
    const out = [];
    for (const sn of wb.SheetNames) for (const r of rowsOf(wb.Sheets[sn])) if (typeof r[0] === 'number' && isCode(r[1])) { const dt = toDate(S(r[6]) ? r[6] : r[5]); if (dt) out.push({ code: nCode(r[1]), date: iso(dt), type: S(r[9]) }); }
    return out;
  }

  // units paid on piece rate (template "Help" sheet, Wage Type = PR)
  const PR_UNITS = new Set(['AI', 'AI2', 'AT', 'AT2', 'BI', 'BT', 'CI', 'CI2', 'CT', 'CT2', 'CT3', 'GI', 'GT', 'PI', 'SH-IR-A', 'SH-IR-B', 'SH-IR-C']);
  // PCS rate summary, date-wise: one row per employee per day
  const DROPSHEET = /^\s*(delete[sd]?|del|old|removed?|resigned|left|cancel+ed|backup|copy)\b/i;
  function parsePCS(wb, month, onlySheet) {
    const all = parsePCSSheets(wb, month, onlySheet), m = new Map();
    all.forEach(x => x.map.forEach((v, k) => { const o = m.get(k); if (o) { o.total += v.total; o.grade += v.grade; o.rows += v.rows; } else m.set(k, Object.assign({}, v)); }));
    return { map: m, note: all.map(x => x.note).join('; ') };
  }
  function parsePCSSheets(wb, month, onlySheet) {
    const out = [];
    for (const sn of wb.SheetNames) {
      if (onlySheet && !onlySheet.test(sn)) continue;
      if (DROPSHEET.test(sn)) continue;
      const m = new Map(); let note = '';
      const rows = rowsOf(wb.Sheets[sn]);
      const hi = findHeader(rows, h => h.some(c => /EMP(LOYEE)?\.? ?(CODE|NO)|^CODE$/.test(c)) && h.some(c => /TOTAL|RATE/.test(c)));
      if (hi < 0) continue;
      const h = rows[hi].map(U), f = re => h.findIndex(c => re.test(c));
      const ci = f(/EMP(LOYEE)?\.? ?(CODE|NO)|^CODE$/), ti = f(/^TOTAL$/), rri = f(/TOTAL RATE.*ROUND/), ri = f(/^TOTAL RATE$/), di = f(/DIRECT/), gi = f(/GRADE/), dti = f(/DATE/);
      let n = 0;
      for (const r of rows.slice(hi + 1)) {
        const c = nCode(r[ci]); if (!isCode(c)) continue;
        if (dti >= 0 && month) { const d = toDate(r[dti]); if (d && (d.getUTCFullYear() !== month.y || d.getUTCMonth() !== month.m)) continue; }
        // PCS earning = Total Rate (Rounding) (= Total Rate + Direct Amount); TOTAL also carries the grade salary top-up
        const gr = gi >= 0 ? num(r[gi]) : 0;
        const amt = rri >= 0 ? num(r[rri]) : (ti >= 0 && gi >= 0) ? num(r[ti]) - gr : ti >= 0 ? num(r[ti]) : rnd(num(r[ri]) + (di >= 0 ? num(r[di]) : 0));
        const o = m.get(c) || { total: 0, grade: 0, rows: 0, hasGrade: gi >= 0, dated: dti >= 0 };
        o.total += amt; o.grade += gr; o.rows++; m.set(c, o); n++;
      }
      note = `${sn}: ${n} rows, PCS amount from ${rri >= 0 ? 'Total Rate (Rounding)' : ti >= 0 ? 'TOTAL' + (gi >= 0 ? ' − Grade Salary' : '') : 'Total Rate + Direct Amount'}${gi >= 0 ? '; grade salary column present' : ''}`;
      if (m.size) out.push({ sn, map: m, note });
    }
    return out;
  }
  // Bus / Rent allowance lists: Emp Code, Paid days, fixed (per day / per month), earned
  function parseAllow(wb, kind, onlySheet) {
    const m = new Map();
    for (const sn of wb.SheetNames) {
      if (onlySheet && !onlySheet.test(sn)) continue;
      const rows = rowsOf(wb.Sheets[sn]); const hi = findHeader(rows, h => h.some(c => /EMP.*CODE|^CODE$/.test(c)) && h.some(c => /EARNED|FIXED|RATE/.test(c)));
      if (hi < 0) continue;
      const h = rows[hi].map(U), f = re => h.findIndex(c => re.test(c));
      const ci = f(/EMP.*CODE|^CODE$/), ei = f(/EARNED/), fi = h.findIndex(c => /FIXED|PER DAY|RATE/.test(c) && !/EARNED/.test(c)), pi = f(/PAID DAYS/);
      const perDay = fi >= 0 && /PER DAY/.test(h[fi]);
      for (const r of rows.slice(hi + 1)) { const c = nCode(r[ci]); if (!isCode(c)) continue; m.set(c, { fixed: fi >= 0 ? num(r[fi]) : 0, earned: ei >= 0 && S(r[ei]) !== '' ? num(r[ei]) : null, days: pi >= 0 ? num(r[pi]) : null, perDay }); }
    }
    return m;
  }

  // salary slab: revised salaries and the grade salary table (e.g. "Oct Salary Revised": A+ 18600, A 16800 ...)
  function parseSlab(wb) {
    const m = new Map();
    for (const sn of wb.SheetNames.filter(n => /slab|min(imum)? ?wage/i.test(n))) {
      const rows = rowsOf(wb.Sheets[sn]);
      rows.forEach((r, i) => r.forEach((c, j) => {
        const h = U(c);
        if (/REVISED/.test(h) && !/DIFF/.test(h)) for (const rr of rows.slice(i + 1)) { const v = rr[j]; if (typeof v === 'number' && v > 1000) { let nm = ''; for (let k = j - 1; k >= 0 && !nm; k--) if (typeof rr[k] === 'string' && /[A-Z]/i.test(rr[k])) nm = S(rr[k]); m.set(v, m.get(v) || nm); } }
        if (h === 'GRADE' && U(r[j + 1]) === 'SALARY') for (const rr of rows.slice(i + 1)) { if (!S(rr[j]) || typeof rr[j + 1] !== 'number') break; m.set(rr[j + 1], 'grade ' + S(rr[j])); }
      }));
    }
    return m;
  }

  function parsePrOT(wb) {
    const hrs = new Map(), imp = new Map();
    for (const sn of wb.SheetNames) {
      const rows = rowsOf(wb.Sheets[sn]); const hi = findHeader(rows, h => h.some(c => /^(EMP\.? ?)?CODE$/.test(c)) && h.some(c => /OT ?HOURS|OT ?HRS|IMPORT OT/.test(c)), 10);
      if (hi < 0) continue;
      const h = rows[hi].map(U), ci = h.findIndex(c => /^(EMP\.? ?)?CODE$/.test(c)), ii = h.findIndex(c => /IMPORT OT/.test(c)), oi = h.findIndex(c => /^OT ?(HOURS|HRS)$/.test(c));
      for (const r of rows.slice(hi + 1)) {
        const c = nCode(r[ci]); if (!isCode(c)) continue;
        if (ii >= 0 && S(r[ii]) !== '') imp.set(c, num(r[ii]));
        else if (oi >= 0 && S(r[oi]) !== '') hrs.set(c, TIME.test(S(r[oi])) || /^\d+:\d{2}/.test(S(r[oi])) ? hm(r[oi]) / 60 : num(r[oi]));
      }
    }
    return { hrs, imp };
  }

  // loan register (e.g. AppSheet export): month column, "EMI Paid By Surety" rows deducted from the codes named in Remarks
  function parseLoanApp(wb, month) {
    for (const sn of wb.SheetNames) {
      const rows = rowsOf(wb.Sheets[sn]); const hi = findHeader(rows, h => h.some(c => /EMP.*CODE/.test(c)) && h.some(c => /SURETY|PAYMENT CATEGORY/.test(c)));
      if (hi < 0) continue;
      const h = rows[hi].map(U), f = re => h.findIndex(c => re.test(c));
      const ci = h.findIndex(c => /^EMP.*CODE$/.test(c)), ei = f(/EMI/), mi = f(/^MONTH$/), pi = f(/PAYMENT CATEGORY/), ri = f(/REMARK/), s1 = f(/SURETY EMP CODE 1/), s2 = f(/SURETY EMP CODE 2/), a1 = f(/SURETY AMT EMP ?1/), a2 = f(/SURETY AMT EMP ?2/);
      const m = new Map(); const add = (c, v) => { c = nCode(String(c).split('-')[0]); if (isCode(c) && v) m.set(c, (m.get(c) || 0) + v); };
      const monOk = v => { if (mi < 0 || !month) return true; const t = U(v); if (!t) return false; return t.includes(`${month.y}-${String(month.m + 1).padStart(2, '0')}`) || (t.includes(MON3[month.m]) && t.includes(String(month.y))); };
      let n = 0, sur = 0, other = 0;
      for (const r of rows.slice(hi + 1)) {
        if (!isCode(nCode(r[ci]))) continue;
        if (!monOk(r[mi])) { other++; continue; }
        n++; const emi = num(r[ei]);
        if (pi >= 0 && /SURETY/.test(U(r[pi]))) {
          sur++; const parts = [...S(r[ri]).matchAll(/(?<!\d)(\d{3,6})\s*[- ]\s*[A-Za-z][^;,\/]*?-\s*([\d,]+(?:\.\d+)?)\s*\/-/g)];
          if (parts.length) parts.forEach(q => add(q[1], num(q[2])));
          else if ((a1 >= 0 && num(r[a1])) || (a2 >= 0 && num(r[a2]))) { if (s1 >= 0) add(r[s1], num(r[a1])); if (s2 >= 0) add(r[s2], num(r[a2])); }
          else add(r[ci], emi);
        } else add(r[ci], emi);
      }
      return { map: m, note: `${sn}: ${n} loans this month${sur ? `, ${sur} paid by surety (from Remarks)` : ''}${other ? `, ${other} rows of other months left out` : ''}` };
    }
    return null;
  }

  // ---------- designation matching ----------
  const ALIAS = [[/\bEXE\b/g, 'EXECUTIVE'], [/O\/P/g, 'OPERATOR'], [/\bOP\b/g, 'OPERATOR'], [/LOADMAN/g, 'LOAD MAN'], [/SPL M\/C/g, 'SPECIAL MACHINE'], [/\bASST\b/g, 'ASSISTANT'], [/\bAST\b/g, 'ASSISTANT']];
  function desMatch(form, reg) {
    let f = U(form), r = U(reg); ALIAS.forEach(([a, b]) => { f = f.replace(a, b); r = r.replace(a, b); });
    const nf = f.replace(/[^A-Z]/g, ''), nr = r.replace(/[^A-Z]/g, '');
    return nr.includes(nf) || nf.includes(nr);
  }

  // ---------- main run ----------
  function defaults() { return { wd: 0, otCeil: 21000, otDivisor: 26, otFactor: 1.5, longAbsent: 14, otCeilMode: 'auto', ptMode: 'auto', holRule: 'both', holidayText: '', scope: 'net', lwfOn: false, lwfAmt: 0, ptSlabs: { grt: [[3333, 0], [5000, 30], [7500, 80], [10000, 150], [12500, 230], [1e9, 260]], other: [[3333, 0], [5000, 20], [7500, 50], [10000, 120], [12500, 170], [1e9, 210]], rev: [[3333, 0], [5000, 30], [7500, 70], [10000, 130], [12500, 190], [1e9, 210]] }, ptBasis: 'efg', bonusOkTypes: ['OD'], lateExemptGrades: ['STAFF', 'EXE STAFF'], bonusAmt: 0, tol: 1, holidays: null, wageScope: 'mr', grades: [['MULTI SKILL', 22000], ['A+', 18600], ['A', 16800], ['B', 15250], ['C', 14250], ['D', 13250], ['TRAINING', 12500]], piShare: 0.6, pbShare: 0.4, prBase: 'efg', prOtFactor: 2, prOtBasis: 'auto', prBonusShortfall: 1000, prBonusAmt: 0 }; }

  async function run(files, userCfg, progress) {
    const cfg = Object.assign(defaults(), userCfg || {});
    const log = [], notes = [];
    const say = m => { if (progress) progress(m); };
    const byRole = {};
    files.forEach(f => { f.role = f.role || classify(f.name); (byRole[f.role] = byRole[f.role] || []).push(f); });
    const wbs = new Map();
    const getWB = async f => { if (!wbs.has(f.name)) { await new Promise(r => setTimeout(r, 0)); wbs.set(f.name, readBook(f.data)); } return wbs.get(f.name); };

    // salary registers
    say('Reading salary registers...');
    const regs = [];
    const allReg = [].concat(byRole.salreg || [], byRole.salreg_cur || [], byRole.salreg_prev || []);
    const baseOf = f => f.name.split('/').pop();
    for (const f of allReg) {
      if (/copy/i.test(baseOf(f)) && allReg.some(g => g !== f && !/copy/i.test(baseOf(g)))) { log.push({ file: f.name, note: 'Skipped duplicate "Copy" file' }); continue; }
      const p = parseSalReg(await getWB(f), baseOf(f)); if (p) { p.file = f.name; p.path = f.path || f.name; if (GRTRE.test(p.path)) p.rows.forEach(x => { x.grt = true; }); p.force = f.role === 'salreg_cur' ? 'cur' : f.role === 'salreg_prev' ? 'prev' : ''; regs.push(p); log.push({ file: f.name, note: `${p.rows.length} employees, ${p.month ? MONTHS[p.month.m] + ' ' + p.month.y : 'month ?'}${p.rows.some(x => x.wage === 'PR') ? ` (${p.rows.filter(x => x.wage === 'PR').length} PR)` : ''}${p.basicNote ? '; columns: ' + p.basicNote : ''}` }); }
    }
    const tplCodes = new Map();
    // a filled verification file (e.g. the PR format) also brings its own register: its employees are added
    // to the other registers of the same month (MR + PR in one zip); codes already in a register file are not added twice
    {
      const kOf = r => r.month ? r.month.y * 12 + r.month.m : 0;
      const top = regs.length ? Math.max(...regs.map(kOf)) : null;
      const have = new Set(); regs.filter(r => top === null || kOf(r) === top).forEach(r => r.rows.forEach(x => have.add(x.code)));
      for (const f of (byRole.template || [])) {
        const p = parseSalReg(await getWB(f), baseOf(f));
        if (!p || !p.rows.length) continue;
        if (p.rows.length < 5) { log.push({ file: f.name, note: `Template "Cur. Month SR" has only ${p.rows.length} row(s) - treated as a blank model, not a register` }); continue; }
        if (top !== null && p.month && kOf(p) !== top) { log.push({ file: f.name, note: `Register in the template is for ${MONTHS[p.month.m]} ${p.month.y}, not the current month - not used` }); continue; }
        const before = p.rows.length; p.rows = p.rows.filter(x => !have.has(x.code)); p.rows.forEach(x => have.add(x.code));
        if (!p.rows.length) { log.push({ file: f.name, note: `Template register: all ${before} employees are already in the register files` }); continue; }
        p.file = f.name; p.path = f.path || f.name; p.force = ''; p.month = p.month || (top !== null ? regs.find(r => kOf(r) === top).month : null); p.fromTemplate = true; regs.push(p); tplCodes.set(f.name, new Set(p.rows.map(x => x.code)));
        const npr = p.rows.filter(x => x.wage === 'PR').length;
        log.push({ file: f.name, note: `Register taken from the template's "Cur. Month SR" sheet: ${p.rows.length} employees${npr ? ` (${npr} PR)` : ''}${before > p.rows.length ? `, ${before - p.rows.length} already in register files` : ''}, ${p.month ? MONTHS[p.month.m] + ' ' + p.month.y : 'month ?'}` });
      }
    }
    if (!regs.length) throw new Error('No salary register found. Name the file like "Sal reg ..." or set its role.');
    const key = r => r.month ? r.month.y * 12 + r.month.m : 0;
    regs.sort((a, b) => key(b) - key(a));
    const topKey = key(regs[0]);
    let curRegs = regs.filter(r => key(r) === topKey), prevRegs = regs.filter(r => key(r) < topKey);
    if (regs.some(r => r.force === 'cur')) { curRegs = regs.filter(r => r.force === 'cur'); const ck = key(curRegs[0]); prevRegs = regs.filter(r => r.force === 'prev' || (!r.force && key(r) < ck)); prevRegs.sort((a, b) => (b.force === 'prev') - (a.force === 'prev')); }
    else if (regs.some(r => r.force === 'prev')) { prevRegs = regs.filter(r => r.force === 'prev'); curRegs = regs.filter(r => r.force !== 'prev'); if (!curRegs.length) throw new Error('Only a previous-month register was given. Add the current month register.'); }
    const month = curRegs[0].month || regs[0].month || cfg.month;
    if (!month) throw new Error('Could not find the salary month. The register title should say the month (for example "DECEMBER 2026"), or put it in the file name (for example "Sal reg Dec 2026.xlsx").');
    if (month.fromName) notes.push(`Salary month ${MONTHS[month.m]} ${month.y} taken from the file name (not found inside the register) - please confirm`);
    // site of each register: its folder (when every register sits in its own folder), else the file name without month / "sal reg" words
    const parentOf = r => { const a = r.path.split('/'); return a.length > 1 ? a[a.length - 2].trim() : ''; };
    const cleanName = n => n.replace(/(\.xlsx?|\.xlsm|\.csv)+$/i, '').replace(/[_\-.]+/g, ' ')
      .replace(/\b(SAL(ARY)?|REG(ISTER)?|MR|WAGES?|FOR|THE|MONTH|OF)\b/gi, ' ')
      .replace(/\b(JAN|FEB|MAR|APR|MAY|JUNE?|JULY?|AUG|SEPT?|OCT|NOV|DEC)[A-Z]*\b/gi, ' ').replace(/\b\d{1,4}\b/g, ' ').replace(/\s+/g, ' ').trim().toUpperCase();
    const parents = curRegs.map(parentOf);
    const oneFolder = new Set(parents).size === 1 && curRegs.length > 1;
    curRegs.forEach((r, i) => { r.site = ((!oneFolder && parents[i]) ? parents[i].toUpperCase() : cleanName(r.file.split('/').pop())) || ('SITE ' + (i + 1)); r.rows.forEach(x => { x.site = r.site; }); });
    // which sites each kind of file covers: a file inside a site's folder covers that site only; other files cover every site
    curRegs.forEach(r => { const locs = {}; r.rows.forEach(x => { const l = S(x.location); if (l) locs[l] = (locs[l] || 0) + 1; });
      if (Object.keys(locs).length >= 2) { r.rows.forEach(x => { if (S(x.location)) x.site = U(x.location); }); log.push({ file: r.file, note: `Sites from the LOCATION column: ${Object.entries(locs).map(([k, v]) => k + ' ' + v).join(', ')}` }); } });
    const siteNames = new Set(); curRegs.forEach(r => r.rows.forEach(x => siteNames.add(x.site)));
    const cov = {}; files.forEach(f => { const pp = (f.path || f.name).split('/'); const fo = pp.length > 1 ? pp[pp.length - 2].trim().toUpperCase() : ''; (cov[f.role] = cov[f.role] || new Set()).add(siteNames.has(fo) ? fo : '*'); });
    curRegs.forEach(r => { if (GRTRE.test(r.path || '') || GRTRE.test(r.site || '')) r.rows.forEach(x => { x.grt = true; }); });
    const cur = new Map(); curRegs.forEach(r => r.rows.forEach(x => { if (cur.has(x.code)) notes.push(`Duplicate employee code ${x.code} in salary registers`); cur.set(x.code, x); }));
    // site folders: with several sites in one zip (Factory / MW EBO ...), an employee uses the leave, muster, OT and late files of
    // his own register's folder; files of another folder are used only when his folder has no file of that kind (company-wide reports
    // often list other sites' employees too, so the same punch would otherwise be counted twice)
    const dirs = files.map(f => (f.path || f.name).split('/').slice(0, -1)); let common = 0;
    while (dirs.length && dirs.every(d => d.length > common && d[common] === dirs[0][common])) common++;
    const grpOf = path => U(String(path || '').split('/').slice(0, -1)[common] || '');
    curRegs.forEach(r => r.rows.forEach(x => { x.grp = grpOf(r.path); }));
    const rgCache = {}; const roleGrps = role => rgCache[role] || (rgCache[role] = new Set((byRole[role] || []).map(f => grpOf(f.path || f.name))));
    const okFor = (role, code, g) => { const x = cur.get(code); if (!x || !x.grp) return true; return !roleGrps(role).has(x.grp) || g === x.grp; };
    let prev = null;
    if (prevRegs.length) { prev = new Map(); prevRegs[0].rows.forEach(x => prev.set(x.code, { des: x.des, fg: x.fg, name: x.name })); prevRegs.slice(1).filter(r => r.force === prevRegs[0].force && key(r) === key(prevRegs[0])).forEach(r => r.rows.forEach(x => prev.set(x.code, { des: x.des, fg: x.fg, name: x.name }))); }
    let tref = { fList: new Set(), prev: null };
    // every template (MR format, PR format ...) adds its previous-month list and OT F-list
    for (const f of (byRole.template || [])) {
      const t = parseTemplateRef(await getWB(f));
      t.fList.forEach(c => tref.fList.add(c));
      if (t.prev) { tref.prev = tref.prev || new Map(); t.prev.forEach((v, k) => { if (!tref.prev.has(k)) tref.prev.set(k, v); }); }
      log.push({ file: f.name, note: `Template: previous month list ${t.prev ? t.prev.size : 0} employees; OT F-list ${t.fList.size} employees` });
    }
    if (!prev && tref.prev) prev = tref.prev; else if (prev && tref.prev) tref.prev.forEach((v, k) => { if (!prev.has(k)) prev.set(k, v); });
    if (!prev) notes.push('Previous month data not found - designation / fixed gross comparison skipped');
    regs.forEach(r => { if (r.fList && r.fList.size) { r.fList.forEach(c => tref.fList.add(c)); log.push({ file: r.file, note: `OT F-list sheet: ${r.fList.size} employees (OT at single rate, no fixed-gross ceiling)` }); } });

    const dim = new Date(Date.UTC(month.y, month.m + 1, 0)).getUTCDate();
    const days = Array.from({ length: dim }, (_, i) => new Date(Date.UTC(month.y, month.m, i + 1)));
    const isSun = d => d.getUTCDay() === 0;
    // attendance bonus amount: most common register value, separately for MR (750) and PR (1500)
    const modeBonus = (w, d) => { const c = {}; cur.forEach(x => { if ((x.wage || 'MR') === w && x.bonus > 0) c[x.bonus] = (c[x.bonus] || 0) + 1; }); const b = Object.entries(c).sort((a, b) => b[1] - a[1])[0]; return b ? +b[0] : d; };
    if (!cfg.bonusAmt) cfg.bonusAmt = modeBonus('MR', 750);
    if (!cfg.prBonusAmt) cfg.prBonusAmt = modeBonus('PR', 1500);

    // leave
    say('Reading leave reports...');
    let leaveRecs = []; const leaveInfo = [];
    for (const f of (byRole.leave || [])) { const p = parseLeave(await getWB(f)); leaveInfo.push(`${f.name}: ${p.raw.length} raw records${p.flat.length > p.raw.length ? ', ' + p.flat.length + ' in all-sites working sheet (used)' : ''}`); leaveRecs = leaveRecs.concat(p.recs.map(r => Object.assign(r, { grp: grpOf(f.path || f.name) }))); log.push({ file: f.name, note: `${p.recs.length} leave records used (raw ${p.raw.length}, working ${p.flat.length})` }); }
    leaveRecs = leaveRecs.filter(r => okFor('leave', r.code, r.grp));
    const seen = new Set(); leaveRecs = leaveRecs.filter(r => { const k = r.code + '|' + iso(r.date) + '|' + r.type + '|' + r.cat; if (seen.has(k)) return false; seen.add(k); return true; });
    const leaveBy = new Map(); leaveRecs.forEach(r => { if (!leaveBy.has(r.code)) leaveBy.set(r.code, []); leaveBy.get(r.code).push(r); });
    const monthLeave = r => r.date.getUTCFullYear() === month.y && r.date.getUTCMonth() === month.m;

    // new join + muster
    const nj = new Map(); for (const f of (byRole.newjoin || [])) { const m = parseNewJoin(await getWB(f)); m.forEach((v, k) => nj.set(k, v)); log.push({ file: f.name, note: `${m.size} new joinees` }); }
    for (const f of (byRole.master || [])) { const m = parseNewJoin(await getWB(f)); let n = 0; m.forEach((v, k) => { if (v.doj.getUTCFullYear() === month.y && v.doj.getUTCMonth() === month.m && !nj.has(k)) { nj.set(k, v); n++; } }); cov.newjoin = cov.newjoin || new Set(); (cov.master || []).forEach(sc => cov.newjoin.add(sc)); log.push({ file: f.name, note: `Employee master: ${m.size} employees, ${n} joined in ${MONTHS[month.m]} ${month.y} (used as new joiners)` }); }
    const muster = new Map(); for (const f of (byRole.muster || [])) { const m = parseMuster(await getWB(f), month, new Set(cur.keys())); const g = grpOf(f.path || f.name); m.forEach((v, k) => { if (okFor('muster', k, g) && !muster.has(k)) muster.set(k, v); }); log.push({ file: f.name, note: `${m.size} muster rows` }); }
    // holidays typed in the tool (e.g. "8/11, 9/11"); dates outside the salary month are ignored
    if (S(cfg.holidayText)) {
      const pre = `${month.y}-${String(month.m + 1).padStart(2, '0')}-`; const outM = [];
      cfg.holidays = S(cfg.holidayText).split(/[,;\s]+/).filter(Boolean).map(t => { const q = t.split(/[\/\-.]/).map(Number); if (!q[0]) return null; const d = q[0] > 31 ? new Date(Date.UTC(q[0], q[1] - 1, q[2])) : new Date(Date.UTC(q[2] ? (q[2] < 100 ? 2000 + q[2] : q[2]) : month.y, q[1] ? q[1] - 1 : month.m, q[0])); return isNaN(d) ? null : iso(d); }).filter(Boolean).filter(d => d.startsWith(pre) || (outM.push(d), false));
      log.push({ file: '(settings)', note: `Holidays entered: ${cfg.holidays.join(', ') || 'none'}${outM.length ? ` (ignored, not in ${MONTHS[month.m]}: ${outM.join(', ')})` : ''}; holiday pay rule: ${({ both: 'present before / after + long absence', sandwich: 'present before / after', long: 'long absence', none: 'always paid' })[cfg.holRule] || cfg.holRule}` });
    }
    // holidays are found per site: a day is a holiday for a site when most of that site's muster rows show "H"
    const hol = new Set(); const holBy = new Map();
    if (cfg.holidays) cfg.holidays.forEach(d => hol.add(d)); else if (muster.size) {
      const groups = new Map(); muster.forEach((v, c) => { const x = cur.get(c); const st = x ? x.site : ''; if (!groups.has(st)) groups.set(st, []); groups.get(st).push(v); });
      groups.forEach((list, st) => { const hs = new Set(); for (let i = 0; i < dim; i++) { const h = list.filter(v => v.tokens[i] === 'H').length; if (h / list.length > 0.6) hs.add(iso(days[i])); } holBy.set(st, hs); });
    }
    const holOf = x => cfg.holidays ? hol : (holBy.get(x.site) || holBy.get('') || hol);
    cfg.holidaysUsed = cfg.holidays ? [...hol] : [...holBy.entries()].filter(([st]) => st).map(([st, hs]) => `${st}: ${[...hs].join(', ') || 'none'}`);
    if (!cfg.holidaysUsed.length && hol.size) cfg.holidaysUsed = [...hol];

    // OT / late
    say('Reading OT and late reports...');
    let otRecs = [], lateRecs = [];
    for (const f of (byRole.ot || [])) { const p = parseGeneric(await getWB(f), 'ot'); const g = grpOf(f.path || f.name); otRecs = otRecs.concat(p.recs.filter(r => okFor('ot', r.code, g))); log.push({ file: f.name, note: `${p.recs.length} OT rows` }); }
    for (const f of (byRole.late || [])) { const p = parseGeneric(await getWB(f), 'late'); const g = grpOf(f.path || f.name); lateRecs = lateRecs.concat(p.recs.filter(r => okFor('late', r.code, g))); log.push({ file: f.name, note: `${p.recs.length} late rows` }); }
    const otMin = sumBy(otRecs), lateMin = sumBy(lateRecs); const otGiven = new Map(); let otFromTemplate = false;

    // deductions
    say('Reading deduction, loan, bank files...');
    let sd = { rows: new Map(), imp: new Map(), nps: new Map(), tds: new Map(), other: new Map(), cols: {} };
    for (const f of (byRole.saldeduct || [])) { const p = parseSalDeduct(await getWB(f)); p.rows.forEach((v, k) => sd.rows.set(k, v)); p.imp.forEach((v, k) => sd.imp.set(k, v)); p.nps.forEach((v, k) => sd.nps.set(k, v)); p.tds.forEach((v, k) => sd.tds.set(k, v)); p.other.forEach((v, k) => sd.other.set(k, v)); Object.assign(sd.cols, p.cols); log.push({ file: f.name, note: `Deduction rows ${p.rows.size}, import ${p.imp.size}, NPS ${p.nps.size}, TDS ${p.tds.size}, other ${p.other.size}` + (Object.keys(p.cols).length ? `; also carries ${Object.keys(p.cols).map(k => ({ loan: 'loan', adv: 'advance', late: 'late amount' })[k]).join(', ')} columns` : '') }); }
    for (const role of ['nps', 'tds']) for (const f of (byRole[role] || [])) { const wb = await getWB(f); const rows = rowsOf(wb.Sheets[wb.SheetNames[0]]); rows.forEach(r => { for (let i = 0; i + 2 < r.length; i++) if (isCode(r[i]) && /[A-Za-z]/.test(S(r[i + 1])) && num(r[i + 2]) > 0) { sd[role].set(nCode(r[i]), { name: S(r[i + 1]), amt: num(r[i + 2]) }); break; } }); log.push({ file: f.name, note: role.toUpperCase() + ' list loaded' }); }
    const loanSrc = {};
    for (const [role, prefs] of [['advance', [/ADVANCE/, /AMOUNT/, /PER ?MONTH/]], ['suspense', [/PER ?MONTH/, /EMI/, /AMOUNT/]], ['loan', [/EMI/, /PER ?MONTH/, /AMOUNT/]]]) {
      loanSrc[role] = null;
      for (const f of (byRole[role] || [])) { const wbL = await getWB(f); const p = (role === 'loan' && parseLoanApp(wbL, month)) || parseCodeAmount(wbL, prefs, month); loanSrc[role] = loanSrc[role] || new Map(); p.map.forEach((v, k) => loanSrc[role].set(k, (loanSrc[role].get(k) || 0) + v)); log.push({ file: f.name, note: `${role}: ${p.map.size} employees (${p.note})` }); }
    }
    // sites that keep loan and advance in the deduction summary (e.g. "LATE DEDUCTION" sheet with LOAN / CANTEEN / LATE / ADVANCE)
    if (sd.cols.loan || sd.cols.adv) {
      const from = k => { const m = new Map(); sd.rows.forEach((v, c) => { if (v[k]) m.set(c, v[k]); }); return m; };
      // add the summary amounts for employees the loan / advance files do not cover (other sites); files win where both exist
      const merge = (role, k) => { if (!sd.cols[k]) return; const src = from(k); const tgt = loanSrc[role] || new Map(); const inAny = c => ['loan', 'advance', 'suspense'].some(r => loanSrc[r] && loanSrc[r].has(c)); src.forEach((v, c) => { if (!inAny(c)) tgt.set(c, (tgt.get(c) || 0) + v); }); loanSrc[role] = tgt; };
      const had = { loan: !!loanSrc.loan, advance: !!loanSrc.advance, suspense: !!loanSrc.suspense };
      merge('loan', 'loan'); merge('advance', 'adv');
      if (!loanSrc.suspense) loanSrc.suspense = new Map();
      ['loan', 'advance', 'suspense'].forEach(r => { cov[r] = cov[r] || new Set(); (cov.saldeduct || []).forEach(sc => cov[r].add(sc)); });
      notes.push('Loan / advance also taken from the salary deduction summary (LOAN / ADVANCE columns)' + (!had.suspense ? '; no suspense file, suspense taken as 0' : ''));
    }
    let bank = [];
    const bankFiles = (byRole.bank && byRole.bank.length) ? byRole.bank : (byRole.bankpart || []);
    for (const f of bankFiles) { const p = parseBank(await getWB(f)); const have = new Set(bank.map(b => b.code + '|' + b.amt)); const dup = p.filter(b => have.has(b.code + '|' + b.amt)).length;
      if (p.length && bank.length && dup >= 0.8 * p.length) { log.push({ file: f.name, note: `${p.length} bank payment rows - the same payments are already in another bank file, not added again` }); continue; }
      bank = bank.concat(p); log.push({ file: f.name, note: `${p.length} bank payment rows` }); }
    const attB = new Map(); for (const f of (byRole.attbonus || [])) { parseAttBonus(await getWB(f)).forEach((v, k) => attB.set(k, v)); }
    let fix = null; for (const f of (byRole.fixation || [])) { fix = fix || new Map(); parseFixation(await getWB(f)).forEach((v, k) => fix.set(k, v)); log.push({ file: f.name, note: `${fix.size} fixation entries` }); }
    const onduty = []; for (const f of (byRole.onduty || [])) onduty.push(...parseOnDuty(await getWB(f)));
    // piece rate: PCS summary, bus and rent lists (own files, or the filled sheets of the PR template)
    (byRole.gradesal || []).forEach(f => log.push({ file: f.name, note: 'Grade salary working (PR) - kept for reference; PR pay is checked from the register, PCS summary, OT and bus / rent files' }));
    const prOT = { hrs: new Map(), imp: new Map() };
    for (const f of (byRole.prot || [])) { const q = parsePrOT(await getWB(f)); q.hrs.forEach((v, k) => prOT.hrs.set(k, v)); q.imp.forEach((v, k) => prOT.imp.set(k, v)); log.push({ file: f.name, note: `Piece-rate OT: hours for ${q.hrs.size} employees, imported (changed) OT hours for ${q.imp.size}` }); }
    const pcsBy = new Map(), busBy = new Map(), rentBy = new Map(), slab = new Map(), tplLoan = new Set(), tplProv = new Set(), tplPcs = new Set();
    for (const f of (byRole.slab || [])) { const sm = parseSlab(await getWB(f)); sm.forEach((v, k) => slab.set(k, v)); log.push({ file: f.name, note: `Salary slab: ${sm.size} revised salaries / grade salaries` }); }
    const addPCS = (p, file) => { p.map.forEach((v, k) => { const o = pcsBy.get(k); if (o) { o.total += v.total; o.grade += v.grade; o.rows += v.rows; } else pcsBy.set(k, v); }); if (p.map.size) log.push({ file, note: `PCS rate: ${p.map.size} employees (${p.note})` }); };
    {
      const srcs = (byRole.pcs || []).length ? byRole.pcs : (byRole.pcsdet || []);
      const cand = []; for (const f of srcs) (parsePCSSheets(await getWB(f), month)).forEach(x => cand.push(Object.assign(x, { file: f.name, det: f.role === 'pcsdet' })));
      // how many PR employees' production incentive + performance bonus agree with this PCS data (excess over earned fixed gross, less OT)
      const fitOf = m => { let n = 0; m.forEach((v, c) => { const x = cur.get(c); if (!x || !(x.pi + x.pb > 0 || v.total > 0)) return; const ex = Math.max(v.total - x.efg, 0); const bal = ex - Math.min(x.ot, ex); if (Math.abs(x.pi + x.pb - bal) <= 2) n++; }); return n; };
      const overlap = (a, b) => { let k = 0; a.forEach((v, c) => { if (b.has(c)) k++; }); return k >= 0.6 * Math.min(a.size, b.size); };
      // date-wise detail sheets (several rows per employee and day) are parts of one month: they are added, not compared
      const groups = []; cand.forEach(x => { const g = !x.det && groups.find(g => g.some(y => !y.det && overlap(x.map, y.map))); if (g) g.push(x); else groups.push([x]); });
      groups.forEach(g => {
        let use = g[0];
        if (g.length > 1) { g.forEach(x => { x.fit = fitOf(x.map); }); use = g.slice().sort((a, b) => b.fit - a.fit || b.map.size - a.map.size)[0];
          log.push({ file: use.file, note: `PCS rate: ${g.length} files / sheets hold the same employees - used "${use.file.split('/').pop()} › ${use.sn}" (matches the register incentive for ${use.fit}); not added: ${g.filter(x => x !== use).map(x => `${x.file.split('/').pop()} › ${x.sn} (${x.fit})`).join(', ')}` }); }
        addPCS({ map: use.map, note: use.note }, use.file);
      });
    }
    // date-wise PCS detail files: only when there is no summary (the summary already holds the same amounts)
    if ((byRole.pcs || []).length) (byRole.pcsdet || []).forEach(f => log.push({ file: f.name, note: 'PCS details not added - the PCS rate summary is used' }));
    for (const f of (byRole.bus || [])) { const m = parseAllow(await getWB(f), 'bus'); m.forEach((v, k) => busBy.set(k, v)); log.push({ file: f.name, note: `Bus allowance: ${m.size} employees` }); }
    for (const f of (byRole.rent || [])) { const m = parseAllow(await getWB(f), 'rent'); m.forEach((v, k) => rentBy.set(k, v)); log.push({ file: f.name, note: `Rent allowance: ${m.size} employees` }); }
    for (const f of (byRole.template || [])) {
      const wb = await getWB(f);
      const sm = parseSlab(wb); sm.forEach((v, k) => slab.set(k, v)); if (sm.size) log.push({ file: f.name, note: `Salary slab: ${sm.size} revised salaries / grade salaries` });
      if (!(byRole.pcs || []).length) { const pp = parsePCS(wb, month, /pcs|piece/i); if (pp.map.size) { tplProv.add('pcs'); pp.map.forEach((v, k) => tplPcs.add(k)); } addPCS(pp, f.name); }
      if (!(byRole.bus || []).length) { const m = parseAllow(wb, 'bus', /^\s*bus\s*$/i); m.forEach((v, k) => busBy.set(k, v)); if (m.size) log.push({ file: f.name, note: `Bus sheet: ${m.size} employees` }); }
      if (!(byRole.rent || []).length) { const m = parseAllow(wb, 'rent', /^\s*rent\s*$/i); m.forEach((v, k) => rentBy.set(k, v)); if (m.size) log.push({ file: f.name, note: `Rent sheet: ${m.size} employees` }); }
      // filled template sheets (OT / Loan / Bank List) are used only for the employees of that template's own register
      const own = tplCodes.get(f.name) || new Set();
      const sheetRows = re => { const n = wb.SheetNames.find(x => re.test(x)); return n ? rowsOf(wb.Sheets[n]) : null; };
      const lr = sheetRows(/^\s*loan\s*$/i);
      if (lr) {
        const hi = lr.findIndex((r, i) => i < 5 && r.some(c => /EMP.*CODE/.test(U(c)))); if (hi >= 0) {
          const h = lr[hi].map(U), ci = h.findIndex(c => /EMP.*CODE/.test(c)), cols = { advance: h.findIndex(c => /ADV/.test(c)), suspense: h.findIndex(c => /SUSP/.test(c)), loan: h.findIndex(c => /^LOAN/.test(c)) };
          const inFiles = c => !own.has(c) || ['loan', 'advance', 'suspense'].some(rl => loanSrc[rl] && loanSrc[rl].has(c) && !tplLoan.has(c));
          let nn = 0; Object.entries(cols).forEach(([role, ai]) => { if (ai < 0) return; const m = loanSrc[role] || new Map(); lr.slice(hi + 1).forEach(r => { const c = nCode(r[ci]); if (!isCode(c) || inFiles(c)) return; tplLoan.add(c); if (num(r[ai])) m.set(c, (m.get(c) || 0) + num(r[ai])); nn++; }); loanSrc[role] = m; });
          if (nn) ['loan', 'advance', 'suspense'].forEach(r => tplProv.add(r)); log.push({ file: f.name, note: `Loan sheet: advance / suspense / loan for ${Math.round(nn / 3)} employees` });
        }
      }
      const or = sheetRows(/^\s*ot\s*$/i);
      if (or) {
        const hi = or.findIndex((r, i) => i < 5 && r.some(c => /^CODE$/.test(U(c)))); if (hi >= 0) {
          const h = or[hi].map(U), ci = h.indexOf('CODE'), mi = h.findIndex(c => /TOTAL MIN|MINS?$/.test(c)), gi = h.findIndex(c => /GIVEN/.test(c)), fi = h.indexOf('CODE', ci + 1);
          const fromReport = new Set(otRecs.map(x => x.code));
          let nn = 0; or.slice(hi + 1).forEach(r => { const c = nCode(r[ci]); if (isCode(c) && own.has(c) && !fromReport.has(c)) { if (mi >= 0 && num(r[mi])) { otMin.set(c, (otMin.get(c) || 0) + num(r[mi])); nn++; } if (gi >= 0 && S(r[gi]) !== '') otGiven.set(c, (otGiven.get(c) || 0) + num(r[gi])); } if (fi >= 0) { const fc = nCode(r[fi]); if (isCode(fc)) tref.fList.add(fc); } });
          if (nn || otGiven.size) { otFromTemplate = true; tplProv.add('ot'); log.push({ file: f.name, note: `OT sheet: minutes for ${nn} employees${otGiven.size ? ', given amount for ' + otGiven.size : ''}` }); }
        }
      }
      { const inBank = new Set(bank.map(x => x.code)); const b = own.size ? parseBank(wb, /bank/i).filter(x => !inBank.has(x.code) && own.has(x.code)) : []; if (b.length) { bank.push(...b); tplProv.add('bank'); log.push({ file: f.name, note: `Bank List sheet: ${b.length} payment rows not in the bank files` }); } }
      // PR units from the template's Help sheet (Unit -> Wage Type)
      const hs = wb.SheetNames.find(n => /^help$/i.test(n)); if (hs) rowsOf(wb.Sheets[hs]).forEach(r => { r.forEach((c, i) => { if (U(r[i + 1]) === 'PR' && S(c) && U(c) !== 'UNIT') { const u = U(c); cur.forEach(x => { if (U(x.unit) === u && !x.wageFixed) x.wage = 'PR'; }); } }); });
    }
    if (!(userCfg && userCfg.bonusAmt)) cfg.bonusAmt = modeBonus('MR', 750);
    if (!(userCfg && userCfg.prBonusAmt)) cfg.prBonusAmt = modeBonus('PR', 1500);
    // wage type to verify: MR only (default), PR only, or both - the others are left out of the run
    {
      const keep = x => cfg.wageScope === 'all' || (cfg.wageScope === 'pr' ? x.wage === 'PR' : x.wage !== 'PR');
      const out = [...cur.values()].filter(x => !keep(x));
      out.forEach(x => cur.delete(x.code));
      if (out.length) log.push({ file: '(registers)', note: `${out.length} ${cfg.wageScope === 'pr' ? 'MR' : 'PR'} employees left out (verifying ${cfg.wageScope === 'pr' ? 'PR only' : 'MR only'})` });
      if (!cur.size) throw new Error(cfg.wageScope === 'pr' ? 'No PR employees found. Choose "MR only" or "MR + PR", or add the PR register / PR verification file.' : 'No MR employees found. Choose "PR only" or "MR + PR".');
    }
    // working days (non-security): typed in the tool, or found per site from the register - the value for which
    // fixed components ÷ working days × paid days (rounded per component) gives the register's earned fixed gross for most employees
    const wdBySite = new Map(), wdTyped = +cfg.wd > 0;
    if (!wdTyped) {
      const bySt = new Map(); cur.forEach(x => { if (/SECURITY/i.test(x.des) || /SECURITY/i.test(x.grade) || !(x.days > 0) || !(x.efg > 0)) return; if (!bySt.has(x.site)) bySt.set(x.site, []); bySt.get(x.site).push(x); });
      bySt.forEach((xs, st) => {
        let best = null; for (let w = 20; w <= dim; w++) { let n = 0; xs.forEach(x => { const e = [x.fBasic, x.fHra, x.fWash, x.fOther].reduce((a, c) => a + rnd(c / w * x.days), 0); if (Math.abs(e - x.efg) <= cfg.tol) n++; }); if (!best || n > best.n || (n === best.n && w === 27)) best = { w, n }; }
        wdBySite.set(st, best.w); log.push({ file: '(working days)', note: `${st || 'all'}: ${best.w} working days (auto - earned fixed gross matches the register for ${best.n} of ${xs.length} employees)` });
      });
      const cnt = {}; wdBySite.forEach(w => { cnt[w] = (cnt[w] || 0) + 1; }); const top = Object.entries(cnt).sort((a, b) => b[1] - a[1])[0];
      cfg.wd = top ? +top[0] : 27; cfg.wdAuto = true; cfg.wdBySite = [...wdBySite.entries()].map(([st, w]) => `${st}: ${w}`);
    } else {
      log.push({ file: '(working days)', note: `${cfg.wd} working days (entered in the tool) for every site` });
      // typed value that does not fit the register: say which value fits (the typed value is still used)
      const bySt = new Map(); cur.forEach(x => { if (/SECURITY/i.test(x.des) || /SECURITY/i.test(x.grade) || !(x.days > 0) || !(x.efg > 0)) return; if (!bySt.has(x.site)) bySt.set(x.site, []); bySt.get(x.site).push(x); });
      const fit = (xs, w) => xs.filter(x => Math.abs([x.fBasic, x.fHra, x.fWash, x.fOther].reduce((a, c) => a + rnd(c / w * x.days), 0) - x.efg) <= cfg.tol).length;
      bySt.forEach((xs, st) => { const t = fit(xs, cfg.wd); let bw = cfg.wd, bn = t; for (let w = 20; w <= dim; w++) { const n = fit(xs, w); if (n > bn) { bn = n; bw = w; } }
        if (bw !== cfg.wd && t < xs.length * 0.5) notes.push(`WORKING DAYS: ${cfg.wd} entered, but ${st}'s register fits ${bw} days (${bn} of ${xs.length} employees; ${cfg.wd} fits only ${t}). Clear the "Working days" box (auto) or enter ${bw}, then verify again.`); });
    }
    const wdOf = x => wdBySite.get(x.site) || cfg.wd;
    { const g = [...cur.values()].filter(x => cfg.ptMode === 'grt' || (cfg.ptMode !== 'other' && x.grt)); const bySt = {}; g.forEach(x => { bySt[x.site] = (bySt[x.site] || 0) + 1; }); log.push({ file: '(PT)', note: cfg.ptMode === 'grt' || cfg.ptMode === 'other' ? `PT slab forced: ${cfg.ptMode === 'grt' ? 'GRT' : 'other sites'} for all employees` : `GRT PT slab: ${g.length} employees${g.length ? ' (' + Object.entries(bySt).map(([k, v]) => k + ' ' + v).join(', ') + ')' : ''} ("GRT" in the file / folder / zip name, site or LOCATION column); other sites: best-fit slab per site, see below` }); }
    // PR grade salary table (editable in the tool): each grade's fixed gross; also counts as a revised salary for the fixed-gross check
    const gradeBy = new Map((cfg.grades || []).filter(g => g && S(g[0]) && +g[1] > 0).map(g => [+g[1], S(g[0])]));
    gradeBy.forEach((n, v) => slab.set(v, 'grade ' + n));
    if (gradeBy.size) log.push({ file: '(settings)', note: 'PR grade salary table: ' + [...gradeBy].map(([v, n]) => `${n} ${v}`).join(', ') });
    const prCount = [...cur.values()].filter(x => x.wage === 'PR').length;
    if (prCount) log.push({ file: '(registers)', note: `${prCount} piece-rate (PR) employees, ${cur.size - prCount} month-rate (MR)` });
    const sources = { leave: leaveRecs.length > 0, muster: muster.size > 0, ot: otRecs.length > 0 || otFromTemplate, late: lateRecs.length > 0, saldeduct: sd.rows.size > 0, advance: !!loanSrc.advance, suspense: !!loanSrc.suspense, loan: !!loanSrc.loan, bank: bank.length > 0, pcs: pcsBy.size > 0, bus: busBy.size > 0, rent: rentBy.size > 0, newjoin: nj.size > 0 || !!(byRole.master || []).length, fixation: !!fix, prev: !!prev, template: !!(byRole.template && byRole.template.length) };
    const missing = []; if (!sources.leave) missing.push('Leave report'); if (!sources.muster) missing.push('Muster roll'); if (!sources.ot) missing.push('OT report'); if (!sources.late) missing.push('Late report'); if (!sources.saldeduct) missing.push('Salary deduction'); if (!sources.advance) missing.push('Salary advance file'); if (!sources.suspense) missing.push('Suspense file'); if (!sources.loan) missing.push('Loan file'); if (!sources.bank) missing.push('All bank list'); if (!sources.newjoin) missing.push('New joinee report'); if (!sources.fixation) missing.push('Fixation data (CSV) - forms PDF cannot be read automatically'); if (!sources.prev) missing.push('Previous month register'); if (prCount && !sources.pcs) missing.push('PCS rate summary (PR employees)');

    // TDS names -> codes (when TDS file has names only the code col still holds emp no)
    const codeByName = new Map(); cur.forEach(x => codeByName.set(normName(x.name), x.code));

    // ---------- verification ----------
    say('Verifying ' + cur.size + ' employees...');
    const flags = []; const emps = [];
    const add = (x, check, sev, sr, ver, msg, extra) => flags.push(Object.assign({ code: x.code, name: x.name, site: x.site, wage: x.wage, unit: x.unit, des: x.des, check, sev, sr, ver, diff: (typeof sr === 'number' && typeof ver === 'number') ? Math.round((sr - ver) * 100) / 100 : null, msg }, extra || {}));
    const sevByAmt = amt => Math.abs(amt) >= 100 ? 'critical' : 'review';
    // PT rule per site: which slab table and which basis (earned fixed gross, or gross pay − OT).
    // Auto = the table / basis that agrees with most of the site's register PT; GRT employees always use the GRT table unless forced.
    const PTN = { grt: 'GRT', other: 'other sites', rev: 'other sites (revised)' }, PTB = { efg: 'earned fixed gross', gpot: 'gross pay − OT' };
    const slabOf = t => (cfg.ptSlabs[t] || cfg.ptSlabs.other).slice().sort((a, b) => a[0] - b[0]);
    const ptLook = (t, b) => { const sl = slabOf(t); return (sl.find(q => b <= q[0]) || sl[sl.length - 1])[1]; };
    const ptBase = (bs, x) => bs === 'efg' ? x.efg : x.gp - x.ot;
    const ptRule = new Map();
    { const groups = new Map(); cur.forEach(x => { const g = cfg.ptMode === 'grt' || cfg.ptMode === 'other' || cfg.ptMode === 'rev' ? 'ALL' : x.site + (x.grt && !/GRT/i.test(x.site) ? ' · GRT' : ''); if (!groups.has(g)) groups.set(g, []); groups.get(g).push(x); });
      groups.forEach((xs, g) => {
        const tables = cfg.ptMode === 'grt' ? ['grt'] : cfg.ptMode === 'other' ? ['other'] : cfg.ptMode === 'rev' ? ['rev'] : xs[0].grt ? ['grt'] : ['other', 'rev'];
        const bases = cfg.ptBasis === 'efg' || cfg.ptBasis === 'gpot' ? [cfg.ptBasis] : ['gpot', 'efg'];
        let best = null; tables.forEach(t => bases.forEach(bs => { const n = xs.filter(x => ptLook(t, ptBase(bs, x)) === x.pt).length; if (!best || n > best.n) best = { t, bs, n }; }));
        best.of = xs.length; best.label = `${PTN[best.t]} slab on ${PTB[best.bs]}`; xs.forEach(x => ptRule.set(x.code, best));
        log.push({ file: '(PT)', note: `${g === 'ALL' ? 'All employees' : g}: ${best.label} (${cfg.ptMode === 'auto' ? 'auto - ' : ''}${best.n} of ${xs.length} match the register)` });
      }); }
    // PR OT hours: imported (changed) hours, else whole hours of the piece-rate OT report; PR OT rate basis: fixed basic or fixed gross
    const prHours = x => prOT.imp.has(x.code) ? { h: prOT.imp.get(x.code), src: 'imported OT hours ' + prOT.imp.get(x.code) } : prOT.hrs.has(x.code) ? { h: Math.floor(prOT.hrs.get(x.code) + 1e-9), raw: prOT.hrs.get(x.code), src: `OT hours ${Math.floor(prOT.hrs.get(x.code) + 1e-9)} (whole hours of ${Math.round(prOT.hrs.get(x.code) * 100) / 100})` } : null;
    let prOtBasis = cfg.prOtBasis === 'fb' || cfg.prOtBasis === 'fg' ? cfg.prOtBasis : null;
    if (!prOtBasis) {
      const cand = [...cur.values()].filter(x => x.wage === 'PR' && x.ot > 0);
      const amt = (x, b) => { const ph = prHours(x); const hrsV = ph ? ph.h : (otMin.get(x.code) || 0) / 60; return rnd(hrsV * (b === 'fb' ? x.fBasic : x.fg) / cfg.otDivisor / 8 * (tref.fList.has(x.code) ? 1 : cfg.prOtFactor)); };
      const nb = cand.filter(x => Math.abs(amt(x, 'fb') - x.ot) <= cfg.tol).length, ng = cand.filter(x => Math.abs(amt(x, 'fg') - x.ot) <= cfg.tol).length;
      prOtBasis = nb > ng ? 'fb' : 'fg';
      if (cand.length) log.push({ file: '(PR OT)', note: `PR OT rate on ${prOtBasis === 'fb' ? 'fixed basic' : 'fixed gross'} ÷ ${cfg.otDivisor} ÷ 8 × ${cfg.prOtFactor} (auto - matches ${Math.max(nb, ng)} of ${cand.length} PR employees with OT; the other basis ${Math.min(nb, ng)})` });
    }
    // MR OT above the fixed-gross ceiling: per site, follow the register (paid at the normal rate, or not paid)
    const otCeilOff = new Set();
    { const by = {}; cur.forEach(x => { if (x.wage === 'PR' || x.fg <= cfg.otCeil || tref.fList.has(x.code)) return; const m = otMin.get(x.code) || 0; if (!m) return; const amt = rnd(m / 60 * rnd(x.fBasic / cfg.otDivisor / 8 * cfg.otFactor)); const b = by[x.site] = by[x.site] || { paid: 0, not: 0 }; if (x.ot > 0 && Math.abs(x.ot - amt) <= cfg.tol) b.paid++; else if (x.ot === 0) b.not++; });
      Object.entries(by).forEach(([st, b]) => { if (cfg.otCeilMode === 'off' || (cfg.otCeilMode !== 'on' && b.paid > b.not)) otCeilOff.add(st); log.push({ file: '(OT)', note: `${st}: fixed gross above ₹${cfg.otCeil} - register pays OT for ${b.paid}, not for ${b.not} -> ${otCeilOff.has(st) ? 'OT checked at the normal rate (no ceiling)' : 'no OT above the ceiling'}` }); }); }
    // late deduction above the fixed-gross ceiling: per site, follow the register (deducted, or exempt)
    const lateCeilOff = new Set();
    { const by = {}; cur.forEach(x => { if (x.fg <= cfg.otCeil) return; const m = lateMin.get(x.code) || 0; if (!m) return; const amt = rnd(x.fg / wdOf(x) / 8 / 60 * m); if (!amt) return; const sdr = sd.rows.get(x.code) || { id: 0, fine: 0, food: 0, ticket: 0 }; const can = sdr.id + sdr.fine + sdr.food + sdr.ticket; const b = by[x.site] = by[x.site] || { ded: 0, not: 0 }; if (Math.abs(x.canteen - can - amt) <= cfg.tol) b.ded++; else if (Math.abs(x.canteen - can) <= cfg.tol) b.not++; });
      Object.entries(by).forEach(([st, b]) => { if (cfg.otCeilMode === 'off' || (cfg.otCeilMode !== 'on' && b.ded > b.not)) lateCeilOff.add(st); log.push({ file: '(Late)', note: `${st}: fixed gross above ₹${cfg.otCeil} - register deducts late for ${b.ded}, not for ${b.not} -> ${lateCeilOff.has(st) ? 'late deducted (no ceiling)' : 'late not deducted above the ceiling'}` }); }); }
    const tplAll = new Set(); tplCodes.forEach(st => st.forEach(c => tplAll.add(c)));
    const has = (roles, x) => [].concat(roles).some(r => (cov[r] && (cov[r].has('*') || cov[r].has(x.site))) || (tplProv.has(r) && (r === 'pcs' ? tplPcs.has(x.code) || tplAll.has(x.code) : tplAll.has(x.code))));
    const bankBy = new Map(); bank.forEach(b => { const o = bankBy.get(b.code) || { amt: 0, n: 0 }; o.amt += b.amt; o.n++; bankBy.set(b.code, o); });
    const accBy = new Map(); bank.forEach(b => { if (b.acc && b.acc.length > 5) { if (!accBy.has(b.acc)) accBy.set(b.acc, new Set()); accBy.get(b.acc).add(b.code); } });
    const stats = {}; const stat = (k, f) => { const s = stats[k] = stats[k] || { checked: 0, ok: 0, round: 0, explained: 0, review: 0, critical: 0, info: 0, amount: 0 }; s.checked++; s[f]++; return s; };
    const flagged = (k, sev, amt) => { const s = stats[k]; s.amount += Math.abs(amt || 0); };

    cur.forEach(x => {
      const hol = holOf(x);
      const e = { code: x.code, name: x.name, site: x.site, wage: x.wage, unit: x.unit, des: x.des, fg: x.fg, grade: x.grade, sr: x }; emps.push(e);
      const start = flags.length;
      const secur = /SECURITY/i.test(x.des) || /SECURITY/i.test(x.grade);
      const wd = secur ? dim : wdOf(x);
      const njr = nj.get(x.code); const mu = muster.get(x.code);
      let doj = njr ? njr.doj : (mu && mu.doj && mu.doj.getUTCFullYear() === month.y && mu.doj.getUTCMonth() === month.m ? mu.doj : null);
      const isNew = !!doj;
      // not in last month's register, and no New Join report or muster to give the joining date
      const unverNew = !doj && !has('newjoin', x) && !mu && !!prev && !prev.has(x.code);
      // 1. designation / FG vs previous
      const p = prev ? prev.get(x.code) : null;
      let cs = null;
      if (prev) {
        const fgChg = p && p.fg !== x.fg, dChg = p && normDes(p.des) !== normDes(x.des);
        const fx = fix ? fix.get(x.code) : null;
        const chk = (kind) => {
          if (fx) {
            const fgOk = fx.fg === x.fg, dOk = desMatch(fx.des, x.des);
            if (fgOk && dOk) return { sev: 'explained', msg: `Supported by fixation form (${fx.des} / ${fx.fg})` };
            if (!fgOk) return { sev: 'critical', msg: `Fixation form says ${fx.des} / fixed ${fx.fg}; register has ${x.fg}` };
            return { sev: 'review', msg: `Fixed gross matches form, but designation differs: form "${fx.des}" vs register "${x.des}"` };
          }
          // salary revision: the new fixed gross is a value in the salary slab (revised wages / grade salary)
          if (kind === 'fg' && slab.has(x.fg) && p && normDes(p.des) === normDes(x.des)) {
            if (x.fg > p.fg) return { sev: 'explained', msg: `New fixed gross ${x.fg} is in the salary slab (${slab.get(x.fg) || 'revised salary'}) - salary revision` };
            return { sev: 'review', msg: `Fixed gross reduced ${p.fg} → ${x.fg} (salary slab ${slab.get(x.fg) || 'value'}) - confirm the grade change` };
          }
          return { sev: fix ? (kind === 'fg' ? 'critical' : 'review') : 'review', msg: fix ? 'No fixation form entry for this change' : 'Fixation data not loaded - check fixation form manually' };
        };
        if (p && (fgChg || dChg)) { const c = chk(fgChg ? 'fg' : 'des'); stat('desig', c.sev === 'explained' ? 'explained' : c.sev); if (c.sev !== 'explained') flagged('desig', c.sev, fgChg ? x.fg - p.fg : 0); add(x, 'Designation / Fixed Gross', c.sev, `${x.des} | ${x.fg}`, `${p.des} | ${p.fg}`, (dChg ? 'Designation changed. ' : '') + (fgChg ? `Fixed gross ${p.fg} → ${x.fg}. ` : '') + c.msg); }
        else if (!p) {
          const c = chk('fg');
          if (njr || fix) { if (njr && fix && !fix.get(x.code)) { stat('desig', 'critical'); flagged('desig', 'critical', x.fg); add(x, 'Designation / Fixed Gross', 'critical', `${x.des} | ${x.fg}`, '-', 'New joiner in New Join report but no fixation form entry'); } else if (!njr) { stat('desig', c.sev === 'explained' ? 'explained' : 'review'); if (c.sev !== 'explained') flagged('desig', 'review', 0); add(x, 'Designation / Fixed Gross', c.sev === 'explained' ? 'explained' : 'review', `${x.des} | ${x.fg}`, '-', 'Not in previous month and not in New Join report. ' + c.msg); } else { stat('desig', c.sev === 'explained' ? 'explained' : c.sev); if (c.sev !== 'explained') flagged('desig', c.sev, c.sev === 'critical' ? x.fg : 0); add(x, 'Designation / Fixed Gross', c.sev, `${x.des} | ${x.fg}`, '-', 'New joiner. ' + c.msg); } }
          else { stat('desig', 'review'); flagged('desig', 'review', 0); add(x, 'Designation / Fixed Gross', 'review', `${x.des} | ${x.fg}`, '-', 'Not in previous month register (new / rehire / transfer)'); }
        } else stat('desig', 'ok');
      }
      if (njr && mu && mu.doj && iso(mu.doj) !== iso(njr.doj)) { add(x, 'DOJ', 'review', iso(mu.doj), iso(njr.doj), 'DOJ in muster roll differs from New Join report'); }

      // 2. paid days
      const recs = (leaveBy.get(x.code) || []).filter(monthLeave);
      const ded = new Set(['LD', 'LOP', 'ESI']);
      let dd = 0;
      recs.forEach(r => { const ds = iso(r.date); if (ded.has(r.type) && (secur || !isSun(r.date)) && !hol.has(ds) && !(doj && r.date < doj)) dd += r.cat === 'HALF DAY' ? 0.5 : 1; });
      let nd = 0; if (doj) days.forEach(d => { if (d < doj && (secur || !isSun(d))) nd++; }); else if (mu) mu.tokens.forEach((t, i) => { if (t === 'N' && (secur || !isSun(days[i]))) nd++; });
      let pd = wd - dd - nd;
      // holiday rule: continuous long absence till month end
      let trail = 0, trailStart = dim;
      const present = new Set(['X', 'OD', 'XH', 'U']);
      if (mu) { for (let i = dim - 1; i >= 0; i--) { const t = mu.tokens[i]; if (t === 'W' || t === 'H') continue; if (present.has(t) || (t.includes('/') && /^(X|OD)|\/(X|OD)$/.test(t))) break; if (t === 'N') break; trail++; trailStart = i; } }
      else { const set = new Set(); recs.forEach(r => { if (r.cat !== 'HALF DAY') set.add(iso(r.date)); }); for (let i = dim - 1; i >= 0; i--) { const d = days[i]; if ((!secur && isSun(d)) || hol.has(iso(d))) continue; if (set.has(iso(d))) { trail++; trailStart = i; } else break; } }
      // holiday rule 1 (before / after): a holiday is paid only when the employee is present (X, CF, OD) on the
      // working day just before OR just after it (a run of holidays + Sundays counts as one block, e.g. Diwali Nov 8-9 -> Nov 7 / Nov 10)
      const presTok = t => ['X', 'OD', 'CF', 'XH', 'U'].includes(t) || (t.includes('/') && t.split('/').some(q => ['X', 'OD', 'CF'].includes(q)));
      const presentOn = i => {
        if (i < 0 || i >= dim) return true;                      // day in another month: cannot check, holiday stays paid
        const d = days[i]; if (doj && d < doj) return false;
        if (mu) { const t = mu.tokens[i] || ''; return !t || presTok(t); }
        return !recs.some(r => iso(r.date) === iso(d) && r.cat !== 'HALF DAY' && !['OD', 'CF'].includes(r.type));
      };
      const offDay = i => hol.has(iso(days[i])) || (!secur && isSun(days[i]));
      const sandLost = [], sandTxt = [];
      if (hol.size && (cfg.holRule === 'both' || cfg.holRule === 'sandwich') && (mu || has('leave', x))) {
        const done = new Set();
        for (let i = 0; i < dim; i++) {
          if (done.has(i) || !hol.has(iso(days[i]))) continue;
          let a = i, b = i; while (a - 1 >= 0 && offDay(a - 1)) a--; while (b + 1 < dim && offDay(b + 1)) b++;
          for (let k = a; k <= b; k++) done.add(k);
          const paidHol = []; for (let k = a; k <= b; k++) if (hol.has(iso(days[k])) && (secur || !isSun(days[k])) && !(doj && days[k] < doj)) paidHol.push(k);
          if (!paidHol.length) continue;
          const dm = k => k < 0 || k >= dim ? '-' : `${days[k].getUTCDate()}/${days[k].getUTCMonth() + 1}`;
          if (!presentOn(a - 1) && !presentOn(b + 1)) { sandLost.push(...paidHol); sandTxt.push(`${paidHol.map(dm).join(', ')} (absent on ${dm(a - 1)} and ${dm(b + 1)})`); }
        }
      }
      pd -= sandLost.length;
      // holiday rule 2 (long absence): continuous absence of the set days up to month end that covers a holiday - one holiday not paid (not when rule 1 already took one; an absence that starts after the holiday does not count)
      const empOnHoliday = hol.size > 0 && ![...hol].every(h => doj && dmy(h.split('-').reverse().join('/')) < doj);
      const holInAbsence = [...hol].some(h => { const k = +h.slice(8, 10) - 1; return k >= trailStart; });
      const holLost = (cfg.holRule === 'both' || cfg.holRule === 'long') && !sandLost.length && hol.size > 0 && trail >= cfg.longAbsent && holInAbsence && empOnHoliday && pd > 0;
      if (holLost) pd -= 1;
      const holLostDays = sandLost.length + (holLost ? 1 : 0);
      pd = Math.max(0, pd);
      // no leave report and no muster roll: paid days cannot be recounted, register days are used
      const noAtt = !has('leave', x) && !mu; if (noAtt) pd = x.days;
      // piece rate: paid days follow the salary adjustment, not the leave report - register days are taken as they are (MR keeps the leave-report count)
      const prDays = x.wage === 'PR'; if (prDays) pd = x.days;
      e.vpd = pd; e.holLost = holLost && !prDays; e.holLostDays = prDays ? 0 : holLostDays; e.holTxt = prDays ? '' : sandLost.length ? 'not paid: ' + sandTxt.join('; ') : holLost ? 'not paid: continuous absence ' + trail + ' days' : ''; e.prDays = prDays; e.isNew = isNew; e.doj = doj ? iso(doj) : ''; e.leaveDays = dd; e.njDays = nd; e.trail = trail;
      // muster cross check
      let mpd = null;
      if (mu) { let a = 0;
        // a muster that marks every leave as "L" (CL, SL and LOP alike): the leave report says whether that day is deducted
        const lvOn = i => recs.filter(r => iso(r.date) === iso(days[i]) && ded.has(r.type)).reduce((q, r) => Math.max(q, r.cat === 'HALF DAY' ? 0.5 : 1), 0);
        mu.tokens.forEach((t, i) => { const off = !secur && isSun(days[i]); if (['A', 'LD', 'LOP', 'ESI'].includes(t)) { if (!off) a += 1; } else if (t === 'A/X' || t === 'X/A') a += 0.5; else if (!off && (t === 'L' || /(^|\/)L[A-Z]?($|\/)/.test(t))) a += lvOn(i); });
        mpd = wd - a - nd - holLostDays; }
      e.mpd = mpd;
      const dPD = x.days - pd;
      if (Math.abs(dPD) > 0.001) {
        const amt = dPD * x.fg / wd; const musterOK = mpd !== null && Math.abs(mpd - x.days) < 0.001; const sev = musterOK ? 'explained' : unverNew && dPD < 0 ? 'info' : sevByAmt(amt);
        stat('days', sev); if (!musterOK && sev !== 'info') flagged('days', sev, amt);
        let msg = `Leave report working: ${wd} − ${dd} leave (LD/LOP/ESI) ${nd ? '− ' + nd + ' before DOJ ' : ''}${sandLost.length ? '− ' + sandLost.length + ' holiday not paid: ' + sandTxt.join('; ') + ' ' : ''}${holLost ? '− 1 holiday not paid (continuous absence ' + trail + ' days) ' : ''}= ${pd}.`;
        if (mpd !== null) msg += ` Muster roll gives ${mpd}${Math.abs(mpd - x.days) < 0.001 ? ' (agrees with register)' : Math.abs(mpd - pd) < 0.001 ? ' (agrees with leave report)' : ''}.`;
        if (!has('leave', x)) msg = 'Leave report not available';
        if (sev === 'info') msg = 'Probable new joiner (not in previous month register) - New Join report / muster roll not provided, so days before joining cannot be removed. ' + msg;
        add(x, 'Paid days', sev, x.days, pd, msg, { impact: Math.round(amt) });
      } else { stat('days', noAtt || prDays ? 'info' : 'ok'); if (holLost && !prDays) stats.days.explained++; }
      if (!prDays && mpd !== null && Math.abs(mpd - pd) > 0.001 && Math.abs(dPD) < 0.001) { stat('muster', 'info'); add(x, 'Muster cross-check', 'info', mpd, pd, `Muster roll paid days ${mpd} vs leave report ${pd} (register agrees with leave report)`); } else if (mu) stat('muster', 'ok');

      // 3. earned gross (using register paid days to isolate)
      const comp = [x.fBasic, x.fHra, x.fWash, x.fOther];
      const efgSR = comp.reduce((s, c) => s + rnd(c / wd * x.days), 0);
      const dE = x.efg - efgSR;
      if (Math.abs(dE) <= cfg.tol) { stat('efg', dE === 0 ? 'ok' : 'round'); } else { const sev = sevByAmt(dE); stat('efg', sev); flagged('efg', sev, dE); add(x, 'Earned fixed gross', sev, x.efg, efgSR, `Fixed gross ${x.fg} / ${wd} × ${x.days} paid days (component-wise rounding)`); }
      // verified chain
      const vEFG = comp.reduce((s, c) => s + rnd(c / wd * pd), 0);

      // bus and rent allowances (MR: part of gross pay; PR: added to the balance that is split 60 / 40)
      const isPR = x.wage === 'PR';
      const allow = (m, reg, has, label) => {
        const a = m.get(x.code); if (!a) return { v: has ? reg : 0, file: 0 };
        const calcd = a.perDay ? rnd(a.fixed * x.days) : rnd(a.fixed / wd * x.days);
        const v = a.earned !== null ? a.earned : calcd;
        const dayOff = k => a.perDay ? rnd(a.fixed * (x.days - k)) : rnd(a.fixed / wd * (x.days - k));
        if (a.earned !== null && a.fixed && ![0, 1, 2].some(k => Math.abs(a.earned - dayOff(k)) <= cfg.tol)) add(x, 'Bus / Rent', 'info', a.earned, calcd, `${label} list earned ${a.earned}, but ${a.fixed}${a.perDay ? ' per day × ' : ' / ' + wd + ' × '}${x.days} paid days = ${calcd}`);
        if (has) { if (Math.abs(reg - v) <= cfg.tol) stat('busrent', 'ok'); else { const d = reg - v; const sev = sevByAmt(d); stat('busrent', sev); flagged('busrent', sev, d); add(x, 'Bus / Rent', sev, reg, v, `${label} allowance: register ${reg}, ${label.toLowerCase()} list ${v}${a.fixed ? ` (${a.fixed}${a.perDay ? ' per day × ' : ' / ' + wd + ' × '}${x.days} paid days)` : ''}`, { impact: d }); } }
        return { v, file: v };
      };
      const bus = allow(busBy, x.bus, x.hasBus, 'Bus'), rent = allow(rentBy, x.rent, x.hasRent, 'Rent');
      const prBR = isPR ? (x.hasBus ? 0 : bus.file) + (x.hasRent ? 0 : rent.file) : 0;
      // PR: PCS earning against salary (earned fixed gross by default)
      const pcs = pcsBy.get(x.code); e.pcs = null;
      const prBase = cfg.prBase === 'fg' ? x.fg : x.efg;
      const excess = isPR && pcs ? Math.max(pcs.total - prBase, 0) : null, shortfall = isPR && pcs ? Math.max(prBase - pcs.total, 0) : 0;
      // 4. OT  (MR: fixed basic / 26 / 8 × 1.5, none above the fixed-gross ceiling; PR: fixed gross / 26 / 8 × 2, capped at the PCS excess)
      const mins = otMin.get(x.code) || 0;
      const fOT = tref.fList.has(x.code);
      const prBasisAmt = prOtBasis === 'fb' ? x.fBasic : x.fg;
      const rate = isPR ? prBasisAmt / cfg.otDivisor / 8 * (fOT ? 1 : cfg.prOtFactor) : rnd(x.fBasic / cfg.otDivisor / 8 * (fOT ? 1 : cfg.otFactor));
      const ph = isPR ? prHours(x) : null;
      if (ph && ph.raw !== undefined && excess !== null && rate > 0) { const cap = Math.floor(excess / rate + 1e-9); if (cap < ph.h) { ph.src += `, limited to ${cap} whole hours by the PCS excess ${Math.round(excess)}`; ph.h = cap; } }
      const otAmt = otGiven.has(x.code) ? otGiven.get(x.code) : ph ? rnd(ph.h * rate) : rnd(mins / 60 * rate);
      const noOT = !isPR && x.fg > cfg.otCeil && !fOT && !otCeilOff.has(x.site);
      let vOT = noOT ? 0 : (excess !== null ? Math.min(otAmt, excess) : otAmt);
      const otOn = isPR ? has(['prot', 'ot'], x) : has('ot', x);
      if (otOn && isPR && Math.abs(x.ot - vOT) > cfg.tol) { const dO = x.ot - vOT; const sev = sevByAmt(dO); stat('ot', sev); flagged('ot', sev, dO); add(x, 'Overtime', sev, x.ot, vOT, (otGiven.has(x.code) ? `OT amount given ${otAmt}` : `${ph ? ph.src : 'OT ' + mins + ' min'} × (${prOtBasis === 'fb' ? 'fixed basic' : 'fixed gross'} ${prBasisAmt} / ${cfg.otDivisor} / 8 × ${fOT ? 1 : cfg.prOtFactor} = ${Math.round(rate * 100) / 100}/hr) = ${otAmt}`) + (excess !== null && otAmt > excess ? `, capped at the PCS excess ${Math.round(excess)}` : '') + (excess === null ? ' (no PCS data to cap)' : ''), { impact: dO }); }
      else if (otOn && isPR) stat('ot', x.ot === vOT ? 'ok' : 'round');
      else if (otOn) {
        if (mins > 0 && noOT && x.ot === 0) { stat('ot', 'explained'); add(x, 'Overtime', 'explained', x.ot, 0, `OT report has ${mins} min, but fixed gross ${x.fg} > ${cfg.otCeil} (no-OT category) - register OT 0 is expected`); }
        else if (Math.abs(x.ot - vOT) <= cfg.tol) stat('ot', x.ot === vOT ? 'ok' : 'round');
        else if (mins > 0 && x.ot === 0) { stat('ot', 'review'); flagged('ot', 'review', vOT); add(x, 'Overtime', 'review', 0, vOT, `OT report ${mins} min (₹${vOT}) not paid in register - probable no-OT category (driver / canteen etc.), confirm`, { impact: -vOT }); }
        else { const dO = x.ot - vOT; const sev = sevByAmt(dO); stat('ot', sev); flagged('ot', sev, dO); add(x, 'Overtime', sev, x.ot, vOT, mins ? `OT ${mins} min × rate ${rate}/hr` : 'No OT minutes in OT report but register pays OT', { impact: dO }); }
      }
      // 5. attendance bonus
      const bonusRecs = recs.filter(r => !cfg.bonusOkTypes.includes(r.type)); let anyLeave = bonusRecs.length > 0; let mLeave = false;
      const okTok = ['X', 'W', 'H', 'N', 'U'].concat(cfg.bonusOkTypes); const mBad = new Set();
      if (mu) mu.tokens.forEach(t => { if (t && !okTok.includes(t) && !(t.includes('/') && t.split('/').every(q => okTok.includes(q)))) { mLeave = true; mBad.add(t); } });
      const fullAtt = (pd === wd);
      const eligL = fullAtt && !anyLeave; const eligM = mu ? (fullAtt && !mLeave) : eligL;
      // PR: no attendance bonus when the PCS earning falls short of the salary by the set limit or more
      const gsPaid = isPR && pcs ? (pcs.hasGrade ? pcs.grade : shortfall) : 0, gsSrc = pcs && pcs.hasGrade ? 'grade salary' : 'PCS shortfall (no grade salary column)';
      const prShortNo = isPR && pcs && cfg.prBonusShortfall > 0 && gsPaid >= cfg.prBonusShortfall - 1e-9;
      const elig = eligL && eligM && !prShortNo;   // both the leave report and the muster roll must be free of leave (CF included)
      const vB = elig ? (isPR ? cfg.prBonusAmt : cfg.bonusAmt) : 0;
      if (x.bonus === vB) { stat('bonus', 'ok'); } else if (noAtt && x.bonus === 0 && vB > 0) { stat('bonus', 'info'); add(x, 'Attendance bonus', 'info', 0, vB, 'Full paid days but no bonus - leave report / muster roll not provided, so leave taken cannot be checked'); } else if (unverNew && x.bonus === 0) { stat('bonus', 'info'); add(x, 'Attendance bonus', 'info', 0, vB, 'Probable new joiner (not in previous month register) - New Join report / muster roll not provided, so full attendance cannot be confirmed'); } else { const sev = sevByAmt(x.bonus - vB); stat('bonus', sev); flagged('bonus', sev, x.bonus - vB); add(x, 'Attendance bonus', sev, x.bonus, vB, x.bonus > 0 ? `Register pays bonus but ${isNew ? 'new joiner' : anyLeave ? 'leave taken: ' + [...new Set(bonusRecs.map(r => r.type))].join(',') : mLeave ? 'muster roll shows ' + [...mBad].join(', ') + ' (only OD is accepted; CF cancels the bonus)' : prShortNo ? `${gsSrc} ₹${Math.round(gsPaid)} paid (PCS ${Math.round(pcs.total)} vs earned fixed gross ${prBase}) - no attendance bonus when grade salary is ₹${cfg.prBonusShortfall} or more` : 'paid days ' + pd + ' < ' + wd}` : 'Eligible (no leave, full days) but bonus not paid', { impact: x.bonus - vB }); }
      if (mu && eligL !== eligM) { stat('bonusx', 'info'); add(x, 'Attendance bonus', 'info', eligL ? 'Eligible (leave report)' : 'Not eligible', eligM ? 'Eligible (muster)' : 'Not eligible (muster)', 'Leave report and muster roll disagree on leave taken'); }
      if (attB.size && (attB.get(x.code) || 0) !== x.bonus && (attB.has(x.code) || x.bonus > 0)) add(x, 'Attendance bonus', 'info', x.bonus, attB.get(x.code) || 0, 'Register bonus differs from Attendance Bonus list (list may be partial)');
      // 5a. PR grade: the fixed gross must be one of the grade salaries
      e.gradeName = gradeBy.get(x.fg) || '';
      if (isPR && gradeBy.size) {
        if (gradeBy.has(x.fg)) stat('prgrade', 'ok');
        else { const near = [...gradeBy.keys()].sort((a, b) => Math.abs(a - x.fg) - Math.abs(b - x.fg))[0]; stat('prgrade', 'review'); flagged('prgrade', 'review', x.fg - near); add(x, 'PR grade', 'review', x.fg, near, `Fixed gross ${x.fg} is not a grade salary (nearest: ${gradeBy.get(near)} ${near}). Grades: ${[...gradeBy].map(([v, n]) => n + ' ' + v).join(', ')}`, { impact: x.fg - near }); }
      }
      // 5b. piece rate (PR): excess of PCS earning over salary, less OT, plus bus / rent, split production incentive / performance bonus
      let vPI = x.pi, vPB = x.pb;
      if (isPR && has('pcs', x)) {
        if (!pcs) {
          if (x.pi || x.pb) { const d = x.pi + x.pb; const sev = sevByAmt(d); stat('pcs', sev); flagged('pcs', sev, d); add(x, 'PCS incentive', sev, d, 0, `Register pays production incentive ${x.pi} + performance bonus ${x.pb}, but the employee is not in the PCS rate summary`, { impact: d }); }
          else { stat('pcs', 'info'); add(x, 'PCS incentive', 'info', 0, null, 'PR employee not in the PCS rate summary'); }
          vPI = 0; vPB = 0;
        } else {
          const otApplied = Math.min(x.ot, excess);   // register OT, so an OT difference is reported once (under Overtime)
          const bal = Math.max(excess - otApplied, 0) + prBR;
          vPI = rnd(bal * cfg.piShare); vPB = rnd(bal * cfg.pbShare);
          e.pcs = { total: pcs.total, base: prBase, excess, shortfall, ot: otApplied, br: prBR, bal, pi: vPI, pb: vPB, grade: pcs.grade, rows: pcs.rows };
          const txt = `PCS ${Math.round(pcs.total)} − ${cfg.prBase === 'fg' ? 'fixed gross' : 'earned fixed gross'} ${prBase} = excess ${Math.round(excess)}` + (otApplied ? ` − OT ${otApplied}` : '') + (prBR ? ` + bus / rent ${prBR}` : '') + (otApplied || prBR ? ` = ${Math.round(bal)}` : '') + `; × ${Math.round(cfg.piShare * 100)}% = production incentive ${vPI}, × ${Math.round(cfg.pbShare * 100)}% = performance bonus ${vPB}. Register: ${x.pi} + ${x.pb}`;
          const dT = (x.pi + x.pb) - (vPI + vPB);
          if (Math.abs(x.pi - vPI) <= cfg.tol && Math.abs(x.pb - vPB) <= cfg.tol) stat('pcs', x.pi === vPI && x.pb === vPB ? 'ok' : 'round');
          else if (Math.abs(dT) <= cfg.tol) { stat('pcs', 'review'); flagged('pcs', 'review', x.pi - vPI); add(x, 'PCS incentive', 'review', x.pi + x.pb, vPI + vPB, `Total matches, but the ${Math.round(cfg.piShare * 100)} / ${Math.round(cfg.pbShare * 100)} split differs. ` + txt, { impact: 0 }); }
          else { const sev = sevByAmt(dT); stat('pcs', sev); flagged('pcs', sev, dT); add(x, 'PCS incentive', sev, x.pi + x.pb, vPI + vPB, txt, { impact: dT }); }
          // PCS below salary: the grade salary in the PCS summary must make up the shortfall
          if (pcs.hasGrade && (shortfall > cfg.tol || pcs.grade > cfg.tol)) {
            if (Math.abs(pcs.grade - shortfall) <= cfg.tol) stat('pcsgrade', 'ok');
            else { const d = pcs.grade - shortfall; stat('pcsgrade', 'review'); flagged('pcsgrade', 'review', d); add(x, 'PCS grade salary', 'review', pcs.grade, Math.round(shortfall), `PCS ${Math.round(pcs.total)} is ${shortfall > 0 ? 'below' : 'not below'} ${cfg.prBase === 'fg' ? 'fixed gross' : 'earned fixed gross'} ${prBase}; shortfall ${Math.round(shortfall)}, grade salary in PCS summary ${pcs.grade}`, { impact: d }); }
          }
          if (pcs.rows > 1 && !pcs.dated) add(x, 'PCS incentive', 'info', pcs.rows, 1, `Employee appears ${pcs.rows} times in the PCS rate summary (amounts added)`);
        }
      }
      // MR: allowances not shown as a register column are inside gross pay
      const brIn = isPR ? 0 : (x.hasBus ? 0 : bus.file) + (x.hasRent ? 0 : rent.file);
      const vBR = isPR ? (x.hasBus ? bus.v : 0) + (x.hasRent ? rent.v : 0) : (x.hasBus ? bus.v : bus.file) + (x.hasRent ? rent.v : rent.file);
      // 6. gross pay
      const gpBase = x.efg + x.ot + x.bonus + x.misc + x.pi + x.pb + (x.hasBus ? x.bus : 0) + (x.hasRent ? x.rent : 0);
      const gpSR = Math.abs(x.gp - gpBase) > cfg.tol && brIn && Math.abs(x.gp - gpBase - brIn) <= cfg.tol ? gpBase + brIn : gpBase;
      const regBR = gpSR - gpBase + (x.hasBus ? x.bus : 0) + (x.hasRent ? x.rent : 0);
      if (Math.abs(x.gp - gpSR) > cfg.tol) { stat('gp', 'critical'); flagged('gp', 'critical', x.gp - gpSR); add(x, 'Gross pay', 'critical', x.gp, gpSR, 'Gross pay ≠ earned gross + OT + bonus + misc' + (x.wage === 'PR' ? ' + production incentive + performance bonus' : '') + (x.hasBus || x.hasRent || brIn ? ' + bus / rent' : '')); } else stat('gp', 'ok');
      // 7. PF / ESI / PT (isolated on register gross)
      // wage for PF / ESI = higher of earned basic and half of gross pay (rounded), as the registers do
      const pfBase = Math.max(x.basic, rnd(x.gp / 2)), pf = rnd(Math.min(pfBase, 25000) * 0.12), pfOld = rnd(Math.min(Math.max(x.basic, x.efg / 2), 25000) * 0.12);
      const pfTxt = `Gross pay ${x.gp} / 2 = ${rnd(x.gp / 2)}; earned basic (+DA) ${x.basic}; higher ${pfBase} × 12% = ${pf}`;
      if (x.pf === pf) stat('pf', 'ok');
      else if (x.pf === pfOld) { stat('pf', 'review'); flagged('pf', 'review', x.pf - pf); add(x, 'PF', 'review', x.pf, pf, pfTxt + `. Register PF is on earned fixed gross / 2 (${rnd(x.efg / 2)}) - leaves out OT / bonus / incentive`, { impact: x.pf - pf }); }
      else { const sev = sevByAmt(x.pf - pf); stat('pf', sev); flagged('pf', sev, x.pf - pf); add(x, 'PF', sev, x.pf, pf, pfTxt, { impact: x.pf - pf }); }
      e.pfBase = pfBase;
      const esiOn = x.fBasic < 21000;
      const esiAmt = b => ceil(Math.round(b * 0.0075 * 100) / 100);
      const esiBase = Math.max(x.basic, rnd(x.gp / 2)), esiV = esiOn ? esiAmt(esiBase) : 0, esiOld = esiOn ? esiAmt(Math.max(x.basic, x.efg / 2)) : 0;
      if (x.esi === esiV) stat('esi', 'ok');
      else if (!esiOn) { stat('esi', 'critical'); flagged('esi', 'critical', x.esi); add(x, 'ESI', 'critical', x.esi, 0, `Fixed basic ${x.fBasic} is 21,000 or more, so not eligible for ESI, but ESI is deducted`, { impact: x.esi }); }
      else if (x.esi === 0) { stat('esi', 'critical'); flagged('esi', 'critical', esiV); add(x, 'ESI', 'critical', 0, esiV, `Fixed basic ${x.fBasic} is below 21,000, so ESI applies, but none is deducted`, { impact: -esiV }); }
      else if (x.esi === esiOld) { stat('esi', 'review'); flagged('esi', 'review', x.esi - esiV); add(x, 'ESI', 'review', x.esi, esiV, `Gross pay ${x.gp} / 2 = ${rnd(x.gp / 2)}; earned basic ${x.basic}; higher ${esiBase} × 0.75% = ${esiV}. Register ESI is on earned fixed gross / 2 - leaves out OT / bonus / incentive`, { impact: x.esi - esiV }); }
      else { const sev = sevByAmt(x.esi - esiV); stat('esi', sev); flagged('esi', sev, x.esi - esiV); add(x, 'ESI', sev, x.esi, esiV, `Gross pay ${x.gp} / 2 = ${rnd(x.gp / 2)}; earned basic ${x.basic}; higher ${esiBase} × 0.75% = ${esiV}`, { impact: x.esi - esiV }); }
      const pr0 = ptRule.get(x.code); const base = ptBase(pr0.bs, x); const sl = slabOf(pr0.t);
      const pt = ptLook(pr0.t, base); e.ptRule = pr0.label;
      if (x.pt === pt) stat('pt', 'ok'); else { const sev = sevByAmt(x.pt - pt); stat('pt', sev); flagged('pt', sev, x.pt - pt); add(x, 'PT', sev, x.pt, pt, `${pr0.bs === 'efg' ? 'Earned fixed gross ' + x.efg : 'Gross pay ' + x.gp + ' − OT ' + x.ot + ' = ' + base}; ${PTN[pr0.t]} slab gives ${pt} (site rule: ${pr0.label})`, { impact: x.pt - pt }); }
      // 8. canteen + late
      const sdr = sd.rows.get(x.code) || { id: 0, fine: 0, food: 0, ticket: 0, late: 0 };
      const can = sdr.id + sdr.fine + sdr.food + sdr.ticket;
      const lm = lateMin.get(x.code) || 0;
      // late from the late report minutes (same working days as earned gross; security = calendar days); without a late report, the late amount in the deduction summary
      const lateFromSum = !!sd.cols.late && lm === 0 && (sdr.late || 0) > 0; const lateAmt = lateFromSum ? sdr.late : rnd(x.fg / wd / 8 / 60 * lm);
      const lateExempt = x.fg > cfg.otCeil && !lateCeilOff.has(x.site);
      const vCan = can + (lateExempt ? 0 : lateAmt);
      e.canteenV = vCan;
      const canOn = has(['saldeduct', 'late'], x);
      if (canOn) {
        const brk = `ID card ${sdr.id} + fine ${sdr.fine} + food ${sdr.food} + ticket ${sdr.ticket} = ${can}; late ${lm} min` + (lateExempt ? ` (fixed gross ${x.fg} above ${cfg.otCeil}, late not deducted)` : lateFromSum ? ` (late amount ${lateAmt} from deduction summary)` : ` × (${x.fg} / ${wd} / 8 / 60) = ${lateAmt}`);
        if (x.canteen === vCan) stat('canteen', 'ok');
        else if (Math.abs(x.canteen - vCan) <= 1 && vCan > 0) stat('canteen', 'round');
        else if (lateExempt && lateAmt > 0 && x.canteen === can + lateAmt) { stat('canteen', 'review'); flagged('canteen', 'review', lateAmt); add(x, 'Canteen / Late', 'review', x.canteen, vCan, `Late deducted although fixed gross is above ${cfg.otCeil}. ` + brk, { impact: lateAmt }); }
        else { const d = x.canteen - vCan; const sev = sevByAmt(d); stat('canteen', sev); flagged('canteen', sev, d); add(x, 'Canteen / Late', sev, x.canteen, vCan, (!sources.late && !sd.cols.late ? 'Late report not provided. ' : '') + (d > 0 && lm === 0 && sources.late ? 'Register deducts more than the files support (late report may not cover this site). ' : '') + brk, { impact: d }); }
      }
      // 9. loan
      const adv = loanSrc.advance ? loanSrc.advance.get(x.code) || 0 : 0, sus = loanSrc.suspense ? loanSrc.suspense.get(x.code) || 0 : 0, ln = loanSrc.loan ? loanSrc.loan.get(x.code) || 0 : 0;
      const vLoan = adv + sus + ln; const loanMissing = [!has('advance', x) && 'advance', !has('suspense', x) && 'suspense', !has('loan', x) && 'loan'].filter(Boolean);
      const lbrk = `Salary advance ${adv} + suspense ${sus} + loan EMI ${ln} = ${vLoan}` + (loanMissing.length ? ` (${loanMissing.join(', ')} file not provided)` : '');
      if (x.loan === vLoan) stat('loan', 'ok');
      else if (loanMissing.length && x.loan > vLoan) { stat('loan', 'info'); add(x, 'Loan / Advance', 'info', x.loan, vLoan, 'Cannot fully verify. ' + lbrk, { impact: x.loan - vLoan }); }
      else { const d = x.loan - vLoan; const sev = sevByAmt(d); stat('loan', sev); flagged('loan', sev, d); add(x, 'Loan / Advance', sev, x.loan, vLoan, (d > 0 ? 'Register deducts more than the loan files support. ' : 'Loan files show a deduction that is not in the register. ') + lbrk + '. Clarify with Accounts and add a remark.', { impact: d }); }
      // 10. TDS / NPS
      const tds = sd.tds.get(x.code), npsr = sd.nps.get(x.code);
      const tnOn = (sd.tds.size || sd.nps.size) && has(['saldeduct', 'nps', 'tds'], x);
      if (tnOn) {
        const vT = tds ? tds.amt : 0, vN = npsr ? npsr.amt : 0;
        const lwfV = cfg.lwfOn && x.days > 0 ? cfg.lwfAmt : 0;
        const lwfPart = x.lwf - vT;
        if (lwfPart === lwfV) { stat('tds', 'ok'); if (cfg.lwfOn) stat('lwf', 'ok'); }
        else if (cfg.lwfOn && x.days > 0 && lwfPart >= 0 && lwfPart < lwfV) { const sev = sevByAmt(lwfPart - lwfV); stat('lwf', sev); stat('tds', 'ok'); flagged('lwf', sev, lwfPart - lwfV); add(x, 'LWF', sev, lwfPart, lwfV, `Register column ${x.lwf} − TDS in salary deduction file ${vT} = ${lwfPart}; LWF to be deducted is ${lwfV}`, { impact: lwfPart - lwfV }); }
        else { const sev = sevByAmt(lwfPart - lwfV); stat('tds', sev); flagged('tds', sev, lwfPart - lwfV); add(x, 'TDS', sev, x.lwf, lwfV + vT, `Register column ${x.lwf}; LWF ${lwfV} + TDS in salary deduction file ${vT} = ${lwfV + vT}`, { impact: lwfPart - lwfV }); }
        if (x.nps === vN) stat('nps', 'ok'); else { const sev = sevByAmt(x.nps - vN); stat('nps', sev); flagged('nps', sev, x.nps - vN); add(x, 'NPS', sev, x.nps, vN, vN ? `NPS list ${vN}; register ${x.nps}` : `Register deducts NPS ${x.nps}, but employee is not in the NPS list`, { impact: x.nps - vN }); }
      }
      const vO = sd.other.get(x.code) || 0;
      if (x.otherDed === vO) stat('other', 'ok'); else { const sev = sevByAmt(x.otherDed - vO); stat('other', sev); flagged('other', sev, x.otherDed - vO); add(x, 'Other deduction', sev, x.otherDed, vO, vO ? `Salary deduction file other deduction ${vO}; register ${x.otherDed}` : `Register has other deduction ${x.otherDed}, not found in the salary deduction file`, { impact: x.otherDed - vO }); }
      // 11. totals + net
      const tdSR = x.pf + x.esi + x.canteen + x.loan + x.pt + x.lwf + x.nps + x.otherDed;
      if (Math.abs(x.td - tdSR) > cfg.tol) { stat('td', 'critical'); flagged('td', 'critical', x.td - tdSR); add(x, 'Total deduction', 'critical', x.td, tdSR, `PF ${x.pf} + ESI ${x.esi} + PT ${x.pt} + canteen ${x.canteen} + loan / advance / suspense ${x.loan}` + (x.lwf || x.nps || x.otherDed ? ` + LWF/TDS ${x.lwf} + NPS ${x.nps} + other ${x.otherDed}` : '') + ` = ${tdSR}; register total ${x.td}`, { impact: x.td - tdSR }); } else stat('td', 'ok');
      const netSR = round10(x.gp - x.td);
      // register's own arithmetic (separate check, so it is not a second "Net pay" flag for the same employee)
      if (Math.abs(x.net - netSR) > 5) { stat('netcalc', 'critical'); flagged('netcalc', 'critical', x.net - netSR); add(x, 'Net pay arithmetic', 'critical', x.net, netSR, `Register net pay ${x.net} ≠ register gross pay ${x.gp} − register total deduction ${x.td} (rounded to ₹10)`, { impact: x.net - netSR }); }
      else stat('netcalc', 'ok');
      // verified net = verified gross pay - verified total deduction
      const musterAcc = Math.abs(dPD) > 0.001 && mpd !== null && Math.abs(mpd - x.days) < 0.001;
      const pdN = musterAcc ? x.days : pd;
      const hasTN = tnOn;
      const fl = n => flags.slice(start).some(f => f.check === n);
      const calc = (sub, raw) => {
        const u = n => sub && fl(n);
        const daysFlag = u('Paid days') || u('Earned fixed gross');
        const pdX = raw ? pd : (daysFlag ? x.days : pdN);
        const efg = (daysFlag && !raw) ? x.efg : comp.reduce((s, c) => s + rnd(c / wd * pdX), 0), basic = (daysFlag && !raw) ? x.basic : rnd(comp[0] / wd * pdX);
        const ot = u('Overtime') || !otOn ? x.ot : vOT, bon = u('Attendance bonus') || noAtt ? x.bonus : vB;
        const inc = u('PCS incentive') ? x.pi + x.pb : vPI + vPB, br = u('Bus / Rent') ? regBR : vBR;
        const gp = u('Gross pay') ? x.gp : efg + ot + bon + x.misc + inc + br;
        const pf = u('PF') ? x.pf : rnd(Math.min(Math.max(basic, rnd(gp / 2)), 25000) * 0.12);
        const esi = u('ESI') ? x.esi : (esiOn ? ceil(Math.round(Math.max(basic, rnd(gp / 2)) * 0.0075 * 100) / 100) : 0);
        const pt = u('PT') ? x.pt : ptLook(pr0.t, pr0.bs === 'efg' ? efg : gp - ot);
        const can = u('Canteen / Late') || !canOn ? x.canteen : vCan;
        const ln = u('Loan / Advance') || loanMissing.length ? x.loan : vLoan;
        const lw = u('TDS') || u('LWF') || !hasTN ? x.lwf : (cfg.lwfOn && x.days > 0 ? cfg.lwfAmt : 0) + (tds ? tds.amt : 0);
        const np = u('NPS') || !hasTN ? x.nps : (npsr ? npsr.amt : 0), ot2 = u('Other deduction') ? x.otherDed : (sd.other.get(x.code) || 0);
        const td = pf + esi + pt + can + ln + lw + np + ot2;
        return { days: pdX, efg, ot, bon, inc, br, pf, esi, pt, can, ln, lw, np, ot2, gp, td, net: round10(gp - td), txt: `Gross pay ${gp} − deduction ${td} (PF ${pf} + ESI ${esi} + PT ${pt} + canteen ${can} + loan ${ln} + LWF/TDS ${lw} + NPS ${np} + other ${ot2}) = ${gp - td}, rounded ${round10(gp - td)}` };
      };
      const cv = calc(false), cN = calc(true);
      e.vNet = cv.net; e.vGP = cv.gp; e.vTD = cv.td;
      {
        const rw = calc(false, true);
        const pv = prev ? prev.get(x.code) : null;
        const fxe = fix ? fix.get(x.code) : null;
        const sdv = sd.rows.get(x.code) || { id: 0, fine: 0, food: 0, ticket: 0, late: 0 };
        const lmv = lateMin.get(x.code) || 0;
        const lateV = lateExempt ? 0 : lateAmt;
        const canV = canOn ? sdv.id + sdv.fine + sdv.food + sdv.ticket + lateV : x.canteen;
        const dfl = flags.slice(start).some(f => f.check === 'Designation / Fixed Gross'); const src = dfl ? (pv || fxe) : null;
        e.v = { des: src ? src.des : x.des, fg: src ? src.fg : x.fg, days: pd, efg: rw.efg, ot: rw.ot, bonus: rw.bon, prEarn: rw.inc + rw.br, gp: rw.gp, pf: rw.pf, esi: rw.esi,
          id: sdv.id, fine: sdv.fine, food: sdv.food, ticket: sdv.ticket, late: lateV, lateMin: lmv, canteen: rw.can, adv, sus, ln, loanTot: rw.ln,
          pt: rw.pt, lwf: rw.lw, nps: rw.np, other: rw.ot2, td: rw.td, net: rw.net, mins, otRate: rate, noOT, tds: tds ? tds.amt : 0, hasPrev: !!pv };
        // adjusted (accepted) values where evidence explains the deviation
        const o = {}; const remarks = [];
        const exFlags = flags.slice(start).filter(f => f.sev === 'explained');
        if (musterOK0()) { Object.assign(o, { days: cv.days, efg: cv.efg, gp: cv.gp, pf: cv.pf, esi: cv.esi, pt: cv.pt, td: cv.td, net: cv.net }); }
        if (exFlags.some(f => f.check === 'Designation / Fixed Gross')) { o.des = x.des; o.fg = x.fg; }
        exFlags.forEach(f => remarks.push(f.check + ': ' + f.msg));
        e.o = o; e.remarks = remarks;
        function musterOK0() { return Math.abs(dPD) > 0.001 && mpd !== null && Math.abs(mpd - x.days) < 0.001; }
      }
      if (Math.abs(x.net - cN.net) > 5) { const d = x.net - cN.net; const sev = sevByAmt(d); stat('net', sev); flagged('net', sev, d); add(x, 'Net pay', sev, x.net, cN.net, `${cN.txt}. Register net ${x.net}. Difference remains even after taking the register values for the items flagged above.`, { impact: d }); }
      else if (Math.abs(x.net - cv.net) > 5) { stat('net', 'explained'); add(x, 'Net pay', 'explained', x.net, cv.net, `${cv.txt}. Register net ${x.net}. The difference of ${x.net - cv.net} comes from the flagged items of this employee (${[...new Set(flags.slice(start).map(f => f.check))].filter(c => c !== 'Net pay').join(', ')}).`, { impact: x.net - cv.net }); }
      else stat('net', x.net === cv.gp - cv.td ? 'ok' : 'round');
      // 12. bank
      if (has('bank', x)) {
        const b = bankBy.get(x.code);
        if (!b) { if (x.net > 0) { stat('bank', 'critical'); flagged('bank', 'critical', x.net); add(x, 'Bank list', 'critical', x.net, 0, 'Net pay not found in bank list'); } else stat('bank', 'ok'); }
        else if (Math.abs(b.amt - x.net) > 0.5) { const d = x.net - b.amt; stat('bank', 'critical'); flagged('bank', 'critical', d); add(x, 'Bank list', 'critical', x.net, b.amt, b.n > 1 ? 'Multiple bank entries for this employee' : 'Net pay differs from bank list amount', { impact: d }); }
        else if (b.n > 1) { stat('bank', 'review'); flagged('bank', 'review', 0); add(x, 'Bank list', 'review', x.net, b.amt, `Paid via ${b.n} bank rows - check duplicate`); }
        else stat('bank', 'ok');
      }
      e.nflags = flags.length - start;
    });
    // extra checks
    if (sources.bank) {
      const curCodes = new Set(cur.keys());
      const outside = [...bankBy.keys()].filter(c => !curCodes.has(c));
      if (outside.length > 20) notes.push(`Bank list has ${outside.length} payments for employees not in these registers (other registers, e.g. MR / PR) - not listed one by one`);
      else bankBy.forEach((b, c) => { if (!curCodes.has(c)) flags.push({ code: c, name: (bank.find(x => x.code === c) || {}).name, unit: '', des: '', check: 'Bank list', sev: 'info', sr: null, ver: b.amt, diff: null, msg: `Bank list payment ₹${b.amt} for employee not in salary register (may belong to PR / other register)` }); });
      accBy.forEach((set, acc) => { if (set.size > 1) [...set].forEach(c => { const x = cur.get(c); if (x) add(x, 'Bank list', 'review', null, null, `Same bank account ${acc} used by ${[...set].join(', ')}`); }); });
    }
    onduty.forEach(o => { const x = cur.get(o.code); if (!x) return; const hit = (leaveBy.get(o.code) || []).find(r => iso(r.date) === o.date && ['LD', 'LOP', 'ESI'].includes(r.type)); if (hit) add(x, 'On duty', 'review', null, null, `On-duty recorded on ${o.date} but the day is also deducted as ${hit.type}`); });

    // scope: keeps the checks up to the chosen level; "net" (default) = every check, bank list included
    {
      const LV = ['gross', 'pf', 'esi', 'canteen', 'loan', 'pt', 'lwf', 'nps', 'total', 'net'];
      let lvl = LV.indexOf(cfg.scope); if (lvl < 0) lvl = LV.length - 1; cfg.scope = LV[lvl];
      const withPF = lvl >= 1, withESI = lvl >= 2, withCan = lvl >= 3, withLoan = lvl >= 4, withPT = lvl >= 5, withLWF = lvl >= 6, withNPS = lvl >= 7, withTD = lvl >= 8, withNet = lvl >= 9;
      const keepC = new Set(['Designation / Fixed Gross', 'DOJ', 'Paid days', 'Muster cross-check', 'Earned fixed gross', 'Overtime', 'Attendance bonus', 'PR grade', 'PCS incentive', 'PCS grade salary', 'Bus / Rent', 'Gross pay', 'On duty'].concat(withPF ? ['PF'] : [], withESI ? ['ESI'] : [], withCan ? ['Canteen / Late'] : [], withLoan ? ['Loan / Advance'] : [], withPT ? ['PT'] : [], withLWF ? ['LWF', 'TDS'] : [], withNPS ? ['NPS', 'Other deduction'] : [], withTD ? ['Total deduction'] : [], withNet ? ['Net pay', 'Net pay arithmetic', 'Bank list'] : []));
      const keepS = new Set(['desig', 'days', 'muster', 'efg', 'ot', 'bonus', 'bonusx', 'prgrade', 'pcs', 'pcsgrade', 'busrent', 'gp'].concat(withPF ? ['pf'] : [], withESI ? ['esi'] : [], withCan ? ['canteen'] : [], withLoan ? ['loan'] : [], withPT ? ['pt'] : [], withLWF ? ['lwf', 'tds'] : [], withNPS ? ['nps', 'other'] : [], withTD ? ['td'] : [], withNet ? ['net', 'netcalc', 'bank'] : []));
      for (let i = flags.length - 1; i >= 0; i--) if (!keepC.has(flags[i].check)) flags.splice(i, 1);
      Object.keys(stats).forEach(k => { if (!keepS.has(k)) delete stats[k]; });
      const need = new Set(['Leave report', 'Muster roll', 'OT report', 'New joinee report', 'Fixation data (CSV) - forms PDF cannot be read automatically', 'Previous month register']);
      if (withCan) { need.add('Late report'); need.add('Salary deduction'); }
      if (withLoan) { need.add('Salary advance file'); need.add('Suspense file'); need.add('Loan file'); }
      if (withNet) need.add('All bank list');
      for (let i = missing.length - 1; i >= 0; i--) if (!need.has(missing[i])) missing.splice(i, 1);
      emps.forEach(e => { e.nflags = flags.filter(f => f.code === e.code).length; });
    }
    // summary
    const bySite = {}; cur.forEach(x => { const b = bySite[x.site] = bySite[x.site] || { site: x.site, employees: 0, clean: 0, toCheck: 0, critical: 0, review: 0, explained: 0, info: 0, gp: 0, net: 0 }; b.employees++; const rl = ptRule.get(x.code); if (rl) { b.ptRules = b.ptRules || {}; b.ptRules[rl.label] = `${rl.n} / ${rl.of}`; } if (x.wage === 'PR') b.pr = (b.pr || 0) + 1; b.gp += x.gp; b.net += x.net; });
    flags.forEach(f => { const x = cur.get(f.code); if (x && bySite[x.site]) bySite[x.site][f.sev]++; });
    const actBy = new Set(flags.filter(f => f.sev === 'critical' || f.sev === 'review').map(f => f.code));
    cur.forEach(x => { if (actBy.has(x.code)) bySite[x.site].toCheck++; else bySite[x.site].clean++; });
    const sites = Object.values(bySite).sort((a, b) => a.site.localeCompare(b.site));
    // piece-rate summary for the results screen
    const prE = emps.filter(e => e.wage === 'PR');
    const prSum = !prE.length ? null : (() => {
      const o = { employees: prE.length, sites: [...new Set(prE.map(e => e.site))], inPCS: 0, excess: 0, shortfall: 0, equal: 0, piReg: 0, pbReg: 0, piVer: 0, pbVer: 0, otReg: 0, critical: 0, review: 0, clean: 0, srcPCS: sources.pcs, srcBus: sources.bus, srcRent: sources.rent, srcOT: sources.ot };
      const act = new Set(flags.filter(f => f.wage === 'PR' && (f.sev === 'critical' || f.sev === 'review')).map(f => f.code));
      o.grades = {}; prE.forEach(e => { const gk = e.gradeName || 'not a grade'; o.grades[gk] = (o.grades[gk] || 0) + 1; });
      prE.forEach(e => { const x = e.sr; o.piReg += x.pi; o.pbReg += x.pb; o.otReg += x.ot; if (e.pcs) { o.inPCS++; o.piVer += e.pcs.pi; o.pbVer += e.pcs.pb; if (e.pcs.excess > 0) o.excess++; else if (e.pcs.shortfall > 0) o.shortfall++; else o.equal++; } if (!act.has(e.code)) o.clean++; });
      flags.forEach(f => { if (f.wage === 'PR') { if (f.sev === 'critical') o.critical++; if (f.sev === 'review') o.review++; } });
      return o;
    })();
    const sevCount = { critical: 0, review: 0, explained: 0, info: 0 }; flags.forEach(f => sevCount[f.sev] = (sevCount[f.sev] || 0) + 1);
    const flaggedEmp = new Set(flags.filter(f => f.sev === 'critical' || f.sev === 'review').map(f => f.code));
    const mapArr = m => [...m.entries()];
    const tables = { otMin: mapArr(otMin), lateMin: mapArr(lateMin), sdRows: mapArr(sd.rows), tds: mapArr(sd.tds), nps: mapArr(sd.nps), other: mapArr(sd.other), loan: { advance: loanSrc.advance ? mapArr(loanSrc.advance) : [], suspense: loanSrc.suspense ? mapArr(loanSrc.suspense) : [], loan: loanSrc.loan ? mapArr(loanSrc.loan) : [] }, bank: bank.slice(), prev: prev ? mapArr(prev) : [], fList: [...tref.fList], holidays: cfg.holidaysUsed, workingDays: cfg.wd };
    return { tables, sites, prSum, month, cfg, emps, flags, stats, sevCount, sources, missing, log, notes, leaveInfo, totals: { employees: cur.size, needReview: flaggedEmp.size, clean: cur.size - flaggedEmp.size, netSR: [...cur.values()].reduce((s, x) => s + x.net, 0), gpSR: [...cur.values()].reduce((s, x) => s + x.gp, 0) } };
  }

  const api = { PR_UNITS: [...PR_UNITS], defaultPT: () => JSON.parse(JSON.stringify(defaults().ptSlabs)), defaultGrades: () => JSON.parse(JSON.stringify(defaults().grades)), run, classify, ROLES, defaults, MONTHS, _parseSalDeduct: parseSalDeduct };
  if (typeof module !== 'undefined' && module.exports) module.exports = api; else root.SalaryEngine = api;
})(typeof self !== 'undefined' ? self : this);
