(function (root) {
  'use strict';
  const MONTHS = ['January','February','March','April','May','June','July','August','September','October','November','December'];
  const SEC = { desig: 'Designation / fixed gross', days: 'Paid days', muster: 'Muster roll cross-check', efg: 'Earned fixed gross', ot: 'Overtime', bonus: 'Attendance bonus', prgrade: 'PR grade salary', pcs: 'PCS incentive (PR)', pcsgrade: 'PCS grade salary (PR)', busrent: 'Bus / Rent allowance', gp: 'Gross pay', pf: 'PF', esi: 'ESI', pt: 'Professional tax', canteen: 'Canteen / late deduction', loan: 'Loan / advance / suspense', lwf: 'LWF', tds: 'TDS', nps: 'NPS', other: 'Other deductions', td: 'Total deduction', netcalc: 'Net pay arithmetic (register)', net: 'Net pay', bank: 'Bank list' };
  const ORDER = ['Designation / Fixed Gross', 'DOJ', 'Paid days', 'Muster cross-check', 'Earned fixed gross', 'Overtime', 'Attendance bonus', 'PR grade', 'PCS incentive', 'PCS grade salary', 'Bus / Rent', 'Gross pay', 'PF', 'ESI', 'PT', 'Canteen / Late', 'Loan / Advance', 'LWF', 'TDS', 'NPS', 'Other deduction', 'Total deduction', 'Net pay arithmetic', 'Net pay', 'Bank list', 'On duty'];
  const SEVR = { critical: 0, review: 1, explained: 2, info: 3 };
  const SEVN = { critical: 'Critical', review: 'Review', explained: 'Explained', info: 'Info' };
  const L = n => { let s = ''; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; };
  const monthName = r => MONTHS[r.month.m] + ' ' + r.month.y;
  const num = v => (typeof v === 'number' && isFinite(v)) ? v : (v == null ? '' : v);
  const money = v => (typeof v === 'number') ? Math.round(v).toLocaleString('en-IN') : (v == null ? '' : String(v));

  // ---------------------------------------------------------------- method text
  function methodRows(r) {
    const c = r.cfg, st = r.stats;
    const slab = a => a.map((s, i) => (i === a.length - 1 && s[0] >= 1e8 ? 'above ' + a[i - 1][0] : '≤' + s[0]) + ' → ' + s[1]).join(', ');
    const M = [
      ['desig', 'Designation and fixed gross', 'Designation (G), Fixed Gross (L)', 'Previous month register, Fixation forms (CSV), New Join report', 'Each employee is compared with the previous month. Any change in designation or fixed gross must be supported by a fixation form that shows the same designation and fixed gross. New joiners must also have a form. Supported changes are "Explained"; a form that disagrees with the register is "Critical"; no form is "Critical" (fixed gross changed) or "Review" (designation only).', 'Exact match'],
      ['days', 'Paid days', 'Paid days (M)', 'Leave report, New Join report, Holiday list, Muster roll', `Working days ${c.wdAuto ? (c.wdBySite || []).join(', ') + ' (auto per site)' : c.wd} (security staff: full calendar days, no Sunday deduction) − leave days of type LD / LOP / ESI (half day = 0.5; Sundays and holidays are not counted; days before date of joining are removed) − holidays not payable (${({ both: 'rule 1 and rule 2', sandwich: 'rule 1', long: 'rule 2', none: 'none - holidays always paid' })[c.holRule]}). Rule 1: a holiday (or a run of holidays and Sundays, e.g. Diwali) is paid only when the employee is present - X, CF or OD in the muster roll, or no leave in the leave report - on the working day just before or just after it. Rule 2: 1 holiday is not paid when the employee was continuously absent for ${c.longAbsent}+ days up to month end and the absence covers a holiday (only if rule 1 did not already apply). The muster roll is the final authority: if the register agrees with the muster roll the deviation is "Explained". Month-rate (MR) only: piece-rate (PR) paid days are adjusted with the salary, so the register days are taken as they are.`, 'Exact (0.001)'],
      ['muster', 'Muster roll cross-check', 'Paid days (M)', 'Muster roll', 'Paid days are also counted from the muster roll (A, LD, LOP, ESI = absent; A/X = half day; N = before joining). Informational only when the muster and leave report disagree but the register agrees with the leave report.', 'Information'],
      ['efg', 'Earned fixed gross', 'Earned components (N–Q), Earned Fixed Gross (R)', 'Register fixed components, paid days', 'Each fixed component (basic, HRA, washing, other) ÷ working days × paid days, rounded per component, then added.', `±₹${c.tol}`],
      ['ot', 'Overtime', 'OT (S)', 'OT reports (both fortnights) or the template OT sheet, template exempt list', `OT minutes from the OT report (duplicates by code + date + in + out removed). MR: rate = fixed basic ÷ ${c.otDivisor} ÷ 8 × ${c.otFactor} (× 1 for the F-list), amount = minutes ÷ 60 × rate; no OT above fixed gross ₹${c.otCeil} unless in the F-list. PR: hours = imported (changed) OT hours from the piece-rate OT file, else the whole hours of its OT HRS (or OT report minutes); rate = ${c.prOtBasis === 'fg' ? 'fixed gross' : c.prOtBasis === 'fb' ? 'fixed basic' : 'fixed basic or fixed gross (whichever the register follows)'} ÷ ${c.otDivisor} ÷ 8 × ${c.prOtFactor} (× 1 for the F-list); the OT paid cannot be more than the PCS excess.`, `±₹${c.tol}`],
      ['bonus', 'Attendance bonus', 'Att. Bonus (T)', 'Leave report, Muster roll', `MR ₹${c.bonusAmt}, PR ₹${c.prBonusAmt}, only when the employee has full paid days and no leave of any type. CF (comp-off), CL, SL, EL and every other leave type - in the leave report or the muster roll - cancel the bonus; only OD is accepted. PR: no bonus, even with full attendance, when the grade salary paid (PCS summary) is ₹${c.prBonusShortfall} or more (PCS shortfall used when there is no grade salary column). New joiners and part-month employees are not eligible. Where the leave report and the muster roll disagree it is shown as information.`, 'Exact'],
      ['pcs', 'PCS incentive (piece rate)', 'Production Incentive, Performance Bonus', 'PCS rate summary (Total Rate (Rounding)), OT, Bus and Rent lists', `PR employees only. Excess = PCS amount − ${c.prBase === 'fg' ? 'fixed gross' : 'earned fixed gross'} (0 when PCS is lower). Balance = excess − OT paid (OT cannot exceed the excess) + bus + rent earned. Production incentive = balance × ${Math.round(c.piShare * 100)}%, performance bonus = balance × ${Math.round(c.pbShare * 100)}%, each rounded.`, `±₹${c.tol}`],
      ['prgrade', 'PR grade salary', 'Fixed Gross', 'Grade salary table (in the tool)', `PR employees only. Fixed gross must be one of the grade salaries: ${(c.grades || []).map(g => g[0] + ' ' + g[1]).join(', ')}. A change of fixed gross to a grade salary is shown as Explained under Designation / Fixed Gross.`, 'Exact'],
      ['pcsgrade', 'PCS grade salary (piece rate)', 'PCS summary Grade Salary', 'PCS rate summary', `When the PCS amount is below ${c.prBase === 'fg' ? 'fixed gross' : 'earned fixed gross'}, the grade salary in the PCS summary must equal the shortfall (salary − PCS).`, `±₹${c.tol}`],
      ['busrent', 'Bus / Rent allowance', 'Bus / Rent (in gross)', 'Bus and Rent lists', 'Earned amount from the list (bus: per-day rate × paid days; rent: fixed ÷ working days × paid days). PR: added to the incentive balance (split 60 / 40). MR: compared with the register column, or counted inside gross pay when there is no column.', `±₹${c.tol}`],
      ['gp', 'Gross pay', 'Gross Pay (U)', 'Register', 'Earned fixed gross + OT + attendance bonus + misc income (+ production incentive + performance bonus + bus / rent for PR).', `±₹${c.tol}`],
      ['pf', 'PF', 'PF (V)', 'Earned basic, earned fixed gross', 'PF wage = higher of earned basic (or earned basic + DA, same column) and (gross pay ÷ 2, rounded), capped at ₹25,000; PF = 12% of it, rounded. A register still on (earned fixed gross ÷ 2) is shown as "Review".', 'Rounded to ₹1'],
      ['esi', 'ESI', 'ESI (W)', 'Fixed basic, earned basic, earned fixed gross', 'Not eligible when fixed basic is ₹21,000 or more. Otherwise 0.75% of the higher of earned basic and (gross pay ÷ 2, rounded); rounded up to the next rupee.', 'Round up to ₹1'],
      ['pt', 'Professional tax', 'PT (Z)', 'PT slabs (editable in the tool)', `Slab on earned fixed gross or on (gross pay − OT), per site: ${c.ptMode === 'auto' ? 'chosen automatically - the table and basis that agree with most of the site\'s register' : 'as set in the tool'}${c.ptBasis !== 'auto' ? ' (basis fixed: ' + ({ efg: 'earned fixed gross', gpot: 'gross pay − OT' })[c.ptBasis] + ')' : ''}. Revised other-sites slab: ${slab(c.ptSlabs.rev || [])}. GRT slab when "GRT" appears in the register's file, folder or zip name, the site or the LOCATION column (or as chosen in the tool). GRT: ${slab(c.ptSlabs.grt)}. Other sites: ${slab(c.ptSlabs.other)}. Above the last limit the last slab applies.`, 'Exact'],
      ['canteen', 'Canteen and late deduction', 'Canteen Deduction (X)', 'Salary deduction file, Late reports', `ID card + fine + food (+ ticket fare) from the salary deduction file + late deduction. Late deduction = fixed gross ÷ ${c.wd} (security staff: calendar days) ÷ 8 ÷ 60 × late minutes; not applied when fixed gross is above ₹${c.otCeil}.`, `±₹${c.tol}`],
      ['loan', 'Loan, advance and suspense', 'Loan (Y)', 'Salary advance, Suspense and Loan files', 'Salary advance + suspense + loan EMI, matched by employee code (same as the SUMIFS in the template). Files not provided are reported as "Info" because the amount cannot be verified.', 'Exact'],
      ['lwf', 'LWF', 'LWF (AA)', 'LWF amount entered in the tool', 'Only in the month LWF is deducted: register column − TDS from the salary deduction file must equal the LWF amount entered in the tool.', 'Exact'],
      ['tds', 'LWF / TDS', 'LWF (AA)', 'Salary deduction file (TDS), LWF amount entered in the tool', 'Register column = LWF (entered in the tool, only for the month it is deducted) + TDS from the salary deduction file.', 'Exact'],
      ['nps', 'NPS', 'NPS (AB)', 'Salary deduction file / NPS list', 'NPS amount for the employee code in the NPS list.', 'Exact'],
      ['other', 'Other deductions', 'Other Ded (AC)', 'Salary deduction file', 'Any other category in the salary deduction file, by employee code.', 'Exact'],
      ['td', 'Total deduction', 'Total Ded (AD)', 'Register', 'PF + ESI + PT + canteen + loan/suspense + LWF/TDS + NPS + other.', `±₹${c.tol}`],
      ['netcalc', 'Net pay arithmetic', 'Net Pay (AF)', 'Register', 'Register net pay against the register\'s own gross pay − total deduction, rounded to the nearest ₹10.', '±₹5'],
      ['net', 'Net pay', 'Net Pay (AF)', 'Verified gross pay and deductions', 'Gross pay − total deduction, rounded to the nearest ₹10. Deviations that only follow from an item already reported above are shown as "Explained" so the root cause is counted once.', '±₹5'],
      ['bank', 'Bank list', 'Net Pay (AF)', 'Bank list', 'Net pay in the register against the amount paid in the bank list (summed by employee code); duplicate bank rows or accounts are flagged.', '±₹0.5']
    ];
    return M.map(m => { const s = st[m[0]]; return { key: m[0], name: m[1], reg: m[2], src: m[3], rule: m[4], tol: m[5], stat: s || null }; });
  }

  const OPEN_POINTS = [
    'PF / ESI wage = higher of earned basic and gross pay ÷ 2 (checked against Oct-26 registers: Otto Ess MR 88/88, Factory PR 1162/1162). A register on earned fixed gross ÷ 2 is shown as Review.',
    'PR: PCS amount = Total Rate (Rounding); OT = fixed gross ÷ 26 ÷ 8 × 2, capped at the PCS excess; bus and rent are added to the balance split 60 / 40 (all as in the Oct-26 PR register).',
    'Long continuous absence threshold used for "holiday not paid" is 14 days; please confirm.',
    'Template formulas for earned gross (fixed gross ÷ days), PF (basic × 12%), ESI (gross ≤ 21,000 × 0.75%) and net pay (no ₹10 rounding) do not match the registers; the register rules above are used.',
    'Items marked Info could not be verified because the source file was not provided (see "Files not provided").'
  ];

  const sortFlags = fl => fl.slice().sort((a, b) => (ORDER.indexOf(a.check) < 0 ? 99 : ORDER.indexOf(a.check)) - (ORDER.indexOf(b.check) < 0 ? 99 : ORDER.indexOf(b.check)) || SEVR[a.sev] - SEVR[b.sev] || String(a.code).localeCompare(String(b.code), undefined, { numeric: true }));
  const impactOf = f => f.impact != null ? f.impact : (typeof f.diff === 'number' ? f.diff : null);

  function secTable(r) {
    return Object.keys(SEC).filter(k => r.stats[k]).map(k => { const s = r.stats[k]; return { key: k, name: SEC[k], checked: s.checked, ok: s.ok + s.round, explained: s.explained, info: s.info, review: s.review, critical: s.critical, amount: Math.round(s.amount) }; });
  }

  // ---------------------------------------------------------------- Excel
  async function buildExcel(r) {
    const ExcelJS = root.ExcelJS; const wb = new ExcelJS.Workbook(); wb.creator = '360PayChecker'; wb.created = new Date();
    const mn = monthName(r);
    const fill = c => ({ type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF' + c } });
    const thin = { style: 'thin', color: { argb: 'FFBFBFBF' } }; const box = { top: thin, left: thin, bottom: thin, right: thin };
    const head = (row, color, fontColor) => { row.eachCell(c => { c.fill = fill(color); c.font = { name: 'Cambria', bold: true, color: { argb: 'FF' + (fontColor || '000000') } }; c.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true }; c.border = box; }); };
    const sevFill = { critical: 'F8CBAD', review: 'FFE699', explained: 'C6E0B4', info: 'DDEBF7' };

    // ===== 1. Deviation Summary
    const ws1 = wb.addWorksheet('Deviation Summary', { views: [{ showGridLines: false }] });
    ws1.columns = [{ width: 34 }, { width: 11 }, { width: 11 }, { width: 11 }, { width: 11 }, { width: 11 }, { width: 11 }, { width: 18 }];
    ws1.mergeCells('A1:H1'); ws1.getCell('A1').value = 'Salary Verification - Deviation Summary'; ws1.getCell('A1').font = { name: 'Cambria', size: 16, bold: true, color: { argb: 'FF0B2014' } };
    ws1.mergeCells('A2:H2'); ws1.getCell('A2').value = `Month: ${mn}   |   ${({ mr: 'MR employees', pr: 'PR employees', all: 'MR and PR employees' })[r.cfg.wageScope] || 'MR employees'}   |   Prepared with 360PayChecker`; ws1.getCell('A2').font = { color: { argb: 'FF595959' } };
    const kp = [['Employees verified', r.totals.employees], ['Employees with no deviation', r.totals.clean], ['Employees to check', r.totals.needReview], ['Critical deviations', r.sevCount.critical], ['Review deviations', r.sevCount.review], ['Explained (supported by evidence)', r.sevCount.explained], ['Information (could not fully verify)', r.sevCount.info]];
    let rw = 4; kp.forEach(k => { ws1.getCell(rw, 1).value = k[0]; ws1.getCell(rw, 2).value = k[1]; ws1.getCell(rw, 1).border = box; ws1.getCell(rw, 2).border = box; ws1.getCell(rw, 2).font = { bold: true }; ws1.getCell(rw, 2).numFmt = '#,##0'; rw++; });
    // highlight critical (row 7), review (row 8), explained (row 9), info (row 10)
    [[7, 'critical'], [8, 'review'], [9, 'explained'], [10, 'info']].forEach(([row, k]) => { ws1.getCell(row, 1).fill = fill(sevFill[k]); ws1.getCell(row, 2).fill = fill(sevFill[k]); });
    rw += 1;
    if (r.sites && r.sites.length) {
      ws1.getCell(rw, 1).value = 'Site-wise result'; ws1.getCell(rw, 1).font = { bold: true, size: 12 }; rw++;
      const sh = ws1.getRow(rw); ['Site', 'Employees', 'Clean', 'To check', 'Critical', 'Review', 'Explained', 'Info'].forEach((t, i) => sh.getCell(i + 1).value = t); head(sh, 'F8A51A', '0B2014'); rw++;
      r.sites.forEach(x => { const row = ws1.getRow(rw++); [x.site, x.employees, x.clean, x.toCheck, x.critical, x.review, x.explained, x.info].forEach((v, i) => { const c = row.getCell(i + 1); c.value = v; c.border = box; if (i) c.numFmt = '#,##0'; }); if (x.critical) row.getCell(5).fill = fill(sevFill.critical); if (x.review) row.getCell(6).fill = fill(sevFill.review); });
      rw++;
    }
    ws1.getCell(rw, 1).value = 'Section-wise result (deviations first - see "Deviation List" for each employee)'; ws1.getCell(rw, 1).font = { bold: true, size: 12 }; rw++;
    const h = ws1.getRow(rw); ['Section', 'Checked', 'Matched', 'Explained', 'Review', 'Critical', 'Info', 'Amount at stake (Rs)'].forEach((t, i) => h.getCell(i + 1).value = t); head(h, 'F8A51A', '0B2014'); rw++;
    const sec = secTable(r); const first = rw;
    sec.forEach(s => { const row = ws1.getRow(rw++); [s.name, s.checked, s.ok, s.explained, s.review, s.critical, s.info, s.amount].forEach((v, i) => { const c = row.getCell(i + 1); c.value = v; c.border = box; if (i) c.numFmt = '#,##0'; }); if (s.critical) row.getCell(6).fill = fill(sevFill.critical); if (s.review) row.getCell(5).fill = fill(sevFill.review); });
    const tr = ws1.getRow(rw++); tr.getCell(1).value = 'Total';
    for (let i = 2; i <= 8; i++) tr.getCell(i).value = { formula: `SUM(${L(i)}${first}:${L(i)}${rw - 2})`, result: sec.reduce((a, s) => a + [0, s.checked, s.ok, s.explained, s.review, s.critical, s.info, s.amount][i - 1], 0) };
    tr.eachCell(c => { c.font = { bold: true }; c.border = box; c.numFmt = '#,##0'; });
    rw++;
    if (r.missing.length) { ws1.getCell(rw, 1).value = 'Not verified (source file not provided)'; ws1.getCell(rw, 1).font = { bold: true }; rw++; r.missing.forEach(m => { ws1.getCell(rw, 1).value = '• ' + m; rw++; }); rw++; }
    ws1.getCell(rw, 1).value = 'Sheets in this workbook'; ws1.getCell(rw, 1).font = { bold: true }; rw++;
    ['Deviation List - every critical / review deviation with a column for the Accounts / HR remark', 'Explained & Info - items supported by evidence or not fully verifiable', 'Method - how each check was done, source files, rules, settings and open points', 'Cur. Month SR - salary register with verified values and differences (template layout)', 'W. Days, OT, Late, Sal. Deduct, Loan, NPS, Bank List, Pre. Month SR - working data used'].forEach(t => { ws1.getCell(rw, 1).value = '• ' + t; rw++; });

    // ===== 2. Deviation List
    const act = sortFlags(r.flags.filter(f => f.sev === 'critical' || f.sev === 'review'));
    const ws2 = wb.addWorksheet('Deviation List', { views: [{ state: 'frozen', ySplit: 4, xSplit: 4 }] });
    ws2.mergeCells('A1:O1'); ws2.getCell('A1').value = `Deviations to be clarified - ${mn}`; ws2.getCell('A1').font = { size: 14, bold: true };
    ws2.getCell('A2').value = 'Accounts / HR: please give a remark for every row in the yellow column. Critical = difference of Rs 100 or more or a rule breach; Review = smaller difference or a basis difference.'; ws2.getCell('A2').font = { italic: true, color: { argb: 'FF595959' } };
    const cols2 = [['S.No', 6], ['Section', 22], ['Emp Code', 9], ['Name', 24], ['Site', 14], ['Unit', 9], ['Designation', 24], ['Severity', 10], ['Register value', 14], ['Verified value', 14], ['Difference', 11], ['Impact Rs', 10], ['What was found', 70], ['Accounts / HR remark', 36], ['Status', 12]];
    ws2.columns = cols2.map(c => ({ width: c[1] }));
    const hr2 = ws2.getRow(4); cols2.forEach((c, i) => hr2.getCell(i + 1).value = c[0]); head(hr2, 'F8A51A', '0B2014'); hr2.height = 30;
    act.forEach((f, i) => {
      const row = ws2.getRow(5 + i);
      [i + 1, f.check, f.code, f.name, f.site || '', f.unit, f.des, SEVN[f.sev], num(f.sr), num(f.ver), f.diff == null ? '' : f.diff, impactOf(f) == null ? '' : impactOf(f), f.msg, '', 'Open'].forEach((v, k) => { const c = row.getCell(k + 1); c.value = v; c.border = box; c.alignment = { vertical: 'top', wrapText: k === 12 || k === 13 }; });
      row.getCell(8).fill = fill(sevFill[f.sev]); row.getCell(14).fill = fill('FFF2CC');
    });
    if (act.length) { ws2.autoFilter = { from: { row: 4, column: 1 }, to: { row: 4 + act.length, column: cols2.length } }; for (let i = 0; i < act.length; i++) ws2.getCell(5 + i, 15).dataValidation = { type: 'list', allowBlank: true, formulae: ['"Open,Corrected,Accepted,Pending"'] }; }

    // ===== 3. Explained & Info
    const oth = sortFlags(r.flags.filter(f => f.sev === 'explained' || f.sev === 'info'));
    const ws3 = wb.addWorksheet('Explained & Info', { views: [{ state: 'frozen', ySplit: 3, xSplit: 4 }] });
    ws3.mergeCells('A1:L1'); ws3.getCell('A1').value = 'Explained (supported by evidence) and Information items'; ws3.getCell('A1').font = { size: 14, bold: true };
    const cols3 = [['S.No', 6], ['Section', 22], ['Emp Code', 9], ['Name', 24], ['Site', 14], ['Unit', 9], ['Type', 10], ['Register value', 14], ['Verified value', 14], ['Difference', 11], ['Evidence / explanation', 80], ['Remark', 30]];
    ws3.columns = cols3.map(c => ({ width: c[1] })); const hr3 = ws3.getRow(3); cols3.forEach((c, i) => hr3.getCell(i + 1).value = c[0]); head(hr3, 'E6F0E9', '0B2014');
    oth.forEach((f, i) => { const row = ws3.getRow(4 + i);[i + 1, f.check, f.code, f.name, f.site || '', f.unit, SEVN[f.sev], num(f.sr), num(f.ver), f.diff == null ? '' : f.diff, f.msg, ''].forEach((v, k) => { const c = row.getCell(k + 1); c.value = v; c.alignment = { vertical: 'top', wrapText: k === 10 }; }); row.getCell(7).fill = fill(sevFill[f.sev]); });
    if (oth.length) ws3.autoFilter = { from: { row: 3, column: 1 }, to: { row: 3 + oth.length, column: cols3.length } };

    // ===== 4. Method
    const ws4 = wb.addWorksheet('Method', { views: [{ showGridLines: false }] });
    ws4.columns = [{ width: 5 }, { width: 26 }, { width: 24 }, { width: 34 }, { width: 80 }, { width: 14 }, { width: 9 }, { width: 9 }, { width: 9 }, { width: 9 }, { width: 9 }];
    ws4.mergeCells('A1:K1'); ws4.getCell('A1').value = `Verification method - ${mn}`; ws4.getCell('A1').font = { size: 14, bold: true };
    ws4.mergeCells('A2:K2'); ws4.getCell('A2').value = 'Every check recomputes the value from the source files and compares it with the salary register. Each check is run on its own, taking the register value of earlier items, so a single root cause is reported once.'; ws4.getCell('A2').alignment = { wrapText: true }; ws4.getRow(2).height = 32;
    const hr4 = ws4.getRow(4); ['#', 'Check', 'Register column', 'Verified from (source)', 'Method / rule', 'Tolerance', 'Checked', 'Matched', 'Explained', 'Review', 'Critical'].forEach((t, i) => hr4.getCell(i + 1).value = t); head(hr4, 'F8A51A', '0B2014');
    methodRows(r).forEach((m, i) => { const s = m.stat; const row = ws4.getRow(5 + i);[i + 1, m.name, m.reg, m.src, m.rule, m.tol, s ? s.checked : 'n/a', s ? s.ok + s.round : '', s ? s.explained : '', s ? s.review : '', s ? s.critical : ''].forEach((v, k) => { const c = row.getCell(k + 1); c.value = v; c.border = box; c.alignment = { vertical: 'top', wrapText: true }; }); });
    let m4 = 5 + methodRows(r).length + 1;
    const block = (title, lines) => { ws4.getCell(m4, 1).value = title; ws4.getCell(m4, 1).font = { bold: true, size: 12 }; m4++; lines.forEach(t => { ws4.mergeCells(m4, 2, m4, 11); ws4.getCell(m4, 2).value = t; ws4.getCell(m4, 2).alignment = { wrapText: true, vertical: 'top' }; ws4.getRow(m4).height = Math.max(16, Math.ceil(String(t).length / 150) * 16); m4++; }); m4++; };
    block('How to read the result', ['Critical - difference of Rs 100 or more, or a rule breach (for example ESI deducted above the eligibility limit).', 'Review - difference below Rs 100, or the register uses a different basis (for example PF on gross pay ÷ 2).', 'Explained - the register differs from the recomputed value but is supported by evidence (fixation form, muster roll, rule, or an earlier deviation already reported).', 'Info - could not be fully verified (source file missing) or leave report and muster roll disagree while the register agrees with one of them.', 'Rounding: components are rounded individually; the net pay is rounded to Rs 10.']);
    block('Files read', r.log.map(l => l.file + ' - ' + l.note));
    block('Files not provided (those checks are limited)', r.missing.length ? r.missing : ['None']);
    const c = r.cfg;
    block('Settings used', [`Working days ${c.wdAuto ? 'auto per site from the register (' + (c.wdBySite || []).join(', ') + ')' : c.wd + ' (entered)'}; security staff use calendar days. Holidays used: ${(c.holidaysUsed || []).join('; ') || 'none'}. Long absence limit ${c.longAbsent} days.`, `OT ceiling Rs ${c.otCeil}; OT divisor ${c.otDivisor}; factor ${c.otFactor}. Attendance bonus Rs ${c.bonusAmt}; accepted types: ${c.bonusOkTypes.join(', ')}.`, `LWF deducted this month: ${c.lwfOn ? 'Yes, Rs ' + c.lwfAmt : 'No'}. Verified up to: ${c.scope}.`, `PT slabs GRT: ${c.ptSlabs.grt.map((s, i, a) => (s[0] >= 1e8 ? 'above ' + a[i - 1][0] : '≤' + s[0]) + '→' + s[1]).join(', ')}; others: ${c.ptSlabs.other.map((s, i, a) => (s[0] >= 1e8 ? 'above ' + a[i - 1][0] : '≤' + s[0]) + '→' + s[1]).join(', ')}.`]);
    block('Open points for confirmation', OPEN_POINTS);
    block('Working sheets in this file', ['Cur. Month SR - register on the left (yellow), verified values (green), differences (orange) and values adjusted after a remark (blue). Differences carry forward, so a wrong paid-day count also shows in earned gross, PF, ESI and net pay; the root cause is in the Deviation List.', 'To accept a deviation, type the accepted value in the blue "Adjusted" column; the verified column, the differences and the totals update.', 'W. Days, OT, Late, Sal. Deduct, Loan, NPS, Pre. Month SR and Bank List hold the data used for the verification.']);

    // ===== 5. Cur. Month SR
    const ws = wb.addWorksheet('Cur. Month SR', { views: [{ state: 'frozen', xSplit: 6, ySplit: 3 }] });
    const REG = [['Location', 'location', 9], ['Wage Type', null, 8], ['Emp Code', 'codeN', 9], ['Unit', 'unit', 9], ['Emp Code', 'code', 9], ['Emp Name', 'name', 24], ['Designation', 'des', 24], ['Fixed Basic', 'fBasic', 9], ['Fixed HRA', 'fHra', 9], ['Fixed Washing', 'fWash', 9], ['Fixed Other', 'fOther', 9], ['Fixed Gross', 'fg', 10], ['Paid Days', 'days', 8], ['Basic', 'basic', 9], ['HRA', 'hra', 9], ['Washing', 'wash', 9], ['Other', 'other', 9], ['Earned Fixed Gross', 'efg', 11], ['OT', 'ot', 8], ['Att. Bonus', 'bonus', 8], ['Gross Pay', 'gp', 10], ['PF', 'pf', 8], ['ESI', 'esi', 8], ['Canteen Ded', 'canteen', 9], ['Loan', 'loan', 8], ['PT', 'pt', 7], ['LWF / TDS', 'lwf', 8], ['NPS', 'nps', 8], ['Other Ded', 'otherDed', 8], ['Total Ded', 'td', 10], ['Misc', 'misc', 7], ['Net Pay', 'net', 10], ['New Join', null, 8], ['All Remarks', null, 60]];
    const nReg = REG.length; // 34 -> AH
    const V = [['des', 'Designation', 24], ['fg', 'Fixed Gross', 10], ['days', 'Paid Days', 8], ['efg', 'Earned Fixed Gross', 11], ['ot', 'OT', 8], ['bonus', 'Att. Bonus', 8], ['prEarn', 'PR Incentive + Bus / Rent', 11], ['gp', 'Gross Pay', 10], ['pf', 'PF', 8], ['esi', 'ESI', 8], ['id', 'ID Card', 8], ['fine', 'Fine', 8], ['food', 'Food', 8], ['ticket', 'Ticket', 8], ['late', 'Late', 8], ['canteen', 'Canteen Ded', 9], ['adv', 'Advance', 8], ['sus', 'Suspense', 8], ['ln', 'Loan EMI', 8], ['loanTot', 'Loan Total', 9], ['pt', 'PT', 7], ['lwf', 'LWF / TDS', 8], ['nps', 'NPS', 8], ['other', 'Other Ded', 8], ['td', 'Total Ded', 10], ['net', 'Net Pay', 10]];
    const vStart = nReg + 2; const vc = {}; V.forEach((v, i) => vc[v[0]] = vStart + i);
    const D = [['des', 'Designation', 'des', 'des'], ['fg', 'Fixed Gross', 'fg', 'fg'], ['days', 'Paid Days', 'days', 'days'], ['efg', 'Earned Fixed Gross', 'efg', 'efg'], ['ot', 'OT', 'ot', 'ot'], ['bonus', 'Att. Bonus', 'bonus', 'bonus'], ['gp', 'Gross Pay', 'gp', 'gp'], ['pf', 'PF', 'pf', 'pf'], ['esi', 'ESI', 'esi', 'esi'], ['canteen', 'Canteen Ded', 'canteen', 'canteen'], ['loan', 'Loan', 'loan', 'loanTot'], ['pt', 'PT', 'pt', 'pt'], ['lwf', 'LWF / TDS', 'lwf', 'lwf'], ['nps', 'NPS', 'nps', 'nps'], ['other', 'Other Ded', 'otherDed', 'other'], ['td', 'Total Ded', 'td', 'td'], ['net', 'Net Pay', 'net', 'net']];
    const regIdx = {}; REG.forEach((c, i) => { if (c[1]) regIdx[c[1]] = i + 1; });
    const dStart = vStart + V.length + 1; const dc = {}; D.forEach((d, i) => dc[d[0]] = dStart + i);
    const aStart = dStart + D.length + 1; const ac = {}; D.forEach((d, i) => ac[d[0]] = aStart + i);
    const vOfD = {}; D.forEach(d => vOfD[d[0]] = vc[d[3]]);
    const bankStart = aStart + D.length + 1; const bnk = r.sources.bank;
    const extra = bankStart + (bnk ? 2 : 0); // deviation count, remark
    const lastCol = extra + 1;
    ws.getCell('E1').value = r.cfg.wd; ws.getCell('F1').value = new Date(Date.UTC(r.month.y, r.month.m, 1)); ws.getCell('F1').numFmt = 'mmm-yy'; ws.getCell('E1').fill = ws.getCell('F1').fill = fill('FFFF00');
    ws.getCell('A1').value = 'Working days / Month'; ws.getCell('A1').font = { bold: true };
    const mkGroup = (c1, c2, t, color) => { ws.mergeCells(1, c1, 1, c2); const c = ws.getCell(1, c1); c.value = t; c.fill = fill(color); c.font = { bold: true }; c.alignment = { horizontal: 'center' }; };
    mkGroup(vStart, vStart + V.length - 1, 'From HR / source data (verified values)', 'C6E0B4');
    mkGroup(dStart, dStart + D.length - 1, 'Verification - difference (register − verified)', 'F8CBAD');
    mkGroup(aStart, aStart + D.length - 1, 'Adjusted based on remarks (type accepted value)', 'BDD7EE');
    if (bnk) mkGroup(bankStart, bankStart + 1, 'Bank List check', 'FFE699');
    const hrow = ws.getRow(3);
    REG.forEach((c, i) => { hrow.getCell(i + 1).value = c[0]; ws.getColumn(i + 1).width = c[2]; });
    V.forEach((v, i) => { hrow.getCell(vStart + i).value = v[1]; ws.getColumn(vStart + i).width = v[2]; });
    D.forEach((d, i) => { hrow.getCell(dStart + i).value = d[1]; ws.getColumn(dStart + i).width = 10; hrow.getCell(aStart + i).value = d[1] + ' (adj.)'; ws.getColumn(aStart + i).width = 10; });
    if (bnk) { hrow.getCell(bankStart).value = 'Bank Amount'; hrow.getCell(bankStart + 1).value = 'Bank Deviation'; ws.getColumn(bankStart).width = 11; ws.getColumn(bankStart + 1).width = 11; }
    hrow.getCell(extra).value = 'Deviations'; hrow.getCell(extra + 1).value = 'Accounts / HR remark'; ws.getColumn(extra).width = 10; ws.getColumn(extra + 1).width = 40;
    hrow.height = 42;
    for (let c = 1; c <= lastCol; c++) { const cell = hrow.getCell(c); if (c <= nReg) cell.fill = fill('FFFF00'); else if (c >= vStart && c < vStart + V.length) cell.fill = fill('C6E0B4'); else if (c >= dStart && c < dStart + D.length) cell.fill = fill('F4B084'); else if (c >= aStart && c < aStart + D.length) cell.fill = fill('BDD7EE'); else if (c >= bankStart && c < bankStart + 2 && bnk) cell.fill = fill('FFE699'); else if (c >= extra) cell.fill = fill('FFFF00'); if (cell.fill) { cell.font = { bold: true }; cell.alignment = { wrapText: true, horizontal: 'center', vertical: 'middle' }; cell.border = box; } }
    const R0 = 4; const RN = R0 + r.emps.length - 1;
    const bankSum = new Map(); (r.tables.bank || []).forEach(b => bankSum.set(String(b.code), (bankSum.get(String(b.code)) || 0) + (+b.amt || 0)));
    const subtot = {}; D.forEach(d => subtot[d[0]] = 0);
    const canOK = !!(r.sources.saldeduct || r.sources.late); const loanOK = !!(r.sources.advance && r.sources.suspense && r.sources.loan);
    const cnt = new Map(); r.flags.forEach(f => { if (f.sev === 'critical' || f.sev === 'review') cnt.set(f.code, (cnt.get(f.code) || 0) + 1); });
    r.emps.forEach((e, i) => {
      const x = e.sr, v = e.v, o = e.o || {}, rr = R0 + i; const row = ws.getRow(rr);
      const reg = [x.location || x.site || '', x.wage || 'MR', +x.code || x.code, x.unit, x.code, x.name, x.des, x.fBasic, x.fHra, x.fWash, x.fOther, x.fg, x.days, x.basic, x.hra, x.wash, x.other, x.efg, x.ot, x.bonus, x.gp, x.pf, x.esi, x.canteen, x.loan, x.pt, x.lwf, x.nps, x.otherDed, x.td, x.misc, x.net, e.isNew ? 'Y' : '', (e.remarks || []).join(' | ')];
      reg.forEach((val, k) => { row.getCell(k + 1).value = val; });
      const adj = {}; D.forEach(d => { const k = d[0]; const vk = d[3]; const ov = o[k]; const base = v[vk]; if (ov !== undefined && ov !== base) adj[k] = ov; });
      const ev = {}; // effective verified
      V.forEach(vv => { const k = vv[0]; ev[k] = (adj[k] !== undefined) ? adj[k] : v[k]; if (k === 'loanTot') ev[k] = adj.loan !== undefined ? adj.loan : v.loanTot; });
      const aref = k => L(ac[k]) + rr;
      const sumRng = (a, b) => `SUM(${L(vc[a])}${rr}:${L(vc[b])}${rr})`;
      V.forEach(vv => {
        const k = vv[0]; const cell = row.getCell(vc[k]); let val = ev[k]; const ak = k === 'loanTot' ? 'loan' : k;
        const hasAdj = D.some(d => d[0] === ak) && !['id', 'fine', 'food', 'ticket', 'late', 'adv', 'sus', 'ln'].includes(k);
        let base;
        if (k === 'gp') base = `${L(vc.efg)}${rr}+${L(vc.ot)}${rr}+${L(vc.bonus)}${rr}+${L(vc.prEarn)}${rr}+${L(regIdx.misc)}${rr}`;
        else if (k === 'canteen' && canOK) base = sumRng('id', 'late');
        else if (k === 'loanTot' && loanOK) base = sumRng('adv', 'ln');
        else if (k === 'td') base = `SUM(${L(vc.pf)}${rr}:${L(vc.esi)}${rr},${L(vc.canteen)}${rr},${L(vc.loanTot)}${rr}:${L(vc.other)}${rr})`;
        else if (k === 'net') base = `ROUND(${L(vc.gp)}${rr}-${L(vc.td)}${rr},-1)`;
        else base = null;
        if (hasAdj) { const bv = base || String(typeof v[k === 'loanTot' ? 'loanTot' : k] === 'string' ? JSON.stringify(v[k]) : v[k === 'loanTot' ? 'loanTot' : k]); cell.value = { formula: `IF(${aref(ak)}="",${bv},${aref(ak)})`, result: val }; }
        else if (base && ['canteen', 'loanTot'].includes(k)) cell.value = { formula: base, result: val };
        else cell.value = val;
      });
      D.forEach(d => {
        const k = d[0]; const rcol = L(regIdx[d[2]]) + rr; const vcol = L(vOfD[k]) + rr; const dcell = row.getCell(dc[k]);
        if (k === 'des') { const dv = String(x.des).trim().toUpperCase() === String(ev.des).trim().toUpperCase() ? 0 : 1; dcell.value = { formula: `IF(UPPER(TRIM(${rcol}))=UPPER(TRIM(${vcol})),0,1)`, result: dv }; subtot[k] += dv; }
        else { const regv = x[d[2]]; const dv = Math.round((regv - ev[d[3]]) * 100) / 100; dcell.value = { formula: `${rcol}-${vcol}`, result: dv }; if (dv !== 0) subtot[k] += Math.abs(dv) > 0 ? 1 : 0; }
        if (adj[k] !== undefined) row.getCell(ac[k]).value = adj[k];
      });
      if (bnk) { const ba = bankSum.get(String(x.code)) || 0; row.getCell(bankStart).value = { formula: `SUMIFS('Bank List'!$C:$C,'Bank List'!$A:$A,${L(5)}${rr})`, result: ba }; row.getCell(bankStart + 1).value = { formula: `${L(regIdx.net)}${rr}-${L(bankStart)}${rr}`, result: x.net - ba }; }
      row.getCell(extra).value = cnt.get(x.code) || 0;
    });
    // subtotal row (row 2) of mismatch counts
    ws.getCell(2, 1).value = 'Rows with difference →'; ws.getCell(2, 1).font = { bold: true };
    D.forEach(d => { const col = L(dc[d[0]]); const c = ws.getCell(2, dc[d[0]]); c.value = { formula: `SUMPRODUCT(SUBTOTAL(103,OFFSET(${col}${R0},ROW(${col}${R0}:${col}${RN})-ROW(${col}${R0}),0,1))*(${col}${R0}:${col}${RN}<>0))`, result: subtot[d[0]] }; c.font = { bold: true }; c.fill = fill('FCE4D6'); });
    // number formats + conditional formats
    for (let c = 8; c <= lastCol; c++) { if (c === vc.des) continue; ws.getColumn(c).numFmt = '#,##0.##;-#,##0.##;0'; }
    ws.getColumn(7).numFmt = 'General'; ws.getColumn(vc.des).numFmt = 'General'; ws.getColumn(regIdx.name).numFmt = 'General';
    D.forEach(d => { const col = L(dc[d[0]]); ws.addConditionalFormatting({ ref: `${col}${R0}:${col}${RN}`, rules: [{ type: 'expression', formulae: [`AND(${col}${R0}<>0,${col}${R0}<>"")`], style: { fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFF8CBAD' } }, font: { color: { argb: 'FF9C0006' }, bold: true } } }] }); });
    ws.autoFilter = { from: { row: 3, column: 1 }, to: { row: RN, column: lastCol } };

    // ===== data sheets
    const nameBy = new Map(r.emps.map(e => [String(e.code), e.name])); const emp = new Map(r.emps.map(e => [String(e.code), e]));
    const dataSheet = (name, headers, rows, widths, color) => { const w = wb.addWorksheet(name, { views: [{ state: 'frozen', ySplit: 1 }] }); w.columns = headers.map((h, i) => ({ width: (widths && widths[i]) || 12 })); const hr = w.getRow(1); headers.forEach((t, i) => hr.getCell(i + 1).value = t); head(hr, color || 'FFFF00'); rows.forEach(rw => w.addRow(rw)); if (rows.length) w.autoFilter = { from: { row: 1, column: 1 }, to: { row: 1 + rows.length, column: headers.length } }; return w; };
    const tb = r.tables;
    dataSheet('Pre. Month SR', ['Emp Code', 'Name', 'Designation', 'Fixed Gross'], tb.prev.map(([k, p]) => [+k || k, p.name || '', p.des, p.fg]), [10, 26, 28, 12]);
    dataSheet('W. Days', ['Emp Code', 'Name', 'Site', 'Unit', 'DOJ (new join)', 'Register paid days', 'Verified paid days', 'Leave days (LD/LOP/ESI)', 'Days before DOJ', 'Continuous absence days', 'Holiday not paid', 'Muster paid days', 'Difference', 'Remark'], r.emps.map(e => [+e.code || e.code, e.name, e.site || '', e.unit, e.doj || '', e.sr.days, e.vpd, e.leaveDays, e.njDays, e.trail, e.holLostDays ? e.holLostDays + ' - ' + e.holTxt : '', e.mpd == null ? '' : e.mpd, e.sr.days - e.vpd, e.prDays ? 'PR - register days used (not recounted from leave report)' : (e.remarks || []).filter(t => /^Paid days/.test(t)).join(' ')]), [10, 24, 14, 9, 12, 10, 10, 11, 10, 11, 9, 10, 9, 50]);
    dataSheet('OT', ['Emp Code', 'Name', 'OT minutes', 'Fixed Gross', 'Fixed Basic', 'OT rate / hr', 'OT amount (report)', 'Eligible', 'Verified OT', 'Register OT'], r.emps.filter(e => e.v.mins > 0 || e.sr.ot > 0).map(e => [+e.code || e.code, e.name, e.v.mins, e.sr.fg, e.sr.fBasic, e.v.otRate, Math.round(e.v.mins / 60 * e.v.otRate), e.v.noOT ? 'No (fixed gross above ceiling)' : 'Yes', e.v.ot, e.sr.ot]), [10, 24, 10, 11, 11, 11, 13, 28, 11, 11]);
    dataSheet('Sal. Deduct', ['Emp Code', 'Name', 'ID Card', 'Fine', 'Food', 'Ticket', 'Total', 'TDS', 'NPS', 'Other'], (() => { const codes = new Set([...tb.sdRows.map(a => a[0]), ...tb.tds.map(a => a[0]), ...tb.nps.map(a => a[0]), ...tb.other.map(a => a[0])]); const sd = new Map(tb.sdRows), td = new Map(tb.tds), np = new Map(tb.nps), ot = new Map(tb.other); return [...codes].map(c => { const s = sd.get(c) || { id: 0, fine: 0, food: 0, ticket: 0 }; return [+c || c, nameBy.get(c) || (td.get(c) || np.get(c) || {}).name || '', s.id, s.fine, s.food, s.ticket, s.id + s.fine + s.food + s.ticket, (td.get(c) || {}).amt || 0, (np.get(c) || {}).amt || 0, ot.get(c) || 0]; }); })(), [10, 26, 9, 9, 9, 9, 9, 9, 9, 9]);
    dataSheet('Late', ['Emp Code', 'Name', 'Late minutes', 'Fixed Gross', 'Deduction', 'Note'], r.emps.filter(e => e.v.lateMin > 0).map(e => [+e.code || e.code, e.name, e.v.lateMin, e.sr.fg, e.v.late, e.sr.fg > r.cfg.otCeil ? 'Fixed gross above ceiling - late not deducted' : '']), [10, 26, 12, 12, 11, 44]);
    dataSheet('Loan', ['Emp Code', 'Name', 'Advance', 'Suspense', 'Loan EMI', 'Total', 'Register loan'], r.emps.filter(e => e.v.adv || e.v.sus || e.v.ln || e.sr.loan).map(e => [+e.code || e.code, e.name, e.v.adv, e.v.sus, e.v.ln, e.v.adv + e.v.sus + e.v.ln, e.sr.loan]), [10, 26, 10, 10, 10, 10, 12]);
    if (r.sources.pcs) dataSheet('PCS', ['Emp Code', 'Name', 'Site', 'Grade', 'Fixed gross', 'PCS amount', 'Salary base', 'Excess', 'Shortfall', 'Grade salary (PCS)', 'OT (register)', 'Bus + Rent', 'Balance', 'Prod. incentive (verified)', 'Perf. bonus (verified)', 'Prod. incentive (register)', 'Perf. bonus (register)', 'Difference'], r.emps.filter(e => e.wage === 'PR').map(e => { const p = e.pcs || {}; return [+e.code || e.code, e.name, e.site || '', e.gradeName || 'not a grade', e.sr.fg, p.total || 0, p.base || 0, p.excess || 0, p.shortfall || 0, p.grade || 0, e.sr.ot, p.br || 0, p.bal || 0, p.pi || 0, p.pb || 0, e.sr.pi, e.sr.pb, e.sr.pi + e.sr.pb - (p.pi || 0) - (p.pb || 0)]; }), [10, 24, 14, 12, 10, 11, 11, 10, 10, 11, 10, 10, 10, 13, 13, 13, 13, 11]);
    dataSheet('Bank List', ['Emp Code', 'Name', 'Amount', 'Sheet', 'Account', 'IFSC'], tb.bank.map(b => [+b.code || b.code, b.name, b.amt, b.sheet, b.acc || '', b.ifsc || '']), [10, 26, 12, 14, 18, 14]);
    // sheet order: summary sheets first (already added first)
    const buf = await wb.xlsx.writeBuffer(); return buf;
  }

  // ---------------------------------------------------------------- PDF
  async function buildPDF(r) {
    const jsPDF = (root.jspdf && root.jspdf.jsPDF) || root.jsPDF; const doc = new jsPDF({ orientation: 'landscape', unit: 'pt', format: 'a4' });
    const W = doc.internal.pageSize.getWidth(), mn = monthName(r); const G = [248, 165, 26], INK = [11, 32, 20];
    const rs = v => (typeof v === 'number') ? v.toLocaleString('en-IN') : (v == null ? '' : String(v));
    try { const LG = root.CB_LOGOS; if (LG) { doc.addImage(LG.otto, 'PNG', 40, 18, 40, 40); doc.addImage(LG.cb, 'JPEG', W - 40 - 94, 26, 94, 31); } } catch (e) {} doc.setFont('times', 'bold'); doc.setFontSize(18); doc.setTextColor(...INK); doc.text('Otto Clothing Pvt Ltd', W / 2, 44, { align: 'center' }); doc.setDrawColor(...G); doc.setLineWidth(2.5); doc.line(40, 62, W - 40, 62); doc.setLineWidth(1); doc.setFontSize(15); doc.text('Salary Verification Report', 40, 50 + 30); doc.setFont('times', 'normal');
    doc.setFont('times', 'normal'); doc.setFontSize(11); doc.setTextColor(90); doc.text(`${mn}  |  ${({ mr: 'MR employees', pr: 'PR employees', all: 'MR and PR employees' })[r.cfg.wageScope] || 'MR employees'}  |  360PayChecker`, 40, 94);
    const k = [['Employees verified', r.totals.employees], ['No deviation', r.totals.clean], ['To check', r.totals.needReview], ['Critical', r.sevCount.critical], ['Review', r.sevCount.review], ['Explained', r.sevCount.explained]];
    k.forEach((t, i) => { const x = 40 + i * 130; doc.setDrawColor(220, 226, 234); doc.roundedRect(x, 108, 120, 50, 4, 4); doc.setFontSize(18); doc.setTextColor(i === 3 ? 200 : i === 4 ? 176 : 11, i === 3 ? 70 : i === 4 ? 125 : 32, i === 3 ? 59 : i === 4 ? 24 : 20); doc.setFont('times', 'bold'); doc.text(rs(t[1]), x + 10, 135); doc.setFontSize(9); doc.setFont('times', 'normal'); doc.setTextColor(100); doc.text(t[0], x + 10, 150); });
    doc.setFontSize(13); doc.setTextColor(30); doc.setFont('times', 'bold'); doc.text('1. Deviations - section-wise result', 40, 185);
    const sec = secTable(r);
    doc.autoTable({ startY: 195, head: [['Section', 'Checked', 'Matched', 'Explained', 'Review', 'Critical', 'Info', 'Amount at stake (Rs)']], body: sec.map(s => [s.name, rs(s.checked), rs(s.ok), rs(s.explained), rs(s.review), rs(s.critical), rs(s.info), rs(s.amount)]), styles: { font: 'times', fontSize: 9, cellPadding: 3 }, headStyles: { textColor: INK, fillColor: G }, columnStyles: { 1: { halign: 'right' }, 2: { halign: 'right' }, 3: { halign: 'right' }, 4: { halign: 'right' }, 5: { halign: 'right' }, 6: { halign: 'right' }, 7: { halign: 'right' } }, didParseCell: d => { if (d.section === 'body' && d.column.index === 5 && d.cell.raw !== '0') d.cell.styles.fillColor = [251, 228, 225]; if (d.section === 'body' && d.column.index === 4 && d.cell.raw !== '0') d.cell.styles.fillColor = [255, 230, 153]; } });
    if (r.sites && r.sites.length > 1) { doc.setFontSize(13); doc.setTextColor(30); doc.setFont('times', 'bold'); doc.text('Site-wise result', 40, doc.lastAutoTable.finalY + 24); doc.autoTable({ startY: doc.lastAutoTable.finalY + 32, head: [['Site', 'Employees', 'Clean', 'To check', 'Critical', 'Review', 'Explained', 'Info']], body: r.sites.map(x => [x.site, rs(x.employees), rs(x.clean), rs(x.toCheck), rs(x.critical), rs(x.review), rs(x.explained), rs(x.info)]), styles: { font: 'times', fontSize: 9, cellPadding: 3 }, headStyles: { textColor: INK, fillColor: G }, columnStyles: { 1: { halign: 'right' }, 2: { halign: 'right' }, 3: { halign: 'right' }, 4: { halign: 'right' }, 5: { halign: 'right' }, 6: { halign: 'right' }, 7: { halign: 'right' } } }); }
    if (r.missing.length) { let y = doc.lastAutoTable.finalY + 18; doc.setFontSize(10); doc.setFont('times', 'bold'); doc.setTextColor(176, 125, 24); doc.text('Not verified (source file not provided): ' + r.missing.join('; '), 40, y, { maxWidth: W - 80 }); }
    // deviations
    doc.addPage(); doc.setFontSize(13); doc.setFont('times', 'bold'); doc.setTextColor(30); doc.text(`2. Deviation list - critical and review (${r.sevCount.critical + r.sevCount.review})`, 40, 40);
    const act = sortFlags(r.flags.filter(f => f.sev === 'critical' || f.sev === 'review'));
    doc.autoTable({ startY: 50, head: [['Section', 'Code', 'Name', 'Site / Unit', 'Severity', 'Register', 'Verified', 'Diff', 'What was found', 'Accounts / HR remark']], body: act.map(f => [f.check, f.code, f.name, [f.site, f.unit].filter(Boolean).join(' / '), SEVN[f.sev], rs(num(f.sr)), rs(num(f.ver)), f.diff == null ? '' : rs(f.diff), f.msg, '']), styles: { font: 'times', fontSize: 7, cellPadding: 2, overflow: 'linebreak' }, headStyles: { textColor: INK, fillColor: G }, columnStyles: { 0: { cellWidth: 62 }, 1: { cellWidth: 34 }, 2: { cellWidth: 70 }, 3: { cellWidth: 36 }, 4: { cellWidth: 40 }, 5: { cellWidth: 42, halign: 'right' }, 6: { cellWidth: 42, halign: 'right' }, 7: { cellWidth: 34, halign: 'right' }, 8: { cellWidth: 'auto' }, 9: { cellWidth: 90 } }, didParseCell: d => { if (d.section === 'body' && d.column.index === 4) d.cell.styles.fillColor = d.cell.raw === 'Critical' ? [251, 228, 225] : [255, 230, 153]; }, margin: { left: 40, right: 40 } });
    // method
    doc.addPage(); doc.setFontSize(13); doc.setFont('times', 'bold'); doc.text('3. Method - how each check was done', 40, 40);
    doc.autoTable({ startY: 50, head: [['Check', 'Register column', 'Verified from', 'Method / rule', 'Tolerance']], body: methodRows(r).filter(m => m.stat).map(m => [m.name, m.reg, m.src, m.rule, m.tol]), styles: { font: 'times', fontSize: 7.5, cellPadding: 3, overflow: 'linebreak' }, headStyles: { textColor: INK, fillColor: G }, columnStyles: { 0: { cellWidth: 90 }, 1: { cellWidth: 90 }, 2: { cellWidth: 120 }, 3: { cellWidth: 'auto' }, 4: { cellWidth: 55 } }, margin: { left: 40, right: 40 } });
    let y = doc.lastAutoTable.finalY + 20; if (y > 500) { doc.addPage(); y = 50; }
    doc.setFontSize(11); doc.setFont('times', 'bold'); doc.text('Open points for confirmation', 40, y); doc.setFont('times', 'normal'); doc.setFontSize(9);
    OPEN_POINTS.forEach(t => { const ln = doc.splitTextToSize('• ' + t, W - 80); y += 14; if (y + ln.length * 11 > 560) { doc.addPage(); y = 50; } doc.text(ln, 40, y); y += (ln.length - 1) * 11; });
    const n = doc.internal.getNumberOfPages(); for (let i = 1; i <= n; i++) { doc.setPage(i); doc.setFontSize(8); doc.setTextColor(130); doc.text(`Salary verification - ${mn} - page ${i} of ${n}`, 40, doc.internal.pageSize.getHeight() - 20); }
    return doc.output('arraybuffer');
  }

  // ---------------------------------------------------------------- PPT
  async function buildPPT(r) {
    const P = root.PptxGenJS || root.pptxgen; const p = new P(); p.layout = 'LAYOUT_WIDE'; const mn = monthName(r);
    const G = '0B2014', O = 'F8A51A', F = 'Cambria';
    const LG = root.CB_LOGOS; const title = (s, t) => { s.addText(t, { x: 0.5, y: 0.3, w: 10.5, h: 0.7, fontFace: F, fontSize: 26, bold: true, color: G }); s.addShape(p.ShapeType.line, { x: 0.5, y: 1.02, w: 12.3, h: 0, line: { color: O, width: 2.5 } }); if (LG) { try { s.addImage({ data: LG.cb, x: 11.3, y: 0.38, w: 1.5, h: 0.5 }); } catch (e) {} } };
    const foot = s => s.addText(`Salary verification - ${mn}`, { x: 0.5, y: 7.05, w: 8, h: 0.3, fontSize: 10, color: '888888', fontFace: F });
    let s = p.addSlide(); s.background = { color: G }; s.addShape(p.ShapeType.rect, { x: 0, y: 5.2, w: 13.33, h: 0.08, fill: { color: O }, line: { color: O } }); if (LG) { try { s.addShape(p.ShapeType.roundRect, { x: 0.6, y: 0.5, w: 1.4, h: 1.4, fill: { color: 'FFFFFF' }, line: { color: 'FFFFFF' }, rectRadius: 0.1 }); s.addImage({ data: LG.otto, x: 0.7, y: 0.6, w: 1.2, h: 1.2 }); s.addShape(p.ShapeType.roundRect, { x: 10.6, y: 0.75, w: 2.2, h: 0.85, fill: { color: 'FFFFFF' }, line: { color: 'FFFFFF' }, rectRadius: 0.08 }); s.addImage({ data: LG.cb, x: 10.75, y: 0.9, w: 1.9, h: 0.6 }); s.addText('Otto Clothing Pvt Ltd', { x: 2.1, y: 0.85, w: 8, h: 0.7, fontSize: 24, bold: true, color: 'FFFFFF', fontFace: F }); } catch (e) {} }
    s.addText('Salary Verification', { x: 0.7, y: 2.3, w: 12, h: 1, fontSize: 44, bold: true, color: 'FFFFFF', fontFace: F });
    s.addText(`${mn}  |  ${({ mr: 'MR employees', pr: 'PR employees', all: 'MR and PR employees' })[r.cfg.wageScope] || 'MR employees'}`, { x: 0.7, y: 3.4, w: 12, h: 0.6, fontSize: 22, color: 'F8A51A', fontFace: F });
    s.addText('Deviations, method and sign-off', { x: 0.7, y: 4.1, w: 12, h: 0.5, fontSize: 16, color: 'F8A51A', fontFace: F });
    s = p.addSlide(); title(s, 'Result at a glance');
    const kp = [['Employees verified', r.totals.employees, '0B2014'], ['No deviation', r.totals.clean, '2E7D4F'], ['Employees to check', r.totals.needReview, 'B07D18'], ['Critical', r.sevCount.critical, 'C8463B'], ['Review', r.sevCount.review, 'B07D18'], ['Explained', r.sevCount.explained, '2E7D4F']];
    kp.forEach((k, i) => { const x = 0.5 + (i % 3) * 4.15, y = 1.4 + Math.floor(i / 3) * 1.9; s.addShape(p.ShapeType.roundRect, { x, y, w: 3.95, h: 1.65, fill: { color: 'FFFFFF' }, line: { color: 'DCE2EA' }, rectRadius: 0.08 }); s.addText(String(k[1].toLocaleString('en-IN')), { x, y: y + 0.15, w: 3.95, h: 0.9, fontSize: 40, bold: true, color: k[2], align: 'center', fontFace: F }); s.addText(k[0], { x, y: y + 1.0, w: 3.95, h: 0.4, fontSize: 14, color: '5F6B7A', align: 'center', fontFace: F }); });
    s.addText(`Info items (could not fully verify): ${r.sevCount.info}.  ${r.missing.length ? 'Files not provided: ' + r.missing.join(', ') : ''}`, { x: 0.5, y: 5.4, w: 12.3, h: 0.8, fontSize: 13, color: '5F6B7A', fontFace: F, valign: 'top' }); foot(s);
    const sec = secTable(r);
    s = p.addSlide(); title(s, 'Deviations by section');
    const dev = sec.filter(x => x.critical + x.review > 0);
    if (dev.length) s.addChart(p.charts.BAR, [{ name: 'Critical', labels: dev.map(x => x.name), values: dev.map(x => x.critical) }, { name: 'Review', labels: dev.map(x => x.name), values: dev.map(x => x.review) }], { x: 0.5, y: 1.2, w: 12.3, h: 5.6, barDir: 'bar', barGrouping: 'stacked', chartColors: ['C8463B', 'E08A00'], showLegend: true, legendPos: 'b', catAxisLabelFontSize: 12, valAxisLabelFontSize: 11, showValue: true, dataLabelFontSize: 11, catAxisOrientation: 'maxMin' });
    foot(s);
    s = p.addSlide(); title(s, 'Section scorecard');
    const hd = t => ({ text: t, options: { bold: true, color: G, fill: { color: O }, align: 'center', fontFace: F } });
    s.addTable([[hd('Section'), hd('Checked'), hd('Matched'), hd('Explained'), hd('Review'), hd('Critical'), hd('Amount Rs')]].concat(sec.map(x => [{ text: x.name }, { text: String(x.checked), options: { align: 'right' } }, { text: String(x.ok), options: { align: 'right' } }, { text: String(x.explained), options: { align: 'right' } }, { text: String(x.review), options: { align: 'right', fill: x.review ? { color: 'FFF3DC' } : undefined } }, { text: String(x.critical), options: { align: 'right', fill: x.critical ? { color: 'FBE4E1' } : undefined } }, { text: x.amount.toLocaleString('en-IN'), options: { align: 'right' } }])), { x: 0.5, y: 1.2, w: 12.3, colW: [4.2, 1.2, 1.2, 1.3, 1.2, 1.2, 2.0], fontSize: 12, fontFace: F, border: { type: 'solid', color: 'DCE2EA', pt: 0.5 }, rowH: 0.3 }); foot(s);
    // top deviations
    const top = r.flags.filter(f => f.sev === 'critical').map(f => ({ f, a: Math.abs(impactOf(f) || 0) })).sort((a, b) => b.a - a.a).slice(0, 12);
    s = p.addSlide(); title(s, 'Largest critical deviations');
    s.addTable([[hd('Code'), hd('Name'), hd('Section'), hd('Register'), hd('Verified'), hd('Reason')]].concat(top.map(({ f }) => [{ text: String(f.code) }, { text: f.name || '' }, { text: f.check }, { text: String(num(f.sr)), options: { align: 'right' } }, { text: String(num(f.ver)), options: { align: 'right' } }, { text: String(f.msg).slice(0, 110) }])), { x: 0.5, y: 1.2, w: 12.3, colW: [0.8, 2.2, 1.9, 1.1, 1.1, 5.2], fontSize: 10, fontFace: F, border: { type: 'solid', color: 'DCE2EA', pt: 0.5 }, valign: 'top' });
    s.addText('Full list with a remark column for Accounts / HR is in the Excel report (Deviation List).', { x: 0.5, y: 6.6, w: 12, h: 0.4, fontSize: 12, color: '5F6B7A', fontFace: F }); foot(s);
    // method slides
    const mr = methodRows(r).filter(m => m.stat);
    for (let i = 0; i < mr.length; i += 6) {
      s = p.addSlide(); title(s, 'How we checked' + (mr.length > 6 ? ` (${Math.floor(i / 6) + 1}/${Math.ceil(mr.length / 6)})` : ''));
      s.addTable([[hd('Check'), hd('Verified from'), hd('Method / rule'), hd('Result')]].concat(mr.slice(i, i + 6).map(m => [{ text: m.name, options: { bold: true } }, { text: m.src }, { text: m.rule.length > 330 ? m.rule.slice(0, 327) + '...' : m.rule }, { text: `${m.stat.ok + m.stat.round} matched, ${m.stat.explained} explained, ${m.stat.review} review, ${m.stat.critical} critical` }])), { x: 0.4, y: 1.1, w: 12.5, colW: [1.9, 2.4, 5.9, 2.3], fontSize: 9.5, fontFace: F, border: { type: 'solid', color: 'DCE2EA', pt: 0.5 }, valign: 'top' }); foot(s);
    }
    s = p.addSlide(); title(s, 'Open points and next steps');
    s.addText(OPEN_POINTS.map(t => ({ text: t, options: { bullet: true, breakLine: true } })), { x: 0.6, y: 1.3, w: 12, h: 3.2, fontSize: 15, fontFace: F, color: '0B2014', valign: 'top', paraSpaceAfter: 8 });
    s.addText('Next: Accounts / HR to enter a remark against each deviation in the Excel report, then update the accepted values in the "adjusted" columns.', { x: 0.6, y: 4.8, w: 12, h: 1, fontSize: 15, bold: true, color: G, fontFace: F, valign: 'top' }); foot(s);
    return await p.write({ outputType: 'arraybuffer' });
  }

  root.Report = { buildExcel, buildPDF, buildPPT };
  if (typeof module !== 'undefined' && module.exports) module.exports = root.Report;
})(typeof self !== 'undefined' ? self : globalThis);
