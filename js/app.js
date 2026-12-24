(function(){
const $=id=>document.getElementById(id);const E=window.SalaryEngine;
let files=[],result=null,dl=null;
(typeof claude!=="undefined"&&claude.use?claude.use("downloads"):Promise.resolve(null)).then(d=>{dl=d}).catch(()=>{});
const esc=s=>String(s==null?'':s).replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const fmt=v=>v==null||v===''?'–':(typeof v==='number'?(Math.round(v*100)/100).toLocaleString('en-IN'):esc(v));
const SEC={desig:'Designation / fixed gross (Rule 1)',days:'Paid days',muster:'Muster roll cross-check',efg:'Earned fixed gross',ot:'Overtime',bonus:'Attendance bonus',prgrade:'PR grade salary',pcs:'PCS incentive (PR)',pcsgrade:'PCS grade salary (PR)',busrent:'Bus / Rent allowance',gp:'Gross pay',pf:'PF',esi:'ESI',pt:'Professional tax',canteen:'Canteen / late deduction',loan:'Loan / advance / suspense',lwf:'LWF',tds:'TDS',nps:'NPS',other:'Other deductions',td:'Total deduction',netcalc:'Net pay arithmetic (register)',net:'Net pay',bank:'Bank list'};

async function addFiles(list){
 $('status').textContent='Reading files...';
 for(const it of list){
  // items are File objects or {file,path} from a dropped folder; the folder path keeps same-named files apart
  const f=it.file||it;const nm=(it.path||f.webkitRelativePath||f.name).replace(/^\/+/,'');const base=nm.split('/').pop();
  if(/^~\$|^\./.test(base)||/__MACOSX/.test(nm))continue;
  if(/\.zip$/i.test(base)){try{const z=await JSZip.loadAsync(await f.arrayBuffer());for(const p of Object.keys(z.files)){const e=z.files[p];const b=p.split('/').pop();if(e.dir||/^~\$|^\./.test(b)||/__MACOSX/.test(p))continue;if(/\.(xlsx|xls|csv|pdf|xlsm)$/i.test(b)){const u=await e.async('uint8array');push(base.replace(/\.zip$/i,'')+'/'+p,u)}}}catch(err){$('status').textContent='Could not open zip '+base}continue}
  if(/\.(xlsx|xls|csv|pdf|xlsm)$/i.test(base))push(nm,new Uint8Array(await f.arrayBuffer()));
 }
 // show only the file name, unless two files share it - then keep the folder path so both are kept and visible
 const cnt={};files.forEach(f=>{const b=f.path.split('/').pop();cnt[b]=(cnt[b]||0)+1});
 files.forEach(f=>{const b=f.path.split('/').pop();f.name=cnt[b]>1?f.path:b});
 $('status').textContent='';render();
}
function push(path,data){const base=path.split('/').pop();files=files.filter(f=>f.path!==path);const f={path,name:base,data,role:E.classify(base)};peekPR(f);files.push(f)}
// count PR employees inside a register (Wage Category column, or PR units) so the PR section knows a PR register is there
function peekPR(f){f.prInside=0;if(!/^salreg/.test(f.role)||typeof XLSX==='undefined')return;
 try{const wb=XLSX.read(f.data,{type:'array'});const U=v=>String(v==null?'':v).trim().toUpperCase();const units=new Set(E.PR_UNITS);
  for(const sn of wb.SheetNames){const rows=XLSX.utils.sheet_to_json(wb.Sheets[sn],{header:1,raw:true,defval:''});const hi=rows.findIndex((r,i)=>i<30&&r.some(c=>U(c)==='EMP CODE'));if(hi<0)continue;
   const h=rows[hi].map(U),wi=h.findIndex(c=>/^(WAGE (CATEGORY|TYPE|CAT\.?)|MR \/ PR|MR\/PR|PAY TYPE)$/.test(c)),ui=h.indexOf('UNIT');let n=0;
   rows.slice(hi+1).forEach(r=>{if(wi>=0?/^P(R\b|IECE)/.test(U(r[wi])):(ui>=0&&units.has(U(r[ui]))))n++});
   if(n&&(wi>=0||!f.prInside)){f.prInside=n;f.prHow=wi>=0?'Wage Category':'PR units';if(wi>=0)break}}}catch(e){}}
const GRK='sv-grades';let GR=E.defaultGrades();
try{const g=JSON.parse(localStorage.getItem(GRK)||'null');if(Array.isArray(g)&&g.length)GR=g}catch(e){}
const saveGR=()=>{try{localStorage.setItem(GRK,JSON.stringify(GR))}catch(e){}};
function drawGR(){$('grT').innerHTML='<thead><tr><th>Grade</th><th class="n">Salary ₹ (fixed gross)</th><th></th></tr></thead><tbody>'+GR.map((g,i)=>`<tr><td><input type="text" data-i="${i}" data-j="0" value="${esc(g[0])}" aria-label="Grade ${i+1} name" style="width:130px"></td><td class="n"><input type="number" data-i="${i}" data-j="1" value="${g[1]}" aria-label="Grade ${i+1} salary" style="width:110px"></td><td><button class="btn sec" data-del="${i}" aria-label="Remove grade ${esc(g[0])}">✕</button></td></tr>`).join('')+'</tbody>';
 $('grT').querySelectorAll('input').forEach(inp=>inp.oninput=()=>{GR[+inp.dataset.i][+inp.dataset.j]=inp.dataset.j==='1'?+inp.value:inp.value;saveGR()});
 $('grT').querySelectorAll('[data-del]').forEach(b=>b.onclick=()=>{GR.splice(+b.dataset.del,1);saveGR();drawGR()})}
$('grAdd').onclick=()=>{GR.push(['',0]);saveGR();drawGR()};
$('grR').onclick=()=>{GR=E.defaultGrades();try{localStorage.removeItem(GRK)}catch(e){}drawGR()};
const PTK='sv-pt';let PT=E.defaultPT();
try{const sv=JSON.parse(localStorage.getItem(PTK)||'null');if(sv&&sv.grt&&sv.other)PT=Object.assign(E.defaultPT(),sv)}catch(e){}
function drawPT(){['grt','other','rev'].forEach(k=>{const el=$({grt:'ptG',other:'ptO',rev:'ptV'}[k]);el.innerHTML='<thead><tr><th>Base up to ₹</th><th class="n">PT ₹</th></tr></thead><tbody>'+PT[k].map((r,i)=>{const last=i===PT[k].length-1;return `<tr><td>${last?'<span class="mute">Above ${fmt(PT[k][i-1][0])}</span>':`<input type="number" data-k="${k}" data-i="${i}" data-j="0" value="${r[0]}" aria-label="${k} slab ${i+1} limit">`}</td><td class="n"><input type="number" data-k="${k}" data-i="${i}" data-j="1" value="${r[1]}" aria-label="${k} slab ${i+1} PT"></td></tr>`}).join('')+'</tbody>';
 el.querySelectorAll('input').forEach(inp=>inp.oninput=()=>{PT[inp.dataset.k][+inp.dataset.i][+inp.dataset.j]=+inp.value;try{localStorage.setItem(PTK,JSON.stringify(PT))}catch(e){}})})}
$('ptR').onclick=()=>{PT=E.defaultPT();try{localStorage.removeItem(PTK)}catch(e){}drawPT()};
function render(){
 $('filesCard').classList.toggle('hide',!files.length);
 $('fcount').textContent=files.length+' files';
 const opts=Object.entries(E.ROLES).map(([k,v])=>`<option value="${k}">${esc(v)}</option>`).join('');
 $('ftb').innerHTML=files.map((f,i)=>`<tr><td>${esc(f.name)}</td><td><select data-i="${i}" aria-label="Role of ${esc(f.name)}">${opts.replace('value="'+f.role+'"','value="'+f.role+'" selected')}</select></td><td class="n">${(f.data.length/1024).toFixed(0)} KB</td></tr>`).join('');
 $('ftb').querySelectorAll('select').forEach(s=>s.onchange=()=>{const f=files[+s.dataset.i];f.role=s.value;peekPR(f);prReady()});
 prReady();prShow();
}
function prShow(){const on=$('cW').value!=='mr';$('prD').classList.toggle('hide',!on)}
let wTouched=false;$('cW').onchange=()=>{wTouched=true;prShow()};
function prReady(){
 const has=r=>files.filter(f=>f.role===r).map(f=>f.name);
 const prReg=files.filter(f=>(f.role==='salreg'||f.role==='salreg_cur')&&(/(^|[\s_\-.])pr([\s_\-.]|$)|piece/i.test(f.name)||f.prInside)).map(f=>f.prInside?`${f.name} (${f.prInside} PR by ${f.prHow})`:f.name);
 const prTpl=files.filter(f=>f.role==='template'&&/(^|[\s_\-.])pr([\s_\-.]|$)|piece/i.test(f.name)).map(f=>f.name);
 const items=[['PR register',prReg.length?prReg:prTpl.length?['inside '+prTpl.join(', ')]:[],'a register with a Wage Category column (MR / PR) or PR units, a file or sheet named PR, or the PR verification file'],
  ['PCS rate summary',has('pcs').length?has('pcs'):prTpl.length?['inside '+prTpl.join(', ')]:[],'file named "PCS ..." / "Piece rate ..." (or the PR verification file)'],
  ['OT (PR)',has('prot').concat(has('ot')).concat(prTpl.length?['inside '+prTpl.join(', ')]:[]),'OT report (or OT sheet of the PR verification file)'],
  ['Bus / Rent',has('bus').concat(has('rent')).length?has('bus').concat(has('rent')):prTpl.length?['inside '+prTpl.join(', ')]:[],'optional - "Bus ..." and "Rent ..." files']];
 // PR files present (PR register, PR verification file or PCS summary): include PR automatically, unless the user chose the wage type
 const prFound=prReg.length||prTpl.length||has('pcs').length;
 let autoMsg='';
 if(prFound&&!wTouched&&$('cW').value==='mr'){$('cW').value='all';autoMsg='<div class="warn" style="margin-bottom:8px">Piece-rate files found, so "Verify wage type" is set to <b>MR + PR</b>. Choose "MR only" to leave PR out.</div>'}
 if(!prFound&&!wTouched&&$('cW').value==='all'){$('cW').value='mr'}
 prShow();
 $('prReady').innerHTML=autoMsg+'<table><tbody>'+items.map(([n,v,h])=>`<tr><td style="width:170px"><b>${n}</b></td><td>${v.length?'<span class="pill ok">found</span> '+esc(v.join(', ')):'<span class="pill review">not found</span> <span class="mute">'+esc(h)+'</span>'}</td></tr>`).join('')+'</tbody></table><p class="mute" style="margin:6px 0 0">If a file is detected wrongly, change its "Treated as" above (e.g. set the PR verification file to "Verification template", a PCS file to "PCS rate summary").</p>';
}
$('bFiles').onclick=e=>{e.stopPropagation();$('fi').click()};$('bDir').onclick=e=>{e.stopPropagation();$('fd').click()};
$('fi').onchange=e=>{addFiles([...e.target.files]);e.target.value=''};$('fd').onchange=e=>{addFiles([...e.target.files]);e.target.value=''};
const dz=$('drop');dz.onclick=()=>$('fi').click();dz.onkeydown=e=>{if(e.key==='Enter')$('fi').click()};
dz.ondragover=e=>{e.preventDefault();dz.classList.add('on')};dz.ondragleave=()=>dz.classList.remove('on');
dz.ondrop=async e=>{e.preventDefault();dz.classList.remove('on');const out=[];const items=[...e.dataTransfer.items||[]];
 const walk=async en=>{if(en.isFile){await new Promise(r=>en.file(f=>{out.push({file:f,path:en.fullPath||f.name});r()},r))}else if(en.isDirectory){const rd=en.createReader();let all=[];for(;;){const b=await new Promise(r=>rd.readEntries(r,()=>r([])));if(!b.length)break;all=all.concat(b)}for(const c of all)await walk(c)}};
 if(items.length&&items[0].webkitGetAsEntry){const ens=items.map(i=>i.webkitGetAsEntry()).filter(Boolean);for(const en of ens)await walk(en)}else out.push(...e.dataTransfer.files);
 addFiles(out)};
$('bClear').onclick=()=>{files=[];result=null;$('res').classList.add('hide');render()};

$('bRun').onclick=async()=>{
 $('bRun').disabled=true;$('res').classList.add('hide');
 const cfg={otCeilMode:$('cOm').value,wageScope:$('cW').value,grades:GR.filter(g=>String(g[0]).trim()&&+g[1]>0).map(g=>[String(g[0]).trim(),+g[1]]),ptMode:$('cPT').value,ptBasis:$('cPB').value,holidayText:$('cH').value,holRule:$('cHr').value,lwfOn:$('cLw').value==='1',lwfAmt:+$('cLa').value||0,ptSlabs:JSON.parse(JSON.stringify(PT)),scope:$('cS').value,wd:+$('cWd').value||0,longAbsent:+$('cL').value||14,otCeil:+$('cO').value||21000,piShare:($('cPi').value===''?60:+$('cPi').value)/100,pbShare:($('cPb').value===''?40:+$('cPb').value)/100,prBase:$('cPbase').value,prOtFactor:+$('cPot').value||2,prOtBasis:$('cPotb').value,prBonusShortfall:$('cPbs').value===''?0:+$('cPbs').value};if($('cPbn').value)cfg.prBonusAmt=+$('cPbn').value;if($('cB').value)cfg.bonusAmt=+$('cB').value;
 try{result=await E.run(files,cfg,m=>{$('status').textContent=m});$('status').textContent='';show()}catch(e){$('status').textContent='Error: '+e.message}
 $('bRun').disabled=false;
};
function show(){
 const r=result;$('res').classList.remove('hide');
 $('rtitle').textContent=E.MONTHS[r.month.m][0]+E.MONTHS[r.month.m].slice(1).toLowerCase()+' '+r.month.y+' · '+r.totals.employees+' employees';
 const sc=r.sevCount;
 $('kpis').innerHTML=[['okk',r.totals.clean,'Employees fully clean'],['rev',r.totals.needReview,'Employees to check'],['crit',sc.critical,'Critical flags'],['rev',sc.review,'Review flags'],['',sc.explained,'Explained by rule'],['','₹'+(r.totals.gpSR/1e7).toFixed(2)+' Cr','Gross pay in register']].map(k=>`<div class="kpi ${k[0]}"><b>${k[1]}</b><span>${k[2]}</span></div>`).join('');
 const m=[...r.missing];let h='';
 const wdl=r.log.filter(l=>l.file==='(working days)').map(l=>l.note.replace(/ \(auto - earned fixed gross matches the register for (\d+) of (\d+) employees\)/,' (auto, matches $1 / $2)'));
 if(wdl.length)h+=`<div class="infobar" style="margin-bottom:8px"><b>Working days used:</b> ${wdl.map(esc).join(' · ')}</div>`;
 if(m.length)h+=`<div class="warn"><b>Not verified, files missing:</b> ${m.map(esc).join(' · ')}. Related sections show as Info until the files are added.</div>`;
 if(r.notes.length)h+=`<div class="warn" style="margin-top:8px">${r.notes.slice(0,5).map(esc).join('<br>')}</div>`;
 h+=`<details style="margin-top:8px"><summary style="cursor:pointer;font-weight:600">Files read and rules used (${r.log.length})</summary><table style="margin-top:6px"><tbody>${r.log.map(l=>`<tr><td style="white-space:nowrap">${esc(String(l.file).split('/').pop())}</td><td>${esc(l.note)}</td></tr>`).join('')}</tbody></table></details>`;
 $('miss').innerHTML=h;
 $('sc').innerHTML=Object.keys(SEC).filter(k=>r.stats[k]).map(k=>{const s=r.stats[k];const ok=s.ok+s.round,tot=s.checked||1;const bar=['a:'+ok,'b:'+(s.explained+s.info),'c:'+s.review,'d:'+s.critical].map(x=>{const[c,v]=x.split(':');return `<i class="${c}" style="width:${v/tot*100}%"></i>`}).join('');
  return `<tr><td>${SEC[k]}</td><td class="n">${s.checked}</td><td class="n">${ok}</td><td class="n">${s.explained+s.info}</td><td class="n">${s.review||'–'}</td><td class="n">${s.critical||'–'}</td><td><div class="bar">${bar}</div></td></tr>`}).join('');
 const checks=[...new Set(r.flags.map(f=>f.check))].sort();$('fChk').innerHTML='<option value="">All checks</option>'+checks.map(c=>`<option>${esc(c)}</option>`).join('');
 const ps=r.prSum;$('prCard').classList.toggle('hide',!ps);$('fWage').classList.toggle('hide',r.cfg.wageScope!=='all');$('fWage').value='';
 if(ps){const m=v=>'₹'+Math.round(v).toLocaleString('en-IN');
  $('prK').innerHTML=[['',ps.employees,'PR employees'],['okk',ps.clean,'PR fully clean'],['crit',ps.critical,'PR critical flags'],['rev',ps.review,'PR review flags'],['',ps.inPCS+' / '+ps.employees,'In PCS summary'],['',ps.excess+' / '+ps.shortfall+' / '+ps.equal,'Excess / shortfall / equal'],['',m(ps.piReg+ps.pbReg),'Incentive + perf. bonus (register)'],['',m(ps.piVer+ps.pbVer),'Incentive + perf. bonus (verified)']].map(k=>`<div class="kpi ${k[0]}"><b>${k[1]}</b><span>${k[2]}</span></div>`).join('');
  $('prNote').textContent=(ps.srcPCS?'':'PCS rate summary not found - incentive not verified. ')+(ps.srcOT?'':'No OT data. ')+'Grades: '+Object.entries(ps.grades||{}).sort((a,b)=>b[1]-a[1]).map(([k,v])=>k+' '+v).join(', ')+'. Sites: '+ps.sites.join(', ')+'.';
  $('prOnly').onclick=()=>{$('fWage').value='PR';$('fSev').value='act';drawFlags();$('fb').closest('section').scrollIntoView({behavior:'smooth'})};}
 $('sites').innerHTML=(r.sites||[]).map(x=>`<tr class="clk" tabindex="0" data-s="${esc(x.site)}"><td><b>${esc(x.site)}</b></td><td class="n">${x.employees}</td><td class="n">${x.pr||'–'}</td><td class="n">${x.clean}</td><td class="n">${x.toCheck||'–'}</td><td class="n">${x.critical||'–'}</td><td class="n">${x.review||'–'}</td><td class="n">${x.explained||'–'}</td><td class="n">${x.info||'–'}</td><td class="n">${fmt(x.gp)}</td><td class="n">${fmt(x.net)}</td><td class="mute" style="font-size:12px">${esc(Object.entries(x.ptRules||{}).map(([k,v])=>k+' ('+v+')').join('; '))}</td></tr>`).join('');
 $('fSite').innerHTML='<option value="">All sites</option>'+(r.sites||[]).map(x=>`<option>${esc(x.site)}</option>`).join('');
 $('sites').querySelectorAll('tr.clk').forEach(t=>{const go=()=>{$('fSite').value=t.dataset.s;drawFlags();$('fb').closest('section').scrollIntoView({behavior:'smooth'})};t.onclick=go;t.onkeydown=e=>{if(e.key==='Enter')go()}});
 const units=[...new Set(r.flags.map(f=>f.unit).filter(Boolean))].sort();$('fUnit').innerHTML='<option value="">All units</option>'+units.map(c=>`<option>${esc(c)}</option>`).join('');
 drawFlags();
}
function drawFlags(){
 const sv=$('fSev').value,ck=$('fChk').value,st=$('fSite').value,wg=$('fWage').value,un=$('fUnit').value,q=$('fQ').value.toLowerCase();
 let L=result.flags.filter(f=>(sv==='all'||(sv==='act'?(f.sev==='critical'||f.sev==='review'):f.sev===sv))&&(!ck||f.check===ck)&&(!st||f.site===st)&&(!wg||f.wage===wg)&&(!un||f.unit===un)&&(!q||(f.code+' '+f.name+' '+f.msg).toLowerCase().includes(q)));
 const ord={critical:0,review:1,explained:2,info:3};L.sort((a,b)=>ord[a.sev]-ord[b.sev]||Math.abs(b.impact||b.diff||0)-Math.abs(a.impact||a.diff||0));
 $('fN').textContent=L.length+' shown';
 $('fb').innerHTML=L.slice(0,500).map(f=>`<tr class="clk" tabindex="0" data-c="${esc(f.code)}"><td class="mono">${esc(f.code)}</td><td>${esc(f.name)}${f.wage==='PR'?' <span class="pill info">PR</span>':''}</td><td>${esc(f.site)}</td><td>${esc(f.unit)}</td><td>${esc(f.check)}</td><td><span class="pill ${f.sev}">${f.sev}</span></td><td class="n">${fmt(f.sr)}</td><td class="n">${fmt(f.ver)}</td><td class="n">${fmt(f.diff)}</td><td class="msg">${esc(f.msg)}</td></tr>`).join('')+(L.length>500?`<tr><td colspan="10" class="mute">Showing first 500. Narrow the filters or download the Excel report.</td></tr>`:'');
 $('fb').querySelectorAll('tr.clk').forEach(t=>{const go=()=>drill(t.dataset.c);t.onclick=go;t.onkeydown=e=>{if(e.key==='Enter')go()}});
}
['fSev','fChk','fSite','fWage','fUnit'].forEach(i=>$(i).onchange=drawFlags);$('fQ').oninput=drawFlags;
function drill(code){
 const e=result.emps.find(x=>x.code===code);if(!e)return;const s=e.sr;
 const L=(t,o)=>`<div class="card"><h2>${t}</h2><dl>${o.map(([a,b])=>`<dt>${esc(a)}</dt><dd>${fmt(b)}</dd>`).join('')}</dl></div>`;
 $('dT').textContent=code+' · '+e.name+' · '+e.des+(e.site?' · '+e.site:'');
 const fl=result.flags.filter(f=>f.code===code);
 $('dB').innerHTML=L('Fixed salary',[['Basic',s.fBasic],['HRA',s.fHra],['Washing',s.fWash],['Other',s.fOther],['Fixed gross',s.fg]].concat(e.wage==='PR'?[['Grade',e.gradeName||'not a grade']]:[]))+
 L('Paid days',[['Register',s.days],['Verified (leave report)',e.vpd],['Muster roll',e.mpd],['Leave days deducted',e.leaveDays],['Days before DOJ',e.njDays],['Trailing absence',e.trail],['Holidays not paid',e.holLostDays?e.holLostDays+' ('+e.holTxt.replace(/^not paid: /,'')+')':'0']])+
 L('Earnings',[['Earned gross',s.efg],['OT',s.ot],['Attendance bonus',s.bonus]].concat(e.wage==='PR'?[['Production incentive',s.pi],['Performance bonus',s.pb]]:[]).concat(s.bus||s.rent?[['Bus',s.bus],['Rent',s.rent]]:[]).concat([['Gross pay',s.gp]]))+
 (e.pcs?L('Piece rate (PCS)',[['PCS amount',e.pcs.total],['Salary base',e.pcs.base],['Excess',e.pcs.excess],['Shortfall',e.pcs.shortfall],['Grade salary (PCS)',e.pcs.grade],['OT taken from excess',e.pcs.ot],['Bus + rent',e.pcs.br],['Balance to split',e.pcs.bal],['Incentive (verified)',e.pcs.pi],['Perf. bonus (verified)',e.pcs.pb]]):'')+
 L('Deductions',[['PF',s.pf],['ESI',s.esi],['Canteen / late',s.canteen],['Loan',s.loan],['PT',s.pt],['LWF / TDS',s.lwf],['NPS',s.nps],['Total',s.td],['Net pay',s.net]])+
 `<div class="card" style="grid-column:1/-1"><h2>Flags (${fl.length})</h2>${fl.map(f=>`<p style="margin:4px 0"><span class="pill ${f.sev}">${f.sev}</span> <b>${esc(f.check)}</b> ${esc(f.msg)}</p>`).join('')||'<span class="mute">None</span>'}</div>`;
 $('drillC').classList.remove('hide');$('drillC').scrollIntoView({behavior:'smooth'});
}
$('dX').onclick=()=>$('drillC').classList.add('hide');

async function saveFile(name,data,mime){
 const blob=new Blob([data],{type:mime});
 if(!dl){const u=URL.createObjectURL(blob);const a=document.createElement('a');a.href=u;a.download=name;document.body.appendChild(a);a.click();a.remove();return}
 try{await dl.save({filename:name,data:blob})}catch(e){if(e&&e.code==='declined')return;$('status').textContent='Download is not available in this view. Open the artifact in claude.ai to save the report.'}
}
function repBtn(id,label,ext,mime,fn){$(id).onclick=async()=>{
 if(!result)return;const b=$(id),old=b.textContent;b.disabled=true;b.textContent='Preparing...';
 try{const out=await fn(result);await saveFile('Salary_Verification_'+E.MONTHS[result.month.m].slice(0,3)+'_'+result.month.y+'.'+ext,out,mime)}catch(e){$('status').textContent='Could not build '+label+': '+e.message}
 b.disabled=false;b.textContent=old}}
repBtn('bX','Excel','xlsx','application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',r=>Report.buildExcel(r));
repBtn('bP','PDF','pdf','application/pdf',r=>Report.buildPDF(r));
repBtn('bT','PowerPoint','pptx','application/vnd.openxmlformats-officedocument.presentationml.presentation',r=>Report.buildPPT(r));
drawGR();drawPT();render();
})();
