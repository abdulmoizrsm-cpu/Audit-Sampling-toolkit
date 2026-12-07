// Audit sampling working paper layout. Same layout as src/audit_sampling/workpaper.py.
function buildWorkpaper(m){
 const C=XW.col,mus=m.method==='mus',meta=m.meta||{},S=[];
 const fe=s=>String(s||'').replace(/&/g,'&&');
 const footer=`&L&8${fe(meta.wpref)}&C&8Page &P of &N&R&8${fe(meta.client)}`;
 const METHOD={mus:'Monetary unit sampling (MUS)',random:'Simple random selection',systematic:'Systematic selection'}[m.method];

 // ---------- Cover ----------
 const cv=XW.sheet('Cover');cv.cols=[42,20,16,16,3,16,22];cv.footer=footer;cv.print={};cv.tab='1F3864';
 cv.set(1,0,'Audit sampling working paper','title');cv.merge(1,0,1,6);cv.heights[1]=24;
 cv.set(2,0,'Yellow cells are completed by the audit team. Grey cells are calculated. Prepared with audit-sampling-toolkit.','note');cv.merge(2,0,2,6);
 const head=[['Client',meta.client],['Period end',meta.period],['WP reference',meta.wpref],['Audit area / account',meta.area],
  ['Assertion(s) tested',meta.assertion],['Objective',meta.objective||`To test ${meta.area||'the balance'} for material misstatement by examining a sample selected in accordance with ISA 530.`]];
 head.forEach(([k,v],i)=>{const r=4+i,s=k==='Objective'?'tw':v?'t':'ti';cv.set(r,0,k,'label');cv.set(r,1,v||null,s);cv.merge(r,1,r,3,s);});
 cv.heights[9]=42;
 [['Prepared by',meta.preparedBy],['Date',meta.preparedOn],['Reviewed by',null],['Date',null]].forEach(([k,v],i)=>{cv.set(4+i,5,k,'label');cv.set(4+i,6,v||null,'ti');});
 let r=11;const R={};
 const sec=t=>{r++;cv.set(r,0,t,'sec');cv.merge(r,0,r,6,'sec');r++;};
 const row=(k,v,s,key,note)=>{cv.set(r,0,k,'label');cv.set(r,1,v,s);if(key)R[key]=r;if(note){cv.set(r,2,note,'note');cv.merge(r,2,r,6);}r++;};
 sec('Population');
 row('Source file',m.source,'t');row('Item ID column',m.idCol,'t');row('Amount column',m.amountCol,'t');
 row('Items in population',m.nPop,'i');row('Population value',m.popValue,'n','pv');
 row('Balance per trial balance / ledger',null,'ni','tb','Enter the balance this population should agree to.');
 row('Difference',{f:`IF(B${R.tb}="","",B${R.pv}-B${R.tb})`},'nc','diff','Investigate any difference before relying on the sample.');
 sec('Sampling approach');
 row('Method',METHOD,'t');
 if(mus){row('Confidence level',m.conf,'p','conf');row('Assurance (reliability) factor',m.rf,'f','rf',m.factorNote||'Poisson factor for zero expected errors.');row('Expansion factor',m.ef,'f','ef');}
 row('Tolerable misstatement',m.tm,'n','tm');if(mus)row('Expected misstatement',m.em||0,'n','em');
 row('Key item threshold (tested 100%)',m.thr==null?'None':m.thr,m.thr==null?'t':'n');
 row('Key items: number',m.key.length,'i','kn');row('Key items: value',m.keyValue,'n','kv');
 row(mus?'Sampled population value (positive items)':'Sampled population value',m.sampledValue,'n','spv');
 if(mus){row('Sampling interval',m.interval,'n','J');row('Random start',m.start,'n');row('Selection points',m.points,'i');}
 else row('Sample size',m.points,'i');
 row('Items selected',m.sample.length,'i');row('Seed (re-performs the selection)',m.seed,'g');
 if(mus&&m.excluded.length)row('Zero / negative items (Excluded sheet)',m.excluded.length,'i',null,'Not selectable by MUS: test them separately.');
 sec('Results (calculated on the Evaluation sheet)');
 row('Items still to test',{f:'Evaluation!B8'},'ic');
 row('Exceptions noted (sample and key items)',{f:'Evaluation!B9'},'ic');
 row(mus?'Upper misstatement limit, incl. key items':'Projected misstatement, incl. key items',{f:mus?'Evaluation!B20':'Evaluation!B18'},'nc');
 row('Tolerable misstatement',{f:`B${R.tm}`},'nc');
 cv.set(r,0,'Result','label');cv.set(r,1,{f:'Evaluation!B22',str:true},'big');cv.merge(r,1,r,6,'big');cv.heights[r]=32;r++;
 sec("Auditor's conclusion");
 cv.set(r,0,'Record the nature and cause of any exceptions, the projected misstatement and your overall conclusion (ISA 530.12-15).','note');cv.merge(r,0,r,6);r++;
 cv.set(r,0,null,'box');cv.merge(r,0,r+4,6,'box');r+=5;
 S.push(cv);

 // ---------- Sample / Key items ----------
 const testSheet=(name,items,withMus)=>{
  const sh=XW.sheet(name);sh.footer=footer;sh.print={landscape:true};sh.titleRows=4;
  const cols=[{h:'Sample no',w:8,k:'no',s:'i'},{h:'Item ID',w:16,k:'id',s:'t'},{h:'Book value',w:15,k:'book',s:'n'}];
  if(withMus)cols.push({h:'Hits',w:6,k:'hits',s:'i'},{h:'Selection point',w:16,k:'point',s:'n'},{h:'Top stratum',w:9,k:'top',s:'t'});
  cols.push({h:'Audited value',w:15,k:'audited',s:'ni'},{h:'Misstatement',w:15,fx:'mis',s:'nc'});
  if(withMus)cols.push({h:'Tainting',w:10,fx:'taint',s:'pc'});
  cols.push({h:'Exception?',w:11,s:'ti',dv:1},{h:'Evidence / reference',w:22,s:'ti'},{h:'Tested by',w:11,s:'ti'},{h:'Comments',w:30,s:'ti'});
  const nFixed=cols.length;
  m.cols.forEach(c=>cols.push({h:c,w:Math.min(40,Math.max(10,String(c).length+2)),raw:c}));
  const L=Object.fromEntries(cols.map((c,i)=>[c.h,C(i)]));
  sh.cols=cols.map(c=>c.w);sh.freeze=[2,4];
  sh.set(1,0,name==='Sample'?`Sample selected: ${METHOD}`:'Key items: tested 100%','title');sh.merge(1,0,1,Math.min(nFixed,10)-1);sh.heights[1]=22;
  sh.set(2,0,[meta.wpref&&`WP ${meta.wpref}`,meta.client,meta.period&&`Period end ${meta.period}`].filter(Boolean).join('  |  ')||'Complete the Cover sheet header.','note');sh.merge(2,0,2,Math.min(nFixed,10)-1);
  sh.set(3,0,'Enter the audited value for every item. Misstatement = book value - audited value (positive = overstatement). Ledger data is shown to the right for reference.','note');sh.merge(3,0,3,Math.min(nFixed,10)-1);
  cols.forEach((c,i)=>sh.set(4,i,c.h,'hdr'));sh.heights[4]=30;
  const first=5,last=first+Math.max(items.length,1)-1;
  items.forEach((it,j)=>{const rr=first+j;
   cols.forEach((c,i)=>{
    if(c.fx==='mis')sh.set(rr,i,{f:`IF(${L['Audited value']}${rr}="","",${L['Book value']}${rr}-${L['Audited value']}${rr})`},c.s);
    else if(c.fx==='taint')sh.set(rr,i,{f:`IF(OR(${L['Misstatement']}${rr}="",${L['Top stratum']}${rr}="Yes",${L['Book value']}${rr}=0),"",${L['Misstatement']}${rr}/${L['Book value']}${rr})`},c.s);
    else if(c.raw!=null){const v=it.row[c.raw];sh.set(rr,i,v==null?null:v,c.raw===m.amountCol&&typeof v==='number'?'n':typeof v==='number'?'g':'t');}
    else if(c.k==='top')sh.set(rr,i,it.top?'Yes':'No',c.s);
    else sh.set(rr,i,c.k?(it[c.k]??null):null,c.s);});});
  const tr=last+1;sh.set(tr,1,'Total','tl');
  cols.forEach((c,i)=>{if(i>1&&i<nFixed)sh.set(tr,i,['Book value','Audited value','Misstatement'].includes(c.h)?{f:`SUM(${C(i)}${first}:${C(i)}${last})`}:null,['Book value','Audited value','Misstatement'].includes(c.h)?'tn':'tl');});
  sh.set(tr,0,null,'tl');
  sh.lists.push({ref:`${L['Exception?']}${first}:${L['Exception?']}${last}`,items:['Yes','No']});
  sh.range={first,last,L};return sh;};
 const sm=testSheet('Sample',m.sample,mus);S.push(sm);
 const ky=m.key.length?testSheet('Key items',m.key,false):null;if(ky)S.push(ky);

 // ---------- Evaluation ----------
 const ev=XW.sheet('Evaluation');ev.cols=[46,20,3,8,12,18,12,10,18];ev.footer=footer;ev.print={};
 const{first:f,last:l,L}=sm.range,rg=h=>`Sample!$${L[h]}$${f}:$${L[h]}$${l}`;
 const kr=h=>ky?`'Key items'!$${ky.range.L[h]}$${ky.range.first}:$${ky.range.L[h]}$${ky.range.last}`:null;
 ev.set(1,0,mus?'Evaluation: monetary unit sampling':'Evaluation: projection of misstatement','title');ev.merge(1,0,1,8);ev.heights[1]=22;
 ev.set(2,0,'Recalculates automatically as audited values are entered on the Sample and Key items sheets.','note');ev.merge(2,0,2,8);
 const E=(rr,k,v,s)=>{ev.set(rr,0,k,'label');ev.set(rr,1,v,s);};
 ev.set(4,0,'Inputs','sec');ev.merge(4,0,4,1,'sec');
 if(mus){E(5,'Sampling interval',{f:`Cover!B${R.J}`},'nc');E(6,'Confidence level',{f:`Cover!B${R.conf}`},'pc');}
 else{E(5,'Sampled population value',{f:`Cover!B${R.spv}`},'nc');E(6,'Book value of sample items',{f:`SUM(${rg('Book value')})`},'nc');}
 E(7,'Tolerable misstatement',{f:`Cover!B${R.tm}`},'nc');
 E(8,'Items still to test',{f:`COUNTBLANK(${rg('Audited value')})`+(ky?`+COUNTBLANK(${kr('Audited value')})`:'')},'ic');
 E(9,'Exceptions noted (non-zero misstatements)',{f:`COUNTIF(${rg('Misstatement')},"<>0")-COUNTBLANK(${rg('Misstatement')})`+(ky?`+COUNTIF(${kr('Misstatement')},"<>0")-COUNTBLANK(${kr('Misstatement')})`:'')},'ic');
 ev.set(11,0,'Results','sec');ev.merge(11,0,11,1,'sec');
 const keyOver=ky?`SUMIF(${kr('Misstatement')},">0")`:'0',keyUnder=ky?`-SUMIF(${kr('Misstatement')},"<0")`:'0';
 if(mus){
  E(12,'Overstatement errors in sample (below interval)',{f:`COUNTIF(${rg('Tainting')},">0")`},'ic');
  E(13,'Basic precision',{f:'GAMMAINV($B$6,1,1)*$B$5'},'nc');
  E(14,'Projected misstatement (sample)',{f:`SUMIF(${rg('Tainting')},">0")*$B$5`},'nc');
  E(15,'Incremental allowance for sampling risk',{f:'SUM($I$27:$I$2000)-B14'},'nc');
  E(16,'Top stratum overstatement (actual)',{f:`SUMIFS(${rg('Misstatement')},${rg('Top stratum')},"Yes",${rg('Misstatement')},">0")`},'nc');
  E(17,'Upper misstatement limit (sample)',{f:'B13+SUM($I$27:$I$2000)+B16'},'nc');
  E(18,'Key items overstatement (actual)',{f:keyOver},'nc');
  E(19,'Projected understatement (evaluate separately)',{f:`-SUMIF(${rg('Tainting')},"<0")*$B$5-SUMIFS(${rg('Misstatement')},${rg('Top stratum')},"Yes",${rg('Misstatement')},"<0")+${keyUnder}`},'nc');
  ev.set(20,0,'Upper misstatement limit, incl. key items','tl');ev.set(20,1,{f:'B17+B18'},'tn');
  ev.set(22,0,'Result','label');
  ev.set(22,1,{f:'IF(B8>0,"Testing incomplete: "&B8&" item(s) still to test.",IF(B20<=B7,"Accept: the upper misstatement limit is within tolerable misstatement.","Do not accept: the upper misstatement limit exceeds tolerable misstatement. Extend testing, propose an adjustment or perform other procedures."))',str:true},'big');ev.merge(22,1,22,8,'big');ev.heights[22]=32;
  ev.set(25,0,'Errors ranked by tainting (largest first)','sec');ev.merge(25,0,25,8,'sec');
  ['Rank','Tainting','Projected misstatement','UL factor','Factor step','Adds to limit'].forEach((h,i)=>ev.set(26,3+i,h,'hdr'));ev.heights[26]=30;
  ev.set(26,0,'Each error adds its projected misstatement times the step in the Poisson upper limit factor.','note');
  const n=Math.max(m.sample.length,1);
  for(let i=1;i<=n;i++){const rr=26+i;ev.set(rr,3,i,'i');
   ev.set(rr,4,{f:`IF(D${rr}>$B$12,"",LARGE(${rg('Tainting')},D${rr}))`},'pc');
   ev.set(rr,5,{f:`IF(E${rr}="","",E${rr}*$B$5)`},'nc');
   ev.set(rr,6,{f:`IF(E${rr}="","",GAMMAINV($B$6,D${rr}+1,1))`},'fc');
   ev.set(rr,7,{f:`IF(E${rr}="","",G${rr}-${i===1?'GAMMAINV($B$6,1,1)':`G${rr-1}`})`},'fc');
   ev.set(rr,8,{f:`IF(E${rr}="","",F${rr}*H${rr})`},'nc');}
 }else{
  E(12,'Net misstatement in sample',{f:`SUM(${rg('Misstatement')})`},'nc');
  E(13,'Misstatement rate (ratio)',{f:'IF(B6=0,0,B12/B6)'},'pc');
  E(14,'Projected misstatement (ratio method)',{f:'B13*B5'},'nc');
  E(15,'Key items misstatement (actual)',{f:ky?`SUM(${kr('Misstatement')})`:'0'},'nc');
  ev.set(18,0,'Projected misstatement, incl. key items','tl');ev.set(18,1,{f:'B14+B15'},'tn');
  ev.set(19,0,'Non-statistical projection: no sampling risk allowance is calculated. If the result is close to tolerable, extend testing (ISA 530.A23).','note');ev.merge(19,0,19,8);
  ev.set(22,0,'Result','label');
  ev.set(22,1,{f:'IF(B8>0,"Testing incomplete: "&B8&" item(s) still to test.",IF(ABS(B18)<=B7,"Accept: projected misstatement is within tolerable misstatement.","Do not accept: projected misstatement exceeds tolerable misstatement."))',str:true},'big');ev.merge(22,1,22,8,'big');ev.heights[22]=32;}
 S.push(ev);

 // ---------- Excluded ----------
 if(m.excluded.length){const ex=XW.sheet('Excluded');ex.footer=footer;ex.print={landscape:true};ex.titleRows=3;
  ex.set(1,0,'Zero and negative items: not selectable by MUS, test separately','title');ex.merge(1,0,1,Math.max(m.cols.length-1,3));
  ex.cols=m.cols.map(c=>Math.min(40,Math.max(10,String(c).length+2)));
  m.cols.forEach((c,i)=>ex.set(3,i,c,'hdr'));
  m.excluded.forEach((it,j)=>m.cols.forEach((c,i)=>{const v=it.row[c];ex.set(4+j,i,v==null?null:v,c===m.amountCol?'n':typeof v==='number'?'g':'t');}));
  S.push(ex);}

 // ---------- Method notes ----------
 const nt=XW.sheet('Method notes');nt.cols=[110];nt.footer=footer;
 const notes=[['Method notes','title'],
  ['Sample size (MUS): interval = (tolerable - expected x expansion factor) / assurance factor; sample size = sampled value / interval, rounded up.','t'],
  ['Assurance factors are Poisson upper limits for zero errors (2.31 at 90%, 3.00 at 95%). A firm factor can be entered instead; the confidence level is then 1 - e^(-factor).','t'],
  ['Expansion factors default to the AICPA Audit Sampling guide (1.30 at 80% to 1.90 at 99%) and can be replaced by firm values.','t'],
  ['MUS selection: every interval-th currency unit from a random start. Items at or above the interval are always selected (top stratum) and their misstatement is taken as actual.','t'],
  ['Evaluation: tainting = misstatement / book value. Upper misstatement limit = basic precision + projected misstatements ranked by tainting x step in the Poisson factor + top stratum and key item misstatements. Poisson factors use GAMMA.INV(confidence, errors + 1, 1).','t'],
  ['Random and systematic samples are projected with the ratio method (misstatement / book value of sample x sampled population value). No statistical sampling risk allowance is calculated.','t'],
  ['Reproducibility: the selection uses a seeded Mulberry32 generator. The same file, settings and seed re-perform the same selection in the web app and the Python package.','t'],
  ['References: ISA 530 Audit Sampling; AICPA Audit Guide, Audit Sampling. This tool supports, and does not replace, professional judgement and your firm\'s methodology.','note']];
 notes.forEach(([t,s],i)=>{nt.set(i+1,0,t,s);if(i)nt.heights[i+1]=30;});
 S.push(nt);
 return S;}
