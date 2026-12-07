// Minimal styled .xlsx writer: inline strings, formulas, styles, merges,
// list validation, frozen panes, print setup. No external library.
const XW=(()=>{
const x=s=>String(s).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g,'').replace(/[&<>"]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));
const col=n=>{let s='';n++;while(n){const m=(n-1)%26;s=String.fromCharCode(65+m)+s;n=Math.floor((n-1)/26);}return s;};
const FONTS=['<font><sz val="10"/><name val="Arial"/></font>','<font><b/><sz val="10"/><name val="Arial"/></font>',
 '<font><b/><sz val="10"/><color rgb="FFFFFFFF"/><name val="Arial"/></font>','<font><b/><sz val="14"/><color rgb="FF1F3864"/><name val="Arial"/></font>',
 '<font><i/><sz val="9"/><color rgb="FF595959"/><name val="Arial"/></font>','<font><b/><sz val="11"/><name val="Arial"/></font>'];
const fill=c=>`<fill><patternFill patternType="solid"><fgColor rgb="FF${c}"/><bgColor indexed="64"/></patternFill></fill>`;
const FILLS=['<fill><patternFill patternType="none"/></fill>','<fill><patternFill patternType="gray125"/></fill>',fill('1F3864'),fill('FFF2CC'),fill('F2F2F2'),fill('DDEBF7')];
const side=(t,s)=>s?`<${t} style="${s}"><color rgb="FFBFBFBF"/></${t}>`:`<${t}/>`;
const BORDERS=['<border><left/><right/><top/><bottom/><diagonal/></border>',
 `<border>${side('left','thin')}${side('right','thin')}${side('top','thin')}${side('bottom','thin')}<diagonal/></border>`,
 `<border><left/><right/>${side('top','thin')}<bottom style="double"><color rgb="FF000000"/></bottom><diagonal/></border>`];
const FMTS={164:'#,##0.00;(#,##0.00);"-"',165:'0.00%',166:'0.00',167:'#,##0'};
// name: [font, fill, border, numFmt, align]
const ST={d:[0,0,0,0],title:[3,0,0,0],note:[4,0,0,0,'wl'],label:[1,0,0,0,'v'],sec:[2,2,0,0,'v'],hdr:[2,2,1,0,'wc'],
 t:[0,0,1,0,'v'],tw:[0,0,1,0,'wl'],g:[0,0,1,0],n:[0,0,1,164],i:[0,0,1,167],p:[0,0,1,165],f:[0,0,1,166],
 ti:[0,3,1,0,'v'],ni:[0,3,1,164],tc:[0,4,1,0,'wl'],nc:[0,4,1,164],pc:[0,4,1,165],fc:[0,4,1,166],ic:[0,4,1,167],
 tl:[1,0,2,0],tn:[1,0,2,164],box:[0,3,1,0,'wt'],big:[5,5,1,0,'wl'],bign:[5,5,1,164]};
const NAMES=Object.keys(ST);
const AL={wl:'<alignment wrapText="1" vertical="center"/>',wc:'<alignment horizontal="center" vertical="center" wrapText="1"/>',
 wt:'<alignment wrapText="1" vertical="top"/>',v:'<alignment vertical="center"/>'};
function stylesXml(){
 const xf=NAMES.map(k=>{const[fo,fi,bo,nf,al]=ST[k];return`<xf numFmtId="${nf}" fontId="${fo}" fillId="${fi}" borderId="${bo}" xfId="0"${nf?' applyNumberFormat="1"':''}${fo?' applyFont="1"':''}${fi?' applyFill="1"':''}${bo?' applyBorder="1"':''}${al?' applyAlignment="1">'+AL[al]+'</xf>':'/>'}`;});
 return`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">`+
 `<numFmts count="${Object.keys(FMTS).length}">${Object.entries(FMTS).map(([k,v])=>`<numFmt numFmtId="${k}" formatCode="${x(v)}"/>`).join('')}</numFmts>`+
 `<fonts count="${FONTS.length}">${FONTS.join('')}</fonts><fills count="${FILLS.length}">${FILLS.join('')}</fills><borders count="${BORDERS.length}">${BORDERS.join('')}</borders>`+
 `<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="${xf.length}">${xf.join('')}</cellXfs>`+
 `<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`;}
const sid=s=>{const i=NAMES.indexOf(s||'d');if(i<0)throw Error('style '+s);return i;};
function cellXml(ref,c){const s=` s="${sid(c.s)}"`;
 if(c.f!=null)return`<c r="${ref}"${s}${c.str?' t="str"':''}><f>${x(c.f)}</f></c>`;
 if(typeof c.v==='number'&&isFinite(c.v))return`<c r="${ref}"${s}><v>${c.v}</v></c>`;
 if(c.v==null||c.v==='')return`<c r="${ref}"${s}/>`;
 return`<c r="${ref}"${s} t="inlineStr"><is><t xml:space="preserve">${x(c.v)}</t></is></c>`;}
function sheetXml(sh){
 const rows=Object.keys(sh.rows).map(Number).sort((a,b)=>a-b);
 const data=rows.map(r=>{const cs=Object.keys(sh.rows[r]).map(Number).sort((a,b)=>a-b);const h=sh.heights&&sh.heights[r];
  return`<row r="${r}"${h?` ht="${h}" customHeight="1"`:''}>${cs.map(c=>cellXml(col(c)+r,sh.rows[r][c])).join('')}</row>`;}).join('');
 let pane='';if(sh.freeze){const[xs,ys]=sh.freeze;pane=`<pane${xs?` xSplit="${xs}"`:''} ySplit="${ys}" topLeftCell="${col(xs)}${ys+1}" activePane="${xs?'bottomRight':'bottomLeft'}" state="frozen"/>`;}
 const p=sh.print||{};
 return`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">`+
 `<sheetPr>${sh.tab?`<tabColor rgb="FF${sh.tab}"/>`:''}<pageSetUpPr fitToPage="1"/></sheetPr>`+
 `<sheetViews><sheetView showGridLines="0" workbookViewId="0"${sh.first?' tabSelected="1"':''}>${pane}</sheetView></sheetViews><sheetFormatPr defaultRowHeight="15"/>`+
 (sh.cols&&sh.cols.length?`<cols>${sh.cols.map((w,i)=>`<col min="${i+1}" max="${i+1}" width="${w}" customWidth="1"/>`).join('')}</cols>`:'')+
 `<sheetData>${data}</sheetData>`+
 (sh.merges&&sh.merges.length?`<mergeCells count="${sh.merges.length}">${sh.merges.map(m=>`<mergeCell ref="${m}"/>`).join('')}</mergeCells>`:'')+
 (sh.lists&&sh.lists.length?`<dataValidations count="${sh.lists.length}">${sh.lists.map(d=>`<dataValidation type="list" allowBlank="1" showErrorMessage="1" sqref="${d.ref}"><formula1>"${x(d.items.join(','))}"</formula1></dataValidation>`).join('')}</dataValidations>`:'')+
 `<pageMargins left="0.4" right="0.4" top="0.6" bottom="0.6" header="0.3" footer="0.3"/>`+
 `<pageSetup paperSize="9" orientation="${p.landscape?'landscape':'portrait'}" fitToWidth="1" fitToHeight="0"/>`+
 (sh.footer?`<headerFooter><oddFooter>${x(sh.footer)}</oddFooter></headerFooter>`:'')+`</worksheet>`;}
const CRC=(()=>{const t=new Uint32Array(256);for(let n=0;n<256;n++){let c=n;for(let k=0;k<8;k++)c=c&1?0xEDB88320^(c>>>1):c>>>1;t[n]=c>>>0;}return t;})();
const crc32=b=>{let c=0xFFFFFFFF;for(let i=0;i<b.length;i++)c=CRC[(c^b[i])&255]^(c>>>8);return(c^0xFFFFFFFF)>>>0;};
function zip(files){const enc=new TextEncoder(),parts=[],central=[];let off=0;
 for(const[name,text]of files){const nb=enc.encode(name),d=enc.encode(text),c=crc32(d),h=new DataView(new ArrayBuffer(30));
  h.setUint32(0,0x04034b50,true);h.setUint16(4,20,true);h.setUint16(6,0x0800,true);h.setUint16(10,0,true);h.setUint16(12,0x21,true);
  h.setUint32(14,c,true);h.setUint32(18,d.length,true);h.setUint32(22,d.length,true);h.setUint16(26,nb.length,true);
  parts.push(new Uint8Array(h.buffer),nb,d);
  const cd=new DataView(new ArrayBuffer(46));cd.setUint32(0,0x02014b50,true);cd.setUint16(4,20,true);cd.setUint16(6,20,true);cd.setUint16(8,0x0800,true);
  cd.setUint16(14,0x21,true);cd.setUint32(16,c,true);cd.setUint32(20,d.length,true);cd.setUint32(24,d.length,true);cd.setUint16(28,nb.length,true);cd.setUint32(42,off,true);
  central.push(new Uint8Array(cd.buffer),nb);off+=30+nb.length+d.length;}
 const csize=central.reduce((a,b)=>a+b.length,0),e=new DataView(new ArrayBuffer(22));
 e.setUint32(0,0x06054b50,true);e.setUint16(8,files.length,true);e.setUint16(10,files.length,true);e.setUint32(12,csize,true);e.setUint32(16,off,true);
 const all=[...parts,...central,new Uint8Array(e.buffer)],out=new Uint8Array(all.reduce((a,b)=>a+b.length,0));let p=0;for(const a of all){out.set(a,p);p+=a.length;}return out;}
function book(sheets){
 const ns='http://schemas.openxmlformats.org/',rel=ns+'officeDocument/2006/relationships';
 const files=[['[Content_Types].xml',`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="${ns}package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>${sheets.map((s,i)=>`<Override PartName="/xl/worksheets/sheet${i+1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join('')}</Types>`],
  ['_rels/.rels',`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${ns}package/2006/relationships"><Relationship Id="rId1" Type="${rel}/officeDocument" Target="xl/workbook.xml"/></Relationships>`],
  ['xl/workbook.xml',`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="${ns}spreadsheetml/2006/main" xmlns:r="${rel}"><bookViews><workbookView activeTab="0"/></bookViews><sheets>${sheets.map((s,i)=>`<sheet name="${x(s.name)}" sheetId="${i+1}" r:id="rId${i+1}"/>`).join('')}</sheets>`+
   (sheets.some(s=>s.titleRows)?`<definedNames>${sheets.map((s,i)=>s.titleRows?`<definedName name="_xlnm.Print_Titles" localSheetId="${i}">'${x(s.name)}'!$${s.titleRows}:$${s.titleRows}</definedName>`:'').join('')}</definedNames>`:'')+
   `<calcPr calcId="191029" fullCalcOnLoad="1"/></workbook>`],
  ['xl/_rels/workbook.xml.rels',`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${ns}package/2006/relationships">${sheets.map((s,i)=>`<Relationship Id="rId${i+1}" Type="${rel}/worksheet" Target="worksheets/sheet${i+1}.xml"/>`).join('')}<Relationship Id="rId${sheets.length+1}" Type="${rel}/styles" Target="styles.xml"/></Relationships>`],
  ['xl/styles.xml',stylesXml()],...sheets.map((s,i)=>[`xl/worksheets/sheet${i+1}.xml`,sheetXml({...s,first:i===0})])];
 return zip(files);}
// Small sheet helper: set(r,c,value|{f},style); c is 0-based column, r 1-based row.
function sheet(name){const sh={name,rows:{},merges:[],lists:[],cols:[],heights:{}};
 sh.set=(r,c,v,s)=>{(sh.rows[r]=sh.rows[r]||{})[c]=(v&&typeof v==='object')?{...v,s}:{v,s};return sh;};
 sh.merge=(r1,c1,r2,c2,s)=>{sh.merges.push(`${col(c1)}${r1}:${col(c2)}${r2}`);if(s)for(let r=r1;r<=r2;r++)for(let c=c1;c<=c2;c++)if(!(sh.rows[r]&&sh.rows[r][c]))sh.set(r,c,null,s);return sh;};
 return sh;}
return{book,sheet,col};
})();
