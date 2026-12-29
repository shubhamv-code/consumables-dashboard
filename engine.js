/* Satya consumables browser engine. XLSX files are processed locally, never uploaded. */
const SatyaEngine=(()=>{
const slots=[['GGN OT','Gurgaon','OT'],['GGN Therapist','Gurgaon','Therapist'],['PPR OT','Pitampura','OT'],['PPR Therapist','Pitampura','Therapist']];
const enc=new TextEncoder(),dec=new TextDecoder(),DAY=86400000;
const blank=v=>v===null||v===undefined||String(v).trim()==='';
const clean=v=>String(v??'').replace(/_x000a_/gi,' ').replace(/\s+/g,' ').trim();
const num=v=>blank(v)||typeof v==='boolean'||!Number.isFinite(Number(v))||Number(v)<0?null:Number(v);
const pct=(a,b)=>b?Math.round(a/b*1000)/10:null;
const iso=d=>d.toISOString().slice(0,10), parseDate=v=>{
 if(blank(v))return null;
 if(typeof v==='number')return new Date(Date.UTC(1899,11,30)+Math.round(v*DAY));
 let text=String(v).trim(),m=text.match(/^(\d{4})-(\d{2})-(\d{2})(?:[T ](\d{2}):(\d{2})(?::(\d{2}))?)?/);
 if(m)return new Date(Date.UTC(+m[1],+m[2]-1,+m[3],+(m[4]||0),+(m[5]||0),+(m[6]||0)));
 m=text.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})(?: (\d{1,2}):(\d{2})(?::(\d{2}))?)?/);
 if(m)return new Date(Date.UTC(+m[3],+m[2]-1,+m[1],+(m[4]||0),+(m[5]||0),+(m[6]||0)));return null;
};
function cellCol(ref){let n=0;for(const c of ref.match(/^[A-Z]+/i)?.[0]||'A')n=n*26+c.toUpperCase().charCodeAt(0)-64;return n-1}
const xmlDoc=t=>new DOMParser().parseFromString(t,'application/xml');
const tags=(el,n)=>Array.from(el.getElementsByTagNameNS('*',n));
async function unzip(buf){
 const v=new DataView(buf),b=new Uint8Array(buf);let e=-1;for(let i=b.length-22;i>=Math.max(0,b.length-65557);i--)if(v.getUint32(i,true)===0x06054b50){e=i;break}
 if(e<0)throw Error('Invalid or unsupported Excel ZIP file.');
 const count=v.getUint16(e+10,true), map=new Map();let p=v.getUint32(e+16,true);
 for(let j=0;j<count;j++){if(v.getUint32(p,true)!==0x02014b50)throw Error('Invalid Excel ZIP index.');
 const method=v.getUint16(p+10,true),length=v.getUint32(p+20,true),fn=v.getUint16(p+28,true),ex=v.getUint16(p+30,true),comment=v.getUint16(p+32,true),offset=v.getUint32(p+42,true),name=dec.decode(b.slice(p+46,p+46+fn));
 const pos=offset+30+v.getUint16(offset+26,true)+v.getUint16(offset+28,true);
 map.set(name,{method,bytes:b.slice(pos,pos+length)});p+=46+fn+ex+comment;}
 return {async get(name){const f=map.get(name);if(!f)return null;if(f.method===0)return dec.decode(f.bytes);if(f.method!==8)throw Error('Unsupported Excel compression.');return dec.decode(await new Response(new Blob([f.bytes]).stream().pipeThrough(new DecompressionStream('deflate-raw'))).arrayBuffer());}};
}
async function readXlsx(file){
 const z=await unzip(await file.arrayBuffer());let shared=[],s=await z.get('xl/sharedStrings.xml');
 if(s)shared=tags(xmlDoc(s),'si').map(el=>tags(el,'t').map(t=>t.textContent).join(''));
 const x=await z.get('xl/worksheets/sheet1.xml');if(!x)throw Error(file.name+': first worksheet not found.');
 let result=[];
 for(const row of tags(xmlDoc(x),'row')){let values=[];for(const c of tags(row,'c')){const i=cellCol(c.getAttribute('r')||'A1'),kind=c.getAttribute('t'),v=tags(c,'v')[0]?.textContent;
 if(kind==='s')values[i]=shared[+v]??null;else if(kind==='inlineStr')values[i]=tags(c,'t').map(t=>t.textContent).join('');else if(kind==='b')values[i]=v==='1';else if(kind==='str'||kind==='e')values[i]=v??null;else values[i]=v===undefined||v===''?null:Number.isFinite(Number(v))?Number(v):v;
 }if(values.some(v=>!blank(v)))result.push({row:+row.getAttribute('r'),values});}
 return result;
}
async function analyze(files,mappings={},start='',end='',asof=''){
 asof=asof||new Date().toISOString().slice(0,10);end=end||asof;if(start&&start>end)throw Error('Start date must be before end date.');
 const sources=[],warnings=[],date_audit=[];
 for(const [key,branch,dept] of slots){
 const file=files[key];if(!file){warnings.push([key,'Source not attached. No completion status can be assigned to this form.']);continue;}const upper=file.name.toUpperCase();if((upper.includes('GGN')||upper.includes('PPR'))&&!upper.includes(key.slice(0,3)))throw Error('Wrong branch selected: '+file.name);
 const data=Array.isArray(file.rows)?file.rows.map((values,i)=>({row:i+1,values:[...values]})).filter(x=>x.values.some(v=>!blank(v))):await readXlsx(file),head=data.shift()?.values||[];const hd=head.map(clean);
 if(hd[0]!=='Timestamp'||hd[1]!=='Date')throw Error(file.name+': first two fields must be Timestamp and Date.');
 if(dept==='OT'&&!hd.some(h=>h&&h.toUpperCase().includes('SYRINGE'))||dept==='Therapist'&&!hd.some(h=>h&&h.toUpperCase().includes('THREAD')))throw Error('Wrong department file: '+file.name);
 const items=[],seen={},ignored=[];
 for(let i=2;i<hd.length;i++){const h=hd[i]||'';if(!h||['SUTURES','INSTRUMENTS','TABLETS'].includes(h.toUpperCase())||/^Column\s+\d+$/i.test(h)){ignored.push(i);continue}
 seen[h.toUpperCase()]=(seen[h.toUpperCase()]||0)+1;const id=key+'|'+(i+1)+'|'+h;items.push({col:i,item:seen[h.toUpperCase()]>1?h+' [column '+(i+1)+']':h,original:h,id,mode:['Stock','Consumption'].includes(mappings[id])?mappings[id]:'Unclassified'});}
 const rows=data.map(row=>{const d=parseDate(row.values[1]),stamp=parseDate(row.values[0]);return {...row,day:d?iso(d):null,stamp:stamp?stamp.toISOString().replace('T',' ').slice(0,19):null}});
 const valid=rows.filter(x=>x.day&&x.day<=end&&(!start||x.day>=start)),by=new Map();for(const x of valid){if(!by.has(x.day))by.set(x.day,[]);by.get(x.day).push(x)}
 const days=[...by.keys()].sort(),daily=new Map();for(const d of days){const rr=by.get(d).sort((a,b)=>(a.stamp||'').localeCompare(b.stamp||'')||a.row-b.row);const selected=rr.at(-1);daily.set(d,selected);for(const x of rr)date_audit.push([branch,dept,d,x.stamp,x.row,rr.length,x===selected?'Selected':'Duplicate - retained raw',x.stamp?Math.round((Date.parse(x.stamp.slice(0,10))-Date.parse(d))/DAY):null])}
 const first=days[0]||null,latest=days.at(-1)||null,prior=days.at(-2)||null,span=latest?Math.round((Date.parse(latest)-Date.parse(first))/DAY)+1:0,age=latest?Math.round((Date.parse(asof)-Date.parse(latest))/DAY):null,gaps=latest?span-days.length:null;
 const details=items.map(i=>{const ser=days.map(d=>[d,num(daily.get(d).values[i.col]),daily.get(d).values[i.col]]),vals=ser.filter(x=>x[1]!==null),a=ser.at(-1),b=ser.at(-2),last=vals.at(-1);return {...i,latest:a?.[1]??null,previous:b?.[1]??null,change:i.mode==='Stock'&&a?.[1]!=null&&b?.[1]!=null?a[1]-b[1]:null,last_date:last?.[0]??null,last_value:last?.[1]??null,numeric:vals.length,blank:ser.filter(x=>blank(x[2])).length,invalid:ser.filter(x=>!blank(x[2])&&x[1]===null).length,period_consumption:i.mode==='Consumption'&&vals.length?vals.reduce((t,x)=>t+x[1],0):null,status:!a?'No submissions':blank(a[2])?'Blank on latest date':a[1]===null?'Invalid on latest date':a[1]===0?'Reported zero':'Reported'}});
 const daily_details=days.map(d=>{const x=daily.get(d),values=items.filter(i=>!blank(x.values[i.col])).map(i=>({id:i.id,item:i.item,mode:i.mode,value:num(x.values[i.col]),raw:x.values[i.col]}));return {date:d,submissions:by.get(d).length,row:x.row,timestamp:x.stamp,numeric:values.filter(v=>v.value!==null).length,blank:items.length-values.length,zero:values.filter(v=>v.value===0).length,values}});
 const sum=k=>details.reduce((a,i)=>a+i[k],0),dups=valid.length-days.length,late=valid.filter(x=>x.stamp&&x.stamp.slice(0,10)>x.day).length,early=valid.filter(x=>x.stamp&&x.stamp.slice(0,10)<x.day).length;
 const header_issues=ignored.filter(i=>/^Column\s/i.test(hd[i]||'')||(!hd[i]&&rows.some(x=>!blank(x.values[i])))).map(i=>'Column '+(i+1)+': '+(hd[i]||'(blank header)'));
 const repeated_headers=Object.keys(seen).filter(h=>seen[h]>1);
 const s={key,branch,dept,name:file.name,all_rows:rows.length,responses:valid.length,days:days.length,first,latest,prior,age,gaps,span,coverage:pct(days.length,span),duplicates:dups,late,early,invalid_dates:rows.filter(x=>!x.day).length,future_dates:rows.filter(x=>x.day&&x.day>asof).length,items:items.length,numeric:sum('numeric'),blank:sum('blank'),invalid:sum('invalid'),numeric_pct:pct(sum('numeric'),days.length*items.length),latest_numeric:details.filter(i=>i.latest!==null).length,latest_zeros:details.filter(i=>i.latest===0).length,latest_blank:details.filter(i=>i.status==='Blank on latest date').length,latest_invalid:details.filter(i=>i.status==='Invalid on latest date').length,unclassified:details.filter(i=>i.mode==='Unclassified').length,stock:details.filter(i=>i.mode==='Stock').length,consumption:details.filter(i=>i.mode==='Consumption').length,header_issues,repeated_headers,ignored_value_cells:rows.reduce((a,x)=>a+ignored.filter(i=>!blank(x.values[i])).length,0),item_details:details,daily_details,raw_headers:head.map((h,i)=>clean(h)||'(blank column '+(i+1)+')'),raw_rows:rows.map(x=>[x.row,x.stamp,x.day,...x.values.slice(2)])};
 sources.push(s);
 const flag=m=>warnings.push([key,m]);if(!days.length)flag('No submitted data in selected period; do not interpret as zero stock.');if(age>1)flag('Latest checklist is '+age+' days before report date; quantities may be stale.');if(dups)flag(dups+' duplicate-date submissions; latest timestamp selected per date. Review raw records for distinct events.');if(early)flag(early+' submissions have timestamps before checklist date. Verify date entry.');if(gaps)flag(gaps+' calendar dates absent between first and last recorded dates. Working-day schedule not confirmed.');if(header_issues.length||repeated_headers.length||s.ignored_value_cells)flag('Header review: '+header_issues.length+' generic/unnamed columns, '+repeated_headers.length+' repeated labels, '+s.ignored_value_cells+' populated excluded cells; preserved in raw.');if(s.invalid_dates||s.future_dates)flag(s.invalid_dates+' invalid/missing dates; '+s.future_dates+' future dates.');
 }
 if(!sources.length)throw Error('Attach at least one Excel response workbook.');
 const earliest=start||sources.map(s=>s.first).filter(Boolean).sort()[0]||end;const n=Math.round((Date.parse(end)-Date.parse(earliest))/DAY)+1;if(n>3661)throw Error('Select a report window of ten years or less.');
 const maps=slots.map(([key])=>{const s=sources.find(x=>x.key===key);return s?new Map(s.daily_details.map(d=>[d.date,d.submissions])):null}),calendar=[];
 for(let i=0;i<n;i++){const date=iso(new Date(Date.parse(earliest)+i*DAY));calendar.push([date,...maps.map(m=>m?m.get(date)||0:null)])}
 return {asof,start:start||null,end,sources,warnings,date_audit,calendar};
}

// Each loaded source is counted no more than once per checklist date.
function completionSummary(r,rows=r.calendar){
 return slots.map(([key,branch,dept],i)=>{const source=r.sources.find(s=>s.key===key),loaded=!!source,filled=loaded?rows.filter(row=>row[i+1]>0).length:null,complete=loaded?rows.length:null,missing=loaded?complete-filled:null;return {key,branch,dept,loaded,expected:complete,filled,missing,rate:loaded?pct(filled,complete):null,duplicates:loaded?rows.reduce((n,row)=>n+Math.max((row[i+1]||0)-1,0),0):null,latest:source?.latest||null};});
}
// Exact product labels (case/space normalized); keep pack sizes, units and duplicate columns distinct.
function applyMappings(r,mappings={}){
 for(const s of r.sources){
  const sums=new Map(),counts=new Map();
  for(const d of s.daily_details)for(const v of d.values){v.mode=mappings[v.id]||v.mode;if(v.value!=null){sums.set(v.id,(sums.get(v.id)||0)+v.value);counts.set(v.id,(counts.get(v.id)||0)+1)}}
  for(const i of s.item_details){i.mode=mappings[i.id]||i.mode;i.period_consumption=i.mode==='Consumption'&&counts.has(i.id)?sums.get(i.id):null;i.change=i.mode==='Stock'&&i.latest!=null&&i.previous!=null?i.latest-i.previous:null}
  for(const [k,mode] of [['stock','Stock'],['consumption','Consumption'],['unclassified','Unclassified']])s[k]=s.item_details.filter(i=>i.mode===mode).length;
 }
 return r;
}
function productSummary(r,basis='latest',dept='All',location='All'){
 const groups=new Map(),active=r.sources.filter(s=>(dept==='All'||s.dept===dept)&&(location==='All'||s.key.startsWith(location+' ')));
 for(const s of active)for(const i of s.item_details){
  const key=clean(i.item).toUpperCase();if(!groups.has(key))groups.set(key,{name:clean(i.item),map:new Map(),duplicate:false});
  const g=groups.get(key);g.map.set(s.key,i);if((s.repeated_headers||[]).some(h=>clean(h).toUpperCase()===clean(i.original||i.item).toUpperCase()))g.duplicate=true;
 }
 const cell=(g,s)=>{
  const i=g.map.get(s.key);if(!i)return {amount:null,status:'Not listed',date:null,mode:null,listed:false};
  const relevant=basis==='latest'||(basis==='stock'&&i.mode==='Stock')||(basis==='consumption'&&i.mode==='Consumption');
  const amount=relevant?(basis==='consumption'?i.period_consumption:i.last_value):null;
  return {amount:amount??null,date:amount!=null?i.last_date:null,status:!relevant?'Not classified for measure':amount==null?'No record':'Reported',mode:i.mode,listed:true,eligible:relevant,id:i.id};
 };
 const subtotal=(cells,duplicate)=>{
  const eligible=cells.filter(c=>c.eligible),observed=eligible.filter(c=>c.amount!=null),modes=new Set(observed.map(c=>c.mode)),dates=new Set(observed.map(c=>c.date).filter(Boolean));
  const mixed=modes.has('Stock')&&modes.has('Consumption'),uncertain=basis==='latest'&&modes.has('Unclassified');
  let flags=[];if(duplicate)flags.push('Duplicate label: verify');if(mixed)flags.push('Stock / usage mixed');if(uncertain)flags.push('Unclassified measure');if(observed.length<eligible.length)flags.push('Partial records');if(basis!=='consumption'&&dates.size>1)flags.push('Different dates');if(basis!=='latest'&&cells.some(c=>c.listed&&!c.eligible))flags.push('Other or unknown measure excluded');
  return {amount:observed.length&&!mixed&&!duplicate?Math.round(observed.reduce((t,c)=>t+c.amount,0)*1e9)/1e9:null,observed:observed.length,eligible:eligible.length,listed:cells.filter(c=>c.listed).length,flags,status:flags.join('; ')||(!eligible.length?'Not applicable':!observed.length?'No record':'Reported'),mixed,duplicate};
 };
 return [...groups.values()].map(g=>{const cells=slots.map(([key,branch,dept])=>{const s=active.find(x=>x.key===key);return s?cell(g,s):{amount:null,status:r.sources.some(x=>x.key===key)?'Not in selected filter':'Source not attached',listed:false,date:null}});return {name:g.name,cells,ggn:subtotal(cells.slice(0,2),g.duplicate),ppr:subtotal(cells.slice(2,4),g.duplicate),total:subtotal(cells,g.duplicate),ids:[...g.map.values()].map(i=>i.id)}}).sort((a,b)=>a.name.localeCompare(b.name,undefined,{numeric:true}));
}

const xml=s=>String(s??'').replace(/[\x00-\x08\x0b\x0c\x0e-\x1f]/g,'').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;');
const col=n=>{let t='';for(n++;n;n=Math.floor((n-1)/26))t=String.fromCharCode(65+(n-1)%26)+t;return t};
const CRC=Array.from({length:256},(_,n)=>{for(let k=0;k<8;k++)n=n&1?0xedb88320^(n>>>1):n>>>1;return n>>>0});
function crc(b){let c=0xffffffff;for(const x of b)c=CRC[(c^x)&255]^(c>>>8);return (c^0xffffffff)>>>0}
function zip(entries){let parts=[],cent=[],off=0;for(const [name,str] of entries){const n=enc.encode(name),b=enc.encode(str),c=crc(b),a=new Uint8Array(30+n.length),v=new DataView(a.buffer),z=new Uint8Array(46+n.length),q=new DataView(z.buffer);v.setUint32(0,0x04034b50,true);v.setUint16(4,20,true);v.setUint32(14,c,true);v.setUint32(18,b.length,true);v.setUint32(22,b.length,true);v.setUint16(26,n.length,true);a.set(n,30);q.setUint32(0,0x02014b50,true);q.setUint16(4,20,true);q.setUint16(6,20,true);q.setUint32(16,c,true);q.setUint32(20,b.length,true);q.setUint32(24,b.length,true);q.setUint16(28,n.length,true);q.setUint32(42,off,true);z.set(n,46);parts.push(a,b);cent.push(z);off+=a.length+b.length}const size=cent.reduce((a,b)=>a+b.length,0),e=new Uint8Array(22),v=new DataView(e.buffer);v.setUint32(0,0x06054b50,true);v.setUint16(8,entries.length,true);v.setUint16(10,entries.length,true);v.setUint32(12,size,true);v.setUint32(16,off,true);return new Blob([...parts,...cent,e],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'});}
function xlsx(r){
 const sheets=[],add=(name,heads,rows,widths)=>sheets.push({name,heads,rows,widths});
 add('Dashboard',['Branch','Department','Submissions','Checklist days','First date','Latest date','Age days','Duplicate rows','Calendar gaps','Items','Numeric fields','Blank fields','Invalid fields','Numeric %','Latest zeros','Unclassified'],r.sources.map(s=>[s.branch,s.dept,s.responses,s.days,s.first,s.latest,s.age,s.duplicates,s.gaps,s.items,s.numeric,s.blank,s.invalid,s.numeric_pct,s.latest_zeros,s.unclassified]),[18,16,16,17,15,15,12,16,16,10,15,15,15,12,13,15]);
 const prodHeaders=['Product','Gurgaon OT','GGN OT last date','Gurgaon Therapist','GGN Therapist last date','Gurgaon subtotal','Pitampura OT','PPR OT last date','Pitampura Therapist','PPR Therapist last date','Pitampura subtotal','All clinics subtotal','Reported / applicable sources','Data status'];
 for(const [basis,name] of [['latest','Product Counts'],['stock','Product Stock'],['consumption','Product Consumption']]){
 const rows=productSummary(r,basis).map(p=>{const c=p.cells,cell=i=>c[i].amount??c[i].status;return [p.name,cell(0),c[0].date,cell(1),c[1].date,p.ggn.amount,cell(2),c[2].date,cell(3),c[3].date,p.ppr.amount,p.total.amount,p.total.observed+'/'+p.total.eligible,p.total.status]});add(name,prodHeaders,rows,[43,23,18,23,18,18,23,18,23,18,18,20,25,58]);}
 add('Form Completion',['Clinic','Department','Data source','Calendar dates','Filled dates (unique)','Not filled dates','Completion %','Extra submissions','Latest checklist'],completionSummary(r).map(s=>[s.branch,s.dept,s.loaded?'Loaded':'Not attached',s.expected,s.filled,s.missing,s.rate,s.duplicates,s.latest]),[18,17,19,18,22,20,17,20,20]);
 add('Daily Completion',['Checklist date','GGN OT','GGN Therapist','PPR OT','PPR Therapist'],r.calendar.map(row=>[row[0],...row.slice(1).map(v=>v===null?'Not attached':v>0?'Filled':'Not filled')]),[19,19,19,19,19]);
 add('Submission Counts',['Checklist date','GGN OT','GGN Therapist','PPR OT','PPR Therapist'],r.calendar,[19,19,19,19,19]);
 for(const b of ['Gurgaon','Pitampura']){const ss=r.sources.filter(s=>s.branch===b);add(b,['Department','Item','Source col','Classification','Latest checklist','Latest quantity','Previous quantity','Stock change','Last numeric date','Last numeric value','Numeric days','Blank days','Invalid days','Period usage','Status'],ss.flatMap(s=>s.item_details.map(i=>[s.dept,i.item,i.col+1,i.mode,s.latest,i.latest,i.previous,i.change,i.last_date,i.last_value,i.numeric,i.blank,i.invalid,i.period_consumption,i.status])),[17,37,13,18,17,15,16,13,17,17,13,13,13,14,30]);add(b+' Daily',['Date','Department','Submissions','Submitted timestamp','Source row','Item','Classification','Numeric quantity','Original entry'],ss.flatMap(s=>s.daily_details.flatMap(d=>d.values.map(v=>[d.date,s.dept,d.submissions,d.timestamp,d.row,v.item,v.mode,v.value,v.raw]))),[17,17,15,25,12,37,18,17,20])}
 add('Action Register',['Form','Observation'],r.warnings,[20,105]);add('Date Audit',['Branch','Department','Checklist date','Timestamp','Source row','Rows on date','Selected','Date lag (days)'],r.date_audit,[18,17,17,25,14,16,28,15]);add('Method',['Rule','Definition'],[['Report date',r.asof],['Period',(r.start||'All recorded')+' to '+r.end],['Stock','Latest snapshot; stock change is not usage.'],['Consumption','Sum only classified usage and selected latest record per date; verify duplicates.'],['Blank','Unknown, never zero.'],['Date coverage','Each loaded form counts once per checklist date. Not attached means unknown; no submission is not proof work was not performed.'],['Product Counts','Latest numeric value per listed product and reporting form; subtotal is observed quantities only, not verified stock or usage. Different dates and missing forms are flagged.'],['Product Stock','Latest numeric value of fields classified Stock.'],['Product Consumption','Sum of fields classified Consumption over selected period; other fields excluded.'],['Product matching','Exact normalized labels; sizes/units kept distinct. Duplicate labels require manual review. Shared physical stock must not be counted twice.'],['Raw','Duplicate records and original item entries retained.']], [24,95]);
 for(const s of r.sources)add('Raw '+s.key,['Source row',...s.raw_headers.map((h,i)=>'C'+(i+1)+' '+h)],s.raw_rows,[13,24,17,...s.raw_headers.slice(2).map(()=>20)]);
 const xmlns='http://schemas.openxmlformats.org/spreadsheetml/2006/main',rel='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
 const e=[['[Content_Types].xml','<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'+sheets.map((_,i)=>'<Override PartName="/xl/worksheets/sheet'+(i+1)+'.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>').join('')+'</Types>'],['_rels/.rels','<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="'+rel+'/officeDocument" Target="xl/workbook.xml"/></Relationships>'],['xl/workbook.xml','<workbook xmlns="'+xmlns+'" xmlns:r="'+rel+'"><sheets>'+sheets.map((s,i)=>'<sheet name="'+xml(s.name)+'" sheetId="'+(i+1)+'" r:id="rId'+(i+1)+'"/>').join('')+'</sheets></workbook>'],['xl/_rels/workbook.xml.rels','<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'+sheets.map((s,i)=>'<Relationship Id="rId'+(i+1)+'" Type="'+rel+'/worksheet" Target="worksheets/sheet'+(i+1)+'.xml"/>').join('')+'<Relationship Id="rId'+(sheets.length+1)+'" Type="'+rel+'/styles" Target="styles.xml"/></Relationships>'],['xl/styles.xml','<styleSheet xmlns="'+xmlns+'"><fonts count="2"><font><sz val="11"/><name val="Aptos"/></font><font><b/><color rgb="FFFFFFFF"/><sz val="11"/><name val="Aptos"/></font></fonts><fills count="6"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF783E39"/><bgColor indexed="64"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFD9ECDF"/><bgColor indexed="64"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFF6D9D6"/><bgColor indexed="64"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFE8E8E8"/><bgColor indexed="64"/></patternFill></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="5"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/><xf numFmtId="0" fontId="0" fillId="3" borderId="0" xfId="0" applyFill="1"/><xf numFmtId="0" fontId="0" fillId="4" borderId="0" xfId="0" applyFill="1"/><xf numFmtId="0" fontId="0" fillId="5" borderId="0" xfId="0" applyFill="1"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>']];
 sheets.forEach((s,i)=>{const rows=[s.heads,...s.rows];e.push(['xl/worksheets/sheet'+(i+1)+'.xml','<worksheet xmlns="'+xmlns+'"><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><cols>'+s.widths.map((v,i)=>'<col min="'+(i+1)+'" max="'+(i+1)+'" width="'+v+'" customWidth="1"/>').join('')+'</cols><sheetData>'+rows.map((row,j)=>'<row r="'+(j+1)+'">'+row.map((v,k)=>v===null||v===undefined?'':typeof v==='number'&&Number.isFinite(v)?'<c r="'+col(k)+(j+1)+'"'+(j===0?' s="1"':'')+'><v>'+v+'</v></c>':'<c r="'+col(k)+(j+1)+'" t="inlineStr"'+(j===0?' s="1"':s.name==='Daily Completion'&&k>0?' s="'+(v==='Filled'?2:v==='Not filled'?3:4)+'"':'')+'><is><t xml:space="preserve">'+xml(v)+'</t></is></c>').join('')+'</row>').join('')+'</sheetData><autoFilter ref="A1:'+col(s.heads.length-1)+rows.length+'"/></worksheet>'])});
 return zip(e);
}
function pdf(r){
 // Simple vector PDF with standard fonts: text and rows remain selectable.
 let pages=[],commands=[],Y=0;
 const esc=s=>String(s??'-').replace(/[^\x20-\x7E]/g,' ').replace(/[\\()]/g,'\\$&');
 const text=(x,y,s,size=10,bold=false)=>commands.push('BT /'+(bold?'F2':'F1')+' '+size+' Tf 1 0 0 1 '+x+' '+y+' Tm ('+esc(s)+') Tj ET');
 function header(title){commands=[];commands.push('0.47 0.24 0.22 rg 0 536 842 60 re f 1 1 1 rg');text(30,568,'SATYA | CONSUMABLES INTELLIGENCE',17,true);text(30,550,title,10);commands.push('0.15 0.12 0.11 rg');Y=508}
 const footer=()=>{text(30,20,'Internal operations | Report date '+r.asof+' | Uploaded Google Forms exports',9);pages.push(commands.join('\n'))};
 function line(s,indent=30){let words=String(s).split(' '),a='';for(const word of words){if((a+' '+word).length>130){text(indent,Y,a);Y-=14;a=word}else a+=(a?' ':'')+word}if(a){text(indent,Y,a);Y-=15}}
 header('Management overview | '+(r.start||'All dates')+' to '+r.end);const sum=k=>r.sources.reduce((a,s)=>a+s[k],0);text(30,Y,sum('responses')+' submissions     '+sum('days')+' checklist-days     '+sum('duplicates')+' extra same-date rows',18,true);Y-=38;
 for(const branch of ['Gurgaon','Pitampura']){text(30,Y,branch.toUpperCase(),15,true);Y-=25;for(const s of r.sources.filter(s=>s.branch===branch)){text(40,Y,s.dept,12,true);text(180,Y,s.responses+' submissions | '+s.days+' dates | latest '+(s.latest||'No record')+' | numeric '+(s.numeric_pct??'-')+'%',10);Y-=25}Y-=10}
 text(30,Y,'Management priorities',14,true);Y-=22;for(const [k,m] of r.warnings.slice(0,7))line(k+': '+m);line('Mixed stock and usage: classify before aggregation; blanks are missing, not zero.');footer();
 header('Form completion summary | unique checklist dates');let sx=[30,220,335,455,580,700];['Form','Source','Filled dates','Not filled','Completion','Duplicates'].forEach((v,i)=>text(sx[i],Y,v,10,true));Y-=23;for(const s of completionSummary(r)){[s.key,s.loaded?'Loaded':'Not attached',s.filled??'-',s.missing??'-',s.rate==null?'-':s.rate+'%',s.duplicates??'-'].forEach((v,i)=>text(sx[i],Y,v,10));Y-=26}Y-=12;line('Each form counts no more than once per checklist date. Duplicate submissions are retained separately for audit. Not attached sources cannot be rated.');footer();
 header('Date-wise completion | most recent 14 calendar dates');let xs=[30,225,365,505,645];['Date','GGN OT','GGN Therapist','PPR OT','PPR Therapist'].forEach((s,i)=>text(xs[i],Y,s,10,true));Y-=22;for(const row of r.calendar.slice(-14)){row.forEach((x,i)=>text(xs[i],Y,i?(x===null?'Not attached':x>0?'Filled':'Not filled'):x,10));Y-=22}
 Y-=15;line('Calendar counts reflect submitted forms, not verification that a procedure was performed. Full date history and item-level quantities are available in Excel.');footer();
 const products=productSummary(r,'latest'),qty=c=>c.amount!=null?String(c.amount):c.status==='Not listed'?'N/L':c.status==='No record'?'N/R':'-';
 function productPage(){header('Consolidated product quantities | latest numeric report');line('Observed counts only: not confirmed stock or use. N/L = not listed; N/R = no record. Dates may differ.');
 const labels=['Product','GGN OT','GGN TH','GGN total','PPR OT','PPR TH','PPR total','All clinics','Coverage'];const xx=[30,303,365,427,495,551,607,673,748];labels.forEach((l,i)=>text(xx[i],Y,l,8,true));Y-=18;}
 productPage();for(const p of products){if(Y<61){footer();productPage()}const c=p.cells;const vals=[p.name.slice(0,53),qty(c[0]),qty(c[1]),p.ggn.amount??'-',qty(c[2]),qty(c[3]),p.ppr.amount??'-',p.total.amount??'-',p.total.observed+'/'+p.total.eligible];const xx=[30,303,365,427,495,551,607,673,748];vals.forEach((v,i)=>text(xx[i],Y,v,8,i===7));Y-=13;}
 Y-=8;line('Full item labels, exact dates, quantity measure and data-quality flags are included in the Excel Product Counts sheet.');footer();
 header('Data quality and reporting rules');for(const [k,m] of r.warnings){if(Y<55){footer();header('Data quality continued')}line(k+': '+m)}Y-=12;line('Stock: latest snapshot, not a usage total. Consumption: sum numeric entries only for classified items, using latest submission per date. Duplicate dates need verification.');footer();
 const objs=['<< /Type /Catalog /Pages 2 0 R >>','', '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>','<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold >>'];const kids=[];for(const p of pages){let id=objs.length+1;kids.push(id+' 0 R');objs.push('<< /Type /Page /Parent 2 0 R /MediaBox [0 0 842 596] /Resources << /Font << /F1 3 0 R /F2 4 0 R >> >> /Contents '+(id+1)+' 0 R >>','<< /Length '+enc.encode(p).length+' >>\nstream\n'+p+'\nendstream')}objs[1]='<< /Type /Pages /Kids ['+kids.join(' ')+'] /Count '+kids.length+' >>';let o='%PDF-1.4\n',offs=[0];objs.forEach((v,i)=>{offs.push(enc.encode(o).length);o+=(i+1)+' 0 obj\n'+v+'\nendobj\n'});const start=enc.encode(o).length;o+='xref\n0 '+offs.length+'\n0000000000 65535 f \n'+offs.slice(1).map(n=>String(n).padStart(10,'0')+' 00000 n \n').join('')+'trailer\n<< /Size '+offs.length+' /Root 1 0 R >>\nstartxref\n'+start+'\n%%EOF';return new Blob([o],{type:'application/pdf'});
}
return {analyze,xlsx,pdf,productSummary,applyMappings,completionSummary};
})();
