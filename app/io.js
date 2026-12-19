/* KeyStrides: import leads from Excel / CSV / text / PDF files, export leads to CSV / Excel.
   Loaded after the main script; talks to it only through window.KSAPP. */
(function(){
"use strict";
const A=window.KSAPP;if(!A)return;
const {toast,esc,rate,comm,native,PL,DEF_RATE,STAGES}=A;
const MAX_BYTES=15*1024*1024, MAX_ROWS=5000;
const SOURCES=["Website","Zillow","Realtor.ca","Referral","Past client","Open house","Sign call","Social media","Other"];
const FIELDS=[
  ["skip","Don't import"],["name","Full name"],["first","First name"],["last","Last name"],["email","Email"],["phone","Phone"],
  ["property","Property / interest"],["address","Property address"],["budget","Budget (range)"],["min","Budget from"],["max","Budget to"],
  ["price","Listing price"],["rate","Commission rate %"],["stage","Stage"],["followUp","Next follow-up date"],["source","Lead source"],["notes","Notes"]
];
/* header text → field; order matters (more specific first) */
const RULES=[
  [/commission ?rate|rate ?%|^rate$|^commission ?%$/,"rate"],
  [/estimated ?commission|^commission$|viewings?$|^created|date ?added|^id$|^updated|modified/,"skip"],
  [/^first|given ?name|^fname$/,"first"],[/^last|surname|family ?name|^lname$/,"last"],
  [/e-?mail/,"email"],[/phone|mobile|cell|^tel|telephone|^number$/,"phone"],
  [/budget ?(from|min|low)|min(imum)? ?(budget|price)|^from$|^min$|price ?from/,"min"],
  [/budget ?(to|max|high)|max(imum)? ?(budget|price)|^to$|^max$|price ?to/,"max"],
  [/budget|price ?range|range/,"budget"],
  [/(listing|list|sale|asking|home|house)? ?price|^value$|amount/,"price"],
  [/follow|next ?(contact|call|step|date)|due|remind|call ?back/,"followUp"],
  [/stage|status|pipeline/,"stage"],[/source|channel|referr|came ?from|how ?heard/,"source"],
  [/address|street|city|postal|zip|province|location/,"address"],
  [/property|listing|interest|looking|home ?type|type|bedrooms?|beds/,"property"],
  [/note|comment|remark|description|details|message/,"notes"],
  [/name|client|contact|customer|lead|buyer|seller/,"name"]
];
const norm=s=>String(s??"").toLowerCase().replace(/[_\-.:#]+/g," ").replace(/\s+/g," ").trim();
const EMAIL_RE=/[A-Z0-9._%+'-]+@[A-Z0-9.-]+\.[A-Z]{2,}/i;
const PHONE_RE=/(?:\+?\d{1,3}[\s.-]?)?\(?\d{3}\)?[\s.-]?\d{3}[\s.-]?\d{4}(?:\s*(?:x|ext\.?)\s*\d{1,5})?/i;
const digits=s=>String(s||"").replace(/\D/g,"");
const phoneKey=s=>{const d=digits(s);return d.length>=7?d.slice(-10):""};
const cell=v=>String(v??"").replace(/\u00a0/g," ").trim();

/* ---------------- file readers ---------------- */
function loadScript(src){return new Promise((ok,no)=>{if(document.querySelector(`script[data-src="${src}"]`))return ok();const s=document.createElement("script");s.src=src;s.dataset.src=src;s.onload=ok;s.onerror=()=>no(new Error("Couldn't load "+src));document.head.appendChild(s)})}
const abs=p=>new URL(p,document.baseURI).href;

function sniffDelim(text){
  const lines=text.split(/\r?\n/).filter(l=>l.trim()).slice(0,12);
  if(!lines.length)return null;
  let best=null,bestScore=0;
  for(const d of ["\t",",",";","|"]){
    const counts=lines.map(l=>{let n=0,q=false;for(const c of l){if(c==='"')q=!q;else if(c===d&&!q)n++}return n});
    const first=counts[0];if(!first)continue;
    const same=counts.filter(c=>c===first).length/counts.length;
    const score=same*Math.min(first,8)+(d==="\t"?.5:0);
    if(same>=.6&&score>bestScore){best=d;bestScore=score}
  }
  return best;
}
function parseDelimited(text,d){
  const rows=[];let row=[],f="",q=false;
  for(let i=0;i<text.length;i++){
    const c=text[i];
    if(q){if(c==='"'){if(text[i+1]==='"'){f+='"';i++}else q=false}else f+=c}
    else if(c==='"'&&f==="")q=true;
    else if(c===d){row.push(f);f=""}
    else if(c==="\n"||c==="\r"){if(c==="\r"&&text[i+1]==="\n")i++;row.push(f);rows.push(row);row=[];f=""}
    else f+=c;
  }
  if(f!==""||row.length){row.push(f);rows.push(row)}
  return rows.map(r=>r.map(cell)).filter(r=>r.some(Boolean));
}
function decodeText(buf){
  const u=new Uint8Array(buf);
  if(u[0]===0xff&&u[1]===0xfe)return new TextDecoder("utf-16le").decode(u);
  if(u[0]===0xfe&&u[1]===0xff)return new TextDecoder("utf-16be").decode(u);
  try{return new TextDecoder("utf-8",{fatal:true}).decode(u).replace(/^\ufeff/,"")}catch(e){return new TextDecoder("windows-1252").decode(u)}
}

/* xlsx: unzip and read the sheet XML ourselves (no big spreadsheet library) */
async function readXlsx(buf){
  await loadScript(abs("vendor/fflate.min.js"));
  let files;
  try{files=fflate.unzipSync(new Uint8Array(buf),{filter:f=>/^(xl\/(workbook\.xml|_rels\/workbook\.xml\.rels|sharedStrings\.xml|worksheets\/[^/]+\.xml))$/.test(f.name)})}
  catch(e){throw new Error("This file isn't a valid Excel (.xlsx) file. Try saving it again from Excel, or as CSV.")}
  const dec=n=>files[n]?new TextDecoder().decode(files[n]):"";
  const xml=s=>new DOMParser().parseFromString(s,"application/xml");
  const byTag=(n,t)=>n.getElementsByTagNameNS("*",t);
  const wb=xml(dec("xl/workbook.xml")),rels=xml(dec("xl/_rels/workbook.xml.rels"));
  const relMap={};for(const r of byTag(rels,"Relationship"))relMap[r.getAttribute("Id")]=r.getAttribute("Target");
  const shared=[];
  if(files["xl/sharedStrings.xml"])for(const si of byTag(xml(dec("xl/sharedStrings.xml")),"si"))shared.push([...byTag(si,"t")].map(t=>t.textContent).join(""));
  const sheets=[];
  for(const s of byTag(wb,"sheet")){
    const rid=s.getAttributeNS("http://schemas.openxmlformats.org/officeDocument/2006/relationships","id")||s.getAttribute("r:id");
    let target=relMap[rid]||"";target=target.replace(/^\/?xl\//,"").replace(/^\//,"");
    const doc=files["xl/"+target];if(!doc)continue;
    const rows=[];
    for(const r of byTag(xml(new TextDecoder().decode(doc)),"row")){
      const out=[];
      for(const c of byTag(r,"c")){
        const ref=c.getAttribute("r")||"";let col=0;for(const ch of ref.replace(/\d+/g,""))col=col*26+(ch.charCodeAt(0)-64);col=col?col-1:out.length;
        const t=c.getAttribute("t"),v=byTag(c,"v")[0];let val="";
        if(t==="s")val=shared[+(v?.textContent)]??"";
        else if(t==="inlineStr")val=[...byTag(c,"t")].map(x=>x.textContent).join("");
        else if(t==="b")val=v?.textContent==="1"?"TRUE":"FALSE";
        else val=v?.textContent??"";
        out[col]=cell(val);
      }
      for(let i=0;i<out.length;i++)if(out[i]==null)out[i]="";
      if(out.some(Boolean))rows.push(out);
    }
    if(rows.length)sheets.push({name:s.getAttribute("name")||"Sheet",rows});
  }
  if(!sheets.length)throw new Error("That spreadsheet looks empty.");
  return sheets;
}

/* pdf: pull positioned text, rebuild lines and columns */
let pdfjs=null;
async function readPdf(buf){
  if(!pdfjs){pdfjs=await import(abs("vendor/pdfjs/pdf.min.js"));pdfjs.GlobalWorkerOptions.workerSrc=abs("vendor/pdfjs/pdf.worker.min.js")}
  let doc;
  try{doc=await pdfjs.getDocument({data:new Uint8Array(buf),isEvalSupported:false}).promise}
  catch(e){throw new Error(e&&e.name==="PasswordException"?"That PDF is password-protected. Remove the password and try again.":"That PDF couldn't be opened.")}
  const lines=[];
  for(let p=1;p<=Math.min(doc.numPages,200);p++){
    const page=await doc.getPage(p),tc=await page.getTextContent();
    const items=tc.items.filter(i=>i.str&&i.str.trim()).map(i=>({s:i.str,x:i.transform[4],y:i.transform[5],w:i.width||i.str.length*4,h:Math.abs(i.transform[3])||10}));
    items.sort((a,b)=>b.y-a.y||a.x-b.x);
    const pl=[];
    for(const it of items){const L=pl.find(l=>Math.abs(l.y-it.y)<=Math.max(2,it.h*.35));if(L)L.items.push(it);else pl.push({y:it.y,items:[it]})}
    pl.sort((a,b)=>b.y-a.y);
    for(const L of pl){
      L.items.sort((a,b)=>a.x-b.x);
      const cells=[];let cur=null;
      for(const it of L.items){
        const gap=cur?it.x-(cur.x2):0,space=it.h*.9;
        if(cur&&gap<space){cur.s+=(gap>it.h*.15&&!/\s$/.test(cur.s)?" ":"")+it.s;cur.x2=it.x+it.w}
        else{cur={s:it.s,x:it.x,x2:it.x+it.w};cells.push(cur)}
      }
      lines.push({page:p,cells:cells.map(c=>({s:cell(c.s),x:c.x})).filter(c=>c.s)});
    }
    lines.push({page:p,cells:[],brk:true});
  }
  if(!lines.some(l=>l.cells.length))throw new Error("No text found in that PDF. If it's a scan or photo, export the list from its original app instead.");
  /* table? find a header line with 2+ recognised column names */
  const hi=lines.findIndex(l=>l.cells.length>=2&&l.cells.filter(c=>{const f=guessField(c.s);return f&&f!=="skip"}).length>=2&&l.cells.some(c=>/name|client|contact/i.test(c.s)));
  if(hi>=0){
    const head=lines[hi].cells,cols=head.map(c=>c.x);
    const rows=[head.map(c=>c.s)];
    for(const l of lines.slice(hi+1)){
      if(!l.cells.length)continue;
      if(l.cells.map(c=>c.s).join("|")===rows[0].join("|"))continue; /* header repeated on next page */
      const r=head.map(()=>"");
      for(const c of l.cells){let k=0;for(let i=0;i<cols.length;i++)if(c.x>=cols[i]-12)k=i;r[k]=r[k]?r[k]+" "+c.s:c.s}
      /* a line with only one cell under a non-name column continues the previous row (wrapped text) */
      const filled=r.filter(Boolean).length;
      if(filled===1&&rows.length>1&&!r[0]){const k=r.findIndex(Boolean),prev=rows[rows.length-1];prev[k]=prev[k]?prev[k]+" "+r[k]:r[k];continue}
      rows.push(r);
    }
    return {kind:"table",rows};
  }
  return {kind:"text",text:lines.map(l=>l.brk?"":l.cells.map(c=>c.s).join("  ")).join("\n")};
}

/* free text (a .txt list, notes or a PDF that isn't a table): one lead per block or per line with an email or phone */
function textToRows(text){
  const lines=text.split(/\r?\n/).map(l=>l.trim());
  const blocks=[];let b=[];
  for(const l of lines){if(!l){if(b.length)blocks.push(b);b=[]}else b.push(l)}
  if(b.length)blocks.push(b);
  const hasContact=s=>EMAIL_RE.test(s)||PHONE_RE.test(s);
  let recs;
  const multi=blocks.filter(x=>x.length>1&&x.some(hasContact));
  if(multi.length>=2||(multi.length===1&&blocks.length===1&&blocks[0].filter(hasContact).length<=2))recs=blocks.filter(x=>x.some(hasContact));
  else{
    recs=[];const all=lines.filter(Boolean);
    for(let i=0;i<all.length;i++){
      if(!hasContact(all[i]))continue;
      const rec=[all[i]];
      /* a name on the line before ("Jane Doe" / "416-555-0100") */
      const own=all[i].replace(EMAIL_RE,"").replace(PHONE_RE,"").replace(/[,;|\t•·-]+/g," ").trim();
      if(!/[a-z]{2}/i.test(own)&&i>0&&!hasContact(all[i-1])&&all[i-1].split(" ").length<=5)rec.unshift(all[i-1]);
      recs.push(rec);
    }
  }
  const rows=[["Name","Email","Phone","Property address","Budget","Stage","Lead source","Notes"]];
  for(const rec of recs){
    const o={name:"",email:"",phone:"",address:"",budget:"",stage:"",source:"",notes:[]};
    for(let line of rec){
      const m=line.match(/^([A-Za-z][A-Za-z /]{1,24}):\s*(.+)$/);
      if(m){const f=guessField(m[1]);if(f&&f!=="skip"&&f in o&&f!=="notes"){if(!o[f])o[f]=m[2].trim();continue}if(f==="first"||f==="last"){o.name=(o.name+" "+m[2]).trim();continue}}
      const em=line.match(EMAIL_RE);if(em&&!o.email){o.email=em[0];line=line.replace(em[0]," ")}
      const ph=line.match(PHONE_RE);if(ph&&!o.phone){o.phone=ph[0].trim();line=line.replace(ph[0]," ")}
      line=line.replace(/\b(tel|phone|cell|mobile|email|e-mail)\b\.?:?/ig," ").replace(/^[\s,;|•·*\-–—\d.)]+|[\s,;|•·*\-–—]+$/g,"").replace(/\s{2,}/g," ").trim();
      if(!line)continue;
      if(!o.name&&/^[A-Za-z][A-Za-z'’.\- ]{1,60}$/.test(line)&&line.split(" ").length<=5){o.name=line;continue}
      if(!o.name){const parts=line.split(/\s{2,}|,|\|/);if(/^[A-Za-z][A-Za-z'’.\- ]{1,60}$/.test(parts[0].trim())){o.name=parts[0].trim();const rest=parts.slice(1).join(", ").trim();if(rest)o.notes.push(rest);continue}}
      o.notes.push(line);
    }
    rows.push([o.name,o.email,o.phone,o.address,o.budget,o.stage,o.source,o.notes.join("\n")]);
  }
  return rows;
}

async function readFile(file){
  if(file.size>MAX_BYTES)throw new Error("That file is over 15 MB. Split it into smaller files and import each one.");
  const ext=(file.name.split(".").pop()||"").toLowerCase(),buf=await file.arrayBuffer();
  const u=new Uint8Array(buf.slice(0,8));
  const isZip=u[0]===0x50&&u[1]===0x4b,isPdf=u[0]===0x25&&u[1]===0x50&&u[2]===0x44&&u[3]===0x46,isOle=u[0]===0xd0&&u[1]===0xcf;
  if(isOle||ext==="xls")throw new Error("Older Excel files (.xls) can't be read. In Excel, choose File → Save As → Excel Workbook (.xlsx) or CSV, then import that.");
  if(["numbers","ods","doc","docx"].includes(ext))throw new Error("That file type can't be read. Save or export it as Excel (.xlsx), CSV or PDF first.");
  if(isPdf||ext==="pdf"){const r=await readPdf(buf);return r.kind==="table"?[{name:file.name,rows:r.rows}]:[{name:file.name,rows:textToRows(r.text),fixed:true}]}
  if(isZip||ext==="xlsx"||ext==="xlsm")return readXlsx(buf);
  const text=decodeText(buf);
  const d=sniffDelim(text);
  if(d){const rows=parseDelimited(text,d);if(rows.length&&rows[0].length>1)return[{name:file.name,rows}]}
  return[{name:file.name,rows:textToRows(text),fixed:true}];
}

/* ---------------- mapping rows → leads ---------------- */
function guessField(h){const n=norm(h);if(!n)return null;for(const[re,f]of RULES)if(re.test(n))return f;return null}
function guessByContent(rows,c){
  const vals=rows.map(r=>r[c]||"").filter(Boolean).slice(0,30);if(!vals.length)return"skip";
  const share=t=>vals.filter(t).length/vals.length;
  if(share(v=>EMAIL_RE.test(v))>.6)return"email";
  if(share(v=>PHONE_RE.test(v)&&digits(v).length>=10&&digits(v).length<=15)>.6)return"phone";
  if(share(v=>/^\$?\s?\d[\d,.]*\s?[kKmM]?$/.test(v))>.6)return"price";
  return null;
}
function money(v){
  const s=String(v||"").toLowerCase().replace(/[, $]|cad|usd|ca\$|us\$/g,"");
  const m=s.match(/(\d+(?:\.\d+)?)(k|m|mm|million|thousand)?/);if(!m)return null;
  let n=parseFloat(m[1]);const u=m[2];
  if(u==="k"||u==="thousand")n*=1e3;else if(u&&u.startsWith("m"))n*=1e6;
  return isFinite(n)&&n>0?Math.round(n):null;
}
function range(v){
  const parts=String(v||"").split(/\s*(?:-|–|—|to|and)\s*/i).filter(p=>/\d/.test(p));
  if(parts.length>=2){let a=money(parts[0]),b=money(parts[1]);const sfx=String(parts[1]).match(/[kKmM]\s*$/);if(a&&b&&sfx&&!/[kKmM]/.test(parts[0])&&a<1000)a=money(parts[0]+sfx[0]);return{min:a,max:b}}
  const n=money(v);return{min:null,max:n};
}
function stageOf(v){
  const s=norm(v);if(!s)return"New";
  const exact=STAGES.find(x=>norm(x[0])===s);if(exact)return exact[0];
  if(/offer|under contract|pending|conditional/.test(s))return"Offer Made";
  if(/clos|sold|won|bought|firm|complete/.test(s))return"Closed";
  if(/view|show|tour|visit|appointment/.test(s))return"Viewing";
  if(/contact|call|spoke|talk|follow|warm|hot|active|engaged|replied|nurtur/.test(s))return"Contacted";
  return"New";
}
function dateOf(v){
  const s=cell(v);if(!s)return"";
  const p=n=>String(n).padStart(2,"0"),fmt=d=>d&&!isNaN(d)?d.getFullYear()+"-"+p(d.getMonth()+1)+"-"+p(d.getDate()):"";
  let m;
  if(/^\d{5}(\.\d+)?$/.test(s)){const n=+s;if(n>20000&&n<80000){const d=new Date(Date.UTC(1899,11,30)+Math.floor(n)*864e5);return d.getUTCFullYear()+"-"+p(d.getUTCMonth()+1)+"-"+p(d.getUTCDate())}}
  if((m=s.match(/^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})/)))return fmt(new Date(+m[1],m[2]-1,+m[3]));
  if((m=s.match(/^(\d{1,2})[-/.](\d{1,2})[-/.](\d{2,4})/))){let a=+m[1],b=+m[2],y=+m[3];if(y<100)y+=2000;const[mo,da]=a>12?[b,a]:[a,b];return fmt(new Date(y,mo-1,da))}
  const t=Date.parse(s.replace(/(\d)(st|nd|rd|th)\b/,"$1"));return isNaN(t)?"":fmt(new Date(t));
}
function sourceOf(v){
  const s=norm(v);if(!s)return"";
  const hit=SOURCES.find(x=>norm(x)===s)||SOURCES.find(x=>s.includes(norm(x).replace(/\.ca$/,"")));
  if(hit)return hit;
  if(/realtor|mls/.test(s))return"Realtor.ca";if(/facebook|instagram|tiktok|linkedin|social/.test(s))return"Social media";
  if(/web|site|google|online|form/.test(s))return"Website";if(/refer|friend|family/.test(s))return"Referral";
  if(/open ?house/.test(s))return"Open house";if(/sign/.test(s))return"Sign call";if(/past|previous|former/.test(s))return"Past client";
  return"Other";
}
function buildLead(row,map){
  const g={};
  map.forEach((f,i)=>{if(!f||f==="skip")return;const v=cell(row[i]);if(!v)return;g[f]=g[f]?g[f]+(f==="notes"?"\n":f==="address"?", ":" ")+v:v});
  let name=g.name||[g.first,g.last].filter(Boolean).join(" ");
  name=name.replace(/\s+/g," ").trim();
  let email=(g.email||"").match(EMAIL_RE)?.[0]||"",phone=g.phone?(g.phone.match(PHONE_RE)?.[0]||g.phone).trim():"";
  let min=g.min?money(g.min):null,max=g.max?money(g.max):null;
  if(g.budget&&min==null&&max==null){const r=range(g.budget);min=r.min;max=r.max}
  if(min!=null&&max!=null&&min>max)[min,max]=[max,min];
  let rate=g.rate?parseFloat(String(g.rate).replace(/[^0-9.]/g,"")):null;if(!(rate>0&&rate<=20))rate=null;
  return{name,email,phone,property:g.property||"",address:g.address||"",min,max,price:g.price?money(g.price):null,rate,
    stage:stageOf(g.stage),followUp:dateOf(g.followUp),source:sourceOf(g.source),notes:g.notes||""};
}

/* ---------------- import dialog ---------------- */
let state=null; /* {file, sheets, si, header, map} */
const $i=id=>document.getElementById(id);
function openImport(){
  state=null;$i("impFile").value="";$i("impErr").textContent="";
  $i("impPick").hidden=false;$i("impMap").hidden=true;$i("impGo").disabled=true;$i("impGo").textContent="Import leads";
  $i("impSub").textContent="Add many clients at once from a file";
  if(!$i("impDlg").open)$i("impDlg").showModal();
}
async function takeFile(file){
  if(!file)return;
  $i("impErr").textContent="";$i("impBusy").hidden=false;
  try{
    const sheets=await readFile(file);
    const s=sheets.find(x=>x.rows.length)||sheets[0];
    if(!s||!s.rows.length)throw new Error("We couldn't find any rows in that file.");
    state={file,sheets,si:sheets.indexOf(s)};
    setupSheet();
  }catch(e){console.error(e);$i("impErr").textContent=e.message||"That file couldn't be read."}
  finally{$i("impBusy").hidden=true}
}
function setupSheet(){
  const s=state.sheets[state.si];
  const first=s.rows[0];
  const known=first.filter(h=>{const f=guessField(h);return f&&f!=="skip"}).length;
  state.header=s.fixed||known>=1&&first.every(v=>!EMAIL_RE.test(v)&&digits(v).length<7);
  autoMap();
  $i("impPick").hidden=true;$i("impMap").hidden=false;
  $i("impName").textContent=state.file.name;
  $i("impSheetWrap").hidden=state.sheets.length<2;
  $i("impSheet").innerHTML=state.sheets.map((x,i)=>`<option value="${i}"${i===state.si?" selected":""}>${esc(x.name)} (${x.rows.length} rows)</option>`).join("");
  $i("impHead").checked=state.header;$i("impHeadRow").hidden=!!s.fixed;
  drawMap();
}
function autoMap(){
  const s=state.sheets[state.si],w=Math.max(...s.rows.slice(0,50).map(r=>r.length));
  const body=state.header?s.rows.slice(1):s.rows;
  const used=new Set();state.map=[];
  for(let c=0;c<w;c++){
    let f=state.header?guessField(s.rows[0][c]):null;
    if(!f)f=guessByContent(body,c);
    if(!f&&!state.header&&!used.has("name")&&body.slice(0,20).filter(r=>/^[A-Za-z][A-Za-z'’.\- ]+$/.test(r[c]||"")).length>=Math.min(3,body.length))f="name";
    if(!f)f="skip";
    if(used.has(f)&&!["notes","address","property","skip"].includes(f))f=f==="name"?"notes":"skip";
    used.add(f);state.map.push(f);
  }
}
function analyse(){
  const s=state.sheets[state.si],body=(state.header?s.rows.slice(1):s.rows).slice(0,MAX_ROWS);
  const seenE=new Set(),seenP=new Set();
  for(const l of A.leads()){if(l.email)seenE.add(l.email.toLowerCase());const k=phoneKey(l.phone);if(k)seenP.add(k)}
  const ok=[],dup=[],bad=[];
  for(const r of body){
    const l=buildLead(r,state.map);
    if(!l.name||(!l.email&&!l.phone)){if(r.some(Boolean))bad.push(l);continue}
    const ek=l.email.toLowerCase(),pk=phoneKey(l.phone);
    if((ek&&seenE.has(ek))||(pk&&seenP.has(pk))){dup.push(l);continue}
    if(ek)seenE.add(ek);if(pk)seenP.add(pk);ok.push(l);
  }
  return{ok,dup,bad,total:body.length,cut:(state.header?s.rows.length-1:s.rows.length)>MAX_ROWS};
}
function drawMap(){
  const s=state.sheets[state.si],w=state.map.length;
  const body=state.header?s.rows.slice(1):s.rows;
  const opts=f=>FIELDS.map(([k,t])=>`<option value="${k}"${k===f?" selected":""}>${t}</option>`).join("");
  $i("impCols").innerHTML=Array.from({length:w},(_,c)=>{
    const head=state.header?s.rows[0][c]||`Column ${c+1}`:`Column ${c+1}`;
    const ex=body.map(r=>r[c]).filter(Boolean).slice(0,2).join(" · ");
    return`<li><div><b>${esc(head)}</b><small>${esc(ex||"empty")}</small></div><select class="fi" data-c="${c}" aria-label="KeyStrides field for ${esc(head)}">${opts(state.map[c])}</select></li>`;
  }).join("");
  const a=analyse();state.result=a;
  const bits=[`<b>${a.ok.length} ${a.ok.length===1?"lead":"leads"} ready to import</b>`];
  if(a.dup.length)bits.push(`${a.dup.length} already in KeyStrides (same email or phone), skipped`);
  if(a.bad.length)bits.push(`${a.bad.length} missing a name or an email/phone, skipped`);
  if(a.cut)bits.push(`only the first ${MAX_ROWS} rows are read`);
  $i("impSum").innerHTML=bits.join(" · ");
  const pv=a.ok.slice(0,5);
  $i("impPrev").innerHTML=pv.length?`<table><thead><tr><th>Name</th><th>Phone</th><th>Email</th><th>Property</th><th>Stage</th><th>Follow-up</th></tr></thead><tbody>${pv.map(l=>`<tr><td>${esc(l.name)}</td><td>${esc(l.phone||"—")}</td><td>${esc(l.email||"—")}</td><td>${esc(l.address||l.property||"—")}</td><td>${esc(l.stage)}</td><td>${esc(l.followUp||"—")}</td></tr>`).join("")}</tbody></table>${a.ok.length>5?`<p class="impmore">and ${a.ok.length-5} more</p>`:""}`
    :`<p class="impnone">No leads to import yet. Check that a column is set to <b>Full name</b> (or First and Last name) and one to <b>Email</b> or <b>Phone</b>.</p>`;
  $i("impGo").disabled=!a.ok.length;
  $i("impGo").textContent=a.ok.length?`Import ${a.ok.length} ${a.ok.length===1?"lead":"leads"}`:"Import leads";
}
function doImport(){
  const a=state&&state.result;if(!a||!a.ok.length)return;
  const now=Date.now(),src=state.file.name,list=a.ok.map((x,i)=>({id:(now+i).toString(36)+Math.random().toString(36).slice(2,7),
    name:x.name,email:x.email,phone:x.phone,property:x.property,address:x.address,min:x.min,max:x.max,price:x.price,rate:x.rate??DEF_RATE,
    stage:x.stage,followUp:x.followUp,source:x.source,notes:x.notes,viewings:[],created:now,updated:now,
    activities:[{t:now,type:"created",text:"Imported from "+src}]}));
  const ids=list.map(l=>l.id);
  A.addMany(list);
  $i("impDlg").close();
  toast(`${ids.length} ${ids.length===1?"lead":"leads"} imported`,false,"Undo",()=>{A.removeMany(ids);toast("Import undone",false)});
}
$i("impFile").addEventListener("change",e=>takeFile(e.target.files[0]));
$i("impDrop").addEventListener("dragover",e=>{e.preventDefault();$i("impDrop").classList.add("over")});
$i("impDrop").addEventListener("dragleave",()=>$i("impDrop").classList.remove("over"));
$i("impDrop").addEventListener("drop",e=>{e.preventDefault();$i("impDrop").classList.remove("over");takeFile(e.dataTransfer.files[0])});
$i("impCols").addEventListener("change",e=>{const c=e.target.dataset.c;if(c==null)return;state.map[+c]=e.target.value;drawMap()});
$i("impHead").addEventListener("change",e=>{state.header=e.target.checked;autoMap();drawMap()});
$i("impSheet").addEventListener("change",e=>{state.si=+e.target.value;setupSheet()});
$i("impAgain").onclick=openImport;
$i("impX").onclick=$i("impCancel").onclick=()=>$i("impDlg").close();
$i("impGo").onclick=doImport;
$i("impSample").onclick=e=>{e.preventDefault();saveFile("keystrides-import-template.csv","text/csv",csvBytes([HEAD.slice(0,13),
  ["Jane Cooper","jane@example.com","416-555-0142","3 bed semi","24 Maple Ave, Toronto ON","650000","800000","","2.5","Contacted","2027-01-15","Referral","Wants a backyard"],
  ["Raj Patel","raj@example.com","(905) 555-0188","Condo","","400000","500000","","","New","","Website",""]]))};
$i("sImp").onclick=()=>{$i("setDlg").close();openImport()};
document.addEventListener("click",e=>{if(e.target.closest("[data-imp]")){e.preventDefault();openImport()}});

/* ---------------- export ---------------- */
const HEAD=["Name","Email","Phone","Property","Address","Budget from","Budget to","Listing price","Commission rate %","Stage","Follow-up date","Lead source","Notes","Estimated commission","Viewings","Created"];
function exportRows(){
  return A.leads().sort((a,b)=>(a.name||"").localeCompare(b.name||"")).map(l=>[
    l.name||"",l.email||"",l.phone||"",l.property||"",l.address||"",l.min??"",l.max??"",l.price??"",rate(l),l.stage||"",l.followUp||"",l.source||"",l.notes||"",
    comm(l)!=null?Math.round(comm(l)*100)/100:"",(l.viewings||[]).map(v=>new Date(v).toLocaleString(undefined,{year:"numeric",month:"short",day:"numeric",hour:"numeric",minute:"2-digit"})).join("; "),
    l.created?new Date(l.created).toISOString().slice(0,10):""]);
}
const safeCell=v=>{const s=String(v);return/^[=@]/.test(s)||/^[+\-][^\d\s(]/.test(s)||/^\t|^\r/.test(s)?"'"+s:s};
function csvBytes(rows){
  const t=rows.map(r=>r.map(v=>{const s=safeCell(v??"");return/[",\n\r]/.test(s)?'"'+s.replace(/"/g,'""')+'"':s}).join(",")).join("\r\n");
  return new TextEncoder().encode("\ufeff"+t+"\r\n");
}
async function xlsxBytes(rows){
  await loadScript(abs("vendor/fflate.min.js"));
  const x=s=>String(s).replace(/[&<>"]/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;"}[c])).replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g,"");
  const col=i=>{let s="";i++;while(i){const m=(i-1)%26;s=String.fromCharCode(65+m)+s;i=Math.floor((i-1)/26)}return s};
  const numCols=new Set([5,6,7,8,13]);
  const widths=HEAD.map((h,i)=>Math.min(48,Math.max(h.length,...rows.slice(1,200).map(r=>String(r[i]??"").split("\n")[0].length))+2));
  const sheet=`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><cols>${widths.map((w,i)=>`<col min="${i+1}" max="${i+1}" width="${w}" customWidth="1"/>`).join("")}</cols><sheetData>${rows.map((r,ri)=>`<row r="${ri+1}">${r.map((v,ci)=>{const ref=col(ci)+(ri+1);if(v===""||v==null)return"";if(ri>0&&numCols.has(ci)&&typeof v==="number")return`<c r="${ref}" s="${ci===8?0:2}"><v>${v}</v></c>`;return`<c r="${ref}" t="inlineStr"${ri===0?' s="1"':""}><is><t xml:space="preserve">${x(v)}</t></is></c>`}).join("")}</row>`).join("")}</sheetData><autoFilter ref="A1:${col(HEAD.length-1)}${rows.length}"/></worksheet>`;
  const enc=s=>fflate.strToU8(s);
  return fflate.zipSync({
    "[Content_Types].xml":enc(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>`),
    "_rels/.rels":enc(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`),
    "xl/workbook.xml":enc(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Leads" sheetId="1" r:id="rId1"/></sheets><definedNames><definedName name="_xlnm._FilterDatabase" localSheetId="0" hidden="1">Leads!$A$1:$${col(HEAD.length-1)}$${rows.length}</definedName></definedNames></workbook>`),
    "xl/_rels/workbook.xml.rels":enc(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>`),
    "xl/styles.xml":enc(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="1"><numFmt numFmtId="164" formatCode="&quot;$&quot;#,##0"/></numFmts><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFE8F5EE"/></patternFill></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="3"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/><xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`),
    "xl/worksheets/sheet1.xml":enc(sheet)
  });
}
function b64(u8){let s="";for(let i=0;i<u8.length;i+=0x8000)s+=String.fromCharCode.apply(null,u8.subarray(i,i+0x8000));return btoa(s)}
async function saveFile(name,type,bytes){
  if(native&&PL.Filesystem&&PL.Share){
    const w=await PL.Filesystem.writeFile({path:name,data:b64(bytes),directory:"CACHE"});
    await PL.Share.share({title:name,dialogTitle:"Save or send your leads",files:[w.uri]}).catch(e=>{if(!/cancel/i.test(String(e&&e.message)))throw e});
    return;
  }
  const url=URL.createObjectURL(new Blob([bytes],{type}));
  const a=document.createElement("a");a.href=url;a.download=name;document.body.appendChild(a);a.click();a.remove();
  setTimeout(()=>URL.revokeObjectURL(url),4000);
}
async function doExport(kind){
  if(!A.count()){toast("No leads to export yet",false);return}
  const rows=[HEAD,...exportRows()],day=new Date().toISOString().slice(0,10);
  try{
    if(kind==="csv")await saveFile(`keystrides-leads-${day}.csv`,"text/csv",csvBytes(rows));
    else await saveFile(`keystrides-leads-${day}.xlsx`,"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",await xlsxBytes(rows));
    toast(`${A.count()} ${A.count()===1?"lead":"leads"} exported`,false);
  }catch(e){console.error(e);toast("Export didn't finish. Please try again.",false)}
}
$i("sExpCsv").onclick=()=>doExport("csv");
$i("sExpXlsx").onclick=()=>doExport("xlsx");

window.KSIO={readFile,textToRows,buildLead,guessField,csvBytes,xlsxBytes,openImport,doExport,dateOf,range,stageOf};
})();
