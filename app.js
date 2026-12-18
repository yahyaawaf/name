"use strict";
const $ = id => document.getElementById(id);
const NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const enc = new TextEncoder(), dec = new TextDecoder();
const sign = (dv, p, v) => dv.setUint32(p,v,true);
const small = (dv,p,v) => dv.setUint16(p,v,true);
const crcTable = Uint32Array.from({length:256},(_,i)=>{for(let j=0;j<8;j++)i=(i&1)?0xedb88320^(i>>>1):i>>>1;return i>>>0;});
function crc32(bytes){let c=0xffffffff;for(const b of bytes)c=crcTable[(c^b)&255]^(c>>>8);return (c^0xffffffff)>>>0;}
class Zip {
  constructor(ab) {
    this.bytes=new Uint8Array(ab);this.view=new DataView(ab);this.entries=new Map();
    const v=this.view, n=this.bytes.length;let e=-1;
    for(let p=n-22;p>=Math.max(0,n-65557);p--){if(v.getUint32(p,true)===0x06054b50&&p+22+v.getUint16(p+20,true)===n){e=p;break;}}
    if(e<0)throw Error("الملف غير صالح أو ليس بصيغة XLSX.");
    const count=v.getUint16(e+10,true);let p=v.getUint32(e+16,true);let total=0;
    if(count===65535||p===0xffffffff||v.getUint16(e+4,true)!==0)throw Error("هذا النوع من الملفات المضغوطة غير مدعوم.");
    for(let i=0;i<count;i++){
      if(p+46>n||v.getUint32(p,true)!==0x02014b50)throw Error("بنية الملف غير صالحة.");
      const flags=v.getUint16(p+8,true),method=v.getUint16(p+10,true),time=v.getUint16(p+12,true),date=v.getUint16(p+14,true),crc=v.getUint32(p+16,true),csize=v.getUint32(p+20,true),size=v.getUint32(p+24,true),nl=v.getUint16(p+28,true),ex=v.getUint16(p+30,true),cl=v.getUint16(p+32,true),offset=v.getUint32(p+42,true);
      if(flags&1)throw Error("لا يمكن قراءة الملفات المحمية بكلمة مرور.");
      if(p+46+nl+ex+cl>n||offset+30>n||v.getUint32(offset,true)!==0x04034b50)throw Error("بنية الملف غير صالحة.");
      const name=dec.decode(this.bytes.subarray(p+46,p+46+nl)),start=offset+30+v.getUint16(offset+26,true)+v.getUint16(offset+28,true);
      if(start+csize>n)throw Error("بنية الملف غير صالحة.");
      total+=size; if(total>250*1024*1024)throw Error("حجم البيانات الداخلية للملف كبير جدًا.");
      this.entries.set(name,{name,method,time,date,crc,size,data:this.bytes.subarray(start,start+csize)});
      p+=46+nl+ex+cl;
    }
  }
  async read(name){
    const e=this.entries.get(name);
    if(!e)throw Error("جزء مطلوب من ملف Excel غير موجود.");
    if(e.method===0)return e.data;
    if(e.method!==8)throw Error("طريقة ضغط الملف غير مدعومة.");
    const stream=new Blob([e.data]).stream().pipeThrough(new DecompressionStream("deflate-raw"));
    const out=new Uint8Array(await new Response(stream).arrayBuffer());
    if(out.length!==e.size||crc32(out)!==e.crc)throw Error("تعذّر التحقق من سلامة الملف.");
    return out;
  }
  write(replacements){
    const pieces=[],central=[];let offset=0,cs=0;
    for(const e of this.entries.values()){
      const replacement=replacements.get(e.name);
      const data=replacement??e.data,method=replacement?0:e.method,size=replacement?data.length:e.size,crc=replacement?crc32(data):e.crc,n=enc.encode(e.name);
      let h=new Uint8Array(30+n.length),v=new DataView(h.buffer);
      sign(v,0,0x04034b50);small(v,4,20);small(v,6,0x800);small(v,8,method);small(v,10,e.time);small(v,12,e.date);sign(v,14,crc);sign(v,18,data.length);sign(v,22,size);small(v,26,n.length);h.set(n,30);pieces.push(h,data);
      const c=new Uint8Array(46+n.length),cv=new DataView(c.buffer);sign(cv,0,0x02014b50);small(cv,4,20);small(cv,6,20);small(cv,8,0x800);small(cv,10,method);small(cv,12,e.time);small(cv,14,e.date);sign(cv,16,crc);sign(cv,20,data.length);sign(cv,24,size);small(cv,28,n.length);sign(cv,42,offset);c.set(n,46);central.push(c);cs+=c.length;offset+=h.length+data.length;
    }
    const end=new Uint8Array(22),v=new DataView(end.buffer);sign(v,0,0x06054b50);small(v,8,central.length);small(v,10,central.length);sign(v,12,cs);sign(v,16,offset);
    return new Blob([...pieces,...central,end],{type:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"});
  }
}
const all=(node,name)=>Array.from(node.getElementsByTagNameNS("*",name));
const children=(node,name)=>Array.from(node.children).filter(e=>e.localName===name);
function parse(bytes){const doc=new DOMParser().parseFromString(dec.decode(bytes),"application/xml");if(doc.getElementsByTagName("parsererror").length)throw Error("تعذّر قراءة محتوى ملف Excel.");return doc;}
function resolve(base,target){const path=target.startsWith("/")?target.slice(1):base.substring(0,base.lastIndexOf("/")+1)+target;const parts=[];for(const s of path.split("/")){if(s==="..")parts.pop();else if(s!=="."&&s)parts.push(s);}return parts.join("/");}
function relationFile(path){return path.slice(0,path.lastIndexOf("/")+1)+"_rels/"+path.slice(path.lastIndexOf("/")+1)+".rels";}
function colNum(col){return [...col].reduce((n,c)=>n*26+c.charCodeAt(0)-64,0);}
function cellColumn(cell){return (cell.getAttribute("r")||"").match(/^[A-Z]+/i)?.[0]?.toUpperCase()||"";}
function cellValue(cell,strings){
  if(!cell)return "";
  const t=cell.getAttribute("t"),v=children(cell,"v")[0]?.textContent??"";
  if(t==="s")return strings[Number(v)]??"";
  if(t==="inlineStr")return all(children(cell,"is")[0]||cell,"t").map(e=>e.textContent).join("");
  return v;
}
function shortName(name,mode,compound){
  const clean=String(name).trim(); if(!clean)return {name:"",review:false};
  const words=clean.split(/\s+/u),parts=[];
  for(let i=0;i<words.length;i++){
    const w=words[i];if(compound&&/^(عبد|أبو|ابو|أبي|ابى|آل|Abdul|Abdel|Abd|Abu|Al)$/i.test(w)&&i+1<words.length){parts.push(w+" "+words[++i]);}else parts.push(w);
  }
  if(parts.length<3)return {name:clean,review:true};
  return {name:parts.length===3?parts.join(" "):(mode==="last"?[parts[0],parts[1],parts.at(-1)]:parts.slice(0,3)).join(" "),review:false};
}
function changeCell(cell,value,doc){
  for(const child of [...cell.children])if(["f","v","is"].includes(child.localName))child.remove();
  const create=n=>doc.createElementNS(cell.namespaceURI,cell.prefix?cell.prefix+":"+n:n);
  cell.setAttribute("t","inlineStr");const is=create("is"),t=create("t");t.setAttributeNS("http://www.w3.org/XML/1998/namespace","xml:space","preserve");t.textContent=value;is.append(t);cell.insertBefore(is,children(cell,"extLst")[0]||null);
}
let file=null,zip=null,strings=[],sheets=[],loadedSheet=null,rows=[],changes=[],loadId=0;
function option(value,label){const o=document.createElement("option");o.value=value;o.textContent=label;return o;}
function status(message,error=false){$("upload-status").textContent=message;$("upload-status").className="notice"+(error?" error":"");}
async function loadFile(f){
  const own=++loadId;file=null;zip=null;loadedSheet=null;rows=[];changes=[];$("settings").hidden=true;$("preview").hidden=true;$("upload-main").textContent="جارٍ قراءة الملف…";$("upload-sub").textContent=f.name;status("جارٍ قراءة أوراق العمل.");
  try{
    if(!/\.xlsx$/i.test(f.name))throw Error("يرجى اختيار ملف بصيغة XLSX. يمكن فتح XLS القديم في Excel وحفظه بصيغة XLSX.");
    if(f.size>50*1024*1024)throw Error("يرجى اختيار ملف أقل من 50 ميجابايت.");
    const z=new Zip(await f.arrayBuffer());const root=parse(await z.read("_rels/.rels")),office=all(root,"Relationship").find(x=>x.getAttribute("Type")?.endsWith("/officeDocument"));if(!office)throw Error("الملف ليس مصنف Excel صالحًا.");
    const wbPath=resolve("",office.getAttribute("Target"));const doc=parse(await z.read(wbPath)),rels=parse(await z.read(relationFile(wbPath)));
    const rel=all(rels,"Relationship"),str=rel.find(x=>x.getAttribute("Type")?.endsWith("/sharedStrings"));let st=[];
    if(str){const sd=parse(await z.read(resolve(wbPath,str.getAttribute("Target"))));st=all(sd,"si").map(si=>[...si.children].filter(x=>x.localName==="t"||x.localName==="r").flatMap(x=>x.localName==="t"?[x.textContent]:children(x,"t").map(n=>n.textContent)).join(""));}
    const sh=all(doc,"sheet").map(s=>{const id=s.getAttributeNS(NS_REL,"id")||Array.from(s.attributes).find(a=>a.localName==="id")?.value;const r=rel.find(x=>x.getAttribute("Id")===id&&x.getAttribute("Type")?.endsWith("/worksheet"));return r?{name:s.getAttribute("name"),path:resolve(wbPath,r.getAttribute("Target"))}:null;}).filter(Boolean);
    if(!sh.length)throw Error("لم يتم العثور على أي ورقة عمل قابلة للقراءة.");
    if(own!==loadId)return;file=f;zip=z;strings=st;sheets=sh;$("sheet").replaceChildren(...sh.map((s,i)=>option(String(i),s.name)));$("header").value=1;
    $("upload-main").textContent=f.name;$("upload-sub").textContent=(f.size/1024).toFixed(1)+" كيلوبايت • "+sh.length+" ورقة عمل";status("تم تحميل الملف بنجاح.");$("settings").hidden=false;await chooseSheet(own);
  }catch(e){if(own!==loadId)return;$("upload-main").textContent="تعذّر قراءة الملف";status(e.message||"حدث خطأ أثناء قراءة الملف.",true);}
}
let sheetId=0;
async function chooseSheet(own=loadId){
  const token=++sheetId,idx=Number($("sheet").value);loadedSheet=null;$("preview").hidden=true;
  try{
    const sheet=sheets[idx],path=sheet.path,doc=parse(await zip.read(path));if(token!==sheetId||own!==loadId)return;
    loadedSheet={sheet,path,doc};rows=all(doc,"sheetData").flatMap(sd=>children(sd,"row")).map((row,index)=>({index:Number(row.getAttribute("r"))||index+1,cells:new Map(children(row,"c").map(c=>[cellColumn(c),c]).filter(([k])=>k))}));
    if(!rows.length){status("ورقة العمل المحددة فارغة.",true);$("arabic").replaceChildren();$("english").replaceChildren();return;}
    status("تم تحميل الملف بنجاح.");updateColumns();
  }catch(e){if(token===sheetId&&own===loadId)status(e.message,true);}
}
function updateColumns(){
  if(!loadedSheet)return;
  const h=Math.max(0,Math.floor(Number($("header").value)||0));const head=rows.find(r=>r.index===h);
  const cols=[...new Set(rows.flatMap(r=>[...r.cells.keys()]))].filter(c=>rows.some(r=>cellValue(r.cells.get(c),strings).trim())).sort((a,b)=>colNum(a)-colNum(b));
  const scores=cols.map(c=>{
    const label=cellValue(head?.cells.get(c),strings).trim(),samples=rows.filter(r=>r.index>h).slice(0,100).map(r=>cellValue(r.cells.get(c),strings)).filter(Boolean);
    const ar=(/عربي|العربية|العربي|arabic/i.test(label)?100:0)+samples.filter(v=>/\p{Script=Arabic}/u.test(v)).length;
    const en=(/انجليزي|إنجليزي|الإنجليزية|الانجليزية|english|latin/i.test(label)?100:0)+samples.filter(v=>/[a-z]/i.test(v)&&!/[\p{Script=Arabic}]/u.test(v)).length;
    return {c,label,ar,en};
  });
  const a=[...scores].sort((x,y)=>y.ar-x.ar)[0]?.c||"",e=[...scores].filter(x=>x.c!==a).sort((x,y)=>y.en-x.en)[0]?.c||"";
  for(const id of ["arabic","english"]){$(id).replaceChildren(option("","اختاري العمود"),...scores.map(c=>option(c.c,c.c+(c.label?" — "+c.label:""))));}
  $("arabic").value=a;$("english").value=e;refresh();
}
function refresh(){
  if(!loadedSheet)return;
  const a=$("arabic").value,e=$("english").value,h=Math.max(0,Math.floor(Number($("header").value)||0)),mode=document.querySelector('[name=mode]:checked').value,compound=$("compound").checked;
  $("preview").hidden=false;$("download-status").textContent="";changes=[];
  if(!a||!e||a===e){$("download").disabled=true;$("preview-count").textContent="حدّدي عمودين مختلفين للأسماء.";["rows-count","changed-count","review-count"].forEach(id=>$(id).textContent="0");$("table").replaceChildren();$("review-note").textContent="";return;}
  const preview=[];let review=0,total=0;
  for(const r of rows){if(r.index<=h)continue;const ac=r.cells.get(a),ec=r.cells.get(e);const beforeA=cellValue(ac,strings),beforeE=cellValue(ec,strings);if(!beforeA.trim()&&!beforeE.trim())continue;
    total++;const ar=shortName(beforeA,mode,compound),en=shortName(beforeE,mode,compound);
    if(ar.review)review++;if(en.review)review++;
    if(ac&&beforeA.trim()&&ar.name!==beforeA)changes.push({cell:ac,value:ar.name});
    if(ec&&beforeE.trim()&&en.name!==beforeE)changes.push({cell:ec,value:en.name});
    if(preview.length<12)preview.push({index:r.index,beforeA,beforeE,ar,en});
  }
  $("rows-count").textContent=total;$("changed-count").textContent=changes.length;$("review-count").textContent=review;$("download").disabled=total===0;$("preview-count").textContent="عرض "+preview.length+" من "+total+" صفًا. تُطبّق التعديلات على جميع الصفوف.";
  $("table").replaceChildren(...preview.map(r=>{const tr=document.createElement("tr");const values=[[r.index,""],[r.beforeA,""],[r.ar.name,"after "+(r.ar.review?"review":"")],[r.beforeE,""],[r.en.name,"after "+(r.en.review?"review":"")]];for(const [val,cls]of values){const td=document.createElement("td");td.textContent=String(val||"—");td.className=cls;td.dir=typeof val==="string"?"auto":"rtl";tr.append(td);}return tr;}));
  $("review-note").textContent=review?"الأسماء المظللة بلونٍ ذهبي في المعاينة تتكون من أقل من ثلاثة أجزاء، وتبقى كما هي.":"سيُعدّل العمودان المختاران في نفس ملف المصنف، دون تغيير الأعمدة الأخرى.";
}
async function download(){
  if(!file||!loadedSheet||$("download").disabled)return;
  const button=$("download");button.disabled=true;$("download-status").textContent="جارٍ إنشاء النسخة المعدّلة…";
  try{
    const doc=loadedSheet.doc.cloneNode(true);const copied=new Map(all(doc,"sheetData").flatMap(sd=>all(sd,"c")).map(c=>[c.getAttribute("r"),c]));for(const c of changes){const cell=copied.get(c.cell.getAttribute("r"));if(cell)changeCell(cell,c.value,doc);}
    const replacements=changes.length?new Map([[loadedSheet.path,enc.encode(new XMLSerializer().serializeToString(doc))]]):new Map();const blob=zip.write(replacements),url=URL.createObjectURL(blob),a=document.createElement("a");a.href=url;a.download=file.name.replace(/\.xlsx$/i,"")+"_أسماء_ثلاثية.xlsx";document.body.append(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(url),60000);$("download-status").textContent="تم تجهيز ملف Excel المعدّل للتنزيل.";$("download-status").className="notice success";
  }catch(e){$("download-status").textContent=e.message;$("download-status").className="notice error";}finally{button.disabled=false;}
}
$("file").addEventListener("change",e=>{const f=e.target.files[0];if(f)loadFile(f);e.target.value="";});
for(const event of ["dragenter","dragover"]) $("dropzone").addEventListener(event,e=>{e.preventDefault();$("dropzone").classList.add("dragging");});
for(const event of ["dragleave","drop"]) $("dropzone").addEventListener(event,e=>{e.preventDefault();$("dropzone").classList.remove("dragging");});
$("dropzone").addEventListener("drop",e=>{const f=e.dataTransfer.files[0];if(f)loadFile(f);});
$("sheet").addEventListener("change",()=>chooseSheet());$("header").addEventListener("change",updateColumns);
for(const id of ["arabic","english","compound"])$(id).addEventListener("change",refresh);
document.querySelectorAll("[name=mode]").forEach(x=>x.addEventListener("change",refresh));
$("download").addEventListener("click",download);$("reset").addEventListener("click",()=>$("file").click());
