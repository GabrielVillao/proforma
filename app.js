/* FumigaDocs 2.9 — BL completo visible; factura por lote sin bloqueo cruzado. */
'use strict';
const $ = id => document.getElementById(id);
const NS='http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const FIELD_META=[
 {cell:'A7',label:'Commodity',source:'Wooden Products · editable'},
 {cell:'C7',label:'Volumen (m³)',source:'Factura / BL'},
 {cell:'E7',label:'Peso bruto',source:'Factura / BL'},
 {cell:'I7',label:'Número de paneles',source:'Factura del lote / soporte por contenedor'},
 {cell:'J7',label:'Lote',source:'Factura / BL'},
 {cell:'K7',label:'Número de contenedor',source:'BL'},
 {cell:'M7',label:'Lugar de fumigación',source:'Confirmar'},
 {cell:'A10',label:'Puerto de destino',source:'BL'},
 {cell:'C10',label:'Puerto de carga',source:'BL'},
 {cell:'E10',label:'País exportador',source:'BL'},
 {cell:'I10',label:'País importador',source:'BL'},
 {cell:'J10',label:'Exportador',source:'BL'},
 {cell:'L10',label:'Importador',source:'BL; verificar'}
];
let invoiceFile=null,blFile=null,invoiceInfo=null,blInfo=null,shipments=[],selectedShipment=null,seenCertificates=new Set();
let extractionWarnings=[];
const values={};const escapeHtml=s=>String(s??'').replace(/[&<>"']/g,ch=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[ch]));
const clean=s=>String(s??'').replace(/\s+/g,' ').trim();
const match=(s,re)=>{let v=String(s??'').match(re);return v?clean(v[1]??v[0]):''};
const uniq=arr=>[...new Set(arr.filter(Boolean))];
const lotList=s=>uniq(String(s||'').toUpperCase().split(/[,;\s]+/).map(x=>x.trim()).filter(Boolean));
const fmtLot=s=>lotList(s).join(', ');
const textDate=iso=>{if(!/^\d{4}-\d\d-\d\d$/.test(iso))return '';let [y,m,d]=iso.split('-').map(Number),dt=new Date(Date.UTC(y,m-1,d));return dt.getUTCFullYear()===y&&dt.getUTCMonth()===m-1&&dt.getUTCDate()===d?`${d}/${['January','February','March','April','May','June','July','August','September','October','November','December'][m-1]}/${y}`:''};
const pdfDate=iso=>{let [y,m,d]=iso.split('-').map(Number);return `${m}/${d}/${y}`};
const numberValue=s=>{s=(String(s||'').trim().match(/^-?[\d.,\s]+/)||[''])[0].replace(/\s/g,'');if(s.includes('.')&&s.includes(',')){s=s.lastIndexOf('.')>s.lastIndexOf(',')?s.replace(/,/g,''):s.replace(/\./g,'').replace(',','.')}else if(s.includes(',')){let p=s.split(',');s=p[p.length-1].length===3?s.replace(/,/g,''):s.replace(',','.')}return Number(s)||0};
// En volumen, la coma con 3 decimales suele significar 61,900 = 61.9 m³.
// No aplicar esta regla a pesos o cantidades: 10,550 kg son 10 550 kg.
const volumeValue=raw=>{
 const part=(String(raw||'').trim().match(/^-?[\d.,\s]+/)||[''])[0].replace(/\s/g,'');
 const m=part.match(/^(\d{1,3}),(\d{3})$/);
 if(m && Number(m[1])>1) return Number(m[1]+'.'+m[2]);
 return numberValue(raw);
};
const grossFormat=n=>n?`${Number(n).toFixed(2)} Kg`:'';
const volumeFormat=n=>n?`${Number(n).toFixed(2).replace('.',',')} m3`:'';
const panelsCount=s=>Number(String(s||'').replace(/[^0-9]/g,''))||0;
const formatPanels=n=>n?new Intl.NumberFormat('de-DE',{maximumFractionDigits:0}).format(Number(n)):'';
function status(message,kind='neutral'){$('status').hidden=false;$('status').className=`notice ${kind}`;$('status').textContent=message}
function readyLibrary(){if(!window.pdfjsLib)throw Error('PDF.js no está disponible. Comprueba tu conexión a internet y vuelve a cargar.');}
function bindFile(kind){const isInvoice=kind==='invoice',fileInput=$(kind+'File'),drop=$(kind+'Drop'),btn=$(kind+'Button'),label=$(kind+'Label');
 const acceptFile=f=>{if(!f)return;if(!(/\.pdf$/i.test(f.name)||f.type==='application/pdf')){status('Selecciona un archivo PDF.','bad');return}if(f.size>20*1024*1024){status('Máximo 20 MB por documento.','bad');return}if(isInvoice)invoiceFile=f;else blFile=f;label.textContent=f.name;drop.classList.add('selected');$('editor').hidden=true;status('Archivo seleccionado.');};
 fileInput.addEventListener('change',e=>acceptFile(e.target.files?.[0]));drop.addEventListener('click',e=>{if(e.target!==fileInput&&e.target!==btn)fileInput.click()});btn.addEventListener('click',()=>fileInput.click());
 drop.addEventListener('dragover',e=>{e.preventDefault();drop.classList.add('drag-over')});drop.addEventListener('dragleave',()=>drop.classList.remove('drag-over'));drop.addEventListener('drop',e=>{e.preventDefault();drop.classList.remove('drag-over');acceptFile(e.dataTransfer.files?.[0])});
}
bindFile('invoice');bindFile('bl');
async function readPdf(file,kind){readyLibrary();const buffer=await file.arrayBuffer();const task=pdfjsLib.getDocument({data:new Uint8Array(buffer)});const pdf=await task.promise;
 const pageTexts=[],pageItems=[];const pageCount=Math.min(8,pdf.numPages);
 for(let i=1;i<=pageCount;i++){
  const page=await pdf.getPage(i),content=await page.getTextContent();let raw=content.items.map(it=>it.str||'').join(' ');
  pageItems.push(content.items.filter(it=>clean(it.str)).map(it=>({str:it.str,x:it.transform?.[4]||0,y:it.transform?.[5]||0,width:it.width||0,page:i}))); 
  if(clean(raw).length<75){
   if(!window.Tesseract)throw Error('Este PDF parece escaneado y la biblioteca OCR no está disponible.');
   status(`Reconociendo imagen (${kind}: página ${i}). Puede tardar unos segundos…`);
   let viewport=page.getViewport({scale:2});let canvas=document.createElement('canvas');canvas.width=viewport.width;canvas.height=viewport.height;
   await page.render({canvasContext:canvas.getContext('2d',{willReadFrequently:true}),viewport}).promise;
   let result=await Tesseract.recognize(canvas,'eng');raw=result.data.text||'';canvas.width=canvas.height=0;
  }
  pageTexts.push(raw);
 }
 if(!pageTexts.some(t=>clean(t).length>30))throw Error(`No se pudo leer el ${kind}. Verifica la calidad del PDF.`);
 if(pdf.numPages>8)status(`Se analizaron las primeras 8 páginas del ${kind}. Verifica que los datos relevantes estén allí.`);
 await task.destroy();return {text:pageTexts.join('\n'),pageItems};
}
/* Las reglas se basan en etiquetas, no en nombres de proveedores, países o puertos específicos. */
const labelValue=(s,pattern,next=/\b(?:TOTAL|PESO|GROSS|PA[IÍ]S|COUNTRY|NANDINA|HS\s*CODE|PUERTO|PORT|LOT(?:E)?|BATCH|CONTAINER|CONTENEDOR|FACTURA|INVOICE|NOTIFY|SHIPPER|CONSIGNEE)\b/i)=>{
 let m=s.match(pattern);if(!m)return '';
 let tail=s.slice(m.index+m[0].length,m.index+m[0].length+110).replace(/^\s*[:#\-–]\s*/, '');
 let cut=tail.search(next);if(cut>1)tail=tail.slice(0,cut);
 return clean(tail).replace(/[\s.,;:\-]+$/,'');
};
const LOT_RE=/\b(?:LOT(?:E)?|BATCH)\s*(?:N\s*[°ºo.]?|NO\.?|NUMBER|#)?\s*[:#-]?\s*([A-Z0-9][A-Z0-9/-]{2,24})\b/gi;
const shortPort=s=>clean(s).replace(/\s*,\s*[A-ZÁÉÍÓÚÑ ]{3,30}$/,'').replace(/\s+(?:FINAL DESTINATION|PLACE OF DELIVERY).*$/i,'').trim();
function extractPort(s,type){
 let pattern=type==='loading'?/\b(?:PORT\s+OF\s+LOADING|PUERTO\s+DE\s+(?:CARGA|EMBARQUE))\s*:?/i:/\b(?:PORT\s+OF\s+DISCHARGE|PUERTO\s+DE\s+(?:LLEGADA|DESTINO|DESCARGA))\s*:?/i;
 let m=s.match(pattern);if(!m)return '';
 let t=s.slice(m.index+m[0].length,m.index+m[0].length+100);
 t=t.split(/\b(?:FINAL\s+DESTINATION|PLACE\s+OF\s+DELIVERY|CONTAINER|CONTENEDOR|SHIPPER|CONSIGNEE|PORT\s+OF|PUERTO\s+DE|N[°º]\s*OF|TOTALS|FREIGHT|EXPORT|IMPORT|PA[IÍ]S|COUNTRY)\b/i)[0];
 return shortPort(t);
}
function extractCountry(s,kind){
 let p=kind==='export'?/\b(?:EXPORTING\s+COUNTRY|COUNTRY\s+OF\s+ORIGIN|PA[IÍ]S\s+(?:EXPORTADOR|DE\s+ORIGEN))\s*[:#-]?\s*([A-ZÁÉÍÓÚÑ ]{2,35})/i:/\b(?:IMPORTING\s+COUNTRY|COUNTRY\s+OF\s+DESTINATION|PA[IÍ]S\s+DE\s+DESTINO(?:\s+FINAL)?)\s*[:#-]?\s*([A-ZÁÉÍÓÚÑ ]{2,35})/i;
 let result=match(s,p);return clean(result.replace(/\b(?:TOTAL|NANDINA|PORT|PUERTO|SHIPPING|CONTAINER|CONTENEDOR|LOTE|LOT)\b.*$/i,''));
}
function orgAfter(s,header,stop){
 let start=s.search(header);if(start<0)return '';
 let piece=s.slice(start,Math.min(s.length,start+600));let end=piece.search(stop);
 if(end>header.source.length)piece=piece.slice(0,end);
 let lines=piece.split(/\n+/).map(clean).filter(Boolean);
 // Si la extracción conserva saltos de línea, preferir una línea que tenga nombre comercial.
 const legal=/\b(?:LLC|L\.?T\.?D\.?|LIMITED|INC\.?|CORP(?:ORATION)?|S\.?A\.?|C[IÍ]A\.?\s*LTDA\.?|GMBH|SAS|PVT\.?\s*LTD\.?)\b/i;
 let found=lines.slice(0,11).find((l,i)=>i>0&&legal.test(l)&&!/(?:BILL\s+OF\s+LADING|\bMBL\b|\bNO\.?)\s*[:#]?/i.test(l));
 if(found)return found.split(/,\s*(?:[A-Z][A-Z ]{4,})$/i)[0];
 let inline=piece.replace(header,'').replace(/^\s*[:#-]\s*/,'');
 let legalInline=inline.match(/\b([A-Z][A-Z0-9&.'\- ]{2,100}?\s+(?:LLC|LTD\.?|LIMITED|INC\.?|CORP(?:ORATION)?|S\.?A\.?|GMBH))\b/i);
 if(legalInline){let name=clean(legalInline[1]);name=name.replace(/^.*\b(?:MBL\s+NO\.?|BILL\s+OF\s+LADING\s+NO\.?)\s*\S+\s*/i,'');return name}
 return '';
}
function partyByHeader(s,regex){
 let m=s.match(regex);if(!m)return '';
 let chunk=s.slice(m.index+m[0].length,m.index+m[0].length+180).replace(/^\s*[:#-]\s*/, '');
 chunk=chunk.split(/\b(?:SURVEY|DIST(?:RICT)?\s*[:.]|ADDRESS|PORT\s+OF|PLACE\s+OF|NOTIFY\s+PARTY|CONSIGNEE|SHIPPER|OCEAN\s+VESSEL|TEL\.?|GSTIN|IMPORTER|EXPORTER)\b/i)[0];
 let line=clean(chunk.split(/\n/).find(line=>clean(line))||'').replace(/[,;\s]+$/,'').replace(/^(?:NAME\s*[:#]\s*)/i,'').trim();let duplicate=line.match(/^(.+?),\s*\1$/i);return duplicate?duplicate[1]:line;
}
function invoiceParse(text){
 let s=clean(text),lotMatches=[...s.matchAll(LOT_RE)],lots=uniq(lotMatches.map(x=>x[1].toUpperCase()));
 const grab=(part,type)=>type==='panels'?match(part,/\b(?:TOTAL\s+(?:DE\s+)?PANELES|TOTAL\s+PANELS|NUMBER\s+OF\s+PANELS|NO\.?\s+OF\s+PANELS)\s*[:#-]?\s*([\d.,]+)/i)
  :type==='vol'?match(part,/\b(?:TOTAL\s*M\s*[³3]|TOTAL\s*CBM|VOLUM(?:EN|E)(?:\s+TOTAL)?(?:\s*(?:M\s*[³3]|CBM))?|MEASUREMENT)\s*[:#-]?\s*([\d.,]+)/i)
  :match(part,/\b(?:TOTAL\s+)?(?:PESO\s+BRUTO|GROSS\s+WEIGHT|GROSS\s+WT\.?|G\.?\s*W\.?)\s*[:#-]?\s*([\d.,]+)/i);
 const perLot={};
 lotMatches.forEach((m,i)=>{
  const part=s.slice(m.index+m[0].length,lotMatches[i+1]?.index??s.length);
  const panels=grab(part,'panels'),volume=grab(part,'vol'),gross=grab(part,'gross');
  const id=m[1].toUpperCase();perLot[id]={panels:panels?panelsCount(panels):'',volume:volume?volumeValue(volume):'',gross:gross?numberValue(gross):''};
 });
 const panels=grab(s,'panels'),vol=grab(s,'vol'),gross=grab(s,'gross');
 const dest=extractPort(s,'destination');
 return {text,lots,lot:lots.length===1?lots[0]:'',perLot,
  panels:lots.length===1&&panels?panelsCount(panels):'',volume:lots.length===1&&vol?volumeValue(vol):'',gross:lots.length===1&&gross?numberValue(gross):'',
  destination:dest,country:extractCountry(s,'import')};
}
// PDF.js conserva coordenadas incluso cuando su texto extraído desordena columnas.
// Recuperar datos EN LA MISMA FILA del contenedor y el lote situado debajo de él.
function layoutForContainers(pageItems){
 const out=new Map();
 for(const items of pageItems||[]){
  const sorted=[...items].sort((a,b)=>b.y-a.y||a.x-b.x);
  const containers=sorted.flatMap(it=>[...it.str.matchAll(/\b[A-Z]{3}[UJZ]\s*\d{7}\b/g)].map(m=>({id:m[0].replace(/\s/g,'').toUpperCase(),x:it.x,y:it.y,page:it.page})));
  for(let i=0;i<containers.length;i++){
   const c=containers[i],next=containers.slice(i+1).find(x=>x.y<c.y-4),minY=next?next.y+4:c.y-65;
   const same=items.filter(it=>Math.abs(it.y-c.y)<4.5).sort((a,b)=>a.x-b.x);
   const row=same.map(it=>it.str).join(' ');
   const kg=match(row,/([\d.,]+)\s*(?:KG|KGS)\b/i);
   const vol=match(row,/([\d.,]+)\s*(?:m\s*[³3]|CBM)(?=\s|$|[,;])/i);
   const lower=items.filter(it=>it.y<c.y-3&&it.y>=minY).sort((a,b)=>b.y-a.y||a.x-b.x);
   const lines=[];
   for(const it of lower){let l=lines.find(l=>Math.abs(l.y-it.y)<3.0);if(!l){l={y:it.y,items:[]};lines.push(l)}l.items.push(it)}
   const nearby=lines.map(l=>l.items.sort((a,b)=>a.x-b.x).map(x=>x.str).join(' ')).join(' ');
   const lots=uniq([...nearby.matchAll(LOT_RE)].map(m=>m[1].toUpperCase()));
   out.set(c.id,{gross:kg?numberValue(kg):'',volume:vol?volumeValue(vol):'',lots});
  }
 }
 return out;
}
function blParse(text,pageItems=[]){
 const s=clean(text),layout=layoutForContainers(pageItems),found=[...s.matchAll(/\b[A-Z]{3}[UJZ]\s*\d{7}\b/g)];
 const first=new Map();found.forEach(m=>{const id=m[0].replace(/\s+/g,'').toUpperCase();if(!first.has(id))first.set(id,m.index)});
 const ids=[...first.keys()],lotMatches=[...s.matchAll(LOT_RE)],lotIds=uniq(lotMatches.map(m=>m[1].toUpperCase()));
 const totalGross=match(s,/\b(?:GROSS\s+WEIGHT)\s+(?:MEASUREMENT\s+)?([\d.,]+)\s*KG/i);
 // Totales de toda la carga NO pertenecen a un contenedor particular.
 const totalVolText=match(s,/\b(?:TOTALS?|TOTAL\s+MEASUREMENT)\b.{0,115}?([\d.,]+)\s*(?:m\s*[³3]|CBM)(?=\s|$|[,;])/i)
   ||match(s,/\bGROSS\s+WEIGHT\s+MEASUREMENT\b.{0,85}?[\d.,]+\s*KG\s+([\d.,]+)\s*(?:m\s*[³3]|CBM)(?=\s|$|[,;])/i);
 const totalVolume=totalVolText?volumeValue(totalVolText):0;
 const rows=ids.map((id,i)=>{
  const pos=first.get(id),next=ids.length>i+1?first.get(ids[i+1]):s.length;
  // Solo admitir vínculos próximos y locales; NO buscar un lote lejano al final del BL.
  const piece=s.slice(pos+id.length,Math.min(next,pos+id.length+430));
  const lotFound=[...piece.matchAll(LOT_RE)].map(x=>x[1].toUpperCase());
  const near=layout.get(id);
  const explicit=near?.lots.length?near.lots:uniq(lotFound);
  // Metadatos a nivel contenedor: la cabecera/total del BL nunca se usa aquí.
  const close=s.slice(pos+id.length,Math.min(next,pos+id.length+155));
  const kg=match(close,/([\d.,]+)\s*(?:KG|KGS|KILOGRAMS?)\b/i);
  const cbm=match(close,/([\d.,]+)\s*(?:m\s*[³3]|CBM)(?=\s|$|[,;])/i);
  return {id,lot:explicit.join(', '),lots:explicit,
   suggested:[],gross:near?.gross|| (kg?numberValue(kg):''),volume:near?.volume|| (cbm?volumeValue(cbm):''),
   association:near?.lots.length?'layout':explicit.length?'text':'unresolved',confirmed:false};
 });
 // 249 m³ puede ser la suma de 4 contenedores de 62,25: NO prellenar como volumen individual.
 // Por seguridad, tampoco atribuir >100 m³ a un contenedor convencional sin revisar.
 if(ids.length>1){
  rows.forEach(row=>{
   const vol=Number(row.volume)||0;
   if(vol>0 && ((totalVolume>0 && Math.abs(vol-totalVolume)<.015) || vol>100)){
    row.volumeEvidence=vol;
    row.volume='';
    row.volumeAmbiguous=true;
   }
  });
 }
 // Si la página de continuación contiene exactamente un lote pendiente y queda
 // exactamente un contenedor sin lote, PROPONERLO, sin confirmarlo automáticamente.
 const claimed=new Set(rows.flatMap(r=>r.lots));
 const remaining=lotIds.filter(l=>!claimed.has(l));
 const unassigned=rows.filter(r=>!r.lots.length);
 if(remaining.length===1&&unassigned.length===1&&/CONTINUATION\s+PAGE/i.test(s)){
  const r=unassigned[0];r.lot=remaining[0];r.lots=[remaining[0]];r.association='continuation';
 }else if(remaining.length===unassigned.length&&remaining.length>0){
  // Propuesta visual únicamente: un orden igual NO acredita vinculación documental.
  unassigned.forEach((r,i)=>{r.suggested=[remaining[i]];r.association='suggestion'});
 }
 let exporter=orgAfter(text,/\bSHIPPER\s*:/i,/\bCONSIGNEE\s*:/i)||orgAfter(text,/\bEXPORTER\s*:/i,/\bIMPORTER\s*:/i);
 let importer=partyByHeader(text,/\bIMPORTER(?:\s+NAME)?\s*:/i),importerSource=importer?'Importer':'';
 // En DSV la etiqueta es "Consigned to order of", en otros BL es "CONSIGNEE".
 if(!importer){let candidate=partyByHeader(text,/\bConsigned\s+to\s+order\s+of\b/i);
  if(candidate&&!/\b(BANK|BANCO|TO\s+ORDER)\b/i.test(candidate)){importer=candidate;importerSource='Consignee'}}
 if(!importer){let candidate=partyByHeader(text,/\bNOTIFY\s+PARTY\s*2\s*:/i);
  if(candidate&&!/\b(BANK|BANCO|TO\s+ORDER)\b/i.test(candidate)){importer=candidate;importerSource='Notify Party 2'}}
 let loading=extractPort(s,'loading'),destination=extractPort(s,'destination');
 let exporting=extractCountry(s,'export'),importing=extractCountry(s,'import');
 // Ruta declarada en la descripción de mercancías: es más precisa cuando
 // el BL dispone las etiquetas/valores de los puertos en columnas separadas.
 const route=s.match(/\bSHIPMENT\s+OF\s+GOODS\s+FROM\s+(.{3,85}?)\s+TO\s+(.{3,90}?)(?=\s+(?:TOTALS|\d+\s*X\s*40|STC\b|CONTAINER\b|BALSA\b|SHP\b))/i);
 if(route){
  const place=x=>clean(x.replace(/,\s*(?:ECUADOR|INDIA|USA|UNITED STATES|CHINA|PERU|BRASIL|BRAZIL)\s*$/i,''));
  loading=place(route[1]);destination=place(route[2]);
  const c1=match(route[1],/,\s*(ECUADOR|INDIA|USA|UNITED STATES|CHINA|PERU|BRASIL|BRAZIL)\s*$/i);
  const c2=match(route[2],/,\s*(ECUADOR|INDIA|USA|UNITED STATES|CHINA|PERU|BRASIL|BRAZIL)\s*$/i);
  if(!exporting&&c1)exporting=c1;
  if(!importing&&c2)importing=c2;
 }
 if(!exporter){exporter=match(clean(text),/\bSHIPPER\s+(?:COPY\s+)?B\/L\s+No\.\s+([A-Z][A-Z0-9 ,.&'-]{3,90}?\b(?:LIMITED|LLC|LTD\.?))\b/i);}

 function countryAfterPort(port){let pos=s.indexOf(port);if(pos<0)return '';let frag=s.slice(pos+port.length,pos+port.length+42);let c=frag.match(/^\s*,\s*([A-ZÁÉÍÓÚÑ][A-ZÁÉÍÓÚÑ ]{2,30})/i);return c?clean(c[1].split(/\b(?:CONTAINER|PORT|TOTALS|FINAL|PLACE|TO|FREIGHT)\b/i)[0]):''}
 if(!exporting&&loading)exporting=countryAfterPort(loading);
 if(!importing&&destination)importing=countryAfterPort(destination);
 return {text,shipments:rows,loading,destination,exporting,importing,exporter:clean(exporter),importer:clean(importer),importerSource,lots:lotIds,totalGross:totalGross?numberValue(totalGross):'',totalVolume};
}
function detailForShipment(item){
 if(!item)return null;
 const all=item.lots||[],invoiceLots=invoiceInfo?.lots||[];
 if(!all.length||!all.every(l=>invoiceLots.includes(l)))return null;
 // Un lote repartido en varios contenedores no hereda el total completo de la factura.
 if(all.some(l=>shipments.filter(r=>r.lots.includes(l)).length>1))return null;
 const entries=all.map(l=>invoiceInfo.perLot?.[l]||{});
 const sum=key=>entries.every(e=>Number(e[key])>0)?entries.reduce((a,e)=>a+Number(e[key]),0):'';
 return {panels:sum('panels'),volume:sum('volume'),gross:sum('gross')};
}
function renderAssociations(){
 const panel=$('associationPanel'),body=$('associationRows');
 body.replaceChildren();panel.hidden=!shipments.length;
 for(let i=0;i<shipments.length;i++){
  const row=shipments[i],tr=document.createElement('tr');
  const id=document.createElement('td');id.textContent=row.id||'No detectado';
  const spec=document.createElement('td');spec.textContent=[row.volume?volumeFormat(row.volume):'Volumen por confirmar',row.gross?grossFormat(row.gross):'Peso por confirmar'].join(' · ');
  const edit=document.createElement('td'),input=document.createElement('input');
  input.type='text';input.value=fmtLot(row.lots.join(', '));input.placeholder='Ej.: 26186, 26187';input.setAttribute('aria-label','Lotes del contenedor '+row.id);
  const hint=document.createElement('small');
  if(row.suggested?.length)hint.textContent='Propuesta por orden: '+row.suggested.join(', ')+' (no asignada).';
  else if(row.association==='continuation')hint.textContent='Propuesto desde página de continuación; comprueba el documento.';
  else if(row.association==='layout')hint.textContent='Detectado en la fila del BL; confirma con el documento.';
  else if(row.association==='text')hint.textContent='Detectado en el bloque del contenedor; confirma con el BL.';
  else hint.textContent='Sin relación inequívoca. Introduce los lotes del BL.';
  edit.append(input,hint);
  const checked=document.createElement('td'),label=document.createElement('label'),checkbox=document.createElement('input');
  checkbox.type='checkbox';checkbox.checked=!!row.confirmed;checkbox.setAttribute('aria-label','Confirmar asociación para '+row.id);
  label.append(checkbox,document.createTextNode(' Revisado'));checked.append(label);
  const done=()=>{row.confirmed=false;checkbox.checked=false;row.overrides={};row.lots=lotList(input.value);row.lot=row.lots.join(', ');row.association='manual';refreshShipmentSelector(i)};
  input.addEventListener('input',done);
  checkbox.addEventListener('change',()=>{row.confirmed=checkbox.checked;refreshShipmentSelector(i)});
  tr.append(id,edit,spec,checked);body.append(tr);
 }
}
function refreshShipmentSelector(changedIndex){
 const sel=$('shipment'),index=selectedShipment?shipments.indexOf(selectedShipment):-1;
 if(shipments.length>1){sel.innerHTML='';sel.add(new Option('Selecciona el contenedor…',''));
  shipments.forEach((x,i)=>sel.add(new Option(`${x.id||'Contenedor sin identificar'} · Lote(s): ${x.lots.join(', ')||'pendiente'}${x.gross?' · '+x.gross+' kg':''}${x.confirmed?' ✓':''}`,String(i))));
  sel.value=index>=0?String(index):'';
 }
 if(changedIndex===index||shipments.length===1)presentShipment(selectedShipment||shipments[0]);
}
function presentShipment(item){
 selectedShipment=item;
 const d=detailForShipment(item),selectedLots=item?.lots||[],invoiceLots=invoiceInfo?.lots||[];
 const sameInvoice=!!d;
 const sharedLot=selectedLots.some(l=>shipments.filter(x=>x.lots.includes(l)).length>1);
 const v={};
 v.A7=values.A7||'Wooden Products';
 v.C7=item?.overrides?.C7??volumeFormat(d?.volume||item?.volume||'');
 v.E7=item?.overrides?.E7??grossFormat(d?.gross||item?.gross||'');
 v.I7=item?.overrides?.I7??(d?.panels?formatPanels(d.panels):'');
 v.J7=selectedLots.join(', ');
 v.K7=item?.id||'';
 v.M7=values.M7||'Container';
 v.A10=values.A10||blInfo?.destination||invoiceInfo?.destination||'';
 v.C10=values.C10||blInfo?.loading||'';
 v.E10=values.E10||blInfo?.exporting||'';
 v.I10=values.I10||blInfo?.importing||invoiceInfo?.country||'';
 v.J10=values.J10||blInfo?.exporter||'';
 v.L10=values.L10||blInfo?.importer||'';
 Object.assign(values,v);
 FIELD_META.forEach(f=>{let input=$('input_'+f.cell);if(input)input.value=values[f.cell]||''});
 let warn=[...extractionWarnings];
 if(item&&!item.confirmed)warn.push('Antes de emitir, marca «Revisado» para la relación contenedor–lote de la tabla.');
 if(item?.association==='continuation')warn.push('La asociación del último lote se propuso desde una página de continuación. Verifica el original.');
 if(item?.association==='suggestion')warn.push('No se asignaron los lotes por orden: confirma la correspondencia en la tabla superior.');
 if(selectedLots.length>1)warn.push('Este contenedor tiene varios lotes. Verifica que factura y certificado cubren el conjunto.');
 if(sharedLot)warn.push('Un lote está repartido entre varios contenedores: NO se copian los totales de la factura a cada contenedor. Introduce paneles, peso y volumen comprobados para ESTE contenedor.');
 if(selectedLots.length&&invoiceLots.length&&!selectedLots.every(x=>invoiceLots.includes(x)))warn.push('Factura por lote: la factura cargada corresponde a otro lote. Se muestran datos del BL para este contenedor; los paneles deberán confirmarse con documentación de su lote.');
 if(sameInvoice&&d.gross&&item?.gross&&Math.abs(d.gross-item.gross)>.015)warn.push(`Peso bruto discrepante: factura ${d.gross} kg; BL ${item.gross} kg.`);
 if(sameInvoice&&d.volume&&item?.volume&&Math.abs(d.volume-item.volume)>.015)warn.push(`Volumen discrepante: factura ${d.volume} m³; BL ${item.volume} m³.`);
 if(item?.volumeAmbiguous)warn.push(`El BL muestra ${item.volumeEvidence} m³ cerca del contenedor, pero puede ser un TOTAL o un dato incompatible con un solo contenedor. NO se ha usado automáticamente.`);
 if(item && !d?.panels && selectedLots.length)warn.push('Número de paneles: no se extrajo ese dato para este lote; complétalo con documentación o un registro del lote seleccionado, nunca con otra factura.');
 if(blInfo?.importerSource==='Notify Party 2')warn.push('Importador tomado de Notify Party 2; no siempre es el importador legal.');
 if(blInfo?.importerSource==='Consignee')warn.push('Importador propuesto desde Consignee; confirma que sea el importador legal.');
 if(!blInfo?.importer)warn.push('No se identificó al importador; escríbelo manualmente.');
 if(item&&!selectedLots.length)warn.push('No hay lote asociado al contenedor seleccionado.');
 const audit=$('documentCrosscheck');
 if(audit){
  const invoiceNames=invoiceLots.length?invoiceLots.join(', '):'no detectado';
  const blNames=selectedLots.length?selectedLots.join(', '):'sin asignar';
   const volumeOrigin=item?.overrides?.C7!==undefined?'Valor editado: confirmar con el documento':d?.volume?'Factura del lote seleccionado':item?.volume?'BL, volumen individual del contenedor':'No verificado';
  const number=item?.overrides?.C7??(d?.volume||item?.volume||'');
  const mismatch=!!(item&&invoiceLots.length&&selectedLots.length&&!selectedLots.every(x=>invoiceLots.includes(x)));
  audit.hidden=!item;
  audit.className='document-crosscheck'+(mismatch?' other-lot':'');
  audit.textContent=item?`CONTROL ANTES DE EMITIR\nFactura: lote(s) ${invoiceNames} · BL, contenedor ${item.id}: lote(s) ${blNames}\nVolumen individual: ${number||'pendiente'} m³ · Fuente: ${volumeOrigin}${blInfo?.totalVolume?' · BL total: '+blInfo.totalVolume+' m³':''}${mismatch?'\nℹ La factura cargada es de otro lote: los datos de este contenedor se consultan en el BL; los paneles se completan con su soporte.':''}`:'';
 }
 $('sourceWarnings').hidden=!warn.length;$('sourceWarnings').textContent=uniq(warn).join(' · ');
 const diff=sameInvoice&&((d.gross&&item?.gross&&Math.abs(d.gross-item.gross)>.015)||(d.volume&&item?.volume&&Math.abs(d.volume-item.volume)>.015));
 $('confirmDiscrepancyWrap').hidden=!(diff||sharedLot);
 $('discrepancyLabel').textContent=sharedLot?'He comprobado el desglose por contenedor del lote compartido y he introducido cantidades propias de este contenedor, sin duplicar el total de la factura.':'He cotejado la diferencia de peso/volumen entre la factura y el BL y confirmado con los documentos de soporte qué datos consignar.';
 if(!(diff||sharedLot))$('confirmDiscrepancy').checked=false;
}
function renderFields(){let area=$('fields');area.innerHTML=FIELD_META.map(f=>`<div class="field"><label for="input_${f.cell}">${escapeHtml(f.label)}</label><input type="text" id="input_${f.cell}" data-cell="${f.cell}" autocomplete="off" placeholder="Completar" value="${escapeHtml(values[f.cell]||'')}"></div>`).join('');
 FIELD_META.forEach(f=>{let input=$('input_'+f.cell);input.addEventListener('input',()=>{values[f.cell]=input.value;if(selectedShipment&&['C7','E7','I7'].includes(f.cell)){selectedShipment.overrides??={};selectedShipment.overrides[f.cell]=input.value}input.classList.remove('invalid');$('validation').hidden=true})});
}
$('extract').addEventListener('click',async()=>{
 if(!invoiceFile||!blFile){status('Selecciona la factura y el BL.','bad');return}
 $('extract').disabled=true;$('editor').hidden=true;
 try{
  status('Leyendo los documentos…');let [it,bt]=await Promise.all([readPdf(invoiceFile,'factura'),readPdf(blFile,'BL')]);
  invoiceInfo=invoiceParse(typeof it==='string'?it:it.text);blInfo=blParse(typeof bt==='string'?bt:bt.text,typeof bt==='string'?[]:bt.pageItems);shipments=blInfo.shipments;
  extractionWarnings=[];if(!blInfo.lots.length)extractionWarnings.push('No se detectaron números de lote en el BL: introduce los lotes del documento, no los inventes.');
  if(shipments.length>1&&blInfo.totalGross&&shipments.every(x=>x.gross)){let sum=shipments.reduce((a,x)=>a+Number(x.gross),0);if(Math.abs(sum-blInfo.totalGross)>.05)extractionWarnings.push('La suma de pesos de contenedores difiere del total del BL: verificar.');}
  if(!shipments.length)shipments=[{id:'',lot:'',lots:[],gross:'',volume:'',association:'unresolved',suggested:[],confirmed:false}];
  Object.keys(values).forEach(k=>delete values[k]);renderFields();renderAssociations();let sel=$('shipment');sel.innerHTML='';
  if(shipments.length>1){$('selectorWrap').hidden=false;refreshShipmentSelector(-1);presentShipment(null)}
  else{$('selectorWrap').hidden=true;presentShipment(shipments[0])}
  // Una sola fecha en la carga agiliza el llenado. Nunca se reutiliza una fecha de un certificado anterior.
  let date=$('operationDate').value;
  for(const id of ['certificateDate','startDate','endDate'])$(id).value=date;
  $('confirmOperation').checked=false;$('editor').hidden=false;
  status('Información extraída. Revisa los datos y completa las fechas.','good');$('editor').scrollIntoView({behavior:'smooth',block:'start'});
 }catch(err){console.error(err);status(`No se pudieron leer los documentos: ${err.message||err}`,'bad')}
 finally{$('extract').disabled=false}
});
$('shipment').addEventListener('change',e=>{
 $('confirmDiscrepancy').checked=false;presentShipment(e.target.value===''?null:shipments[Number(e.target.value)]);
});
function formValues(){const v={...values};FIELD_META.forEach(f=>v[f.cell]=$('input_'+f.cell)?.value.trim()||'');v.A7=v.A7||'Wooden Products';v.L2=$('certificate').value.trim();v.K4=$('certificateDate').value;v.E13=$('startDate').value;v.I13=$('endDate').value;return v}
function validate(){let v=formValues(),errors=[];document.querySelectorAll('.field input').forEach(el=>el.classList.remove('invalid'));
 if(!invoiceFile||!blFile)errors.push('Adjunta la factura y el BL.');
 if(shipments.length>1&&!selectedShipment)errors.push('Selecciona explícitamente el contenedor que vas a certificar.');
 for(const f of FIELD_META){if(f.cell!=='A7'&&!v[f.cell]){errors.push(`Falta: ${f.label}.`);$('input_'+f.cell).classList.add('invalid')}}
 for(const [cell,id,label] of [['L2','certificate','número de certificado'],['K4','certificateDate','fecha de certificado'],['E13','startDate','fecha de inicio'],['I13','endDate','fecha de finalización']])if(!v[cell]){errors.push(`Falta: ${label}.`);$(id).classList.add('invalid')}
 if(v.E13&&v.I13&&v.I13<v.E13)errors.push('La finalización no puede ser anterior al inicio.');
 const selectedLots=selectedShipment?.lots||[],invoiceLots=invoiceInfo?.lots||[];
 if(selectedShipment&&!selectedShipment.confirmed)errors.push('Marca «Revisado» para confirmar la asociación de lotes del contenedor seleccionado.');
 if(selectedShipment&&!selectedLots.length)errors.push('Asocia al menos un lote al contenedor seleccionado.');
 if(selectedShipment&&selectedLots.some(x=>!blInfo?.lots?.includes(x)))errors.push('Hay lotes que no se detectaron en el BL. Comprueba y corrige la transcripción; no emitas sin soporte documental.');
 if(selectedShipment?.id&&v.K7&&v.K7!==selectedShipment.id)errors.push('El contenedor editado no coincide con el seleccionado en el BL.');
 if(selectedShipment&&fmtLot(v.J7)!==selectedShipment.lots.join(', '))errors.push('El lote editado no coincide con la asociación confirmada. Corrígelo en la tabla contenedor–lote.');
 if(!$('confirmDiscrepancyWrap').hidden&&!$('confirmDiscrepancy').checked)errors.push('Confirma expresamente el desglose del lote compartido o la diferencia entre factura y BL.');
 if(!/^\d+$/.test(v.I7.replace(/[.,\s]/g,''))||panelsCount(v.I7)<=0)errors.push('El número de paneles debe ser un entero positivo, verificado para ESTE lote. No copies los paneles de otra factura.');
 if(volumeValue(v.C7)<=0||numberValue(v.E7)<=0)errors.push('El peso y el volumen deben ser mayores que cero.');
 const ref=detailForShipment(selectedShipment);
 if(selectedShipment?.volumeAmbiguous && !ref?.volume && !(selectedShipment?.overrides?.C7))errors.push('El BL parece incluir un volumen global en lugar del volumen individual: carga factura correcta o escribe el volumen individual comprobado.');
 for(const [cell,key,label] of [['C7','volume','volumen'],['E7','gross','peso bruto']]){
  const n=cell==='C7'?volumeValue(v[cell]):numberValue(v[cell]);const sources=[ref?.[key],selectedShipment?.[key]].filter(x=>Number(x)>0).map(Number);
  if(n>0&&sources.length&&!sources.some(x=>Math.abs(x-n)<.015))errors.push(`El ${label} introducido no coincide con factura ni BL para este contenedor. Revisa el documento.`);
 }
 if(!$('confirmOperation').checked)errors.push('Confirma que el tratamiento y los datos de la plantilla corresponden a esta operación.');
 if(errors.length){$('validation').hidden=false;$('validation').innerHTML='<b>Antes de generar:</b><br>'+errors.map(escapeHtml).join('<br>');$('validation').scrollIntoView({behavior:'smooth',block:'center'});return null}
 $('validation').hidden=true;return v
}
function xlsxDate(iso){let [y,m,d]=iso.split('-').map(Number);return Math.round((Date.UTC(y,m-1,d)-Date.UTC(1899,11,30))/86400000)}
function patchCell(doc,cell,raw,numeric=false){let nodes=[...doc.getElementsByTagNameNS(NS,'c')],c=nodes.find(n=>n.getAttribute('r')===cell);if(!c)throw Error(`La plantilla no contiene la celda ${cell}.`);
 [...c.children].forEach(n=>{if(['v','is','f'].includes(n.localName))c.removeChild(n)});
 if(numeric){c.removeAttribute('t');let v=doc.createElementNS(NS,'v');v.textContent=String(raw);c.appendChild(v)}
 else{c.setAttribute('t','inlineStr');let is=doc.createElementNS(NS,'is'),t=doc.createElementNS(NS,'t');t.setAttribute('xml:space','preserve');t.textContent=String(raw);is.appendChild(t);c.appendChild(is)}return c
}
function filename(v,ext){let part=s=>String(s||'SIN_DATO').replace(/[^a-zA-Z0-9-_]/g,'_');return `CERTIFICADO_${part(v.J7)}_${part(v.K7)}.${ext}`}
let preparedDownloadUrl=null;
function clearPreparedDownload(){
 if(preparedDownloadUrl){URL.revokeObjectURL(preparedDownloadUrl);preparedDownloadUrl=null}
 const box=$('downloadResult');if(box){box.hidden=true;box.replaceChildren()}
}
function showExportError(message){
 let box=$('downloadResult');
 box.hidden=false;box.className='download-result bad';
 box.textContent='No se pudo generar el certificado: '+message;
 box.scrollIntoView({behavior:'smooth',block:'nearest'});
}
function saveBlob(blob,fileName){
 if(!blob || !blob.size)throw Error('Se generó un archivo vacío.');
 clearPreparedDownload();
 const url=URL.createObjectURL(blob);preparedDownloadUrl=url;
 const box=$('downloadResult');box.className='download-result good';
 const text=document.createElement('span');text.textContent='Archivo preparado. Si la descarga no comienza automáticamente, selecciónalo aquí: ';
 const link=document.createElement('a');link.href=url;link.download=fileName;link.textContent='Descargar '+fileName;
 box.append(text,link);box.hidden=false;
 // Mantener una alternativa clicable: algunos navegadores bloquean una descarga tras operaciones asíncronas.
 const a=document.createElement('a');a.href=url;a.download=fileName;a.hidden=true;
 document.body.appendChild(a);a.click();a.remove();
 box.scrollIntoView({behavior:'smooth',block:'nearest'});
}
function embeddedTemplate(name){
 const b64=window.FUMIGADOCS_TEMPLATES?.[name];
 if(!b64)throw Error('Falta la plantilla '+name+'. Confirma que plantillas.js esté publicado junto a index.html.');
 try{
  const binary=atob(b64),array=new Uint8Array(binary.length);
  for(let i=0;i<binary.length;i++)array[i]=binary.charCodeAt(i);
  return array;
 }catch(e){throw Error('No se pudo abrir la plantilla '+name+': '+e.message)}
}
async function makeExcel(v){if(!window.JSZip)throw Error('La biblioteca para Excel no pudo cargarse.');let zip=await JSZip.loadAsync(embeddedTemplate('excel'));let sf=zip.file('xl/worksheets/sheet1.xml');if(!sf)throw Error('No se encontró la hoja principal de la plantilla.');let doc=new DOMParser().parseFromString(await sf.async('string'),'application/xml');if(doc.querySelector('parsererror'))throw Error('La estructura XML de Excel no se puede leer.');
 let strings=['L2','A7','C7','E7','K7','M7','A10','C10','E10','I10','J10','L10','E13','I13'];
 let data={...v,'A7':v.A7||'Wooden Products','E13':`${textDate(v.E13)} -\n09:00:00`,'I13':`${textDate(v.I13)} -\n11:30:00`,'I7':panelsCount(v.I7),'J7':/^\d+$/.test(v.J7)?Number(v.J7):v.J7,'K4':xlsxDate(v.K4)};
 strings.forEach(cell=>patchCell(doc,cell,data[cell]));
 patchCell(doc,'I7',data.I7,true);patchCell(doc,'J7',data.J7,typeof data.J7==='number');patchCell(doc,'K4',data.K4,true);
 const styleFile=zip.file('xl/styles.xml');
 if(!styleFile)throw Error('La plantilla Excel no contiene xl/styles.xml.');
 let styles=new DOMParser().parseFromString(await styleFile.async('string'),'application/xml');
 if(styles.querySelector('parsererror'))throw Error('No se pudo interpretar el formato de la plantilla Excel.');
 let fillsRoot=styles.getElementsByTagNameNS(NS,'fills')[0];
 let fills=fillsRoot?[...fillsRoot.getElementsByTagNameNS(NS,'fill')]:[];
 let highlightFills=new Set();
 // Quitar SOLO los rellenos amarillos de las celdas de entrada, preservando bordes, fuentes, fórmulas y números.
 fills.forEach((fill,i)=>{
  const fg=fill.getElementsByTagNameNS(NS,'fgColor')[0];
  const rgb=(fg?.getAttribute('rgb')||'').toUpperCase();
  if(['FFFFFF00','FFFF00','00FFFF00','FFFDE900','FFFFEB3B'].includes(rgb)||fg?.getAttribute('indexed')==='13')highlightFills.add(i);
 });
 let xfroot=styles.getElementsByTagNameNS(NS,'cellXfs')[0];
 if(!xfroot)throw Error('La plantilla Excel no tiene estilos de celdas.');
 let xfs=[...xfroot.getElementsByTagNameNS(NS,'xf')];
 for(const xf of xfs){
  if(highlightFills.has(Number(xf.getAttribute('fillId')||0))){
   xf.setAttribute('fillId','0');
   xf.setAttribute('applyFill','0');
  }
 }
 // El número de paneles debe seguir viéndose como un entero con separador de miles.
 let cell=[...doc.getElementsByTagNameNS(NS,'c')].find(n=>n.getAttribute('r')==='I7');
 let old=Number(cell.getAttribute('s')||0);
 if(xfs[old]){
  let clone=xfs[old].cloneNode(true),newidx=xfs.length;
  clone.setAttribute('numFmtId','3');clone.setAttribute('applyNumberFormat','1');
  xfroot.appendChild(clone);xfroot.setAttribute('count',String(newidx+1));
  cell.setAttribute('s',String(newidx));
 }
 zip.file('xl/styles.xml',new XMLSerializer().serializeToString(styles));
 zip.file('xl/worksheets/sheet1.xml',new XMLSerializer().serializeToString(doc));return await zip.generateAsync({type:'blob',compression:'DEFLATE',compressionOptions:{level:6}});
}
const locations={
 L2:[624,769,179.0],K4:[576,770,194.0],A7:[20,129,222.0],C7:[129.5,248,222.0],E7:[249,322,222.0],I7:[323.5,409.5,222.0],J7:[410.7,502,222.0],K7:[503,628,222.0],M7:[629,772,222.0],
 A10:[21,129,259.4],C10:[130,248,259.4],E10:[249,323,259.4],I10:[323.5,410,259.4],J10:[411,575,259.4],L10:[576.5,772,259.4]
};
async function makePdf(v){if(!window.PDFLib)throw Error('La biblioteca de PDF no se cargó.');let pdf=await PDFLib.PDFDocument.load(embeddedTemplate('pdf'));let page=pdf.getPage(0),font=await pdf.embedFont(PDFLib.StandardFonts.Helvetica),bold=await pdf.embedFont(PDFLib.StandardFonts.HelveticaBold),black=PDFLib.rgb(.08,.12,.16),pageHeight=page.getHeight();
 function put(text,x0,x1,top,{align='center',max=7.6,min=5.3,useBold=false}={}){text=String(text||'');let f=useBold?bold:font,size=max;while(size>4.6&&f.widthOfTextAtSize(text,size)>x1-x0-4)size-=.2;let w=f.widthOfTextAtSize(text,size);if(w>x1-x0-4)throw Error(`El texto «${text.slice(0,38)}» no cabe en el PDF; abrevia el campo o utiliza Excel.`);let xx=align==='left'?x0+2:(x0+x1-w)/2;page.drawText(text,{x:xx,y:pageHeight-top-7.7,size,font:f,color:black})}
 let render={...v,'A7':v.A7||'Wooden Products','I7':formatPanels(panelsCount(v.I7)),'K4':pdfDate(v.K4)};
 for(let [cell,box] of Object.entries(locations)){let [x0,x1,top]=box;put(render[cell],x0,x1,top,{align:cell==='A7'||cell==='A10'?'left':'center'})}
 const dates=[['E13',249,323,'09:00:00'],['I13',323.3,410,'11:30:00']];
 for(let [cell,x0,x1,hour] of dates){put(textDate(v[cell])+' -',x0,x1,305.0,{max:7.3,min:5.2});put(hour,x0,x1,315.1,{max:7.5})}
 return new Blob([await pdf.save()],{type:'application/pdf'});
}
async function makeBoth(v){
 if(!window.JSZip)throw Error('No se pudo cargar la biblioteca para comprimir las descargas.');
 // Un ZIP evita que el navegador bloquee una segunda descarga automática.
 const [excel,pdf]=await Promise.all([makeExcel(v),makePdf(v)]);
 const bundle=new JSZip();bundle.file(filename(v,'xlsx'),excel);bundle.file(filename(v,'pdf'),pdf);
 return bundle.generateAsync({type:'blob',compression:'DEFLATE',compressionOptions:{level:6}});
}
function handleExport(kind){return async()=>{
 clearPreparedDownload();const v=validate();if(!v)return;
 const buttons=['excel','pdf','both'].map($),button=$(kind),labels=buttons.map(b=>b.innerHTML);
 buttons.forEach(b=>b.disabled=true);button.textContent='Generando…';
 try{
  const blob=kind==='excel'?await makeExcel(v):kind==='pdf'?await makePdf(v):await makeBoth(v);
  saveBlob(blob,filename(v,kind==='both'?'zip':kind==='excel'?'xlsx':'pdf'));
  seenCertificates.add(v.L2);
  status(kind==='both'?'Archivo ZIP generado; utiliza el enlace junto a las descargas si no inició automáticamente.':`Archivo ${kind==='excel'?'Excel':'PDF'} generado; utiliza el enlace junto a las descargas si es necesario.`,'good');
 }catch(e){console.error(e);showExportError(e.message||String(e));status(`No se pudo generar la descarga: ${e.message||e}`,'bad')}
 finally{buttons.forEach((b,i)=>{b.disabled=false;b.innerHTML=labels[i]})}
}}
$('excel').addEventListener('click',handleExport('excel'));
$('pdf').addEventListener('click',handleExport('pdf'));
$('both').addEventListener('click',handleExport('both'));
$('clear').addEventListener('click',()=>{if(!confirm('¿Empezar otro certificado y limpiar los datos actuales?'))return;invoiceInfo=blInfo=invoiceFile=blFile=selectedShipment=null;shipments=[];Object.keys(values).forEach(k=>delete values[k]);for(const kind of ['invoice','bl']){$(kind+'File').value='';$(kind+'Label').textContent='Seleccionar o arrastrar archivo';$(kind+'Drop').classList.remove('selected')}['certificate','operationDate','certificateDate','startDate','endDate'].forEach(k=>$(k).value='');$('confirmOperation').checked=false;$('selectorWrap').hidden=true;$('associationPanel').hidden=true;$('confirmDiscrepancyWrap').hidden=true;$('confirmDiscrepancy').checked=false;$('editor').hidden=true;$('status').hidden=true;window.scrollTo({top:0,behavior:'smooth'})});
