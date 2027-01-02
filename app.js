"use strict";
const $=id=>document.getElementById(id);
let rejectionFile=null,productionFile=null,rejectionWb=null,productionWb=null,daily=[],rejectionDetails=[],issues=[];
const norm=v=>String(v??"").trim().toUpperCase().replace(/\s+/g," ").replace(/[._]/g," ");
const asNum=v=>{if(v===null||v===undefined||String(v).trim()==="")return null;const n=typeof v==="number"?v:Number(String(v).replace(/,/g,"").trim());return Number.isFinite(n)?n:null;};
const pad=n=>String(n).padStart(2,"0"),keyDate=(y,m,d)=>`${y}-${pad(m)}-${pad(d)}`;
const fmt=n=>Number(n||0).toLocaleString("en-IN",{maximumFractionDigits:2});
const displayDate=k=>{const [y,m,d]=k.split("-");return `${d}/${m}/${y}`;};
function cellValue(cell){const v=cell?.value;if(v&&typeof v==="object"&&v.result!==undefined)return v.result;return v;}
function dateKey(v){
 const valid=(y,m,d)=>{if(!Number.isInteger(y)||!Number.isInteger(m)||!Number.isInteger(d)||y<1900||y>2200||m<1||m>12||d<1||d>31)return null;const dt=new Date(Date.UTC(y,m-1,d));return dt.getUTCFullYear()===y&&dt.getUTCMonth()===m-1&&dt.getUTCDate()===d?keyDate(y,m,d):null;};
 if(v instanceof Date&&!isNaN(v))return valid(v.getFullYear(),v.getMonth()+1,v.getDate());
 if(typeof v==="number"){const p=XLSX.SSF.parse_date_code(v);return p?valid(p.y,p.m,p.d):null;}
 if(typeof v!=="string")return null;const s=v.trim();let m=s.match(/^(\d{1,2})[\s./-]([A-Za-z]{3,9})[\s,-]*(\d{4})$/i);
 if(m){const months={JAN:1,FEB:2,MAR:3,APR:4,MAY:5,JUN:6,JUL:7,AUG:8,SEP:9,OCT:10,NOV:11,DEC:12};return valid(+m[3],months[m[2].slice(0,3).toUpperCase()],+m[1]);}
 m=s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);if(m)return valid(+m[1],+m[2],+m[3]);
 m=s.match(/^(\d{1,2})[/. -](\d{1,2})[/. -](\d{4})$/);if(m){const a=+m[1],b=+m[2],y=+m[3];if(a>12&&b<=12)return valid(y,b,a);if(b>12&&a<=12)return valid(y,a,b);return valid(y,b,a);}
 const dt=new Date(s);return isNaN(dt)?null:valid(dt.getFullYear(),dt.getMonth()+1,dt.getDate());
}
function findHeader(ws,required,limit=40){for(let r=1;r<=Math.min(ws.rowCount,limit);r++){const vals=ws.getRow(r).values.map(norm);if(required.every(x=>vals.includes(x)))return r;}return 0;}
function headers(ws,r){const h={};ws.getRow(r).eachCell((c,i)=>h[norm(cellValue(c))]=i);return h;}
function pick(h,names){for(const n of names)if(h[norm(n)])return h[norm(n)];return 0;}
function addIssue(s){if(!issues.includes(s))issues.push(s);}
function hasRowData(row){return row.values.slice(1).some(v=>v!==null&&v!==undefined&&String(v).trim()!=="");}
function parseWorkbooks(){
 const prodSheet=productionWb.worksheets.find(s=>findHeader(s,["DATE","QTY"])||findHeader(s,["DATE","TOTAL CHECKED"]));
 if(!prodSheet)throw Error("Daily Production Excel में DATE और QTY / TOTAL CHECKED headers नहीं मिले.");
 const ph=findHeader(prodSheet,["DATE","QTY"])||findHeader(prodSheet,["DATE","TOTAL CHECKED"]),hp=headers(prodSheet,ph);
 const pDate=pick(hp,["DATE"]),pQty=pick(hp,["QTY","QUANTITY","TOTAL CHECKED","PRODUCTION QTY"]);
 if(!pDate||!pQty)throw Error("Daily Production Excel में DATE और Qty column जरूरी हैं.");
 const map=new Map();let badProd=0,duplicateProd=0;
 for(let r=ph+1;r<=prodSheet.rowCount;r++){const row=prodSheet.getRow(r);if(!hasRowData(row))continue;const raw=cellValue(row.getCell(pDate));if(raw==null||raw==="")continue;const d=dateKey(raw),q=asNum(cellValue(row.getCell(pQty)));if(!d||q===null||q<0){badProd++;continue;}if(map.has(d)){map.get(d).checked+=q;duplicateProd++;}else map.set(d,{date:d,checked:q,nok:0,records:0});}
 if(!map.size)throw Error("Daily Production Excel से valid date-wise checked quantity नहीं मिली.");
 if(badProd)addIssue(`${badProd} production row(s) invalid थे और summary से हटाए गए.`);
 if(duplicateProd)addIssue(`${duplicateProd} duplicate production dates मिले; Qty date-wise जोड़ दी गई.`);
 const rejSheet=rejectionWb.worksheets.find(s=>norm(s.name)==="REJECTION")||rejectionWb.worksheets.find(s=>findHeader(s,["DATE","QTY"]));
 if(!rejSheet)throw Error("PPM / Rejection Excel में REJECTION sheet या DATE + QTY headers नहीं मिले.");
 const rh=findHeader(rejSheet,["DATE","QTY"]);if(!rh)throw Error("REJECTION sheet में DATE और QTY headers नहीं मिले.");
 const hr=headers(rejSheet,rh),rDate=pick(hr,["DATE"]),rQty=pick(hr,["QTY","QUANTITY","REJECTION QTY"]);
 const rWidth=pick(hr,["WIDTH","WIDHT"]),rItem=pick(hr,["ITEM","PART NAME","REJECT PART NAME"]),rLength=pick(hr,["LENGTH"]),rIpo=pick(hr,["IPO","IPO CODE"]),rBarcode=pick(hr,["BARCODE","BAR CODE"]),rReason=pick(hr,["REJECTION REASON","REASON","ISSUE/PROBLEM"]),rOperation=pick(hr,["OPERATION"]),rUnit=pick(hr,["UNIT","UNIT OF MFG"]),rLocation=pick(hr,["LOCATION"]);
 rejectionDetails=[];let badReject=0,unmatched=new Set();
 for(let r=rh+1;r<=rejSheet.rowCount;r++){const row=rejSheet.getRow(r);if(!hasRowData(row))continue;const raw=cellValue(row.getCell(rDate));if(raw==null||raw===""){addIssue(`Rejection row ${r}: date blank; detail excluded.`);continue;}const d=dateKey(raw);if(!d){addIssue(`Rejection row ${r}: invalid date format; detail excluded.`);continue;}const q=asNum(cellValue(row.getCell(rQty)));if(q===null||q<0){badReject++;continue;}
  const detail={date:d,qty:q,width:rWidth?cellValue(row.getCell(rWidth)):"",item:rItem?cellValue(row.getCell(rItem)):"",length:rLength?cellValue(row.getCell(rLength)):"",ipo:rIpo?cellValue(row.getCell(rIpo)):"",barcode:rBarcode?cellValue(row.getCell(rBarcode)):"",unit:rUnit?cellValue(row.getCell(rUnit)):"",reason:rReason?cellValue(row.getCell(rReason)):"",operation:rOperation?cellValue(row.getCell(rOperation)):"",location:rLocation?cellValue(row.getCell(rLocation)):""};
  rejectionDetails.push(detail);if(map.has(d)){map.get(d).nok+=q;map.get(d).records++;}else unmatched.add(d);
 }
 if(badReject)addIssue(`${badReject} rejection row(s) में blank/invalid QTY था; NOK total में शामिल नहीं किया गया.`);
 if(unmatched.size)addIssue("Rejection dates production dates में नहीं मिलीं: "+[...unmatched].sort().map(displayDate).join(", ")+". Detail report में रहेंगी; date-wise PPM में checked quantity नहीं होगी.");
 daily=[...map.values()].sort((a,b)=>a.date.localeCompare(b.date));
 if(daily.some(x=>x.checked<x.nok))addIssue("कुछ dates पर NOK, Checked से ज्यादा है. कृपया source files जाँचें.");
}
function escapeHtml(v){return String(v??"").replace(/[&<>"']/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));}
function render(){
 $("dateCount").textContent=fmt(daily.length);$("recordCount").textContent=fmt(rejectionDetails.length);$("nokCount").textContent=fmt(daily.reduce((a,x)=>a+x.nok,0));$("checkedCount").textContent=fmt(daily.reduce((a,x)=>a+x.checked,0));
 $("dateRows").innerHTML=daily.map(d=>{const ok=d.checked-d.nok,ppm=d.checked>0?d.nok/d.checked*1e6:null,status=d.checked<d.nok?"Checked less than NOK":d.nok===0?"No rejection":"Matched";return `<tr><td><b>${displayDate(d.date)}</b></td><td class="num">${fmt(d.checked)}</td><td class="num">${fmt(d.nok)}</td><td class="num">${fmt(ok)}</td><td class="num">${ppm===null?"—":fmt(ppm)}</td><td class="${d.checked<d.nok?"validation-warn":"validation-good"}">${status}</td></tr>`;}).join("")||'<tr><td colspan="6" class="empty">No PPM dates found.</td></tr>';
 $("issuesPanel").hidden=!issues.length;$("issuesList").innerHTML=issues.map(x=>`<li>${escapeHtml(x)}</li>`).join("");$("dataStatus").textContent=issues.length?issues.length+" item(s) to review":"Data matched";$("dataStatus").style.color=issues.length?"#a15c00":"#18794e";$("generateBtn").disabled=!daily.length;
}
function styleCell(c,{fill="FFFFFF",font="243447",bold=false,size=10,align="left"}={}){c.fill={type:"pattern",pattern:"solid",fgColor:{argb:"FF"+fill}};c.font={name:"Aptos",size,bold,color:{argb:"FF"+font}};c.alignment={vertical:"middle",horizontal:align,wrapText:true};c.border={bottom:{style:"thin",color:{argb:"FFD9E1E8"}}};}
async function exportReport(){
 const invalid=daily.some(d=>d.checked<d.nok);if(invalid&&!confirm("Some dates have NOK greater than Checked. Export with warning?"))return;
 const out=new ExcelJS.Workbook();out.creator="KNEST Quality";out.subject="Daily PPM report";out.created=new Date();const ws=out.addWorksheet("DAILY PPM REPORT");ws.views=[{state:"frozen",ySplit:8}];ws.pageSetup={paperSize:9,orientation:"landscape",fitToPage:true,fitToWidth:1,fitToHeight:0,margins:{left:.2,right:.2,top:.4,bottom:.4,header:.2,footer:.2}};
 [15,15,15,14,13,12,12,20,14,18,15,30,18,18].forEach((w,i)=>ws.getColumn(i+1).width=w);
 ws.mergeCells("A1:N1");ws.getCell("A1").value="KNEST | DAILY PPM REPORT";styleCell(ws.getCell("A1"),{fill:"17365D",font:"FFFFFF",bold:true,size:17,align:"center"});ws.getRow(1).height=32;
 ws.mergeCells("A2:N2");ws.getCell("A2").value="QUALITY REPORT | GENERATED "+new Date().toLocaleDateString("en-GB");styleCell(ws.getCell("A2"),{fill:"DCE6F1",font:"17365D",bold:true,size:9,align:"center"});
 const checked=daily.reduce((a,x)=>a+x.checked,0),nok=daily.reduce((a,x)=>a+x.nok,0),ok=checked-nok,ppm=checked>0?nok/checked*1e6:null;
 [["PPM DATES",daily.length],["TOTAL CHECKED",checked],["TOTAL OK",ok],["TOTAL NOK",nok],["OVERALL PPM",ppm===null?"—":ppm]].forEach(([label,value],i)=>{const c=[1,3,5,7,9][i];ws.mergeCells(4,c,4,c+1);ws.mergeCells(5,c,5,c+1);ws.getCell(4,c).value=label;styleCell(ws.getCell(4,c),{fill:"2F75A5",font:"FFFFFF",bold:true,size:9,align:"center"});ws.getCell(5,c).value=value;styleCell(ws.getCell(5,c),{fill:"F5F8FA",font:"243447",bold:true,size:12,align:"center"});if(typeof value==="number")ws.getCell(5,c).numFmt="#,##0.0";});
 ws.mergeCells("A7:N7");ws.getCell("A7").value="DATE-WISE PPM SUMMARY + COMPLETE REJECTION DETAILS";styleCell(ws.getCell("A7"),{fill:"17365D",font:"FFFFFF",bold:true,size:10});
 ["DATE","TOTAL CHECKED","TOTAL OK","TOTAL NOK","PPM","IPO","WIDTH","ITEM / PART","LENGTH","BARCODE","UNIT","REJECTION REASON","OPERATION","LOCATION"].forEach((h,i)=>{ws.getCell(8,i+1).value=h;styleCell(ws.getCell(8,i+1),{fill:"2F75A5",font:"FFFFFF",bold:true,align:"center",size:8});});ws.getRow(8).height=26;
 const dates=[...new Set([...daily.map(x=>x.date),...rejectionDetails.map(x=>x.date)])].sort();let row=9;
 for(const date of dates){const d=daily.find(x=>x.date===date)||null,details=rejectionDetails.filter(x=>x.date===date),count=Math.max(1,details.length),first=row,last=row+count-1,vals=[displayDate(date),d?d.checked:"—",d?d.checked-d.nok:"—",d?d.nok:"—",d&&d.checked>0?d.nok/d.checked*1e6:"—"];
  vals.forEach((v,i)=>{const c=ws.getCell(first,i+1);c.value=v;styleCell(c,{fill:first%2?"FFFFFF":"F5F8FA",font:i===3&&d?.nok?"B42318":"243447",bold:i===0||i===3,align:"center",size:9});if(typeof v==="number")c.numFmt="#,##0.0";if(last>first)ws.mergeCells(first,i+1,last,i+1);});
  for(let j=0;j<count;j++){const x=details[j],values=x?[x.ipo,x.width,x.item,x.length,x.barcode,x.unit,x.reason,x.operation,x.location]:["","","","","","","","",""];values.forEach((v,i)=>{const c=ws.getCell(first+j,6+i);c.value=v??"";styleCell(c,{fill:(first+j)%2?"FFFFFF":"F5F8FA",font:"243447",align:"center",size:8});});}row=last+1;
 }
 ws.autoFilter={from:{row:8,column:1},to:{row:Math.max(8,row-1),column:14}};ws.headerFooter.oddFooter="KNEST QUALITY | Page &P of &N";
 const buffer=await out.xlsx.writeBuffer(),blob=new Blob([buffer],{type:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"}),url=URL.createObjectURL(blob),a=document.createElement("a");a.href=url;a.download=(rejectionFile.name.replace(/\.(xlsx|xlsm|xls)$/i,"")||"KNEST")+"_FINAL_PPM_REPORT.xlsx";document.body.appendChild(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(url),1500);$("status").textContent="Final single-sheet PPM report downloaded.";
}
async function readExcelFile(file){const buffer=await file.arrayBuffer(),wb=new ExcelJS.Workbook();if(/\.xls$/i.test(file.name)){const legacy=XLSX.read(buffer,{type:"array",cellDates:true});await wb.xlsx.load(XLSX.write(legacy,{bookType:"xlsx",type:"array"}));}else await wb.xlsx.load(buffer);return wb;}
function updateReady(){$("loadBtn").disabled=!(rejectionFile&&productionFile);$("clearBtn").disabled=!(rejectionFile||productionFile);}
function setFile(kind,file){if(kind==="rejection"){rejectionFile=file;$("fileName").textContent=file?file.name:"No file selected";}else{productionFile=file;$("productionFileName").textContent=file?file.name:"No file selected";}updateReady();}
$("fileInput").addEventListener("change",e=>setFile("rejection",e.target.files[0]||null));
$("productionInput").addEventListener("change",e=>setFile("production",e.target.files[0]||null));
function bindDropzone(id,kind){const z=$(id);z.addEventListener("dragover",e=>{e.preventDefault();z.classList.add("drag");});z.addEventListener("dragleave",()=>z.classList.remove("drag"));z.addEventListener("drop",e=>{e.preventDefault();z.classList.remove("drag");const f=e.dataTransfer.files?.[0];if(!f)return;if(!/\.(xlsx|xls|xlsm)$/i.test(f.name)){alert("Please select an Excel workbook (.xlsx, .xls, .xlsm).");return;}setFile(kind,f);});}
bindDropzone("dropzone","rejection");bindDropzone("productionDropzone","production");
$("loadBtn").addEventListener("click",async()=>{daily=[];rejectionDetails=[];issues=[];$("generateBtn").disabled=true;$("dateCount").textContent=$("recordCount").textContent=$("nokCount").textContent=$("checkedCount").textContent="—";$("dateRows").innerHTML='<tr><td colspan="6" class="empty">Reading both workbooks…</td></tr>';$("issuesPanel").hidden=true;$("dataStatus").textContent="Reading data";try{$("status").textContent="Reading Daily Production and PPM / REJECTION workbooks…";[productionWb,rejectionWb]=await Promise.all([readExcelFile(productionFile),readExcelFile(rejectionFile)]);parseWorkbooks();render();$("status").textContent="Both workbooks read successfully. Verify warnings before export.";}catch(e){daily=[];rejectionDetails=[];issues=[];$("generateBtn").disabled=true;$("dateRows").innerHTML='<tr><td colspan="6" class="empty">Unable to read workbooks. Check both files and try again.</td></tr>';$("dataStatus").textContent="Read failed";$("status").textContent=e.message;alert(e.message);}});
$("generateBtn").addEventListener("click",()=>exportReport().catch(e=>alert("Report generation failed: "+e.message)));
$("clearBtn").addEventListener("click",()=>{rejectionFile=productionFile=rejectionWb=productionWb=null;daily=[];rejectionDetails=[];issues=[];$("fileInput").value=$("productionInput").value="";$("fileName").textContent=$("productionFileName").textContent="No file selected";updateReady();$("generateBtn").disabled=true;$("dateCount").textContent=$("recordCount").textContent=$("nokCount").textContent=$("checkedCount").textContent="—";$("dateRows").innerHTML='<tr><td colspan="6" class="empty">Upload both workbooks to preview date-wise values.</td></tr>';$("issuesPanel").hidden=true;$("dataStatus").textContent="Awaiting data";$("status").textContent="Waiting for workbooks.";});
