"use strict";
const $=id=>document.getElementById(id);
let sourceFile=null, sourceWb=null, daily=[], rejectionDetails=[], issues=[];
const norm=v=>String(v??"").trim().toUpperCase().replace(/\s+/g," ").replace(/[._]/g," ");
const asNum=v=>{if(v===null||v===undefined||String(v).trim()==="")return null;const n=typeof v==="number"?v:Number(String(v).replace(/,/g,"").trim());return Number.isFinite(n)?n:null;};
const pad=n=>String(n).padStart(2,"0");
const keyDate=(y,m,d)=>`${y}-${pad(m)}-${pad(d)}`;
const fmt=n=>Number(n||0).toLocaleString("en-IN",{maximumFractionDigits:2});
const displayDate=k=>{const [y,m,d]=k.split("-");return `${d}/${m}/${y}`;};
function cellValue(cell){const v=cell?.value;if(v&&typeof v==="object"&&v.result!==undefined)return v.result;return v;}
function dateKey(v){
 const valid=(y,m,d)=>{if(!Number.isInteger(y)||!Number.isInteger(m)||!Number.isInteger(d)||y<1900||y>2200||m<1||m>12||d<1||d>31)return null;const dt=new Date(Date.UTC(y,m-1,d));return dt.getUTCFullYear()===y&&dt.getUTCMonth()===m-1&&dt.getUTCDate()===d?keyDate(y,m,d):null;};
 if(v instanceof Date&&!isNaN(v))return valid(v.getFullYear(),v.getMonth()+1,v.getDate());
 if(typeof v==="number"){const p=XLSX.SSF.parse_date_code(v);return p?valid(p.y,p.m,p.d):null;}
 if(typeof v!=="string")return null;
 const s=v.trim();
 let m=s.match(/^(\d{1,2})[\s./-]([A-Za-z]{3,9})[\s,-]*(\d{4})$/i);
 if(m){const months={JAN:1,FEB:2,MAR:3,APR:4,MAY:5,JUN:6,JUL:7,AUG:8,SEP:9,OCT:10,NOV:11,DEC:12};return valid(+m[3],months[m[2].slice(0,3).toUpperCase()],+m[1]);}
 m=s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);if(m)return valid(+m[1],+m[2],+m[3]);
 m=s.match(/^(\d{1,2})[/. -](\d{1,2})[/. -](\d{4})$/);
 if(m){const a=+m[1],b=+m[2],y=+m[3];if(a>12&&b<=12)return valid(y,b,a);if(b>12&&a<=12)return valid(y,a,b);return valid(y,b,a);}
 const parsed=new Date(s);if(!isNaN(parsed))return valid(parsed.getFullYear(),parsed.getMonth()+1,parsed.getDate());
 return null;
}
function findHeader(ws,required,limit=40){for(let r=1;r<=Math.min(ws.rowCount,limit);r++){const vals=ws.getRow(r).values.map(norm);if(required.every(x=>vals.includes(x)))return r;}return 0;}
function headers(ws,r){const out={};ws.getRow(r).eachCell((cell,col)=>{out[norm(cellValue(cell))]=col;});return out;}
function pick(h,names){for(const n of names){const k=norm(n);if(h[k])return h[k];}return 0;}
function addIssue(msg){if(!issues.includes(msg))issues.push(msg);}
function hasRowData(row){return row.values.slice(1).some(v=>v!==null&&v!==undefined&&String(v).trim()!=="");}
function parseSource(){
 const rej=sourceWb.worksheets.find(s=>norm(s.name)==="REJECTION");
 if(!rej)throw Error("Workbook में REJECTION sheet नहीं मिली.");
 const rh=findHeader(rej,["DATE","QTY"]);
 if(!rh)throw Error("REJECTION sheet में DATE और QTY headers नहीं मिले.");
 const ppmSheets=sourceWb.worksheets.filter(s=>s!==rej);
 let ppmSheet=null,ph=0;
 for(const s of ppmSheets){const h=findHeader(s,["DATE","TOTAL CHECKED"]);if(h){ppmSheet=s;ph=h;break;}}
 if(!ppmSheet)throw Error("PPM sheet में DATE और TOTAL CHECKED headers नहीं मिले. PPM शीट का नाम अलग हो सकता है, लेकिन ये headers जरूरी हैं.");
 const hp=headers(ppmSheet,ph),hr=headers(rej,rh);
 const pDate=pick(hp,["DATE"]),pChecked=pick(hp,["TOTAL CHECKED","CHECKED QTY","TOTAL CHECK QTY"]);
 const rDate=pick(hr,["DATE"]),rQty=pick(hr,["QTY","QUANTITY","REJECTION QTY"]);
 const rWidth=pick(hr,["WIDTH","WIDHT"]),rItem=pick(hr,["ITEM","PART NAME","REJECT PART NAME"]),rLength=pick(hr,["LENGTH"]),rIpo=pick(hr,["IPO","IPO CODE"]),rBarcode=pick(hr,["BARCODE","BAR CODE"]),rReason=pick(hr,["REJECTION REASON","REASON","ISSUE/PROBLEM"]),rOperation=pick(hr,["OPERATION"]),rUnit=pick(hr,["UNIT","UNIT OF MFG"]),rLocation=pick(hr,["LOCATION"]);
 if(!pDate||!pChecked||!rDate||!rQty)throw Error("Required headers missing: PPM में DATE + TOTAL CHECKED और REJECTION में DATE + QTY चाहिए.");
 const map=new Map();let invalidPpm=0,duplicatePpm=0;
 for(let r=ph+1;r<=ppmSheet.rowCount;r++){
  const row=ppmSheet.getRow(r);if(!hasRowData(row))continue;
  const raw=cellValue(row.getCell(pDate));if(raw===null||raw==="")continue;
  const d=dateKey(raw),q=asNum(cellValue(row.getCell(pChecked)));
  if(!d||q===null||q<0){invalidPpm++;continue;}
  if(map.has(d)){map.get(d).checked+=q;duplicatePpm++;}else map.set(d,{date:d,checked:q,nok:0,records:0});
 }
 if(!map.size)throw Error("PPM sheet से valid Date और Total Checked records नहीं मिले.");
 if(invalidPpm)addIssue(`${invalidPpm} PPM row(s) में Date/Total Checked invalid था; उन्हें summary से हटाया गया.`);
 if(duplicatePpm)addIssue(`${duplicatePpm} duplicate PPM date row(s) मिले; Total Checked को date-wise जोड़ दिया गया.`);
 rejectionDetails=[];let invalidReject=0,blankQty=0,unmatched=new Set();
 for(let r=rh+1;r<=rej.rowCount;r++){
  const row=rej.getRow(r);if(!hasRowData(row))continue;
  const raw=cellValue(row.getCell(rDate));if(raw===null||raw===""){addIssue(`REJECTION row ${r}: date blank; detail row summary में शामिल नहीं हुई.`);continue;}
  const d=dateKey(raw);if(!d){addIssue(`REJECTION row ${r}: date format पहचान में नहीं आया; कृपया date सुधारें.`);continue;}
  const rawQty=cellValue(row.getCell(rQty)),q=asNum(rawQty);
  if(q===null||q<0){blankQty++;addIssue(`${blankQty} REJECTION row(s) में QTY blank/invalid है; detail सुरक्षित रखी गई, NOK में 0 माना गया.`);}
  const detail={date:d,qty:q??0,width:rWidth?cellValue(row.getCell(rWidth)):"",item:rItem?cellValue(row.getCell(rItem)):"",length:rLength?cellValue(row.getCell(rLength)):"",ipo:rIpo?cellValue(row.getCell(rIpo)):"",barcode:rBarcode?cellValue(row.getCell(rBarcode)):"",unit:rUnit?cellValue(row.getCell(rUnit)):"",reason:rReason?cellValue(row.getCell(rReason)):"",operation:rOperation?cellValue(row.getCell(rOperation)):"",location:rLocation?cellValue(row.getCell(rLocation)):"",sourceRow:r};
  rejectionDetails.push(detail);
  if(map.has(d)){map.get(d).nok+=detail.qty;map.get(d).records++;}else unmatched.add(d);
 }
 if(unmatched.size)addIssue("Rejection date(s) PPM sheet में नहीं मिलीं: "+[...unmatched].sort().map(displayDate).join(", ")+". Details report में रहेंगी, लेकिन PPM summary में checked quantity उपलब्ध नहीं होगी.");
 daily=[...map.values()].sort((a,b)=>a.date.localeCompare(b.date));
 if(!rejectionDetails.length)addIssue("REJECTION sheet में कोई valid rejection detail row नहीं मिली.");
 if(daily.some(x=>x.checked<x.nok))addIssue("कुछ dates पर Total NOK, Total Checked से ज्यादा है. Export से पहले जाँचें.");
}
function escapeHtml(v){return String(v??"").replace(/[&<>"']/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));}
function render(){
 $("dateCount").textContent=fmt(daily.length);$("recordCount").textContent=fmt(rejectionDetails.length);$("nokCount").textContent=fmt(daily.reduce((a,x)=>a+x.nok,0));$("checkedCount").textContent=fmt(daily.reduce((a,x)=>a+x.checked,0));
 $("dateRows").innerHTML=daily.map(d=>{const ok=d.checked-d.nok,ppm=d.checked>0?d.nok/d.checked*1e6:null,status=d.checked<d.nok?"Checked less than NOK":d.nok===0?"No rejection":"Matched",cls=d.checked<d.nok?"validation-warn":"validation-good";return `<tr><td><b>${displayDate(d.date)}</b></td><td class="num">${fmt(d.checked)}</td><td class="num">${fmt(d.nok)}</td><td class="num">${fmt(ok)}</td><td class="num">${ppm===null?"—":fmt(ppm)}</td><td class="${cls}">${status}</td></tr>`;}).join("")||'<tr><td colspan="6" class="empty">No PPM dates found.</td></tr>';
 $("issuesPanel").hidden=!issues.length;$("issuesList").innerHTML=issues.map(x=>`<li>${escapeHtml(x)}</li>`).join("");$("dataStatus").textContent=issues.length?issues.length+" item(s) to review":"Data matched";$("dataStatus").style.color=issues.length?"#a15c00":"#18794e";$("generateBtn").disabled=!daily.length;
}
function styleCell(cell,{fill="FFFFFF",font="243447",bold=false,size=10,align="left"}={}){cell.fill={type:"pattern",pattern:"solid",fgColor:{argb:"FF"+fill}};cell.font={name:"Aptos",size,bold,color:{argb:"FF"+font}};cell.alignment={vertical:"middle",horizontal:align,wrapText:true};cell.border={bottom:{style:"thin",color:{argb:"FFD9E1E8"}}};}
async function exportReport(){
 const invalid=daily.filter(d=>d.checked<d.nok);if(invalid.length&&!confirm("कुछ dates पर Total Checked से NOK ज्यादा है. क्या warning के साथ report बनानी है?"))return;
 const out=new ExcelJS.Workbook();out.creator="KNEST Quality";out.subject="Daily PPM report";out.created=new Date();const ws=out.addWorksheet("DAILY PPM REPORT");ws.views=[{state:"frozen",ySplit:8}];ws.pageSetup={paperSize:9,orientation:"landscape",fitToPage:true,fitToWidth:1,fitToHeight:0,margins:{left:.2,right:.2,top:.4,bottom:.4,header:.2,footer:.2}};
 [15,15,15,14,13,12,12,20,14,18,15,30,18,18].forEach((w,i)=>ws.getColumn(i+1).width=w);
 ws.mergeCells("A1:N1");ws.getCell("A1").value="KNEST | DAILY PPM REPORT";styleCell(ws.getCell("A1"),{fill:"17365D",font:"FFFFFF",bold:true,size:17,align:"center"});ws.getRow(1).height=32;
 ws.mergeCells("A2:N2");ws.getCell("A2").value="QUALITY REPORT  |  GENERATED "+new Date().toLocaleDateString("en-GB");styleCell(ws.getCell("A2"),{fill:"DCE6F1",font:"17365D",bold:true,size:9,align:"center"});
 const checked=daily.reduce((a,x)=>a+x.checked,0),nok=daily.reduce((a,x)=>a+x.nok,0),ok=checked-nok,ppm=checked>0?nok/checked*1e6:null;
 const kpis=[["PPM DATES",daily.length],["TOTAL CHECKED",checked],["TOTAL OK",ok],["TOTAL NOK",nok],["OVERALL PPM",ppm===null?"—":ppm]];
 const starts=[1,3,5,7,9];kpis.forEach(([label,value],i)=>{const c=starts[i];ws.mergeCells(4,c,4,c+1);ws.mergeCells(5,c,5,c+1);ws.getCell(4,c).value=label;styleCell(ws.getCell(4,c),{fill:"2F75A5",font:"FFFFFF",bold:true,size:9,align:"center"});ws.getCell(5,c).value=value;styleCell(ws.getCell(5,c),{fill:"F5F8FA",font:"243447",bold:true,size:12,align:"center"});if(typeof value==="number")ws.getCell(5,c).numFmt=i===4?"#,##0.0":"#,##0";});
 ws.mergeCells("A7:N7");ws.getCell("A7").value="DATE-WISE PPM SUMMARY + COMPLETE REJECTION DETAILS";styleCell(ws.getCell("A7"),{fill:"17365D",font:"FFFFFF",bold:true,size:10});
 const heads=["DATE","TOTAL CHECKED","TOTAL OK","TOTAL NOK","PPM","IPO","WIDTH","ITEM / PART","LENGTH","BARCODE","UNIT","REJECTION REASON","OPERATION","LOCATION"];heads.forEach((h,i)=>{ws.getCell(8,i+1).value=h;styleCell(ws.getCell(8,i+1),{fill:"2F75A5",font:"FFFFFF",bold:true,align:"center",size:8});});ws.getRow(8).height=26;
 const dates=[...new Set([...daily.map(x=>x.date),...rejectionDetails.map(x=>x.date)])].sort();let row=9;
 for(const date of dates){const d=daily.find(x=>x.date===date)||null,details=rejectionDetails.filter(x=>x.date===date),count=Math.max(1,details.length),first=row,last=row+count-1;
  const vals=[displayDate(date),d?d.checked:"—",d?d.checked-d.nok:"—",d?d.nok:"—",d&&d.checked>0?d.nok/d.checked*1e6:"—"];
  vals.forEach((v,i)=>{const c=ws.getCell(first,i+1);c.value=v;styleCell(c,{fill:first%2?"FFFFFF":"F5F8FA",font:i===3&&d?.nok?"B42318":"243447",bold:i===0||i===3,align:"center",size:9});if(typeof v==="number")c.numFmt=i===4?"#,##0.0":"#,##0";if(last>first)ws.mergeCells(first,i+1,last,i+1);});
  for(let j=0;j<count;j++){const x=details[j],v=x?[x.ipo,x.width,x.item,x.length,x.barcode,x.unit,x.reason,x.operation,x.location]:["","","","","","","","",""];v.forEach((value,i)=>{const c=ws.getCell(first+j,6+i);c.value=value??"";styleCell(c,{fill:(first+j)%2?"FFFFFF":"F5F8FA",font:"243447",align:"center",size:8});});}
  row=last+1;
 }
 ws.autoFilter={from:{row:8,column:1},to:{row:Math.max(8,row-1),column:14}};ws.eachRow(r=>r.eachCell(c=>{if(c.value!==null&&c.value!==undefined)c.alignment={...c.alignment,vertical:"middle",wrapText:true};}));ws.headerFooter.oddFooter="KNEST QUALITY | Page &P of &N";
 const buffer=await out.xlsx.writeBuffer(),blob=new Blob([buffer],{type:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"}),url=URL.createObjectURL(blob),a=document.createElement("a");a.href=url;a.download=(sourceFile.name.replace(/\.(xlsx|xlsm|xls)$/i,"")||"KNEST")+"_FINAL_PPM_REPORT.xlsx";document.body.appendChild(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(url),1500);$("status").textContent="Final single-sheet PPM report downloaded.";
}
async function readExcelFile(file){const buffer=await file.arrayBuffer(),wb=new ExcelJS.Workbook();if(/\.xls$/i.test(file.name)){const legacy=XLSX.read(buffer,{type:"array",cellDates:true});await wb.xlsx.load(XLSX.write(legacy,{bookType:"xlsx",type:"array"}));}else await wb.xlsx.load(buffer);return wb;}
function setFile(file){sourceFile=file;$("fileName").textContent=file?file.name:"No file selected";$("loadBtn").disabled=!file;$("clearBtn").disabled=!file;}
$("fileInput").addEventListener("change",e=>setFile(e.target.files[0]||null));
const zone=$("dropzone");zone.addEventListener("dragover",e=>{e.preventDefault();zone.classList.add("drag");});zone.addEventListener("dragleave",()=>zone.classList.remove("drag"));zone.addEventListener("drop",e=>{e.preventDefault();zone.classList.remove("drag");const f=e.dataTransfer.files?.[0];if(!f)return;if(!/\.(xlsx|xls|xlsm)$/i.test(f.name)){alert("Please select an Excel workbook (.xlsx, .xls, .xlsm).");return;}setFile(f);});
$("loadBtn").addEventListener("click",async()=>{daily=[];rejectionDetails=[];issues=[];$("generateBtn").disabled=true;$("dateCount").textContent=$("recordCount").textContent=$("nokCount").textContent=$("checkedCount").textContent="—";$("dateRows").innerHTML='<tr><td colspan="6" class="empty">Reading workbook…</td></tr>';$("issuesPanel").hidden=true;$("dataStatus").textContent="Reading data";try{$("status").textContent="Reading PPM and REJECTION sheets…";sourceWb=await readExcelFile(sourceFile);parseSource();render();$("status").textContent="Workbook read successfully. Verify warnings before export.";}catch(e){daily=[];rejectionDetails=[];issues=[];$("generateBtn").disabled=true;$("dateRows").innerHTML='<tr><td colspan="6" class="empty">Unable to read workbook. Check the file and try again.</td></tr>';$("dataStatus").textContent="Read failed";$("status").textContent=e.message;alert(e.message);}});
$("generateBtn").addEventListener("click",()=>exportReport().catch(e=>alert("Report generation failed: "+e.message)));
$("clearBtn").addEventListener("click",()=>{sourceFile=null;sourceWb=null;daily=[];rejectionDetails=[];issues=[];$("fileInput").value="";$("fileName").textContent="No file selected";$("loadBtn").disabled=true;$("clearBtn").disabled=true;$("generateBtn").disabled=true;$("dateCount").textContent=$("recordCount").textContent=$("nokCount").textContent=$("checkedCount").textContent="—";$("dateRows").innerHTML='<tr><td colspan="6" class="empty">Upload your PPM workbook to preview date-wise values.</td></tr>';$("issuesPanel").hidden=true;$("dataStatus").textContent="Awaiting data";$("status").textContent="Waiting for workbook.";});
