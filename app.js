"use strict";
const $=id=>document.getElementById(id);
let sourceFile=null, productionFile=null, sourceWb=null, productionWb=null, daily=[], rejectionDetails=[], issues=[];
const norm=v=>String(v??"").trim().toUpperCase().replace(/\s+/g," ").replace(/[._]/g," ");
const asNum=v=>{if(v===null||v===undefined||String(v).trim()==="")return null;if(typeof v==="number")return Number.isFinite(v)?v:null;const n=Number(String(v).replace(/,/g,"").trim());return Number.isFinite(n)?n:null};
const pad=n=>String(n).padStart(2,"0");
const keyDate=(y,m,d)=>`${y}-${pad(m)}-${pad(d)}`;
const fmt=n=>Number(n||0).toLocaleString("en-IN",{maximumFractionDigits:2});
const displayDate=k=>{const [y,m,d]=k.split("-");return `${d}/${m}/${y}`;};
function cellValue(cell){const v=cell?.value;if(v&&typeof v==="object"&&v.result!==undefined)return v.result;return v;}
function dateKey(v){
 const valid=(y,m,d)=>{
  if(!Number.isInteger(y)||!Number.isInteger(m)||!Number.isInteger(d)||y<1900||y>2200||m<1||m>12||d<1||d>31)return null;
  const dt=new Date(Date.UTC(y,m-1,d));
  return dt.getUTCFullYear()===y&&dt.getUTCMonth()===m-1&&dt.getUTCDate()===d?keyDate(y,m,d):null;
 };
 if(v instanceof Date&&!isNaN(v))return valid(v.getFullYear(),v.getMonth()+1,v.getDate());
 if(typeof v==="number"){
  const p=XLSX.SSF.parse_date_code(v);
  if(p)return valid(p.y,p.m,p.d);
 }
 if(typeof v==="string"){
  const s=v.trim();
  let a=s.match(/^(\d{1,2})[\/.-](\d{1,2})[\/.-](\d{4})$/);
  if(a){
   const first=+a[1],second=+a[2],year=+a[3];
   if(first>12&&second<=12)return valid(year,second,first);
   if(second>12&&first<=12)return valid(year,first,second);
   return valid(year,second,first);
  }
  let b=s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
  if(b)return valid(+b[1],+b[2],+b[3]);
 }
 return null;
}
function findHeader(ws,required,limit=30){for(let r=1;r<=Math.min(ws.rowCount,limit);r++){const vals=ws.getRow(r).values.map(norm);if(required.every(x=>vals.includes(x)))return r;}return 0;}
function headers(ws,r){const out={};ws.getRow(r).eachCell((cell,col)=>{out[norm(cellValue(cell))]=col;});return out;}
function pick(h,names){for(const n of names){const k=norm(n);if(h[k])return h[k];}return 0;}
function addIssue(msg){if(!issues.includes(msg))issues.push(msg);}
function parseSource(){
 const rej=sourceWb.worksheets.find(s=>norm(s.name)==="REJECTION");
 if(!rej)throw Error("PPM / Rejection workbook में REJECTION sheet नहीं मिली.");
 const rh=findHeader(rej,["DATE","QTY"]);
 if(!rh)throw Error("REJECTION sheet में DATE और QTY headers नहीं मिले.");
 const prodSheet=productionWb.worksheets.find(s=>findHeader(s,["DATE","QTY"]));
 if(!prodSheet)throw Error("Daily Production Excel में DATE और Qty columns नहीं मिले.");
 const ph=findHeader(prodSheet,["DATE","QTY"]), hp=headers(prodSheet,ph), hr=headers(rej,rh);
 const pDate=pick(hp,["DATE"]),pQty=pick(hp,["QTY","QUANTITY","PRODUCTION QTY"]);
 const rDate=pick(hr,["DATE"]),rQty=pick(hr,["QTY","QUANTITY","REJECTION QTY"]);
 const rWidth=pick(hr,["WIDTH","WIDHT"]),rItem=pick(hr,["ITEM","PART NAME","REJECT PART NAME"]),rLength=pick(hr,["LENGTH"]),rIpo=pick(hr,["IPO","IPO CODE"]),rBarcode=pick(hr,["BARCODE","BAR CODE"]),rReason=pick(hr,["REJECTION REASON","REASON","ISSUE/PROBLEM"]),rOperation=pick(hr,["OPERATION"]),rUnit=pick(hr,["UNIT","UNIT OF MFG"]),rLocation=pick(hr,["LOCATION"]);
 if(!pDate||!pQty)throw Error("Daily Production Excel में DATE और Qty columns आवश्यक हैं.");
 if(!rDate||!rQty)throw Error("REJECTION sheet में DATE और QTY columns आवश्यक हैं.");
 const map=new Map();let invalidProduction=0;
 for(let r=ph+1;r<=prodSheet.rowCount;r++){
  const row=prodSheet.getRow(r),raw=cellValue(row.getCell(pDate));if(raw===null||raw==="")continue;
  const d=dateKey(raw),q=asNum(cellValue(row.getCell(pQty)));
  if(!d||q===null||q<0){invalidProduction++;continue;}
  if(!map.has(d))map.set(d,{date:d,checked:0,nok:0,records:0});
  map.get(d).checked+=q;
 }
 if(!map.size)throw Error("Daily Production Excel से valid Date और Qty records नहीं मिले.");
 if(invalidProduction)addIssue(invalidProduction+" Production row(s) में date या Qty invalid था; वे Total Checked में शामिल नहीं किए गए.");
 addIssue("Total Checked अब Daily Production Excel के Qty कॉलम को date-wise जोड़कर निकाला गया है.");
 rejectionDetails=[];let unmatchedDates=new Set(),invalidRejections=0;
 for(let r=rh+1;r<=rej.rowCount;r++){
  const row=rej.getRow(r),raw=cellValue(row.getCell(rDate));if(raw===null||raw==="")continue;
  const d=dateKey(raw);if(!d){addIssue("REJECTION row "+r+": unrecognized date; record excluded from date totals.");continue;}
  const q=asNum(cellValue(row.getCell(rQty)));if(q===null||q<0){invalidRejections++;continue;}
  const detail={date:d,qty:q,width:rWidth?cellValue(row.getCell(rWidth)):"",item:rItem?cellValue(row.getCell(rItem)):"",length:rLength?cellValue(row.getCell(rLength)):"",ipo:rIpo?cellValue(row.getCell(rIpo)):"",barcode:rBarcode?cellValue(row.getCell(rBarcode)):"",unit:rUnit?cellValue(row.getCell(rUnit)):"",reason:rReason?cellValue(row.getCell(rReason)):"",operation:rOperation?cellValue(row.getCell(rOperation)):"",location:rLocation?cellValue(row.getCell(rLocation)):"",sourceRow:r};
  rejectionDetails.push(detail);if(map.has(d)){map.get(d).nok+=q;map.get(d).records++;}else unmatchedDates.add(d);
 }
 if(invalidRejections)addIssue(invalidRejections+" REJECTION row(s) में QTY blank/invalid था; NOK total में शामिल नहीं किया गया.");
 if(unmatchedDates.size)addIssue("Rejection date(s) not present in Production date list: "+[...unmatchedDates].sort().map(displayDate).join(", ")+". Details retained below but not included in date-wise PPM totals.");
 daily=[...map.values()].sort((a,b)=>a.date.localeCompare(b.date));
 if(!rejectionDetails.length)addIssue("No valid rejection detail rows were found.");
 if(daily.some(x=>x.checked<x.nok))addIssue("One or more dates have Total Checked lower than Total NOK. Review these values before using the report.");
}
function render(){
 $("dateCount").textContent=fmt(daily.length);$("recordCount").textContent=fmt(rejectionDetails.length);$("nokCount").textContent=fmt(daily.reduce((a,x)=>a+x.nok,0)+rejectionDetails.filter(x=>!daily.some(d=>d.date===x.date)).reduce((a,x)=>a+x.qty,0));$("checkedCount").textContent=fmt(daily.filter(x=>x.checked!==null).length);
 $("dateRows").innerHTML=daily.map(d=>{const checked=d.checked,ok=checked===null?"—":fmt(checked-d.nok),ppm=checked===null||checked<=0?"—":fmt(d.nok/checked*1000000),status=checked===null?"Checked quantity missing":checked<d.nok?"Checked less than NOK":d.nok===0?"No rejection":"Matched";const cls=checked===null||checked<d.nok?"validation-warn": "validation-good";return `<tr><td><b>${displayDate(d.date)}</b></td><td class="num">${checked===null?"Not entered":fmt(checked)}</td><td class="num">${fmt(d.nok)}</td><td class="num">${ok}</td><td class="num">${ppm}</td><td class="${cls}">${status}</td></tr>`;}).join("")||'<tr><td colspan="6" class="empty">No PPM dates found.</td></tr>';
 $("issuesPanel").hidden=!issues.length;$("issuesList").innerHTML=issues.map(x=>`<li>${escapeHtml(x)}</li>`).join("");$("dataStatus").textContent=issues.length?issues.length+" item(s) to review":"Data matched";$("dataStatus").style.color=issues.length?"#a15c00":"#18794e";$("generateBtn").disabled=!daily.length;
}
function escapeHtml(v){return String(v??"").replace(/[&<>"']/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));}
function excelCell(v){return v===null||v===undefined?"":v instanceof Date?v:String(v);}
function styleCell(cell,{fill="FFFFFF",font="243447",bold=false,size=10,align="left"}={}){cell.fill={type:"pattern",pattern:"solid",fgColor:{argb:"FF"+fill}};cell.font={name:"Aptos",size,bold,color:{argb:"FF"+font}};cell.alignment={vertical:"middle",horizontal:align,wrapText:true};cell.border={bottom:{style:"thin",color:{argb:"FFD9E1E8"}}};}
async function exportReport(){
 const invalid=daily.filter(d=>d.checked!==null&&d.checked<d.nok);if(invalid.length&&!confirm("Some dates have Total Checked lower than Total NOK. Generate report with these flagged values?"))return;
 const out=new ExcelJS.Workbook();out.creator="KNEST Quality";out.subject="Daily PDI and PPM report";out.created=new Date();const ws=out.addWorksheet("DAILY PPM REPORT");ws.views=[{state:"frozen",ySplit:8}];ws.pageSetup={paperSize:9,orientation:"landscape",fitToPage:true,fitToWidth:1,fitToHeight:0,margins:{left:.2,right:.2,top:.4,bottom:.4,header:.2,footer:.2}};
 const widths=[15,15,15,14,13,12,12,14,20,14,18,15,30,18];widths.forEach((w,i)=>ws.getColumn(i+1).width=w);
 ws.mergeCells("A1:N1");ws.getCell("A1").value="DAILY PDI REPORT";styleCell(ws.getCell("A1"),{fill:"17365D",font:"FFFFFF",bold:true,size:17,align:"center"});ws.getRow(1).height=32;
 ws.mergeCells("A2:N2");ws.getCell("A2").value="KNEST QUALITY  |  GENERATED "+new Date().toLocaleDateString("en-GB");styleCell(ws.getCell("A2"),{fill:"DCE6F1",font:"17365D",bold:true,size:9,align:"center"});ws.getRow(2).height=21;
 const totalChecked=daily.reduce((a,x)=>a+(x.checked??0),0),hasMissing=daily.some(x=>x.checked===null),totalNok=daily.reduce((a,x)=>a+x.nok,0),totalOk=totalChecked-totalNok,overallPpm=totalChecked>0?totalNok/totalChecked*1e6:null;
 ws.mergeCells("A4:B4");ws.mergeCells("C4:D4");ws.mergeCells("E4:F4");ws.mergeCells("G4:H4");ws.mergeCells("I4:J4");
 const kpis=[["MONTHLY SUMMARY",""],["TOTAL CHECKED",totalChecked],["TOTAL OK",totalOk],["TOTAL NOK",totalNok],["PPM",overallPpm===null?"—":overallPpm]];
 const kcols=[1,3,5,7,9];kpis.forEach(([label,value],i)=>{const c=kcols[i];const l=ws.getCell(4,c);l.value=label;styleCell(l,{fill:i===0?"17365D":"2F75A5",font:"FFFFFF",bold:true,size:9,align:"center"});if(i>0){ws.mergeCells(5,c,5,c+1);const v=ws.getCell(5,c);v.value=value;styleCell(v,{fill:"F5F8FA",font:"243447",bold:true,size:12,align:"center"});if(typeof value==="number")v.numFmt=i===4?"#,##0.0":"#,##0";}});
 ws.mergeCells("A7:N7");ws.getCell("A7").value=hasMissing?"DATE-WISE REPORT  |  Missing Total Checked values are not estimated.":"DATE-WISE REPORT";styleCell(ws.getCell("A7"),{fill:"17365D",font:"FFFFFF",bold:true,size:10});
 const heads=["DATE","TOTAL CHECKED","TOTAL OK","TOTAL NOK","PPM","IPO","WIDTH","ITEM","LENGTH","BARCODE","UNIT","REJECTION REASON","OPERATION","LOCATION"];heads.forEach((h,i)=>{ws.getCell(8,i+1).value=h;styleCell(ws.getCell(8,i+1),{fill:"2F75A5",font:"FFFFFF",bold:true,align:"center",size:8});});ws.getRow(8).height=25;
 const monthKeys=[...new Set(daily.map(d=>d.date.slice(0,7)))].sort(),calendar=new Set();
 for(const mk of monthKeys){const [yy,mm]=mk.split("-").map(Number),days=new Date(yy,mm,0).getDate();for(let day=1;day<=days;day++)calendar.add(String(yy)+"-"+pad(mm)+"-"+pad(day));}
 for(const x of rejectionDetails)calendar.add(x.date);
 const groups=[...calendar].sort().map(date=>({date,daily:daily.find(d=>d.date===date)||null,details:rejectionDetails.filter(x=>x.date===date)}));
 let row=9;
 for(const g of groups){const count=Math.max(1,g.details.length),first=row,last=row+count-1,d=g.daily;
  const summary=[displayDate(g.date),d?.checked===null||!d?"—":d.checked,d?.checked===null||!d?"—":d.checked-d.nok,d?d.nok:0,d&&d.checked!==null&&d.checked>0?d.nok/d.checked*1e6:d&&d.checked===0?"—":d?"—":"0"];
  summary.forEach((v,i)=>{const c=ws.getCell(first,i+1);c.value=v;styleCell(c,{fill:first%2?"FFFFFF":"F5F8FA",font:i===3&&d?.nok?"B42318":"243447",bold:i===0||i===3,align:"center",size:9});if(i>0&&typeof v==="number")c.numFmt=i===4?"#,##0":"#,##0";if(last>first)ws.mergeCells(first,i+1,last,i+1);});
  for(let j=0;j<count;j++){const detail=g.details[j],vals=detail?[detail.ipo,detail.width,detail.item,detail.length,detail.barcode,detail.unit,detail.reason,detail.operation,detail.location]:["","","","","","","","",""];vals.forEach((v,i)=>{const c=ws.getCell(first+j,6+i);c.value=excelCell(v);styleCell(c,{fill:(first+j)%2?"FFFFFF":"F5F8FA",font:"243447",align:"center",size:8});});}
  if(!d&&g.details.length)ws.getCell(first,1).font={name:"Aptos",size:9,bold:true,color:{argb:"FFB42318"}};
  row=last+1;
 }
 ws.autoFilter={from:{row:8,column:1},to:{row:Math.max(8,row-1),column:14}};ws.eachRow(r=>r.eachCell(c=>{if(c.value!==null&&c.value!==undefined)c.alignment={...c.alignment,vertical:"middle",wrapText:true};}));
 ws.headerFooter.oddFooter="KNEST QUALITY | Page &P of &N";const buffer=await out.xlsx.writeBuffer();const blob=new Blob([buffer],{type:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"});const url=URL.createObjectURL(blob);const a=document.createElement("a");a.href=url;a.download=(sourceFile.name.replace(/\.(xlsx|xlsm|xls)$/i,"")||"KNEST")+"_FINAL_PPM_REPORT.xlsx";document.body.appendChild(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(url),1500);$("status").textContent="Final single-sheet report downloaded.";
}
async function readExcelFile(file){
 const buffer=await file.arrayBuffer(),wb=new ExcelJS.Workbook();
 if(/\.xls$/i.test(file.name)){const legacy=XLSX.read(buffer,{type:"array",cellDates:true});await wb.xlsx.load(XLSX.write(legacy,{bookType:"xlsx",type:"array"}));}
 else await wb.xlsx.load(buffer);
 return wb;
}
function refreshLoadButton(){$("loadBtn").disabled=!(sourceFile&&productionFile);}
$("fileInput").addEventListener("change",e=>{sourceFile=e.target.files[0]||null;$("fileName").textContent=sourceFile?sourceFile.name:"No file selected";refreshLoadButton();$("clearBtn").disabled=!(sourceFile||productionFile);});
$("productionInput").addEventListener("change",e=>{productionFile=e.target.files[0]||null;$("productionFileName").textContent=productionFile?productionFile.name:"No file selected";refreshLoadButton();$("clearBtn").disabled=!(sourceFile||productionFile);});
function bindDropzone(zoneId,inputId,nameId,setFile){
 const zone=$(zoneId);
 zone.addEventListener("dragover",e=>{e.preventDefault();zone.classList.add("drag");});
 zone.addEventListener("dragleave",()=>zone.classList.remove("drag"));
 zone.addEventListener("drop",e=>{
  e.preventDefault();zone.classList.remove("drag");
  const file=e.dataTransfer.files?.[0]||null;
  if(!file)return;
  if(!/\.(xlsx|xls|xlsm)$/i.test(file.name)){alert("Please select an Excel workbook (.xlsx, .xls, .xlsm).");return;}
  setFile(file);$(nameId).textContent=file.name;refreshLoadButton();
  $("clearBtn").disabled=!(sourceFile||productionFile);
 });
}
bindDropzone("dropzone","fileInput","fileName",file=>sourceFile=file);
bindDropzone("productionDropzone","productionInput","productionFileName",file=>productionFile=file);
$("loadBtn").addEventListener("click",async()=>{
 daily=[];rejectionDetails=[];issues=[];
 $("generateBtn").disabled=true;$("dateCount").textContent=$("recordCount").textContent=$("nokCount").textContent=$("checkedCount").textContent="—";
 $("dateRows").innerHTML='<tr><td colspan="6" class="empty">Reading workbooks…</td></tr>';
 $("issuesPanel").hidden=true;$("dataStatus").textContent="Reading data";
 try{
  $("status").textContent="Reading both Excel workbooks…";
  sourceWb=await readExcelFile(sourceFile);productionWb=await readExcelFile(productionFile);
  parseSource();render();
  $("status").textContent="Both workbooks read successfully. Verify warnings before export.";
 }catch(e){
  daily=[];rejectionDetails=[];issues=[];
  $("generateBtn").disabled=true;$("dateRows").innerHTML='<tr><td colspan="6" class="empty">Unable to read workbook. Check the file and try again.</td></tr>';
  $("dataStatus").textContent="Read failed";$("status").textContent=e.message;
  alert(e.message);
 }
});
$("generateBtn").addEventListener("click",()=>exportReport().catch(e=>alert("Report generation failed: "+e.message)));
$("clearBtn").addEventListener("click",()=>{sourceFile=null;productionFile=null;sourceWb=null;productionWb=null;daily=[];rejectionDetails=[];issues=[];$("fileInput").value="";$("productionInput").value="";$("fileName").textContent="No file selected";$("productionFileName").textContent="No file selected";$("loadBtn").disabled=true;$("clearBtn").disabled=true;$("generateBtn").disabled=true;$("dateCount").textContent=$("recordCount").textContent=$("nokCount").textContent=$("checkedCount").textContent="—";$("dateRows").innerHTML='<tr><td colspan="6" class="empty">Upload both workbooks to preview date-wise values.</td></tr>';$("issuesPanel").hidden=true;$("dataStatus").textContent="Awaiting data";$("status").textContent="Waiting for workbooks.";});
