"use strict";
const $=id=>document.getElementById(id);
let sourceFile=null, sourceWb=null, daily=[], rejectionDetails=[], issues=[];
const norm=v=>String(v??"").trim().toUpperCase().replace(/\s+/g," ").replace(/[._]/g," ");
const asNum=v=>{if(v===null||v===undefined||String(v).trim()==="")return null;if(typeof v==="number")return Number.isFinite(v)?v:null;const n=Number(String(v).replace(/,/g,"").trim());return Number.isFinite(n)?n:null};
const pad=n=>String(n).padStart(2,"0");
const keyDate=(y,m,d)=>`${y}-${pad(m)}-${pad(d)}`;
const fmt=n=>Number(n||0).toLocaleString("en-IN",{maximumFractionDigits:2});
const displayDate=k=>{const [y,m,d]=k.split("-");return `${d}/${m}/${y}`;};
function cellValue(cell){const v=cell?.value;if(v&&typeof v==="object"&&v.result!==undefined)return v.result;return v;}
function dateKey(v,repairContext=false){
 if(v instanceof Date&&!isNaN(v)){let y=v.getFullYear(),m=v.getMonth()+1,d=v.getDate();if(repairContext&&d===12&&m>=1&&m<=12)return keyDate(y,12,m);return keyDate(y,m,d);}
 if(typeof v==="number"){const p=XLSX.SSF.parse_date_code(v);if(p){let y=p.y,m=p.m,d=p.d;if(repairContext&&d===12&&m>=1&&m<=12)return keyDate(y,12,m);return keyDate(y,m,d);}}
 if(typeof v==="string"){const s=v.trim();let a=s.match(/^(\d{1,2})[\/.-](\d{1,2})[\/.-](\d{4})$/);if(a){let d=+a[1],m=+a[2],y=+a[3];if(d>12&&m<=12)return keyDate(y,m,d);if(m>12&&d<=12)return keyDate(y,d,m);return keyDate(y,m,d);}let b=s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);if(b)return keyDate(+b[1],+b[2],+b[3]);}
 return null;
}
function findHeader(ws,required,limit=30){for(let r=1;r<=Math.min(ws.rowCount,limit);r++){const vals=ws.getRow(r).values.map(norm);if(required.every(x=>vals.includes(x)))return r;}return 0;}
function headers(ws,r){const out={};ws.getRow(r).eachCell((cell,col)=>{out[norm(cellValue(cell))]=col;});return out;}
function pick(h,names){for(const n of names){const k=norm(n);if(h[k])return h[k];}return 0;}
function addIssue(msg){if(!issues.includes(msg))issues.push(msg);}
function parseSource(){
 const ppm=sourceWb.worksheets.find(s=>/ppm/i.test(s.name));if(!ppm)throw Error("PPM sheet not found. Expected a sheet name containing PPM.");
 const rej=sourceWb.worksheets.find(s=>norm(s.name)==="REJECTION");if(!rej)throw Error("REJECTION sheet not found.");
 const ph=findHeader(ppm,["DATE"]);const rh=findHeader(rej,["DATE","QTY"]);if(!ph)throw Error("Could not find DATE header in PPM sheet.");if(!rh)throw Error("Could not find DATE and QTY headers in REJECTION sheet.");
 const hp=headers(ppm,ph),hr=headers(rej,rh),pDate=pick(hp,["DATE"]),pChecked=pick(hp,["TOTAL CHECKED","TOTAL CHECKED QTY","TOTAL CHECK","CHECKED QTY"]),rDate=pick(hr,["DATE"]),rQty=pick(hr,["QTY","QUANTITY","REJECTION QTY"]),rWidth=pick(hr,["WIDTH","WIDHT"]),rItem=pick(hr,["ITEM","PART NAME","REJECT PART NAME"]),rLength=pick(hr,["LENGTH"]),rIpo=pick(hr,["IPO","IPO CODE"]),rBarcode=pick(hr,["BARCODE","BAR CODE"]),rReason=pick(hr,["REJECTION REASON","REASON","ISSUE/PROBLEM"]),rOperation=pick(hr,["OPERATION"]),rUnit=pick(hr,["UNIT","UNIT OF MFG"]),rLocation=pick(hr,["LOCATION"]);
 if(!pDate||!pChecked)throw Error("PPM sheet must contain DATE and TOTAL CHECKED columns.");if(!rDate||!rQty)throw Error("REJECTION sheet must contain DATE and QTY columns.");
 // Detect the known December workbook date-storage defect: Excel dates Jan-12 through Dec-12 were intended as 1-Dec through 12-Dec.
 let rawDateCells=[];for(let r=ph+1;r<=ppm.rowCount;r++){const v=cellValue(ppm.getRow(r).getCell(pDate));if(v instanceof Date)rawDateCells.push(v);}
 const decRepair=rawDateCells.length>=8&&rawDateCells.filter(d=>d.getDate()===12).length>=8&&rawDateCells.every(d=>d.getDate()===12)&&rawDateCells.some(d=>d.getMonth()===0)&&rawDateCells.some(d=>d.getMonth()===11);
 if(decRepair)addIssue("PPM date correction applied: source dates stored as Jan-12 to Dec-12 were interpreted as 01-Dec to 12-Dec, based on the December report period.");
 const map=new Map();let missingDateCount=0,missingChecked=[];
 for(let r=ph+1;r<=ppm.rowCount;r++){const row=ppm.getRow(r),raw=cellValue(row.getCell(pDate));if(raw===null||raw==="")continue;const d=dateKey(raw,decRepair);if(!d){addIssue("PPM row "+r+": unrecognized date '"+String(raw)+"'.");continue;}const checked=asNum(cellValue(row.getCell(pChecked)));if(!map.has(d))map.set(d,{date:d,checked:null,nok:0,records:0});const item=map.get(d);if(checked!==null){if(item.checked!==null){item.checked+=checked;addIssue(displayDate(d)+": multiple PPM rows found; Total Checked values were added.");}else item.checked=checked;}else missingChecked.push(displayDate(d));}
 if(!map.size)throw Error("No valid dated records found in the PPM sheet.");
 if(missingChecked.length)addIssue("Total Checked is blank for: "+[...new Set(missingChecked)].join(", ")+". These dates remain in the report with PPM unavailable; values are not assumed to be zero.");
 rejectionDetails=[];let invalidQty=0,unmatchedDates=new Set();
 for(let r=rh+1;r<=rej.rowCount;r++){const row=rej.getRow(r),raw=cellValue(row.getCell(rDate));if(raw===null||raw==="")continue;const d=dateKey(raw);if(!d){addIssue("REJECTION row "+r+": unrecognized date; record excluded from date totals.");continue;}const q=asNum(cellValue(row.getCell(rQty)));if(q===null||q<0){invalidQty++;addIssue("REJECTION row "+r+": QTY is blank or invalid; record excluded from NOK total.");continue;}
 const detail={date:d,qty:q,width:rWidth?cellValue(row.getCell(rWidth)):"",item:rItem?cellValue(row.getCell(rItem)):"",length:rLength?cellValue(row.getCell(rLength)):"",ipo:rIpo?cellValue(row.getCell(rIpo)):"",barcode:rBarcode?cellValue(row.getCell(rBarcode)):"",unit:rUnit?cellValue(row.getCell(rUnit)):"",reason:rReason?cellValue(row.getCell(rReason)):"",operation:rOperation?cellValue(row.getCell(rOperation)):"",location:rLocation?cellValue(row.getCell(rLocation)):"",sourceRow:r};
 rejectionDetails.push(detail);if(map.has(d)){const item=map.get(d);item.nok+=q;item.records++;}else unmatchedDates.add(d);
 }
 if(unmatchedDates.size)addIssue("Rejection date(s) not present in PPM date list: "+[...unmatchedDates].sort().map(displayDate).join(", ")+". Their details are retained in the rejection section but not added to PPM date summary.");
 daily=[...map.values()].sort((a,b)=>a.date.localeCompare(b.date));
 const monthlyHeader=norm(cellValue(ppm.getCell(2,2))),monthlyTotal=asNum(cellValue(ppm.getCell(3,2))),dailyChecked=daily.reduce((sum,x)=>sum+(x.checked??0),0);
 if(monthlyHeader.includes("TOTAL CHECKED")&&monthlyTotal!==null&&monthlyTotal!==dailyChecked)addIssue("PPM monthly summary Total Checked ("+fmt(monthlyTotal)+") differs from the sum of available date-wise Total Checked ("+fmt(dailyChecked)+"). Date-wise values are used for the report; confirm missing daily quantities with the source owner.");
 if(rejectionDetails.length===0)addIssue("No valid rejection detail rows were found.");
 if(daily.some(x=>x.checked!==null&&x.checked<x.nok))addIssue("One or more dates have Total Checked lower than Total NOK. Review these values before using the report.");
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
$("fileInput").addEventListener("change",e=>{sourceFile=e.target.files[0]||null;if(sourceFile){$("fileName").textContent=sourceFile.name;$("loadBtn").disabled=false;$("clearBtn").disabled=false;$("status").textContent="File selected. Read workbook data."; }});
$("dropzone").addEventListener("dragover",e=>{e.preventDefault();$("dropzone").classList.add("drag");});$("dropzone").addEventListener("dragleave",()=>$("dropzone").classList.remove("drag"));$("dropzone").addEventListener("drop",e=>{e.preventDefault();$("dropzone").classList.remove("drag");sourceFile=e.dataTransfer.files[0]||null;if(sourceFile){$("fileName").textContent=sourceFile.name;$("loadBtn").disabled=false;$("clearBtn").disabled=false;}});
$("loadBtn").addEventListener("click",async()=>{try{$("status").textContent="Reading workbook…";const buffer=await sourceFile.arrayBuffer();sourceWb=new ExcelJS.Workbook();if(/\.xls$/i.test(sourceFile.name)){const legacy=XLSX.read(buffer,{type:"array",cellDates:true});await sourceWb.xlsx.load(XLSX.write(legacy,{bookType:"xlsx",type:"array"}));}else{await sourceWb.xlsx.load(buffer);}issues=[];parseSource();render();$("status").textContent="Workbook read successfully. Verify warnings before export.";}catch(e){$("status").textContent=e.message;$("dataStatus").textContent="Read failed";alert(e.message);}});
$("generateBtn").addEventListener("click",()=>exportReport().catch(e=>alert("Report generation failed: "+e.message)));
$("clearBtn").addEventListener("click",()=>{sourceFile=null;sourceWb=null;daily=[];rejectionDetails=[];issues=[];$("fileInput").value="";$("fileName").textContent="No file selected";$("loadBtn").disabled=true;$("clearBtn").disabled=true;$("generateBtn").disabled=true;$("dateCount").textContent=$("recordCount").textContent=$("nokCount").textContent=$("checkedCount").textContent="—";$("dateRows").innerHTML='<tr><td colspan="6" class="empty">Upload a workbook to preview date-wise values.</td></tr>';$("issuesPanel").hidden=true;$("dataStatus").textContent="Awaiting data";$("status").textContent="Waiting for workbook.";});
