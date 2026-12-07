Welcome to the PRQA wiki!
<!DOCTYPE html>
<html lang="th">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0"> <title>QA Weekly Dashboard</title>

<script src="https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js"></script>
<script src="https://cdn.jsdelivr.net/npm/chart.js@4.4.1/dist/chart.umd.min.js"></script>

<style>
*{box-sizing:border-box}
body{
margin:0;
font-family:Arial,Tahoma,sans-serif;
background:#f1f5f9;
color:#1e293b;
}
header{
background:#123b63;
color:white;
padding:22px;
}
header h1{margin:0}
header p{margin:8px 0 0;color:#dbeafe}
.container{max-width:1500px;margin:auto;padding:20px}
.panel,.kpi{
background:white;
border-radius:12px;
padding:18px;
box-shadow:0 2px 8px #0000000c;
}
.panel{margin-bottom:18px}
.toolbar{
display:flex;gap:10px;
align-items:center;flex-wrap:wrap;
}
button,.upload{
background:#1769aa;
color:white;
border:0;border-radius:7px;
padding:11px 16px;
cursor:pointer;font-weight:bold;
}
button:hover,.upload:hover{background:#0c4a78}
button.danger{background:#b91c1c}
input[type=file]{display:none}
input,select{
padding:10px;
border:1px solid #cbd5e1;
border-radius:7px;
}
.kpis{
display:grid;
grid-template-columns:repeat(3,1fr);
gap:14px;margin-bottom:18px;
}
.kpi{border-left:5px solid #1769aa}
.kpi.open{border-left-color:#d97706}
.kpi.close{border-left-color:#16a34a}
.kpi.unknown{border-left-color:#64748b}
.kpi small{color:#64748b}
.kpi h2{font-size:30px;margin:10px 0 0;color:#123b63} .kpi.open h2{color:#d97706} .kpi.close h2{color:#16a34a} .charts{ display:grid; grid-template-columns:repeat(2,minmax(0,1fr));
gap:16px;
}
.chartbox{height:300px}
h3{color:#123b63;margin-top:0}
.tablebox{overflow:auto;max-height:520px}
table{
width:100%;min-width:1000px;
border-collapse:collapse;font-size:13px;
}
th,td{
padding:10px;
border-bottom:1px solid #ddd;
text-align:left;
}
th{background:#123b63;color:white;position:sticky;top:0}
tr:hover{background:#eff6ff}
.filters{display:flex;gap:8px;flex-wrap:wrap;margin-bottom:12px}
.status{font-size:13px;color:#166534}
.note{font-size:12px;color:#64748b}
@media(max-width:800px){
.kpis{grid-template-columns:repeat(2,1fr)}
.charts{grid-template-columns:1fr}
.container{padding:10px}
}
</style>
</head>

<body>

<header>
<h1>QA WEEKLY DASHBOARD</h1>
<p>QA EXPRESS MODEL : T713E / T713 / T513</p> </header>

<div class="container">

<!-- IMPORT -->
<div class="panel">
<h3>Excel Data Import</h3>

<div class="toolbar">
<label class="upload" for="excelFile">เลือกไฟล์ Excel</label> <input type="file" id="excelFile" accept=".xlsx,.xls,.xlsm,.csv">

<button onclick="exportCSV()">Export CSV</button> <button onclick="loadSample()">ข้อมูลตัวอย่าง</button>
<button class="danger" onclick="clearData()">ล้างข้อมูล</button>

<span id="status" class="status">กรุณาเลือกไฟล์ Excel</span> </div>

<p class="note">
รองรับ Excel และ CSV ต้องเชื่อมต่อ Internet เพื่อโหลดระบบอ่านไฟล์และกราฟ
</p>
</div>

<!-- KPI -->
<div class="kpis">

<div class="kpi">
<small>จำนวนปัญหาทั้งหมด</small>
<h2 id="total">0</h2>
</div>

<div class="kpi open">
<small>OPEN Issues</small>
<h2 id="openCount">0</h2>
</div>

<div class="kpi close">
<small>CLOSE Issues</small>
<h2 id="closeCount">0</h2>
</div>

<div class="kpi unknown">
<small>ไม่ระบุสถานะ</small>
<h2 id="unknownStatus">0</h2>
</div>

<div class="kpi">
<small>จำนวน Model</small>
<h2 id="modelCount">0</h2>
</div>

<div class="kpi">
<small>จำนวนเดือนที่พบปัญหา</small>
<h2 id="monthCount">0</h2>
</div>

</div>

<!-- CHARTS -->
<div class="charts">

<div class="panel">
<h3>Monthly QA Problem</h3>
<div class="chartbox">
<canvas id="monthlyChart"></canvas>
</div>
</div>

<div class="panel">
<h3>Monthly OPEN vs CLOSE</h3>
<div class="chartbox">
<canvas id="statusChart"></canvas>
</div>
</div>

<div class="panel">
<h3>Problem by Model</h3>
<div class="chartbox">
<canvas id="modelChart"></canvas>
</div>
</div>

<div class="panel">
<h3>Top 10 Trouble Title</h3>
<div class="chartbox">
<canvas id="troubleChart"></canvas>
</div>
</div>

<div class="panel">
<h3>Cause Category</h3>
<div class="chartbox">
<canvas id="causeChart"></canvas>
</div>
</div>

</div>

<!-- TABLE -->
<div class="panel">

<h3>QA Issue Tracking</h3>

<div class="filters">

<input id="search"
placeholder="ค้นหาปัญหา..."
oninput="renderTable()">

<select id="modelFilter" onchange="renderTable()"> <option value="">ทุก Model</option> </select>

<select id="monthFilter" onchange="renderTable()"> <option value="">ทุกเดือน</option>
</select>

<select id="statusFilter" onchange="renderTable()"> <option value="">ทุก Status</option> <option value="OPENING">OPEN</option> <option value="CLOSE">CLOSE</option> <option value="UNKNOWN">ไม่ระบุ</option>
</select>

</div>

<div class="tablebox">
<table>
<thead>
<tr>
<th>DATE</th>
<th>MODEL</th>
<th>EXPRESS NO</th>
<th>TROUBLE TITLE</th>
<th>SYMPTOM</th>
<th>CAUSE CATEGORY</th>
<th>STATUS</th>
</tr>
</thead>
<tbody id="tableBody">
<tr><td colspan="7">กรุณา Import Excel</td></tr> </tbody> </table> </div>

<p id="count" class="note">แสดง 0 รายการ</p>
</div>

</div>

<script>

/* =========================
1. GLOBAL DATA
========================= */

let data=[];
let charts={};

const months=[
"ม.ค.","ก.พ.","มี.ค.","เม.ย.",
"พ.ค.","มิ.ย.","ก.ค.","ส.ค.",
"ก.ย.","ต.ค.","พ.ย.","ธ.ค."
];


/* =========================
2. EXCEL COLUMN MAPPING
========================= */

const aliases={

date:["DATE","OCCUR DATE","OCCURRED DATE","วันที่"],
month:["MONTH","เดือน"],
model:["MODEL","MODEL NAME"],
express:["EXPRESS NO","EXPRESS NUMBER"], trouble:["TROUBLE TITLE","TROUBLE"], symptom:["SYMPTOM OF DETAIL","SYMPTOM"], cause:["CAUSE CATEGORY","SYMPTOM CATEGORY"], status:["ALL STATUS","RANK","ISSUE STATUS"]

};

function normalize(v){
return String(v??"")
.trim()
.toUpperCase()
.replace(/[\r\n]/g," ")
.replace(/[._-]/g," ")
.replace(/\s+/g," ");
}

function findColumn(headers,key){

let h=headers.map(normalize);

for(let a of aliases[key]){
let i=h.findIndex(x=>x===normalize(a));
if(i>=0)return i;
}

for(let a of aliases[key]){
let i=h.findIndex(x=>x.includes(normalize(a)));
if(i>=0)return i;
}

return -1;
}


/* =========================
3. DATE FUNCTION
========================= */

function parseDate(v){

if(!v)return null;

if(v instanceof Date&&!isNaN(v)){
return v;
}

if(typeof v==="number"&&v>20000&&v<80000){

let d=XLSX.SSF.parse_date_code(v);

if(d)return new Date(d.y,d.m-1,d.d);

}

let s=String(v).trim();

let m=s.match(/^(\d{1,2})[-\/](\d{1,2})[-\/](\d{2,4})$/);

if(m){

let y=Number(m[3]);

if(y>2400)y-=543;
if(y<100)y+=2000;

return new Date(y,Number(m[2])-1,Number(m[1]));

}

let d=new Date(s);

return isNaN(d)?null:d;

}

function getMonth(r){

if(r.date)return r.date.getMonth();

if(r.month){

let m=String(r.month).match(/\d+/);

if(m){

let n=Number(m[0]);

if(n>=1&&n<=12)return n-1;

}

}

return -1;

}


/* =========================
4. STATUS NORMALIZATION
========================= */

function getStatus(v){

let s=normalize(v);

if(["OPEN","O","OPENING","IN PROGRESS"].includes(s)){ return "OPEN"; }

if(["CLOSE","CLOSED","C","COMPLETED","DONE"].includes(s)){
return "CLOSE";
}

return "UNKNOWN";

}


/* =========================
5. HTML SAFE
========================= */

function escapeHTML(v){

return String(v??"").replace(/[&<>"']/g,c=>({
"&":"&amp;",
"<":"&lt;",
">":"&gt;",
'"':"&quot;",
"'":"&#39;"
})[c]);

}


/* =========================
6. IMPORT EXCEL
========================= */

document.getElementById("excelFile")
.addEventListener("change",async function(e){

let file=e.target.files[0];

if(!file)return;

try{

if(typeof XLSX==="undefined"){
throw new Error("โหลดระบบ Excel ไม่สำเร็จ กรุณาเชื่อมต่อ Internet"); }

let buffer=await file.arrayBuffer();

let workbook=XLSX.read(buffer,{
type:"array",
cellDates:true
});

let sheetName=workbook.SheetNames.find(
n=>normalize(n).includes("QA EXPRESS")
)||workbook.SheetNames[0];

let sheet=workbook.Sheets[sheetName];

let matrix=XLSX.utils.sheet_to_json(sheet,{
header:1,
defval:"",
raw:true
});

/* ค้นหาแถวหัวตาราง */

let headerRow=-1;
let headers=[];

for(let i=0;i<Math.min(20,matrix.length);i++){

let h=matrix[i]||[];

let score=["date","model","trouble","symptom","cause","status"]
.filter(k=>findColumn(h,k)>=0).length;

if(score>=(findColumn(h,"model")>=0?2:3)){
headerRow=i;
headers=h;
break;
}

}

if(headerRow<0){
throw new Error("ไม่พบหัวตาราง กรุณาตรวจสอบชื่อคอลัมน์ Excel"); }

/* จับคู่คอลัมน์ */

let col={};

Object.keys(aliases).forEach(k=>{
col[k]=findColumn(headers,k);
});

function value(row,key){
return col[key]>=0?row[col[key]]:"";
}

/* อ่านข้อมูล */

data=matrix.slice(headerRow+1).map(row=>({

date:parseDate(value(row,"date")),
month:value(row,"month"),

model:String(value(row,"model")||"ไม่ระบุ").trim(),

express:String(value(row,"express")||"").trim(),

trouble:String(value(row,"trouble")||"ไม่ระบุ").trim(),

symptom:String(value(row,"symptom")||"").trim(),

cause:String(value(row,"cause")||"ไม่ระบุ").trim(),

status:getStatus(value(row,"status"))

})).filter(r=>
r.model!=="ไม่ระบุ"||
r.trouble!=="ไม่ระบุ"||
r.symptom!==""
);

if(data.length===0){
throw new Error("ไม่พบข้อมูลในชีตนี้");
}

updateDashboard();

document.getElementById("status").textContent=
"Import สำเร็จ: "+file.name + " ("+data.length+" รายการ)";

}catch(err){

alert("Import ไม่สำเร็จ: "+err.message);

document.getElementById("status").textContent=
"Import ไม่สำเร็จ: "+err.message;

console.error("Excel Import Error:",err);

}

e.target.value="";

});


/* =========================
7. COUNT FUNCTION
========================= */

function countBy(fn){

let result={};

data.forEach(r=>{

let key=fn(r)||"ไม่ระบุ";

result[key]=(result[key]||0)+1;

});

return result;

}


/* =========================
8. CREATE CHART
========================= */

function createChart(id,type,labels,datasets,horizontal=false){

if(charts[id]){
charts[id].destroy();
}

charts[id]=new Chart(document.getElementById(id),{

type:type,

data:{
labels:labels,
datasets:datasets
},

options:{

responsive:true,
maintainAspectRatio:false,

indexAxis:horizontal?"y":"x",

plugins:{
legend:{position:"bottom"}
},

scales:{
y:{
beginAtZero:true,
ticks:{precision:0}
}
}

}

});

}


/* =========================
9. UPDATE DASHBOARD
========================= */

function updateDashboard(){

/* KPI TOTAL */

document.getElementById("total").textContent=data.length;

/* KPI OPEN */

let openTotal=data.filter(r=>r.status==="OPEN").length;

document.getElementById("openCount").textContent=openTotal;

/* KPI CLOSE */

let closeTotal=data.filter(r=>r.status==="CLOSE").length;

document.getElementById("closeCount").textContent=closeTotal;

/* KPI UNKNOWN */

let unknownTotal=data.filter(r=>r.status==="UNKNOWN").length;

document.getElementById("unknownStatus").textContent=unknownTotal;

/* MODEL COUNT */

let modelCount=countBy(r=>r.model);

document.getElementById("modelCount").textContent=
Object.keys(modelCount).length;

/* MONTH COUNT */

let monthCount=new Set(
data.map(r=>getMonth(r)).filter(m=>m>=0)
);

document.getElementById("monthCount").textContent=monthCount.size;


/* MONTHLY PROBLEM */

let monthly=months.map((m,i)=>
data.filter(r=>getMonth(r)===i).length
);

createChart("monthlyChart","bar",months,[{
label:"จำนวนปัญหา",
data:monthly,
backgroundColor:"#1769aa",
borderRadius:5
}]);


/* MONTHLY OPEN VS CLOSE */

let monthlyOpen=months.map((m,i)=>
data.filter(r=>getMonth(r)===i&&r.status==="OPEN").length
);

let monthlyClose=months.map((m,i)=>
data.filter(r=>getMonth(r)===i&&r.status==="CLOSE").length
);

createChart("statusChart","bar",months,[

{
label:"OPEN",
data:monthlyOpen,
backgroundColor:"#d97706"
},

{
label:"CLOSE",
data:monthlyClose,
backgroundColor:"#16a34a"
}

]);


/* MODEL CHART */

let modelNames=Object.keys(modelCount);

createChart("modelChart","bar",modelNames,[{
label:"จำนวนปัญหา",
data:modelNames.map(x=>modelCount[x]),
backgroundColor:"#1769aa"
}]);


/* TROUBLE TOP 10 */

let troubleCount=countBy(r=>r.trouble);

let topTroubles=Object.keys(troubleCount)
.sort((a,b)=>troubleCount[b]-troubleCount[a])
.slice(0,10);

createChart("troubleChart","bar",topTroubles,[{
label:"จำนวนปัญหา",
data:topTroubles.map(x=>troubleCount[x]),
backgroundColor:"#7c3aed"
}],true);


/* CAUSE CATEGORY */

let causeCount=countBy(r=>r.cause);

let causeNames=Object.keys(causeCount)
.sort((a,b)=>causeCount[b]-causeCount[a]);

createChart("causeChart","bar",causeNames,[{
label:"จำนวนปัญหา",
data:causeNames.map(x=>causeCount[x]),
backgroundColor:"#0f766e"
}],true);


/* FILTER MODEL */

let modelFilter=document.getElementById("modelFilter");

modelFilter.innerHTML=
'<option value="">ทุก Model</option>'+
modelNames.map(x=>
'<option value="'+escapeHTML(x)+'">'+escapeHTML(x)+'</option>'
).join("");


/* FILTER MONTH */

let monthFilter=document.getElementById("monthFilter");

monthFilter.innerHTML=
'<option value="">ทุกเดือน</option>'+
months.map((x,i)=>
'<option value="'+i+'">'+x+'</option>'
).join("");

renderTable();

}


/* =========================
10. ISSUE TABLE
========================= */

function renderTable(){

let search=document.getElementById("search").value.toLowerCase();

let model=document.getElementById("modelFilter").value;

let month=document.getElementById("monthFilter").value;

let status=document.getElementById("statusFilter").value;

let filtered=data.filter(r=>{

let text=[
r.model,r.express,r.trouble,r.symptom,r.cause
].join(" ").toLowerCase();

return

(!search||text.includes(search))&&

(!model||r.model===model)&&

(month===""||getMonth(r)===Number(month))&&

(!status||r.status===status);

});

let html=filtered.map(r=>`

<tr>

<td>${r.date?r.date.toLocaleDateString("th-TH"):"-"}</td>

<td>${escapeHTML(r.model)}</td>

<td>${escapeHTML(r.express)}</td>

<td>${escapeHTML(r.trouble)}</td>

<td>${escapeHTML(r.symptom)}</td>

<td>${escapeHTML(r.cause)}</td>

<td>${escapeHTML(r.status)}</td>

</tr>

`).join("");

document.getElementById("tableBody").innerHTML=

html||'<tr><td colspan="7">ไม่พบข้อมูล</td></tr>';

document.getElementById("count").textContent=
"แสดง "+filtered.length+" จาก "+data.length+" รายการ";

}


/* =========================
11. EXPORT CSV
========================= */

function exportCSV(){

if(data.length===0){
alert("ไม่มีข้อมูลสำหรับ Export");
return;
}

let headers=[
"DATE","MODEL","EXPRESS NO","TROUBLE TITLE", "SYMPTOM OF DETAIL","CAUSE CATEGORY","STATUS"
];

let lines=[headers,...data.map(r=>[
r.date?r.date.toLocaleDateString("en-GB"):"",
r.model,r.express,r.trouble,r.symptom,r.cause,r.status
])];

let csv="\uFEFF"+lines.map(row=>
row.map(v=>'"'+String(v??"").replace(/"/g,'""')+'"').join(",")
).join("\r\n");

let blob=new Blob([csv],{
type:"text/csv;charset=utf-8"
});

let url=URL.createObjectURL(blob);

let a=document.createElement("a");
a.href=url;
a.download="QA_Dashboard_Export.csv";
a.click();

URL.revokeObjectURL(url);

}


/* =========================
12. SAMPLE DATA
========================= */

function loadSample(){

data=[

{date:new Date(2026,0,24),model:"T713E",express:"QA001",trouble:"Image black line",symptom:"Print image found black line",cause:"Under Analysis",status:"OPEN"},

{date:new Date(2026,1,17),model:"T713",express:"QA002",trouble:"PAD support out of lock",symptom:"PAD support part out of lock",cause:"Human Error",status:"OPEN"},

{date:new Date(2026,1,20),model:"T713E",express:"QA003",trouble:"Color unsmooth",symptom:"Image Color unsmooth",cause:"Under Analysis",status:"CLOSE"},

{date:new Date(2026,2,4),model:"T513",express:"QA004",trouble:"Label no stamp lot no.",symptom:"Outer label not stamp lot no.",cause:"Appearance",status:"CLOSE"}

];

updateDashboard();

document.getElementById("status").textContent=
"กำลังแสดงข้อมูลตัวอย่าง 4 รายการ";

}


/* =========================
13. CLEAR DATA
========================= */

function clearData(){

if(!confirm("ต้องการล้างข้อมูลทั้งหมดใช่หรือไม่?"))return;

data=[];

Object.values(charts).forEach(c=>c.destroy());

charts={};

["total","openCount","closeCount","unknownStatus","modelCount","monthCount"]
.forEach(id=>{
document.getElementById(id).textContent="0";
});

document.getElementById("tableBody").innerHTML=
'<tr><td colspan="7">กรุณา Import Excel</td></tr>';

document.getElementById("count").textContent="แสดง 0 รายการ";

document.getElementById("status").textContent="ล้างข้อมูลแล้ว";

document.getElementById("modelFilter").innerHTML=
'<option value="">ทุก Model</option>';

document.getElementById("monthFilter").innerHTML=
'<option value="">ทุกเดือน</option>';

}


/* =========================
14. INITIALIZE
========================= */

</script>

</body>
</html>
