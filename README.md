#!/usr/bin/env python3
"""
108 Fleet – Repair Estimate Builder
Run: python3 estimate_app.py
Then open: http://localhost:5108
"""
import io, json, datetime
from flask import Flask, request, send_file, render_template_string

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

app = Flask(__name__)

# ─── HTML ─────────────────────────────────────────────────────────────────────
HTML = r"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width,initial-scale=1.0">
<title>108 Fleet – Estimate Builder</title>
<style>
:root{
  --bg:#0d1117;--sur:#161b22;--sur2:#1c2333;--brd:#30363d;
  --acc:#1F3864;--acc2:#2E5090;--amb:#f97316;
  --grn:#22c55e;--red:#ef4444;--blu:#3b82f6;
  --txt:#e6edf3;--txt2:#8b949e;--txt3:#6e7681;
  --r:8px;--f:'Segoe UI',system-ui,sans-serif;
}
*{box-sizing:border-box;margin:0;padding:0;}
body{background:var(--bg);color:var(--txt);font-family:var(--f);font-size:13px;}

header{
  background:var(--sur);border-bottom:1px solid var(--brd);
  padding:13px 24px;display:flex;align-items:center;gap:14px;
  position:sticky;top:0;z-index:100;
}
.badge{background:var(--acc);color:#fff;font-weight:800;font-size:13px;
  padding:5px 12px;border-radius:6px;letter-spacing:.5px;}
header h1{font-size:15px;font-weight:600;}
header p{font-size:11px;color:var(--txt2);margin-top:2px;}
.hflex{flex:1;}

.container{max-width:1080px;margin:0 auto;padding:22px 18px 60px;}

.card{background:var(--sur);border:1px solid var(--brd);border-radius:var(--r);margin-bottom:18px;overflow:hidden;}
.ch{background:var(--sur2);border-bottom:1px solid var(--brd);padding:11px 16px;
    display:flex;align-items:center;gap:10px;}
.ch .ic{width:26px;height:26px;background:var(--acc);border-radius:5px;
        display:flex;align-items:center;justify-content:center;font-size:13px;}
.ch h2{font-size:11px;font-weight:700;text-transform:uppercase;letter-spacing:.6px;color:var(--txt);}
.cb{padding:16px;}

.fgrid{display:grid;grid-template-columns:repeat(4,1fr);gap:12px;}
.fgrid.c3{grid-template-columns:repeat(3,1fr);}
.fgrid.c2{grid-template-columns:repeat(2,1fr);}
.fld{display:flex;flex-direction:column;gap:4px;}
.fld.s2{grid-column:span 2;}
.fld.s4{grid-column:span 4;}
label{font-size:10px;font-weight:700;color:var(--txt2);text-transform:uppercase;letter-spacing:.4px;}
label .r{color:var(--amb);}
input,select,textarea{
  background:var(--bg);border:1px solid var(--brd);border-radius:5px;
  color:var(--txt);font-family:var(--f);font-size:12px;
  padding:7px 9px;width:100%;transition:border-color .15s;
}
input:focus,select:focus{outline:none;border-color:var(--acc2);
  box-shadow:0 0 0 3px rgba(46,80,144,.15);}
input::placeholder{color:var(--txt3);}
select option{background:var(--sur2);}

/* DOC TYPE SELECTOR */
.dtype-wrap{display:flex;gap:8px;flex-wrap:wrap;padding:14px 16px;}
.dtype-btn{
  padding:7px 18px;border-radius:20px;border:1px solid var(--brd);
  background:transparent;color:var(--txt2);font-size:12px;font-weight:600;
  cursor:pointer;transition:all .15s;font-family:var(--f);
}
.dtype-btn.active{background:var(--acc);border-color:var(--acc);color:#fff;}
.dtype-btn:hover:not(.active){border-color:var(--acc2);color:var(--txt);}

/* TABLE */
.twrap{overflow-x:auto;}
table{width:100%;border-collapse:collapse;min-width:860px;}
th{background:var(--sur2);color:var(--txt2);font-size:9.5px;font-weight:700;
   text-transform:uppercase;letter-spacing:.4px;padding:8px 8px;text-align:center;
   border-bottom:1px solid var(--brd);white-space:nowrap;}
th.la{text-align:left;}
td{padding:4px 5px;border-bottom:1px solid rgba(48,54,61,.4);vertical-align:middle;}
tr:hover td{background:rgba(255,255,255,.018);}
table input,table select{padding:5px 7px;font-size:11.5px;}
.ni{width:85px;text-align:right;}
.di{min-width:140px;}
.pi{width:100px;}
.qi{width:52px;text-align:center;}
.rn{color:var(--txt3);font-size:10px;font-weight:600;text-align:center;width:28px;}
.comp{font-size:11px;font-weight:600;color:#f97316;text-align:right;padding:0 8px;white-space:nowrap;}

.tact{padding:12px 16px;border-top:1px solid var(--brd);display:flex;gap:8px;align-items:center;}
.hint{color:var(--txt3);font-size:10px;margin-left:6px;}

/* SUMMARY */
.sgrid{display:grid;grid-template-columns:1fr 1fr;gap:12px;}
.srow{display:flex;justify-content:space-between;align-items:center;
      padding:9px 13px;border-radius:6px;background:var(--sur2);border:1px solid var(--brd);}
.srow .sl{font-size:11px;color:var(--txt2);}
.srow .sv{font-size:14px;font-weight:700;font-variant-numeric:tabular-nums;}
.srow.gt{background:rgba(31,56,100,.15);border-color:var(--acc2);grid-column:span 2;}
.srow.gt .sl{color:#5b8dd9;font-weight:600;}
.srow.gt .sv{color:#5b8dd9;font-size:17px;}

/* BUTTONS */
.btn{display:inline-flex;align-items:center;gap:5px;padding:7px 14px;border-radius:6px;
     font-size:11.5px;font-weight:600;cursor:pointer;border:none;
     transition:all .15s;font-family:var(--f);letter-spacing:.2px;}
.bg{background:transparent;border:1px dashed var(--brd);color:var(--txt2);}
.bg:hover{border-color:var(--acc2);color:var(--txt);}
.bd{background:rgba(239,68,68,.1);color:var(--red);border:1px solid rgba(239,68,68,.25);}
.bd:hover{background:rgba(239,68,68,.2);}
.bp{background:var(--acc);color:#fff;}
.bp:hover{background:var(--acc2);}
.bs{background:var(--grn);color:#fff;}
.bs:hover{background:#16a34a;}
.bx{background:rgba(48,54,61,.6);color:var(--txt2);border:1px solid var(--brd);}
.bx:hover{background:var(--brd);}

.expbar{background:var(--sur2);border:1px solid var(--brd);border-radius:var(--r);
        padding:14px 18px;display:flex;align-items:center;gap:12px;flex-wrap:wrap;}
.expl{flex:1;min-width:200px;}
.expl strong{display:block;font-size:13px;margin-bottom:2px;}
.expl span{font-size:11px;color:var(--txt2);}

#toast{position:fixed;bottom:22px;right:22px;background:var(--grn);color:#fff;
  padding:11px 18px;border-radius:8px;font-size:12px;font-weight:600;
  opacity:0;transform:translateY(8px);transition:all .3s;z-index:9999;pointer-events:none;}
#toast.show{opacity:1;transform:translateY(0);}
#err{position:fixed;bottom:22px;right:22px;background:var(--red);color:#fff;
  padding:11px 18px;border-radius:8px;font-size:12px;font-weight:600;
  opacity:0;transform:translateY(8px);transition:all .3s;z-index:9999;pointer-events:none;}
#err.show{opacity:1;transform:translateY(0);}

@media(max-width:700px){
  .fgrid{grid-template-columns:1fr 1fr;}
  .fgrid.c3{grid-template-columns:1fr 1fr;}
  .sgrid{grid-template-columns:1fr;}
  .fld.s2,.fld.s4{grid-column:span 1;}
  .srow.gt{grid-column:span 1;}
}
</style>
</head>
<body>

<header>
  <div class="badge">108</div>
  <div class="hflex">
    <h1>Repair Estimate Builder</h1>
    <p>Maharashtra Medical Emergency Services – Fleet Management System</p>
  </div>
</header>

<div class="container">

<!-- DOC TYPE -->
<div class="card">
  <div class="ch"><div class="ic">📄</div><h2>Document Type</h2></div>
  <div class="dtype-wrap">
    <button class="dtype-btn active" onclick="setDocType(this,'Estimate')">Estimate</button>
    <button class="dtype-btn" onclick="setDocType(this,'Supplementary Estimate')">Supplementary Estimate</button>
    <button class="dtype-btn" onclick="setDocType(this,'Proforma Invoice')">Proforma Invoice</button>
    <button class="dtype-btn" onclick="setDocType(this,'Tax Invoice')">Tax Invoice</button>
  </div>
</div>

<!-- VEHICLE DETAILS -->
<div class="card">
  <div class="ch"><div class="ic">🚑</div><h2>Vehicle &amp; Job Details</h2></div>
  <div class="cb">
    <div class="fgrid" style="row-gap:12px;">
      <div class="fld"><label>Vehicle No. <span class="r">*</span></label>
        <input id="vehNo" placeholder="e.g. MH-12-AB-1234"></div>
      <div class="fld"><label>Make <span class="r">*</span></label>
        <select id="vehMake">
          <option value="">– Select –</option>
          <option>Force Traveller</option><option>Force Trax</option>
          <option>AL Dost</option><option>AL Dost Plus</option>
          <option>Tata Winger</option><option>Tata Ace</option>
          <option>Maruti Eeco</option><option>Other</option>
        </select></div>
      <div class="fld"><label>Model / Variant</label>
        <input id="vehModel" placeholder="e.g. 3700 BS6"></div>
      <div class="fld"><label>Chassis No.</label>
        <input id="chassisNo" placeholder="Optional"></div>
      <div class="fld"><label>Cluster No. <span class="r">*</span></label>
        <select id="cluster">
          <option value="">– Select –</option>
          <option>C1</option><option>C2</option><option>C3</option><option>C4</option><option>C5</option>
          <option>C6</option><option>C7</option><option>C8</option><option>C9</option><option>C10</option>
          <option>C11</option><option>C12</option><option>C13</option><option>C14</option><option>C15</option>
          <option>C16</option><option>C17</option><option>C18</option><option>C19</option><option>C20</option>
          <option>C21</option><option>C22</option><option>C23</option><option>C24</option><option>C25</option>
          <option>C26</option><option>C27</option><option>C28</option><option>C29</option><option>C30</option>
          <option>C31</option><option>C32</option><option>C33</option><option>C34</option><option>C35</option>
          <option>C36</option><option>C37</option><option>C38</option><option>C39</option><option>C40</option>
        </select></div>
      <div class="fld"><label>Cluster Name</label>
        <input id="clusterName" placeholder="e.g. Pune Urban"></div>
      <div class="fld"><label>Base Location</label>
        <input id="baseLocation" placeholder="e.g. Hadapsar Depot"></div>
      <div class="fld"><label>Odometer (km)</label>
        <input id="odometer" type="number" placeholder="e.g. 45000"></div>
      <div class="fld"><label>Vendor / Workshop</label>
        <input id="vendor" placeholder="Workshop name"></div>
      <div class="fld"><label>Estimate Date <span class="r">*</span></label>
        <input id="estDate" type="date"></div>
      <div class="fld"><label>Ref. No.</label>
        <input id="estRef" placeholder="e.g. EST-2025-001"></div>
      <div class="fld s4"><label>Nature of Job</label>
        <input id="jobDesc" placeholder="e.g. Scheduled PM Service + Brake Overhaul"></div>
    </div>
  </div>
</div>

<!-- PARTS & LABOUR -->
<div class="card">
  <div class="ch"><div class="ic">🔧</div><h2>Parts &amp; Labour</h2></div>
  <div class="twrap"><table>
    <thead><tr>
      <th style="width:28px;">#</th>
      <th class="la" style="min-width:155px;">Job / Activity <span style="color:var(--amb)">*</span></th>
      <th class="la" style="min-width:120px;">Part Description</th>
      <th style="width:100px;">Part No.</th>
      <th style="width:50px;">Qty</th>
      <th style="width:90px;">Part Rate (₹)</th>
      <th style="width:95px;">Part Amt (₹)</th>
      <th style="width:90px;">Labour (₹)</th>
      <th style="width:90px;">Part Tax (₹)</th>
      <th style="width:90px;">Labour Tax (₹)</th>
      <th style="width:95px;">Line Total (₹)</th>
      <th style="width:34px;"></th>
    </tr></thead>
    <tbody id="lineBody"></tbody>
  </table></div>
  <div class="tact">
    <button class="btn bg" onclick="addRow()">＋ Row</button>
    <button class="btn bg" onclick="addRows(5)">＋ 5 Rows</button>
    <span class="hint">Part Amt = Qty × Rate &nbsp;|&nbsp; Line Total = Part Amt + Labour + Taxes</span>
  </div>
</div>

<!-- LUBRICANTS -->
<div class="card">
  <div class="ch"><div class="ic">🛢️</div><h2>Lubricants &amp; Consumables</h2></div>
  <div class="twrap"><table>
    <thead><tr>
      <th style="width:28px;">#</th>
      <th class="la" style="min-width:160px;">Item Description</th>
      <th style="width:90px;">Grade / Spec</th>
      <th style="width:55px;">Qty</th>
      <th style="width:75px;">Unit</th>
      <th style="width:110px;">Rate / Unit (₹)</th>
      <th style="width:110px;">Amount (₹)</th>
      <th style="width:34px;"></th>
    </tr></thead>
    <tbody id="lubeBody"></tbody>
  </table></div>
  <div class="tact">
    <button class="btn bg" onclick="addLubeRow()">＋ Add Item</button>
  </div>
</div>

<!-- SUMMARY -->
<div class="card">
  <div class="ch"><div class="ic">💰</div><h2>Summary</h2></div>
  <div class="cb">
    <div class="sgrid">
      <div class="srow"><span class="sl">Parts Value</span><span class="sv" id="sParts">₹ 0.00</span></div>
      <div class="srow"><span class="sl">Labour Charges</span><span class="sv" id="sLabour">₹ 0.00</span></div>
      <div class="srow"><span class="sl">Part Tax</span><span class="sv" id="sPartTax">₹ 0.00</span></div>
      <div class="srow"><span class="sl">Labour Tax</span><span class="sv" id="sLabTax">₹ 0.00</span></div>
      <div class="srow"><span class="sl">Lubricants / Consumables</span><span class="sv" id="sLube">₹ 0.00</span></div>
      <div class="srow"><span class="sl">Sub-Total</span><span class="sv" id="sSub">₹ 0.00</span></div>
      <div class="srow gt"><span class="sl">GRAND TOTAL</span><span class="sv" id="sGrand">₹ 0.00</span></div>
    </div>
  </div>
</div>

<!-- EXPORT -->
<div class="expbar">
  <div class="expl">
    <strong>Download Estimate</strong>
    <span>Formatted Excel (.xlsx) — attach directly to repair approval mail.</span>
  </div>
  <button class="btn bx" onclick="clearAll()">🗑 Clear</button>
  <button class="btn bs" onclick="downloadEst()">⬇ Download .xlsx</button>
</div>

</div>
<div id="toast">✓ Estimate downloaded successfully!</div>
<div id="err">⚠ Fill in Vehicle No. and at least one line item.</div>

<script>
let rows=[],lubeRows=[],rc=0,lc=0,docType='Estimate';

function setDocType(btn,t){
  document.querySelectorAll('.dtype-btn').forEach(b=>b.classList.remove('active'));
  btn.classList.add('active'); docType=t;
}

document.getElementById('estDate').value=new Date().toISOString().split('T')[0];
for(let i=0;i<8;i++)addRow();
for(let i=0;i<3;i++)addLubeRow();

function addRow(){
  rc++;const id=rc;rows.push(id);
  const tb=document.getElementById('lineBody');
  const tr=document.createElement('tr');tr.id='r'+id;
  tr.innerHTML=`
    <td class="rn">${rows.length}</td>
    <td><input class="di" type="text" placeholder="Activity description" oninput="recalc()"></td>
    <td><input class="di" type="text" placeholder="Part name" oninput="recalc()"></td>
    <td><input class="pi" type="text" placeholder="Part No."></td>
    <td><input class="qi" type="number" min="0" placeholder="0" oninput="calcRow(${id})"></td>
    <td><input class="ni" type="number" min="0" placeholder="0.00" oninput="calcRow(${id})"></td>
    <td class="comp" id="pa${id}">–</td>
    <td><input class="ni" type="number" min="0" placeholder="0.00" oninput="recalc()"></td>
    <td><input class="ni" type="number" min="0" placeholder="0.00" oninput="recalc()"></td>
    <td><input class="ni" type="number" min="0" placeholder="0.00" oninput="recalc()"></td>
    <td class="comp" id="lt${id}">–</td>
    <td><button class="btn bd" style="padding:3px 7px;font-size:10px;" onclick="delRow(${id})">✕</button></td>`;
  tb.appendChild(tr);renum();recalc();
}
function addRows(n){for(let i=0;i<n;i++)addRow();}
function delRow(id){
  rows.splice(rows.indexOf(id),1);
  document.getElementById('r'+id)?.remove();renum();recalc();
}
function renum(){
  document.querySelectorAll('#lineBody tr').forEach((t,i)=>{
    const c=t.querySelector('.rn');if(c)c.textContent=i+1;});
}

function addLubeRow(){
  lc++;const id=lc;lubeRows.push(id);
  const tb=document.getElementById('lubeBody');
  const tr=document.createElement('tr');tr.id='lr'+id;
  tr.innerHTML=`
    <td class="rn">${lubeRows.length}</td>
    <td><input class="di" type="text" placeholder="e.g. Engine Oil" oninput="recalc()"></td>
    <td><input style="width:85px;" type="text" placeholder="e.g. 15W40" oninput="recalc()"></td>
    <td><input class="qi" type="number" min="0" placeholder="0" oninput="calcLube(${id})"></td>
    <td><select style="width:65px;" onchange="recalc()">
      <option>Ltr</option><option>ml</option><option>Kg</option><option>No.</option><option>Set</option>
    </select></td>
    <td><input class="ni" type="number" min="0" placeholder="0.00" oninput="calcLube(${id})"></td>
    <td class="comp" id="la${id}">–</td>
    <td><button class="btn bd" style="padding:3px 7px;font-size:10px;" onclick="delLube(${id})">✕</button></td>`;
  tb.appendChild(tr);renumLube();recalc();
}
function delLube(id){
  lubeRows.splice(lubeRows.indexOf(id),1);
  document.getElementById('lr'+id)?.remove();renumLube();recalc();
}
function renumLube(){
  document.querySelectorAll('#lubeBody tr').forEach((t,i)=>{
    const c=t.querySelector('.rn');if(c)c.textContent=i+1;});
}

function calcRow(id){
  const tr=document.getElementById('r'+id);if(!tr)return;
  const nums=tr.querySelectorAll('input[type="number"]');
  const qty=+nums[0].value||0,rate=+nums[1].value||0,lab=+nums[2].value||0;
  const ptax=+nums[3].value||0,ltax=+nums[4].value||0;
  const pa=qty*rate,lt=pa+lab+ptax+ltax;
  document.getElementById('pa'+id).textContent=pa>0?'₹ '+f(pa):'–';
  document.getElementById('lt'+id).textContent=lt>0?'₹ '+f(lt):'–';
  recalcSum();
}
function calcLube(id){
  const tr=document.getElementById('lr'+id);if(!tr)return;
  const nums=tr.querySelectorAll('input[type="number"]');
  const qty=+nums[0].value||0,rate=+nums[1].value||0,amt=qty*rate;
  document.getElementById('la'+id).textContent=amt>0?'₹ '+f(amt):'–';
  recalcSum();
}
function recalc(){rows.forEach(calcRow);lubeRows.forEach(calcLube);recalcSum();}
function recalcSum(){
  let tp=0,tl=0,tpt=0,tlt=0,tlb=0;
  rows.forEach(id=>{
    const tr=document.getElementById('r'+id);if(!tr)return;
    const n=tr.querySelectorAll('input[type="number"]');
    tp+=(+n[0].value||0)*(+n[1].value||0);
    tl+=+n[2].value||0;tpt+=+n[3].value||0;tlt+=+n[4].value||0;
  });
  lubeRows.forEach(id=>{
    const tr=document.getElementById('lr'+id);if(!tr)return;
    const n=tr.querySelectorAll('input[type="number"]');
    tlb+=(+n[0].value||0)*(+n[1].value||0);
  });
  const sub=tp+tl+tpt+tlt+tlb,grand=sub;
  t('sParts','₹ '+f(tp));t('sLabour','₹ '+f(tl));
  t('sPartTax','₹ '+f(tpt));t('sLabTax','₹ '+f(tlt));
  t('sLube','₹ '+f(tlb));t('sSub','₹ '+f(sub));t('sGrand','₹ '+f(grand));
}
function t(id,v){document.getElementById(id).textContent=v;}
function f(n){return n.toLocaleString('en-IN',{minimumFractionDigits:2,maximumFractionDigits:2});}

function clearAll(){
  if(!confirm('Clear all?'))return;
  document.getElementById('lineBody').innerHTML='';
  document.getElementById('lubeBody').innerHTML='';
  rows=[];lubeRows=[];
  for(let i=0;i<8;i++)addRow();
  for(let i=0;i<3;i++)addLubeRow();
  ['vehNo','vehMake','vehModel','chassisNo','cluster','clusterName','baseLocation','odometer','vendor','estRef','jobDesc'].forEach(id=>{
    const el=document.getElementById(id);
    el.value= el.tagName==='INPUT'?'':'';
  });
  document.getElementById('estDate').value=new Date().toISOString().split('T')[0];
}

async function downloadEst(){
  const vehNo=document.getElementById('vehNo').value;
  if(!vehNo){showErr();return;}
  
  const lineItems=[];
  rows.forEach(id=>{
    const tr=document.getElementById('r'+id);if(!tr)return;
    const inputs=tr.querySelectorAll('input');
    const nums=tr.querySelectorAll('input[type="number"]');
    const jobAct=inputs[0].value||'';
    const partDesc=inputs[1].value||'';
    const partNo=inputs[2].value||'';
    const qty=+nums[0].value||0,rate=+nums[1].value||0;
    const labour=+nums[2].value||0,ptax=+nums[3].value||0,ltax=+nums[4].value||0;
    if(!jobAct&&!partDesc&&qty===0&&rate===0&&labour===0)return;
    lineItems.push({jobAct,partDesc,partNo,qty,rate,labour,ptax,ltax});
  });

  const lubeItems=[];
  lubeRows.forEach(id=>{
    const tr=document.getElementById('lr'+id);if(!tr)return;
    const inputs=tr.querySelectorAll('input');
    const selects=tr.querySelectorAll('select');
    const desc=inputs[0].value||'';
    const grade=inputs[1].value||'';
    const qty=+inputs[2].value||0;
    const unit=selects[0]?selects[0].value:'';
    const rate=+inputs[3].value||0;
    if(!desc&&qty===0)return;
    lubeItems.push({desc,grade,qty,unit,rate});
  });

  const payload={
    docType,
    vehNo:document.getElementById('vehNo').value,
    make:document.getElementById('vehMake').value,
    model:document.getElementById('vehModel').value,
    chassis:document.getElementById('chassisNo').value,
    cluster:document.getElementById('cluster').value,
    clusterName:document.getElementById('clusterName').value,
    baseLocation:document.getElementById('baseLocation').value,
    odometer:document.getElementById('odometer').value,
    vendor:document.getElementById('vendor').value,
    estDate:document.getElementById('estDate').value,
    estRef:document.getElementById('estRef').value,
    jobDesc:document.getElementById('jobDesc').value,
    lineItems, lubeItems
  };

  try{
    const resp=await fetch('/generate',{
      method:'POST',
      headers:{'Content-Type':'application/json'},
      body:JSON.stringify(payload)
    });
    if(!resp.ok){showErr();return;}
    const blob=await resp.blob();
    const url=URL.createObjectURL(blob);
    const a=document.createElement('a');
    a.href=url;
    const fn=`${payload.docType.replace(/ /g,'_')}_${vehNo.replace(/\s|-/g,'')}_${payload.estDate||'Date'}.xlsx`;
    a.download=fn;a.click();URL.revokeObjectURL(url);
    showToast();
  }catch(e){showErr();}
}
function showToast(){
  const t=document.getElementById('toast');
  t.classList.add('show');setTimeout(()=>t.classList.remove('show'),3000);
}
function showErr(){
  const e=document.getElementById('err');
  e.classList.add('show');setTimeout(()=>e.classList.remove('show'),3000);
}
</script>
</body>
</html>"""

# ─── EXCEL GENERATOR ──────────────────────────────────────────────────────────
def S(style='thin', color='BFBFBF'):
    return Side(style=style, color=color)

def B(l=None, r=None, t=None, b=None):
    return Border(
        left=l or S('thin','E0E0E0'), right=r or S('thin','E0E0E0'),
        top=t or S('thin','E8E8E8'), bottom=b or S('thin','E8E8E8')
    )

def cell(ws, row, col, val='', bold=False, sz=9, color='000000',
         bg=None, ha='left', va='center', wrap=False, border=None,
         num_fmt=None, italic=False):
    c = ws.cell(row=row, column=col, value=val)
    c.font = Font(name='Arial', bold=bold, size=sz, color=color, italic=italic)
    c.alignment = Alignment(horizontal=ha, vertical=va, wrap_text=wrap)
    if bg:
        c.fill = PatternFill('solid', fgColor=bg)
    if border:
        c.border = border
    if num_fmt:
        c.number_format = num_fmt
    return c

def outer_side(style='medium'):
    return Side(style=style, color='1F3864')

def generate_excel(data):
    NAVY  = '1F3864'
    NAVY2 = '2E5090'
    LGRAY = 'F2F2F2'
    MGRAY = 'D9D9D9'
    DGRAY = '404040'
    WHITE = 'FFFFFF'
    STRIPE= 'F7F9FC'
    OL    = outer_side()
    OLT   = outer_side('thin')

    wb = Workbook()
    ws = wb.active
    ws.title = data['docType']
    ws.sheet_view.showGridLines = False
    ws.page_setup.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_margins.left   = 0.5
    ws.page_margins.right  = 0.5
    ws.page_margins.top    = 0.6
    ws.page_margins.bottom = 0.6

    # Columns: A=Sr B=JobDesc C=PartDesc D=PartNo E=Qty F=PartRate G=PartAmt H=Labour I=PartTax J=LabourTax K=LineTotal
    col_w = [5, 30, 22, 13, 6, 12, 13, 12, 11, 11, 14]
    for i, w in enumerate(col_w, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    R = 1  # current row pointer

    # ── ROW 1: top spacer
    ws.row_dimensions[R].height = 5; R += 1

    # ── ROW 2: Company Title
    ws.row_dimensions[R].height = 34
    ws.merge_cells(start_row=R, start_column=1, end_row=R, end_column=11)
    cell(ws, R, 1, '108 – Maharashtra Medical Emergency Services',
         bold=True, sz=13, color=WHITE, bg=NAVY, ha='center',
         border=Border(left=OL, right=OL, top=OL, bottom=S('thin', NAVY2)))
    R += 1

    # ── ROW 3: Doc type
    ws.row_dimensions[R].height = 20
    ws.merge_cells(start_row=R, start_column=1, end_row=R, end_column=11)
    cell(ws, R, 1, data['docType'].upper(),
         bold=True, sz=10, color=NAVY, bg='E4EAF5', ha='center',
         border=Border(left=OL, right=OL, top=S('thin', NAVY2), bottom=OL))
    R += 1

    # ── ROW 4: spacer
    ws.row_dimensions[R].height = 6; R += 1

    # ── ROWS 5–8: Vehicle info (2-column layout)
    info = [
        ('Vehicle No.',      data.get('vehNo','') or '—',     'Estimate Ref.',      data.get('estRef','') or '—'),
        ('Make / Model',     f"{data.get('make','')} {data.get('model','')}".strip() or '—',
                                                               'Date',               data.get('estDate','') or '—'),
        ('Chassis No.',      data.get('chassis','') or '—',   'Cluster No.',        data.get('cluster','') or '—'),
        ('Odometer (km)',    data.get('odometer','') or '—',   'Cluster Name',       data.get('clusterName','') or '—'),
        ('Vendor / Workshop',data.get('vendor','') or '—',    'Base Location',      data.get('baseLocation','') or '—'),
    ]
    for lbl_l, val_l, lbl_r, val_r in info:
        ws.row_dimensions[R].height = 15
        tb = B(l=OL, r=S('thin','D0D0D0'), t=S('thin','E0E0E0'), b=S('thin','E0E0E0'))
        cell(ws, R, 1, lbl_l, bold=True, sz=8.5, color=DGRAY, bg=LGRAY,
             border=Border(left=OL, right=S('thin','D0D0D0'), top=S('thin','E0E0E0'), bottom=S('thin','E0E0E0')))
        ws.merge_cells(start_row=R, start_column=2, end_row=R, end_column=5)
        cell(ws, R, 2, val_l, sz=9, color='111111',
             border=Border(left=S('thin','D0D0D0'), right=S('thin','D0D0D0'), top=S('thin','E0E0E0'), bottom=S('thin','E0E0E0')))
        cell(ws, R, 6, lbl_r, bold=True, sz=8.5, color=DGRAY, bg=LGRAY,
             border=Border(left=S('thin','D0D0D0'), right=S('thin','D0D0D0'), top=S('thin','E0E0E0'), bottom=S('thin','E0E0E0')))
        ws.merge_cells(start_row=R, start_column=7, end_row=R, end_column=11)
        cell(ws, R, 7, val_r, sz=9, color='111111',
             border=Border(left=S('thin','D0D0D0'), right=OL, top=S('thin','E0E0E0'), bottom=S('thin','E0E0E0')))
        R += 1

    # Job description row
    ws.row_dimensions[R].height = 15
    cell(ws, R, 1, 'Job Description', bold=True, sz=8.5, color=DGRAY, bg=LGRAY,
         border=Border(left=OL, right=S('thin','D0D0D0'), top=S('thin','E0E0E0'), bottom=S('thin','D0D0D0')))
    ws.merge_cells(start_row=R, start_column=2, end_row=R, end_column=11)
    cell(ws, R, 2, data.get('jobDesc','') or '—', sz=9,
         border=Border(left=S('thin','D0D0D0'), right=OL, top=S('thin','E0E0E0'), bottom=S('thin','D0D0D0')))
    R += 1

    # ── spacer
    ws.row_dimensions[R].height = 7; R += 1

    # ── TABLE HEADER
    ws.row_dimensions[R].height = 26
    headers = ['Sr.','Job / Activity Description','Part Description','Part No.','Qty',
               'Part Rate\n(₹)','Part Amt\n(₹)','Labour\n(₹)','Part\nTax (₹)','Labour\nTax (₹)','Line Total\n(₹)']
    for i, h in enumerate(headers, 1):
        cell(ws, R, i, h, bold=True, sz=8.5, color=WHITE, bg=NAVY, ha='center', va='center', wrap=True,
             border=Border(
                 left=OL if i==1 else S('thin', NAVY2),
                 right=OL if i==11 else S('thin', NAVY2),
                 top=S('medium', NAVY), bottom=S('medium', NAVY)
             ))
    THDR_ROW = R; R += 1

    # ── DATA ROWS
    DATA_START = R
    line_items = data.get('lineItems', [])
    # always render at least 12 rows
    max_rows = max(len(line_items), 12)
    
    for idx in range(max_rows):
        ws.row_dimensions[R].height = 15
        item = line_items[idx] if idx < len(line_items) else {}
        bg = WHITE if idx % 2 == 0 else STRIPE
        qty   = item.get('qty', 0) or 0
        rate  = item.get('rate', 0) or 0
        labour= item.get('labour', 0) or 0
        ptax  = item.get('ptax', 0) or 0
        ltax  = item.get('ltax', 0) or 0
        pa    = qty * rate
        lt    = pa + labour + ptax + ltax

        row_border = lambda c: Border(
            left=OL if c==1 else S('thin','E0E0E0'),
            right=OL if c==11 else S('thin','E0E0E0'),
            top=S('thin','EBEBEB'), bottom=S('thin','EBEBEB')
        )
        cell(ws, R, 1, idx+1, sz=8.5, bg=bg, ha='center', border=row_border(1))
        cell(ws, R, 2, item.get('jobAct',''), sz=9, bg=bg, border=row_border(2), wrap=True)
        cell(ws, R, 3, item.get('partDesc',''), sz=9, bg=bg, border=row_border(3))
        cell(ws, R, 4, item.get('partNo',''), sz=9, bg=bg, ha='center', border=row_border(4))
        cell(ws, R, 5, qty if qty else '', sz=9, bg=bg, ha='center', border=row_border(5))
        cell(ws, R, 6, rate if rate else '', sz=9, bg=bg, ha='right', border=row_border(6),
             num_fmt='#,##0.00')
        cell(ws, R, 7, pa if pa else '', sz=9, bg=bg, ha='right', border=row_border(7),
             num_fmt='#,##0.00')
        cell(ws, R, 8, labour if labour else '', sz=9, bg=bg, ha='right', border=row_border(8),
             num_fmt='#,##0.00')
        cell(ws, R, 9, ptax if ptax else '', sz=9, bg=bg, ha='right', border=row_border(9),
             num_fmt='#,##0.00')
        cell(ws, R, 10, ltax if ltax else '', sz=9, bg=bg, ha='right', border=row_border(10),
             num_fmt='#,##0.00')
        cell(ws, R, 11, lt if lt else '', sz=9, bg=bg, ha='right', border=row_border(11),
             num_fmt='#,##0.00')
        R += 1

    DATA_END = R - 1

    # ── spacer
    ws.row_dimensions[R].height = 7; R += 1

    # ── LUBE SECTION HEADER
    ws.row_dimensions[R].height = 18
    ws.merge_cells(start_row=R, start_column=1, end_row=R, end_column=11)
    cell(ws, R, 1, 'LUBRICANTS & CONSUMABLES', bold=True, sz=9, color=WHITE, bg=NAVY2, ha='left',
         border=Border(left=OL, right=OL, top=S('medium',NAVY), bottom=S('medium',NAVY2)))
    R += 1

    # Lube table header
    ws.row_dimensions[R].height = 22
    lube_hdrs = ['Sr.','Item Description','Grade / Spec','Qty','Unit','Rate / Unit (₹)','Amount (₹)','','','','']
    lube_spans = {2: (2,3), 3:(4,4), 4:(5,5), 5:(6,6), 6:(7,8), 7:(9,11)}
    lube_col_map = [1,2,4,5,6,7,9]
    for ci, (lc_idx, h) in enumerate(zip([1,2,4,5,6,7,9], lube_hdrs[:7])):
        end_col = {1:1,2:3,4:4,5:5,6:6,7:8,9:11}[lc_idx]
        if lc_idx != end_col:
            ws.merge_cells(start_row=R, start_column=lc_idx, end_row=R, end_column=end_col)
        cell(ws, R, lc_idx, h, bold=True, sz=8.5, color=WHITE, bg=NAVY2, ha='center', va='center', wrap=True,
             border=Border(left=OL if lc_idx==1 else S('thin',NAVY2),
                           right=OL if end_col==11 else S('thin',NAVY2),
                           top=S('medium',NAVY), bottom=S('medium',NAVY2)))
    R += 1

    LUBE_START = R
    lube_items = data.get('lubeItems', [])
    max_lube = max(len(lube_items), 4)
    for idx in range(max_lube):
        ws.row_dimensions[R].height = 14
        item = lube_items[idx] if idx < len(lube_items) else {}
        bg = WHITE if idx % 2 == 0 else STRIPE
        qty = item.get('qty',0) or 0
        rate= item.get('rate',0) or 0
        amt = qty * rate

        def lb(c, ec=None):
            ec = ec or c
            return Border(left=OL if c==1 else S('thin','E0E0E0'),
                          right=OL if ec==11 else S('thin','E0E0E0'),
                          top=S('thin','EBEBEB'), bottom=S('thin','EBEBEB'))

        cell(ws, R, 1, idx+1, sz=8.5, bg=bg, ha='center', border=lb(1))
        ws.merge_cells(start_row=R, start_column=2, end_row=R, end_column=3)
        cell(ws, R, 2, item.get('desc',''), sz=9, bg=bg, border=lb(2,3))
        cell(ws, R, 4, item.get('grade',''), sz=9, bg=bg, ha='center', border=lb(4))
        cell(ws, R, 5, qty if qty else '', sz=9, bg=bg, ha='center', border=lb(5))
        cell(ws, R, 6, item.get('unit',''), sz=9, bg=bg, ha='center', border=lb(6))
        ws.merge_cells(start_row=R, start_column=7, end_row=R, end_column=8)
        cell(ws, R, 7, rate if rate else '', sz=9, bg=bg, ha='right', border=lb(7,8), num_fmt='#,##0.00')
        ws.merge_cells(start_row=R, start_column=9, end_row=R, end_column=11)
        cell(ws, R, 9, amt if amt else '', sz=9, bg=bg, ha='right', border=lb(9,11), num_fmt='#,##0.00')
        R += 1
    LUBE_END = R - 1

    # ── spacer
    ws.row_dimensions[R].height = 7; R += 1

    # ── SUMMARY BLOCK
    totals = {
        'Parts Value':              sum((i.get('qty',0) or 0)*(i.get('rate',0) or 0) for i in line_items),
        'Labour Charges':           sum(i.get('labour',0) or 0 for i in line_items),
        'Part Tax':                 sum(i.get('ptax',0) or 0 for i in line_items),
        'Labour Tax':               sum(i.get('ltax',0) or 0 for i in line_items),
        'Lubricants / Consumables': sum((i.get('qty',0) or 0)*(i.get('rate',0) or 0) for i in lube_items),
    }
    sub   = sum(totals.values())
    grand = sub

    for lbl, val in totals.items():
        ws.row_dimensions[R].height = 15
        ws.merge_cells(start_row=R, start_column=1, end_row=R, end_column=7)
        cell(ws, R, 1, '', bg=WHITE,
             border=Border(left=OL, right=S('thin','E0E0E0'), top=S('thin','EBEBEB'), bottom=S('thin','EBEBEB')))
        ws.merge_cells(start_row=R, start_column=8, end_row=R, end_column=10)
        cell(ws, R, 8, lbl, sz=9, color=DGRAY, bg=LGRAY, ha='right',
             border=Border(left=S('thin','E0E0E0'), right=S('thin','D0D0D0'), top=S('thin','EBEBEB'), bottom=S('thin','EBEBEB')))
        cell(ws, R, 11, val if val else 0, sz=9, ha='right', bg=WHITE,
             border=Border(left=S('thin','D0D0D0'), right=OL, top=S('thin','EBEBEB'), bottom=S('thin','EBEBEB')),
             num_fmt='₹ #,##0.00')
        R += 1

    # Sub-total divider
    ws.row_dimensions[R].height = 1
    for c in range(8,12):
        ws.cell(R,c).border = Border(top=S('medium','1F3864'))
    R += 1

    # Sub-total row
    ws.row_dimensions[R].height = 15
    ws.merge_cells(start_row=R, start_column=1, end_row=R, end_column=7)
    cell(ws, R, 1, '', bg=WHITE, border=Border(left=OL, right=S('thin','E0E0E0')))
    ws.merge_cells(start_row=R, start_column=8, end_row=R, end_column=10)
    cell(ws, R, 8, 'Sub-Total', bold=True, sz=9, color=NAVY, bg=LGRAY, ha='right',
         border=Border(left=S('thin','E0E0E0'), right=S('thin','D0D0D0'), top=S('medium',NAVY), bottom=S('medium',NAVY)))
    cell(ws, R, 11, sub, bold=True, sz=9, ha='right', bg=LGRAY,
         border=Border(left=S('thin','D0D0D0'), right=OL, top=S('medium',NAVY), bottom=S('medium',NAVY)),
         num_fmt='₹ #,##0.00')
    R += 1

    # Grand total row
    ws.row_dimensions[R].height = 20
    ws.merge_cells(start_row=R, start_column=1, end_row=R, end_column=7)
    cell(ws, R, 1, '', bg=NAVY,
         border=Border(left=OL, right=S('thin',NAVY2), top=S('medium',NAVY), bottom=OL))
    ws.merge_cells(start_row=R, start_column=8, end_row=R, end_column=10)
    cell(ws, R, 8, 'GRAND TOTAL', bold=True, sz=11, color=WHITE, bg=NAVY, ha='right',
         border=Border(left=S('thin',NAVY2), right=S('thin',NAVY2), top=S('medium',NAVY), bottom=OL))
    cell(ws, R, 11, grand, bold=True, sz=11, color=WHITE, bg=NAVY, ha='right',
         border=Border(left=S('thin',NAVY2), right=OL, top=S('medium',NAVY), bottom=OL),
         num_fmt='₹ #,##0.00')
    R += 1

    # ── spacer
    ws.row_dimensions[R].height = 7; R += 1

    # ── NOTES
    ws.row_dimensions[R].height = 14
    ws.merge_cells(start_row=R, start_column=1, end_row=R, end_column=11)
    cell(ws, R, 1, 'TERMS & CONDITIONS', bold=True, sz=8.5, color=DGRAY, bg=LGRAY,
         border=Border(left=OL, right=OL, top=S('thin','D0D0D0'), bottom=S('thin','D0D0D0')))
    R += 1
    notes = [
        'Part costs and labour charges are shown separately and shall not be clubbed under a single description.',
        'All lubricants / consumables are listed separately with quantity, unit, and rate details.',
        'Vendor is requested to provide revised quotations strictly in this format for all future repair estimates.',
        'Lube prices and brake-pad labour / part split-up to be verified against OEM Part Catalogue before finalising.',
    ]
    for i, note in enumerate(notes):
        ws.row_dimensions[R].height = 13
        ws.merge_cells(start_row=R, start_column=1, end_row=R, end_column=11)
        cell(ws, R, 1, f'  {i+1}.  {note}', sz=8, color='5A5A5A', italic=True,
             border=Border(left=OL, right=OL, top=S('thin','EEEEEE'), bottom=S('thin','EEEEEE')))
        R += 1

    # Bottom border closer
    ws.row_dimensions[R].height = 5
    for c in range(1,12):
        ws.cell(R, c).border = Border(
            left=OL if c==1 else Side(style='thin',color='EEEEEE'),
            right=OL if c==11 else Side(style='thin',color='EEEEEE'),
            bottom=OL
        )

    # Print area
    ws.print_area = f'A1:{get_column_letter(11)}{R}'

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf

# ─── ROUTES ───────────────────────────────────────────────────────────────────
@app.route('/')
def index():
    return render_template_string(HTML)

@app.route('/generate', methods=['POST'])
def generate():
    data = request.get_json()
    buf  = generate_excel(data)
    doc  = data.get('docType','Estimate').replace(' ','_')
    veh  = (data.get('vehNo','') or 'VEH').replace(' ','').replace('-','')
    dt   = data.get('estDate','') or datetime.date.today().isoformat()
    fname= f"{doc}_{veh}_{dt}.xlsx"
    return send_file(buf, as_attachment=True, download_name=fname,
                     mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')

if __name__ == '__main__':
    print("\n  108 Fleet – Estimate Builder")
    print("  ─────────────────────────────────────────────")
    print("  Open in browser:  http://localhost:5108")
    print("  Stop server:      Ctrl + C\n")
    app.run(port=5108, debug=False)
