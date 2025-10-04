/* script.js
 - Parses uploaded Excel (SheetJS)
 - Generates charts (Chart.js)
 - Calculates totals, monthly series, top contributors, per-flat totals
*/

const $ = id => document.getElementById(id);
function fmtINR(v){ return '₹' + Number(v||0).toLocaleString('en-IN',{maximumFractionDigits:2}); }

let workbook = null;
let parsed = {IN:[], OUT:[]};
let totals = {};

document.addEventListener('DOMContentLoaded', ()=>{
  // set defaults if elements exist
  const donationEl = document.getElementById('donationKeywords');
  const contribEl = document.getElementById('contribKeywords');
  if(donationEl) donationEl.value = 'donation,donate';
  if(contribEl) contribEl.value = 'contribution,contrib';
});

$('fileInput').addEventListener('change', (e)=>{
  const f = e.target.files[0]; if(!f) return;
  const r = new FileReader();
  r.onload = (ev)=>{ const data = new Uint8Array(ev.target.result); workbook = XLSX.read(data,{type:'array'}); populateSheetSelectors(); };
  r.readAsArrayBuffer(f);
});

function populateSheetSelectors(){
  const sheets = workbook.SheetNames;
  const inSel = $('inSheetSelect'); const outSel = $('outSheetSelect');
  inSel.innerHTML=''; outSel.innerHTML='';
  sheets.forEach(s=>{ const o=document.createElement('option'); o.value=s; o.textContent=s; inSel.appendChild(o); outSel.appendChild(o.cloneNode(true)); });
  if(sheets.includes('IN')) inSel.value='IN'; if(sheets.includes('OUT')) outSel.value='OUT';
  detectColumns();
}

function detectColumns(){
  const inName = $('inSheetSelect').value; const outName = $('outSheetSelect').value;
  const inA = XLSX.utils.sheet_to_json(workbook.Sheets[inName],{header:1,range:0,blankrows:false});
  const outA = XLSX.utils.sheet_to_json(workbook.Sheets[outName],{header:1,range:0,blankrows:false});
  const inH = inA.length? inA[0].map(x=>x||''):[]; const outH = outA.length? outA[0].map(x=>x||''):[];
  const all = Array.from(new Set([...inH,...outH]));
  const amt = $('amountColumnSelect'); const desc = $('descColumnSelect'); amt.innerHTML=''; desc.innerHTML='';
  all.forEach(h=>{ const o=document.createElement('option'); o.value=h; o.textContent=h; amt.appendChild(o); desc.appendChild(o.cloneNode(true)); });
  // auto pick
  amt.value = all.find(x=>/amount|amt|spend/i.test(x))||all[0]||'';
  desc.value = all.find(x=>/description|remark|details|desc/i.test(x))||all[1]||all[0]||'';
}

$('applyCols').addEventListener('click', parseSheets);
$('resetBtn').addEventListener('click', ()=>location.reload());

function parseSheets(){
  if(!workbook) return alert('Upload Excel file first');
  const inName = $('inSheetSelect').value; const outName = $('outSheetSelect').value;
  const amtKey = $('amountColumnSelect').value; const descKey = $('descColumnSelect').value;
  const donationK = $('donationKeywords').value.split(',').map(s=>s.trim().toLowerCase()).filter(Boolean);
  const contribK = $('contribKeywords').value.split(',').map(s=>s.trim().toLowerCase()).filter(Boolean);

  const inRows = XLSX.utils.sheet_to_json(workbook.Sheets[inName],{defval:''});
  const outRows = XLSX.utils.sheet_to_json(workbook.Sheets[outName],{defval:''});

  parsed.IN = []; parsed.OUT = [];
  let totalIn=0, totalOut=0, totalDonation=0, totalContrib=0, totalIncomeOnly=0;
  const perFlat = {}; const contribMap = {};

  inRows.forEach(r=>{
    let val = Number(r[amtKey]); if(isNaN(val)){ const raw=String(r[amtKey]||'').replace(/[^0-9.\-]/g,''); val = Number(raw)||0; }
    const desc = String(r[descKey]||'').toLowerCase();
    let type='Income';
    if(donationK.some(k=>k && desc.includes(k))){ type='Donation'; totalDonation+=val; }
    else if(contribK.some(k=>k && desc.includes(k))){ type='Contribution'; totalContrib+=val; contribMap[r['From']||r['Who Paid']||r['From/Who']||r['From/Name']||r['From Name']||'Unknown'] = (contribMap[r['From']||r['Who Paid']||'Unknown']||0) + val; }
    else { totalIncomeOnly+=val; }
    totalIn += val;
    // per flat detection (try common keys)
    const flatCandidate = r['Flat#'] || r['Flat'] || r['Flat Number'] || r['Flat No'] || r['FlatNumber'] || r['Flat No.'] || r['FlatNumber'] || 'Unknown';
    const flatName = flatCandidate || (r['From']||r['Who Paid']||'Unknown');
    perFlat[flatName] = (perFlat[flatName]||0) + val;
    parsed.IN.push(Object.assign({},r,{__amount:val,__type:type}));
  });

  outRows.forEach(r=>{
    let val = Number(r[amtKey]||r['Spend Amount']); if(isNaN(val)){ const raw=String(r[amtKey]||r['Spend Amount']||'').replace(/[^0-9.\-]/g,''); val = Number(raw)||0; }
    totalOut += val;
    parsed.OUT.push(Object.assign({},r,{__amount:val}));
  });

  totals = { totalIn, totalOut, totalDonation, totalContrib, totalIncomeOnly, balance: totalIn - totalOut };
  totals.perFlat = perFlat; totals.contribMap = contribMap;
  renderDashboard();
  $('downloadSummary').disabled = false;
}

// Charts
let barChart, pieChart, monthlyChart, balanceChart;
function renderDashboard(){
  $('dashboard').style.display='block'; $('raw').style.display='block';
  $('totalIn').textContent = fmtINR(totals.totalIn);
  $('totalOut').textContent = fmtINR(totals.totalOut);
  $('totalDonation').textContent = fmtINR(totals.totalDonation);
  $('totalContrib').textContent = fmtINR(totals.totalContrib);
  $('totalIncome').textContent = fmtINR(totals.totalIncomeOnly);
  $('balance').textContent = fmtINR(totals.balance);

  // Bar chart (Income types vs Expenses)
  const bctx = document.getElementById('barChart').getContext('2d');
  const labels = ['Income (others)','Contributions','Donations','Expenses'];
  const data = [totals.totalIncomeOnly, totals.totalContrib, totals.totalDonation, totals.totalOut];
  if(barChart) barChart.destroy();
  barChart = new Chart(bctx,{type:'bar',data:{labels,datasets:[{label:'Amount',data,data,backgroundColor:['#2f6b3d','#7aa971','#a7c696','#d9534f']} ]}, options:{responsive:true,plugins:{legend:{display:false}},scales:{y:{beginAtZero:true}}}});

  // Pie chart (IN breakdown)
  const pctx = document.getElementById('pieChart').getContext('2d');
  const pData = [totals.totalIncomeOnly, totals.totalContrib, totals.totalDonation];
  if(pieChart) pieChart.destroy();
  pieChart = new Chart(pctx,{type:'pie',data:{labels:['Income','Contributions','Donations'],datasets:[{data:pData,backgroundColor:['#2f6b3d','#7aa971','#a7c696']}]},options:{responsive:true}});

  // Monthly series
  const monthly = buildMonthlySeries();
  const mctx = document.getElementById('monthlyChart').getContext('2d');
  if(monthlyChart) monthlyChart.destroy();
  monthlyChart = new Chart(mctx,{type:'bar',data:{labels:monthly.labels,datasets:[{label:'Income',data:monthly.income,backgroundColor:'#2f6b3d'},{label:'Expenses',data:monthly.expenses,backgroundColor:'#d9534f'}]},options:{responsive:true,scales:{y:{beginAtZero:true}}}});

  // Cumulative balance
  const bctx2 = document.getElementById('balanceChart').getContext('2d');
  if(balanceChart) balanceChart.destroy();
  balanceChart = new Chart(bctx2,{type:'line',data:{labels:monthly.labels,datasets:[{label:'Balance',data:monthly.cumulative,fill:true,borderColor:'#2f6b3d',backgroundColor:'rgba(47,107,61,0.12)'}]},options:{responsive:true,scales:{y:{beginAtZero:true}}}});

  // Top contributors
  const list = $('topContribList'); list.innerHTML='';
  const contribs = Object.entries(totals.contribMap || {}).sort((a,b)=>b[1]-a[1]).slice(0,10);
  contribs.forEach(([name,val])=>{ const li = document.createElement('li'); li.textContent = `${name} — ${fmtINR(val)}`; list.appendChild(li); });

  // Per-Flat table
  const tHead = document.querySelector('#perFlatTable thead'); const tBody = document.querySelector('#perFlatTable tbody'); tHead.innerHTML=''; tBody.innerHTML='';
  const th = document.createElement('tr'); th.innerHTML='<th>Flat / Owner</th><th>Total</th>'; tHead.appendChild(th);
  const per = Object.entries(totals.perFlat||{}).sort((a,b)=>b[1]-a[1]);
  per.forEach(([flat,val])=>{ const tr = document.createElement('tr'); tr.innerHTML=`<td>${flat}</td><td>${fmtINR(val)}</td>`; tBody.appendChild(tr); });

  // sample rows table
  const hdr = document.querySelector('#rowsTable thead'); const bdy = document.querySelector('#rowsTable tbody'); hdr.innerHTML=''; bdy.innerHTML='';
  const sample = parsed.IN.concat(parsed.OUT).slice(0,40);
  if(sample.length){ const keys = Object.keys(sample[0]); const hr = document.createElement('tr'); keys.forEach(k=>{ const th = document.createElement('th'); th.textContent = k; hr.appendChild(th); }); hdr.appendChild(hr);
    sample.forEach(r=>{ const tr=document.createElement('tr'); keys.forEach(k=>{ const td=document.createElement('td'); td.textContent = r[k]; tr.appendChild(td); }); bdy.appendChild(tr); }); }
}

function buildMonthlySeries(){
  // Aggregate by YYYY-MM for IN and OUT
  const inRows = parsed.IN || [];
  const outRows = parsed.OUT || [];
  const mapIn = {}; const mapOut = {};
  const parseDate = (v)=>{
    if(!v) return null;
    const d = new Date(v);
    if(isNaN(d)){
      // try excel serial or yyyy-mm-dd
      const s = String(v);
      const m = s.match(/(\d{4})-(\d{2})-(\d{2})/);
      if(m) return new Date(m[1],m[2]-1,m[3]);
      return null;
    }
    return d;
  };
  inRows.forEach(r=>{
    const d = parseDate(r['Date']||r['date']||r['Unnamed: 1']||r['Transaction Date']||null) || new Date();
    const key = `${d.getFullYear()}-${String(d.getMonth()+1).padStart(2,'0')}`;
    mapIn[key] = (mapIn[key]||0) + Number(r.__amount||0);
  });
  outRows.forEach(r=>{
    const d = parseDate(r['Date']||r['date']||r['Unnamed: 1']||r['Transaction Date']||null) || new Date();
    const key = `${d.getFullYear()}-${String(d.getMonth()+1).padStart(2,'0')}`;
    mapOut[key] = (mapOut[key]||0) + Number(r.__amount||0);
  });
  const keys = Array.from(new Set([...Object.keys(mapIn),...Object.keys(mapOut)])).sort();
  const labels = keys.map(k=>{ const [y,m] = k.split('-'); return `${y}-${m}`; });
  const income = keys.map(k=>mapIn[k]||0);
  const expenses = keys.map(k=>mapOut[k]||0);
  const cumulative = []; let sum=0; for(let i=0;i<keys.length;i++){ sum += (income[i] - expenses[i]); cumulative.push(sum); }
  return {labels,income,expenses,cumulative};
}

// Download summary
$('downloadSummary').addEventListener('click', ()=>{
  const wb = XLSX.utils.book_new();
  const summary = [ ['Metric','Amount'], ['Total IN',totals.totalIn||0], ['Income (others)',totals.totalIncomeOnly||0], ['Contributions',totals.totalContrib||0], ['Donations',totals.totalDonation||0], ['Total OUT',totals.totalOut||0], ['Balance',totals.balance||0] ];
  const ws = XLSX.utils.aoa_to_sheet(summary); XLSX.utils.book_append_sheet(wb,ws,'Summary');
  const inWS = XLSX.utils.json_to_sheet(parsed.IN); XLSX.utils.book_append_sheet(wb,inWS,'IN_parsed');
  const outWS = XLSX.utils.json_to_sheet(parsed.OUT); XLSX.utils.book_append_sheet(wb,outWS,'OUT_parsed');
  XLSX.writeFile(wb,'swarnim_shrusti_summary.xlsx');
});

// Publish guide button
$('publishGuide').addEventListener('click', ()=>{
  alert('Copy the files (index.html, style.css, script.js) into a GitHub repo. Then enable GitHub Pages on main branch. See README for exact steps.');
});
