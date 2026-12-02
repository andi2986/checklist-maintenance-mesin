<!DOCTYPE html>
<html lang="id">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Checklist Maintenance Mesin</title>
<link rel="preconnect" href="https://fonts.googleapis.com">
<link href="https://fonts.googleapis.com/css2?family=Space+Grotesk:wght@400;500;600;700&family=JetBrains+Mono:wght@400;500;600;700&display=swap" rel="stylesheet">
<script src="https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js"></script>
<style>
  :root{
    --bg:#1B1E22;
    --panel:#24282D;
    --panel-2:#2C3137;
    --line:#3A4048;
    --amber:#FFB020;
    --amber-dim:#8A6420;
    --green:#4FAE7C;
    --green-dark:#1B5E20;
    --red:#E3634A;
    --text:#EDEFF1;
    --muted:#8B939B;
    --ui:'Space Grotesk',system-ui,sans-serif;
    --mono:'JetBrains Mono',monospace;
  }
  *{box-sizing:border-box;}
  body{
    margin:0;
    background:var(--bg);
    color:var(--text);
    font-family:var(--ui);
    -webkit-font-smoothing:antialiased;
  }
  .wrap{max-width:1200px;margin:0 auto;padding:20px 16px 60px;}

  /* KAME Header */
  .kame-header{
    background:var(--green-dark);
    color:white;
    padding:16px 20px;
    border-radius:10px;
    margin-bottom:20px;
    text-align:center;
    font-weight:700;
    font-size:18px;
    letter-spacing:1px;
    box-shadow:0 4px 12px rgba(27,94,32,0.3);
  }

  /* Header */
  .plate-header{
    display:flex;align-items:center;justify-content:space-between;
    gap:12px;flex-wrap:wrap;
    border-bottom:2px solid var(--line);
    padding-bottom:14px;margin-bottom:18px;
  }
  .plate-header h1{
    font-size:20px;letter-spacing:0.5px;margin:0;font-weight:700;
  }
  .plate-header h1 span{color:var(--amber);}
  .tabs{display:flex;gap:6px;background:var(--panel);padding:4px;border-radius:8px;border:1px solid var(--line);}
  .tab-btn{
    font-family:var(--mono);font-size:12px;letter-spacing:0.5px;text-transform:uppercase;
    padding:8px 14px;border-radius:6px;border:none;background:transparent;color:var(--muted);
    cursor:pointer;font-weight:600;transition:.15s;
  }
  .tab-btn.active{background:var(--amber);color:#1B1E22;}

  /* Machine selector - nameplate style */
  .machine-row{
    display:grid;grid-template-columns:repeat(auto-fit,minmax(120px,1fr));
    gap:10px;margin-bottom:22px;
  }
  .plate{
    background:linear-gradient(180deg,var(--panel-2),var(--panel));
    border:1px solid var(--line);border-radius:8px;
    padding:12px 10px;cursor:pointer;text-align:left;
    position:relative;overflow:hidden;transition:.15s;
  }
  .plate:hover{border-color:var(--amber-dim);}
  .plate.active{border-color:var(--amber);box-shadow:0 0 0 1px var(--amber) inset;}
  .plate.active::after{
    content:"";position:absolute;top:0;left:0;right:0;height:3px;background:var(--amber);
  }
  .plate .code{
    font-family:var(--mono);font-size:11px;color:var(--amber);letter-spacing:1px;
  }
  .plate .name{font-size:14px;font-weight:600;margin-top:4px;}
  .plate .meta{font-size:10px;color:var(--muted);margin-top:6px;font-family:var(--mono);}

  /* Info bar */
  .info-bar{
    display:flex;gap:12px;flex-wrap:wrap;align-items:flex-end;
    background:var(--panel);border:1px solid var(--line);border-radius:10px;
    padding:14px;margin-bottom:16px;
  }
  .field{display:flex;flex-direction:column;gap:5px;}
  .field label{font-size:10px;text-transform:uppercase;letter-spacing:0.6px;color:var(--muted);font-family:var(--mono);}
  .field select,.field input{
    background:var(--panel-2);border:1px solid var(--line);color:var(--text);
    padding:8px 10px;border-radius:6px;font-family:var(--ui);font-size:13px;min-width:110px;
  }
  .field input:focus,.field select:focus{outline:1px solid var(--amber);}
  .spacer{flex:1;}
  .btn{
    font-family:var(--mono);font-size:12px;font-weight:700;letter-spacing:0.5px;text-transform:uppercase;
    padding:10px 16px;border-radius:6px;border:1px solid var(--line);cursor:pointer;
    background:var(--panel-2);color:var(--text);transition:.15s;
  }
  .btn.primary{background:var(--amber);color:#1B1E22;border-color:var(--amber);}
  .btn.primary:hover{filter:brightness(1.08);}
  .btn:hover{border-color:var(--amber-dim);}
  .btn.danger{color:var(--red);}
  .status-tag{font-family:var(--mono);font-size:11px;padding:6px 10px;border-radius:5px;background:var(--panel-2);color:var(--muted);}
  .status-tag.saved{color:var(--green);}

  /* Checklist table */
  .table-scroll{
    background:var(--panel);border:1px solid var(--line);border-radius:10px;
    overflow:auto;max-height:70vh;
  }
  table{border-collapse:collapse;width:100%;font-size:12px;}
  thead th{
    position:sticky;top:0;background:var(--panel-2);z-index:2;
    font-family:var(--mono);font-weight:600;color:var(--muted);
    padding:8px 4px;border-bottom:1px solid var(--line);text-align:center;min-width:30px;
  }
  thead th.item-col{
    position:sticky;left:0;top:0;z-index:3;background:var(--panel-2);
    text-align:left;min-width:220px;padding-left:14px;
  }
  tbody td.item-col{
    position:sticky;left:0;background:var(--panel);z-index:1;
    padding:8px 14px;border-right:1px solid var(--line);
    font-size:13px;min-width:220px;
  }
  tbody tr:nth-child(even) td.item-col{background:#262A2F;}
  tbody tr:nth-child(even) td:not(.item-col){background:#20242850;}
  tbody td{padding:6px 2px;text-align:center;border-bottom:1px solid #2A2F35;}
  .row-no{color:var(--amber);font-family:var(--mono);margin-right:8px;font-size:11px;}
  
  /* Checkbox styling */
  .chk{
    width:20px;height:20px;border-radius:4px;border:1px solid var(--line);
    background:var(--panel-2);cursor:pointer;display:inline-flex;align-items:center;justify-content:center;
    transition:.1s;position:relative;
  }
  .chk.on{background:var(--green);border-color:var(--green);}
  .chk.on::after{content:"✓";color:#0F1A14;font-size:12px;font-weight:700;}
  
  /* Tooltip */
  .chk[data-operator]{
    cursor:help;
  }
  .chk.on:hover::before{
    content:attr(data-operator);
    position:absolute;bottom:100%;left:50%;transform:translateX(-50%);
    background:#2C3137;border:1px solid var(--green);color:var(--green);
    padding:6px 10px;border-radius:6px;font-size:10px;white-space:nowrap;
    z-index:10;margin-bottom:6px;font-family:var(--ui);
    box-shadow:0 4px 8px rgba(0,0,0,0.3);
  }
  
  .day-count{font-family:var(--mono);font-size:11px;color:var(--muted);}

  /* History view */
  .history-list{display:flex;flex-direction:column;gap:8px;}
  .history-filter{display:flex;gap:10px;margin-bottom:14px;flex-wrap:wrap;}
  .hcard{
    background:var(--panel);border:1px solid var(--line);border-radius:8px;
    padding:12px 14px;display:flex;align-items:center;gap:14px;cursor:pointer;transition:.15s;
  }
  .hcard:hover{border-color:var(--amber-dim);}
  .hcard .hcode{font-family:var(--mono);font-size:11px;color:var(--amber);min-width:50px;}
  .hcard .hname{font-weight:600;font-size:14px;flex:1;}
  .hcard .hmeta{font-family:var(--mono);font-size:11px;color:var(--muted);}
  .hcard .hprogress{font-family:var(--mono);font-size:12px;color:var(--green);min-width:60px;text-align:right;}
  .empty{color:var(--muted);text-align:center;padding:40px 0;font-family:var(--mono);font-size:13px;}
  .toast{
    position:fixed;bottom:20px;left:50%;transform:translateX(-50%);
    background:var(--panel-2);border:1px solid var(--amber);color:var(--text);
    padding:10px 18px;border-radius:8px;font-family:var(--mono);font-size:12px;
    opacity:0;pointer-events:none;transition:.25s;z-index:50;
  }
  .toast.show{opacity:1;transform:translate(-50%,-6px);}
  @media(max-width:640px){
    .plate-header{flex-direction:column;align-items:flex-start;}
  }
</style>
</head>
<body>
<div class="wrap">
  <div class="kame-header">KAME LABEL</div>
  
  <div class="plate-header">
    <h1>CHECKLIST <span>MAINTENANCE</span> MESIN</h1>
    <div class="tabs">
      <button class="tab-btn active" data-tab="checklist">Isi Checklist</button>
      <button class="tab-btn" data-tab="history">Riwayat</button>
    </div>
  </div>
  <div id="storageBanner" style="display:none;margin-bottom:14px;padding:10px 14px;border-radius:8px;font-family:var(--mono);font-size:11px;border:1px solid var(--line);"></div>

  <div id="machineRow" class="machine-row"></div>

  <div id="checklistView">
    <div class="info-bar">
      <div class="field">
        <label>Bulan</label>
        <select id="fBulan"></select>
      </div>
      <div class="field">
        <label>Tahun</label>
        <input id="fTahun" type="number" min="2020" max="2100">
      </div>
      <div class="field">
        <label>Operator</label>
        <select id="fOperator">
          <option value="">-- Pilih Operator --</option>
          <option value="Nasrul">Nasrul</option>
          <option value="Fauzan">Fauzan</option>
          <option value="Thomas">Thomas</option>
          <option value="Arka">Arka</option>
          <option value="Fajar">Fajar</option>
          <option value="Hafiz">Hafiz</option>
          <option value="Faiz">Faiz</option>
          <option value="Hari">Hari</option>
          <option value="Kevin">Kevin</option>
          <option value="Wanda">Wanda</option>
        </select>
      </div>
      <div class="spacer"></div>
      <span id="statusTag" class="status-tag">belum disimpan</span>
      <button class="btn" id="btnExport">Export ke Excel</button>
      <button class="btn" id="btnReset">Reset Checklist</button>
      <button class="btn primary" id="btnSave">Simpan</button>
    </div>

    <div class="table-scroll">
      <table id="checklistTable"></table>
    </div>
  </div>

  <div id="historyView" style="display:none;">
    <div class="history-filter">
      <div class="field">
        <label>Filter Mesin</label>
        <select id="hFilterMesin"></select>
      </div>
      <div class="spacer"></div>
      <button class="btn" id="btnExportAll">Export Semua ke Excel</button>
    </div>
    <div class="history-list" id="historyList"></div>
  </div>
</div>

<div class="toast" id="toast"></div>

<script>
const BULAN = ['Januari','Februari','Maret','April','Mei','Juni','Juli','Agustus','September','Oktober','November','Desember'];

const MESIN = [
  {
    code:'D1', 
    name:'Durst',
    items:[
      'Bersihkan area mesin',
      'Bersihkan ROLL NIP',
      'Bersihkan ROLL Mesin',
      'Cek level tinta',
      'Cek waste ink',
      'Cek vacuum',
      'Cek encoder & carriage rail',
      'Cek suhu & humidity',
      'Nozzle Check',
      'Rapikan area kerja'
    ]
  },
  {
    code:'RTS',
    name:'Plotter RTS',
    items:[
      'Bersihkan area mesin',
      'Bersihkan Cutting Head',
      'Cek kondisi pisau',
      'Bersihkan Nip Roller',
      'Cek tekanan Nip Roller',
      'Bersihkan Sensor Mark',
      'Cek Belt & Rel Head',
      'Bersihkan Area Cutting',
      'Test Cut',
      'Rapikan area kerja'
    ]
  },
  {
    code:'RTR',
    name:'Plotter RTR',
    items:[
      'Bersihkan area mesin',
      'Bersihkan Cutting Head',
      'Cek kondisi pisau',
      'Bersihkan Nip Roller',
      'Cek Tension Material',
      'Bersihkan Sensor Mark',
      'Cek Belt & Rel Head',
      'Bersihkan Area Cutting',
      'Test Cut',
      'Rapikan area kerja'
    ]
  },
  {
    code:'LAS',
    name:'Laser',
    items:[
      'Bersihkan area mesin',
      'Bersihkan Lensa',
      'Bersihkan NIP',
      'Bersihkan filter',
      'Bersihkan roll roll',
      'Bersihkan Exhaust/Blower',
      'Bersihkan Meja Kerja',
      'Bersihkan area matrix',
      'Test Cutting',
      'Rapikan area kerja'
    ]
  },
  {
    code:'SLI',
    name:'Slitter',
    items:[
      'Bersihkan area mesin',
      'Bersihkan Pisau Slitter',
      'Cek ketajaman pisau',
      'Bersihkan Nip Roller',
      'Bersihkan semua roll',
      'Cek Tension Material',
      'Cek Sensor',
      'Bersihkan unfealt',
      'Test Slitting',
      'Rapikan area kerja'
    ]
  },
  {
    code:'SHE',
    name:'Sheeter',
    items:[
      'Bersihkan area mesin',
      'Bersihkan Feed Roller',
      'Cek pisau potong',
      'Cek Sensor',
      'Cek Belt Conveyor',
      'Cek tekanan Roller',
      'Bersihkan Area Potong',
      'Test Cutting',
      'Cek ukuran hasil',
      'Rapikan area kerja'
    ]
  },
  {
    code:'FLT',
    name:'Flatbed',
    items:[
      'Bersihkan area mesin',
      'Bersihkan roll nip',
      'Bersihkan semua roll',
      'Bersihkan meja cutting',
      'Bersihkan tempat die cut',
      'Bersihkan matrix',
      'Cek tekanan angin',
      'Test Cutting',
      'Bersihkan sisa material',
      'Rapikan area kerja'
    ]
  }
];

const Storage = {
  get: async (k)=> localStorage.getItem(k) ? {value:localStorage.getItem(k)} : null,
  set: async (k, v)=> { localStorage.setItem(k, v); return {value:v}; },
  list: async (p)=> {
    const keys = Object.keys(localStorage).filter(k => k.startsWith(p));
    return {keys};
  },
  delete: async (k)=> { localStorage.removeItem(k); return true; }
};

let state = {
  mesinIdx: 0,
  bulan: new Date().getMonth(),
  tahun: new Date().getFullYear(),
  checks: {},
  operator: ''
};

function storageKey(mesinCode, tahun, bulan){
  return `checklist:${mesinCode}:${tahun}:${String(bulan+1).padStart(2,'0')}`;
}

function daysInMonth(y,m){ return new Date(y,m+1,0).getDate(); }
function countChecked(checks){
  return Object.keys(checks||{}).filter(k=>/^\d+-\d+$/.test(k) && checks[k]).length;
}

function renderMachineRow(){
  const div = document.getElementById('machineRow');
  div.innerHTML = MESIN.map((m, i)=> `
    <div class="plate ${i === state.mesinIdx ? 'active' : ''}" data-idx="${i}">
      <div class="code">${m.code}</div>
      <div class="name">${m.name}</div>
      <div class="meta">${m.items.length} item</div>
    </div>
  `).join('');
  div.querySelectorAll('.plate').forEach(p => {
    p.addEventListener('click', async ()=>{
      state.mesinIdx = parseInt(p.dataset.idx);
      await loadForCurrentSelection();
    });
  });
}

function renderFilters(){
  const bSelect = document.getElementById('fBulan');
  bSelect.innerHTML = BULAN.map((b,i)=> `<option value="${i}" ${i===state.bulan?'selected':''}>${b}</option>`).join('');
  document.getElementById('fTahun').value = state.tahun;
  document.getElementById('fOperator').value = state.operator || '';
  
  const hSelect = document.getElementById('hFilterMesin');
  hSelect.innerHTML = '<option value="all">Semua Mesin</option>' + 
    MESIN.map(m=> `<option value="${m.code}">${m.name}</option>`).join('');
}

async function loadForCurrentSelection(){
  const mesin = MESIN[state.mesinIdx];
  const key = storageKey(mesin.code, state.tahun, state.bulan);
  const r = await Storage.get(key);
  if(r && r.value){
    try{
      const data = JSON.parse(r.value);
      state.checks = data.checks || {};
      state.operator = data.operator || '';
    }catch(e){ state.checks = {}; state.operator = ''; }
  } else {
    state.checks = {};
  }
  renderMachineRow();
  renderFilters();
  renderTable();
  markSaved();
}

function renderTable(){
  const mesin = MESIN[state.mesinIdx];
  const nDays = daysInMonth(state.tahun, state.bulan);
  let html = '<thead><tr><th class="item-col">Item Maintenance</th>';
  for(let d=1; d<=nDays; d++){
    html += `<th><div class="day-count">${d}</div></th>`;
  }
  html += '</tr></thead><tbody>';
  
  mesin.items.forEach((item, idx)=>{
    html += `<tr><td class="item-col"><span class="row-no">${idx+1}.</span>${item}</td>`;
    for(let d=1; d<=nDays; d++){
      const checkId = `${idx}-${d}`;
      const isChecked = !!state.checks[checkId];
      const operatorForCheck = state.checks[`${checkId}_op`] || '';
      const chkClass = isChecked ? 'on' : '';
      const tooltipAttr = operatorForCheck ? `data-operator="${operatorForCheck}"` : '';
      html += `<td><div class="chk ${chkClass}" ${tooltipAttr} data-check-id="${checkId}"></div></td>`;
    }
    html += '</tr>';
  });
  html += '</tbody>';
  
  document.getElementById('checklistTable').innerHTML = html;
  
  document.querySelectorAll('.chk').forEach(chk=>{
    chk.addEventListener('click', ()=>{
      const id = chk.dataset.checkId;
      state.checks[id] = !state.checks[id];
      if(state.checks[id]){
        const op = document.getElementById('fOperator').value;
        if(op) state.checks[`${id}_op`] = op;
      } else {
        delete state.checks[`${id}_op`];
      }
      renderTable();
      markUnsaved();
    });
  });
}

function markSaved(){
  document.getElementById('statusTag').textContent = 'tersimpan';
  document.getElementById('statusTag').classList.add('saved');
}

function markUnsaved(){
  document.getElementById('statusTag').textContent = 'belum disimpan';
  document.getElementById('statusTag').classList.remove('saved');
}

function showToast(msg){
  const t = document.getElementById('toast');
  t.textContent = msg;
  t.classList.add('show');
  setTimeout(()=> t.classList.remove('show'), 3000);
}

async function saveCurrent(){
  const mesin = MESIN[state.mesinIdx];
  const payload = {
    mesinCode: mesin.code,
    mesinName: mesin.name,
    bulan: state.bulan,
    tahun: state.tahun,
    operator: document.getElementById('fOperator').value,
    checks: state.checks,
    totalItems: mesin.items.length,
    daysInMonth: daysInMonth(state.tahun, state.bulan),
    updatedAt: new Date().toISOString(),
  };
  try{
    const result = await Storage.set(storageKey(mesin.code, state.tahun, state.bulan), JSON.stringify(payload));
    if(result){
      markSaved();
      showToast('Checklist tersimpan sebagai riwayat.');
    } else {
      showToast('Gagal menyimpan, coba lagi.');
    }
  }catch(e){
    showToast('Gagal menyimpan: ' + (e && e.message ? e.message : e));
  }
}

function resetCurrent(){
  if(!confirm('Reset semua centang untuk mesin & periode ini?')) return;
  state.checks = {};
  renderTable();
  markUnsaved();
}

function buildSheetData(mesinName, mesinItems, bulanIdx, tahun, operator, checks, nDays){
  const rows = [];
  rows.push([`CHECKLIST DAILY MAINTENANCE BULANAN - ${mesinName}`]);
  rows.push(['Bulan:', BULAN[bulanIdx], '', 'Tahun:', tahun, '', 'Operator:', operator || '']);
  rows.push([]);
  const header = ['No', 'Item Maintenance'];
  for(let d=1; d<=nDays; d++) header.push(d);
  rows.push(header);
  mesinItems.forEach((item, idx)=>{
    const row = [idx+1, item];
    for(let d=1; d<=nDays; d++){
      row.push(checks[`${idx}-${d}`] ? 'V' : '');
    }
    rows.push(row);
  });
  return rows;
}

function exportCurrentToExcel(){
  if(typeof XLSX === 'undefined'){
    showToast('Library Excel gagal dimuat, cek koneksi internet.');
    return;
  }
  const mesin = MESIN[state.mesinIdx];
  const nDays = daysInMonth(state.tahun, state.bulan);
  const operator = document.getElementById('fOperator').value;
  const wsData = buildSheetData(mesin.name, mesin.items, state.bulan, state.tahun, operator, state.checks, nDays);
  const ws = XLSX.utils.aoa_to_sheet(wsData);
  ws['!cols'] = [{wch:4},{wch:26}].concat(Array(nDays).fill({wch:4}));
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, mesin.code.substring(0,31));
  XLSX.writeFile(wb, `Checklist_${mesin.code}_${BULAN[state.bulan]}_${state.tahun}.xlsx`);
  showToast('File Excel sedang diunduh.');
}

async function exportAllHistoryToExcel(){
  if(typeof XLSX === 'undefined'){
    showToast('Library Excel gagal dimuat, cek koneksi internet.');
    return;
  }
  try{
    const res = await Storage.list('checklist:');
    const keys = (res && res.keys) ? res.keys : [];
    if(keys.length === 0){
      showToast('Belum ada riwayat untuk diexport.');
      return;
    }
    
    // Group data by mesin
    const dataByMesin = {};
    for(const k of keys){
      try{
        const r = await Storage.get(k);
        const data = JSON.parse(r.value);
        if(!dataByMesin[data.mesinCode]){
          dataByMesin[data.mesinCode] = [];
        }
        dataByMesin[data.mesinCode].push(data);
      }catch(e){ /* skip */ }
    }
    
    // Sort each mesin's data by tahun and bulan (descending)
    for(const mesinCode in dataByMesin){
      dataByMesin[mesinCode].sort((a,b)=> (b.tahun - a.tahun) || (b.bulan - a.bulan));
    }
    
    // Create workbook with one sheet per mesin
    const wb = XLSX.utils.book_new();
    for(const mesinCode of Object.keys(dataByMesin).sort()){
      const mesinData = dataByMesin[mesinCode];
      const mesinDef = MESIN.find(m => m.code === mesinCode);
      const mesinName = mesinDef ? mesinDef.name : mesinCode;
      const items = mesinDef ? mesinDef.items : [];
      
      const rows = [];
      rows.push([`RIWAYAT MAINTENANCE - ${mesinName}`]);
      rows.push([]);
      
      // Header
      const header = ['Bulan', 'Tahun', 'Operator', 'Progress'];
      for(let i=0; i<items.length; i++){
        header.push(`Item ${i+1}`);
      }
      rows.push(header);
      
      // Data rows
      mesinData.forEach(data => {
        const checks = data.checks || {};
        const checkedCount = countChecked(checks);
        const row = [
          BULAN[data.bulan],
          data.tahun,
          data.operator || '-',
          `${checkedCount}/${data.totalItems * data.daysInMonth}`
        ];
        
        // Add item completion status
        for(let i=0; i<items.length; i++){
          let itemStatus = 'Belum';
          let completeDays = 0;
          for(let d=1; d<=data.daysInMonth; d++){
            if(checks[`${i}-${d}`]) completeDays++;
          }
          if(completeDays === data.daysInMonth) itemStatus = 'Selesai';
          else if(completeDays > 0) itemStatus = `${completeDays}/${data.daysInMonth}`;
          row.push(itemStatus);
        }
        rows.push(row);
      });
      
      const ws = XLSX.utils.aoa_to_sheet(rows);
      ws['!cols'] = [{wch:15},{wch:8},{wch:12},{wch:12}].concat(Array(items.length).fill({wch:12}));
      XLSX.utils.book_append_sheet(wb, ws, mesinName.substring(0,31));
    }
    
    XLSX.writeFile(wb, 'Riwayat_Maintenance_Semua_Mesin.xlsx');
    showToast('File Excel sedang diunduh - sheet per mesin.');
  }catch(e){
    showToast('Gagal export: ' + (e && e.message ? e.message : e));
  }
}

async function loadHistory(){
  const list = document.getElementById('historyList');
  list.innerHTML = '<div class="empty">Memuat riwayat...</div>';
  try{
    const res = await Storage.list('checklist:');
    const keys = (res && res.keys) ? res.keys : [];
    if(keys.length === 0){
      list.innerHTML = '<div class="empty">Belum ada checklist yang tersimpan.</div>';
      return;
    }
    const filterVal = document.getElementById('hFilterMesin').value;
    const items = [];
    for(const k of keys){
      try{
        const r = await Storage.get(k);
        if(r && r.value){
          const data = JSON.parse(r.value);
          if(filterVal === 'all' || data.mesinCode === filterVal){
            items.push(data);
          }
        }
      }catch(e){ /* skip broken entries */ }
    }
    items.sort((a,b)=> (b.tahun - a.tahun) || (b.bulan - a.bulan) || (b.mesinCode < a.mesinCode ? -1:1));

    if(items.length === 0){
      list.innerHTML = '<div class="empty">Tidak ada riwayat untuk filter ini.</div>';
      return;
    }

    list.innerHTML = '';
    items.forEach(data=>{
      const totalCells = data.totalItems * data.daysInMonth;
      const checkedCells = countChecked(data.checks);
      const card = document.createElement('div');
      card.className = 'hcard';
      card.innerHTML = `
        <div class="hcode">${data.mesinCode}</div>
        <div class="hname">${data.mesinName} — ${BULAN[data.bulan]} ${data.tahun}</div>
        <div class="hmeta">Operator: ${data.operator || '-'}</div>
        <div class="hprogress">${checkedCells}/${totalCells}</div>
      `;
      card.onclick = ()=>{
        const mIdx = MESIN.findIndex(m=>m.code === data.mesinCode);
        if(mIdx === -1) return;
        state.mesinIdx = mIdx;
        state.tahun = data.tahun;
        state.bulan = data.bulan;
        state.operator = data.operator;
        state.checks = data.checks || {};
        switchTab('checklist');
        renderMachineRow();
        renderFilters();
        renderTable();
        markSaved();
      };
      list.appendChild(card);
    });
  }catch(e){
    list.innerHTML = `<div class="empty">Gagal memuat riwayat: ${e.message}</div>`;
  }
}

function switchTab(tab){
  document.querySelectorAll('.tab-btn').forEach(b=>b.classList.toggle('active', b.dataset.tab===tab));
  document.getElementById('checklistView').style.display = tab==='checklist' ? '' : 'none';
  document.getElementById('historyView').style.display = tab==='history' ? '' : 'none';
  if(tab==='history') loadHistory();
}

document.querySelectorAll('.tab-btn').forEach(b=>{
  b.addEventListener('click', ()=> switchTab(b.dataset.tab));
});

document.getElementById('fBulan').addEventListener('change', (e)=>{
  state.bulan = parseInt(e.target.value);
  loadForCurrentSelection();
});
document.getElementById('fTahun').addEventListener('change', (e)=>{
  state.tahun = parseInt(e.target.value) || state.tahun;
  loadForCurrentSelection();
});
document.getElementById('fOperator').addEventListener('change', ()=>{ markUnsaved(); });
document.getElementById('btnSave').addEventListener('click', saveCurrent);
document.getElementById('btnExport').addEventListener('click', exportCurrentToExcel);
document.getElementById('btnReset').addEventListener('click', resetCurrent);
document.getElementById('hFilterMesin').addEventListener('change', loadHistory);
document.getElementById('btnExportAll').addEventListener('click', exportAllHistoryToExcel);

async function init(){
  renderMachineRow();
  renderFilters();
  await loadForCurrentSelection();
}
init();
</script>
</body>
</html>
