import json

with open('ref_data.json', encoding='utf-8') as f:
    ref = json.load(f)

ref_js = json.dumps(ref, ensure_ascii=False)

TARGET_COLS = [
    "Name","Number","Whatsapp Nmbr","Email ID","Highest Education",
    "Total Exp.","Last/Current CTC (Per Month in thousand)",
    "Expected CTC(Per Month in thousand)","Notice Period","Designation",
    "skills 1","skills 2","skills 3","skills 4","skill 5","skill 6",
    "skill 7","skill 8","skill 9","skill 10","Area","City",
    "current organization","previous organization",
    "language 1","language 2","language 3","gender","DOB","industry"
]

html = r"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8"/>
<meta name="viewport" content="width=device-width,initial-scale=1"/>
<title>Leads Formatter Tool</title>
<meta name="description" content="Intelligent leads/candidates data formatter – maps any input sheet to the standard referrals template and exports as CSV."/>
<link rel="preconnect" href="https://fonts.googleapis.com"/>
<link href="https://fonts.googleapis.com/css2?family=Inter:wght@300;400;500;600;700&display=swap" rel="stylesheet"/>
<script src="https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js"></script>
<style>
*{box-sizing:border-box;margin:0;padding:0}
:root{
  --bg:#0d0f1a;--surface:#131626;--card:#1a1e35;--border:#252a45;
  --accent:#6c63ff;--accent2:#ff6584;--accent3:#43e97b;
  --text:#e8eaf6;--muted:#7b82b0;--input:#0f1122;
}
body{font-family:'Inter',sans-serif;background:var(--bg);color:var(--text);min-height:100vh;overflow-x:hidden}
/* ── HEADER ── */
header{background:linear-gradient(135deg,#1a1e35 0%,#0d0f1a 100%);border-bottom:1px solid var(--border);padding:1.5rem 2rem;display:flex;align-items:center;gap:1rem}
.logo{width:42px;height:42px;background:linear-gradient(135deg,var(--accent),var(--accent2));border-radius:12px;display:flex;align-items:center;justify-content:center;font-size:1.3rem}
header h1{font-size:1.4rem;font-weight:700;background:linear-gradient(135deg,#a78bfa,#f472b6);-webkit-background-clip:text;-webkit-text-fill-color:transparent}
header p{color:var(--muted);font-size:.8rem;margin-top:.15rem}
/* ── MAIN ── */
main{max-width:1300px;margin:0 auto;padding:2rem}
/* ── UPLOAD ZONE ── */
.upload-zone{border:2px dashed var(--border);border-radius:20px;padding:3rem;text-align:center;cursor:pointer;transition:all .3s;background:var(--card);position:relative;overflow:hidden}
.upload-zone:hover,.upload-zone.drag{border-color:var(--accent);background:#1f2545;box-shadow:0 0 40px #6c63ff22}
.upload-zone .icon{font-size:3.5rem;margin-bottom:1rem}
.upload-zone h2{font-size:1.2rem;font-weight:600;margin-bottom:.5rem}
.upload-zone p{color:var(--muted);font-size:.85rem}
.upload-zone input{position:absolute;inset:0;opacity:0;cursor:pointer}
/* ── SHEET PICKER ── */
.sheet-picker{display:none;margin-top:1.5rem}
.sheet-picker.show{display:block}
.section-title{font-size:.75rem;font-weight:600;text-transform:uppercase;letter-spacing:.08em;color:var(--muted);margin-bottom:.75rem}
.chip-row{display:flex;flex-wrap:wrap;gap:.5rem}
.chip{padding:.4rem .9rem;border-radius:20px;border:1px solid var(--border);background:var(--card);color:var(--text);cursor:pointer;font-size:.8rem;transition:all .2s}
.chip:hover{border-color:var(--accent);color:var(--accent)}
.chip.active{background:var(--accent);border-color:var(--accent);color:#fff;box-shadow:0 0 12px #6c63ff66}
/* ── MAPPING TABLE ── */
.mapping-section{display:none;margin-top:2rem}
.mapping-section.show{display:block}
.mapping-grid{display:grid;gap:.6rem}
.map-row{display:grid;grid-template-columns:1fr 36px 1fr 140px;align-items:center;gap:.75rem;background:var(--card);border:1px solid var(--border);border-radius:12px;padding:.75rem 1rem;transition:border-color .2s}
.map-row:hover{border-color:#2d3460}
.map-row .target-col{font-size:.82rem;font-weight:500;color:var(--text)}
.map-row .arrow{color:var(--muted);text-align:center;font-size:1rem}
.map-row select{background:var(--input);border:1px solid var(--border);color:var(--text);border-radius:8px;padding:.4rem .5rem;font-size:.78rem;width:100%;font-family:'Inter',sans-serif}
.map-row select:focus{outline:none;border-color:var(--accent)}
.map-row .badge{font-size:.68rem;padding:.2rem .5rem;border-radius:6px;text-align:center;font-weight:500}
.badge-auto{background:#1a3a2a;color:var(--accent3)}
.badge-manual{background:#2a1a3a;color:#c084fc}
.badge-skip{background:#2a1a1a;color:#f87171}
/* ── PREVIEW ── */
.preview-section{display:none;margin-top:2rem}
.preview-section.show{display:block}
.preview-wrap{overflow-x:auto;border-radius:12px;border:1px solid var(--border)}
table{width:100%;border-collapse:collapse;font-size:.75rem}
thead th{background:#1f2545;padding:.6rem .75rem;text-align:left;white-space:nowrap;color:var(--muted);font-weight:500;border-bottom:1px solid var(--border);position:sticky;top:0}
tbody tr:nth-child(even){background:#111423}
tbody td{padding:.5rem .75rem;border-bottom:1px solid #1a1e30;white-space:nowrap;max-width:180px;overflow:hidden;text-overflow:ellipsis}
.tag-ok{color:var(--accent3)}
.tag-warn{color:#fbbf24}
/* ── ACTIONS ── */
.actions{display:flex;gap:1rem;margin-top:1.5rem;flex-wrap:wrap}
.btn{padding:.7rem 1.5rem;border-radius:10px;border:none;font-family:'Inter',sans-serif;font-size:.85rem;font-weight:600;cursor:pointer;transition:all .25s;display:flex;align-items:center;gap:.5rem}
.btn-primary{background:linear-gradient(135deg,var(--accent),#8b5cf6);color:#fff;box-shadow:0 4px 20px #6c63ff44}
.btn-primary:hover{transform:translateY(-1px);box-shadow:0 6px 25px #6c63ff55}
.btn-secondary{background:var(--card);border:1px solid var(--border);color:var(--text)}
.btn-secondary:hover{border-color:var(--accent);color:var(--accent)}
.btn-success{background:linear-gradient(135deg,#059669,#34d399);color:#fff;box-shadow:0 4px 20px #05966944}
.btn-success:hover{transform:translateY(-1px)}
/* ── STATS BAR ── */
.stats-bar{display:flex;gap:1rem;margin-top:1.5rem;flex-wrap:wrap}
.stat-card{background:var(--card);border:1px solid var(--border);border-radius:12px;padding:.75rem 1.25rem;flex:1;min-width:120px}
.stat-card .num{font-size:1.5rem;font-weight:700}
.stat-card .lbl{font-size:.72rem;color:var(--muted);margin-top:.1rem}
/* ── PROGRESS ── */
.progress-bar{height:4px;background:var(--border);border-radius:2px;margin-top:1rem;overflow:hidden}
.progress-fill{height:100%;background:linear-gradient(90deg,var(--accent),var(--accent2));border-radius:2px;transition:width .4s}
/* ── TOAST ── */
.toast{position:fixed;bottom:2rem;right:2rem;background:#1f2545;border:1px solid var(--accent);color:var(--text);padding:.85rem 1.25rem;border-radius:12px;font-size:.83rem;z-index:999;opacity:0;transform:translateY(10px);transition:all .3s;pointer-events:none}
.toast.show{opacity:1;transform:translateY(0)}
/* ── RESPONSIVE ── */
@media(max-width:700px){
  .map-row{grid-template-columns:1fr 24px 1fr;}.map-row .badge{display:none}
  main{padding:1rem}
}
</style>
</head>
<body>
<header>
  <div class="logo">🔄</div>
  <div>
    <h1>Leads Formatter Tool</h1>
    <p>Upload any leads / candidates file → auto-maps → exports standard CSV</p>
  </div>
</header>

<main>
  <!-- UPLOAD -->
  <div class="upload-zone" id="uploadZone">
    <input type="file" id="fileInput" accept=".xlsx,.xls,.csv" onchange="handleFile(this.files[0])"/>
    <div class="icon">📂</div>
    <h2>Drop your Excel or CSV file here</h2>
    <p>Supports .xlsx · .xls · .csv &nbsp;|&nbsp; Any column structure is accepted</p>
  </div>

  <!-- SHEET PICKER -->
  <div class="sheet-picker" id="sheetPicker">
    <p class="section-title">Select Sheet</p>
    <div class="chip-row" id="sheetChips"></div>
  </div>

  <!-- MAPPING -->
  <div class="mapping-section" id="mappingSection">
    <div style="display:flex;align-items:center;justify-content:space-between;margin-bottom:1rem">
      <div>
        <p class="section-title">Column Mapping</p>
        <p style="font-size:.8rem;color:var(--muted)">Green = auto-detected · Purple = manual · Red = skipped</p>
      </div>
      <button class="btn btn-secondary" onclick="autoMapAll(true)">⚡ Re-auto-map</button>
    </div>
    <div class="mapping-grid" id="mappingGrid"></div>

    <div class="actions">
      <button class="btn btn-primary" onclick="buildPreview()">👁 Preview Mapped Data</button>
    </div>
  </div>

  <!-- PREVIEW -->
  <div class="preview-section" id="previewSection">
    <div style="display:flex;align-items:center;justify-content:space-between;margin-bottom:1rem">
      <p class="section-title">Data Preview (first 10 rows)</p>
      <span id="validationMsg" style="font-size:.78rem;color:var(--muted)"></span>
    </div>

    <div class="stats-bar" id="statsBar"></div>
    <div class="progress-bar"><div class="progress-fill" id="progressFill" style="width:0%"></div></div>

    <div class="preview-wrap" style="margin-top:1rem">
      <table id="previewTable"><thead><tr id="previewHead"></tr></thead><tbody id="previewBody"></tbody></table>
    </div>

    <div class="actions">
      <button class="btn btn-success" id="downloadBtn" onclick="downloadCSV()">⬇ Download Formatted CSV</button>
      <button class="btn btn-secondary" onclick="resetTool()">↩ Start Over</button>
    </div>
  </div>
</main>

<div class="toast" id="toast"></div>

<script>
const REF = __REF_DATA__;

const TARGET_COLS = __TARGET_COLS__;

// Fuzzy keyword map for auto-detection
const KEYWORD_MAP = {
  "Name":            ["name","full name","candidate name","applicant","person"],
  "Number":          ["phone","mobile","contact","number","cell","ph no","ph."],
  "Whatsapp Nmbr":   ["whatsapp","wa","wapp","wp"],
  "Email ID":        ["email","mail","e-mail","email id","email address"],
  "Highest Education":["education","qualification","degree","highest qual","academic"],
  "Total Exp.":      ["experience","exp","total exp","years of exp","yoe","yr exp"],
  "Last/Current CTC (Per Month in thousand)":["current ctc","last ctc","ctc","current salary","last salary","salary","lpa","per month"],
  "Expected CTC(Per Month in thousand)":["expected ctc","expected salary","desired","expected pay","ex ctc"],
  "Notice Period":   ["notice","notice period","joining","availability"],
  "Designation":     ["designation","title","job title","position","role","current role","current designation"],
  "skills 1":        ["skill","skills","key skill","technical skill","primary skill","expertise","competenc"],
  "Area":            ["area","locality","zone","region","suburb","neighbourhood","address","nearby location","location"],
  "City":            ["city","current city","current location","place"],
  "current organization":["current company","current org","employer","company","organization","organisation","curr org"],
  "previous organization":["previous company","last company","prev org","former","ex company","prev employer"],
  "language 1":      ["language","languages","lang","known language"],
  "gender":          ["gender","sex"],
  "DOB":             ["dob","date of birth","birth date","birthdate","born","age","current age"],
  "industry":        ["industry","sector","domain","field","vertical"]
};

let workbook = null, activeSheet = null, sourceData = [], sourceHeaders = [];
let mappedData = [], originalFileName = "leads";

// ─── Upload / File handling ───────────────────────────────────────────────────
const uploadZone = document.getElementById('uploadZone');
uploadZone.addEventListener('dragover', e=>{e.preventDefault();uploadZone.classList.add('drag')});
uploadZone.addEventListener('dragleave', ()=>uploadZone.classList.remove('drag'));
uploadZone.addEventListener('drop', e=>{e.preventDefault();uploadZone.classList.remove('drag');handleFile(e.dataTransfer.files[0])});

function handleFile(file){
  if(!file) return;
  originalFileName = file.name.replace(/\.[^/.]+$/, "");
  const ext = file.name.split('.').pop().toLowerCase();
  const reader = new FileReader();
  reader.onload = e=>{
    if(ext==='csv'){
      const wb = XLSX.read(e.target.result, {type:'binary'});
      workbook = wb;
      loadSheet(wb.SheetNames[0], wb);
      document.getElementById('sheetPicker').classList.remove('show');
    } else {
      const wb = XLSX.read(e.target.result, {type:'binary'});
      workbook = wb;
      if(wb.SheetNames.length===1){
        loadSheet(wb.SheetNames[0], wb);
        document.getElementById('sheetPicker').classList.remove('show');
      } else {
        renderSheetPicker(wb.SheetNames);
      }
    }
  };
  reader.readAsBinaryString(file);
}

function renderSheetPicker(sheets){
  const picker = document.getElementById('sheetPicker');
  const chips = document.getElementById('sheetChips');
  chips.innerHTML = sheets.map((s,i)=>`<div class="chip ${i===0?'active':''}" onclick="selectSheet('${s}',this)">${s}</div>`).join('');
  picker.classList.add('show');
  loadSheet(sheets[0], workbook);
}

function selectSheet(name, el){
  document.querySelectorAll('#sheetChips .chip').forEach(c=>c.classList.remove('active'));
  el.classList.add('active');
  loadSheet(name, workbook);
}

function loadSheet(name, wb){
  activeSheet = name;
  const ws = wb.Sheets[name];
  const raw = XLSX.utils.sheet_to_json(ws, {defval:''});
  if(!raw.length){ toast('Sheet is empty!'); return; }
  sourceHeaders = Object.keys(raw[0]);
  sourceData = raw;
  renderMapping();
}

// ─── Auto-map ────────────────────────────────────────────────────────────────
function bestMatch(targetCol, usedSourceCols){
  const kws = KEYWORD_MAP[targetCol] || [targetCol.toLowerCase()];
  const hLow = sourceHeaders.map(h=>h.toLowerCase());
  
  // 1. exact header match
  for(let kw of kws){
    const idx = hLow.findIndex(h=>h===kw);
    if(idx!==-1 && !usedSourceCols.has(sourceHeaders[idx])) return sourceHeaders[idx];
  }
  // 2. contains header match (with word boundary)
  for(let kw of kws){
    const escapedKw = kw.replace(/[-\/\\^$*+?.()|[\]{}]/g, '\\$&');
    const regex = new RegExp(`\\b${escapedKw}\\b`);
    const idx = hLow.findIndex(h=>regex.test(h));
    if(idx!==-1 && !usedSourceCols.has(sourceHeaders[idx])) return sourceHeaders[idx];
  }
  // 3. fallback contains (without word boundary, only for long keywords to avoid false positives)
  for(let kw of kws){
    if (kw.length <= 4) continue; // skip short keywords like 'age', 'dob', 'id'
    const idx = hLow.findIndex(h=>h.includes(kw));
    if(idx!==-1 && !usedSourceCols.has(sourceHeaders[idx])) return sourceHeaders[idx];
  }

  // 3. Inference based on row data
  const sampleRows = sourceData.slice(0, 10);
  if(sampleRows.length === 0) return '';

  for (let srcCol of sourceHeaders) {
     if (usedSourceCols.has(srcCol)) continue;
     let matchCount = 0;
     let validRows = 0;
     for(let row of sampleRows) {
        let val = String(row[srcCol] || '').trim();
        if(!val) continue;
        validRows++;

        if (targetCol === 'Email ID') {
           if (/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(val)) matchCount++;
        } else if (targetCol === 'Number' || targetCol === 'Whatsapp Nmbr') {
           if (/^[\+]?[(]?[0-9]{3}[)]?[-\s\.]?[0-9]{3}[-\s\.]?[0-9]{4,6}$/im.test(val)) matchCount++;
        } else if (targetCol === 'Designation') {
           if (fuzzyMatch(val, REF.designations)) matchCount++;
        } else if (targetCol === 'City') {
           if (fuzzyMatch(val, REF.cities)) matchCount++;
        } else if (targetCol === 'gender') {
           let v = val.toLowerCase();
           if (v==='male'||v==='female'||v==='m'||v==='f') matchCount++;
        }
     }
     
     // Require >50% match for inference
     if (validRows > 0 && matchCount / validRows >= 0.5) {
        return srcCol;
     }
  }

  return '';
}

function autoMapAll(onlyEmpty = false){
  const usedSourceCols = new Set();
  if (onlyEmpty) {
      TARGET_COLS.forEach(tc=>{
        const sel = document.getElementById('sel_'+sanitize(tc));
        if(sel && sel.value) usedSourceCols.add(sel.value);
      });
  }

  TARGET_COLS.forEach(tc=>{
    const sel = document.getElementById('sel_'+sanitize(tc));
    if(!sel) return;
    if (onlyEmpty && sel.value !== '') return;

    const match = bestMatch(tc, usedSourceCols);
    if (match) {
        sel.value = match;
        updateBadge(tc, 'auto');
        usedSourceCols.add(match);
    } else if (!onlyEmpty) {
        sel.value = '';
        updateBadge(tc, 'skip');
    }
  });
}

function sanitize(s){ return s.replace(/[^a-z0-9]/gi,'_'); }

function renderMapping(){
  const grid = document.getElementById('mappingGrid');
  const opts = ['<option value="">(skip / leave blank)</option>',
    ...sourceHeaders.map(h=>`<option value="${esc(h)}">${esc(h)}</option>`)].join('');

  grid.innerHTML = TARGET_COLS.map(tc=>{
    const id = 'sel_'+sanitize(tc);
    return `<div class="map-row" id="row_${sanitize(tc)}">
      <span class="target-col">📌 ${tc}</span>
      <span class="arrow">→</span>
      <select id="${id}" onchange="updateBadge('${esc(tc)}',this.value?'manual':'skip')">${opts}</select>
      <span class="badge badge-skip" id="badge_${sanitize(tc)}">skip</span>
    </div>`;
  }).join('');

  autoMapAll();
  document.getElementById('mappingSection').classList.add('show');
  document.getElementById('previewSection').classList.remove('show');
}

function updateBadge(tc, type){
  const b = document.getElementById('badge_'+sanitize(tc));
  if(!b) return;
  b.className = 'badge badge-'+type;
  b.textContent = type==='auto'?'auto-mapped':type==='manual'?'manual':'skip';
}

function esc(s){ return String(s).replace(/"/g,'&quot;').replace(/'/g,'&#39;'); }

// ─── Build Preview ────────────────────────────────────────────────────────────
function buildPreview(){
  const mapping = getMapping();
  mappedData = sourceData.map(row=>buildRow(row, mapping));

  // stats
  const total = mappedData.length;
  const filled = mappedData.reduce((a,r)=>a+(Object.values(r).filter(v=>v).length),0);
  const possible = total * TARGET_COLS.length;
  const pct = possible ? Math.round(filled/possible*100) : 0;

  document.getElementById('statsBar').innerHTML = `
    <div class="stat-card"><div class="num" style="color:var(--accent3)">${total}</div><div class="lbl">Total Rows</div></div>
    <div class="stat-card"><div class="num" style="color:var(--accent)">${Object.values(mapping).filter(v=>v).length}</div><div class="lbl">Mapped Columns</div></div>
    <div class="stat-card"><div class="num" style="color:#fbbf24">${TARGET_COLS.length - Object.values(mapping).filter(v=>v).length}</div><div class="lbl">Skipped Columns</div></div>
    <div class="stat-card"><div class="num" style="color:#f472b6">${pct}%</div><div class="lbl">Data Completeness</div></div>
  `;
  document.getElementById('progressFill').style.width = pct+'%';

  // table
  const head = document.getElementById('previewHead');
  const body = document.getElementById('previewBody');
  head.innerHTML = TARGET_COLS.map(c=>`<th>${c}</th>`).join('');
  body.innerHTML = mappedData.slice(0,10).map(row=>
    `<tr>${TARGET_COLS.map(c=>`<td title="${esc(row[c]||'')}">${row[c]||''}</td>`).join('')}</tr>`
  ).join('');

  document.getElementById('previewSection').classList.add('show');
  document.getElementById('previewSection').scrollIntoView({behavior:'smooth'});
}

function getMapping(){
  const m = {};
  TARGET_COLS.forEach(tc=>{
    const sel = document.getElementById('sel_'+sanitize(tc));
    m[tc] = sel ? sel.value : '';
  });
  return m;
}

function buildRow(srcRow, mapping){
  const out = {};

  // Skill columns – if input has a single "skills" col, split by comma/semicolon
  const skillSrcCol = mapping['skills 1'];
  let skillValues = [];
  if(skillSrcCol){
    const rawSkill = String(srcRow[skillSrcCol]||'');
    skillValues = rawSkill.split(/[,;\/|]+/).map(s=>s.trim()).filter(Boolean);
    // normalize against ref
    skillValues = skillValues.map(s=>fuzzyMatch(s, REF.skills)||s);
  }

  TARGET_COLS.forEach((tc,i)=>{
    if(tc.match(/^skills?\s*\d+$/i)||tc.match(/^skill\s*\d+/i)){
      const idx = parseInt(tc.replace(/\D/g,''))-1;
      out[tc] = skillValues[idx] || '';
    } else if(tc==='Designation'){
      const raw = mapping[tc] ? String(srcRow[mapping[tc]]||'') : '';
      out[tc] = raw ? (fuzzyMatch(raw, REF.designations) || '') : '';
    } else if(tc==='City'){
      const raw = mapping[tc] ? String(srcRow[mapping[tc]]||'') : '';
      out[tc] = raw ? (fuzzyMatch(raw, REF.cities)||raw) : '';
    } else if(tc.match(/^language\s*\d+/i)){
      const src = mapping[tc];
      out[tc] = src ? String(srcRow[src]||'') : '';
    } else if(tc==='gender'){
      const raw = mapping[tc] ? String(srcRow[mapping[tc]]||'').toLowerCase() : '';
      if(raw.startsWith('m')) out[tc]='Male';
      else if(raw.startsWith('f')) out[tc]='Female';
      else out[tc]=raw?String(srcRow[mapping[tc]]||''):'';
    } else if(tc==='DOB'){
      const src = mapping[tc];
      out[tc] = src ? String(srcRow[src]||'') : '';
    } else {
      out[tc] = mapping[tc] ? String(srcRow[mapping[tc]]||'') : '';
    }
  });

  // Intelligence Context Inference (Sheet Name for Designation)
  const context = inferFromContext(activeSheet);
  if (!out['Designation'] && context.designation) out['Designation'] = context.designation;
  
  // No random skill generation: only use skills found in the sheet
  TARGET_COLS.forEach(tc => {
      if(tc.match(/^skills?\s*\d+$/i)||tc.match(/^skill\s*\d+/i)){
          const idx = parseInt(tc.replace(/\D/g,''))-1;
          if (!out[tc]) out[tc] = skillValues[idx] || '';
      }
  });

  // Final Designation Guard: Ensure it's never blank and always matches reference
  if (!out['Designation']) {
      out['Designation'] = context.designation || "Advisor"; 
  }

  // Post-processing and intelligence rules
  if (out['Number'] && !out['Whatsapp Nmbr']) out['Whatsapp Nmbr'] = out['Number'];
  if (!out['Number'] && out['Whatsapp Nmbr']) out['Number'] = out['Whatsapp Nmbr'];

  if (!out['Email ID'] || out['Email ID'].trim() === '') {
      out['Email ID'] = 'info@site4people.com';
  }

  if (out['DOB']) {
      out['DOB'] = out['DOB'].trim();
  }

  if (out['Total Exp.']) {
      const match = String(out['Total Exp.']).match(/[\d.]+/);
      if (match) out['Total Exp.'] = match[0];
  } else {
      out['Total Exp.'] = '0';
  }
  
  if (!out['Area'] || out['Area'].trim() === '') {
      out['Area'] = out['City'] ? out['City'] : 'Not Available';
  }

  return out;
}

function fuzzyMatch(val, list){
  if(!val||!list) return '';
  const v = val.toLowerCase().trim();
  // exact
  const exact = list.find(l=>l.toLowerCase()===v);
  if(exact) return exact;
  
  // contains (only if both string and list item are reasonably long to prevent wild computer generation)
  if (v.length >= 3) {
      const ct = list.find(l=> {
          const lowerL = l.toLowerCase();
          if (lowerL.length < 3) return false;
          return lowerL.includes(v) || v.includes(lowerL);
      });
      if(ct) return ct;
  }

  // word-token match fallback (best for titles)
  const vWords = v.split(/[\s,.\/-]+/).filter(w => w.length >= 4);
  if (vWords.length > 0) {
      const best = list.find(l => {
          const lLow = l.toLowerCase();
          return vWords.some(vw => lLow.includes(vw));
      });
      if (best) return best;
  }
  return '';
}

function formatDate(val){
  if(!val) return '';
  if(typeof val==='number'){
    // Only treat as Excel serial date if the number is large (e.g., > 1000)
    // Small numbers are usually Age, Experience, or Counts.
    if (val < 1000) return String(val);
    
    // Excel serial date
    const d = new Date((val-25569)*86400*1000);
    const mm = String(d.getMonth()+1).padStart(2, '0');
    const dd = String(d.getDate()).padStart(2, '0');
    return `${dd}/${mm}/${d.getFullYear()}`;
  }
  return String(val);
}

function inferFromContext(sheetName) {
    if (!sheetName) return { skills: [], designation: '' };
    const sLow = sheetName.toLowerCase();
    let skills = [];
    let designation = "";

    // 1. Infer skills from sheet name
    REF.skills.forEach(s => {
        if (s.length >= 4 && sLow.includes(s.toLowerCase())) {
            if (!skills.includes(s)) skills.push(s);
        }
    });

    // 2. Infer designation from sheet name
    REF.designations.forEach(d => {
        if (d.length >= 5 && sLow.includes(d.toLowerCase())) {
            if (d.length > designation.length) designation = d;
        }
    });

    return { skills, designation };
}

// ─── Download CSV ─────────────────────────────────────────────────────────────
function downloadCSV(){
  if(!mappedData.length){ toast('No data to download'); return; }
  const rows = [TARGET_COLS.join(','),
    ...mappedData.map(r=>TARGET_COLS.map(c=>csvCell(r[c]||'')).join(','))
  ];
  const blob = new Blob([rows.join('\r\n')],{type:'text/csv;charset=utf-8;'});
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob);
  a.download = originalFileName + '_site4people.csv';
  a.click();
  toast('✅ CSV downloaded successfully!');
}

function csvCell(v){
  const s = String(v);
  return s.includes(',')||s.includes('"')||s.includes('\n') ? '"'+s.replace(/"/g,'""')+'"' : s;
}

function resetTool(){
  workbook=null; activeSheet=null; sourceData=[]; sourceHeaders=[]; mappedData=[];
  document.getElementById('sheetPicker').classList.remove('show');
  document.getElementById('mappingSection').classList.remove('show');
  document.getElementById('previewSection').classList.remove('show');
  document.getElementById('fileInput').value='';
}

function toast(msg){
  const t=document.getElementById('toast');
  t.textContent=msg; t.classList.add('show');
  setTimeout(()=>t.classList.remove('show'),3000);
}
</script>
</body>
</html>"""

html = html.replace('__REF_DATA__', ref_js)
html = html.replace('__TARGET_COLS__', json.dumps(TARGET_COLS, ensure_ascii=False))

with open('leads_formatter.html', 'w', encoding='utf-8') as f:
    f.write(html)

print('Done! leads_formatter.html created.')
print('File size:', len(html), 'bytes')
