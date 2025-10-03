const fileInput = document.getElementById('fileInput');
const sheetSelect = document.getElementById('sheetSelect');
// splitKey: default column to group employees by (prefer Employee ID, then Name)
let splitKey = null;
const preview = document.getElementById('preview');
const messages = document.getElementById('messages');
const employeeSelect = document.getElementById('employeeSelect');
const printBtn = document.getElementById('printBtn');
let workbook = null;
let currentSheetName = null;
let lastRows = []; // stores parsed JSON rows for selected sheet
let rawRows = []; // stores sheet as arrays (header rows included)
let swDescriptor = null; // text like 'SW:Start-Work|EW:End-Work' or 'SW - EW'

function showMessage(msg, isError=false){
  messages.textContent = msg;
  messages.style.color = isError ? '#b91c1c' : '#065f46';
}

fileInput.addEventListener('change', async (e) => {
  const file = e.target.files[0];
  if(!file) return;
  showMessage('Reading file...');
  const data = await file.arrayBuffer();
  try{
    workbook = XLSX.read(data, {type:'array'});
  }catch(err){
    showMessage('Failed to parse Excel file: '+err.message, true);
    return;
  }

  // populate sheet select
  sheetSelect.style.display = '';
  sheetSelect.innerHTML = '';
  workbook.SheetNames.forEach(name => {
    const opt = document.createElement('option');
    opt.value = name; opt.textContent = name;
    sheetSelect.appendChild(opt);
  });
  currentSheetName = workbook.SheetNames[0];
  sheetSelect.value = currentSheetName;

  loadSheet(currentSheetName);
});

sheetSelect.addEventListener('change', (e)=>{
  currentSheetName = e.target.value;
  loadSheet(currentSheetName);
});

function loadSheet(sheetName){
  const ws = workbook.Sheets[sheetName];
  // get raw rows as arrays
  rawRows = XLSX.utils.sheet_to_json(ws, {header:1, defval: ''});

  // detect header row by searching for a cell that contains 'Employee ID'
  let headerIndex = null;
  for(let i=0;i<Math.min(10, rawRows.length); i++){
    const r = rawRows[i];
    if(r && r.some(c => typeof c === 'string' && c.toLowerCase().includes('employee id'))){
      headerIndex = i;
      break;
    }
  }
  // fallback to first non-empty row
  if(headerIndex === null){
    for(let i=0;i<rawRows.length;i++){
      const r = rawRows[i];
      if(r && r.some(c => c !== '')){ headerIndex = i; break; }
    }
  }
  if(headerIndex === null) headerIndex = 0;

  // detect SW descriptor in the first few rows (above header)
  swDescriptor = null;
  for(let i=0;i<Math.min(headerIndex, 6); i++){
    const r = rawRows[i];
    if(!r) continue;
    for(const cell of r){
      if(typeof cell === 'string' && /SW\s*[:\-\/ ]?\s*Start|Start-Work|SW:|SW - EW|EW/i.test(cell)){
        swDescriptor = cell;
        break;
      }
    }
    if(swDescriptor) break;
  }

  // build columns from header row
  const headerRow = rawRows[headerIndex] || [];
  const columns = headerRow.map(c => (c === undefined || c === null) ? '' : String(c).trim());

  // fix empty or auto-generated names like '__EMPTY' or 'Unnamed' by checking nearby rows (above/below)
  const nextRow = rawRows[headerIndex+1] || [];
  const prevRow = rawRows[headerIndex-1] || [];
  for(let i=0;i<columns.length;i++){
    const name = columns[i];
    const isEmptyLike = !name || /^(__empty|unnamed|empty|__EMPTY)/i.test(name);
    if(isEmptyLike){
      // prefer nextRow if it looks like a date or contains '/'
      const candNext = nextRow[i];
      const candPrev = prevRow[i];
      const isDateLike = v => typeof v === 'string' && (v.includes('/') || /^20\d{2}/.test(v.trim()));
      if(isDateLike(candNext)) columns[i] = String(candNext).trim();
      else if(isDateLike(candPrev)) columns[i] = String(candPrev).trim();
      else if(candNext && String(candNext).trim() !== '') columns[i] = String(candNext).trim();
      else if(candPrev && String(candPrev).trim() !== '') columns[i] = String(candPrev).trim();
      else columns[i] = 'Column_' + (i+1);
    }
  }

  // parse data rows using header row as columns
  const json = XLSX.utils.sheet_to_json(ws, {header: columns, range: headerIndex+1, defval: ''});
  lastRows = json;

  if(json.length === 0){
    preview.innerHTML = '<p>No data found on selected sheet.</p>';
    employeeSelect.innerHTML = '<option>(no employees)</option>';
    employeeSelect.disabled = true;
    printBtn.disabled = true;
    showMessage('Ready — but sheet has no rows.');
    return;
  }

  // show preview table (first 10 rows)
  let html = '';
  try{
    const cols = Object.keys(json[0]);
    html = '<table><thead><tr>' + cols.map(c => '<th>' + escapeHtml(c) + '</th>').join('') + '</tr></thead><tbody>';
    json.slice(0,10).forEach(row=>{
      html += '<tr>' + cols.map(c => '<td>' + escapeHtml(String(row[c]||'')) + '</td>').join('') + '</tr>';
    });
    html += '</tbody></table>';
    preview.innerHTML = html;

    // determine split key (prefer Employee ID, then Name, else first column)
    splitKey = cols.includes('Employee ID') ? 'Employee ID' : (cols.includes('Name') ? 'Name' : cols[0]);
    // populate employees dropdown using splitKey
    const key = splitKey || cols[0];
    const groups = {};
    json.forEach(r => {
      const k = String(r[key]||'UNKNOWN').trim() || 'UNKNOWN';
      if(!groups[k]) groups[k]=[];
      groups[k].push(r);
    });
    employeeSelect.innerHTML = '';
    Object.keys(groups).forEach(id => {
      const opt = document.createElement('option'); opt.value = id; opt.textContent = id; employeeSelect.appendChild(opt);
    });
    // auto-select first employee to show preview immediately
    if(employeeSelect.options.length > 0){
      employeeSelect.selectedIndex = 0;
      // render preview for first
      setTimeout(()=>{ renderPreviewFor(employeeSelect.value); }, 0);
    }
    employeeSelect.disabled = false;
    printBtn.disabled = false;
    showMessage('Ready — select an employee to preview.');
  }catch(err){
    console.error(err);
    showMessage('Failed to render preview: '+err.message, true);
  }
}

// keySelect removed from UI; grouping is handled automatically via splitKey

employeeSelect.addEventListener('change', ()=>{
  renderPreviewFor(employeeSelect.value);
});

printBtn.addEventListener('click', ()=>{
  // print only the preview
  const content = preview.innerHTML;
  const win = window.open('', '_blank');
  win.document.write('<html><head><title>Print Preview</title>');
  win.document.write('<link rel="stylesheet" href="style.css">');
  win.document.write('</head><body>');
  win.document.write(content);
  win.document.write('</body></html>');
  win.document.close();
  win.focus();
  setTimeout(()=>{ win.print(); }, 500);
});

function renderPreviewFor(empId){
  if(!lastRows || lastRows.length===0) return;
  const key = splitKey || Object.keys(lastRows[0])[0];
  const rows = lastRows.filter(r => String(r[key]||'').trim() === String(empId));
  if(rows.length===0){ preview.innerHTML = '<p>No records for selected employee.</p>'; return; }

  const columns = Object.keys(lastRows[0]);

  // detect date columns (heuristic: look for columns containing '/' or starting with 20)
  const dateCols = columns.filter(c => (typeof c === 'string') && (c.includes('/') || /^20\d{2}/.test(c)));

  // prepare SW/EW options per date (collect across all rows)
  const swOptionsPerDate = {};
  // partsPerDate: map dateCol -> array of observed parts for current employee rows
  const partsPerDate = {};
  dateCols.forEach(dc => {
    const set = new Set();
    lastRows.forEach(r => { const v = String(r[dc]||'').trim(); if(v) {
      // split multi-line entries and add each
      String(v).split(/\r?\n/).map(x=>x.trim()).filter(Boolean).forEach(x=>set.add(x));
    }});
    swOptionsPerDate[dc] = Array.from(set).filter(Boolean).sort();
  });

  // build HTML preview with SW descriptor as a left column cell with rowspan so dates are next to it
  let html = '<div class="a4">';
  html += '<h2>Attendance Record</h2>';
  html += `<div class="meta"><strong>Employee ID:</strong> ${escapeHtml(empId)} &nbsp;&nbsp; <strong>Name:</strong> ${escapeHtml(rows[0]['Name']||rows[0]['name']||'')} &nbsp;&nbsp; <strong>Department:</strong> ${escapeHtml(rows[0]['Department']||'')}</div>`;

  if(dateCols.length){
    // compute total number of rows = number of date columns
    const total = dateCols.length;

  html += '<table><thead><tr>';
  html += '<th>Date</th><th>SW - EW</th>';
  html += '</tr></thead><tbody>';

    dateCols.forEach((dc, dcIdx) => {
      // parts for this employee/date: prefer values from 'rows' (employee-specific), fallback to empty array
      const partsRaw = rows.map(r => String(r[dc]||'').trim()).filter(Boolean);
      const parts = partsRaw.length ? partsRaw.flatMap(v => v.split(/\r?\n/).map(x=>x.trim()).filter(Boolean)) : (partsPerDate[dc] || []);
      const rawJoined = parts.join('\n');
      html += '<tr>';
      html += '<td>' + escapeHtml(dc) + '</td>';
      // SW/EW cell: show joined lines, or interactive select
      // static: show all parts separated by <br>
      const cellHtml = (parts.length? parts : ['']).map(p => escapeHtml(p)).join('<br>');
      html += '<td>' + cellHtml + '</td>';
      html += '</tr>';
    });

    html += '</tbody></table>';
  } else {
    // fallback: display all columns horizontally as before
    html += '<table><thead><tr>';
    columns.forEach(c => html += '<th>'+escapeHtml(c)+'</th>');
    html += '</tr></thead><tbody>';
    rows.forEach(r =>{
      html += '<tr>';
      columns.forEach(c =>{
        const cell = r[c] || '';
        html += '<td>'+escapeHtml(String(cell))+'</td>';
      });
      html += '</tr>';
    });
    html += '</tbody></table>';
  }

  html += '</div>';
  preview.innerHTML = html;
}

function escapeHtml(s){
  return String(s).replaceAll('&','&amp;').replaceAll('<','&lt;').replaceAll('>','&gt;');
}

// Split/download feature removed - UI is preview-only now.

if(!String.prototype.replaceAll){
  String.prototype.replaceAll = function(search, replacement){
    return this.split(search).join(replacement);
  }
}
