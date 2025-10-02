(function(){
  "use strict";
  const byId = id => document.getElementById(id);
  const UI = {
    formInput: byId('formDocx'), targetInput: byId('targetDocx'),
    parseBtn: byId('parseBtn'), parseStatus: byId('parseStatus'),
    fieldsWrap: byId('fields'), fieldCount: byId('fieldCount'),
    search: byId('search'), generateBtn: byId('generateBtn'),
    genStatus: byId('genStatus'),
    includeHeaders: byId('includeHeaders'), includeNotes: byId('includeNotes'),
    strictVars: byId('strictVars'), replaceEmpties: byId('replaceEmpties'),
    clearAll: byId('clearAll'), exportJson: byId('exportJson'), importJson: byId('importJson'),
    pronounPreset: byId('pronounPreset'), applyPronouns: byId('applyPronouns'),
    HeSheTheyCap: byId('HeSheTheyCap'), HeSheTheyLower: byId('HeSheTheyLower'),
    HisHerTheirCap: byId('HisHerTheirCap'), HisHerTheirLower: byId('HisHerTheirLower'),
    DaughterSon: byId('DaughterSon'), libStatus: byId('libStatus'), themeToggle: byId('themeToggle')
  };

  function showError(msg){
    const b = document.getElementById('errorBanner');
    const t = document.getElementById('errorText');
    if(b && t){ b.style.display='block'; t.textContent = String(msg || 'Unknown'); }
  }
  window.addEventListener('error', e => showError(e.message || e.error || 'Error'));
  window.addEventListener('unhandledrejection', e => showError((e.reason && (e.reason.message || e.reason)) || 'Promise rejection'));

  UI.libStatus.textContent = 'Script started…';
  setTimeout(()=>{ UI.libStatus.textContent = window.JSZip ? 'JSZip ready' : 'JSZip not loaded'; }, 200);

  // Theme init
  const THEME_KEY = 'docx_filler_theme';
  function applyTheme(th){
    document.documentElement.setAttribute('data-theme', th);
    if (UI.themeToggle) { UI.themeToggle.textContent = th === 'dark' ? '🌙' : '🌞'; UI.themeToggle.setAttribute('aria-label', th==='dark' ? 'Switch to light' : 'Switch to dark'); }
  }
  const savedTheme = localStorage.getItem(THEME_KEY) || 'dark';
  applyTheme(savedTheme);
  if (UI.themeToggle) UI.themeToggle.addEventListener('click', ()=>{
    const curr = document.documentElement.getAttribute('data-theme') || 'dark';
    const next = curr === 'dark' ? 'light' : 'dark';
    localStorage.setItem(THEME_KEY, next);
    applyTheme(next);
  });

  // State
  let variables = new Map(); // name -> {label,value,source}
  let ordered = [];
  let extractedFromForm = new Set();

  const WNS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

  function textOf(node) {
    const runs = Array.from(node.getElementsByTagNameNS(WNS,'t'));
    return runs.map(t=>t.textContent).join('');
  }
  function hasVars(s){ return /\*[A-Za-z][A-Za-z0-9]*\*/.test(s||''); }
  function clean(s){ return (s||'').replace(/\s+/g,' ').replace(/\s*[:：]\s*$/,'').replace(/[—\-–·•]*\s*$/,'').trim(); }
  function findVars(txt){ const out=[]; const re=/\*([A-Za-z][A-Za-z0-9]*)\*/g; let m; while((m=re.exec(txt))!==null) out.push({full:m[0],name:m[1],index:m.index}); return out; }
  function inTable(el){ while(el && el.parentNode){ el = el.parentNode; if(el.localName==='tbl') return true; } return false; }

  function addVar(name,label,source){
    extractedFromForm.add(name);
    if(!variables.has(name)){ variables.set(name,{label:label||name,value:'',source}); ordered.push(name); }
    else {
      const cur = variables.get(name);
      if(label && (!cur.label || label.length < cur.label.length)) cur.label = label;
      if(source && !cur.source) cur.source = source;
    }
  }

  function parseFormXml(xmlText){
    const parser = new DOMParser(); const xml = parser.parseFromString(xmlText,'application/xml');
    const tables = Array.from(xml.getElementsByTagNameNS(WNS,'tbl')).map(tbl => {
      const tblRows = Array.from(tbl.getElementsByTagNameNS(WNS,'tr')).map(tr => {
        const cells = Array.from(tr.getElementsByTagNameNS(WNS,'tc')).map(tc => ({ node: tc, text: textOf(tc) }));
        return { node: tr, cells };
      });
      return { node: tbl, rows: tblRows };
    });
    const paras = Array.from(xml.getElementsByTagNameNS(WNS,'p')).filter(p => !inTable(p)).map(p=>({node:p,text:textOf(p)}));
    return {tables, paras};
  }

  function nearestRowHeader(tbl, r, c){
    for(let j=c-1;j>=0;j--){
      const t = tbl.rows[r].cells[j]?.text || '';
      const T = clean(t);
      if(T && !hasVars(T)) return T;
    }
    return '';
  }
  function nearestColHeader(tbl, r, c){
    for(let i=r-1;i>=0;i--){
      const t = tbl.rows[i].cells[c]?.text || '';
      const T = clean(t);
      if(T && !hasVars(T)) return T;
    }
    return '';
  }

  
  // Ordered extraction: walk w:body children to preserve document order
  function extractFromFormOrdered(xmlText){
    const parser = new DOMParser();
    const xml = parser.parseFromString(xmlText,'application/xml');
    const body = xml.getElementsByTagNameNS(WNS,'body')[0];
    if(!body) return;

    function getText(node){
      const runs = Array.from(node.getElementsByTagNameNS(WNS,'t'));
      return runs.map(t=>t.textContent||'').join('');
    }
    function processParagraph(p){
      const text = getText(p);
      const hits = findVars(text);
      if(!hits.length) return;
      hits.forEach(h => {
        let prefix = text.slice(0,h.index).trim();
        const lastNL = Math.max(prefix.lastIndexOf('\n'), prefix.lastIndexOf('\r'));
        if (lastNL !== -1) prefix = prefix.slice(lastNL+1);
        const lastColon = prefix.lastIndexOf(':');
        if (lastColon !== -1) prefix = prefix.slice(0,lastColon);
        const label = clean(prefix) || h.name;
        addVar(h.name,label,'paragraph');
      });
    }
    function processTable(tbl){
      const rows = Array.from(tbl.getElementsByTagNameNS(WNS,'tr'));
      const cellsOf = (tr) => Array.from(tr.getElementsByTagNameNS(WNS,'tc'));
      // Precompute grid of cell texts to speed up header lookups
      const grid = rows.map(tr => cellsOf(tr).map(tc => getText(tc)));

      function nearestRowHeader(r,c){
        for(let j=c-1;j>=0;j--){
          const T = clean(grid[r][j]||'');
          if(T && !hasVars(T)) return T;
        }
        return '';
      }
      function nearestColHeader(r,c){
        for(let i=r-1;i>=0;i--){
          const T = clean(grid[i]?.[c]||'');
          if(T && !hasVars(T)) return T;
        }
        return '';
      }

      rows.forEach((tr,r)=>{
        const rowCells = cellsOf(tr);
        rowCells.forEach((tc,c)=>{
          const text = grid[r][c] || '';
          const hits = findVars(text);
          if(!hits.length) return;
          const rowH = clean(nearestRowHeader(r,c));
          const colH = clean(nearestColHeader(r,c));
          hits.forEach(h=>{
            let inlineLabel = clean(text.slice(0,h.index));
            let label = inlineLabel;
            if(!label){
              if(rowH && colH) label = `${rowH} — ${colH}`;
              else if(rowH) label = rowH;
              else if(colH) label = colH;
            }
            if(!label){
              const left = c>0 ? clean(grid[r][c-1]||'') : '';
              const right = c < (grid[r]?.length||0)-1 ? clean(grid[r][c+1]||'') : '';
              const above = r>0 ? clean(grid[r-1]?.[c]||'') : '';
              label = left && !hasVars(left) ? left :
                      right && !hasVars(right) ? right :
                      above && !hasVars(above) ? above : '';
            }
            if(!label){
              const fallback = clean(text.replace(h.full,''));
              if(fallback) label = fallback;
            }
            addVar(h.name, label || h.name, 'table');
          });
        });
      });
    }

    const kids = Array.from(body.childNodes).filter(n => n.nodeType===1);
    kids.forEach(el => {
      if (el.localName === 'p') processParagraph(el);
      else if (el.localName === 'tbl') processTable(el);
    });
  }

function extractFromForm(xmlText){
    const {tables, paras} = parseFormXml(xmlText);

    // Tables: combine RowHeader + ColumnHeader
    tables.forEach(tbl => {
      tbl.rows.forEach((row, r) => {
        row.cells.forEach((cell, c) => {
          const hits = findVars(cell.text);
          if(!hits.length) return;
          const rowH = clean(nearestRowHeader(tbl, r, c));
          const colH = clean(nearestColHeader(tbl, r, c));
          hits.forEach(h => {
            let inlineLabel = clean(cell.text.slice(0, h.index));
            let label = inlineLabel;
            if(!label){
              if(rowH && colH) label = `${rowH} — ${colH}`;
              else if(rowH) label = rowH;
              else if(colH) label = colH;
            }
            if(!label){
              const left = c>0 ? clean(tbl.rows[r].cells[c-1].text) : '';
              const right = c<row.cells.length-1 ? clean(tbl.rows[r].cells[c+1].text) : '';
              const above = r>0 ? clean(tbl.rows[r-1].cells[c].text) : '';
              label = left && !hasVars(left) ? left :
                      right && !hasVars(right) ? right :
                      above && !hasVars(above) ? above : '';
            }
            if(!label){
              const fallback = clean(cell.text.replace(h.full,''));
              if(fallback) label = fallback;
            }
            addVar(h.name, label || h.name, 'table');
          });
        });
      });
    });

    // Paragraphs
    paras.forEach(it => {
      const hits = findVars(it.text); if(!hits.length) return;
      hits.forEach(h => {
        let prefix = it.text.slice(0,h.index).trim();
        const lastNL = Math.max(prefix.lastIndexOf('\n'), prefix.lastIndexOf('\r'));
        if (lastNL !== -1) prefix = prefix.slice(lastNL+1);
        const lastColon = prefix.lastIndexOf(':');
        if (lastColon !== -1) prefix = prefix.slice(0,lastColon);
        const label = clean(prefix) || h.name;
        addVar(h.name,label,'paragraph');
      });
    });
  }

  // DOM-based cross-run replacement (no regex)
  function replaceInXmlDom(xmlText, replMap) {
    const parser = new DOMParser();
    const xml = parser.parseFromString(xmlText, 'application/xml');
    const tNodes = Array.from(xml.getElementsByTagNameNS(WNS, 't'));
    if (!tNodes.length) return xmlText;

    const nodeTexts = tNodes.map(n => n.textContent || '');
    const positions = new Array(nodeTexts.length);
    let acc = 0;
    for (let i = 0; i < nodeTexts.length; i++) { positions[i] = acc; acc += nodeTexts[i].length; }
    const concat = nodeTexts.join('');
    if (!concat) return xmlText;

    const reps = [];
    const keys = Array.from(replMap.keys());
    for (const k of keys) {
      const val = String(replMap.get(k) ?? '');
      if (!k) continue;
      let idx = 0;
      while (true) {
        idx = concat.indexOf(k, idx);
        if (idx === -1) break;
        reps.push({ start: idx, end: idx + k.length, value: val });
        idx += Math.max(1, k.length);
      }
    }
    if (!reps.length) return xmlText;

    function locate(index) {
      let lo = 0, hi = positions.length - 1, mid;
      while (lo <= hi) {
        mid = (lo + hi) >> 1;
        const start = positions[mid];
        const end = start + nodeTexts[mid].length;
        if (index < start) hi = mid - 1;
        else if (index >= end) lo = mid + 1;
        else return { node: mid, off: index - start };
      }
      const last = positions.length - 1;
      return { node: last, off: nodeTexts[last].length };
    }

    reps.sort((a,b) => b.start - a.start);
    for (const r of reps) {
      const A = locate(r.start);
      const B = locate(r.end);
      if (A.node === B.node) {
        const t = nodeTexts[A.node];
        nodeTexts[A.node] = t.slice(0, A.off) + r.value + t.slice(B.off);
      } else {
        const tA = nodeTexts[A.node];
        const tB = nodeTexts[B.node];
        nodeTexts[A.node] = tA.slice(0, A.off) + r.value;
        for (let n = A.node + 1; n < B.node; n++) nodeTexts[n] = '';
        nodeTexts[B.node] = tB.slice(B.off);
      }
    }

    for (let i = 0; i < tNodes.length; i++) tNodes[i].textContent = nodeTexts[i];
    const ser = new XMLSerializer();
    return ser.serializeToString(xml);
  }

  function render(filter=''){
    const wrap = document.getElementById('fields'); wrap.innerHTML='';
    const term = (filter||'').toLowerCase();
    const list = ordered.filter(k=>{
      const info = variables.get(k);
      return !term || k.toLowerCase().includes(term) || (info.label||'').toLowerCase().includes(term);
    });
    document.getElementById('fieldCount').textContent = `${ordered.length} fields found • ${list.length} shown`;
    list.forEach(k=>{
      const info = variables.get(k);
      const field = document.createElement('div'); field.className='field';
      const label = document.createElement('label');
      label.innerHTML = `<div class="label-row"><span>${info.label || k}</span><span class="kbd">*${k}*</span>${info.source?`<span class="chip2">${info.source}</span>`:''}</div>`;
      const input = document.createElement('input'); input.value = info.value || '';
      input.addEventListener('input', ()=>{ variables.get(k).value = input.value; });
      field.appendChild(label); field.appendChild(input); wrap.appendChild(field);
    });
  }

  document.getElementById('search').addEventListener('input', e=>render(e.target.value));
  document.getElementById('clearAll').addEventListener('click', ()=>{ variables.forEach(v=>v.value=''); render(document.getElementById('search').value); });

  // Export/Import
  document.getElementById('exportJson').addEventListener('click', ()=>{
    const obj = {}; variables.forEach((v,k)=>obj[k]=v.value||'');
    const blob = new Blob([JSON.stringify(obj,null,2)], {type:'application/json'});
    const a = document.createElement('a'); a.href = URL.createObjectURL(blob);

    // Build filename for JSON: "Lastname Firstname Psych Assessment Form Month Year.json"
    const getVar = (k) => (variables.has(k) && (variables.get(k).value||'').toString().trim()) || '';
    const first = getVar('FirstName');
    const last  = getVar('LastName');
    const now = new Date();
    const month = now.toLocaleString(undefined, { month: 'long' });
    const year = now.getFullYear();
    let fname = (last && first)
      ? `${last} ${first} Psych Assessment Form ${month} ${year}.json`
      : `Psych Assessment Form ${month} ${year}.json`;
    // sanitize filename
    fname = fname.replace(/[\/\?%*:|"<>]/g, '-').replace(/\s+/g,' ').trim();

    a.download = fname;
    a.click(); URL.revokeObjectURL(a.href);
  });
  document.getElementById('importJson').addEventListener('change', async e=>{
    const f=e.target.files?.[0]; if(!f) return;
    try{ const obj=JSON.parse(await f.text());
      Object.entries(obj).forEach(([k,v])=>{ if(!variables.has(k)){variables.set(k,{label:k,value:String(v||'')}); ordered.push(k);} else variables.get(k).value=String(v||''); });
      render(document.getElementById('search').value);
    }catch{ alert('Invalid JSON'); }
  });

  // Pronoun helper
  document.getElementById('applyPronouns').addEventListener('click', ()=>{
    const preset = document.getElementById('pronounPreset').value;
    const P={she:{HeSheTheyCap:'She',HeSheTheyLower:'she',HisHerTheirCap:'Her',HisHerTheirLower:'her',DaughterSon:'daughter'},
             he:{HeSheTheyCap:'He',HeSheTheyLower:'he',HisHerTheirCap:'His',HisHerTheirLower:'his',DaughterSon:'son'},
             they:{HeSheTheyCap:'They',HeSheTheyLower:'they',HisHerTheirCap:'Their',HisHerTheirLower:'their',DaughterSon:'child'}}[preset]||{};
    Object.entries(P).forEach(([k,v])=>{ if(!variables.has(k)){variables.set(k,{label:k,value:v}); ordered.push(k);} else variables.get(k).value=v; });
    render(document.getElementById('search').value);
  });

  // Parse form
  document.getElementById('parseBtn').addEventListener('click', async ()=>{
    document.getElementById('parseStatus').textContent = 'Parsing…';
    try{
      if(!document.getElementById('formDocx').files?.[0]){ alert('Please choose Template_Form.docx'); return; }
      if (!window.JSZip) throw new Error('JSZip not loaded; ensure jszip.min.js is in the same folder.');
      const buf = await document.getElementById('formDocx').files[0].arrayBuffer();
      const zip = await JSZip.loadAsync(buf);
      const xml = await zip.file('word/document.xml').async('string');
      variables = new Map(); ordered = []; extractedFromForm = new Set();
      ['HeSheTheyCap','HeSheTheyLower','HisHerTheirCap','HisHerTheirLower','DaughterSon'].forEach(k=>{variables.set(k,{label:k,value:''}); ordered.push(k);});
      extractFromFormOrdered(xml);
      document.getElementById('parseStatus').textContent = `Parsed labels • ${extractedFromForm.size} variables found in Template_Form`;
      render();
    }catch(e){ console.error(e); document.getElementById('parseStatus').textContent='Failed to parse form DOCX'; showError(e.message||e); }
  });

  // Generate
  document.getElementById('generateBtn').addEventListener('click', async ()=>{
    document.getElementById('genStatus').textContent = 'Generating…';
    try{
      if(!document.getElementById('targetDocx').files?.[0]){ alert('Please choose Template_Document.docx'); return; }
      if (!window.JSZip) throw new Error('JSZip not loaded; ensure jszip.min.js is in the same folder.');
      const strict = document.getElementById('strictVars').checked;
      const replaceEmpties = document.getElementById('replaceEmpties').checked;
      const buf = await document.getElementById('targetDocx').files[0].arrayBuffer();
      const zip = await JSZip.loadAsync(buf);

      const repl = new Map();
      variables.forEach((info,name)=>{
        const key = `*${name}*`; const raw = (info.value ?? '');
        const val = String(raw);
        const shouldReplace = replaceEmpties ? (strict ? extractedFromForm.has(name) : true)
                                             : (val.length > 0 && (!strict || extractedFromForm.has(name)));
        if (shouldReplace) repl.set(key, val);
      });

      async function replacePart(path){
        if(!zip.file(path)) return;
        const xml = await zip.file(path).async('string');
        const newXml = replaceInXmlDom(xml, repl);
        await zip.file(path, newXml);
      }

      // main
      await replacePart('word/document.xml');
      if (document.getElementById('includeHeaders').checked) {
        for(const p in zip.files){ if(/^word\/header\d+\.xml$/.test(p) || /^word\/footer\d+\.xml$/.test(p)) await replacePart(p); }
      }
      if (document.getElementById('includeNotes').checked) {
        for (const p of ['word/footnotes.xml','word/endnotes.xml','word/comments.xml']) await replacePart(p);
      }

      const blob = await zip.generateAsync({type:'blob'});
      const a=document.createElement('a'); a.href=URL.createObjectURL(blob);
      const base=(document.getElementById('targetDocx').files[0].name||'Template_Document.docx').replace(/\.docx$/i,'');
      const getVar = (k) => (variables.has(k) && (variables.get(k).value||'').toString().trim()) || '';
      const first = getVar('FirstName');
      const last  = getVar('LastName');
      const now = new Date();
      const month = now.toLocaleString(undefined, { month: 'long' });
      const year = now.getFullYear();
      let fname = `${last || 'Client'}${first ? (' ' + first) : ''} Psych Assessment ${month} ${year}.docx`;
      fname = fname.replace(/[\/\\?%*:|"<>]/g, '-').replace(/\s+/g,' ').trim();
      a.download=fname; a.click(); URL.revokeObjectURL(a.href);
      document.getElementById('genStatus').textContent = 'Done ✓';
    }catch(e){ console.error(e); document.getElementById('genStatus').textContent='Failed to generate DOCX'; showError(e.message||e); }
  });

  // DOM-based replacer
  function replaceInXmlDom(xmlText, replMap) {
    const parser = new DOMParser();
    const xml = parser.parseFromString(xmlText, 'application/xml');
    const tNodes = Array.from(xml.getElementsByTagNameNS(WNS, 't'));
    if (!tNodes.length) return xmlText;

    const nodeTexts = tNodes.map(n => n.textContent || '');
    const positions = new Array(nodeTexts.length);
    let acc = 0;
    for (let i = 0; i < nodeTexts.length; i++) { positions[i] = acc; acc += nodeTexts[i].length; }
    const concat = nodeTexts.join('');
    if (!concat) return xmlText;

    const reps = [];
    const keys = Array.from(replMap.keys());
    for (const k of keys) {
      const val = String(replMap.get(k) ?? '');
      if (!k) continue;
      let idx = 0;
      while (true) {
        idx = concat.indexOf(k, idx);
        if (idx === -1) break;
        reps.push({ start: idx, end: idx + k.length, value: val });
        idx += Math.max(1, k.length);
      }
    }
    if (!reps.length) return xmlText;

    function locate(index) {
      let lo = 0, hi = positions.length - 1, mid;
      while (lo <= hi) {
        mid = (lo + hi) >> 1;
        const start = positions[mid];
        const end = start + nodeTexts[mid].length;
        if (index < start) hi = mid - 1;
        else if (index >= end) lo = mid + 1;
        else return { node: mid, off: index - start };
      }
      const last = positions.length - 1;
      return { node: last, off: nodeTexts[last].length };
    }

    reps.sort((a,b) => b.start - a.start);
    for (const r of reps) {
      const A = locate(r.start);
      const B = locate(r.end);
      if (A.node === B.node) {
        const t = nodeTexts[A.node];
        nodeTexts[A.node] = t.slice(0, A.off) + r.value + t.slice(B.off);
      } else {
        const tA = nodeTexts[A.node];
        const tB = nodeTexts[B.node];
        nodeTexts[A.node] = tA.slice(0, A.off) + r.value;
        for (let n = A.node + 1; n < B.node; n++) nodeTexts[n] = '';
        nodeTexts[B.node] = tB.slice(B.off);
      }
    }

    for (let i = 0; i < tNodes.length; i++) tNodes[i].textContent = nodeTexts[i];
    const ser = new XMLSerializer();
    return ser.serializeToString(xml);
  }

})();