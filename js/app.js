import { parseDocx, buildDocx, stripAccents, jurisPlaceholder, SENSITIVE_PATTERNS } from './docx.js';

const $ = (s) => document.querySelector(s);
const IGNORE_DIRS = ['claude outputs']; // pastas com textos não redigidos pelo escritório

const state = {
  docs: [],             // peças lidas
  byId: new Map(),
  types: [],
  type: null,
  base: null,           // peça-modelo
  sections: [],         // peça em montagem
  replacements: [{ from: '', to: '' }],
  openKey: null,
};
let uid = 0;

// ------------------------------------------------------------------ leitura
function relPath(f) { return f.relativePath || f.webkitRelativePath || f.name; }

// Percorre a pasta escolhida. No Google Drive para computador alguns itens (atalhos, arquivos
// ainda não sincronizados, Documentos Google) não podem ser abertos: são pulados, sem interromper a leitura.
async function walkHandle(dir, prefix, files, skipped) {
  let entries = [];
  try {
    for await (const e of dir.entries()) entries.push(e);
  } catch (e) { skipped.push(`${prefix || dir.name}/ (pasta): ${e.message}`); }
  for (const [name, h] of entries) {
    const p = prefix ? `${prefix}/${name}` : name;
    if (h.kind === 'directory') {
      if (IGNORE_DIRS.includes(name.trim().toLowerCase())) continue;
      $('#loadStatus').textContent = `Procurando arquivos… ${files.length} encontrados`;
      await walkHandle(h, p, files, skipped);
    } else if (/\.docx$/i.test(name) && !name.startsWith('~$')) {
      try { const f = await h.getFile(); f.relativePath = p; files.push(f); } catch (e) { skipped.push(`${p}: ${e.message}`); }
    }
  }
}

function shouldSkip(path) {
  const parts = path.split('/');
  const name = parts[parts.length - 1];
  if (name.startsWith('~$') || !/\.docx$/i.test(name)) return true;
  return parts.slice(0, -1).some((d) => IGNORE_DIRS.includes(d.trim().toLowerCase()));
}

export async function loadFiles(files, rootName, skipped = []) {
  files = files.filter((f) => !shouldSkip(relPath(f)));
  // remove a pasta raiz do caminho (quando vem de <input webkitdirectory>)
  // <input webkitdirectory> inclui o nome da pasta escolhida no caminho; o seletor de pastas não
  const strip = files.length && !files[0].relativePath && files[0].webkitRelativePath ? 1 : 0;
  const prog = $('#progress'); prog.hidden = false;
  const docs = []; const errors = skipped.slice();
  let done = 0;
  const queue = files.slice();
  const worker = async () => {
    while (queue.length) {
      const f = queue.shift();
      const parts = relPath(f).split('/').slice(strip);
      const folder = parts.length > 1 ? parts[0] : '(raiz)';
      const name = parts[parts.length - 1].replace(/\.docx$/i, '');
      try {
        const d = await parseDocx(f, { id: parts.join('/'), path: parts.join('/'), folder, sub: parts.slice(1, -1).join(' / '), name, file: f });
        d.tags = name.includes(' - ') ? name.split(' - ').slice(1).join(' - ').split(';').map((s) => s.trim()).filter(Boolean) : [];
        docs.push(d);
      } catch (e) { errors.push(`${parts.join('/')}: ${e.message}`); }
      done++;
      prog.querySelector('.bar').style.width = `${(100 * done / files.length).toFixed(1)}%`;
      prog.querySelector('span').textContent = `Lendo peças… ${done}/${files.length}`;
    }
  };
  await Promise.all(Array.from({ length: 6 }, worker));
  prog.hidden = true;
  docs.sort((a, b) => a.path.localeCompare(b.path, 'pt'));
  state.docs = docs;
  state.byId = new Map(docs.map((d) => [d.id, d]));
  state.types = [...new Set(docs.map((d) => d.folder))].sort((a, b) => a.localeCompare(b, 'pt', { numeric: true }));
  const st = $('#loadStatus');
  st.textContent = `${docs.length} peças lidas${rootName ? ` de “${rootName}”` : ''}${errors.length ? ` · ${errors.length} não lida(s) (ver)` : ''}`;
  st.title = errors.join('\n');
  st.style.cursor = errors.length ? 'pointer' : '';
  st.onclick = errors.length ? () => alert('Arquivos não lidos:\n\n' + errors.join('\n')) : null;
  if (errors.length) console.warn('Arquivos não lidos:\n' + errors.join('\n'));
  $('#welcome').hidden = true; $('#app').hidden = false;
  renderTypes();
}

// IndexedDB: guarda o "atalho" da pasta para reabrir sem procurar de novo
function idb() {
  return new Promise((res, rej) => {
    const r = indexedDB.open('minutario', 1);
    r.onupgradeneeded = () => r.result.createObjectStore('kv');
    r.onsuccess = () => res(r.result); r.onerror = () => rej(r.error);
  });
}
async function kv(key, val) {
  const db = await idb();
  return new Promise((res, rej) => {
    const tx = db.transaction('kv', val === undefined ? 'readonly' : 'readwrite');
    const st = tx.objectStore('kv');
    const r = val === undefined ? st.get(key) : st.put(val, key);
    r.onsuccess = () => res(r.result); r.onerror = () => rej(r.error);
  });
}

async function loadFromHandle(handle) {
  $('#loadStatus').textContent = 'Procurando arquivos…';
  const files = []; const skipped = [];
  await walkHandle(handle, '', files, skipped);
  if (!files.length) {
    $('#loadStatus').textContent = 'Nenhuma peça encontrada.';
    alert('Não encontrei arquivos .docx nessa pasta' + (skipped.length ? ` (${skipped.length} item(ns) não puderam ser abertos).` : '.') +
      '\n\nVou abrir o seletor alternativo: escolha a pasta “Trabalhista” e clique em “Carregar”.');
    $('#dirInput').click();
    return;
  }
  await loadFiles(files, handle.name, skipped);
}

async function pickFolder() {
  if (window.showDirectoryPicker) {
    try {
      const h = await window.showDirectoryPicker({ id: 'minutario', mode: 'read' });
      kv('dir', h).catch(() => {});
      await loadFromHandle(h);
    } catch (e) {
      if (e.name === 'AbortError') return;
      console.error(e);
      alert('O navegador não conseguiu ler a pasta por este método (' + e.message + ').\n\nVou abrir o seletor alternativo: escolha a pasta “Trabalhista” e clique em “Carregar”.');
      $('#dirInput').click();
    }
  } else $('#dirInput').click();
}

// ------------------------------------------------------------------ tipo e modelo
function renderTypes() {
  const sel = $('#typeSelect');
  sel.innerHTML = state.types.map((t) => `<option>${esc(t)}</option>`).join('');
  state.type = state.types.includes(state.type) ? state.type : state.types[0];
  sel.value = state.type;
  renderModels(); renderTopics();
}

function renderModels() {
  const q = norm($('#modelFilter').value);
  const list = state.docs.filter((d) => d.folder === state.type && (!q || norm(d.path).includes(q)));
  $('#modelList').innerHTML = list.map((d) => `
    <li data-id="${esc(d.id)}" class="${state.base && state.base.id === d.id ? 'sel' : ''}">
      <div class="name">${esc(d.name)}</div>
      ${d.sub ? `<div class="muted small">${esc(d.sub)}</div>` : ''}
      <div class="muted small">${d.blocks.filter((b) => b.type === 'topic').length} tópicos</div>
    </li>`).join('') || '<li class="muted">Nenhuma peça.</li>';
}

function chooseBase(doc) {
  if (state.sections.length && !confirm('Trocar a peça-modelo descarta a montagem atual. Continuar?')) return;
  state.base = doc;
  state.sections = doc.blocks.map((b, i) => makeSection(doc, i));
  $('#baseInfo').textContent = `Base: ${doc.name}`;
  $('#fileName').value = `${doc.folder.replace(/^[\d.\s]+/, '')} - NOVA`;
  $('#btnExport').disabled = false;
  renderModels(); renderAssembly();
}

function makeSection(doc, blockIdx) {
  const b = doc.blocks[blockIdx];
  const auto = $('#optAutoJuris').checked;
  return {
    uid: ++uid, docId: doc.id, blockIdx, title: b.title, key: b.key, type: b.type,
    items: b.items.map((it) => ({ include: true, juris: auto && it.juris })),
    addJurisAtEnd: false, open: false,
  };
}

// ------------------------------------------------------------------ catálogo de tópicos
function catalog() {
  const map = new Map();
  for (const d of state.docs) {
    if (!$('#scopeAll').checked && d.folder !== state.type) continue;
    d.blocks.forEach((b, i) => {
      if (b.type !== 'topic' || b.key.startsWith('__') || !b.key) return;
      if (!map.has(b.key)) map.set(b.key, { key: b.key, titles: new Map(), versions: [] });
      const e = map.get(b.key);
      e.titles.set(b.title, (e.titles.get(b.title) || 0) + 1);
      e.versions.push({ docId: d.id, blockIdx: i });
    });
  }
  for (const e of map.values()) e.title = [...e.titles.entries()].sort((a, b) => b[1] - a[1])[0][0];
  return [...map.values()];
}

function renderTopics() {
  const q = norm($('#topicFilter').value);
  let entries = catalog();
  if (q) entries = entries.filter((e) => norm(e.title).includes(q) || e.versions.some((v) => norm(blockText(v)).includes(q)));
  const tm = (e) => (q && !norm(e.title).includes(q) ? 1 : 0);
  entries.sort((a, b) => tm(a) - tm(b) || b.versions.length - a.versions.length || a.title.localeCompare(b.title, 'pt'));
  const inUse = new Set(state.sections.map((s) => s.key));
  let html = entries.slice(0, 400).map((e) => `
    <li data-key="${esc(e.key)}" class="${inUse.has(e.key) ? 'inuse' : ''}">
      <span>${esc(e.title)}</span><span class="count" title="versões no minutário">${e.versions.length}</span>
    </li>`).join('');
  if (q.length >= 4) {
    html += `<li class="divider" data-paras="1"><span>Buscar parágrafos avulsos com “${esc($('#topicFilter').value)}”</span><span class="count">¶</span></li>`;
  }
  $('#topicList').innerHTML = html || '<li class="muted">Nenhum tópico encontrado.</li>';
}

// Busca parágrafos isolados (útil para peças sem títulos, como razões finais e manifestações)
function openParagraphSearch() {
  const raw = $('#topicFilter').value.trim(); const q = norm(raw);
  state.openKey = null;
  $('#versionsPanel').hidden = false;
  $('#versionsTitle').textContent = `Parágrafos com “${raw}”`;
  const seen = new Set(); const hits = [];
  for (const d of state.docs) {
    if (!$('#scopeAll').checked && d.folder !== state.type) continue;
    d.blocks.forEach((b, bi) => b.items.forEach((it, ii) => {
      if (it.kind !== 'p' || it.heading || it.text.trim().length < 40) return;
      const n = norm(it.text); if (!n.includes(q) || seen.has(n)) return;
      seen.add(n); hits.push({ d, bi, ii, it });
    }));
  }
  $('#versions').innerHTML = `<p class="muted small">${hits.length} parágrafo(s) diferente(s)${hits.length > 150 ? ' — mostrando 150; refine a busca' : ''}.</p>` + hits.slice(0, 150).map((h) => `
    <div class="version" data-doc="${esc(h.d.id)}" data-block="${h.bi}" data-item="${h.ii}">
      <div class="v-head"><span class="muted small">${esc(h.d.folder)} › ${esc(h.d.name)} › ${esc(h.d.blocks[h.bi].title)}</span></div>
      <div class="v-body"><p class="${h.it.juris ? 'juris' : ''}">${esc(h.it.text)}</p></div>
      <div class="v-actions"><button class="small primary" data-vact="para">Inserir este parágrafo</button></div>
    </div>`).join('');
}

function addParagraph(docId, blockIdx, itemIdx) {
  const d = state.byId.get(docId); const b = d.blocks[blockIdx];
  const sec = makeSection(d, blockIdx);
  sec.snippet = true;
  sec.title = b.type === 'topic' ? b.title : 'Parágrafo avulso';
  sec.tema = b.type === 'topic' ? b.title : $('#topicFilter').value.trim();
  sec.key = '__P__' + sec.uid;
  sec.items.forEach((x, i) => { x.include = i === itemIdx; });
  // insere logo após o tópico aberto (se houver) ou antes dos pedidos
  const openIdx = state.sections.map((s) => s.open).lastIndexOf(true);
  let at = openIdx >= 0 ? openIdx + 1 : state.sections.findIndex((s) => s.type === 'closing' || /^(PEDIDOS|CONCLUSAO|REQUERIMENTOS)\b/.test(s.key));
  if (at < 0) at = state.sections.length;
  state.sections.splice(at, 0, sec);
  flash(sec.uid);
}

function blockText(v) {
  const b = state.byId.get(v.docId).blocks[v.blockIdx];
  return b.items.map((i) => i.text).join(' ');
}

function openVersions(key) {
  state.openKey = key;
  const e = catalog().find((x) => x.key === key);
  const panel = $('#versionsPanel'); panel.hidden = false;
  if (!e) { $('#versions').innerHTML = '<p class="muted">Nenhuma versão encontrada.</p>'; return; }
  $('#versionsTitle').textContent = e.title;
  const q = norm($('#topicFilter').value);
  // agrupa versões com texto idêntico
  const seen = new Map();
  for (const v of e.versions) {
    const sig = norm(blockText(v)).slice(0, 4000);
    if (!seen.has(sig)) seen.set(sig, { ...v, copies: [] });
    seen.get(sig).copies.push(v);
  }
  let vers = [...seen.values()];
  if (q) vers.sort((a, b) => (norm(blockText(b)).includes(q) ? 1 : 0) - (norm(blockText(a)).includes(q) ? 1 : 0));
  const hasInAssembly = state.sections.some((s) => s.key === key);
  $('#versions').innerHTML = `<p class="muted small">${vers.length} versão(ões) diferente(s) em ${e.versions.length} peça(s).</p>` + vers.map((v, idx) => {
    const d = state.byId.get(v.docId); const b = d.blocks[v.blockIdx];
    const body = b.items.slice(1).map((it) => `<p class="${it.juris ? 'juris' : ''}">${esc(it.text)}</p>`).join('');
    return `<div class="version" data-doc="${esc(v.docId)}" data-block="${v.blockIdx}">
      <div class="v-head"><b>Versão ${idx + 1}</b> <span class="muted small">${esc(d.folder)} › ${esc(d.name)}${v.copies.length > 1 ? ` (+${v.copies.length - 1} cópia(s) iguais)` : ''}</span></div>
      <div class="v-body">${body || '<p class="muted">(só o título)</p>'}</div>
      <div class="v-actions">
        ${hasInAssembly ? '<button class="small primary" data-vact="replace">Usar esta versão (substituir)</button>' : ''}
        <button class="small ${hasInAssembly ? 'ghost' : 'primary'}" data-vact="add">Adicionar à peça</button>
      </div></div>`;
  }).join('');
}

function addSection(docId, blockIdx, mode) {
  const d = state.byId.get(docId);
  const sec = makeSection(d, blockIdx);
  if (mode === 'replace') {
    const i = state.sections.findIndex((s) => s.key === sec.key);
    if (i >= 0) { state.sections[i] = sec; flash(sec.uid); return; }
  }
  // insere antes de "DOS PEDIDOS"/"CONCLUSÃO"/encerramento, se houver
  let at = state.sections.findIndex((s) => s.type === 'closing' || /^(PEDIDOS|CONCLUSAO|REQUERIMENTOS)\b/.test(s.key));
  if (at < 0) at = state.sections.length;
  state.sections.splice(at, 0, sec);
  flash(sec.uid);
}
function flash(id) { renderAssembly(); renderTopics(); const el = document.querySelector(`[data-uid="${id}"]`); if (el) { el.scrollIntoView({ block: 'center', behavior: 'smooth' }); el.classList.add('flash'); setTimeout(() => el.classList.remove('flash'), 1500); } }

// ------------------------------------------------------------------ montagem
function renderAssembly() {
  const box = $('#assembly');
  if (!state.base) return;
  box.innerHTML = '';
  const tpl = $('#tplSection');
  state.sections.forEach((s, idx) => {
    const d = state.byId.get(s.docId); const b = d.blocks[s.blockIdx];
    const node = tpl.content.firstElementChild.cloneNode(true);
    node.dataset.uid = s.uid;
    const foreign = d.id !== state.base.id;
    const nJ = s.items.filter((x, i) => x.include && x.juris).length;
    const nOff = s.snippet ? 0 : s.items.filter((x) => !x.include).length;
    node.querySelector('.sec-title').innerHTML = `<div>${esc(s.title)}</div>
      <div class="muted small">${foreign ? `de: ${esc(d.name)}` : 'peça-modelo'}${nJ ? ` · <span class="tag j">${nJ} julgado(s) → marcador</span>` : ''}${nOff ? ` · <span class="tag">${nOff} parágrafo(s) excluído(s)</span>` : ''}${s.addJurisAtEnd ? ' · <span class="tag j">+ marcador ao final</span>' : ''}</div>`;
    if (foreign) node.classList.add('foreign');
    if (s.type !== 'topic') node.classList.add('fixed');
    const body = node.querySelector('.sec-body');
    if (s.open) {
      body.hidden = false; node.querySelector('.toggle').textContent = '▾';
      body.innerHTML = b.items.map((it, i) => {
        const st = s.items[i];
        if (s.snippet && !st.include) return '';
        const txt = it.text.trim() ? esc(it.text) : '<span class="muted">(parágrafo vazio)</span>';
        return `<div class="para ${st.include ? '' : 'off'} ${st.juris ? 'isjuris' : ''} ${it.kind === 'tbl' ? 'tbl' : ''}" data-i="${i}">
          <label title="Incluir este parágrafo"><input type="checkbox" data-pact="inc" ${st.include ? 'checked' : ''}></label>
          <div class="ptext">${it.kind === 'tbl' ? '<span class="tag">tabela</span> ' : ''}${it.hasImage ? '<span class="tag">imagem</span> ' : ''}${st.juris ? `<span class="tag j">será substituído por ${esc(jurisPlaceholder(s.tema || s.title))}</span><br>` : ''}${highlightPreview(txt)}</div>
          ${it.kind === 'p' ? `<button class="small ghost ${st.juris ? 'on' : ''}" data-pact="juris" title="Marcar/desmarcar como julgado">⚖</button>` : ''}
        </div>`;
      }).join('') + (s.type === 'topic' ? `<label class="check endj"><input type="checkbox" data-sact="endj" ${s.addJurisAtEnd ? 'checked' : ''}> Inserir ${esc(jurisPlaceholder(s.tema || s.title))} ao final deste tópico</label>` : '');
    }
    if (idx === 0) node.querySelector('[data-act="up"]').disabled = true;
    if (idx === state.sections.length - 1) node.querySelector('[data-act="down"]').disabled = true;
    if (s.type !== 'topic' || s.snippet) node.querySelector('[data-act="versions"]').hidden = true;
    box.appendChild(node);
  });
}

function highlightPreview(html) {
  if (!$('#optSensitive').checked) return html;
  let out = html;
  for (const re of SENSITIVE_PATTERNS) out = out.replace(re, (m) => `<mark>${m}</mark>`);
  return out;
}

// ------------------------------------------------------------------ substituições
function renderRepl() {
  $('#replacements').innerHTML = state.replacements.map((r, i) => `
    <div class="repl" data-i="${i}">
      <input data-f="from" placeholder="Texto no modelo" value="${esc(r.from)}">
      <span>→</span>
      <input data-f="to" placeholder="Texto no novo caso" value="${esc(r.to)}">
      <button class="small ghost danger" data-ract="del">✕</button>
    </div>`).join('');
}

function suggestRepl() {
  if (!state.base) return;
  const found = new Map();
  for (const s of state.sections) {
    const b = state.byId.get(s.docId).blocks[s.blockIdx];
    b.items.forEach((it, i) => {
      if (!s.items[i].include || s.items[i].juris) return;
      for (const re of SENSITIVE_PATTERNS.slice(0, 5)) for (const m of it.text.matchAll(re)) found.set(m[0], true);
    });
  }
  const existing = new Set(state.replacements.map((r) => r.from));
  const add = [...found.keys()].filter((k) => !existing.has(k));
  if (!add.length) { alert('Nenhum CPF, CNPJ, RG, CEP ou nº de processo encontrado nos trechos selecionados.'); return; }
  state.replacements = state.replacements.filter((r) => r.from || r.to).concat(add.map((from) => ({ from, to: '' })));
  renderRepl();
}

// ------------------------------------------------------------------ exportação
async function exportDocx() {
  const msg = $('#exportMsg');
  msg.textContent = 'Gerando…';
  try {
    const plan = state.sections.map((s) => {
      const d = state.byId.get(s.docId); const b = d.blocks[s.blockIdx];
      return {
        title: s.tema || s.title,
        foreign: d.id !== state.base.id,
        addJurisAtEnd: s.addJurisAtEnd,
        items: b.items.map((it, i) => ({ xml: it.xml, include: s.items[i].include, juris: s.items[i].juris })),
      };
    });
    const blob = await buildDocx(state.base.file, plan, {
      highlightSensitive: $('#optSensitive').checked,
      highlightReplacements: $('#optReplHL').checked,
      keepBaseImages: $('#optBaseImages').checked,
      replacements: state.replacements.filter((r) => r.from.trim()),
      imagePlaceholder: '[IMAGEM DA PEÇA DE ORIGEM — INSERIR A PROVA DESTE CASO]',
    });
    const name = ($('#fileName').value.trim() || 'peca') .replace(/[\\/:*?"<>|]/g, '-') + '.docx';
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob); a.download = name; a.click();
    setTimeout(() => URL.revokeObjectURL(a.href), 5000);
    msg.textContent = `Arquivo “${name}” gerado. Revise os trechos em amarelo antes de protocolar.`;
  } catch (e) {
    console.error(e); msg.textContent = 'Erro ao gerar: ' + e.message;
  }
}

// ------------------------------------------------------------------ helpers
function esc(s) { return String(s).replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c])); }
function norm(s) { return stripAccents(String(s)).toLowerCase(); }

// ------------------------------------------------------------------ eventos
$('#btnPick').onclick = pickFolder;
$('#dirInput').onchange = (e) => { const fs = Array.from(e.target.files); if (fs.length) loadFiles(fs, fs[0].webkitRelativePath.split('/')[0]); };
$('#btnReopen').onclick = async () => {
  try {
    const h = await kv('dir');
    if (!h) return pickFolder();
    if ((await h.requestPermission({ mode: 'read' })) !== 'granted') return;
    await loadFromHandle(h);
  } catch (e) { console.error(e); alert('Não foi possível reabrir a pasta (' + e.message + '). Escolha a pasta novamente.'); pickFolder(); }
};
if (window.showDirectoryPicker) kv('dir').then((h) => { if (h) { $('#btnReopen').hidden = false; $('#btnReopen').textContent = `Reabrir “${h.name}”`; } }).catch(() => {});

$('#typeSelect').onchange = (e) => { state.type = e.target.value; renderModels(); renderTopics(); };
$('#modelFilter').oninput = renderModels;
$('#modelList').onclick = (e) => { const li = e.target.closest('li[data-id]'); if (li) chooseBase(state.byId.get(li.dataset.id)); };
$('#topicFilter').oninput = renderTopics;
$('#scopeAll').onchange = () => { renderTopics(); if (state.openKey) openVersions(state.openKey); };
$('#topicList').onclick = (e) => { if (e.target.closest('li[data-paras]')) return openParagraphSearch(); const li = e.target.closest('li[data-key]'); if (li) openVersions(li.dataset.key); };
$('#closeVersions').onclick = () => { $('#versionsPanel').hidden = true; state.openKey = null; };
$('#versions').onclick = (e) => {
  const btn = e.target.closest('[data-vact]'); if (!btn) return;
  if (!state.base) { alert('Escolha primeiro a peça-modelo.'); return; }
  const v = btn.closest('.version');
  if (btn.dataset.vact === 'para') { addParagraph(v.dataset.doc, Number(v.dataset.block), Number(v.dataset.item)); btn.textContent = 'Inserido ✓'; return; }
  addSection(v.dataset.doc, Number(v.dataset.block), btn.dataset.vact);
  openVersions(state.openKey);
};

$('#assembly').onclick = (e) => {
  const secEl = e.target.closest('.section'); if (!secEl) return;
  const idx = state.sections.findIndex((s) => s.uid === Number(secEl.dataset.uid));
  const s = state.sections[idx];
  const act = e.target.closest('[data-act]')?.dataset.act;
  if (e.target.closest('.toggle') || (e.target.closest('.sec-title'))) { s.open = !s.open; renderAssembly(); return; }
  if (act === 'up' && idx > 0) { [state.sections[idx - 1], state.sections[idx]] = [state.sections[idx], state.sections[idx - 1]]; renderAssembly(); }
  if (act === 'down' && idx < state.sections.length - 1) { [state.sections[idx + 1], state.sections[idx]] = [state.sections[idx], state.sections[idx + 1]]; renderAssembly(); }
  if (act === 'remove') { state.sections.splice(idx, 1); renderAssembly(); renderTopics(); }
  if (act === 'versions') { $('#scopeAll').checked = $('#scopeAll').checked; openVersions(s.key); }
  const pact = e.target.closest('[data-pact]')?.dataset.pact;
  if (pact) {
    const i = Number(e.target.closest('.para').dataset.i);
    if (pact === 'inc') s.items[i].include = e.target.checked;
    if (pact === 'juris') s.items[i].juris = !s.items[i].juris;
    renderAssembly();
  }
  if (e.target.closest('[data-sact="endj"]')) { s.addJurisAtEnd = e.target.checked; renderAssembly(); }
};

$('#addRepl').onclick = () => { state.replacements.push({ from: '', to: '' }); renderRepl(); };
$('#suggestRepl').onclick = suggestRepl;
$('#replacements').oninput = (e) => { const r = e.target.closest('.repl'); if (r) state.replacements[Number(r.dataset.i)][e.target.dataset.f] = e.target.value; };
$('#replacements').onclick = (e) => { if (e.target.dataset.ract === 'del') { state.replacements.splice(Number(e.target.closest('.repl').dataset.i), 1); if (!state.replacements.length) state.replacements.push({ from: '', to: '' }); renderRepl(); } };
$('#optSensitive').onchange = renderAssembly;
$('#optAutoJuris').onchange = (e) => {
  for (const s of state.sections) { const b = state.byId.get(s.docId).blocks[s.blockIdx]; s.items.forEach((x, i) => { x.juris = e.target.checked && b.items[i].juris; }); }
  renderAssembly();
};
$('#btnExport').onclick = exportDocx;
renderRepl();

window.__minutario = { state, loadFiles, loadFromHandle }; // para testes
