// Leitura, segmentação e montagem de arquivos .docx — tudo no navegador.
// Nenhum texto é gerado aqui: os parágrafos são copiados literalmente das peças do minutário.
// O único texto inserido pelo sistema é o marcador de jurisprudência e as substituições digitadas pelo usuário.

/* global JSZip */
export const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const XML_NS = 'http://www.w3.org/XML/1998/namespace';

const parser = new DOMParser();
const serializer = new XMLSerializer();

// ---------- utilidades de texto ----------
export function stripAccents(s) {
  return s.normalize('NFD').replace(/[̀-ͯ]/g, '');
}

export function textOf(el) {
  let out = '';
  const walk = (n) => {
    if (n.nodeType !== 1) return;
    if (n.namespaceURI === W) {
      if (n.localName === 't') { out += n.textContent; return; }
      if (n.localName === 'tab') { out += '\t'; return; }
      if (n.localName === 'br' || n.localName === 'cr') { out += ' '; return; }
      if (n.localName === 'delText' || n.localName === 'instrText') return;
      if (n.localName === 'p' && out && n !== el) out += '\n';
      if (n.localName === 'tc' && out && !out.endsWith('\n')) out += ' | ';
    }
    for (const c of n.childNodes) walk(c);
  };
  walk(el);
  return out;
}

const W_HEADING_EXCLUDE_START = /^(["“”'‘(§]|art\.?\s|artigo\s|inciso|par[aá]grafo|al[ií]nea|[a-z]\s*\)|[ivxl]+\s*[-–]\s)/i;

// Título de tópico: parágrafo curto, predominantemente em CAIXA ALTA, que não é item de pedido nem citação.
export function isHeadingText(text) {
  const t = text.replace(/\s+/g, ' ').trim();
  if (t.length < 3 || t.length > 170) return false;
  if (W_HEADING_EXCLUDE_START.test(t)) return false;
  if (/R\$|\.{4,}|…{2,}|_{4,}/.test(t)) return false;
  if (/[;:]$/.test(t)) return false;
  const letters = t.replace(/[^A-Za-zÀ-ÖØ-öø-ÿ]/g, '');
  if (letters.length < 3) return false;
  let up = 0;
  for (const ch of letters) if (ch === ch.toUpperCase() && ch !== ch.toLowerCase()) up++;
  return up / letters.length >= 0.9;
}

// Chave normalizada de um tópico (para agrupar versões iguais em peças diferentes)
export function topicKey(title) {
  let s = stripAccents(title).toUpperCase();
  s = s.replace(/^\s*((\d+(\.\d+)*|[IVXL]+|[A-Z])\s*[\.\)\-–—]+\s*)+/, '');
  s = s.replace(/[^A-Z0-9%]+/g, ' ').trim();
  s = s.replace(/^(DOS|DAS|DO|DA|DE|NO|NA|NOS|NAS)\s+/, '');
  return s.replace(/\s+/g, ' ').trim();
}

// Seção "real" que encerra o preâmbulo
const FIRST_SECTION_RE = /^((\d+(\.\d+)*|[IVXL]+)\s*[\.\)\-–—]|D[AO]S?\s|N[AO]S?\s|PRELIMINAR|MERITO|SINTESE|SINOPSE|RESUMO|BREVE|TEMPESTIVIDADE|CABIMENTO|PRESSUPOSTO|EXPOSI|FATOS|RAZOES|CONSIDERA|QUESITOS|PEDIDOS|CONCLUS|IMPUGNA|ESCLARECIMENTO|MANIFESTA)/;
const CLOSING_RE = /^(termos em que|nestes termos|nesses termos|neste termos|pede (e espera )?deferimento|p\. ?deferimento)/i;

// ---------- detecção de jurisprudência ----------
const JURIS_STRONG = /(\bRelator[a]?\b|\bRel\.\s|\bDEJT\b|\bDJe?\b\s|Data de Publica[çc][ãa]o|Data de Julgamento|[ÓO]rg[ãa]o Julgador|\bjulgado em\b|\bpublicado em\b|\bTurma\s*[,\-–]\s*(DEJT|julg|publ))/i;
const EMENTA_START = /^["“'‘]?\s*(\(\.\.\.\)\s*)?([A-Z]\)\s*|[IVX]+\s*[-–]\s*)?[A-ZÀ-ÖØ-Ý0-9ºª°\s\-–—,\/()"“”']{12,}\.\s/;
export function looksLikeJurisprudence(text) {
  const t = text.replace(/\s+/g, ' ').trim();
  if (t.length < 60) return JURIS_STRONG.test(t) && /\b(TST|TRT|STF|STJ)\b/.test(t);
  if (EMENTA_START.test(t)) {
    // ementa: frase inicial em caixa alta seguida de ponto (ex.: "RECURSO DE REVISTA. HORAS EXTRAS. ...")
    const firstSentence = t.split('. ')[0];
    if (!/^["“'‘]?\s*(\(\.\.\.\)\s*)?(art|§)/i.test(t) && firstSentence.length >= 10) return true;
  }
  if (JURIS_STRONG.test(t)) return true;
  if (/^["“]/.test(t) && /\b(TST|TRT|STF|STJ)\b/.test(t) && /\b(Turma|Processo|Ac[óo]rd[ãa]o|Recurso)\b/i.test(t)) return true;
  return false;
}

// ---------- leitura de uma peça ----------
export async function parseDocx(file, meta) {
  const zip = await JSZip.loadAsync(file);
  const entry = zip.file('word/document.xml');
  if (!entry) throw new Error('document.xml ausente');
  const xml = await entry.async('string');
  const dom = parser.parseFromString(xml, 'application/xml');
  const body = dom.getElementsByTagNameNS(W, 'body')[0];
  if (!body) throw new Error('corpo do documento não encontrado');

  const items = [];
  for (const el of Array.from(body.children)) {
    if (el.namespaceURI === W && el.localName === 'sectPr') continue;
    const kind = el.namespaceURI === W && el.localName === 'p' ? 'p'
      : el.namespaceURI === W && el.localName === 'tbl' ? 'tbl' : 'other';
    const text = textOf(el);
    const hasImage = el.getElementsByTagNameNS(W, 'drawing').length > 0 || el.getElementsByTagNameNS(W, 'pict').length > 0;
    items.push({
      kind,
      xml: serializer.serializeToString(el),
      text,
      hasImage,
      heading: kind === 'p' && isHeadingText(text),
      juris: kind === 'p' && looksLikeJurisprudence(text),
    });
  }
  return { ...meta, blocks: segment(items) };
}

// Divide a peça em blocos: preâmbulo, tópicos (um por título) e encerramento/assinatura.
export function segment(items) {
  const blocks = [];
  // encerramento: do último "Termos em que" (ou equivalente) até o fim
  let closeAt = items.length;
  for (let j = items.length - 1; j >= 0; j--) {
    if (CLOSING_RE.test(items[j].text.trim())) { closeAt = j; break; }
  }
  let i = 0;
  // preâmbulo: até o primeiro título que efetivamente abre uma seção
  const intro = [];
  while (i < closeAt) {
    const it = items[i];
    if (it.heading && FIRST_SECTION_RE.test(topicKeyRaw(it.text))) break;
    intro.push(it); i++;
  }
  if (intro.length) blocks.push({ type: 'intro', title: 'Preâmbulo (endereçamento, qualificação e abertura)', key: '__INTRO__', items: intro });

  let cur = null;
  for (; i < closeAt; i++) {
    const it = items[i];
    if (it.heading) {
      cur = { type: 'topic', title: it.text.replace(/\s+/g, ' ').trim(), items: [it] };
      cur.key = topicKey(cur.title);
      blocks.push(cur);
    } else if (cur) cur.items.push(it);
    else {
      cur = { type: 'topic', title: '(texto sem título)', key: '__SEM_TITULO__', items: [it] };
      blocks.push(cur);
    }
  }
  if (closeAt < items.length) blocks.push({ type: 'closing', title: 'Encerramento e assinatura', key: '__CLOSING__', items: items.slice(closeAt) });
  return blocks;
}
function topicKeyRaw(t) { return stripAccents(t).toUpperCase().replace(/\s+/g, ' ').trim(); }

// ---------- montagem do .docx final ----------
const RPR_AFTER_HIGHLIGHT = new Set(['u', 'effect', 'bdr', 'shd', 'fitText', 'vertAlign', 'rtl', 'cs', 'em', 'lang', 'eastAsianLayout', 'specVanish', 'oMath']);

function wEl(doc, name) { return doc.createElementNS(W, 'w:' + name); }

function wChildren(el, name) {
  return Array.from(el.childNodes).filter((n) => n.nodeType === 1 && n.namespaceURI === W && (!name || n.localName === name));
}

function setHighlight(doc, run, color) {
  let rPr = wChildren(run, 'rPr')[0];
  if (!rPr) { rPr = wEl(doc, 'rPr'); run.insertBefore(rPr, run.firstChild); }
  for (const h of wChildren(rPr, 'highlight')) rPr.removeChild(h);
  const h = wEl(doc, 'highlight');
  h.setAttributeNS(W, 'w:val', color);
  const after = wChildren(rPr).find((c) => RPR_AFTER_HIGHLIGHT.has(c.localName));
  rPr.insertBefore(h, after || null);
}

// Remove do parágrafo copiado tudo o que depende de partes do arquivo de origem
// (imagens, comentários, notas, hiperlinks, numeração e quebras de seção).
function sanitizeForeign(doc, el, opts) {
  const all = (name) => Array.from(el.getElementsByTagNameNS(W, name));
  // imagens e objetos -> marcador
  const imgRuns = new Set();
  for (const name of ['drawing', 'pict', 'object']) for (const d of all(name)) {
    let r = d; while (r && !(r.namespaceURI === W && r.localName === 'r')) r = r.parentNode;
    if (r) imgRuns.add(r); else d.parentNode && d.parentNode.removeChild(d);
  }
  for (const r of imgRuns) {
    const nr = wEl(doc, 'r');
    const rPr = wEl(doc, 'rPr'); rPr.appendChild(wEl(doc, 'b')); nr.appendChild(rPr);
    const t = wEl(doc, 't'); t.setAttributeNS(XML_NS, 'xml:space', 'preserve');
    t.textContent = opts.imagePlaceholder; nr.appendChild(t);
    setHighlight(doc, nr, 'yellow');
    r.parentNode.replaceChild(nr, r);
  }
  // AlternateContent remanescente
  for (const ac of Array.from(el.getElementsByTagNameNS('http://schemas.openxmlformats.org/markup-compatibility/2006', 'AlternateContent'))) ac.parentNode && ac.parentNode.removeChild(ac);
  for (const name of ['commentRangeStart', 'commentRangeEnd', 'bookmarkStart', 'bookmarkEnd', 'proofErr', 'permStart', 'permEnd']) for (const n of all(name)) n.parentNode.removeChild(n);
  for (const name of ['commentReference', 'footnoteReference', 'endnoteReference']) for (const n of all(name)) {
    const r = n.parentNode; if (r && r.localName === 'r' && r.parentNode) r.parentNode.removeChild(r); else n.parentNode.removeChild(n);
  }
  for (const h of all('hyperlink')) { while (h.firstChild) h.parentNode.insertBefore(h.firstChild, h); h.parentNode.removeChild(h); }
  for (const name of ['numPr', 'sectPr']) for (const n of all(name)) n.parentNode.removeChild(n);
  // qualquer referência a relacionamentos restante
  const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  for (const n of Array.from(el.getElementsByTagName('*'))) {
    if (Array.from(n.attributes).some((a) => a.namespaceURI === R) && n.parentNode) n.parentNode.removeChild(n);
  }
}

// Para trechos do próprio modelo-base: só remove marcas que podem ficar órfãs ao excluir tópicos
function lightSanitize(el) {
  const all = (name) => Array.from(el.getElementsByTagNameNS(W, name));
  for (const name of ['commentRangeStart', 'commentRangeEnd', 'bookmarkStart', 'bookmarkEnd', 'proofErr']) for (const n of all(name)) n.parentNode.removeChild(n);
  for (const n of all('commentReference')) { const r = n.parentNode; if (r && r.localName === 'r' && r.parentNode) r.parentNode.removeChild(r); }
}

// Garante que cada run tenha um único conteúdo (facilita substituir/destacar trechos)
function normalizeRuns(doc, p) {
  for (const r of Array.from(p.getElementsByTagNameNS(W, 'r'))) {
    const rPr = wChildren(r, 'rPr')[0];
    const content = wChildren(r).filter((c) => c.localName !== 'rPr');
    if (content.length <= 1) continue;
    for (const c of content) {
      const nr = wEl(doc, 'r');
      if (rPr) nr.appendChild(rPr.cloneNode(true));
      nr.appendChild(c);
      r.parentNode.insertBefore(nr, r);
    }
    r.parentNode.removeChild(r);
  }
}

function textRuns(p) {
  const out = []; let pos = 0;
  for (const r of Array.from(p.getElementsByTagNameNS(W, 'r'))) {
    const t = wChildren(r, 't')[0];
    if (!t) continue;
    const s = t.textContent;
    out.push({ r, t, start: pos, end: pos + s.length });
    pos += s.length;
  }
  return out;
}

function setT(t, s) { t.textContent = s; t.setAttributeNS(XML_NS, 'xml:space', 'preserve'); }

function escapeRe(s) { return s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'); }

export function replaceInParagraph(doc, p, pairs) {
  for (const { from, to } of pairs) {
    if (!from) continue;
    const re = new RegExp(escapeRe(from), 'gi');
    let runs = textRuns(p);
    const full = runs.map((x) => x.t.textContent).join('');
    const matches = [...full.matchAll(re)].map((m) => [m.index, m.index + m[0].length]);
    for (let k = matches.length - 1; k >= 0; k--) {
      const [s, e] = matches[k];
      runs = textRuns(p);
      const hit = runs.filter((x) => x.end > s && x.start < e);
      if (!hit.length) continue;
      hit.forEach((x, idx) => {
        const txt = x.t.textContent;
        const a = Math.max(0, s - x.start), b = Math.min(txt.length, e - x.start);
        if (idx === 0) setT(x.t, txt.slice(0, a) + to + (hit.length === 1 ? txt.slice(b) : ''));
        else if (idx === hit.length - 1) setT(x.t, txt.slice(b));
        else setT(x.t, '');
      });
    }
  }
}

function splitRunAt(doc, p, offset) {
  for (const x of textRuns(p)) {
    if (offset > x.start && offset < x.end) {
      const s = x.t.textContent, k = offset - x.start;
      const clone = x.r.cloneNode(true);
      setT(x.t, s.slice(0, k));
      setT(wChildren(clone, 't')[0], s.slice(k));
      x.r.parentNode.insertBefore(clone, x.r.nextSibling);
      return;
    }
  }
}

export function highlightInParagraph(doc, p, regexes, color = 'yellow') {
  const full = textRuns(p).map((x) => x.t.textContent).join('');
  const ranges = [];
  for (const re of regexes) for (const m of full.matchAll(re)) if (m[0].length) ranges.push([m.index, m.index + m[0].length]);
  if (!ranges.length) return;
  for (const [s, e] of ranges) { splitRunAt(doc, p, s); splitRunAt(doc, p, e); }
  for (const x of textRuns(p)) if (ranges.some(([s, e]) => x.start >= s && x.end <= e && x.end > x.start)) setHighlight(doc, x.r, color);
}

export const SENSITIVE_PATTERNS = [
  /\b\d{3}\.\d{3}\.\d{3}-\d{2}\b/g,                    // CPF
  /\b\d{2}\.?\d{3}\.?\d{3}\/\d{4}-?\d{2}\b/g,            // CNPJ
  /\b\d{7}-\d{2}\.\d{4}\.\d\.\d{2}\.\d{4}\b/g,           // nº de processo (CNJ)
  /\b\d{1,2}\.\d{3}\.\d{3}-[\dxX]\b/g,                   // RG
  /\b\d{5}-\d{3}\b/g,                                    // CEP
  /R\$\s?\d{1,3}(\.\d{3})*(,\d{2})?/g,                   // valores
  /\b\d{2}\/\d{2}\/\d{2,4}\b/g,                          // datas
];

function makePlaceholderP(doc, text, pPrSource) {
  const p = wEl(doc, 'p');
  if (pPrSource) {
    const pPr = wChildren(pPrSource, 'pPr')[0];
    if (pPr) {
      const c = pPr.cloneNode(true);
      for (const n of wChildren(c).filter((x) => ['numPr', 'sectPr', 'rPr', 'pStyle'].includes(x.localName))) c.removeChild(n);
      p.appendChild(c);
    }
  }
  const r = wEl(doc, 'r');
  const rPr = wEl(doc, 'rPr'); rPr.appendChild(wEl(doc, 'b')); r.appendChild(rPr);
  const t = wEl(doc, 't'); setT(t, text); r.appendChild(t);
  p.appendChild(r);
  setHighlight(doc, r, 'yellow');
  return p;
}

export function jurisPlaceholder(title) {
  const tema = title.replace(/\s+/g, ' ').trim().replace(/^(\d+(\.\d+)*|[IVXL]+)\s*[\.\)\-–—]+\s*/, '');
  return `(JUNTAR JURISPRUDÊNCIA SOBRE O TEMA ${tema.toUpperCase()})`;
}

/**
 * Gera o .docx final.
 * baseFile: File/ArrayBuffer da peça usada como modelo-base (estilos, cabeçalho, rodapé, margens).
 * plan: [{ title, foreign:boolean, items:[{xml, include, juris}], addJurisAtEnd }]
 */
export async function buildDocx(baseFile, plan, options) {
  const zip = await JSZip.loadAsync(baseFile);
  const xml = await zip.file('word/document.xml').async('string');
  const dom = parser.parseFromString(xml, 'application/xml');
  const body = dom.getElementsByTagNameNS(W, 'body')[0];
  const sectPr = wChildren(body, 'sectPr').pop();
  while (body.firstChild) body.removeChild(body.firstChild);

  const sensitive = options.highlightSensitive ? SENSITIVE_PATTERNS : [];
  const pairs = (options.replacements || []).filter((x) => x.from && x.from.trim());
  const extraHL = pairs.filter((x) => x.to).map((x) => new RegExp(escapeRe(x.to), 'gi'));

  const finishNode = (node) => {
    const ps = node.namespaceURI === W && node.localName === 'p' ? [node] : Array.from(node.getElementsByTagNameNS(W, 'p'));
    for (const p of ps) {
      normalizeRuns(dom, p);
      if (pairs.length) replaceInParagraph(dom, p, pairs);
      if (sensitive.length) highlightInParagraph(dom, p, sensitive, 'yellow');
      if (options.highlightReplacements && extraHL.length) highlightInParagraph(dom, p, extraHL, 'green');
    }
  };

  for (const sec of plan) {
    let pendingJuris = null; // agrupa parágrafos seguidos de jurisprudência num único marcador
    let lastNode = null;
    const flushJuris = () => {
      if (!pendingJuris) return;
      const ph = makePlaceholderP(dom, jurisPlaceholder(sec.title), pendingJuris);
      body.appendChild(ph); lastNode = ph; pendingJuris = null;
    };
    for (const it of sec.items) {
      if (!it.include) continue;
      const el = dom.importNode(parser.parseFromString(it.xml, 'application/xml').documentElement, true);
      if (it.juris) { if (!pendingJuris) pendingJuris = el; continue; }
      flushJuris();
      if (sec.foreign || !options.keepBaseImages) sanitizeForeign(dom, el, options);
      else lightSanitize(el);
      finishNode(el);
      body.appendChild(el); lastNode = el;
    }
    flushJuris();
    if (sec.addJurisAtEnd) body.appendChild(makePlaceholderP(dom, jurisPlaceholder(sec.title), lastNode));
  }
  if (sectPr) body.appendChild(sectPr);

  zip.file('word/document.xml', serializer.serializeToString(dom));
  return zip.generateAsync({ type: 'blob', mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' });
}
