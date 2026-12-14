/* Monta, no navegador, a biblioteca de tópicos a partir das peças .docx do minutário.
   Nada sai do computador nesta etapa. Requer JSZip (global). */
(function () {
  const WNS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const IGNORE = ['claude outputs'];
  const strip = s => String(s).normalize('NFD').replace(/[̀-ͯ]/g, '');
  const norm = s => String(s || '').replace(/\s+/g, ' ').trim();

  function textOf(el) {
    const out = [];
    (function walk(n) {
      for (const c of n.childNodes) {
        if (c.nodeType !== 1) continue;
        const ln = c.localName;
        if (ln === 't') out.push(c.textContent);
        else if (ln === 'tab' || ln === 'br' || ln === 'cr') out.push(' ');
        else { if (ln === 'p') out.push(' '); if (ln === 'tc') out.push(' | '); walk(c); }
      }
    })(el);
    return norm(out.join('')).replace(/^[\s|]+|[\s|]+$/g, '');
  }
  const EXCL = /^(["“”'‘(§]|art\.?\s|artigo\s|inciso|par[aá]grafo|al[ií]nea|[a-z]\s*\)|[ivxl]+\s*[-–]\s)/i;
  function isHeading(t) {
    t = norm(t);
    if (t.length < 3 || t.length > 170 || EXCL.test(t)) return false;
    if (/R\$|\.{4,}|_{4,}/.test(t) || /[;:]$/.test(t)) return false;
    const letters = [...t].filter(c => c.toLowerCase() !== c.toUpperCase());
    if (letters.length < 3) return false;
    return letters.filter(c => c === c.toUpperCase()).length / letters.length >= 0.9;
  }
  function keyOf(title) {
    let s = strip(title).toUpperCase();
    s = s.replace(/^\s*((\d+(\.\d+)*|[IVXL]+|[A-Z])\s*[.)\-–—]+\s*)+/, '');
    s = s.replace(/[^A-Z0-9%]+/g, ' ').trim().replace(/^(DOS|DAS|DO|DA|DE|NO|NA|NOS|NAS)\s+/, '');
    return s.replace(/\s+/g, ' ').trim();
  }
  const FIRST = /^((\d+(\.\d+)*|[IVXL]+)\s*[.)\-–—]|D[AO]S?\s|N[AO]S?\s|PRELIMINAR|MERITO|SINTESE|SINOPSE|RESUMO|BREVE|TEMPESTIVIDADE|CABIMENTO|PRESSUPOSTO|EXPOSI|FATOS|RAZOES|CONSIDERA|QUESITOS|PEDIDOS|CONCLUS|IMPUGNA|ESCLARECIMENTO|MANIFESTA)/;
  const CLOSING = /^(termos em que|nestes termos|nesses termos|neste termos|pede (e espera )?deferimento|p\. ?deferimento)/i;
  const JURIS_STRONG = /(\bRelator[a]?\b|\bRel\.\s|\bDEJT\b|\bDJe?\b\s|Data de Publica[çc][ãa]o|Data de Julgamento|[ÓO]rg[ãa]o Julgador|\bjulgado em\b|\bpublicado em\b)/i;
  const EMENTA = /^["“'‘]?\s*(\(\.\.\.\)\s*)?([A-Z]\)\s*|[IVX]+\s*[-–]\s*)?[A-ZÀ-ÖØ-Ý0-9ºª°\s\-–—,/()"“”']{12,}\.\s/;
  function isQuote(t, ind) {
    t = norm(t);
    if (ind >= 1100) return true;
    if (/^["“]/.test(t)) return true;
    if (EMENTA.test(t) && !/^["“'‘]?\s*(\(\.\.\.\)\s*)?(art|§)/i.test(t)) return true;
    return t.length > 60 && JURIS_STRONG.test(t);
  }
  function isJuris(t, ind) {
    t = norm(t);
    if (/^\(?\s*(TRT|TST|STF|STJ|RR|AIRR|ROT?|Ag)\b[^)]{0,40}(Processo|Relator|n[ºo°]|-)/.test(t)) return true;
    if (/^["“'‘]?\s*(\(\.\.\.\)\s*)?(art|§|lei\b|s[úu]mula|SUM-|OJ\b|OJ-|orienta[çc][ãa]o|precedente normativo|tema\s*\d)/i.test(t)) return false;
    if (!isQuote(t, ind)) return false;
    return (t.length > 60 && JURIS_STRONG.test(t)) || EMENTA.test(t);
  }
  const FATOS = /^(CONTRATO|CONTRATO DE TRABALHO|JORNADA|JORNADA DE TRABALHO|COMPETENCIA|SINTESE|SINOPSE|BREVE|RESUMO|FATOS|RELATO|EXPOSICAO|ADMISSAO|DA ADMISSAO)/;
  const PEDIDOS = /^(PEDIDOS|REQUERIMENTOS|CONCLUSAO|DOS PEDIDOS)/;
  const mask = t => t.replace(/\b\d{3}\.\d{3}\.\d{3}-\d{2}\b/g, '[CPF]').replace(/\b\d{1,2}\.\d{3}\.\d{3}-[\dxX]\b/g, '[RG]');
  function P(it) {
    if (it.tbl) return { t: mask(it.t), q: false, tb: true };
    const d = { t: mask(it.t), q: isQuote(it.t, it.ind) };
    if (isJuris(it.t, it.ind)) d.j = true;
    return d;
  }

  async function parse(file) {
    const zip = await JSZip.loadAsync(file);
    const xml = await zip.file('word/document.xml').async('string');
    const doc = new DOMParser().parseFromString(xml, 'application/xml');
    const body = doc.getElementsByTagNameNS(WNS, 'body')[0];
    const items = [];
    for (const el of body.children) {
      if (el.localName === 'sectPr') continue;
      const t = textOf(el); if (!t) continue;
      let ind = 0;
      if (el.localName === 'p') {
        const pPr = [...el.children].find(c => c.localName === 'pPr');
        const i = pPr && [...pPr.children].find(c => c.localName === 'ind');
        if (i) for (const a of ['left', 'start']) { const v = i.getAttributeNS(WNS, a); if (v && /^-?\d+$/.test(v)) ind = +v; }
      }
      items.push({ t, h: el.localName === 'p' && isHeading(t), tbl: el.localName === 'tbl', ind });
    }
    let close = items.length;
    for (let j = items.length - 1; j >= 0; j--) if (CLOSING.test(items[j].t)) { close = j; while (close > 0 && CLOSING.test(items[close - 1].t)) close--; break; }
    let i = 0; const intro = [];
    while (i < close) { if (items[i].h && FIRST.test(strip(items[i].t).toUpperCase())) break; intro.push(items[i]); i++; }
    const blocks = []; let cur = null;
    for (let k = i; k < close; k++) {
      const it = items[k];
      if (it.h) { cur = { h: norm(it.t), ps: [], pos: k / Math.max(1, close) }; blocks.push(cur); }
      else if (cur) cur.ps.push(it);
    }
    return { intro, blocks, closing: items.slice(close), zip };
  }

  // docx vazio com cabeçalho/rodapé do escritório (header_gf/footer_gf)
  async function timbrado(zin) {
    const names = Object.keys(zin.files).filter(n => !zin.files[n].dir);
    const drop = new Set(names.filter(n => (n.startsWith('word/media/') && !n.includes('gf_logo')) || /^word\/(header|footer)\d+\.xml$/.test(n) || /^word\/_rels\/(header|footer)\d+\.xml\.rels$/.test(n) || n.startsWith('word/comments') || n.startsWith('customXml/')));
    const keep = new Set(names.filter(n => !drop.has(n)));
    let doc = await zin.file('word/document.xml').async('string');
    const b = doc.indexOf('<w:body>') + 8;
    const sect = doc.match(/<w:sectPr[ >][\s\S]*?<\/w:sectPr>\s*<\/w:body>/)[0];
    doc = doc.slice(0, b) + '<w:p/>' + sect + doc.slice(doc.indexOf('</w:body>') + 9);
    let rels = await zin.file('word/_rels/document.xml.rels').async('string');
    rels = rels.replace(/<Relationship [^>]*\/>/g, m => {
      if (m.includes('TargetMode="External"')) return '';
      const tg = m.match(/Target="([^"]+)"/)[1];
      return keep.has(tg.startsWith('/') ? tg.slice(1) : ('word/' + tg).replace('word/../', '')) ? m : '';
    });
    let ct = await zin.file('[Content_Types].xml').async('string');
    ct = ct.replace(/<Override PartName="\/([^"]+)"[^>]*\/>/g, (m, p) => keep.has(p) ? m : '');
    const out = new JSZip();
    for (const n of keep) {
      if (n === 'word/document.xml') out.file(n, doc);
      else if (n === 'word/_rels/document.xml.rels') out.file(n, rels);
      else if (n === '[Content_Types].xml') out.file(n, ct);
      else out.file(n, await zin.file(n).async('uint8array'));
    }
    return out.generateAsync({ type: 'base64', compression: 'DEFLATE' });
  }

  // files: File[] com .relativePath "Tipo/.../nome.docx"
  async function construir(files, onProgress) {
    files = files.filter(f => {
      const parts = f.relativePath.split('/');
      return parts.length >= 2 && /\.docx$/i.test(f.name) && !f.name.startsWith('~$') && !parts.slice(0, -1).some(d => IGNORE.includes(d.trim().toLowerCase()));
    }).sort((a, b) => b.lastModified - a.lastModified);
    const tipos = {}, teses = new Map(), pedidos = {}, aberturas = {}, fechos = {}, blocosPed = {}, erros = [];
    let timb = null, feitos = 0;
    // leitura em paralelo, processamento na ordem (mais recentes primeiro)
    const parsed = new Array(files.length); let next = 0;
    await Promise.all(Array.from({ length: 6 }, async () => {
      while (next < files.length) {
        const k = next++, f = files[k];
        try { parsed[k] = await parse(f); } catch (e) { parsed[k] = { erro: e.message }; }
        onProgress && onProgress(++feitos, files.length);
      }
    }));
    for (let k = 0; k < files.length; k++) {
      const f = files[k], r = parsed[k];
      const tipo = f.relativePath.split('/')[0], nome = f.name.replace(/\.docx$/i, '');
      if (r.erro) { erros.push(`${f.relativePath}: ${r.erro}`); continue; }
      if (!timb && r.zip.file('word/header_gf.xml')) { try { timb = await timbrado(r.zip); } catch (e) { /* tenta a próxima */ } }
      const data = new Date(f.lastModified).toISOString().slice(0, 10);
      tipos[tipo] = (tipos[tipo] || 0) + 1;
      (aberturas[tipo] ||= []); (fechos[tipo] ||= []); (blocosPed[tipo] ||= []); (pedidos[tipo] ||= new Map());
      if (r.intro.length && aberturas[tipo].length < 3) aberturas[tipo].push({ arq: nome, data, ps: r.intro.map(P) });
      if (r.closing.length && fechos[tipo].length < 2) fechos[tipo].push({ arq: nome, ps: r.closing.map(P) });
      let merito = false;
      for (const b of r.blocks) {
        const key = keyOf(b.h); if (!key) continue;
        if (key.startsWith('MERITO')) { merito = true; continue; }
        if (PEDIDOS.test(key)) {
          if (blocosPed[tipo].length < 2 && b.ps.length >= 4) blocosPed[tipo].push({ arq: nome, h: b.h, ps: b.ps.slice(0, 80).map(P) });
          for (const x of b.ps) { const t = norm(x.t); if (t.length > 8 && t.length < 400 && !x.tbl) { const l = mask(t.replace(/^[a-zA-Z]{1,2}\)\s*/, '')); pedidos[tipo].set(l, (pedidos[tipo].get(l) || 0) + 1); } }
          continue;
        }
        if (!b.ps.length) continue;
        const tk = tipo + '|' + key;
        let e = teses.get(tk);
        if (!e) teses.set(tk, e = { tipo, key, titles: new Map(), n: 0, pos: [], pre: 0, vars: [], sigs: new Set() });
        e.titles.set(b.h, (e.titles.get(b.h) || 0) + 1); e.n++; e.pos.push(b.pos); if (!merito) e.pre++;
        const sig = strip(b.ps.map(x => x.t).join(' ')).toLowerCase().slice(0, 3000);
        if (!e.sigs.has(sig) && e.vars.length < 2) { e.sigs.add(sig); e.vars.push({ arq: nome, data, ps: b.ps.slice(0, 60).map(P) }); }
      }
    }
    const lista = [...teses.values()].sort((a, b) => a.tipo.localeCompare(b.tipo, 'pt') || b.n - a.n).map((e, i) => ({
      id: 't' + String(i).padStart(4, '0'), tipo: e.tipo, h: [...e.titles.entries()].sort((a, b) => b[1] - a[1])[0][0], n: e.n,
      fatos: FATOS.test(e.key), pos: Math.round(1000 * e.pos.reduce((a, b) => a + b, 0) / e.pos.length) / 1000, pre: e.pre * 2 > e.n, vars: e.vars
    }));
    return {
      gerado: new Date().toISOString().slice(0, 10),
      tipos: Object.entries(tipos).sort((a, b) => a[0].localeCompare(b[0], 'pt', { numeric: true })).map(([nome, ndocs]) => ({ nome, ndocs })),
      teses: lista,
      pedidos: Object.fromEntries(Object.entries(pedidos).map(([t, m]) => [t, [...m.entries()].sort((a, b) => b[1] - a[1]).slice(0, 400).map(x => x[0])])),
      aberturas, fechos, blocos_pedidos: blocosPed, timbrado: timb, erros
    };
  }
  window.GFBiblioteca = { construir };
})();
