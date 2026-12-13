// ==UserScript==
// @name         Nagwa Session Builder v2
// @namespace    nagwa
// @version      6.0
// @updateURL    https://raw.githubusercontent.com/moazwahdan/nagwa-session-builder/main/nagwa-session-builder.user.js
// @downloadURL  https://raw.githubusercontent.com/moazwahdan/nagwa-session-builder/main/nagwa-session-builder.user.js
// @description  Builds sessions in the Session Authoring Tool from the Google Sheet (+ new slides from a Google Slides deck, + new sections in QMS). One script, updates itself.
// @match        https://content-tools.nagwa.com/session-authoring-tool/*
// @match        https://qms.nagwa.com/*
// @match        https://docs.google.com/presentation/d/*
// @noframes
// @grant        GM_xmlhttpRequest
// @grant        GM_setValue
// @grant        GM_getValue
// @grant        GM_addValueChangeListener
// @grant        GM_removeValueChangeListener
// @grant        unsafeWindow
// @grant        GM_openInTab
// @connect      docs.google.com
// @connect      google.com
// @connect      *.google.com
// @connect      googleusercontent.com
// @connect      *.googleusercontent.com
// @connect      *.usercontent.google.com
// @connect      qms-api.nagwa.com
// @connect      raw.githubusercontent.com
// @require      https://cdnjs.cloudflare.com/ajax/libs/jszip/3.10.1/jszip.min.js
// @run-at       document-start
// ==/UserScript==
let NSB_BR = null;

/* Two jobs:
 *  - in the Session Authoring Tool tab: answers the main script (window.postMessage): "ping", "pptx" (download + unzip a Google Slides deck with YOUR Google login),
 *    "qms" (forward a job to the open QMS tab and wait for the answer).
 *  - in the QMS tab: remembers the request headers the QMS site itself sends to its API (your login), and runs the jobs the tool tab sends (create a section).
 * Nothing is sent anywhere except Google (the deck you point at) and qms-api.nagwa.com.  */
(function () {
  'use strict';
  const W = unsafeWindow;
  const gmReq = o => new Promise((res, rej) => GM_xmlhttpRequest(Object.assign({ onload: res, onerror: e => rej(new Error('network error ' + (o.url || '') + (e && e.error ? ' (' + String(e.error).slice(0, 160) + ')' : '') + (e && e.finalUrl ? ' -> ' + String(e.finalUrl).replace(/[?].*/, '').slice(0, 120) : ''))), ontimeout: () => rej(new Error('timeout ' + (o.url || ''))), timeout: 120000 }, o)));

  // =================== Google Slides tab (opened by the tool tab, same-origin download with your own login) ===================
  if (location.hostname === 'docs.google.com') {
    const m = /[#&]nsb=([\w.-]+)/.exec(location.hash); if (!m) return;
    const job = m[1], idm = /\/presentation\/d\/([\w-]+)/.exec(location.pathname); if (!idm) return;
    (async () => {
      let out;
      try {
        const r = await fetch('/presentation/d/' + idm[1] + '/export/pptx', { credentials: 'include' });
        const buf = await r.arrayBuffer(), h = new Uint8Array(buf).slice(0, 2);
        if (r.status !== 200 || h[0] !== 0x50 || h[1] !== 0x4b) throw new Error('could not download the deck (HTTP ' + r.status + ') - are you signed in to Google in this browser with access to it?');
        const zip = await JSZip.loadAsync(buf), data = {};
        for (const name of Object.keys(zip.files)) if (name === 'ppt/presentation.xml' || name === 'ppt/_rels/presentation.xml.rels' || /^ppt\/slides\/slide\d+\.xml$/.test(name)) data[name] = await zip.files[name].async('string');
        out = { id: job, ok: true, data };
      } catch (e) { out = { id: job, ok: false, error: 'download tab: ' + e.message }; }
      GM_setValue('nsb:pptxres', out);
      setTimeout(() => window.close(), 300);
    })();
    return;
  }

  // =================== QMS tab ===================
  if (location.hostname === 'qms.nagwa.com') {
    let hdrs = null; // headers of the last request the site sent to its API
    const keep = h => { const o = {}; Object.keys(h).forEach(k => { if (!/^(content-length|host|origin|referer|user-agent|accept-encoding|connection|cookie)$/i.test(k)) o[k] = h[k]; }); return o; };
    try {
      const X = W.XMLHttpRequest.prototype, open = X.open, set = X.setRequestHeader, send = X.send;
      X.open = function (m, u) { this.__nsb = { u: String(u), h: {} }; return open.apply(this, arguments); };
      X.setRequestHeader = function (k, v) { if (this.__nsb) this.__nsb.h[k] = v; return set.apply(this, arguments); };
      X.send = function () { if (this.__nsb && /qms-api\.nagwa\.com/.test(this.__nsb.u) && Object.keys(this.__nsb.h).length) hdrs = keep(this.__nsb.h); return send.apply(this, arguments); };
      const f = W.fetch;
      W.fetch = function (i, o) { try { const u = String((i && i.url) || i); if (/qms-api\.nagwa\.com/.test(u)) { const h = {}; const src = (o && o.headers) || (i && i.headers); if (src) { if (typeof src.forEach === 'function' && !Array.isArray(src)) src.forEach((v, k) => { h[k] = v; }); else Object.assign(h, src); } if (Object.keys(h).length) hdrs = keep(h); } } catch (e) {} return f.apply(this, arguments); };
    } catch (e) {}
    const api = async (method, path, body) => {
      if (!hdrs) throw new Error('the QMS tab has not made an API call yet - open https://qms.nagwa.com/sections and wait for the table to load');
      const r = await gmReq({ method, url: 'https://qms-api.nagwa.com/v1' + path, headers: Object.assign({ 'Content-Type': 'application/json', Accept: 'application/json' }, hdrs), data: body ? JSON.stringify(body) : undefined });
      let j = null; try { j = JSON.parse(r.responseText); } catch (e) {}
      if (r.status < 200 || r.status >= 300) throw new Error('QMS ' + r.status + ' ' + String(r.responseText || '').slice(0, 200));
      return j;
    };
    const pick = (j, ...keys) => { const flat = [j, j && j.data, j && j.section, j && j.data && j.data.section].filter(Boolean); for (const o of flat) for (const k of keys) if (o[k] != null) return o[k]; return null; };
    const run = async job => {
      if (job.type === 'getSection') {
        const j = await api('GET', '/sections/' + encodeURIComponent(job.sectionId));
        return { subjectId: pick(j, 'subject_id', 'subjectId'), termCode: pick(j, 'term_code', 'termCode'), lang: pick(j, 'section_language_iso_code', 'language_iso_code'), title: pick(j, 'section_title', 'title', 'name') };
      }
      if (job.type === 'createSection') {
        const p = job.payload, j = await api('POST', '/sections', { subject_id: p.subjectId, term_code: p.termCode, section_title: p.title, section_is_original: !!p.isOriginal, section_original_section_id: p.originalId || null, section_language_iso_code: p.lang });
        const id = pick(j, 'section_id', 'sectionId', 'id'); if (!id) throw new Error('QMS answered but no section_id was found in: ' + JSON.stringify(j).slice(0, 200));
        return { sectionId: String(id) };
      }
      throw new Error('unknown job ' + job.type);
    };
    const beat = () => GM_setValue('nsb:qms-alive', { t: Date.now(), hasHeaders: !!hdrs });
    setInterval(beat, 2500); beat();
    GM_addValueChangeListener('nsb:job', async (n, o, job) => {
      if (!job || !job.id) return;
      let out; try { out = { id: job.id, ok: true, data: await run(job) }; } catch (e) { out = { id: job.id, ok: false, error: e.message }; }
      GM_setValue('nsb:res', out);
    });
    return;
  }

  // =================== Session Authoring Tool tab ===================
  const files = ['ppt/presentation.xml', 'ppt/_rels/presentation.xml.rels'];
  async function unzipBuf(buf) {
    const zip = await JSZip.loadAsync(buf), out = {};
    for (const name of Object.keys(zip.files)) if (files.includes(name) || /^ppt\/slides\/slide\d+\.xml$/.test(name)) out[name] = await zip.files[name].async('string');
    return out;
  }
  function pptxViaTab(docId) {
    return new Promise((res, rej) => {
      const job = 'p' + Date.now() + Math.random().toString(16).slice(2, 8);
      let tab = null;
      const to = setTimeout(() => { off(); try { tab && tab.close(); } catch (e) {} rej(new Error('the Google Slides tab did not answer in 25s')); }, 25000);
      const lid = GM_addValueChangeListener('nsb:pptxres', (n, o, v) => { if (!v || v.id !== job) return; clearTimeout(to); off(); v.ok ? res(v.data) : rej(new Error(v.error)); });
      const off = () => { try { GM_removeValueChangeListener(lid); } catch (e) {} };
      try { tab = GM_openInTab('https://docs.google.com/presentation/d/' + encodeURIComponent(docId) + '/edit#nsb=' + job, { active: false, insert: true, setParent: true }); } catch (e) { clearTimeout(to); off(); rej(e); }
    });
  }
  async function pptx(docId) {
    try { return await pptxViaTab(docId); } catch (e1) {
      try { return await pptxXhr(docId); } catch (e2) { throw new Error(e1.message + ' | ' + e2.message); }
    }
  }
  async function pptxXhr(docId) {
    const url = 'https://docs.google.com/presentation/d/' + encodeURIComponent(docId) + '/export/pptx';
    const variants = { 'fetch+buf': { fetch: true, responseType: 'arraybuffer' }, 'fetch+blob': { fetch: true, responseType: 'blob' }, 'xhr+buf': { responseType: 'arraybuffer' }, 'xhr+blob': { responseType: 'blob' } };
    const errs = [];
    const one = (name, o) => Promise.race([
      gmReq(Object.assign({ method: 'GET', url, timeout: 15000 }, o)).then(async r => {
        const buf = r.response instanceof Blob ? await r.response.arrayBuffer() : r.response;
        const h = new Uint8Array(buf || new ArrayBuffer(0)).slice(0, 2);
        if (r.status !== 200 || h[0] !== 0x50 || h[1] !== 0x4b) throw new Error('HTTP ' + r.status);
        return buf;
      }),
      new Promise((_, rj) => setTimeout(() => rj(new Error('no answer in 12s')), 12000))
    ]).catch(e => { errs.push(name + ': ' + e.message); throw e; });
    let buf;
    try { buf = await Promise.any(Object.keys(variants).map(k => one(k, variants[k]))); } catch (e) { throw new Error('XHR variants failed [' + errs.join('; ') + ']'); }
    const zip = await JSZip.loadAsync(buf), out = {};
    for (const name of Object.keys(zip.files)) if (files.includes(name) || /^ppt\/slides\/slide\d+\.xml$/.test(name)) out[name] = await zip.files[name].async('string');
    return out;
  }
  let pend = {};
  GM_addValueChangeListener('nsb:res', (n, o, v) => { if (v && pend[v.id]) { pend[v.id](v); delete pend[v.id]; } });
  function qms(job, ms) {
    return new Promise((res, rej) => {
      const alive = GM_getValue('nsb:qms-alive', null);
      if (!alive || Date.now() - alive.t > 9000) return rej(new Error('no QMS tab found - open https://qms.nagwa.com/sections in another tab (signed in) and keep it open'));
      if (!alive.hasHeaders) return rej(new Error('the QMS tab is open but has not loaded data yet - wait for its table to load, then run again'));
      const id = 'j' + Date.now() + Math.random().toString(16).slice(2), to = setTimeout(() => { delete pend[id]; rej(new Error('the QMS tab did not answer in ' + Math.round(ms / 1000) + 's')); }, ms);
      pend[id] = v => { clearTimeout(to); v.ok ? res(v.data) : rej(new Error(v.error)); };
      GM_setValue('nsb:job', Object.assign({ id }, job));
    });
  }
  NSB_BR = async (op, m) => {
    if (op === 'ping') { const a = GM_getValue('nsb:qms-alive', null); return { bridge: 'built-in', qms: !!(a && Date.now() - a.t < 9000), qmsReady: !!(a && Date.now() - a.t < 9000 && a.hasHeaders) }; }
    if (op === 'unzip') return await unzipBuf(m.buf);
    if (op === 'pptx') return await pptx(m.docId);
    if (op === 'qms') return await qms(m.job, m.ms || 60000);
    throw new Error('unknown op ' + op);
  };
})();

// =================== Session Authoring Tool: the builder ===================
if (location.hostname === 'content-tools.nagwa.com') {
  const W = unsafeWindow;
  const startMain = () => {

/* Nagwa Session Builder v2  (Session Authoring Tool)
 * Paste in the console of https://content-tools.nagwa.com/session-authoring-tool/ or install as userscript.
 * Pure parsing helpers are at the top (testable in node); browser automation below.
 */
const NSB_VERSION = '6.0'; // keep in step with @version above (the panel shows it)
var NS_PURE = (() => {
  const norm = s => String(s == null ? '' : s).toLowerCase().replace(/\s+/g, ' ').trim();
  const ID12 = /^\d{12}$/;
  const idsOf = a => (a || []).join('\n').split(/[\s,]+/).filter(v => ID12.test(v));

  function parseTSV(text) {
    const rows = []; let row = [], cell = '', q = false;
    for (let i = 0; i < text.length; i++) {
      const c = text[i];
      if (q) { if (c === '"') { if (text[i + 1] === '"') { cell += '"'; i++; } else q = false; } else cell += c; }
      else if (c === '"' && cell === '') q = true;
      else if (c === '\t') { row.push(cell); cell = ''; }
      else if (c === '\n' || c === '\r') { if (c === '\r' && text[i + 1] === '\n') i++; row.push(cell); rows.push(row); row = []; cell = ''; }
      else cell += c;
    }
    if (cell !== '' || row.length) { row.push(cell); rows.push(row); }
    return rows;
  }
  // gviz JSON -> rows of strings
  const rowsFromGviz = d => d.table.rows.map(r => (r.c || []).map(c => (c == null ? '' : String(c.f != null ? c.f : (c.v == null ? '' : c.v)))));

  function parseSpecLine(line) {
    const m = line.match(/^\s*(\d+)\s*\(?(.*?)\)?\s*>\s*(\d+)\s*$/); if (!m) return null; // \"1(I{*})>1\" and \"1R{*}>1\"
    const out = { x: +m[1], y: +m[3], I: [], R: [], Istar: false, Rstar: false };
    const re = /([IR])\s*([{\[])\s*([\d\s,*]*)\s*[}\]]/gi; let k;
    while ((k = re.exec(m[2]))) {
      const kind = k[1].toUpperCase();
      if (k[3].includes('*')) { out[kind + 'star'] = true; continue; }
      const nums = k[3].split(/[\s,]+/).filter(Boolean).map(Number);
      if (k[2] === '[') { for (let n = nums[0]; n <= (nums[1] ?? nums[0]); n++) out[kind].push(n); }
      else out[kind].push(...nums);
    }
    out.I = [...new Set(out.I)].sort((a, b) => a - b); out.R = [...new Set(out.R)].sort((a, b) => a - b);
    return out;
  }

  /** rows: array of arrays (col 0 = label, col 1.. = values). Returns cfg with .errors / .warnings (nothing is thrown for sheet problems). */
  function buildConfig(rows, lang, bo) {
    bo = bo || {};
    const entries = []; let cur = null;
    for (const r of rows) {
      const label = (r[0] || '').trim();
      const raw = r.slice(1).map(v => String(v).trim()).filter(Boolean);
      if (label) { cur = { label: norm(label), vals: [...raw] }; entries.push(cur); }
      else if (cur) cur.vals.push(...raw);
    }
    const get = prefix => { const e = entries.find(x => x.label.startsWith(norm(prefix))); return e ? e.vals : []; };
    const L = lang === 'AR' ? 'Ar' : 'En';
    const cfg = {
      lang, errors: [], warnings: [],
      type: (get('Session Type')[0] || '').toLowerCase(),
      metasession: idsOf(get(lang + ' Metasession ID'))[0],
      sections: idsOf(get('New ' + L + ' Sections')),
      oldSections: idsOf(get(lang + ' Old Sections ID')),
      oldMeta: idsOf(get('Old ' + lang + ' Metasession')),
      temp: idsOf(get(L + ' Exam Section'))[0] || idsOf(get(L + ' Temp Section'))[0],
      oldCount: (get('Old Sessions #')[0] || '').split(/[\s,]+/).filter(Boolean).length,
      examTitle: (get(lang + ' Session Name')[0] || (lang === 'EN' ? get('Session Name')[0] : '') || '').trim(),
      examDuration: ((get('Exam Duration')[0] || '').match(/\d+/) || [''])[0],
      recap: []
    };
    // session kind (see the question-authoring skill): regular = Regular Session; revision = Regular Revision; final = Final Revision; solving = Solving Questions on Regular/Final Revision
    cfg.deck = ((get('Google Slides')[0] || get('Slides Link')[0] || get('Deck')[0] || '').match(/https?:\/\/\S+|[\w-]{25,}/) || [''])[0];
    cfg.kind = /^\s*solving/.test(cfg.type) ? 'solving' : /final revision/.test(cfg.type) ? 'final' : /revision/.test(cfg.type) ? 'revision' : /regular|session/.test(cfg.type) ? 'regular' : null;
    cfg.kindGuessed = false;
    if (!cfg.kind && !cfg.type) { // no Session Type: understand it from the data in the sheet
      const hasOld = idsOf(get(lang + ' Old Sections ID')).length || idsOf(get('Old ' + lang + ' Metasession')).length, hasNew = idsOf(get('New ' + L + ' Sections')).length || get('New ' + L + ' Section Names').some(Boolean) || !!(get(L + ' Section 1 ID')[0]) || !!cfg.deck, hasExam = idsOf(get(L + ' Exam Section')).length || idsOf(get(L + ' Temp Section')).length;
      cfg.kind = hasOld ? 'final' : (hasExam && !hasNew) ? 'solving' : hasExam ? 'revision' : 'regular'; cfg.kindGuessed = true; cfg.type = cfg.kind;
      cfg.warnings.push('no Session Type in the sheet - understood as: ' + ({ final: 'Final Revision', solving: 'Solving Questions', revision: 'Regular Revision', regular: 'Regular Session' })[cfg.kind]);
    }
    if (!cfg.sections.length) for (let k = 1; k <= 6; k++) { const id = idsOf(get(L + ' Section ' + k + ' ID'))[0]; if (id) cfg.sections.push(id); }
    // names of sections to CREATE in QMS: "New En Section Names" (one per line, same order as the sections) or "En Section k Name"
    cfg.secNames = get('New ' + L + ' Section Names').join('\n').split(/[\n;]+/).map(x => x.trim()).filter(Boolean);
    if (!cfg.secNames.length) { for (let k = 1; k <= 6; k++) cfg.secNames.push((get(L + ' Section ' + k + ' Name')[0] || '').trim()); while (cfg.secNames.length && !cfg.secNames[cfg.secNames.length - 1]) cfg.secNames.pop(); }
    cfg.created = idsOf(get('New ' + L + ' Section ids').concat(get('Created ' + L + ' Section IDs')));   // filled by YOU after a run (the tool prints the ids); never typed by hand
    // per position k: an id typed in "New .. Sections" = existing section; no id = created in QMS from the name (or the deck {section} title)
    const idCell = cfg.sections.slice(), N = Math.max(idCell.length, cfg.secNames.length, bo.placeholders || 0);
    cfg.sections = []; cfg.newIdx = []; cfg.pairs = [];
    for (let k = 0; k < N; k++) { const id = idCell[k], name = cfg.secNames[k]; if (id) { cfg.sections.push(id); if (name) cfg.pairs.push({ k, id, name }); } else { cfg.sections.push('NEW#' + (k + 1)); cfg.newIdx.push(k); } }
    cfg.fromDeck = cfg.newIdx.length > 0;
    const lines = get(lang === 'EN' ? 'English x>y' : 'Arabic x>y').join('\n').split(/\n/).filter(l => l.trim());
    for (const line of lines) {
      const s = parseSpecLine(line);
      if (!s) { cfg.errors.push('cannot read mapping line: ' + line); continue; }
      if (!s.Istar && !s.Rstar && !s.I.length && !s.R.length) { cfg.errors.push('mapping line selects nothing: ' + line); continue; }
      const old = cfg.oldMeta[s.x - 1], section = cfg.sections[s.y - 1];
      if (!old) { cfg.errors.push('line "' + line + '": there is no old metasession #' + s.x + ' (list has ' + cfg.oldMeta.length + ')'); continue; }
      if (!section) { cfg.errors.push('line "' + line + '": there is no new section #' + s.y + ' (list has ' + cfg.sections.length + ')'); continue; }
      cfg.recap.push(Object.assign({ old, section, line }, s));
    }
    const qv = get('Final CSV for ' + L + ' Question');
    cfg.questions = parseQuestions(qv.some(v => /[\n\t,;]/.test(v)) ? qv.join('\n') : (qv.length > 1 ? qv.join('\t') : (qv[0] || '')));
    // validation
    if (!ID12.test(cfg.metasession || '')) cfg.errors.push('missing / invalid ' + lang + ' Metasession ID');
    if (!cfg.kind) cfg.errors.push('Session Type "' + cfg.type + '" is not known - use one of: Regular Session, Regular Revision, Final Revision, Solving Questions on Regular Revision, Solving Questions on Final Revision');
    if (cfg.kind === 'solving') { cfg.recap = []; cfg.oldMeta = []; cfg.oldCount = 0; if (cfg.sections.length && !cfg.sections.some(x => !/^NEW#/.test(x)) && !cfg.newIdx.length) cfg.sections = []; }  // Solving Questions on Final / Regular Revision: new sections (revision) + old sections (temp) + exam section + CSV; no slides are moved from old sessions
    else if (!cfg.sections.length) cfg.errors.push('no new sections');
    // roles allowed by session type: Regular = example / interactive_example + practice homework; revisions = example / interactive_example + exam homework; solving = interactive_example + exam only
    { const okRoles = cfg.kind === 'regular' ? ['example', 'interactive_example', 'practice'] : cfg.kind === 'solving' ? ['interactive_example', 'exam'] : ['example', 'interactive_example', 'exam'];
      const bad = cfg.questions.rows.filter(r => cfg.kind && !okRoles.includes(r.role)); if (bad.length) cfg.warnings.push(bad.length + ' question row(s) have a role that a "' + cfg.type + '" session does not use (' + [...new Set(bad.map(r => r.role))].join(', ') + '); allowed: ' + okRoles.join(', ')); }
    if (cfg.created.length && !cfg.newIdx.length) cfg.errors.push('the "New ' + L + ' Section ids {created by script}" row has ids but there is no section to create (no names without ids) - clear that row');
    if (cfg.created.length && cfg.created.some(c => idCell.includes(c))) cfg.errors.push('an id is in both "New ' + L + ' Sections" and "New ' + L + ' Section ids {created by script}" - the Created row is only for ids the tool printed');
    if (!cfg.temp && cfg.kind !== 'regular') cfg.errors.push('no ' + L + ' Exam Section id');
    if (cfg.kind === 'final' && !cfg.recap.length && !bo.placeholders) cfg.errors.push('no mapping lines for ' + lang);
    { // old sections: a repeated id is added once; an id that is also a new / exam section is not added as a Temp section
      const seen = new Set(), keep = [], rep = [], inNew = [], used = new Set([...cfg.sections, cfg.temp].filter(Boolean));
      cfg.oldSections.forEach(id => { if (used.has(id)) inNew.push(id); else if (seen.has(id)) rep.push(id); else { seen.add(id); keep.push(id); } });
      if (rep.length) cfg.warnings.push('"' + lang + ' Old Sections ID": repeated id(s) used once: ' + [...new Set(rep)].join(', '));
      if (inNew.length) cfg.warnings.push('"' + lang + ' Old Sections ID": id(s) that are also a new / exam section were left out of the Temp sections: ' + [...new Set(inNew)].join(', '));
      cfg.oldSections = keep;
    }
    const all = [...cfg.sections, cfg.temp, ...cfg.oldSections].filter(Boolean);
    const dup = all.filter((v, i) => all.indexOf(v) !== i);
    if (dup.length) cfg.errors.push('duplicate section ids: ' + [...new Set(dup)].join(', '));
    if (cfg.oldCount && cfg.oldCount !== cfg.oldMeta.length) cfg.warnings.push('"Old Sessions #" has ' + cfg.oldCount + ' numbers but ' + cfg.oldMeta.length + ' old ' + lang + ' metasessions');
    const sameOld = cfg.recap.map(m => m.old).filter((v, i, a) => a.indexOf(v) !== i);
    if (sameOld.length) cfg.warnings.push('same old session used by more than one line: ' + [...new Set(sameOld)].join(', '));
    const unused = cfg.kind === 'solving' ? [] : cfg.oldMeta.filter(o => !cfg.recap.some(m => m.old === o));
    if (unused.length) cfg.warnings.push('old metasession(s) never used by a mapping line: ' + unused.join(', '));
    return cfg;
  }
  const ROLES = { 'example': 'example', 'interactive example': 'interactive_example', 'interactive_example': 'interactive_example', 'practice': 'practice', 'exam': 'exam' };
  /** CSV text -> { rows:[{id,role,section,after}], problems:[] }. Columns: question id, role, section id, (after slide "Item n" - not imported, only used for arranging) */
  function parseQuestions(text) {
    const out = { rows: [], problems: [] };
    const lines = String(text || '').split(/\r?\n/).map(l => l.trim()).filter(Boolean);
    lines.forEach((line, i) => {
      const c = line.split(/\t|,|;|\s{2,}|(?<=\d)\s+(?=[a-z_]+\s)|(?<=[a-z])\s+(?=\d{12})|(?<=\d{12})\s+(?=\d)/).map(x => x.trim().replace(/^"|"$/g, '').trim());
      if (i === 0 && !/\d/.test(c[0] || '')) return; // header row
      const [id, roleRaw, sec, after] = c; const n = out.rows.length + out.problems.length + 1;
      const role = ROLES[norm(roleRaw)];
      if (!id) { out.problems.push('line ' + (i + 1) + ': missing question id'); return; }
      if (!role) { out.problems.push('line ' + (i + 1) + ': unknown role "' + (roleRaw || '') + '"'); return; }
      if (!ID12.test(sec || '')) { out.problems.push('line ' + (i + 1) + ': section must be a 12-digit id (got "' + (sec || '') + '")'); return; }
      out.rows.push({ id, role, section: sec, after: ((String(after || '').match(/\d+/) || [''])[0]) }); // "3", "Item 3", "after slide 3" all -> "3"
    });
    return out;
  }
  const fmtSpec = m => 'I' + (m.Istar ? '{*}' : '{' + m.I.join(',') + '}') + (m.Rstar || m.R.length ? ' R' + (m.Rstar ? '{*}' : '{' + m.R.join(',') + '}') : '');
  /** a sheet laid out sideways (row 1 = field names, one session per row) -> the vertical [label, value] rows buildConfig reads. null when the sheet is the vertical layout. rowNo = sheet row of the session (default: the first row with data) */
  const H_LABELS = ['session name', 'session type', 'en metasession id', 'ar metasession id', 'new en sections', 'new ar sections', 'en exam section', 'ar exam section', 'old en metasession', 'old ar metasession', 'en old sections', 'ar old sections', 'english', 'arabic', 'final csv', 'google slides'];
  function horizontalToVertical(rows, rowNo) {
    const h = rows[0] || [];
    if (h.filter(c => { const n = norm(String(c || '')); return n && H_LABELS.some(x => n.startsWith(x)); }).length < 4) return null;
    const filled = r => (r || []).some((c, i) => h[i] && String(c || '').trim());
    let idx = rowNo >= 2 ? rowNo - 1 : rows.findIndex((r, i) => i > 0 && filled(r));
    if (idx < 1 || !rows[idx] || !filled(rows[idx])) return { error: 'the sideways sheet has no session in row ' + (idx + 1) + ' (sessions start at row 2)' };
    const r = rows[idx], out = [];
    h.forEach((c, i) => { if (String(c || '').trim()) out.push([String(c), String(r[i] == null ? '' : r[i])]); });
    return { rows: out, rowNo: idx + 1, name: String((r[h.findIndex(c => norm(String(c || '')).startsWith('session name'))] || '')).trim() };
  }
  return { norm, idsOf, parseTSV, rowsFromGviz, parseSpecLine, buildConfig, fmtSpec, parseQuestions, horizontalToVertical };
})();

/* NS_DECK - Google Slides (PPTX export) -> sections / slides for the Session Authoring Tool. Pure functions (testable in node). */
var NS_DECK = (() => {
  // ---------- tiny XML reader (no DOM needed) ----------
  function xml(str) {
    const root = { n: '#root', a: {}, c: [], t: '' }, st = [root];
    const re = /<!--[\s\S]*?-->|<\?[\s\S]*?\?>|<!\[CDATA\[([\s\S]*?)\]\]>|<\/([^\s>]+)\s*>|<([^\s\/>]+)((?:\s+[^\s=\/>]+\s*=\s*(?:"[^"]*"|'[^']*'))*)\s*(\/?)>|([^<]+)/g;
    const ent = s => s.replace(/&(#x?[0-9a-fA-F]+|lt|gt|amp|quot|apos);/g, (m, e) => e[0] === '#' ? String.fromCodePoint(e[1] === 'x' || e[1] === 'X' ? parseInt(e.slice(2), 16) : parseInt(e.slice(1), 10)) : ({ lt: '<', gt: '>', amp: '&', quot: '"', apos: "'" })[e]);
    let m;
    while ((m = re.exec(str))) {
      if (m[1] !== undefined) { st[st.length - 1].t += m[1]; continue; }
      if (m[2]) { if (st.length > 1) st.pop(); continue; }
      if (m[3]) {
        const a = {}; String(m[4] || '').replace(/([^\s=]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g, (x, k, v1, v2) => { a[k] = ent(v1 !== undefined ? v1 : v2); return ''; });
        const el = { n: m[3].replace(/^[^:]+:/, ''), a, c: [], t: '' };
        st[st.length - 1].c.push(el);
        if (!m[5]) st.push(el);
        continue;
      }
      if (m[6] !== undefined && st.length) st[st.length - 1].t += ent(m[6]);
    }
    return root;
  }
  const kids = (e, n) => (e ? e.c : []).filter(x => x.n === n);
  const kid = (e, n) => kids(e, n)[0];
  const path = (e, ...ns) => ns.reduce((x, n) => (x ? kid(x, n) : undefined), e);
  const deep = (e, n, out = []) => { if (!e) return out; for (const c of e.c) { if (c.n === n) out.push(c); deep(c, n, out); } return out; };

  // ---------- text of a paragraph / shape ----------
  function runsOf(p) {
    const out = [];
    for (const c of p.c) {
      if (c.n === 'r' || c.n === 'fld') {
        const rp = kid(c, 'rPr') || { a: {} }, t = (kid(c, 't') || { t: '' }).t;
        if (t !== '') out.push({ t, b: rp.a.b === '1', i: rp.a.i === '1', u: rp.a.u && rp.a.u !== 'none' });
      } else if (c.n === 'br') out.push({ t: '\n' });
    }
    return out;
  }
  function paras(txBody) {
    return kids(txBody, 'p').map(p => {
      const pp = kid(p, 'pPr') || { a: {}, c: [] };
      const bullet = !!(kid(pp, 'buChar') || kid(pp, 'buAutoNum')), num = !!kid(pp, 'buAutoNum');
      const runs = runsOf(p); return { runs, text: runs.map(r => r.t).join(''), bullet, num, lvl: +(pp.a.lvl || 0) };
    });
  }
  const frame = e => {
    const x = path(e, 'spPr', 'xfrm', 'off') || path(e, 'xfrm', 'off') || { a: {} };
    const z = path(e, 'spPr', 'xfrm', 'ext') || path(e, 'xfrm', 'ext') || { a: {} };
    return { x: +x.a.x || 0, y: +x.a.y || 0, w: +z.a.cx || 0, h: +z.a.cy || 0 };
  };

  // ---------- one slide -> elements ----------
  const TAG = /^\s*\{\s*([a-z][a-z ]*?)\s*\}\s*/i;
  function parseTag(text) {
    const m = TAG.exec(text); if (!m) return { words: [], rest: text.trim() };
    return { words: m[1].toLowerCase().split(/\s+/), rest: text.slice(m[0].length) };
  }
  const langOf = words => (words.includes('ar') ? 'ar' : words.includes('en') ? 'en' : 'both');
  const norm = s => String(s || '').replace(/\s+/g, ' ').trim();

  function slideElements(slideXml) {
    const tree = xml(slideXml), spTree = path(tree, 'sld', 'cSld', 'spTree'); const out = [], warn = [];
    const walk = parent => {
      for (const e of parent.c) {
        if (e.n === 'grpSp') { walk(e); continue; }
        const f = frame(e), nv = path(e, 'nvSpPr', 'cNvPr') || path(e, 'nvGraphicFramePr', 'cNvPr') || path(e, 'nvPicPr', 'cNvPr') || { a: {} };
        const alt = norm(nv.a.descr);
        if (e.n === 'sp') {
          const tb = kid(e, 'txBody'); if (!tb) continue;
          const ps = paras(tb); if (!ps.some(p => p.text.trim())) continue;
          const tag = parseTag(ps.map(p => p.text).join('\n').replace(/\u000b/g, '\n'));
          // the tag sits at the start of the first paragraph: remove it from there
          const first = ps.findIndex(p => p.text.trim()); const m = TAG.exec(ps[first].text);
          if (m) { let cut = m[0].length; for (const r of ps[first].runs) { if (cut <= 0) break; if (r.t.length <= cut) { cut -= r.t.length; r.t = ''; } else { r.t = r.t.slice(cut); cut = 0; } } ps[first].runs = ps[first].runs.filter(r => r.t !== ''); ps[first].text = ps[first].runs.map(r => r.t).join(''); }
          const kept = ps.filter(p => p.text.trim() !== '' || p.runs.length);
          if (tag.words.includes('image')) { // {image}<link> note : an image placeholder (link -> Image link, the rest -> the note)
            const all = kept.map(p => p.text).join(' '), lk = /https?:\/\/\S+/.exec(all), link = lk ? lk[0] : '';
            out.push({ type: 'image', tagged: m ? true : false, words: tag.words, lang: langOf(tag.words), link, note: norm(all.replace(link, '')), ...f });
          } else
          out.push({ type: tag.words.includes('section') ? 'section' : tag.words.includes('equation') ? 'equation' : 'text', tagged: !!m, words: tag.words, lang: langOf(tag.words), paras: kept, ...f });
        } else if (e.n === 'graphicFrame') {
          const tbl = deep(e, 'tbl')[0]; if (!tbl) continue;
          const rows = kids(tbl, 'tr').map(tr => kids(tr, 'tc').map(tc => paras(kid(tc, 'txBody') || { c: [] }).map(p => p.text).join('\n').trim()));
          const w = alt.toLowerCase().split(/[\s|,]+/).filter(Boolean);
          out.push({ type: 'table', lang: w.includes('ar') ? 'ar' : w.includes('en') ? 'en' : 'both', tagged: w.some(x => /^(en|ar|both)$/.test(x)), rows, ...f });
        } else if (e.n === 'pic') {
          const m = alt.match(/^\s*(en|ar|both)?\s*(https?:\/\/\S+)\s*(.*)$/i);
          out.push({ type: 'image', lang: m && m[1] ? m[1].toLowerCase() : 'both', tagged: !!(m && m[1]), link: m ? m[2] : '', note: m ? m[3].trim() : '', alt, ...f });
        }
      }
    };
    if (spTree) walk(spTree);
    const band = 120000; // EMU (~0.33cm): same row = same y band, then left to right
    out.sort((a, b) => Math.round(a.y / band) - Math.round(b.y / band) || a.x - b.x);
    return out;
  }

  /** files: {path -> string} of an unzipped pptx. Returns { slides:[{n, elements}] } in presentation order. */
  function deckFromFiles(files) {
    const pres = xml(files['ppt/presentation.xml'] || ''), rels = xml(files['ppt/_rels/presentation.xml.rels'] || '');
    const map = {}; deep(rels, 'Relationship').forEach(r => { map[r.a.Id] = r.a.Target; });
    const ids = deep(path(pres, 'presentation', 'sldIdLst') || { c: [] }, 'sldId').map(s => s.a['r:id'] || s.a.id || Object.keys(s.a).map(k => s.a[k]).find(v => map[v]));
    const slides = ids.map((rid, i) => {
      const tgt = (map[rid] || '').replace(/^\//, ''), p = tgt.startsWith('ppt/') ? tgt : 'ppt/' + tgt;
      return { n: i + 1, elements: slideElements(files[p] || '') };
    });
    return { slides };
  }

  // ---------- grouping: a slide that holds a {section} text box starts a new section ----------
  /** -> { sections:[{title, slides:[{n, blocks}]}], errors:[], warnings:[] } for one language ('en'|'ar') */
  function sectionsFor(deck, lang) {
    const sections = [], errors = [], warnings = []; let cur = null, tagCount = 0;
    for (const sl of deck.slides) {
      const secEls = sl.elements.filter(e => e.type === 'section');
      const texts = sl.elements.filter(e => e.type === 'text' && e.paras.length);
      // a slide that only says "Section N" = the slides after it go into the N-th section of the session (the sheet's list); it is shared by EN and AR
      if (!secEls.length && texts.length === 1 && sl.elements.every(e => e === texts[0] || (e.type === 'text' && !e.paras.length))) {
        const m = /^section\s*(\d+)$/i.exec(norm(texts[0].paras.map(p => p.text).join(' ')));
        if (m) {
          const n = +m[1]; if (!n) { errors.push('slide ' + sl.n + ': "Section 0" is not valid (start from Section 1)'); cur = null; continue; }
          cur = sections.find(s => s.idx === n); if (!cur) { cur = { title: null, idx: n, slides: [], fromSlide: sl.n }; sections.push(cur); } continue;
        }
      }
      if (secEls.length) {
        const mine = secEls.find(e => e.lang === lang) || secEls.find(e => e.lang === 'both');
        if (!mine) { errors.push('slide ' + sl.n + ': {section} has no ' + lang.toUpperCase() + ' title (use {section en} / {section ar} or {section})'); cur = null; continue; }
        const title = norm(mine.paras.map(p => p.text).join(' '));
        if (!title) { errors.push('slide ' + sl.n + ': the section title is empty'); cur = null; continue; }
        cur = { title, idx: ++tagCount, slides: [], fromSlide: sl.n }; sections.push(cur); continue;
      }
      const content = sl.elements.filter(e => !(e.type === 'text' && !e.paras.length));
      if (!content.length) continue;
      if (!cur) { errors.push('slide ' + sl.n + ' comes before the first section slide ("Section 1" or {section})'); continue; }
      // every content = 2 slides back to back inside a section: EN then AR. A {en} / {ar} tag anywhere on a slide makes the WHOLE slide EN / AR;
      // a slide with no tag takes its language from that pair order (1st = EN, 2nd = AR, ...). {both} boxes stay in both languages.
      cur.pos = (cur.pos || 0) + 1; const expected = cur.pos % 2 ? 'en' : 'ar';
      const hasBoth = sl.elements.some(e => (e.words || []).includes('both'));
      const langs = new Set(); sl.elements.forEach(e => { if (e.tagged && !(e.words || []).includes('both')) { if ((e.words || []).includes('en') || e.lang === 'en') langs.add('en'); if ((e.words || []).includes('ar') || e.lang === 'ar') langs.add('ar'); } });
      const tagged = langs.size === 1 ? [...langs][0] : null;
      if (!tagged && langs.size === 0 && !hasBoth) warnings.push('slide ' + sl.n + ': no {en}/{ar} tag - taken as ' + expected.toUpperCase() + ' (pair order inside the section)');
      if (tagged && !hasBoth && tagged !== expected) warnings.push('slide ' + sl.n + ': tagged ' + tagged.toUpperCase() + ' but by pair order it should be ' + expected.toUpperCase() + ' (EN slide then AR slide)');
      const slideLang = tagged || (langs.size === 0 && !hasBoth ? expected : null);
      cur.cnt = cur.cnt || { en: 0, ar: 0 }; if (slideLang) cur.cnt[slideLang]++; else { cur.cnt.en++; cur.cnt.ar++; }
      const eff = e => (e.words || []).includes('both') ? 'both' : (e.tagged && e.lang !== 'both') ? e.lang : (slideLang || e.lang);
      const els = content.filter(e => { const l = eff(e); return l === lang || l === 'both'; });
      if (!els.length) continue; // nothing for this language on this slide
      cur.slides.push({ n: sl.n, blocks: toBlocks(els) });
    }
    const named = sections.filter(s => s.title !== null).length; if (named && named !== sections.length) errors.push('the deck mixes {section} title slides with "Section N" slides - use one style');
    sections.forEach(s => { if (s.cnt && s.cnt.en !== s.cnt.ar) warnings.push('section ' + (s.title ? '"' + s.title + '"' : s.idx) + ': ' + s.cnt.en + ' EN slide(s) but ' + s.cnt.ar + ' AR slide(s) - they should come in pairs'); });
    sections.forEach(s => { if (!s.slides.length) warnings.push('section ' + (s.title ? '"' + s.title + '"' : s.idx) + ' has no ' + lang.toUpperCase() + ' slides'); });
    return { sections, errors, warnings, count: Math.max(0, ...sections.map(s => s.idx)) };
  }
  const esc = s => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  function paraHtml(p) { return p.runs.map(r => { let h = esc(r.t).replace(/\n/g, '<br>'); if (r.b) h = '<strong>' + h + '</strong>'; if (r.i) h = '<em>' + h + '</em>'; return h; }).join(''); }
  function toBlocks(els) {
    const out = [];
    for (const e of els) {
      const n0 = out.length;
      try {
      if (e.type === 'text') {
        const items = []; let list = null;
        for (const p of e.paras) {
          if (p.bullet) { if (!list || list.num !== p.num) { list = { kind: 'list', num: p.num, items: [] }; items.push(list); } list.items.push(paraHtml(p)); }
          else { list = null; items.push({ kind: 'p', html: paraHtml(p) }); }
        }
        out.push({ type: 'text', items });
      } else if (e.type === 'equation') out.push({ type: 'equation', tex: e.paras.map(p => p.text).join(' ').trim() });
      else if (e.type === 'table') out.push({ type: 'table', rows: e.rows });
      else if (e.type === 'image') out.push({ type: 'image', link: e.link, note: e.note });
      } finally { for (let k = n0; k < out.length; k++) Object.assign(out[k], { x: e.x || 0, y: e.y || 0, w: e.w || 0, h: e.h || 0 }); }
    }
    return out;
  }

  // ---------- LaTeX / canvas for the tool ----------
  const texEsc = s => s.replace(/\\/g, '\\textbackslash{}').replace(/([&%#_{}])/g, '\\$1').replace(/~/g, '\\textasciitilde{}').replace(/\^/g, '\\textasciicircum{}');
  // html (strong/em/br + $math$) -> LaTeX; $..$ stays untouched
  function htmlToTex(html) {
    const parts = html.split(/(\$[^$]+\$)/); // keep inline math
    return parts.map(p => /^\$[^$]+\$$/.test(p) ? p : texEsc(p.replace(/<br>/g, '\u0001').replace(/<\/?strong>/g, m => m[1] === '/' ? '\u0003' : '\u0002').replace(/<\/?em>/g, m => m[1] === '/' ? '\u0005' : '\u0004').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&amp;/g, '&'))
      .replace(/\u0002/g, '\\textbf{').replace(/\u0003/g, '}').replace(/\u0004/g, '\\textit{').replace(/\u0005/g, '}').replace(/\u0001/g, '\\\\ ')).join('');
  }
  // table cells: plain text (+ $math$); line breaks become spaces in LaTeX (a \\ would end the row)
  const cellHtml = t => esc(String(t == null ? '' : t)).replace(/\n/g, '<br>');
  const tableCols = rows => Math.max(1, ...rows.map(r => r.length));
  function tableTex(rows) {
    const n = tableCols(rows), pad = '(' + (2 * n) + '\\tabcolsep+' + (n + 1) + '\\arrayrulewidth)', w = Math.floor(10000 / n);
    const col = '>{\\raggedright\\arraybackslash}m{\\dimexpr(\\linewidth-' + pad + ')*' + w + '/10000\\relax}';
    const last = '>{\\raggedright\\arraybackslash}m{\\dimexpr\\linewidth-' + pad + (n > 1 ? '-' + Array(n - 1).fill('\\dimexpr(\\linewidth-' + pad + ')*' + w + '/10000\\relax').join('-') : '') + '\\relax}';
    const spec = '|' + Array(n - 1).fill(col).concat([last]).join('|') + '|';
    const body = rows.map(r => { const c = r.slice(); while (c.length < n) c.push(''); return c.map(x => htmlToTex(cellHtml(x).replace(/<br>/g, ' '))).join(' & ') + ' \\\\\n\\hline'; }).join('\n');
    return '\\par\\vskip0pt\n{\\renewcommand{\\arraystretch}{1.2}\n\\begin{tabular}{' + spec + '}\n\\hline\n' + body + '\n\\end{tabular}}';
  }
  function blocksToTex(blocks) {
    const out = [];
    for (const b of blocks) {
      if (b.type === 'text') for (const it of b.items) {
        if (it.kind === 'p') out.push(htmlToTex(it.html));
        else out.push('\\begin{' + (it.num ? 'enumerate' : 'itemize') + '}\n' + it.items.map(h => '\\item' + (it.num ? ' ' : '[\\bullet] ') + htmlToTex(h)).join('\n') + '\n\\end{' + (it.num ? 'enumerate' : 'itemize') + '}');
      } else if (b.type === 'equation') out.push('\\[ ' + b.tex.replace(/^\$+|\$+$/g, '') + ' \\]');
      else if (b.type === 'table') out.push(tableTex(b.rows));
      else if (b.type === 'image') out.push(imageTex());
    }
    return out.join('\n\n');
  }
  // the tool's own TeX for an image placeholder
  const imageTex = () => '\\begin{center}\n    \\fbox{\\parbox{0.400\\linewidth}{\\centering\\includegraphics[width=0.55\\linewidth]{nagwalogo.png}}}\n  \\end{center}';
  /** meta = session.meta (country, subject, language, grade, term, sessionNumber, sessionTitle) */
  function slideTex(meta, sessionId, sectionTitle, blocks, layout) {
    const ar = String(meta.language).toLowerCase() === 'ar', pad = x => String(x).padStart(2, '0');
    return '\\documentclass[Session_Slide, nagwalang = ' + (ar ? 'ar' : 'en') + ', numerals = european, directions = ltr, nagwagrade = high]{nagwa}\n\n\\begin{document}\n' +
      '    \\metasessionID{' + sessionId + '}\n    \\sessioncountry{' + meta.country + '}\n    \\subject{' + meta.subject + '}\n    \\languageofinstruction{' + (ar ? 'ar' : 'en') + '}\n' +
      '    \\grade{' + pad(meta.grade) + '}\n    \\term{' + meta.term + '}\n    \\sessiontitle{Session ' + meta.sessionNumber + ': ' + meta.sessionTitle + '}\n' +
      '    \\slidestandalone{' + texEsc(sectionTitle) + '}{\n\n' + layoutTex(blocks, layout) + '\n\n    }\n\\end{document}\n';
  }
  const uid = () => (typeof crypto !== 'undefined' && crypto.randomUUID ? crypto.randomUUID() : 'w-' + Math.random().toString(16).slice(2) + Date.now().toString(16));
  // ---------- layouts ----------
  // layout = { rows: [ { cols: 1..4, cells: [blockIndex | null, ...cols] } ] } ; cells are in READING order (EN: left to right, AR: right to left)
  const clone = o => JSON.parse(JSON.stringify(o));
  const KINDS = { 1: 'one-column', 2: 'two-columns', 3: 'three-columns', 4: 'four-columns' };
  const MINI = { 2: '0.4800', 3: '0.3067', 4: '0.2200' };
  const isColumnLayout = l => !l || l.rows.every(r => r.cols === 1);
  const singleColumn = n => ({ rows: Array.from({ length: n }, (_, i) => ({ cols: 1, cells: [i] })) });
  const sameShape = (a, b) => a && b && a.rows.length === b.rows.length && a.rows.every((r, i) => r.cols === b.rows[i].cols);
  /** a layout is valid when every block 0..n-1 is placed exactly once */
  function validLayout(l, n) {
    if (!l || !Array.isArray(l.rows)) return false;
    const seen = new Set();
    for (const r of l.rows) { if (!r || ![1, 2, 3, 4].includes(r.cols) || !Array.isArray(r.cells) || r.cells.length !== r.cols) return false; for (const c of r.cells) if (c != null) { if (!Number.isInteger(c) || c < 0 || c >= n || seen.has(c)) return false; seen.add(c); } }
    return seen.size === n;
  }
  /** proposal from the positions of the elements on the slide: stacked = a new row, side by side = columns of one row */
  function proposeLayout(blocks) {
    const n = blocks.length; if (n <= 1) return singleColumn(n);
    if (!blocks.some(b => (b.w || 0) > 0 && (b.h || 0) > 0)) return singleColumn(n);
    const it = blocks.map((b, i) => ({ i, x: b.x || 0, y: b.y || 0, w: b.w || 0, h: b.h || 0 })).sort((a, b) => a.y - b.y || a.x - b.x);
    const ov = (a0, a1, b0, b1) => Math.max(0, Math.min(a1, b1) - Math.max(a0, b0));
    const rows = [];
    for (const e of it) {
      const r = rows.find(r => {
        const v = ov(e.y, e.y + e.h, r.y0, r.y1), vmin = Math.min(e.h, r.hmin);
        if (!(vmin > 0 && v / vmin > 0.5)) return false;
        return r.items.every(c => { const h = ov(e.x, e.x + e.w, c.x, c.x + c.w), wmin = Math.min(e.w, c.w); return !(wmin > 0) || h / wmin < 0.3; });
      });
      if (r) { r.items.push(e); r.y0 = Math.min(r.y0, e.y); r.y1 = Math.max(r.y1, e.y + e.h); r.hmin = Math.min(r.hmin, e.h); }
      else rows.push({ items: [e], y0: e.y, y1: e.y + e.h, hmin: e.h });
    }
    const out = [];
    rows.sort((a, b) => a.y0 - b.y0).forEach(r => {
      const cs = r.items.sort((a, b) => a.x - b.x).map(c => c.i);
      for (let k = 0; k < cs.length; k += 4) { const ch = cs.slice(k, k + 4); out.push({ cols: ch.length, cells: ch }); }
    });
    return { rows: out };
  }
  /** a short name for a block, for the layout screen */
  function blockLabel(b) {
    const strip = h => String(h || '').replace(/<[^>]+>/g, ' ').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&amp;/g, '&').replace(/\s+/g, ' ').trim();
    if (b.type === 'table') return 'Table ' + b.rows.length + '×' + tableCols(b.rows);
    if (b.type === 'equation') return 'Equation  ' + String(b.tex).slice(0, 24);
    if (b.type === 'image') return 'Image  ' + (String(b.link || '').replace(/^https?:\/\//, '').slice(0, 24) || '(no link)');
    const it = b.items[0]; const t = it ? strip(it.kind === 'p' ? it.html : it.items[0]) : '';
    return (it && it.kind === 'list' ? '• ' : '') + (t.length > 34 ? t.slice(0, 33) + '…' : t || '(empty text)');
  }
  const CELL = { 2: { x: [6, 52], w: 42 }, 3: { x: [6, 36, 66], w: 28 }, 4: { x: [6, 28.5, 51, 73.5], w: 20.5 } };
  const blockHeight = b => {
    if (b.type === 'table') return 6 + 6 * b.rows.length;
    if (b.type === 'image') return 14;
    const html = b.type === 'equation' ? '$' + b.tex + '$' : b.items.map(it => it.kind === 'p' ? it.html : it.items.join('<li>')).join('<p></p>');
    return 3.6 + 3.7 * Math.max(1, html.split(/<p><\/p>|<br>|<li>/).length);
  };
  const blockHtml = b => b.type === 'equation' ? '$' + b.tex.replace(/^\$+|\$+$/g, '') + '$' : b.items.map(it => it.kind === 'p' ? it.html : (it.num ? '<ol>' : '<ul>') + it.items.map(h => '<li>' + h + '</li>').join('') + (it.num ? '</ol>' : '</ul>')).join('<p></p>');
  /** one block -> one widget of the tool (pos = {x,y,width}, lay = widget.layout or undefined) */
  function widgetOf(b, pos, lay, z) {
    const base = { id: uid(), angle: 0, zIndex: z, locked: false, visible: true, style: {} };
    const h = blockHeight(b), position = { x: pos.x, y: pos.y, width: pos.width, height: h };
    let w;
    if (b.type === 'table') {
      const n = tableCols(b.rows);
      const html = '<table data-source-col-order="tex"><colgroup>' + Array(n).fill('<col style="width: ' + (100 / n).toFixed(4) + '%">').join('') + '</colgroup>' + b.rows.map(r => { const c = r.slice(); while (c.length < n) c.push(''); return '<tr>' + c.map(x => '<td style="vertical-align: middle" tabindex="-1" class="">' + cellHtml(x) + '</td>').join('') + '</tr>'; }).join('') + '</table>';
      w = Object.assign({ type: 'table', position, content: { kind: 'table', html } }, base);
    } else if (b.type === 'image') {
      const id = 'imgq_' + uid(), link = b.link || '', note = b.note || '';
      w = Object.assign({ type: 'image', position, content: { kind: 'image', src: '', alt: note, metadata: { widthValue: 40, widthUnit: '%', alignment: 'center', wrap: 'none', caption: '', altText: note, angle: 0, placement: 'h', lockAspect: true, sourceType: 'image_placeholder', sourceId: id, placeholderId: id, graphicNote: link, sourceLink: link, placeholderStatus: 'pending', assetResolved: false, userAltText: note } } }, base);
    } else w = Object.assign({ type: 'text', position, content: { kind: 'text', html: blockHtml(b) + '<p></p>' } }, base);
    if (lay) w.layout = lay;
    return w;
  }
  /** layout (reading order) -> the canvas of the tool. ar: the first reading column goes to the RIGHT-most column of the editor */
  function slideCanvas(blocks, layout, ar) {
    if (isColumnLayout(layout)) {
      const order = layout ? layout.rows.map(r => r.cells[0]).filter(c => c != null) : blocks.map((_, i) => i);
      let y = 8; const widgets = [];
      for (const i of order) { const b = blocks[i], w = widgetOf(b, { x: 8, y, width: 84 }, null, widgets.length + 1); widgets.push(w); y += w.position.height + 2; }
      return { version: 1, canvasAspect: '16:9', widgets, exportMode: 'flow', layoutKind: 'column' };
    }
    let y = 8; const widgets = [], layoutSections = [];
    for (const r of layout.rows) {
      const sid = uid(); layoutSections.push({ id: sid, kind: KINDS[r.cols] }); let rowH = 0;
      r.cells.forEach((bi, k) => {
        if (bi == null) return;
        const col = ar ? r.cols - 1 - k : k, b = blocks[bi]; let pos, lay;
        if (r.cols === 1) { pos = { x: 8, y, width: 84 }; lay = { sectionId: sid }; }
        else { const g = CELL[r.cols]; pos = { x: g.x[col], y, width: g.w }; lay = r.cols === 2 ? { sectionId: sid, column: col === 0 ? 'left' : 'right' } : { sectionId: sid, columnId: String(col), columnWidthPct: r.cols === 3 ? 30.6667 : 22 }; }
        const w = widgetOf(b, pos, lay, widgets.length + 1); widgets.push(w); rowH = Math.max(rowH, w.position.height);
      });
      y += (rowH || 4) + 4;
    }
    return { version: 1, canvasAspect: '16:9', widgets, exportMode: 'flow', layoutKind: 'custom', layoutSections };
  }
  /** the LaTeX of the body; custom layouts: one block per row, minipages in reading order (the tool writes them that way for both languages) */
  function layoutTex(blocks, layout) {
    if (isColumnLayout(layout)) return blocksToTex(layout ? layout.rows.map(r => r.cells[0]).filter(c => c != null).map(i => blocks[i]) : blocks);
    return layout.rows.map(r => {
      if (r.cols === 1) return r.cells[0] == null ? '' : blocksToTex([blocks[r.cells[0]]]);
      return '\\noindent\n' + r.cells.map(bi => '\\begin{minipage}[t]{' + MINI[r.cols] + '\\textwidth}\n  \\vspace{0pt}\n' + (bi == null ? '' : '  ' + blocksToTex([blocks[bi]]).replace(/\n/g, '\n  ') + '\n') + '\\end{minipage}').join('\n\\hfill\n');
    }).join('\n\n\\vspace*{20pt}\n\n');
  }
  const unsupported = blocks => []; // every block type is built now (images as placeholders)
  return { xml, slideElements, deckFromFiles, sectionsFor, toBlocks, htmlToTex, blocksToTex, slideTex, slideCanvas, layoutTex, unsupported, proposeLayout, validLayout, blockLabel, isColumnLayout, singleColumn, sameShape, clone };
})();

if (typeof document === 'undefined') { module.exports = Object.assign(NS_PURE, { DECK: NS_DECK }); }
else (function () {
  if (window.top !== window.self) return; // never build the panel inside the tool's preview iframes
  if (window.__nsPanel) { try { window.__nsStop && window.__nsStop(); } catch (e) {} window.__nsPanel.remove(); }
  const { parseTSV, rowsFromGviz, buildConfig, fmtSpec, parseQuestions, horizontalToVertical } = NS_PURE;
  const S = { aborted: false, last: Date.now(), what: '' };
  const sleep = ms => new Promise((res, rej) => { const t0 = Date.now(); (function tick() { if (S.aborted) return rej(new Error('STOPPED')); const left = ms - (Date.now() - t0); if (left <= 0) return res(); setTimeout(tick, Math.min(left, 250)); })(); });
  const $ = (s, r = document) => r.querySelector(s);
  const $$ = (s, r = document) => [...r.querySelectorAll(s)];
  const txt = e => ((e && e.innerText) || '').replace(/\s+/g, ' ').trim();
  const vis = e => e && e.getBoundingClientRect().width > 0;
  const byText = (sel, t, root = document) => $$(sel, root).find(b => vis(b) && txt(b) === t);
  window.confirm = () => true;
  async function waitFor(fn, ms = 30000, what = '', step = 250) {
    S.what = what || fn.toString().slice(0, 60); S.last = Date.now();
    const t = Date.now();
    while (Date.now() - t < ms) { try { const v = fn(); if (v) return v; } catch (e) {} await sleep(step); }
    throw new Error('Timed out waiting for ' + S.what);
  }
  const setVal = (el, v) => {
    Object.getOwnPropertyDescriptor(el.tagName === 'SELECT' ? HTMLSelectElement.prototype : HTMLInputElement.prototype, 'value').set.call(el, v);
    el.dispatchEvent(new Event(el.tagName === 'SELECT' ? 'change' : 'input', { bubbles: true }));
  };

  // ---------- panel (shadow DOM: has its own styles and never mixes with the page's text / queries) ----------
  const panel = document.createElement('div');
  panel.style.cssText = 'all:initial;position:fixed;top:16px;right:16px;z-index:2147483647';
  const root = panel.attachShadow({ mode: 'open' });
  root.innerHTML = `<style>
*{box-sizing:border-box}
.card{width:440px;max-width:calc(100vw - 32px);max-height:92vh;display:flex;flex-direction:column;background:#fff;color:#1f2937;font:13px/1.5 system-ui,-apple-system,'Segoe UI',Tahoma,sans-serif;border-radius:16px;box-shadow:0 18px 50px rgba(30,41,90,.28),0 0 0 1px rgba(99,102,241,.12);overflow:hidden;animation:in .35s cubic-bezier(.2,.9,.3,1.2)}
@keyframes in{from{opacity:0;transform:translateY(-12px) scale(.97)}to{opacity:1;transform:none}}
.head{display:flex;align-items:center;gap:10px;padding:14px 16px;background:linear-gradient(135deg,#4f46e5,#7c3aed 60%,#db2777);color:#fff;cursor:move;user-select:none}
.logo{width:32px;height:32px;border-radius:10px;background:rgba(255,255,255,.2);display:grid;place-items:center;font-size:16px}
.title{flex:1;min-width:0}.title b{display:block;font-size:14px}.title span{font-size:11px;opacity:.8}
.pill{display:inline-flex;align-items:center;gap:7px;padding:4px 11px;border-radius:999px;font-size:11px;font-weight:600;background:rgba(255,255,255,.2);white-space:nowrap}
.pill em{font-style:normal}.dot{width:9px;height:9px;border-radius:50%;background:#a7f3d0}
.pill.running .dot{background:none;border:2px solid #fff;border-top-color:transparent;animation:spin .8s linear infinite}
.pill.error .dot{background:#fecaca}.pill.stopped .dot{background:#fde68a}
@keyframes spin{to{transform:rotate(360deg)}}
.ibtn{border:0;background:rgba(255,255,255,.18);color:#fff;width:28px;height:28px;border-radius:9px;cursor:pointer;font-size:15px;line-height:1;transition:background .15s}
.ibtn:hover{background:rgba(255,255,255,.34)}
.body{padding:18px 16px 16px;display:flex;flex-direction:column;gap:18px;overflow:auto}
.card.min .body{display:none}
.sec{display:flex;flex-direction:column;gap:9px}
.lbl{font-size:11px;font-weight:700;text-transform:uppercase;letter-spacing:.7px;color:#6b7280}
.row{display:flex;gap:8px}
input{flex:1;min-width:0;padding:10px 12px;border:1.5px solid #e5e7eb;border-radius:10px;font:inherit;outline:0;background:#f9fafb;transition:border-color .15s,box-shadow .15s,background .15s}
textarea{width:100%;box-sizing:border-box;min-height:96px;resize:vertical;padding:9px 11px;border:1.5px solid #e5e7eb;border-radius:10px;font:12px/1.5 ui-monospace,Menlo,Consolas,monospace;outline:0;background:#f9fafb;white-space:pre;overflow:auto;transition:border-color .15s,box-shadow .15s,background .15s}
textarea:focus{border-color:#6366f1;background:#fff;box-shadow:0 0 0 3px rgba(99,102,241,.15)}
.seg{display:grid;grid-template-columns:1fr 1fr;background:#f3f4f6;border-radius:10px;padding:3px;gap:3px}.sg{border:0;background:transparent;border-radius:8px;padding:8px;font:inherit;font-weight:600;color:#6b7280;cursor:pointer;transition:all .15s}.sg.on{background:#fff;color:#4338ca;box-shadow:0 1px 4px rgba(0,0,0,.12)}
.qrow{display:grid;grid-template-columns:1fr 1fr;gap:10px}.qcol{display:flex;flex-direction:column;gap:5px}.qh{font-size:11px;font-weight:700;color:#4b5563;display:flex;justify-content:space-between;align-items:center}.qh a{color:#6366f1;cursor:pointer;font-weight:600}.hint{font-size:11px;color:#9ca3af}
input:focus{border-color:#6366f1;background:#fff;box-shadow:0 0 0 3px rgba(99,102,241,.15)}
button.b{border:0;border-radius:10px;padding:10px 14px;font:inherit;font-weight:600;cursor:pointer;transition:transform .12s,box-shadow .12s,opacity .12s}
button.b:hover:not(:disabled){transform:translateY(-1px);box-shadow:0 6px 14px rgba(0,0,0,.15)}
button.b:active:not(:disabled){transform:scale(.97)}
button.b:disabled{opacity:.4;cursor:not-allowed}
.ghost{background:#eef2ff;color:#4338ca}.dry{background:#f3f4f6;color:#374151}.en{background:#2563eb;color:#fff}.ar{background:#059669;color:#fff}
.both{background:linear-gradient(135deg,#7c3aed,#db2777);color:#fff}.stop{background:#fee2e2;color:#b91c1c;grid-column:span 2}
.grid{display:grid;grid-template-columns:repeat(3,1fr);gap:10px}
.steps{display:flex;margin-bottom:4px}
.step{flex:1;text-align:center;font-size:11px;color:#9ca3af;position:relative;padding-top:24px;transition:color .3s}
.step:before{content:'';position:absolute;top:2px;left:50%;width:14px;height:14px;margin-left:-7px;border-radius:50%;background:#e5e7eb;z-index:1;transition:background .3s}
.step:after{content:'';position:absolute;top:8px;right:50%;width:100%;height:2px;background:#e5e7eb;transition:background .3s}
.step:first-child:after{display:none}
.step.done{color:#4338ca}.step.done:before,.step.done:after{background:#6366f1}
.step.on{color:#111;font-weight:700}.step.on:before{background:#fff;border:3px solid #6366f1;animation:pulse 1.3s infinite}.step.on:after{background:#6366f1}
@keyframes pulse{50%{box-shadow:0 0 0 6px rgba(99,102,241,.2)}}
.bar{height:8px;border-radius:99px;background:#eef2ff;overflow:hidden}
.bar i{display:block;height:100%;width:0;border-radius:99px;background:linear-gradient(90deg,#6366f1,#ec4899);transition:width .5s}
.bar.run i{background:linear-gradient(90deg,#6366f1,#ec4899,#6366f1);background-size:200% 100%;animation:sh 1.4s linear infinite}
@keyframes sh{to{background-position:-200% 0}}
.cap{display:flex;justify-content:space-between;font-size:11px;color:#6b7280;min-height:16px}
.log{background:#0f172a;color:#cbd5e1;border-radius:12px;padding:12px 14px;max-height:300px;min-height:130px;overflow:auto;font:12px/1.7 ui-monospace,SFMono-Regular,Menlo,monospace}
.log div{padding:2px 0;white-space:pre-wrap;animation:fade .25s}
@keyframes fade{from{opacity:0;transform:translateX(-4px)}}
.log .m{color:#64748b}.log .ok{color:#6ee7b7}.log .w{color:#fcd34d}.log .e{color:#fca5a5;font-weight:700}
.log .h{color:#fff;font-weight:700;margin-top:10px}.log .t{color:#a5b4fc;font-weight:700;margin:12px 0 4px;padding-top:10px;border-top:1px solid #1e293b}
.log div:first-child{margin-top:0;border-top:0;padding-top:2px}
.chks{display:grid;grid-template-columns:1fr 1fr;gap:6px}
.chk{display:flex;align-items:center;gap:7px;padding:7px 9px;border:1.5px solid #e5e7eb;border-radius:9px;background:#f9fafb;cursor:pointer;font-size:12px;font-weight:600;color:#374151;user-select:none;transition:all .15s}
.chk.on{border-color:#6366f1;background:#eef2ff;color:#4338ca}
.chk input{flex:none;width:14px;height:14px;min-width:0;padding:0;margin:0;box-shadow:none}
.need{font-size:11px;line-height:1.55;background:#fffbeb;border:1px solid #fde68a;color:#92400e;border-radius:10px;padding:9px 12px}
.need b{display:block;margin-top:6px}.need ul{margin:4px 0 0;padding-left:16px}
.need summary{cursor:pointer;font-weight:700;list-style:none;display:flex;justify-content:space-between;align-items:center;gap:8px;user-select:none}
.need summary::-webkit-details-marker{display:none}
.need summary:after{content:'▾';font-size:13px;transition:transform .15s}
.need details[open]>summary:after{transform:rotate(180deg)}
.need details details{margin-top:6px;background:#fffdf5;border:1px solid #fde68a;border-radius:8px;padding:6px 9px}
.need details details>summary{font-weight:600}
</style>
<div class="card" id="card">
  <div class="head" id="drag">
    <div class="logo">⚙</div>
    <div class="title"><b>Session Builder</b><span id="ver">Nagwa</span></div>
    <span class="pill" id="pill"><i class="dot"></i><em id="ptxt">Ready</em></span>
    <button class="ibtn" id="min" title="Minimize">–</button><button class="ibtn" id="x" title="Close">×</button>
  </div>
  <div class="body">
    <div class="sec"><div class="lbl">Data source</div>
      <div class="seg"><button class="sg on" id="m_link">Sheet link</button><button class="sg" id="m_paste">Paste data</button></div>
      <div id="p_link"><div class="row"><input id="url" placeholder="Paste the Google Sheet tab link"><input id="rowno" type="number" min="2" placeholder="row" title="Sideways sheet: the row of the session (2 = the first one). Leave empty for the first." style="width:58px;flex:none"><button class="b ghost" id="load">Load</button></div></div>
      <div id="p_paste" style="display:none"><div class="qcol"><div class="qh"><span>Paste the values from the sheet</span><span><a id="ptpl">template</a> · <a id="pclr">clear</a></span></div><textarea id="paste" spellcheck="false" placeholder="Session Name&#9;Revision on ...&#10;Session Type&#9;Final Revision&#10;..."></textarea></div>
        <div class="hint" id="phint">Nothing pasted yet.</div></div></div>
    <div class="sec"><div class="qh"><span class="lbl">Steps to run</span><span class="hint"><a id="sall">all</a> · <a id="snone">none</a></span></div>
      <div class="chks" id="chks"></div><div class="need" id="need"></div></div>
    <div class="sec"><div class="lbl">Run</div><div class="grid">
      <button class="b dry" id="dry">Dry run</button><button class="b en" id="en">EN</button><button class="b ar" id="ar">AR</button>
      <button class="b both" id="both">Both</button><button class="b stop" id="stop" disabled>■ Stop</button></div></div>
    <div class="sec"><div class="lbl">Progress</div><div class="steps" id="steps"></div>
      <div class="bar" id="bar"><i id="fill"></i></div><div class="cap"><span id="cap1"></span><span id="cap2"></span></div></div>
    <div class="sec"><div class="lbl">Log</div><div class="log" id="log"></div></div>
  </div>
</div>`;
  document.body.appendChild(panel); window.__nsPanel = panel;
  const R = q => root.querySelector(q);
  R('#ver').textContent = 'v' + NSB_VERSION + ' · Nagwa';
  const STAGES = [['session', 'Session'], ['sections', 'Sections'], ['slides', 'Slides'], ['questions', 'Questions'], ['compile', 'Compile']];
  R('#steps').innerHTML = STAGES.map(([k, t]) => '<div class="step" data-k="' + k + '">' + t + '</div>').join('');
  // ---------- selectable steps (default: all) + what must be ready for them ----------
  const ALWAYS = ['The sheet data is loaded (Load / Paste) and the Dry run shows no ✗', 'The right metasession for this language (it is opened if it is not already open)', 'No other dialog is open in the tool (Import / Exam / Arrange)'];
  const STEPS = [
    ['sections', 'Sections', 'Add the new / exam / old sections and set their types', ['The new, Exam and Old section ids are filled in the sheet and exist in QMS', 'If anything is added the page reloads once and the run continues by itself']],
    ['slides', 'Slides', 'Move the slides from the old sessions', ['The Sections step is done (all sections are in the session with the right types)', 'The old metasessions are exported (they open in "Insert old Session")', 'The x&gt;y mapping lines are filled (the Dry run checks them)']],
    ['newslides', 'New slides', 'Create the deck sections in QMS and add the deck slides', ['The sheet has a "Google Slides Link" row (no link = no new slides) and the deck follows the {section} / {en} / {ar} convention', 'The Bridge userscript is installed and https://qms.nagwa.com/sections is open in another tab (signed in)', 'The Sections step is done; the page reloads once after the slides are added']],
    ['refresh', 'Refresh', 'Refresh the new sections from QMS', ['The new sections and the Exam section are in the session', 'Needed when questions changed in QMS (a refresh that would lower a question count is cancelled)']],
    ['exam', 'Exam', 'Create the exam in the Exam section', ['The Exam (Temp) section is in the session', 'The session name is in the sheet (it becomes the exam title)']],
    ['import', 'Import', 'Import Ordered List from the CSV', ['Final CSV is filled: question id, role, section (12 digits)', 'Every section used in the CSV is in the session and Refresh is done', 'If the CSV has exam rows, the Exam section is in the session']],
    ['arrange', 'Arrange', 'Put each question after its slide', ['The slides are added and the questions are imported', 'The CSV 4th column ("after slide") is filled', 'The page is not saving (wait until it finishes)']],
    ['compile', 'Compile', 'Click Compile on every non-Temp section', ['The slides and questions are in place', 'The non-Temp sections are in the session']]
  ];
  R('#chks').innerHTML = STEPS.map(([k, t, d]) => '<label class="chk" title="' + d + '"><input type="checkbox" id="st_' + k + '" checked>' + t + '</label>').join('');
  const selSteps = () => STEPS.map(x => x[0]).filter(k => R('#st_' + k).checked);
  const openDD = new Set(); // which dropdowns the user opened (kept when the list is redrawn)
  R('#need').addEventListener('toggle', e => { const d = e.target; if (d && d.dataset && d.dataset.k) { if (d.open) openDD.add(d.dataset.k); else openDD.delete(d.dataset.k); } }, true);
  const renderNeed = () => {
    const on = selSteps();
    root.querySelectorAll('.chk').forEach(l => l.classList.toggle('on', l.querySelector('input').checked));
    try { localStorage.setItem('nsb:steps', JSON.stringify(on)); } catch (e) {}
    const dd = (key, title, items) => '<details data-k="' + key + '"' + (openDD.has(key) ? ' open' : '') + '><summary>' + title + '</summary><ul>' + items.map(x => '<li>' + x + '</li>').join('') + '</ul></details>';
    R('#need').innerHTML = !on.length ? 'Tick at least one step.' :
      '<details data-k="_all"' + (openDD.has('_all') ? ' open' : '') + '><summary>What must be ready (' + on.length + ' step' + (on.length > 1 ? 's' : '') + ')</summary>' +
      dd('_always', 'Always', ALWAYS) +
      on.map(k => { const z = STEPS.find(y => y[0] === k); return dd(k, z[1], z[3]); }).join('') +
      (on.length < STEPS.length ? '<b>Steps you leave out are assumed to be done already.</b>' : '') + '</details>';
  };
  try { const sv = JSON.parse(localStorage.getItem('nsb:steps') || 'null'); if (Array.isArray(sv)) STEPS.forEach(([k]) => R('#st_' + k).checked = sv.includes(k)); } catch (e) {}
  R('#chks').addEventListener('change', renderNeed);
  R('#sall').onclick = () => { STEPS.forEach(([k]) => R('#st_' + k).checked = true); renderNeed(); };
  R('#snone').onclick = () => { STEPS.forEach(([k]) => R('#st_' + k).checked = false); renderNeed(); };
  renderNeed();
  const ui = {
    status(kind, text) { R('#pill').className = 'pill ' + kind; R('#ptxt').textContent = text; },
    busy(b) { ['load', 'dry', 'en', 'ar', 'both'].forEach(id => R('#' + id).disabled = b); root.querySelectorAll('.chk input').forEach(i => i.disabled = b); R('#stop').disabled = !b; R('#bar').classList.toggle('run', b); },
    stage(k) { let hit = false; root.querySelectorAll('.step').forEach(el => { const on = el.dataset.k === k; el.classList.toggle('on', on); el.classList.toggle('done', k === 'done' || (!hit && !on && !!k)); if (on) hit = true; }); },
    progress(d, t, label) { R('#fill').style.width = (t ? Math.round(d / t * 100) : 0) + '%'; R('#cap1').textContent = t ? (label || '') : ''; R('#cap2').textContent = t ? d + ' / ' + t : ''; }
  };
  const logEl = R('#log'), logLines = [];
  const classify = m => { const t = m.trim();
    if (/^===/.test(t)) return 't'; if (/⚠|⏳/.test(t)) return 'w'; if (/^(✗|ERROR|■)/.test(t)) return 'e';
    if (/^(✓|Done|exam saved|sheet loaded|added )/.test(t) || /^compile clicked/.test(t)) return 'ok';
    if (/^chosen|^ready|^plan:/.test(t)) return 'm'; return /^\s/.test(m) ? '' : 'h'; };
  const log = m => { S.last = Date.now(); logLines.push(m); const d = document.createElement('div'); d.dir = 'auto'; d.className = classify(m); d.textContent = m;
    logEl.appendChild(d); while (logEl.childNodes.length > 500) logEl.removeChild(logEl.firstChild); logEl.scrollTop = logEl.scrollHeight; };
  const logCopy = (label, text) => { const b = document.createElement('button'); b.textContent = label; b.style.cssText = 'margin:4px 0;padding:4px 10px;border-radius:8px;border:0;background:#4f46e5;color:#fff;cursor:pointer;font:12px sans-serif';
    b.onclick = async () => { try { await navigator.clipboard.writeText(text); b.textContent = '✓ copied'; } catch (e) { const t = document.createElement('textarea'); t.value = text; document.body.appendChild(t); t.select(); try { document.execCommand('copy'); b.textContent = '✓ copied'; } catch (e2) { b.textContent = 'copy failed - select the ids above'; } t.remove(); } };
    logEl.appendChild(b); logEl.scrollTop = logEl.scrollHeight; };
  window.__nsLog = () => logLines.join('\n');
  window.__nsUI = ui; window.__nsLogLine = log;
  const hb = setInterval(() => { if (S.running && Date.now() - S.last > 90000) { log('  ⏳ still waiting: ' + S.what + ' (' + Math.round((Date.now() - S.last) / 1000) + 's)'); S.last = Date.now() - 45000; } }, 15000);
  window.__nsStop = () => { S.aborted = true; clearInterval(hb); };
  R('#x').onclick = () => { window.__nsStop(); panel.remove(); };
  R('#min').onclick = () => { const c = R('#card'); c.classList.toggle('min'); R('#min').textContent = c.classList.contains('min') ? '+' : '–'; };
  R('#drag').onmousedown = e => { if (e.target.closest('button')) return; const r = panel.getBoundingClientRect(), dx = e.clientX - r.left, dy = e.clientY - r.top;
    const mv = ev => { panel.style.left = Math.max(0, ev.clientX - dx) + 'px'; panel.style.top = Math.max(0, ev.clientY - dy) + 'px'; panel.style.right = 'auto'; };
    const up = () => { document.removeEventListener('mousemove', mv); document.removeEventListener('mouseup', up); };
    document.addEventListener('mousemove', mv); document.addEventListener('mouseup', up); e.preventDefault(); };
  try { R('#url').value = localStorage.getItem('nsb:sheet') || ''; } catch (e) {}
  // optional: the sheet data pasted by hand (labels + values, straight from the sheet) - used instead of the link
  const pasteEl = R('#paste');
  // The headers are built in: paste the VALUES only (one cell per line, straight from the sheet column) or labels + values.
  const FIELDS = ['Session Name', 'Session Type', 'EN Metasession ID', 'AR Metasession ID', 'New En Sections', 'New Ar Sections', 'En Exam Section', 'Ar Exam Section', 'Old EN Metasession ID', 'Old AR Metasession ID', 'EN Old Sections ID', 'AR Old Sections ID', 'English x>y', 'Arabic x>y', 'Final CSV for En Question', 'Final CSV for Ar Question', 'Exam Duration', 'Google Slides Link'];
  const SHEET_COLUMN = ['Session Name', 'Grade & Term', 'Session #', 'Session Type', 'EN Metasession ID', 'AR Metasession ID', 'New En Sections', 'New Ar Sections', 'En Exam Section', 'Ar Exam Section', 'Old EN Metasession ID', 'Old AR Metasession ID', 'Old Sessions #', 'EN Old Sections ID', 'AR Old Sections ID', 'English x>y', 'Arabic x>y', 'Final CSV for En Question', 'Final CSV for Ar Question', 'Google Slides Link'];
  const HINTS = ['Revision on ...', 'Regular Session / Regular Revision / Final Revision / Solving Questions on Regular|Final Revision', '12-digit id', '12-digit id', 'section ids, one per line', 'section ids, one per line', '12-digit id', '12-digit id', 'old EN metasession ids, one per line', 'old AR metasession ids, one per line', 'old EN section ids, one per line', 'old AR section ids, one per line', '1(I{*})>1  (one mapping per line)', '1(I{*})>1  (one mapping per line)', 'question<TAB>role<TAB>section<TAB>after slide  (one per line, or empty)', 'same for Arabic (or empty)', '(optional) minutes'];
  const pastedRows = () => {
    const t = pasteEl.value; if (!t.trim()) return null;
    const rows = parseTSV(t.replace(/^\s*\n/, ''));
    while (rows.length && rows[rows.length - 1].every(c => !String(c).trim())) rows.pop();
    const labelled = rows.filter(r => r.length >= 2).length > rows.length / 2;
    if (labelled) return rows;
    const cells = rows.map(r => r.join('\t'));
    const names = cells.length >= 18 ? SHEET_COLUMN : cells.length >= 15 ? FIELDS : null;
    if (!names || cells.length > names.length) throw new Error('got ' + cells.length + ' value cell(s) - expected 15-' + FIELDS.length + ' (important values only, see "template") or ' + SHEET_COLUMN.length + ' (the whole sheet column)');
    return names.map((n, i) => [n, cells[i] || '']);
  };
  const pasteInfo = () => {
    const h = R('#phint'); if (!pasteEl.value.trim()) { h.textContent = 'Nothing pasted yet. Values only are enough (the labels are built in). Press “template” to see the order.'; return; }
    try {
      const rows = pastedRows(), p = ['EN', 'AR'].map(L => { const c = buildConfig(rows, L); return L + ' ' + (c.metasession || '?') + ' · ' + (c.questions.rows.length || 0) + ' question(s)' + (c.errors.length ? ' · ✗ ' + c.errors.length + ' problem(s)' : ' ✓'); });
      h.textContent = p.join('   |   ');
    } catch (e) { h.textContent = '⚠ ' + e.message; }
  };
  try { pasteEl.value = localStorage.getItem('nsb:paste') || ''; pasteInfo(); } catch (e) {}
  const pasteSave = () => { try { localStorage.setItem('nsb:paste', pasteEl.value); } catch (e) {} window.__nsRows = null; pasteInfo(); };
  pasteEl.addEventListener('input', pasteSave); pasteEl.addEventListener('blur', pasteSave);
  R('#pclr').onclick = () => { pasteEl.value = ''; pasteSave(); };
  R('#ptpl').onclick = () => { pasteEl.value = FIELDS.map((f, i) => f + '\t' + (/[\n\t]/.test(HINTS[i]) ? '"' + HINTS[i] + '"' : HINTS[i])).join('\n') + '\n'; pasteSave(); log('template filled in - replace each value with the real one (labels are optional: you can paste values only, in this order)'); };
  let MODE = 'link'; try { MODE = localStorage.getItem('nsb:mode') || 'link'; } catch (e) {}
  const setMode = m => { MODE = m; try { localStorage.setItem('nsb:mode', m); } catch (e) {} window.__nsRows = null;
    R('#m_link').classList.toggle('on', m === 'link'); R('#m_paste').classList.toggle('on', m === 'paste');
    R('#p_link').style.display = m === 'link' ? '' : 'none'; R('#p_paste').style.display = m === 'paste' ? '' : 'none';
    R('#load').disabled = false; };
  R('#m_link').onclick = () => setMode('link'); R('#m_paste').onclick = () => setMode('paste'); setMode(MODE);

  // ---------- sheet ----------
  function loadSheet(url) {
    const m = String(url).match(/\/d\/([\w-]+)/); if (!m) throw new Error('not a Google Sheets link');
    const gid = (String(url).match(/gid=(\d+)/) || [])[1] || '0';
    try { localStorage.setItem('nsb:sheet', url); } catch (e) {}
    return new Promise((resolve, reject) => {
      const cb = '__nsgv' + Date.now(); const s = document.createElement('script');
      const done = () => { delete W[cb]; s.remove(); clearTimeout(t); };
      const t = setTimeout(() => { done(); reject(new Error('sheet did not answer (is it shared / are you signed in to Google?)')); }, 20000);
      W[cb] = d => { done(); if (d.status !== 'ok') return reject(new Error('sheet error: ' + JSON.stringify(d.errors || d.status))); resolve(rowsFromGviz(d)); };
      s.onerror = () => { done(); reject(new Error('could not load the sheet (blocked?)')); };
      s.src = 'https://docs.google.com/spreadsheets/d/' + m[1] + '/gviz/tq?gid=' + gid + '&headers=0&tqx=out:json;responseHandler:' + cb;
      document.head.appendChild(s);
    });
  }

  // ---------- page helpers ----------
  const TITLE_RE = /^(Session \d+|الحصة [^:]+):/;
  const titleEl = () => $$('h1,h2').find(h => TITLE_RE.test(txt(h)));
  async function openTab(name) {
    const t = await waitFor(() => { const b = byText('[role=tab]', name); return b && !b.disabled && b; }, 30000, 'tab ' + name);
    if (t.getAttribute('aria-selected') === 'true') return;
    t.click(); await sleep(1200);
  }
  async function currentSessionIs(id) {
    let q = null;
    for (let i = 0; i < 40; i++) { q = byText('[role=tab]', 'Question Import'); if (q && !q.disabled && !/Opening\.\.\.|Working\.\.\./.test(document.body.innerText)) break; await sleep(1000); }
    if (!q || q.disabled) return false;
    await openTab('Question Import');
    let ok = false;
    for (let i = 0; i < 20 && !ok; i++) { ok = new RegExp('·\\s*' + id).test(document.body.innerText); if (!ok) await sleep(1000); }
    await openTab('Build Session');
    return ok;
  }
  async function openSession(id) {
    await openTab('Build Session');
    const fresh = () => $$('input').find(i => vis(i) && /new metasession/i.test(i.placeholder || ''));
    await waitFor(() => fresh() || byText('button', 'More'), 30000, 'start screen or More button');
    if (!fresh()) {
      byText('button', 'More').click(); await sleep(600);
      const item = await waitFor(() => $$('button,[role=menuitem]').find(e => vis(e) && /^Change session/.test(txt(e))), 8000, 'Change session menu item');
      item.click(); await sleep(800);
    }
    const inp = await waitFor(() => fresh() || $$('input').find(i => vis(i) && /Metasession/i.test((i.closest('div,label') || {}).innerText || '')), 8000, 'metasession input');
    setVal(inp, id); await sleep(400);
    (await waitFor(() => $$('button').find(b => vis(b) && /^Open (\d+ Sessions?|Session)$/.test(txt(b)) && !b.disabled), 15000, 'Open Session button')).click();
    const t0 = Date.now();
    while (Date.now() - t0 < 25000) { const b = byText('button', 'Open This One Only'); if (b) { b.click(); break; } await sleep(400); }
    await waitFor(() => titleEl() && !/Opening\.\.\.|Working\.\.\./.test(document.body.innerText), 240000, 'session ' + id + ' to load');
    await sleep(3000);
    if (!(await currentSessionIs(id))) throw new Error('The opened session is not ' + id + ' - stopped before touching anything');
  }
  // reads the open session's own header ("... · 33 items · 8 sections"); never the source session's count shown on the Insert tab
  const itemsCount = () => { const h = titleEl(); const t = h && h.parentElement ? h.parentElement.innerText : ''; const m = t.match(/(\d+)\s+items?\b/i); return m ? +m[1] : null; };
  const isSaving = () => /\bSaving\b/i.test(document.body.innerText);
  async function waitSaved() {
    const t0 = Date.now();
    while (Date.now() - t0 < 3000 && !isSaving()) await sleep(150);
    while (Date.now() - t0 < 60000 && isSaving()) await sleep(250);
    await sleep(800);
  }
  // quiet = not saving and item count unchanged for `ms`
  async function waitStable(ms = 2000) {
    let last = itemsCount(), since = Date.now(); const t0 = Date.now();
    while (Date.now() - t0 < 30000) {
      await sleep(250); const c = itemsCount();
      if (isSaving() || c !== last) { last = c; since = Date.now(); }
      else if (Date.now() - since >= ms) return;
    }
  }
  const sectionInput = () => $$('input').find(i => vis(i) && /QMS Section ID/i.test(i.placeholder || ''));
  const SEL = 'select.qms-section-card__type-select';
  const cardSelect = id => $$(SEL).find(s => { let p = s.parentElement; while (p && p !== document.body) { if ($$(SEL, p).length > 1) return false; if (txt(p).includes(id)) return true; p = p.parentElement; } return false; });
  async function addSection(id) {
    if (cardSelect(id)) return false;
    // the page clears the id box a moment after a previous "Added ..." - keep re-typing the id until Add is enabled
    let btn = null; const t0 = Date.now();
    while (!btn && Date.now() - t0 < 60000) {
      const inp = sectionInput();
      if (inp && inp.value !== id) { setVal(inp, id); await sleep(500); }
      btn = $$('button').find(b => vis(b) && txt(b) === 'Add' && !b.disabled);
      if (!btn) await sleep(500);
    }
    if (!btn) throw new Error('Add button stayed disabled for section ' + id + ' - is the id correct?');
    S.what = 'section ' + id; btn.click();
    await waitFor(() => cardSelect(id) || /does not match|not found|already/i.test((document.body.innerText.match(/Add by 12-digit[\s\S]{0,200}/) || [''])[0]), 120000, 'section ' + id);
    if (!cardSelect(id)) throw new Error('Section ' + id + ' was rejected');
    await waitSaved(); return true;
  }
  const typesOk = map => Object.entries(map).every(([id, t]) => cardSelect(id) && cardSelect(id).value === t);
  async function ensureTypes(map) {
    if (typesOk(map)) return; // fast path: nothing to do, no waiting
    for (let round = 0; round < 5; round++) {
      for (const [id, type] of Object.entries(map)) {
        const sel = cardSelect(id); if (!sel) throw new Error('section card ' + id + ' not found');
        if (sel.value !== type) { setVal(sel, type); await waitSaved(); }
      }
      await waitSaved();
      if (typesOk(map)) return;
    }
    throw new Error('could not keep the section types: ' + Object.entries(map).map(([id, t]) => id + '=' + (cardSelect(id) || {}).value + '(want ' + t + ')').join(' '));
  }
  async function verifyTypesAfterRoundTrip(map) {
    await openTab('Insert old Session'); await openTab('Build Session'); await sleep(1500);
    if (!typesOk(map)) { log('  ⚠ types reverted, fixing again'); await ensureTypes(map); }
  }

  // ---------- source sessions (Insert old Session) ----------
  // The tab now holds several source sessions at once (one tab each, all kept in the DOM, only the active one visible).
  const activePage = () => $$('.insert-session-page').find(vis) || document;
  const srcTab = id => $$('.insert-source-tab').find(t => txt(t).includes(id));
  const pickerInput = () => $$('input').find(i => vis(i) && /12-digit|source metasession/i.test(i.placeholder || ''));
  const loaded = id => { const p = activePage(); return new RegExp('SOURCE SESSION\\s+' + id).test(p.innerText || '') && $$('.insert-slide-section', p).length; };
  // opens every missing old session in ONE go ("Open N Sessions") and waits until all their tabs are ready
  async function openSources(ids) {
    ids = [...new Set(ids)];
    await openTab('Insert old Session');
    const missing = ids.filter(id => !srcTab(id));
    if (missing.length) {
      await waitFor(() => $$('.insert-source-tab').length || pickerInput() || /SOURCE SESSION/i.test(document.body.innerText), 60000, 'Insert tab');
      if (!pickerInput()) { const add = await waitFor(() => $$('button').find(b => vis(b) && /Another session/i.test(txt(b))), 15000, '+ Another session button'); add.click(); await sleep(1000); }
      const inp = await waitFor(pickerInput, 10000, 'source input');
      setVal(inp, missing.join(', ')); await sleep(500);
      (await waitFor(() => $$('button').find(b => vis(b) && /^Open (\d+ Sessions?|Session)$/.test(txt(b)) && !b.disabled), 10000, 'Open Sessions button')).click();
      log('  opening ' + missing.length + ' old session(s) at once...');
    }
    await waitFor(() => ids.every(id => { const t = srcTab(id); return t && /--(ready|error)/.test(t.className); }), 300000, 'old sessions to load');
    const bad = ids.filter(id => /--error/.test(srcTab(id).className));
    if (bad.length) throw new Error('source session ' + bad.join(',') + ' could not be opened (not exported?)');
  }
  // makes one (already opened) old session the visible one
  async function openSource(oldId) {
    await openSources([oldId]);
    const t = srcTab(oldId);
    if (!/--active/.test(t.className) || !loaded(oldId)) { (t.querySelector('.insert-source-tab__main') || t).click(); await sleep(600); }
    await waitFor(() => loaded(oldId), 120000, 'source session ' + oldId);
    await sleep(1000);
  }
  const groups = () => $$('.insert-slide-section', activePage());
  const recapGroup = () => groups().find(s => /^(Recap|ملخص)/.test(txt(s)));
  const dlgOf = () => $$('[role=dialog]').find(d => vis(d) && /Add (\d+ items?|slide)/i.test(txt(d)));
  const cardId = c => (txt(c).match(/\d{12}/) || [''])[0];
  const isAdded = c => /\bAdded\b/.test(txt(c));
  // resolves the spec to cards; never throws - reports missing numbers
  function resolveCards(spec) {
    const rg = recapGroup();
    const lesson = groups().filter(g => g !== rg && !/^No section/i.test(txt(g)));
    const iCards = lesson.flatMap(g => $$('.insert-session-slide-card', g).filter(c => /^Instructional/.test(txt(c))));
    const rAll = rg ? $$('.insert-session-slide-card', rg) : [];
    const rCards = rAll.slice(0, Math.max(0, rAll.length - 1));
    const picks = [], missing = [];
    const iNums = spec.Istar ? iCards.map((_, i) => i + 1) : spec.I;
    const rNums = spec.Rstar ? rCards.map((_, i) => i + 1) : spec.R;
    for (const n of iNums) iCards[n - 1] ? picks.push({ k: 'I' + n, c: iCards[n - 1], id: cardId(iCards[n - 1]) }) : missing.push('I' + n);
    for (const n of rNums) rCards[n - 1] ? picks.push({ k: 'R' + n, c: rCards[n - 1], id: cardId(rCards[n - 1]) }) : missing.push('R' + n);
    return { picks, missing, iTotal: iCards.length, rTotal: rCards.length };
  }
  async function addSlides(spec, destId, pos) {
    await waitFor(() => groups().length, 20000, 'source groups');
    const r = resolveCards(spec);
    if (r.missing.length) throw new Error('slide(s) ' + r.missing.join(',') + ' do not exist (old session has ' + r.iTotal + ' instruction / ' + r.rTotal + ' usable recap)');
    log('    chosen (' + r.picks.length + '): ' + r.picks.map(p => p.k + '=' + p.id).join(' '));
    const take = r.picks.filter(p => !isAdded(p.c));
    if (!take.length) { log('  ✓ already in the session (' + r.picks.length + ' slide(s)) - skipped'); return 0; }
    if (take.length < r.picks.length) log('  ' + (r.picks.length - take.length) + ' of them already in the session - adding only the missing ' + take.length);
    await waitStable();
    const before = itemsCount();
    for (const p of take) { p.c.scrollIntoView({ block: 'center' }); await sleep(200); p.c.querySelector('.insert-session-slide-card__head').click(); await sleep(250); }
    $$('.insert-session-sidebar button', activePage()).find(b => txt(b) === 'Add Selected').click(); await sleep(1200);
    const d = await waitFor(dlgOf, 8000, 'Add dialog');
    const sel = $$('select', d)[0]; setVal(sel, destId); await sleep(500);
    if (sel.value !== destId) throw new Error('destination not set');
    const want = $$('button', d).find(b => new RegExp(pos === 'begin' ? '^At the beginning' : '^At the end').test(txt(b))); if (want) want.click();
    await sleep(400);
    $$('button', d).find(b => /^Add (Slide|\d+ Items?)$/i.test(txt(b))).click();
    await waitFor(() => !dlgOf() || /No items were added|Session changed/.test(txt(dlgOf())), 60000, 'slides to be added');
    if (dlgOf()) { const m = txt(dlgOf()); const i = Math.max(m.indexOf('No items'), m.indexOf('Session changed')); $$('button', dlgOf()).find(b => txt(b) === 'Cancel')?.click(); throw new Error('add failed: ' + m.slice(i, i + 120)); }
    await waitSaved();
    const after = itemsCount();
    log('  added ' + take.length + ' slide(s)' + (pos === 'begin' ? ' (at beginning)' : '') + (before != null && after != null ? ' [items ' + before + ' → ' + after + (after - before === take.length ? ' ✓' : ' ⚠ expected +' + take.length) + ']' : ''));
    return take.length;
  }

  // ---------- exam + compile ----------
  async function createExam(tempId, title, duration) {
    await openTab('Question Import');
    const dlg = () => $$('[role=dialog]').find(d => vis(d) && /Session Exam/.test(txt(d)));
    for (let attempt = 1; attempt <= 3; attempt++) {
      const ex = await waitFor(() => byText('button', 'Exam'), 20000, 'Exam button'); ex.scrollIntoView({ block: 'center' }); await sleep(200); ex.click(); await sleep(1200);
      const d = await waitFor(dlg, 8000, 'Exam dialog');
      const [sel, , titleIn, durIn] = $$('select,input', d);
      if (sel.value === tempId && titleIn.value === title && (!duration || !durIn || durIn.value === duration)) {
        $$('button', d).find(b => txt(b) === 'Cancel')?.click(); await sleep(400);
        log('  ✓ exam already set ("' + title + '") - skipped'); return 'existing';
      }
      if (sel.value !== tempId) { setVal(sel, tempId); await sleep(600); }
      if (titleIn.value !== title) { setVal(titleIn, title); await sleep(500); }
      if (duration && durIn && durIn.value !== duration) { setVal(durIn, duration); await sleep(250); }
      if (sel.value !== tempId || titleIn.value !== title) throw new Error('exam fields did not stick');
      const save = $$('button', d).find(b => txt(b) === 'Save Exam');
      if (save.disabled) throw new Error('Save Exam is disabled');
      await waitStable(1500);
      save.click();
      try { await waitFor(() => !dlg() || /Session changed before/.test(txt(dlg())), 20000, 'exam dialog to close'); } catch (e) { if (e.message === 'STOPPED') throw e; }
      if (!dlg()) { await waitSaved(); log('  exam saved: "' + title + '" -> ' + tempId); return 'saved'; }
      log('  ⚠ exam save refused (' + txt(dlg()).slice(-90) + ') - retry ' + attempt);
      $$('button', dlg()).find(b => txt(b) === 'Cancel')?.click();
      await sleep(12000);
    }
    throw new Error('exam could not be saved after 3 tries');
  }
  async function clickCompile(ids) {
    await openTab('Build Session'); await sleep(1200);
    let n = 0;
    for (const id of ids) {
      const head = $$('.session-items-scroll *').filter(e => new RegExp('QMS ' + id).test(txt(e)) && txt(e).length < 140 && $$('button', e).some(b => txt(b) === 'Compile Preview All')).pop();
      const b = head && $$('button', head).find(b => txt(b) === 'Compile Preview All');
      if (b && b.disabled) log('  ✓ Compile for section ' + id + ' is disabled (already compiling / compiled) - skipped'); else if (b) { b.click(); n++; await sleep(1500); } else log('  ⚠ Compile button not found for section ' + id);
    }
    return n;
  }

  // ---------- checkpoints (survive a page reload) ----------
  const ckKey = id => 'nsb:ck:' + id;
  const ckGet = id => { try { return JSON.parse(localStorage.getItem(ckKey(id)) || '{}'); } catch (e) { return {}; } };
  const ckSet = (id, o) => { try { localStorage.setItem(ckKey(id), JSON.stringify(o)); } catch (e) {} };

  // ---------- preflight: read-only check of every mapping against the real old sessions ----------
  async function preflight(cfg) {
    const problems = [], rows = [];
    try { await openSources(cfg.recap.map(m => m.old)); } catch (e) { if (e.message === 'STOPPED') throw e; problems.push(e.message); }
    for (const m of cfg.recap) {
      try {
        await openSource(m.old); await waitFor(() => groups().length, 20000, 'source groups');
        const r = resolveCards(m);
        const added = r.picks.filter(p => isAdded(p.c)).length;
        rows.push({ m, total: r.picks.length, added });
        log('  ' + m.old + ': ' + fmtSpec(m) + ' → ' + r.picks.length + ' slide(s)' + (added ? ' (' + added + ' already in session)' : '') + '  [source has ' + r.iTotal + ' instruction, ' + r.rTotal + ' recap]');
        if (r.missing.length) problems.push(m.old + ': slide(s) ' + r.missing.join(',') + ' do not exist (source has ' + r.iTotal + ' instruction / ' + r.rTotal + ' usable recap)');
      } catch (e) { if (e.message === 'STOPPED') throw e; problems.push(m.old + ': ' + e.message); }
    }
    return { problems, rows };
  }

  // ---------- sections: refresh (outside the session) ----------
  const cardEl = id => { let p = cardSelect(id); while (p && p !== document.body) { if ($$(SEL, p).length > 1) return null; if (p.querySelector('[aria-label="Refresh section"]')) return p; p = p.parentElement; } return null; };
  // the refresh opens "Apply QMS Section update? Questions: a → b" - applied unless it would lower the question count
  const updateDlg = () => $$('[role=dialog]').find(d => vis(d) && /Apply QMS Section update\?/.test(txt(d)));
  async function refreshSections(ids) {
    await openTab('Build Session'); await sleep(600); let n = 0;
    for (const id of ids) {
      const el = cardEl(id), b = el && el.querySelector('[aria-label="Refresh section"]');
      if (!b) { log('  ⚠ refresh button not found for section ' + id); continue; }
      b.scrollIntoView({ block: 'center' }); await sleep(200); b.click(); n++;
      await sleep(1200);
      const t0 = Date.now(); let handled = false;
      while (Date.now() - t0 < 60000) {
        const d = updateDlg();
        if (d) {
          const m = txt(d).match(/Questions:\s*(\d+)\s*→\s*(\d+)/);
          if (m && +m[2] < +m[1]) { $$('button', d).find(x => txt(x) === 'Cancel')?.click(); throw new Error('refreshing section ' + id + ' would lower its questions (' + m[1] + ' → ' + m[2] + ') - left unchanged, please check it'); }
          $$('button', d).find(x => txt(x) === 'Apply').click(); handled = true;
          log('  ✓ section ' + id + ' updated' + (m ? ' (questions ' + m[1] + ' → ' + m[2] + ')' : '')); await sleep(800); break;
        }
        if (!b.disabled && Date.now() - t0 > 4000) break; // no update dialog: nothing changed in this section
        await sleep(300);
      }
      if (!handled) log('  ✓ section ' + id + ' is already up to date');
      await waitSaved();
    }
    return n;
  }

  // ---------- questions: Import Ordered List -> Add Prepared ----------
  const importDlg = () => $$('[role=dialog]').find(d => vis(d) && /Ordered QMS import/i.test(txt(d)));
  // ---------- arrange: put each imported question after its slide ("after slide" = N-th slide tile, counted over the slides only)
  // New Arrange dialog: tiles are selected by click, dropped on the "gap" between tiles, and the page is locked ("temporarily unavailable")
  // while it saves after every move - so every group of questions that belongs after the same slide is moved in ONE drag.
  // A multi-part question shows as several tiles (id.01, id.02 ...); all its parts travel together.
  const arrDlg = () => $$('[role=dialog]').find(d => vis(d) && /Arrange Slides/.test(txt(d)));
  const arrBusy = () => { const d = arrDlg(); return !!d && /temporarily unavailable/i.test(txt(d)); };
  const arrSettle = async () => { await sleep(600); const t0 = Date.now(); while (arrBusy() && Date.now() - t0 < 90000) await sleep(500); await sleep(800); };
  const arrSelN = () => { const d = arrDlg(); const m = d ? txt(d).match(/(\d+) selected/) : null; return m ? +m[1] : 0; };
  const arrClear = async () => { await arrSettle(); for (let i = 0; i < 4 && arrSelN(); i++) { const b = $$('button', arrDlg()).find(x => vis(x) && txt(x) === 'Clear'); if (b) b.click(); await sleep(900); await arrSettle(); } };
  async function dragToGap(src, gap) {
    const dt = new DataTransfer(); dt.setData('text/plain', 'x');
    const ev = (t, el) => { const r = el.getBoundingClientRect(), x = r.left + r.width / 2, y = r.top + r.height / 2; return new DragEvent(t, { bubbles: true, cancelable: true, composed: true, dataTransfer: dt, clientX: x, clientY: y, screenX: x, screenY: y }); };
    src.dispatchEvent(ev('dragstart', src)); await sleep(400);
    gap.dispatchEvent(ev('dragenter', gap)); gap.dispatchEvent(ev('dragover', gap)); await sleep(400);
    gap.dispatchEvent(ev('drop', gap)); src.dispatchEvent(ev('dragend', gap));
  }
  async function arrangeQuestions(rowsQ) {
    const want = rowsQ.filter(r => /\d/.test(r.after || '')); if (!want.length) { log('  arrange: no "after slide" values - skipped'); return 0; }
    await openTab('Build Session'); await sleep(600);
    const btn = $('.session-outline-arrange') || $('[aria-label="Arrange slides"]'); if (!btn) throw new Error('Arrange button not found');
    btn.scrollIntoView({ block: 'center' }); await sleep(200); btn.click(); await waitFor(() => arrDlg(), 15000, 'Arrange dialog'); await sleep(1200);
    const lab = t => (txt(t).match(/\d{12}(\.\d+)?/) || [''])[0];
    const tiles = () => $$('.session-arrange-tile', arrDlg()), byLab = l => tiles().find(t => lab(t) === l), slidesNow = () => tiles().filter(t => !lab(t));
    const railTiles = t => $$('.session-arrange-tile', t.closest('.session-arrange-rail'));
    const all = tiles().map(lab).filter(Boolean), groups = {};
    for (const r of want) { const n = +r.after.match(/\d+/)[0]; const parts = all.filter(l => l.slice(0, 12) === r.id); if (!parts.length) log('  ⚠ question ' + r.id + ' not found in Arrange'); (groups[n] = groups[n] || []).push(...parts); }
    const groupOk = (n, labels) => { const a = slidesNow()[n - 1]; if (!a) return false; const rt = railTiles(a), i = rt.indexOf(a); return labels.every((l, k) => rt[i + 1 + k] && lab(rt[i + 1 + k]) === l); };
    let moved = 0;
    try {
      for (const n of Object.keys(groups).map(Number).sort((a, b) => a - b)) {
        const labels = groups[n]; if (!labels.length) continue;
        if (!slidesNow()[n - 1]) { log('  ⚠ no slide number ' + n + ' - its questions are left where they are'); continue; }
        if (groupOk(n, labels)) continue;
        await arrClear();
        for (const l of labels) { const t = byLab(l); t.scrollIntoView({ block: 'center' }); await sleep(150); t.click(); await sleep(300); }
        if (arrSelN() !== labels.length) throw new Error('selection mismatch for slide ' + n + ': selected ' + arrSelN() + ' of ' + labels.length);
        const a = slidesNow()[n - 1], idx = railTiles(a).indexOf(a);
        const gap = $('.session-arrange-gap[data-testid$="-' + (idx + 1) + '"]', a.closest('.session-arrange-rail')); if (!gap) throw new Error('drop gap not found after slide ' + n);
        await dragToGap(byLab(labels[0]), gap);
        await waitFor(() => groupOk(n, labels), 40000, 'questions to move after slide ' + n).catch(() => { throw new Error('could not move the questions after slide ' + n); });
        moved += labels.length; await arrSettle();
      }
      await arrClear();
    } finally {
      await arrSettle(); const x = $('.session-arrange-close', arrDlg() || document); x && x.click(); await sleep(600);
    }
    await waitSaved();
    log('  ✓ arranged: ' + moved + ' tile(s) moved after their slides');
    return moved;
  }

  async function importQuestions(rowsQ) {
    await openTab('Build Session'); await sleep(600); const before = itemsCount();
    await openTab('Question Import');
    (await waitFor(() => byText('button', 'Import Ordered List'), 20000, 'Import Ordered List button')).click();
    const d = await waitFor(importDlg, 10000, 'Import Ordered List dialog');
    const T = String.fromCharCode(9), N = String.fromCharCode(10);
    const dt = new DataTransfer(); dt.setData('text/plain', rowsQ.map(r => [r.id, r.role, r.section].join(T)).join(N));
    const grid = d.querySelector('.gsheet__grid'); await sleep(300);
    (grid.querySelector('td,th') || grid).dispatchEvent(new ClipboardEvent('paste', { clipboardData: dt, bubbles: true, cancelable: true }));
    await sleep(600); d.querySelector('.question-sheet__paste-apply').click(); await sleep(1800);
    const rowEls = () => $$('.question-sheet__row', d);
    // the role / section selects are checked (and fixed if the paste did not set them)
    rowEls().forEach((el, i) => { const [roleSel, secSel] = $$('select', el); const r = rowsQ[i]; if (!r) return;
      if (roleSel && roleSel.value !== r.role) setVal(roleSel, r.role);
      if (secSel && secSel.value !== r.section) setVal(secSel, r.section); });
    await sleep(800);
    const bad = $$('.question-sheet__row--invalid', d).map(el => ((txt(el.querySelector('.question-sheet__row-index,td,th')) || '?') + ': ' + txt(el.querySelector('.question-sheet__errors')))).concat($$('.question-sheet__errors', d).filter(e => !e.closest('.question-sheet__row')).map(e => txt(e)));
    const count = rowEls().length;
    if (count !== rowsQ.length) bad.push('dialog has ' + count + ' row(s) but the CSV has ' + rowsQ.length);
    if (bad.length) {
      log('  ✗ the import list has errors (' + bad.length + ') - nothing imported:'); bad.slice(0, 8).forEach(m => log('      ' + m));
      $$('button', d).find(b => txt(b) === 'Cancel')?.click(); await sleep(500);
      throw new Error('Import Ordered List reported errors - fix the CSV / sections and run again');
    }
    log('  ✓ ' + count + ' row(s) applied, no errors');
    await waitStable(1000);
    $$('button', d).find(b => txt(b) === 'Import questions').click();
    await waitFor(() => !importDlg(), 60000, 'import dialog to close');
    await waitSaved();
    // the import adds the questions straight into the session; "Add Prepared (n)" is only pressed if the page still shows some waiting
    await sleep(1500);
    const prep = () => { const b = $$('button').find(x => vis(x) && /^Add Prepared \(\d+\)/.test(txt(x))); return b ? { b, n: +txt(b).match(/\((\d+)\)/)[1] } : null; };
    const pr = prep();
    if (pr && pr.n > 0) { log('  ' + pr.n + ' question(s) waiting - adding them'); pr.b.click(); await waitFor(() => { const x = prep(); return !x || x.n === 0; }, 90000, 'prepared questions to be added'); await waitSaved(); }
    await openTab('Build Session'); await sleep(800);
    const after = itemsCount();
    log('  ✓ ' + rowsQ.length + ' question(s) imported' + (before != null && after != null ? ' [items ' + before + ' → ' + after + (after - before === rowsQ.length ? ' ✓' : after - before > rowsQ.length ? ' ✓ (multi-part questions add extra items)' : ' ⚠ expected at least +' + rowsQ.length) + ']' : ''));
    return rowsQ.length;
  }

  // ---------- new slides from a Google Slides deck (everything is built in - no separate Bridge userscript) ----------
  const bridge = (op, data, ms) => {
    if (!NSB_BR) return Promise.reject(new Error('the built-in bridge is not ready on this page'));
    return Promise.race([NSB_BR(op, Object.assign({}, data, { ms })), new Promise((_, rej) => setTimeout(() => rej(new Error('no answer (' + op + ')')), (ms || 60000) + 5000))]);
  };
  const pickPptx = () => new Promise((res, rej) => {
    const d = document.createElement('div');
    d.style.cssText = 'position:fixed;inset:0;z-index:2147483647;background:#0008;display:flex;align-items:center;justify-content:center;font:14px sans-serif';
    d.innerHTML = '<div style="background:#fff;color:#111;padding:20px 24px;border-radius:10px;max-width:380px;text-align:center"><p style="margin:0 0 12px">Could not read the deck automatically.<br>Download it from Google Slides as <b>.pptx</b> and choose the file:</p><input type="file" accept=".pptx" style="margin-bottom:12px"><br><button style="padding:6px 14px">Cancel</button></div>';
    document.body.appendChild(d);
    const f = d.querySelector('input'), done = () => d.remove();
    f.onchange = async () => { if (!f.files[0]) return; try { const buf = await f.files[0].arrayBuffer(); done(); res(buf); } catch (e) { done(); rej(e); } };
    d.querySelector('button').onclick = () => { done(); rej(new Error('cancelled - no deck file chosen')); };
  });
  const DECK_FILES = n => n === 'ppt/presentation.xml' || n === 'ppt/_rels/presentation.xml.rels' || /^ppt\/slides\/slide\d+\.xml$/.test(n);
  async function unzipDeck(buf) { const zip = await JSZip.loadAsync(buf), out = {}; for (const n of Object.keys(zip.files)) if (DECK_FILES(n)) out[n] = await zip.files[n].async('string'); return out; }
  const extCall = (op, data, ms) => new Promise((res, rej) => {
    const id = 'e' + Date.now() + Math.random().toString(16).slice(2), off = () => W.removeEventListener('message', h);
    const to = setTimeout(() => { off(); rej(new Error('no answer')); }, ms);
    const h = e => { const m = e.data; if (!m || m.src !== 'nsb-ext' || m.id !== id) return; clearTimeout(to); off(); m.ok ? res(m.data) : rej(new Error(m.error || 'extension error')); };
    W.addEventListener('message', h); W.postMessage(Object.assign({ src: 'nsb-main-ext', id, op }, data), '*');
  });
  async function loadDeckFiles(id) {
    // 1) the "Deck Reader" Chrome extension (most reliable)
    let hasExt = false; try { await extCall('ext-ping', {}, 1500); hasExt = true; } catch (e) {}
    if (hasExt) {
      try { const r = await extCall('ext-pptx', { docId: id }, 60000); const bin = atob(r.b64), u = new Uint8Array(bin.length); for (let i = 0; i < bin.length; i++) u[i] = bin.charCodeAt(i); return await unzipDeck(u.buffer); }
      catch (e) { log('  ⚠ Deck Reader extension: ' + e.message); }
    } else log('  (Deck Reader extension not installed - trying the built-in downloader)');
    // 2) the built-in downloader (Google Slides tab / XHR)
    try { return await bridge('pptx', { docId: id }, 50000); } catch (e) { log('  ⚠ ' + e.message); }
    // 3) last resort: choose the .pptx file by hand
    log('  → choose the deck as a .pptx file (Google Slides: File > Download > Microsoft PowerPoint)');
    return await unzipDeck(await pickPptx());
  }
  const deckIdOf = link => { const m = String(link || '').match(/\/d\/([\w-]{20,})/) || String(link || '').trim().match(/^([\w-]{25,})$/); return m && m[1]; };
  const deckLink = opts => ((opts && opts.deck) || '').trim();
  window.__nsDeckCache = window.__nsDeckCache || {};
  async function loadDeckPlan(link, lang) {
    const id = deckIdOf(link); if (!id) throw new Error('the Google Slides link is not valid (it should contain /presentation/d/<id>)');
    let c = window.__nsDeckCache[id];
    if (!c || Date.now() - c.t > 3 * 60 * 1000) { log('reading the Google Slides deck...'); const files = await loadDeckFiles(id);
      c = window.__nsDeckCache[id] = { t: Date.now(), deck: NS_DECK.deckFromFiles(files) }; }
    const plan = NS_DECK.sectionsFor(c.deck, lang.toLowerCase());
    plan.warnings.forEach(w => log('  ⚠ deck: ' + w));
    if (plan.errors.length) { plan.errors.forEach(e => log('  ✗ deck: ' + e)); throw new Error('the Google Slides deck has ' + plan.errors.length + ' problem(s) - fix them first, nothing was touched'); }
    if (!plan.sections.length) throw new Error('the deck has no section slide for ' + lang + ' (a slide saying "Section 1", or a {section} slide)');
    log('deck: ' + plan.sections.length + ' section(s): ' + plan.sections.map(s => (s.title ? '"' + s.title + '"' : 'Section ' + s.idx) + ' (' + s.slides.length + ' slide' + (s.slides.length === 1 ? '' : 's') + ')').join(' · '));
    const imgs = plan.sections.reduce((a, s) => a + s.slides.reduce((b, sl) => b + sl.blocks.filter(x => x.type === 'image').length, 0), 0);
    if (imgs) log('  deck: ' + imgs + ' image(s) will be created as Image Placeholder widgets (the Drive link goes into "Image link", the note into "Graphic Note") - add the real image from there');
    return plan;
  }
  const lsGet = (k, d) => { try { return JSON.parse(localStorage.getItem(k) || 'null') || d; } catch (e) { return d; } };
  const lsSet = (k, v) => { try { localStorage.setItem(k, JSON.stringify(v)); } catch (e) {} };
  const API = '/session-authoring-tool/api/';
  async function apiJson(path, body, ms) {
    const ctl = new AbortController(), to = setTimeout(() => ctl.abort(), ms || 240000);
    S.what = 'the server (' + path.split('?')[0] + ')'; S.last = Date.now();
    try {
      const r = await fetch(API + path, body === undefined ? { credentials: 'include', signal: ctl.signal } : { method: 'POST', headers: { 'Content-Type': 'application/json' }, credentials: 'include', body: JSON.stringify(body), signal: ctl.signal });
      const t = await r.text(); let j = {}; try { j = JSON.parse(t); } catch (e) {}
      return { st: r.status, j, t };
    } finally { clearTimeout(to); }
  }
  const getSessionJson = async id => { const r = await apiJson('new-session?session_id=' + id); if (r.st !== 200 || !r.j) throw new Error('could not read the session from the server (HTTP ' + r.st + ')'); return r.j.session || r.j; };
  /** dry-run report: deck + QMS tab status (read-only) */
  async function reportDeck(plan, cfg) {
    try { const p = await bridge('ping', {}, 2500); log('bridge: ✓ installed (v' + p.bridge + ') · QMS tab: ' + (p.qmsReady ? '✓ ready' : p.qms ? '⚠ open but not loaded yet' : '✗ not found (open https://qms.nagwa.com/sections)')); }
    catch (e) { log('  ✗ ' + e.message); }
    // every slide of the deck for this language: its blocks and the layout the script would propose
    try {
      plan.sections.slice().sort((a, b) => a.idx - b.idx).forEach(sec => {
        log('  Section ' + sec.idx + (sec.title ? ' "' + sec.title + '"' : '') + ': ' + sec.slides.length + ' slide(s)');
        sec.slides.forEach(sl => {
          const lay = NS_DECK.proposeLayout(sl.blocks), rows = lay.rows.map(r => '[' + r.cells.map(c => c == null ? '·' : (c + 1)).join(' | ') + ']').join(' ');
          log('    slide ' + sl.n + ' - ' + sl.blocks.length + ' block(s), layout ' + (NS_DECK.singleColumn && lay.rows.every(r => r.cols === 1) ? 'single column' : rows));
          sl.blocks.forEach((b, i) => log('       ' + (i + 1) + '. ' + NS_DECK.blockLabel(b)));
        });
      });
    } catch (e) { log('  (could not list the slides: ' + e.message + ')'); }
  }
  const sectionTitle = async id => { const r = await bridge('qms', { job: { type: 'getSection', sectionId: id }, ms: 40000 }, 45000); return r && r.title ? String(r.title).trim() : null; };
  const normT = t => String(t || '').replace(/\s+/g, ' ').trim().toLowerCase();
  /** checks (through the open QMS tab) that each id is really the section with the written name; returns the problems */
  async function checkTitles(pairs) {
    const bad = []; let unknown = 0;
    for (const p of pairs) { let t = null; try { t = await sectionTitle(p.id); } catch (e) { bad.push('section ' + p.id + ' could not be read from QMS (' + e.message + ')'); continue; } if (t == null) { unknown++; continue; } if (normT(t) !== normT(p.name)) bad.push('section ' + p.id + ' is called "' + t + '" in QMS but the sheet says "' + p.name + '"'); }
    if (unknown) log('  (QMS did not return the title of ' + unknown + ' section(s) - name check skipped for them)');
    return bad;
  }
  const qmsReadyOrThrow = async () => { const p = await bridge('ping', {}, 2500); if (!p.qmsReady) throw new Error(p.qms ? 'the QMS tab is open but has not loaded yet - wait for its table, then run again' : 'open https://qms.nagwa.com/sections in another tab (signed in) and keep it open, then run again'); };
  /** creates the sections that have a name but no id (grade / term / subject come from the session itself); an Arabic section is linked to the English one in the same position */
  async function createNewSections(cfg, lang, rows) {
    const titles = cfg.newTitles, key = 'nsb:newsec:' + cfg.metasession + ':' + lang, L = lang === 'AR' ? 'Ar' : 'En';
    await qmsReadyOrThrow();
    // ids that were typed together with a name must really be that section
    if (cfg.pairs.length) { const bad = await checkTitles(cfg.pairs); if (bad.length) throw new Error('the section ids and names in the sheet do not match: ' + bad.join(' | ')); log('  ✓ ' + cfg.pairs.length + ' id/name pair(s) checked against QMS'); }
    let saved = lsGet(key, null); if (!saved || JSON.stringify(saved.titles) !== JSON.stringify(titles)) saved = { titles, ids: [] };
    if (cfg.created.length) {
      if (JSON.stringify(saved.ids) === JSON.stringify(cfg.created)) log('  ✓ "New ' + L + ' Section ids {created by script}" matches what this tool made earlier');
      else if (!saved.ids.length && cfg.created.length === titles.length) {
        const bad = await checkTitles(cfg.created.map((id, k) => ({ id, name: titles[k] }))); if (bad.length) throw new Error('"New ' + L + ' Section ids {created by script}" has ids this tool did not create for these names - ' + bad.join(' | ') + ' - clear that row');
        saved.ids = cfg.created.slice(); lsSet(key, saved); log('  ✓ "New ' + L + ' Section ids {created by script}" checked against QMS and used');
      } else throw new Error('"New ' + L + ' Section ids {created by script}" has ids this tool did not create for these names (the tool made ' + (saved.ids.length || 0) + ', the row has ' + cfg.created.length + ') - clear that row, or put the ids in "New ' + L + ' Sections" if the sections already exist');
    }
    if (saved.ids.length < titles.length) {
      const s0 = await getSessionJson(cfg.metasession); let subjectId = s0.meta.adminSubjectId, term = s0.meta.term ? 't' + s0.meta.term : null;
      if ((!subjectId || !term) && cfg.temp) { const ref = await bridge('qms', { job: { type: 'getSection', sectionId: cfg.temp }, ms: 40000 }, 45000); subjectId = subjectId || ref.subjectId; term = term || ref.termCode; }
      if (!subjectId || !term) throw new Error('could not find the subject / term of the session (subject ' + subjectId + ', term ' + term + ')');
      let enIds = null;
      if (lang === 'AR') { // the English section in the same position is the original
        const enCfg = buildConfig(rows, 'EN'), enSaved = lsGet('nsb:newsec:' + enCfg.metasession + ':EN', null);
        const enNew = enCfg.newIdx.map(k => enCfg.created.length === enCfg.newIdx.length ? enCfg.created[enCfg.newIdx.indexOf(k)] : (enSaved && enSaved.ids[enCfg.newIdx.indexOf(k)]));
        enIds = enCfg.sections.map((x, k) => /^NEW#/.test(x) ? enNew[enCfg.newIdx.indexOf(k)] : x);
        if (cfg.newIdx.some(k => !enIds[k])) throw new Error('the English section(s) in the same position do not exist yet - run EN first (or Both)');
      }
      for (let n = saved.ids.length; n < titles.length; n++) {
        const k = cfg.newIdx[n], orig = enIds ? enIds[k] : null;
        log('  creating section ' + (k + 1) + ' in QMS: "' + titles[n] + '"' + (orig ? ' (translation of ' + orig + ')' : ''));
        const r = await bridge('qms', { job: { type: 'createSection', payload: { subjectId, termCode: term, title: titles[n], lang, isOriginal: !orig, originalId: orig } }, ms: 60000 }, 65000);
        saved.ids.push(r.sectionId); lsSet(key, saved); log('  ✓ ' + titles[n] + ' → ' + r.sectionId);
      }
    } else log('  ✓ the sections created in an earlier run are used: ' + saved.ids.join(', '));
    cfg.sections = cfg.sections.map(x => { const m = /^NEW#(\d+)$/.exec(x); return m ? saved.ids[cfg.newIdx.indexOf(+m[1] - 1)] : x; });
    cfg.recap.forEach(r => { const m = /^NEW#(\d+)$/.exec(r.section); if (m) r.section = saved.ids[cfg.newIdx.indexOf(+m[1] - 1)]; });
    if (!cfg.created.length || JSON.stringify(saved.ids) !== JSON.stringify(cfg.created)) { // the tool cannot write to the sheet: print the ids to paste
      const txt = saved.ids.join('\n'); log('  ⚠ paste these ids into the sheet, row "New ' + L + ' Section ids {created by script}" (one per line), so the next run knows them:'); log(txt); logCopy('Copy ' + L + ' section ids', txt);
    }
  }
  /** the Layout step: all new slides on one screen, each as a grid (rows of 1-4 columns, one element per cell). Resolves { jobKey -> layout } */
  async function layoutStep(jobs, lang, deckId) {
    const AR = lang === 'AR', store = lsGet('nsb:layouts:' + deckId, {}), L = {}, P = {};
    jobs.forEach(j => {
      const n = j.sl.n, cnt = j.sl.blocks.length; let p = NS_DECK.proposeLayout(j.sl.blocks);
      const prev = store[n - 1]; // the AR slide of a pair copies the layout of the EN slide just before it (same shape of rows / columns)
      if (AR && prev && NS_DECK.validLayout(prev, cnt)) p = NS_DECK.clone(prev);
      P[j.key] = p; L[j.key] = NS_DECK.validLayout(store[n], cnt) ? NS_DECK.clone(store[n]) : NS_DECK.clone(p);
    });
    if (jobs.every(j => NS_DECK.isColumnLayout(L[j.key]))) { log('layout: every new slide is a single column - nothing to choose'); return L; }
    log('layout: choose how the elements of ' + jobs.length + ' new slide(s) are arranged (the screen is open on the page)');
    return await new Promise((resolve, reject) => {
      const host = document.createElement('div'); host.style.cssText = 'all:initial;position:fixed;inset:0;z-index:2147483646';
      const sh = host.attachShadow({ mode: 'open' });
      sh.innerHTML = `<style>
*{box-sizing:border-box}.ov{position:absolute;inset:0;background:rgba(15,23,42,.55);display:grid;place-items:center;font:13px/1.45 system-ui,-apple-system,'Segoe UI',Tahoma,sans-serif;color:#1f2937}
.dlg{width:min(1000px,94vw);max-height:92vh;display:flex;flex-direction:column;background:#fff;border-radius:16px;box-shadow:0 24px 70px rgba(15,23,42,.45);overflow:hidden}
.hd{padding:14px 18px;background:linear-gradient(135deg,#4f46e5,#7c3aed 60%,#db2777);color:#fff}.hd b{font-size:15px}.hd div{font-size:12px;opacity:.9;margin-top:2px}
.bd{padding:14px 18px;overflow:auto;display:flex;flex-direction:column;gap:14px;background:#f8fafc}
.sl{background:#fff;border:1px solid #e2e8f0;border-radius:12px;padding:10px 12px}.sl h4{margin:0 0 8px;font-size:12px;color:#475569;display:flex;gap:8px;align-items:center}.sl h4 i{font-style:normal;background:#eef2ff;color:#4338ca;border-radius:999px;padding:1px 8px;font-size:11px}
.row{display:flex;gap:6px;align-items:stretch;margin-bottom:6px}.ctl{display:flex;flex-direction:column;gap:2px;width:66px;flex:none}
.ctl button,.ctl select{font:11px system-ui;border:1px solid #cbd5e1;background:#fff;border-radius:6px;padding:1px 3px;cursor:pointer;height:20px}
.cells{flex:1;display:flex;gap:6px;min-width:0}.cell{flex:1;min-width:0;min-height:44px;border:1.5px dashed #cbd5e1;border-radius:8px;padding:4px;display:flex;align-items:center;background:#f8fafc}
.cell.over{border-color:#6366f1;background:#eef2ff}.cell.empty::before{content:'drop here';color:#94a3b8;font-size:11px;margin:auto}
.chip{flex:1;min-width:0;cursor:grab;background:#fff;border:1px solid #c7d2fe;border-left:4px solid #6366f1;border-radius:7px;padding:5px 8px;font-size:12px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;unicode-bidi:plaintext;box-shadow:0 1px 2px rgba(0,0,0,.06)}
.chip.table{border-left-color:#0ea5e9}.chip.equation{border-left-color:#a855f7}.chip.image{border-left-color:#f59e0b}
.add{font:12px system-ui;border:1px dashed #94a3b8;background:#fff;border-radius:8px;padding:3px 10px;cursor:pointer;color:#475569}
.ft{display:flex;gap:8px;justify-content:flex-end;align-items:center;padding:12px 18px;border-top:1px solid #e2e8f0;background:#fff}.ft span{flex:1;color:#64748b;font-size:12px}
.b{font:600 13px system-ui;border:0;border-radius:10px;padding:9px 16px;cursor:pointer}.b.p{background:#4f46e5;color:#fff}.b.s{background:#eef2ff;color:#4338ca}.b.c{background:#f1f5f9;color:#475569}
</style><div class="ov"><div class="dlg"><div class="hd"><b>Slide layouts</b><div>Drag an element into a cell. Rows go top to bottom; a row can have 1 to 4 columns. ${AR ? 'Arabic slides: the first column is on the RIGHT.' : 'The first column is on the LEFT.'} The script proposed these from the positions on your slides.</div></div><div class="bd"></div><div class="ft"><span></span><button class="b c" id="cancel">Cancel run</button><button class="b s" id="acc">Accept all proposals</button><button class="b p" id="go">Build all</button></div></div></div>`;
      const bd = sh.querySelector('.bd'); let drag = null;
      const save = j => { store[j.sl.n] = NS_DECK.clone(L[j.key]); lsSet('nsb:layouts:' + deckId, store); };
      const tidy = j => { L[j.key].rows = L[j.key].rows.filter(r => r.cells.some(c => c != null)); if (!L[j.key].rows.length) L[j.key] = NS_DECK.singleColumn(j.sl.blocks.length); };
      const el = (tag, cls, txt) => { const e = document.createElement(tag); if (cls) e.className = cls; if (txt != null) e.textContent = txt; return e; };
      const card = j => {
        const c = el('div', 'sl'), lay = L[j.key], rerender = () => { const n = card(j); c.replaceWith(n); save(j); };
        const h = el('h4'); h.append(el('span', null, 'Slide ' + j.sl.n + ' · ' + j.title), el('i', null, j.sl.blocks.length + ' element' + (j.sl.blocks.length === 1 ? '' : 's'))); c.append(h);
        lay.rows.forEach((r, ri) => {
          const row = el('div', 'row'), ctl = el('div', 'ctl'), cells = el('div', 'cells'); if (AR) cells.style.direction = 'rtl';
          const sel = el('select'); [1, 2, 3, 4].forEach(k => { const o = el('option', null, k + (k === 1 ? ' col' : ' cols')); o.value = k; if (k === r.cols) o.selected = true; sel.append(o); });
          sel.onchange = () => { const k = +sel.value; if (k < r.cols) { const extra = r.cells.slice(k).filter(x => x != null); r.cells = r.cells.slice(0, k); lay.rows.splice(ri + 1, 0, ...extra.map(x => ({ cols: 1, cells: [x] }))); } else while (r.cells.length < k) r.cells.push(null); r.cols = k; rerender(); };
          const up = el('button', null, '↑'), dn = el('button', null, '↓'); up.disabled = ri === 0; dn.disabled = ri === lay.rows.length - 1;
          up.onclick = () => { [lay.rows[ri - 1], lay.rows[ri]] = [lay.rows[ri], lay.rows[ri - 1]]; rerender(); }; dn.onclick = () => { [lay.rows[ri + 1], lay.rows[ri]] = [lay.rows[ri], lay.rows[ri + 1]]; rerender(); };
          const mv = el('div'); mv.style.cssText = 'display:flex;gap:2px'; mv.append(up, dn); ctl.append(sel, mv);
          r.cells.forEach((bi, ci) => {
            const cell = el('div', 'cell' + (bi == null ? ' empty' : ''));
            if (bi != null) { const b = j.sl.blocks[bi], chip = el('div', 'chip ' + b.type, NS_DECK.blockLabel(b)); chip.title = NS_DECK.blockLabel(b); chip.draggable = true; chip.ondragstart = e => { drag = { ri, ci }; e.dataTransfer.setData('text/plain', 'x'); e.dataTransfer.effectAllowed = 'move'; }; cell.append(chip); }
            cell.ondragover = e => { if (drag) { e.preventDefault(); cell.classList.add('over'); } }; cell.ondragleave = () => cell.classList.remove('over');
            cell.ondrop = e => { e.preventDefault(); if (!drag) return; const s = lay.rows[drag.ri], t = r; const tmp = s.cells[drag.ci]; s.cells[drag.ci] = t.cells[ci]; t.cells[ci] = tmp; drag = null; rerender(); };
            cells.append(cell);
          });
          row.append(ctl, cells); c.append(row);
        });
        const add = el('button', 'add', '+ row'); add.onclick = () => { lay.rows.push({ cols: 1, cells: [null] }); rerender(); }; c.append(add);
        return c;
      };
      jobs.forEach(j => bd.append(card(j)));
      const done = (fn) => { host.remove(); fn(); };
      sh.querySelector('#go').onclick = () => done(() => { jobs.forEach(j => { tidy(j); save(j); }); resolve(L); });
      sh.querySelector('#acc').onclick = () => done(() => { jobs.forEach(j => { L[j.key] = NS_DECK.clone(P[j.key]); save(j); }); resolve(L); });
      sh.querySelector('#cancel').onclick = () => done(() => { S.aborted = true; reject(new Error('STOPPED')); });
      document.body.appendChild(host);
    });
  }

  /** builds every deck slide through the tool's own requests (compile, then save) and adds it to its section */
  async function addDeckSlides(cfg, plan, lang, opts) {
    const S0 = await getSessionJson(cfg.metasession), meta = S0.meta;
    const key = 'nsb:newslides:' + cfg.metasession, done = lsGet(key, {});
    const have = new Set((S0.items || []).filter(i => i.kind === 'slide').map(i => i.slideId));
    const jobs = [];
    const titleOf = id => { const o = (S0.sections || []).find(x => String(x.sectionId) === String(id)); return (o && o.title) || ''; };
    plan.sections.forEach(sec => { const sid = cfg.sections[sec.idx - 1]; if (!sid) return; const stitle = sec.title || titleOf(sid) || cfg.secNames[sec.idx - 1] || ('Section ' + sec.idx); sec.slides.forEach(sl => jobs.push({ sid, title: stitle, sl, key: sid + '|' + sl.n })); });
    const todo = jobs.filter(j => !(done[j.key] && have.has(done[j.key])));
    log('deck slides: ' + jobs.length + ' in total, ' + (jobs.length - todo.length) + ' already in the session, ' + todo.length + ' to create (about 50 s each)');
    if (!todo.length) return 0;
    const lays = await layoutStep(todo, lang, deckIdOf(deckLink(opts)) || 'deck');
    let n = 0; ui.progress(0, todo.length, 'New slides');
    const base = { sessionId: cfg.metasession, sourceSessionId: cfg.metasession, assets: [], slideTitle: 'Instructional item', slideType: 'instructional', inRecapZone: false, editorKind: 'widget' };
    const mk = (j, blocks, slideId, save) => { const b = Object.assign({}, base, { slideId: slideId || null, sourceSlideId: slideId || null, widgetCanvas: NS_DECK.slideCanvas(blocks, lays[j.key], lang === 'AR'), tex: NS_DECK.slideTex(meta, cfg.metasession, j.title, blocks, lays[j.key]), sectionId: j.sid }); if (save) b.addToSession = true; else b.previewOnly = false; return b; };
    const hx = t => String(t == null ? '' : t).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/\n/g, ' ');
    // tables and images (as Image Placeholder widgets: the link goes into "Image link") are built by request
    const one = async j => {
      const blocks = j.sl.blocks;
      for (let attempt = 1; attempt <= 3; attempt++) {
        if (S.aborted) throw new Error('STOPPED');
        try {
          log('  … building deck slide ' + j.sl.n + ' (' + j.title + ')' + (attempt > 1 ? ' - attempt ' + attempt : ''));
          const c = await apiJson('new-session/slide-widget/compile', mk(j, blocks, null, false));
          if (!c.j.ok) throw new Error('compile ' + c.st + ' ' + (c.j.error || c.t.slice(0, 120)));
          const sv = await apiJson('new-session/slide-widget/save', mk(j, blocks, c.j.slideId, true));
          if (!sv.j.ok) throw new Error('save ' + sv.st + ' ' + (sv.j.error || sv.t.slice(0, 120)));
          done[j.key] = c.j.slideId; lsSet(key, done); n++; ui.progress(n, todo.length, 'New slides'); log('  ✓ deck slide ' + j.sl.n + ' → "' + j.title + '" (' + c.j.slideId + ')'); return;
        } catch (e) {
          // a timeout / error on save may still have worked: look at the server before trying again
          const cur = await getSessionJson(cfg.metasession).catch(() => null);
          if (done[j.key] && cur && (cur.items || []).some(i => i.slideId === done[j.key])) return;
          if (S.aborted || e.message === 'STOPPED') throw new Error('STOPPED');
          log('  ⚠ deck slide ' + j.sl.n + ': ' + (e.name === 'AbortError' ? 'timed out' : e.message) + (attempt < 3 ? ' - trying again in 20 s' : ''));
          if (attempt === 3) throw new Error('could not create deck slide ' + j.sl.n + ' ("' + j.title + '") - run again to continue, the finished ones are kept');
          await sleep(20000);
        }
      }
    };
    // one at a time: the server answers 502 (gateway timeout) when it gets two at once
    const q = [...todo]; const worker = async () => { while (q.length) { const j = q.shift(); try { await one(j); } catch (e) { q.length = 0; throw e; } } };
    await worker();
    return n;
  }

  // ---------- main ----------
  const saveResume = o => { try { localStorage.setItem('nsb:resume', JSON.stringify(Object.assign({ t: Date.now() }, o))); } catch (e) {} };
  async function runLang(rows, lang, opts = {}) {
    if (!opts.deck) { try { opts.deck = buildConfig(rows, lang).deck || ''; } catch (e) {} }
    const wantDeck = (opts.steps || STEPS.map(x => x[0])).includes('newslides') && !!deckLink(opts);
    if ((opts.steps || STEPS.map(x => x[0])).includes('newslides') && !wantDeck) log('new slides: no "Google Slides Link" row in the sheet - no new slides');
    // the deck downloads in the background while the session is opened first (the only thing read from the sheet up front is the session id)
    const deckP = wantDeck ? loadDeckPlan(deckLink(opts), lang) : null; if (deckP) deckP.catch(() => {});
    let sessionReady = false;
    if (!opts.dry) {
      const id0 = (() => { try { return buildConfig(rows, lang).metasession; } catch (e) { return null; } })();
      if (id0 && /^\d{12}$/.test(id0)) {
        try {
          ui.stage('session'); log('session ' + id0 + ' (' + lang + ')');
          if (await currentSessionIs(id0)) log('✓ session is already open'); else { log('session is not open - opening it...'); await openSession(id0); log('  ✓ session opened'); }
          sessionReady = true;
        } catch (e) { if (e.message === 'STOPPED') throw e; log('  ⚠ could not open it up front (' + e.message + ') - the normal check follows'); }
      }
    }
    const deckPlan = deckP ? await deckP : null;
    const cfg = buildConfig(rows, lang, deckPlan ? { placeholders: deckPlan.count } : null);
    if (cfg.fromDeck) { // sections without an id are created in QMS: name from the sheet ("New .. Section Names", same position) or, if missing, the deck {section} title
      cfg.newTitles = cfg.newIdx.map(k => { const sec = deckPlan && deckPlan.sections.find(x => x.idx === k + 1), t = cfg.secNames[k] || (sec && sec.title) || ''; if (!t) cfg.errors.push('section ' + (k + 1) + ' has no id and no name - write its id in "New ' + (lang === 'AR' ? 'Ar' : 'En') + ' Sections" or its name in "New ' + (lang === 'AR' ? 'Ar' : 'En') + ' Section Names"'); return t; });
    }
    if (deckPlan && !cfg.fromDeck && cfg.sections.length < deckPlan.count) cfg.errors.push('the deck uses section ' + deckPlan.count + ' but the sheet lists only ' + cfg.sections.length + ' new section id(s)');
    log('=== ' + lang + ' · metasession ' + cfg.metasession + (opts.dry ? ' · DRY RUN (nothing is changed)' : '') + (opts.resume ? ' · continuing after refresh' : '') + ' ===');
    cfg.warnings.forEach(w => log('  ⚠ ' + w));
    if (cfg.errors.length) { cfg.errors.forEach(e => log('  ✗ ' + e)); throw new Error('the sheet has ' + cfg.errors.length + ' problem(s) - fix them first, nothing was touched'); }
    log('plan: ' + cfg.recap.map(m => m.old + ' ' + fmtSpec(m) + ' > section ' + m.section).join(' | '));
    log('sections: ' + cfg.sections.map((x, k) => (k + 1) + (/^NEW#/.test(x) ? '=NEW "' + ((cfg.newTitles || [])[cfg.newIdx.indexOf(k)] || '?') + '" (will be created in QMS)' : '=' + x)).join(' · '));
    if (cfg.created.length) log('  "New ' + (lang === 'AR' ? 'Ar' : 'En') + ' Section ids {created by script}" row: ' + cfg.created.join(', '));
    if (opts.dry && cfg.pairs.length) { try { await qmsReadyOrThrow(); const bad = await checkTitles(cfg.pairs); bad.length ? bad.forEach(b => log('  ✗ ' + b)) : log('  ✓ ' + cfg.pairs.length + ' id/name pair(s) match QMS'); } catch (e) { log('  (id/name check skipped in the dry run: ' + e.message + ')'); } }
    const q = cfg.questions;
    log('questions: ' + (!q.rows.length && !q.problems.length ? 'no CSV - this step will be skipped' : q.problems.length ? q.problems.length + ' problem(s) in the CSV - this step will be skipped' : q.rows.length + ' row(s)'));
    q.problems.forEach(p => log('  ⚠ ' + p));

    // 1) session
    ui.stage('session');
    const open = sessionReady || await currentSessionIs(cfg.metasession);
    if (!open) {
      if (opts.dry) { log('  (the session is not open - dry run checks the sheet only)'); return; }
      log('session is not open - opening it...'); await openSession(cfg.metasession); log('  ✓ session opened');
    } else log('✓ session is already open');
    await openTab('Build Session'); await sleep(600);
    const title = cfg.examTitle || txt(titleEl() || '').replace(/^[^:]*:\s*/, '');

    if (opts.dry && deckPlan) await reportDeck(deckPlan, cfg);
    if (opts.dry) {
      log('check old sessions (read-only)');
      const pf = await preflight(cfg);
      if (pf.problems.length) { pf.problems.forEach(p => log('  ✗ ' + p)); throw new Error(pf.problems.length + ' problem(s) found'); }
      log('  ✓ all slides exist. To add: ' + pf.rows.reduce((a, r) => a + (r.total - r.added), 0) + ' of ' + pf.rows.reduce((a, r) => a + r.total, 0));
      log('Dry run finished - nothing was changed.'); return;
    }

    const want = new Set(opts.steps || STEPS.map(x => x[0])), has = k => want.has(k);
    log('steps: ' + (STEPS.filter(x => has(x[0])).map(x => x[1]).join(' → ') || 'none') + (want.size < STEPS.length ? '   (the steps left out are assumed to be done already)' : ''));

    if (cfg.fromDeck) { ui.stage('sections'); log('new sections: ' + cfg.newTitles.map((t, i) => (cfg.newIdx[i] + 1) + '="' + t + '"').join(' · ')); await createNewSections(cfg, lang, rows); }

    // 2) sections + types
    const typeMap = {}; if (cfg.kind === 'regular') cfg.sections.forEach(i => typeMap[i] = 'regular'); else { cfg.sections.forEach(i => typeMap[i] = 'revision'); if (cfg.temp) typeMap[cfg.temp] = 'revision'; } cfg.oldSections.forEach(i => typeMap[i] = 'temp');
    let added = 0, present = 0;
    if (has('sections')) {
    ui.stage('sections');
    for (const id of Object.keys(typeMap)) { if (await addSection(id)) added++; else present++; }
    log('sections: ' + present + ' already in the session, ' + added + ' added');
    const wrong = Object.entries(typeMap).filter(([id, t]) => !cardSelect(id) || cardSelect(id).value !== t).length;
    await ensureTypes(typeMap);
    log(wrong ? '  ✓ ' + wrong + ' section type(s) fixed' : '  ✓ all section types already correct');
    if ((added || wrong) && !opts.resume) {
      saveResume({ rows, langs: opts.langsLeft || [lang], steps: opts.steps });
      log('  ↻ refreshing the site so the changes are saved...'); await sleep(800);
      location.reload(); await sleep(60000); throw new Error('the page did not reload');
    }
    } else {
      log('sections: not selected - skipped');
      const need = new Set();
      if (has('slides')) cfg.sections.forEach(i => need.add(i));
      if (has('refresh') || has('arrange') || has('compile')) [...cfg.sections, cfg.temp].filter(Boolean).forEach(i => need.add(i));
      if (has('exam') && cfg.temp) need.add(cfg.temp);
      if (has('import')) q.rows.forEach(r => need.add(r.section));
      const miss = [...need].filter(id => !cardSelect(id));
      if (miss.length) throw new Error('these sections are not in the session: ' + miss.join(', ') + ' - tick the "Sections" step too');
    }

    // 3) slides: every old session is opened and checked right before anything is moved from it
    await openTab('Build Session'); await sleep(600);
    const base = itemsCount(); let addedTotal = 0;
    if (!has('slides')) log('slides: not selected - skipped'); else if (!cfg.recap.length) log('slides: no old sessions in the sheet - nothing to move, skipped'); else {
    ui.stage('slides'); ui.progress(0, cfg.recap.length, 'Old sessions');
    if (base) log('slides (the session already has ' + base + ' item(s); slides that are already in it are skipped)'); else log('slides');
    const tryOne = async (m, pos) => {
      log('  ' + m.old + ' -> ' + m.section + (pos === 'begin' ? ' (beginning)' : ''));
      await openTab('Build Session'); await ensureTypes(typeMap);
      for (let k = 1; ; k++) {
        try { await openSource(m.old); break; } catch (e) { if (e.message === 'STOPPED' || k >= 2 || /could not be opened/.test(e.message)) throw e; log('  ⚠ ' + e.message + ' - trying once more'); }
      }
      return addSlides(m, m.section, pos); // checks that every requested slide exists, then moves
    };
    log('open all old sessions'); await openSources(cfg.recap.map(m => m.old));
    const deferred = []; let doneN = 0;
    for (let i = 0; i < cfg.recap.length; i++) {
      const m = cfg.recap[i];
      try { addedTotal += await tryOne(m, 'end'); ui.progress(++doneN, cfg.recap.length, 'Old sessions'); }
      catch (e) {
        if (e.message === 'STOPPED' || /does not exist|do not exist|could not be opened/.test(e.message)) throw e;
        log('  ⚠ ' + e.message + ' -> deferred, moving to the next one');
        deferred.push({ m, pos: cfg.recap.slice(i + 1).some(x => x.section === m.section) ? 'begin' : 'end' });
      }
    }
    for (let round = 0; round < 3 && deferred.length; round++) {
      await sleep(12000);
      for (const d of [...deferred]) {
        try { addedTotal += await tryOne(d.m, d.pos); deferred.splice(deferred.indexOf(d), 1); ui.progress(++doneN, cfg.recap.length, 'Old sessions'); }
        catch (e) { if (e.message === 'STOPPED') throw e; log('  ⚠ retry failed: ' + e.message); }
      }
    }
    if (deferred.length) throw new Error('could not add slides for: ' + deferred.map(d => d.m.old).join(','));
    }

    // 3b) new slides from the Google Slides deck (built through the tool's own requests); the page is reloaded afterwards so it shows them
    if (deckPlan && has('newslides')) {
      ui.stage('slides'); await openTab('Build Session'); await waitSaved();
      const made = await addDeckSlides(cfg, deckPlan, lang, opts);
      if (made) { saveResume({ rows, langs: opts.langsLeft || [lang], steps: opts.steps, deck: deckLink(opts) }); log('  ↻ refreshing the site so it shows the new slides...'); await sleep(800); location.reload(); await sleep(60000); throw new Error('the page did not reload'); }
    }

    // 4) questions
    if (['refresh', 'exam', 'import', 'arrange'].some(has)) { ui.stage('questions'); ui.progress(0, 0); }
    const ck = ckGet(cfg.metasession); const nonTemp = [...cfg.sections, cfg.temp].filter(Boolean);
    let qAdded = 0;
    const qOk = q.rows.length && !q.problems.length;
    if (has('refresh') && !qOk) log('refresh: skipped (no valid question CSV)');
    if (qOk && has('refresh')) { log('refresh sections (the Temp ones are left alone)'); const n = await refreshSections(nonTemp); log('  ✓ ' + n + ' section(s) refreshed'); }
    if (has('exam') && cfg.kind === 'regular') log('exam: a Regular Session has no exam section - skipped');
    else if (has('exam')) {
    log('exam');
    if (ck.exam && ck.exam.endsWith('|' + cfg.temp) && !addedTotal) log('  ✓ exam already done in an earlier run - skipped');
    else { let et = title; if (cfg.kind === 'solving') { const sj = await getSessionJson(cfg.metasession).catch(() => null); const o = sj && (sj.sections || []).find(x => String(x.sectionId) === String(cfg.temp)); et = (o && o.title) || await sectionTitle(cfg.temp).catch(() => null) || title; log('  exam title = the exam section name: "' + et + '"'); } await createExam(cfg.temp, et, cfg.examDuration); ck.exam = et + '|' + cfg.temp; ckSet(cfg.metasession, ck); }
    }
    if (qOk && has('import')) {
      const outside = q.rows.filter(r => !typeMap[r.section]); if (outside.length) log('  ⚠ ' + outside.length + ' CSV row(s) use a section that is not in this session - the dialog will report it');
      log('import ordered list');
      qAdded = await importQuestions(q.rows);
    } else if (has('import')) log('import ordered list: skipped (no valid question CSV)');
    if (has('arrange')) { log('arrange'); if (qOk) await arrangeQuestions(q.rows); else log('  skipped (no valid question CSV)'); }

    // 5) compile every section that is not Temp (click only, no waiting)
    if (!has('compile')) log('compile: not selected - skipped'); else {
    ui.stage('compile'); await openTab('Build Session'); await sleep(600);
    const sig = String(itemsCount());
    const todo = nonTemp.filter(sct => addedTotal || qAdded || (ck.compiled || {})[sct] !== sig);
    if (!todo.length) log('compile: ✓ already clicked for the current content - skipped');
    else { const n = await clickCompile(todo); ck.compiled = Object.assign(ck.compiled || {}, Object.fromEntries(todo.map(x => [x, sig]))); ckSet(cfg.metasession, ck); log('compile clicked for ' + n + ' section(s) (not waiting for the result)'); }
    }

    await openTab('Build Session'); await sleep(600);
    const bad = Object.entries(typeMap).filter(([id, t]) => !cardSelect(id) || cardSelect(id).value !== t);
    log('report: items ' + (base == null ? '?' : base) + ' → ' + itemsCount() + ' · types ' + (bad.length ? '✗ ' + bad.map(b => b[0]).join(',') : '✓'));
    log('Done ' + lang);
  }

  const orient = raw => {
    let rn = 0; try { rn = +(R('#rowno').value || 0); localStorage.setItem('nsb:rowno', String(rn || '')); } catch (e) {}
    const h = horizontalToVertical(raw, rn); if (!h) return raw;
    if (h.error) throw new Error(h.error);
    log('sideways sheet: session in row ' + h.rowNo + (h.name ? ' - "' + h.name + '"' : '')); return h.rows;
  };
  try { const v = localStorage.getItem('nsb:rowno'); if (v) R('#rowno').value = v; } catch (e) {}
  async function getRows(src) {
    if (Array.isArray(src)) return src;
    if (typeof src === 'string' && src.includes('\t')) return orient(parseTSV(src));
    if (window.__nsRows) return orient(window.__nsRows);
    if (MODE === 'paste') { const pr = pastedRows(); if (!pr) throw new Error('the paste box is empty - paste the sheet data first'); log('using the pasted data (' + pr.length + ' rows)'); return orient(pr); }
    const url = R('#url').value.trim(); if (!url) throw new Error('put the Google Sheet link first (or paste data)');
    window.__nsRows = await loadSheet(url); log('sheet loaded: ' + window.__nsRows.length + ' rows'); return orient(window.__nsRows);
  }
  window.__nsRun = async (src, lang, opts) => {
    opts = opts || {}; S.aborted = false; S.running = true;
    const langs = Array.isArray(lang) ? lang : (lang === 'BOTH' ? ['EN', 'AR'] : [lang]);
    ui.busy(true); ui.stage(null); ui.progress(0, 0); ui.status('running', opts.dry ? 'Dry run' : 'Running ' + langs.join(' + '));
    let kind = 'done', label = opts.dry ? 'Dry run done' : 'Done';
    try { const rows = await getRows(src); for (let i = 0; i < langs.length; i++) await runLang(rows, langs[i], Object.assign({}, opts, { langsLeft: langs.slice(i), resume: opts.resume && i === 0 })); if (!opts.dry) ui.stage('done'); }
    catch (e) { if (e.message === 'STOPPED') { log('■ stopped'); kind = 'stopped'; label = 'Stopped'; } else { log('ERROR ' + e.message); kind = 'error'; label = 'Error'; } }
    finally { S.running = false; ui.busy(false); ui.status(kind, label); }
  };
  const go = (lang, opts) => { opts = opts || {}; const st = selSteps(); if (!opts.dry && !st.length) { log('✗ tick at least one step first'); ui.status('error', 'No step'); return; } window.__nsRows = null; window.__nsRun(null, lang, Object.assign({ steps: st }, opts)); };
  R('#load').onclick = async () => { try { window.__nsRows = null; ui.status('running', 'Loading sheet'); await getRows(); ui.status('done', 'Sheet loaded'); } catch (e) { log('ERROR ' + e.message); ui.status('error', 'Error'); } };
  R('#dry').onclick = () => go('BOTH', { dry: true });
  R('#en').onclick = () => go('EN'); R('#ar').onclick = () => go('AR'); R('#both').onclick = () => go('BOTH');
  R('#stop').onclick = () => { S.aborted = true; ui.status('stopped', 'Stopping…'); };
  log('ready (v' + NSB_VERSION + '). Choose Sheet link or Paste data, then Dry run / EN / AR.');
  // update check: reads the version line of the published script (cache-busted) and tells you when a newer one is out
  (async () => {
    try {
      const URL_ = 'https://raw.githubusercontent.com/moazwahdan/nagwa-session-builder/main/nagwa-session-builder.user.js';
      const t = await new Promise((res, rej) => GM_xmlhttpRequest({ method: 'GET', url: URL_ + '?t=' + Date.now(), timeout: 8000, onload: r => res(r.responseText || ''), onerror: rej, ontimeout: rej }));
      const m = /@version\s+([\d.]+)/.exec(t.slice(0, 2000)); if (!m) return;
      const cmp = (x, y) => { const a = x.split('.').map(Number), b = y.split('.').map(Number); for (let i = 0; i < 4; i++) { if ((a[i] || 0) !== (b[i] || 0)) return (a[i] || 0) - (b[i] || 0); } return 0; };
      if (cmp(m[1], NSB_VERSION) > 0) {
        log('⬆ a newer version (' + m[1] + ') is published - you have ' + NSB_VERSION + '. Click the button, press Install/Update in the tab that opens, then reload this page.');
        const b = document.createElement('button'); b.textContent = 'Update to ' + m[1]; b.style.cssText = 'margin:4px 0;padding:4px 10px;border-radius:8px;border:0;background:#16a34a;color:#fff;cursor:pointer;font:12px sans-serif';
        b.onclick = () => { try { GM_openInTab(URL_, { active: true }); } catch (e) { window.open(URL_, '_blank'); } };
        logEl.appendChild(b); logEl.scrollTop = logEl.scrollHeight;
      }
    } catch (e) {}
  })();
  // continue automatically after the site refresh that follows the sections step (Tampermonkey re-loads this script)
  try {
    const r = JSON.parse(localStorage.getItem('nsb:resume') || 'null'); localStorage.removeItem('nsb:resume');
    if (r && Date.now() - r.t < 10 * 60 * 1000) { log('↻ the site was refreshed - continuing the run'); setTimeout(() => window.__nsRun(r.rows, r.langs, { resume: true, steps: r.steps, deck: r.deck }), 2500); }
  } catch (e) {}
})();

  };
  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', startMain); else startMain();
}
