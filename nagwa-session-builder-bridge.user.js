// ==UserScript==
// @name         Nagwa Session Builder - Bridge
// @namespace    nagwa
// @version      1.1
// @updateURL    https://raw.githubusercontent.com/moazwahdan/nagwa-session-builder/main/nagwa-session-builder-bridge.user.js
// @downloadURL  https://raw.githubusercontent.com/moazwahdan/nagwa-session-builder/main/nagwa-session-builder-bridge.user.js
// @description  Companion of "Nagwa Session Builder v2": reads Google Slides (PPTX export) and creates QMS sections from the open QMS tab
// @match        https://content-tools.nagwa.com/session-authoring-tool/*
// @match        https://qms.nagwa.com/*
// @noframes
// @grant        GM_xmlhttpRequest
// @grant        GM_setValue
// @grant        GM_getValue
// @grant        GM_addValueChangeListener
// @grant        unsafeWindow
// @connect      docs.google.com
// @connect      google.com
// @connect      *.google.com
// @connect      googleusercontent.com
// @connect      *.googleusercontent.com
// @connect      *.usercontent.google.com
// @connect      qms-api.nagwa.com
// @require      https://cdnjs.cloudflare.com/ajax/libs/jszip/3.10.1/jszip.min.js
// @run-at       document-start
// ==/UserScript==
/* Two jobs:
 *  - in the Session Authoring Tool tab: answers the main script (window.postMessage): "ping", "pptx" (download + unzip a Google Slides deck with YOUR Google login),
 *    "qms" (forward a job to the open QMS tab and wait for the answer).
 *  - in the QMS tab: remembers the request headers the QMS site itself sends to its API (your login), and runs the jobs the tool tab sends (create a section).
 * Nothing is sent anywhere except Google (the deck you point at) and qms-api.nagwa.com.  */
(function () {
  'use strict';
  const W = unsafeWindow;
  const gmReq = o => new Promise((res, rej) => GM_xmlhttpRequest(Object.assign({ onload: res, onerror: e => rej(new Error('network error ' + (o.url || '') + (e && e.error ? ' (' + String(e.error).slice(0, 160) + ')' : '') + (e && e.finalUrl ? ' -> ' + String(e.finalUrl).replace(/[?].*/, '').slice(0, 120) : ''))), ontimeout: () => rej(new Error('timeout ' + (o.url || ''))), timeout: 120000 }, o)));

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
        return { subjectId: pick(j, 'subject_id', 'subjectId'), termCode: pick(j, 'term_code', 'termCode'), lang: pick(j, 'section_language_iso_code', 'language_iso_code') };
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
  const reply = (id, ok, data, error) => W.postMessage({ src: 'nsb-bridge', id, ok, data, error }, '*');
  const files = ['ppt/presentation.xml', 'ppt/_rels/presentation.xml.rels'];
  async function pptx(docId) {
    const r = await gmReq({ method: 'GET', url: 'https://docs.google.com/presentation/d/' + encodeURIComponent(docId) + '/export/pptx', responseType: 'arraybuffer' });
    const head = new Uint8Array(r.response || new ArrayBuffer(0)).slice(0, 2);
    if (r.status !== 200 || head[0] !== 0x50 || head[1] !== 0x4b) throw new Error('could not download the deck (HTTP ' + r.status + ') - open it once in this browser with the Google account that can see it, then try again');
    const zip = await JSZip.loadAsync(r.response), out = {};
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
  W.addEventListener('message', async e => {
    const m = e.data; if (e.source !== W || !m || m.src !== 'nsb-main') return;
    try {
      if (m.op === 'ping') { const a = GM_getValue('nsb:qms-alive', null); reply(m.id, true, { bridge: '1.0', qms: !!(a && Date.now() - a.t < 9000), qmsReady: !!(a && Date.now() - a.t < 9000 && a.hasHeaders) }); }
      else if (m.op === 'pptx') reply(m.id, true, await pptx(m.docId));
      else if (m.op === 'qms') reply(m.id, true, await qms(m.job, m.ms || 60000));
      else reply(m.id, false, null, 'unknown op ' + m.op);
    } catch (err) { reply(m.id, false, null, err.message); }
  });
})();
