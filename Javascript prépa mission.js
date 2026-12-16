/*!
 * KPI Burndown by status — Confluence Server/DC widget
 * Reads every version of a weekly Excel attachment (col B = ticket key, col C = status,
 * one row per open ticket) and draws the burndown stacked by status.
 * Loaded by kpi-burndown-macro.html (fetch + inline injection). Needs xlsx.full.min.js attached.
 */
(function () {
  'use strict';

  /* ------------------------------------------------------------------ CONFIG */
  var KBD_CONFIG = {
    containerId: 'kbd-app',
    jql: '',                  // LIVE MODE: JQL of the open tickets, e.g. project = A6 AND resolution = Unresolved
    filter: '',               // or a saved Jira filter id (history then only covers tickets still open)
    scopeJql: '',             // optional: JQL used for history (default: jql without its "resolution = Unresolved" clause)
    jiraBase: '/jira',        // Jira address on the same server as Confluence
    historyWeeks: 12,         // weeks of history rebuilt from the Jira changelog (one bar per week)
    managerField: '',         // e.g. customfield_12345; empty = field named "Manager" found automatically
    file: 'JIRA',             // attachment name, extension ignored, case-insensitive (JIRA.xls, JIRA.xlsx…)
    startRow: 4,              // first row read (rows 1-3 of the Jira export are merged titles)
    sheet: '',                // sheet name; empty = first sheet
    keyCol: 'B',
    statusCol: 'C',
    assigneeCol: 'A',         // used if no "Assignee" header is found
    summaryCol: 'D',          // used if no "Summary" header is found
    managerCol: 'I',          // used if no "Manager" header is found
    jiraUrl: '',              // e.g. https://jira.mycompany/browse/ → ticket keys become links (optional)
    dueCol: 'H',              // Due Date column (used if no "Due Date" header is found)
    projectionMonths: 24,     // max projection horizon after the last upload
    libFile: 'xlsx.full.min.js',
    targetDate: '',           // YYYY-MM-DD, draws the ideal line to 0 (optional)
    title: 'Jira tickets burndown',
    statusOrder: [            // baseline first; unknown statuses are appended by volume
      'Identified', 'Accepted', 'Backlog', 'New', 'Open', 'To Do', 'Reopened', 'Analysis', 'In Analysis',
      'Blocked', 'On Hold', 'Waiting', 'In Progress', 'Implementing',
      'In Review', 'Review', 'In Test', 'Testing', 'Validation', 'Implemented', 'Verification', 'Verified', 'Resolved'
    ],
    maxStatuses: 8,           // beyond that, the smallest statuses are folded into "Other"
    trendWindow: 4,           // weeks used for the forecast
    onePerDay: true           // several uploads on the same day → one bar, updated with the last upload
  };

  var PALETTE = ['#257de0', '#f47230', '#00b894', '#f2a600', '#ee7fac', '#008a17', '#6a4ce2', '#ec4647'];
  var OTHER_COLOR = '#9c9c9c';
  var PROJ_COLOR = '#0f6e8c';
  var CAT = { overdue: ['Overdue', '#c62828'], upcoming: ['Due date', '#0f6e8c'], nodue: ['No due date', '#9c9c9c'] };   // projection curve (petrol), drawn semi-transparent
  var MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  var DAY = 86400000;
  var SVGNS = 'http://www.w3.org/2000/svg';

  /* ------------------------------------------------------------------ BOOT */
  // Confluence/Refined can render the same block twice (e.g. a hidden copy): mount EVERY container,
  // not only the first one. If the script is injected a second time, just mount the new containers.
  if (window.__KBD_MOUNT) { window.__KBD_MOUNT(); return; }

  var bootTries = 0;
  function mountOne(root) {
    if (root.getAttribute('data-kbd-mounted')) return;
    root.setAttribute('data-kbd-mounted', '1');
    var onErr = function (ev) {
      if (ev && ev.filename && /\.js(\?|$)/.test(ev.filename)) return;   // errors from Confluence's own scripts are not ours
      showFatal(root, 'Script error: ' + (ev && ev.message ? ev.message : ev));
    };
    window.addEventListener('error', onErr);
    start(root).then(function () { window.removeEventListener('error', onErr); })
      .catch(function (e) { window.removeEventListener('error', onErr); showFatal(root, e && e.message ? e.message : String(e)); });
  }
  function boot() {
    var roots = document.querySelectorAll('[id="' + KBD_CONFIG.containerId + '"]');
    if (!roots.length) { if (++bootTries < 40) setTimeout(boot, 250); return; }
    [].forEach.call(roots, mountOne);
    if (++bootTries < 8) setTimeout(boot, 750);     // late-rendered copies (tabs, Refined layouts)
  }
  window.__KBD_MOUNT = function () { bootTries = 0; boot(); };

  function libUrls(c) {
    var pages = [c.libPage];
    [].forEach.call(document.querySelectorAll('[id="' + KBD_CONFIG.containerId + '"]'), function (r) {
      var pid = r.getAttribute('data-lib-page') || r.getAttribute('data-page-id'); if (pid && pages.indexOf(pid) < 0) pages.push(pid);
    });
    var own = meta('ajs-page-id'); if (own && pages.indexOf(own) < 0) pages.push(own);
    return pages.map(function (pid) { return c.ctx + '/download/attachments/' + pid + '/' + c.libFile; });
  }

  /* ------------------------------------------------------------------ DATA: Jira REST (same server, user's session) */
  function jget(c, path) {
    var url = c.jiraBase.replace(/\/$/, '') + path;
    return fetch(url, { credentials: 'include', headers: { Accept: 'application/json' }, cache: 'no-store' }).then(function (r) {
      if (r.status === 401 || r.status === 403) throw new Error('Jira refused access (HTTP ' + r.status + '). Log in to Jira in this browser and check that you can see these projects.');
      return r.text().then(function (t) {
        var j = null; try { j = JSON.parse(t); } catch (e) { /* not JSON */ }
        if (!r.ok) throw new Error('Jira error (HTTP ' + r.status + ')' + (j && j.errorMessages && j.errorMessages.length ? ': ' + j.errorMessages.join(' ') : '') + (j && j.errors ? ' ' + JSON.stringify(j.errors) : ''));
        if (!j) throw new Error('Jira did not answer in JSON (session expired? open Jira once in this browser).');
        return j;
      });
    });
  }
  // History needs the recently closed tickets too: drop the "resolution = Unresolved" clause of the JQL.
  function scopeJql(c, fromIso) {
    if (c.scopeJql) return { jql: '(' + c.scopeJql + ') AND (resolution = Unresolved OR resolved >= "' + fromIso + '")', full: true };
    var base = c.jql.split(/\border\s+by\b/i)[0].trim();
    var stripped = base.replace(/\s+and\s+resolution\s*(=|is)\s*(unresolved|empty|null)\b/ig, '').replace(/\bresolution\s*(=|is)\s*(unresolved|empty|null)\s+and\s+/ig, '');
    // no resolution clause: the JQL already returns closed tickets; just limit them to the history period
    return { jql: '(' + stripped + ') AND (resolution = Unresolved OR resolved >= "' + fromIso + '")', full: true };
  }
  // Jira dates look like 2026-10-01T12:33:44.123+0100: add the colon to the offset so every browser parses them
  function jdate(v) { return v ? new Date(String(v).replace(/([+-]\d{2})(\d{2})$/, '$1:$2')) : null; }
  function fieldText(v) {
    if (v == null) return '';
    if (Array.isArray(v)) return v.map(fieldText).filter(Boolean).join(', ');
    if (typeof v === 'object') return v.displayName || v.value || v.name || v.key || '';
    return String(v);
  }
  function loadJira(c, from, progress) {
    var sc = scopeJql(c, isoOf(from));
    var mgrP = c.managerField ? Promise.resolve(c.managerField) : jget(c, '/rest/api/2/field').then(function (list) {
      var exact = list.filter(function (f) { return /^manager$/i.test(f.name); })[0] || list.filter(function (f) { return /manager/i.test(f.name); })[0];
      return exact ? exact.id : '';
    }).catch(function () { return ''; });
    return mgrP.then(function (mgr) {
      var fields = ['summary', 'status', 'assignee', 'duedate', 'created', 'resolutiondate', 'resolution'].concat(mgr ? [mgr] : []);
      var q = '/rest/api/2/search?jql=' + encodeURIComponent(sc.jql) + '&expand=changelog&fields=' + fields.join(',') + '&maxResults=100&startAt=';
      return jget(c, q + 0).then(function (first) {
        var all = first.issues || [], total = first.total || all.length, step = first.maxResults || all.length || 100, starts = [];
        for (var st = all.length; st < total; st += step) starts.push(st);
        progress(all.length, total);
        var chain = Promise.resolve(), i = 0;
        var batch = function () {
          var part = starts.slice(i, i + 3); i += 3;
          return Promise.all(part.map(function (s0) { return jget(c, q + s0); })).then(function (rs) {
            rs.forEach(function (r) { all = all.concat(r.issues || []); }); progress(all.length, total);
            if (i < starts.length) return batch();
          });
        };
        if (starts.length) chain = batch();
        return chain.then(function () { return build(all, mgr); });
      });
    });

    function build(issues, mgr) {
      var origin = location.origin, base = c.jiraBase.replace(/\/$/, '');
      var items = issues.map(function (it) {
        var f = it.fields || {}, ch = [];
        ((it.changelog && it.changelog.histories) || []).forEach(function (hst) {
          var t = jdate(hst.created);
          (hst.items || []).forEach(function (x) { if (x.field === 'status' || x.field === 'resolution') ch.push({ t: t, field: x.field, from: x.fromString || null }); });
        });
        ch.sort(function (a, b) { return a.t - b.t; });
        return { key: it.key, created: jdate(f.created), status: f.status ? f.status.name : '(no status)', resolved: !!f.resolution, ch: ch, f: f };
      });
      return { items: items, mgr: mgr, scopeFull: sc.full, from: from, origin: origin, base: base };
    }
  }
  function jiraAt(it, d) {   // { open, status } of a ticket at date d, rebuilt from its changelog
    if (it.created > d) return null;
    var st = null, res = null, gotSt = false, gotRes = false;
    for (var k = 0; k < it.ch.length; k++) {
      var x = it.ch[k]; if (x.t <= d) continue;
      if (x.field === 'status' && !gotSt) { st = x.from; gotSt = true; }
      if (x.field === 'resolution' && !gotRes) { res = x.from; gotRes = true; }
      if (gotSt && gotRes) break;
    }
    return { open: gotRes ? !res : !it.resolved, status: gotSt ? (st || '(no status)') : it.status };
  }
  function jiraSnaps(jd, buckets) {
    return buckets.map(function (bk, idx) {
      var d = bk.end, map = {}, isLast = idx === buckets.length - 1, due = {}, info = {};
      jd.items.forEach(function (it) {
        var a = jiraAt(it, d); if (!a || !a.open) return;
        map[it.key] = a.status;
        if (isLast) {
          if (it.f.duedate) due[it.key] = String(it.f.duedate).slice(0, 10);
          info[it.key] = { c: it.created && !isNaN(it.created) ? isoOf(it.created) : '', a: fieldText(it.f.assignee), g: jd.mgr ? fieldText(it.f[jd.mgr]) : '', s: String(it.f.summary || '').slice(0, 300), u: jd.origin + jd.base + '/browse/' + it.key };
        }
      });
      return { version: idx + 1, when: d, label: bk.label, title: bk.title, map: map, due: due, info: info, dueBad: 0 };
    });
  }

  /* ------------------------------------------------------------------ PERIODS (history filter / bar granularity) */
  function periodStart(d, g) {
    if (g === 'week') return weekStart(d);
    if (g === 'month') return new Date(d.getFullYear(), d.getMonth(), 1);
    if (g === 'year') return new Date(d.getFullYear(), 0, 1);
    return new Date(d.getFullYear(), d.getMonth(), d.getDate());
  }
  function periodNext(d, g) {
    if (g === 'week') return new Date(d.getFullYear(), d.getMonth(), d.getDate() + 7);
    if (g === 'month') return new Date(d.getFullYear(), d.getMonth() + 1, 1);
    if (g === 'year') return new Date(d.getFullYear() + 1, 0, 1);
    return new Date(d.getFullYear(), d.getMonth(), d.getDate() + 1);
  }
  function periodLabel(start, end, g) {
    if (g === 'month') return { label: MONTHS[start.getMonth()] + ' ' + String(start.getFullYear()).slice(-2), title: MONTHS[start.getMonth()] + ' ' + start.getFullYear() };
    if (g === 'year') return { label: String(start.getFullYear()), title: 'Year ' + start.getFullYear() };
    if (g === 'week') return { label: fmtUpload(end), title: 'Week of ' + fmtDate(start, true) };
    return { label: fmtUpload(end), title: fmtDate(end, true) };
  }
  // one bucket per period between from and to; each is measured at its end (the last one at "to")
  function buckets(from, to, g) {
    var out = [], st = periodStart(from, g);
    for (var guard = 0; guard < 400; guard++) {
      var nx = periodNext(st, g), end = new Date(nx.getTime() - 1000), last = end >= to;
      if (last) end = to;
      var lb = periodLabel(st, end, g);
      out.push({ end: end, label: lb.label, title: lb.title + (last && to - new Date() > -60000 ? ' (now)' : '') });
      if (last) break;
      st = nx;
    }
    return out;
  }
  // Excel uploads: keep the uploads inside [from, to], then the last upload of each period
  function excelSnaps(raw, from, to, g) {
    var list = raw.filter(function (sn) { return !(sn.when instanceof Date) || (sn.when >= from && sn.when <= to); });
    if (g === 'upload' || !list.length || !(list[0].when instanceof Date)) return list;
    var by = {}, order = [];
    list.slice().sort(function (a, b) { return a.when - b.when; }).forEach(function (sn) {
      var k = periodStart(sn.when, g).getTime(); if (!by[k]) order.push(k); by[k] = sn;
    });
    return order.map(function (k) {
      var sn = by[k], st = new Date(k), lb = periodLabel(st, sn.when, g), o = {};
      for (var q in sn) o[q] = sn[q];
      o.label = g === 'week' ? fmtUpload(sn.when) : lb.label; o.title = lb.title + ' · upload of ' + fmtDate(sn.when, true);
      return o;
    });
  }

  // one download/parse per source, shared by all copies on the page
  var DATA = {};

  /* ------------------------------------------------------------------ UTILS */
  function meta(n) { var e = document.querySelector('meta[name=' + n + ']'); return e ? e.getAttribute('content') : ''; }
  function esc(s) { return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]; }); }
  function fmtDate(d, withYear) { return ('0' + d.getDate()).slice(-2) + ' ' + MONTHS[d.getMonth()] + (withYear ? ' ' + d.getFullYear() : ''); }
  function fmtUpload(d) { return ('0' + d.getDate()).slice(-2) + '/' + ('0' + (d.getMonth() + 1)).slice(-2) + '/' + String(d.getFullYear()).slice(-2); }
  function fmtTime(d) { return ('0' + d.getHours()).slice(-2) + ':' + ('0' + d.getMinutes()).slice(-2); }
  function weekStart(d) { var x = new Date(d.getFullYear(), d.getMonth(), d.getDate()); var wd = (x.getDay() + 6) % 7; x.setDate(x.getDate() - wd); return x; }
  function svg(tag, attrs, parent) {
    var el = document.createElementNS(SVGNS, tag);
    for (var k in attrs) if (attrs[k] != null) el.setAttribute(k, attrs[k]);
    if (parent) parent.appendChild(el);
    return el;
  }
  function h(tag, cls, html) { var e = document.createElement(tag); if (cls) e.className = cls; if (html != null) e.innerHTML = html; return e; }
  function niceMax(v) {
    if (v <= 0) return 10;
    var p = Math.pow(10, Math.floor(Math.log10(v))), f = v / p;
    var n = f <= 1 ? 1 : f <= 2 ? 2 : f <= 2.5 ? 2.5 : f <= 3 ? 3 : f <= 4 ? 4 : f <= 5 ? 5 : f <= 6 ? 6 : f <= 8 ? 8 : 10;
    return n * p;
  }
  function getJSON(url) {
    return fetch(url, { credentials: 'same-origin', headers: { Accept: 'application/json' }, cache: 'no-store' })
      .then(function (r) { if (!r.ok) { var e = new Error('HTTP ' + r.status + ' on ' + url); e.status = r.status; throw e; } return r.json(); });
  }
  function cacheGet(k) { try { var v = localStorage.getItem(k); return v ? JSON.parse(v) : null; } catch (e) { return null; } }
  function cacheSet(k, v) { try { localStorage.setItem(k, JSON.stringify(v)); } catch (e) { /* quota / disabled: ignore */ } }
  var ICON = {
    up: '<svg viewBox="0 0 16 16" width="12" height="12" aria-hidden="true"><path d="M8 3l5 6H3z" fill="currentColor"/></svg>',
    down: '<svg viewBox="0 0 16 16" width="12" height="12" aria-hidden="true"><path d="M8 13L3 7h10z" fill="currentColor"/></svg>',
    flat: '<svg viewBox="0 0 16 16" width="12" height="12" aria-hidden="true"><rect x="3" y="7" width="10" height="2" fill="currentColor"/></svg>',
    dl: '<svg viewBox="0 0 16 16" width="13" height="13" aria-hidden="true"><path d="M8 2v8M4.5 6.5L8 10l3.5-3.5M3 13h10" fill="none" stroke="currentColor" stroke-width="1.5"/></svg>',
    list: '<svg viewBox="0 0 16 16" width="13" height="13" aria-hidden="true"><path d="M5 4h9M5 8h9M5 12h9M2 4h1M2 8h1M2 12h1" fill="none" stroke="currentColor" stroke-width="1.5"/></svg>',
    trend: '<svg viewBox="0 0 16 16" width="13" height="13" aria-hidden="true"><path d="M2 13l4-4 3 2 5-6M10 5h4v4" fill="none" stroke="currentColor" stroke-width="1.5"/></svg>',
    prev: '<svg viewBox="0 0 16 16" width="12" height="12" aria-hidden="true"><path d="M10 3L5 8l5 5" fill="none" stroke="currentColor" stroke-width="1.6"/></svg>',
    next: '<svg viewBox="0 0 16 16" width="12" height="12" aria-hidden="true"><path d="M6 3l5 5-5 5" fill="none" stroke="currentColor" stroke-width="1.6"/></svg>',
    refresh: '<svg viewBox="0 0 16 16" width="13" height="13" aria-hidden="true"><path d="M13 3v4H9M3 13V9h4M12.3 6.5A4.6 4.6 0 0 0 4 5M3.7 9.5A4.6 4.6 0 0 0 12 11" fill="none" stroke="currentColor" stroke-width="1.5"/></svg>'
  };

  /* ------------------------------------------------------------------ LIB LOADER (AMD-safe, private namespace) */
  var LIBS = {}, LIBP = {};
  // try each candidate page in turn (own page first, then the other widgets' source pages); one load per page view
  function loadLib(urls, globalName) {
    if (LIBS[globalName]) return Promise.resolve(LIBS[globalName]);
    if (LIBP[globalName]) return LIBP[globalName];
    var tryAt = function (i) {
      return loadLibFrom(urls[i], globalName).catch(function (e) { if (i + 1 < urls.length) return tryAt(i + 1); throw e; });
    };
    LIBP[globalName] = tryAt(0);
    LIBP[globalName].catch(function () { delete LIBP[globalName]; });
    return LIBP[globalName];
  }
  function loadLibFrom(url, globalName) {
    return fetch(url, { credentials: 'same-origin' })
      .then(function (r) { if (!r.ok) throw new Error(KBD_CONFIG.libFile + ' not found as a page attachment (HTTP ' + r.status + '). Attach it to this page with this exact name.'); return r.text(); })
      .then(function (code) {
        var HOOKS = ['define', 'require', 'module', 'exports'], saved = {}, prev = window[globalName];
        HOOKS.forEach(function (k) { saved[k] = window[k]; window[k] = undefined; });
        try { var s = document.createElement('script'); s.text = code; document.head.appendChild(s); }
        finally { HOOKS.forEach(function (k) { window[k] = saved[k]; }); }
        LIBS[globalName] = window[globalName];
        if (prev !== undefined) window[globalName] = prev;
        if (!LIBS[globalName] || typeof LIBS[globalName].read !== 'function') throw new Error(KBD_CONFIG.libFile + ' was injected but is not SheetJS (XLSX.read missing).');
        return LIBS[globalName];
      });
  }

  /* ------------------------------------------------------------------ CSS */
  function injectCSS() {
    if (document.getElementById('kbd-style')) return;
    var id = '#' + KBD_CONFIG.containerId;
    var css = [
      id + '{--ink:#191919;--ink2:#666;--ink3:#8a8a8a;--rule:#dcdcdc;--grid:#eeeeee;--bg:#fff;--hl:#f4f6f8;font-family:"Segoe UI Variable Text","Segoe UI Variable","Segoe UI","SF Pro Text",Inter,system-ui,sans-serif;color:var(--ink);background:var(--bg);display:block;min-height:560px;box-sizing:border-box;padding:20px 22px 18px;border-top:3px solid var(--ink);line-height:1.35}',
      id + ' *{box-sizing:border-box}',
      id + ' .kbd-head{display:flex;justify-content:space-between;align-items:flex-start;gap:16px;flex-wrap:wrap;margin-bottom:14px}',
      id + ' .kbd-title{font-size:20px;font-weight:600;margin:0;letter-spacing:-.01em}',
      id + ' .kbd-sub{font-size:12.5px;color:var(--ink2);margin-top:3px}',
      id + ' .kbd-tools{display:flex;gap:8px;align-items:center;flex-wrap:wrap}',
      id + ' .kbd-chip{font-size:11px;font-weight:600;letter-spacing:.06em;text-transform:uppercase;padding:3px 8px;border:1px solid var(--rule);color:var(--ink2)}',
      id + ' .kbd-chip.live{border-color:#008a17;color:#006b12}',
      id + ' .kbd-seg{display:inline-flex;border:1px solid var(--rule)}',
      id + ' .kbd-seg button,' + id + ' .kbd-btn{font:inherit;font-size:12.5px;background:var(--bg);color:var(--ink2);border:0;padding:5px 11px;cursor:pointer}',
      id + ' .kbd-seg button+button{border-left:1px solid var(--rule)}',
      id + ' .kbd-seg button[aria-pressed=true]{background:var(--ink);color:#fff}',
      id + ' .kbd-btn{border:1px solid var(--rule);display:inline-flex;gap:6px;align-items:center}',
      id + ' .kbd-btn[aria-pressed=true]{background:#e8f1f4;border-color:' + PROJ_COLOR + ';color:var(--ink)}',
      id + ' .kbd-btn:hover,' + id + ' .kbd-seg button[aria-pressed=false]:hover{color:var(--ink);background:var(--hl)}',
      id + ' .kbd-kpis{display:grid;grid-template-columns:repeat(auto-fit,minmax(112px,1fr));border-top:1px solid var(--rule);border-bottom:1px solid var(--rule);margin-bottom:14px}',
      id + ' .kbd-kpi{padding:10px 14px 11px 0}',
      id + ' .kbd-kpi+.kbd-kpi{padding-left:14px;border-left:1px solid var(--grid)}',
      id + ' .kbd-kpi b{display:flex;align-items:center;gap:5px;font-size:24px;font-weight:600;font-variant-numeric:tabular-nums;letter-spacing:-.01em}',
      id + ' .kbd-kpi span{font-size:12px;color:var(--ink2)}',
      id + ' .kbd-kpi-act{cursor:pointer;box-shadow:inset 0 -2px 0 #c62828}',
      id + ' .kbd-kpi-act:hover,' + id + ' .kbd-kpi-act.on{background:#fbf3f3}',
      id + ' .kbd-bar{display:flex;flex-wrap:wrap;align-items:center;gap:8px 10px;margin:0 0 10px}',
      id + ' .kbd-sp{flex:1}',
      id + ' .kbd-hbar{margin-top:-2px}',
      id + ' .kbd-strong{color:var(--ink);font-weight:600}',
      id + ' .kbd-gap{width:10px}',
      id + ' .kbd-win{display:inline-flex;align-items:center;gap:6px;flex-wrap:wrap}',
      id + ' .kbd-lbl{font-size:12px;color:var(--ink2)}',
      id + ' .kbd-date,' + id + ' .kbd-q{font:inherit;font-size:12.5px;border:1px solid var(--rule);padding:4px 7px;color:var(--ink);background:var(--bg);border-radius:0}',
      id + ' .kbd-q{min-width:240px;flex:1;max-width:360px}',
      id + ' .kbd-tr{margin-top:16px;border-top:1px solid var(--rule);padding-top:12px}',
      id + ' .kbd-tr-head{display:flex;align-items:center;gap:8px;margin-bottom:10px}',
      id + ' .kbd-tr-head h4{margin:0 10px 0 0;font-size:13px;font-weight:600}',
      id + ' .kbd-tr-month{font-size:13px;min-width:150px;text-align:center;font-variant-numeric:tabular-nums}',
      id + ' .kbd-ico{padding:4px 7px}',
      id + ' .kbd-tr-kpis{margin-bottom:8px}',
      id + ' .kbd-tr-kpis b{font-size:20px}',
      id + ' .kbd-tl{margin-top:16px;border-top:1px solid var(--rule);padding-top:12px}',
      id + ' .kbd-tl-head{display:flex;flex-wrap:wrap;align-items:center;gap:8px 12px;margin-bottom:8px}',
      id + ' .kbd-tl-head h4{margin:0 8px 0 0;font-size:13px;font-weight:600}',
      id + ' .kbd-n{color:var(--ink3);font-variant-numeric:tabular-nums}',
      id + ' .kbd-seg button[aria-pressed=true] .kbd-n{color:#cfcfcf}',
      id + ' .kbd-tl-box{max-height:440px;overflow:auto;border-top:1px solid var(--ink)}',
      id + ' .kbd-tl-box table{font-variant-numeric:normal}',
      id + ' .kbd-tl-box th,' + id + ' .kbd-tl-box td{text-align:left;white-space:normal;vertical-align:top}',
      id + ' .kbd-tl-box th:first-child,' + id + ' .kbd-tl-box td:first-child{position:static}',
      id + ' .kbd-tl-box thead th{position:sticky;top:0;background:var(--bg);cursor:pointer;user-select:none;border-bottom:1px solid var(--rule)}',
      id + ' .kbd-tl-box td:first-child,' + id + ' .kbd-tl-box td:nth-child(6),' + id + ' .kbd-tl-box td:nth-child(7){white-space:nowrap}',
      id + ' .kbd-sum{min-width:260px}',
      id + ' .kbd-mute{color:var(--ink3)}',
      id + ' .kbd-dot{display:inline-block;width:7px;height:7px;margin-right:6px;vertical-align:1px}',
      id + ' .kbd-late{font-size:11px;color:#a11d1d;font-weight:600;margin-left:4px}',
      id + ' .kbd-link{color:#0b5cad;text-decoration:none;border-bottom:1px solid rgba(11,92,173,.35)}',
      id + ' .kbd-link:hover{border-bottom-color:#0b5cad}',
      id + ' .kbd-legend{display:flex;flex-wrap:wrap;gap:4px 14px;margin:0 0 6px;font-size:12.5px}',
      id + ' .kbd-legend button{font:inherit;background:none;border:0;padding:2px 0;cursor:pointer;display:inline-flex;align-items:center;gap:6px;color:var(--ink)}',
      id + ' .kbd-legend button[aria-pressed=false]{color:var(--ink3);text-decoration:line-through}',
      id + ' .kbd-legend button[aria-pressed=false] i{opacity:.25}',
      id + ' .kbd-legend i{display:inline-block;width:10px;height:10px}',
      id + ' .kbd-plot{position:relative}',
      id + ' .kbd-plot svg{display:block;width:100%;overflow:visible}',
      id + ' .kbd-plot text{font-family:inherit}',
      id + ' .kbd-tip{position:absolute;pointer-events:none;background:#fff;border:1px solid var(--rule);box-shadow:0 2px 8px rgba(0,0,0,.08);padding:8px 10px;font-size:12px;min-width:170px;opacity:0;transition:opacity .12s;z-index:5}',
      id + ' .kbd-tip .t{font-weight:600;margin-bottom:5px}',
      id + ' .kbd-tip .r{display:flex;justify-content:space-between;gap:14px;font-variant-numeric:tabular-nums}',
      id + ' .kbd-tip .r i{display:inline-block;width:8px;height:8px;margin-right:6px}',
      id + ' .kbd-tip .tot{border-top:1px solid var(--grid);margin-top:4px;padding-top:4px;font-weight:600}',
      id + ' .kbd-detail{margin-top:16px;border-top:1px solid var(--rule);padding-top:12px}',
      id + ' .kbd-detail h4{margin:0 0 8px;font-size:13px;font-weight:600}',
      id + ' .kbd-cols{display:grid;grid-template-columns:repeat(auto-fit,minmax(220px,1fr));gap:14px}',
      id + ' .kbd-cols h5{margin:0 0 5px;font-size:11px;letter-spacing:.06em;text-transform:uppercase;color:var(--ink2);font-weight:600}',
      id + ' .kbd-list{max-height:180px;overflow:auto;font-size:12.5px;border-top:1px solid var(--grid)}',
      id + ' .kbd-list div{display:flex;justify-content:space-between;gap:10px;padding:3px 0;border-bottom:1px solid var(--grid)}',
      id + ' .kbd-list code{font-family:"Cascadia Mono",Consolas,monospace;font-size:12px}',
      id + ' .kbd-list span{color:var(--ink2);text-align:right}',
      id + ' .kbd-empty{font-size:12.5px;color:var(--ink3);padding:4px 0}',
      id + ' .kbd-table{overflow:auto}',
      id + ' table{border-collapse:collapse;font-size:12.5px;font-variant-numeric:tabular-nums;width:100%}',
      id + ' th,' + id + ' td{padding:5px 10px;border-bottom:1px solid var(--grid);text-align:right;white-space:nowrap}',
      id + ' th:first-child,' + id + ' td:first-child{text-align:left;position:sticky;left:0;background:var(--bg)}',
      id + ' thead th{border-bottom:1px solid var(--ink);font-weight:600}',
      id + ' tr.tot td{font-weight:600;border-top:1px solid var(--ink)}',
      id + ' .kbd-note{font-size:11.5px;color:var(--ink3);margin-top:10px}',
      id + ' .kbd-diag{padding:12px 14px;border:1px solid #c62828;color:#8f1d15;font:13px sans-serif}',
      id + ' .kbd-progress{font-size:13px;color:var(--ink2);padding:40px 0;text-align:center}',
      id + ' .kbd-grow{transform-box:fill-box;transform-origin:50% 100%;animation:kbdGrow .55s cubic-bezier(.34,1.56,.64,1) both}',
      '@keyframes kbdGrow{from{transform:scaleY(0)}to{transform:scaleY(1)}}',
      '@media (prefers-reduced-motion:reduce){' + id + ':not([data-motion=on]) .kbd-grow{animation:none}}'
    ].join('\n');
    var st = document.createElement('style'); st.id = 'kbd-style'; st.textContent = css; document.head.appendChild(st);
  }

  function showFatal(root, msg) {
    var d = root.querySelector('.kbd-diag');
    if (!d) { d = h('div', 'kbd-diag'); root.innerHTML = ''; root.appendChild(d); }
    d.textContent = 'KPI burndown — ' + msg;
  }

  /* ------------------------------------------------------------------ DATA: Confluence */
  function readConfig(root) {
    var c = {}; for (var k in KBD_CONFIG) c[k] = KBD_CONFIG[k];
    var map = { jql: 'data-jql', filter: 'data-filter', scopeJql: 'data-scope-jql', jiraBase: 'data-jira-base', historyWeeks: 'data-history-weeks', managerField: 'data-manager-field', managerCol: 'data-manager-col', assigneeCol: 'data-assignee-col', summaryCol: 'data-summary-col', jiraUrl: 'data-jira-url', dueCol: 'data-due-col', startRow: 'data-start-row', file: 'data-file', sheet: 'data-sheet', keyCol: 'data-key-col', statusCol: 'data-status-col', targetDate: 'data-target-date', title: 'data-title', libFile: 'data-lib' };
    for (var p in map) { var v = root.getAttribute(map[p]); if (v) c[p] = v.trim(); }
    c.startRow = Math.max(1, parseInt(c.startRow, 10) || 1);
    c.historyWeeks = Math.max(1, Math.min(104, parseInt(c.historyWeeks, 10) || 12));
    if (!c.jql && c.filter) c.jql = 'filter = ' + String(c.filter).replace(/[^0-9]/g, '');
    c.ctx = meta('ajs-context-path') || '';
    c.pageId = root.getAttribute('data-page-id') || meta('ajs-page-id') || '';
    c.libPage = root.getAttribute('data-lib-page') || c.pageId;
    return c;
  }

  function findAttachment(c) {
    var base = c.ctx + '/rest/api/content/' + c.pageId + '/child/attachment';
    var stem = function (t) { return String(t).replace(/\.(xlsx|xlsm|xls|csv|html?)$/i, '').trim().toLowerCase(); };
    var want = c.file ? stem(c.file) : '';
    return getJSON(base + '?limit=200&expand=version').then(function (j) {
      var xl = (j.results || []).filter(function (a) {
        return want ? stem(a.title) === want : /\.(xlsx|xlsm|xls|csv)$/i.test(a.title);
      });
      if (!xl.length) return null;
      xl.sort(function (a, b) { return new Date(b.version.when) - new Date(a.version.when); });
      return xl[0];
    });
  }

  // Returns [{number, when(Date|null)}] for every version of the attachment, oldest first.
  function listVersions(c, att) {
    var n = att.version.number, ctx = c.ctx;
    var fill = function (known) {
      var out = [];
      for (var i = 1; i <= n; i++) out.push({ number: i, when: known[i] ? new Date(known[i]) : null });
      out[n - 1].when = out[n - 1].when || new Date(att.version.when);
      return out;
    };
    // 1) experimental version list (DC 7.x+)
    return getJSON(ctx + '/rest/experimental/content/' + att.id + '/version?limit=200')
      .then(function (j) {
        var known = {}; (j.results || []).forEach(function (v) { known[v.number] = v.when; });
        if (!Object.keys(known).length) throw new Error('empty');
        return fill(known);
      })
      .catch(function () {
        // 2) one historical GET per version
        var known = {}, jobs = [];
        for (var i = 1; i <= n; i++) (function (v) {
          jobs.push(getJSON(ctx + '/rest/api/content/' + att.id + '?status=historical&version=' + v + '&expand=version')
            .then(function (j) { if (j.version && j.version.when) known[v] = j.version.when; })
            .catch(function () { /* unknown date */ }));
        })(i);
        return Promise.all(jobs).then(function () { return fill(known); });
      });
  }

  function downloadVersion(c, att, v, isLatest) {
    var url = c.ctx + '/download/attachments/' + c.pageId + '/' + encodeURIComponent(att.title) +
      (isLatest ? '?' : '?version=' + v + '&') + 'api=v2&t=' + Date.now();
    return fetch(url, { credentials: 'same-origin', cache: 'no-store' }).then(function (r) {
      if (!r.ok) throw new Error('Version ' + v + ' of ' + att.title + ' could not be downloaded (HTTP ' + r.status + ')');
      return r.arrayBuffer();
    });
  }

  /* ------------------------------------------------------------------ PARSE (col B = key, col C = status) */
  var KEY_HDR = /^(key|cl[eé]|issue ?key|cl[eé] du ticket)$/i;
  var STATUS_HDR = /^(status|statut|state|[eé]tat)$/i;
  var KEY_RX = /^[A-Z][A-Z0-9_]*-\d+$/i;          // Jira key, e.g. A6B2-1402
  var ASG_HDR = /^(assignee|responsable|personne assign[eé]e|assign[eé]e?)$/i;
  var CRE_HDR = /^(created|cr[eé]ation|cr[eé][eé]|date de cr[eé]ation)$/i;
  var MGR_HDR = /^(manager|managers|responsable hi[eé]rarchique)$/i;
  var SUM_HDR = /^(summary|r[eé]sum[eé]|titre|title)$/i;
  var DUE_HDR = /^(due ?date|due|date d'[eé]ch[eé]ance|[eé]ch[eé]ance|date limite)$/i;
  var MON = { jan: 0, janv: 0, feb: 1, 'fév': 1, fev: 1, 'févr': 1, fevr: 1, mar: 2, mars: 2, apr: 3, avr: 3, may: 4, mai: 4, jun: 5, juin: 5,
    jul: 6, juil: 6, aug: 7, 'aoû': 7, aou: 7, sep: 8, sept: 8, oct: 9, nov: 10, dec: 11, 'déc': 11 };
  function isoDay(y, mo, d) {
    var dt = new Date(y, mo, d);
    if (isNaN(dt) || dt.getMonth() !== mo || y < 2000 || y > 2100) return null;
    return y + '-' + ('0' + (mo + 1)).slice(-2) + '-' + ('0' + d).slice(-2);
  }
  function fullYear(t) { var y = +t; return t.length <= 2 ? 2000 + y : y; }
  // Due date from Jira export: Excel serial, "12-Feb-2027", "12/Feb/27", "12/02/2027" (dd/mm), "2027-02-12", French month names
  function parseDue(v, XLSX) {
    if (v == null || v === '') return null;
    if (typeof v === 'number') { if (v < 20000 || v > 90000) return null; var o = XLSX.SSF.parse_date_code(v); return o ? isoDay(o.y, o.m - 1, o.d) : null; }
    var t = String(v).trim().toLowerCase(), m;
    if ((m = t.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/))) return isoDay(+m[1], +m[2] - 1, +m[3]);
    if ((m = t.match(/^(\d{1,2})[\/\-. ]+([a-zéûè]{3,9})\.?[\/\-. ]+(\d{2,4})/))) {
      var w = m[2], mo = MON[w]; if (mo == null) mo = MON[w.slice(0, 4)]; if (mo == null) mo = MON[w.slice(0, 3)];
      return mo == null ? null : isoDay(fullYear(m[3]), mo, +m[1]);
    }
    if ((m = t.match(/^(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{2,4})/))) return isoDay(fullYear(m[3]), +m[2] - 1, +m[1]);
    return null;
  }
  function isoOf(d) { return d.getFullYear() + '-' + ('0' + (d.getMonth() + 1)).slice(-2) + '-' + ('0' + d.getDate()).slice(-2); }
  function dayOf(iso) { var a = iso.split('-'); return new Date(+a[0], +a[1] - 1, +a[2]); }
  function cell(r, i) { return String(r[i] == null ? '' : r[i]).replace(/\s+/g, ' ').trim(); }

  // Look for the "Key" / "Status" header row in a grid; returns {row, k, s} or null
  function findHeader(rows) {
    for (var ri = 0; ri < Math.min(rows.length, 30); ri++) {
      var r = rows[ri], k = -1, st = -1, du = -1, as = -1, su = -1, mg = -1, cr = -1;
      for (var ci = 0; ci < r.length; ci++) {
        var v = cell(r, ci);
        if (k < 0 && KEY_HDR.test(v)) k = ci; else if (st < 0 && STATUS_HDR.test(v)) st = ci; else if (du < 0 && DUE_HDR.test(v)) du = ci;
        else if (cr < 0 && CRE_HDR.test(v)) cr = ci; else if (mg < 0 && MGR_HDR.test(v)) mg = ci; else if (as < 0 && ASG_HDR.test(v)) as = ci; else if (su < 0 && SUM_HDR.test(v)) su = ci;
      }
      if (k >= 0 && st >= 0) return { row: ri, k: k, s: st, d: du, a: as, u: su, g: mg, c: cr };
    }
    return null;
  }
  function extract(rows, from, k, si, di, XLSX, ai, ui, ws, links, gi, ci2) {
    var map = {}, due = {}, info = {}, cre = {}, count = 0, dueBad = 0;
    for (var ri = from; ri < rows.length; ri++) {
      var key = cell(rows[ri], k), st = cell(rows[ri], si);
      if (!KEY_RX.test(key)) continue;          // skips titles, headers, "Generated at…" footers
      key = key.toUpperCase();
      map[key] = st || '(no status)'; count++;
      var kc = ws && ws[XLSX.utils.encode_cell({ r: ri, c: k })], url = (kc && kc.l && kc.l.Target) || (links && links[key]) || '';
      if (ci2 >= 0) { var cd = parseDue(rows[ri][ci2], XLSX); if (cd) cre[key] = cd; }
      info[key] = { c: cre[key] || '', g: gi >= 0 ? cell(rows[ri], gi) : '', a: ai >= 0 ? cell(rows[ri], ai) : '', s: ui >= 0 ? cell(rows[ri], ui).slice(0, 300) : '', u: /^https?:\/\//i.test(url) ? url : '' };
      if (di >= 0) {
        var raw = rows[ri][di], d = parseDue(raw, XLSX);
        if (d) due[key] = d; else if (cell(rows[ri], di)) dueBad++;
      }
    }
    return { map: map, due: due, info: info, cre: cre, count: count, dueBad: dueBad };
  }

  // Jira's HTML export: SheetJS drops <a href>, so read the links of the key cells ourselves.
  // Relative links (/browse/KEY) are resolved with the Jira address found elsewhere in the file.
  function htmlLinks(buf) {
    var head = new TextDecoder('utf-8').decode(new Uint8Array(buf, 0, Math.min(buf.byteLength, 4096)));
    if (!/<(html|table)/i.test(head) || typeof DOMParser === 'undefined') return null;
    var doc = new DOMParser().parseFromString(new TextDecoder('utf-8').decode(buf), 'text/html');
    var anchors = [].slice.call(doc.querySelectorAll('a[href]')), base = '', links = {};
    anchors.forEach(function (a) {
      var hr = a.getAttribute('href') || '', mm = hr.match(/^(https?:\/\/[^\/]+)(\/.*?)?\/browse\//i);
      if (!base && mm) base = mm[1] + (mm[2] || '');
    });
    if (!base) anchors.forEach(function (a) { var mm = (a.getAttribute('href') || '').match(/^(https?:\/\/[^\/]+)/i); if (!base && mm) base = mm[1]; });
    anchors.forEach(function (a) {
      var txt = (a.textContent || '').replace(/\s+/g, '').toUpperCase(), hr = a.getAttribute('href') || '';
      if (!KEY_RX.test(txt) || links[txt]) return;
      if (/^https?:\/\//i.test(hr)) links[txt] = hr;
      else if (base && hr.charAt(0) === '/') {
        var origin = base.match(/^https?:\/\/[^\/]+/i)[0], ctxp = base.slice(origin.length);
        links[txt] = origin + (ctxp && hr.indexOf(ctxp + '/') !== 0 ? ctxp : '') + hr;
      }
    });
    return links;
  }

  // Jira's "Excel" export is an HTML page with several tables (title / issues / footer);
  // SheetJS turns each table into a sheet. We scan every sheet for the Key/Status header,
  // and fall back to columns B/C from row 4 if no header is found.
  function parseWorkbook(XLSX, buf, c) {
    var wb = XLSX.read(buf, { type: 'array', cellDates: false, raw: true });   // raw: keep Jira date text as written
    var best = null, info = [], links = null;
    try { links = htmlLinks(buf); } catch (e) { links = null; }
    wb.SheetNames.forEach(function (name) {
      var ws = wb.Sheets[name]; if (!ws || !ws['!ref']) return;
      var rg = XLSX.utils.decode_range(ws['!ref']); rg.s.c = 0; rg.s.r = 0;
      var rows = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: '', range: rg, blankrows: true });
      var hd = findHeader(rows), res, how;
      var col = function (L) { return XLSX.utils.decode_col(String(L).toUpperCase()); };
      var dueIdx = col(c.dueCol), asgIdx = col(c.assigneeCol), sumIdx = col(c.summaryCol), mgrIdx = col(c.managerCol);
      if (hd) { res = extract(rows, hd.row + 1, hd.k, hd.s, hd.d >= 0 ? hd.d : dueIdx, XLSX, hd.a >= 0 ? hd.a : asgIdx, hd.u >= 0 ? hd.u : sumIdx, ws, links, hd.g >= 0 ? hd.g : mgrIdx, hd.c); how = 'header'; }
      else { res = extract(rows, c.startRow - 1, col(c.keyCol), col(c.statusCol), dueIdx, XLSX, asgIdx, sumIdx, ws, links, mgrIdx); how = 'cols ' + c.keyCol + '/' + c.statusCol; }
      info.push(name + ': ' + rows.length + ' rows, ' + res.count + ' tickets (' + how + ')');
      if (!best || res.count > best.count) best = { map: res.map, due: res.due, cre: res.cre, info: res.info, dueBad: res.dueBad, count: res.count, sheet: name };
    });
    if (!best || !best.count) {
      var e = new Error('No Jira ticket found in the file (looked for a "Key" and a "Status" column, then columns ' + c.keyCol + '/' + c.statusCol + ' from row ' + c.startRow + '). Sheets read: ' + (info.join(' · ') || 'none'));
      e.kbdParse = true; throw e;
    }
    return { map: best.map, due: best.due, cre: best.cre, info: best.info, dueBad: best.dueBad, sheet: best.sheet, rows: best.count, sheets: info };
  }

  function loadSnapshots(c, att, versions, XLSX, progress) {
    var out = new Array(versions.length), done = 0;
    var jobs = versions.map(function (v, idx) {
      var isLatest = v.number === att.version.number;
      var ck = 'kbd:v5:' + att.id + ':' + v.number + ':' + c.keyCol + c.statusCol + ':' + (c.sheet || '');
      var cached = isLatest ? null : cacheGet(ck);
      var p = cached ? Promise.resolve(cached) : downloadVersion(c, att, v.number, isLatest).then(function (buf) {
        var parsed = parseWorkbook(XLSX, buf, c);
        if (!isLatest) cacheSet(ck, { map: parsed.map, due: parsed.due, cre: parsed.cre, dueBad: parsed.dueBad });   // assignee/summary only needed for the last upload
        return parsed;
      });
      return p.then(function (parsed) {
        out[idx] = { version: v.number, when: v.when, map: parsed.map, due: parsed.due || {}, cre: parsed.cre || {}, info: parsed.info || {}, dueBad: parsed.dueBad || 0 };
        progress(++done, versions.length);
      });
    });
    // limit concurrency softly: Confluence handles a few parallel downloads well
    return Promise.all(jobs).then(function () { return out; });
  }

  /* ------------------------------------------------------------------ MODEL */
  function buildModel(snaps, c) {
    var hasDates = snaps.every(function (s) { return s.when instanceof Date && !isNaN(s.when); });
    var list = snaps.slice();
    var collapsed = 0;
    if (hasDates) {
      list.sort(function (a, b) { return a.when - b.when || a.version - b.version; });
      if (c.onePerDay) {
        var byDay = {}, order = [];
        list.forEach(function (s) { var k = new Date(s.when.getFullYear(), s.when.getMonth(), s.when.getDate()).getTime(); if (!byDay[k]) order.push(k); byDay[k] = s; });
        collapsed = list.length - order.length;
        list = order.map(function (k) { return byDay[k]; });
      }
    } else list.sort(function (a, b) { return a.version - b.version; });

    // status catalogue (case-insensitive), ordered by workflow then by volume
    var canon = {}, volume = {};
    list.forEach(function (s) { for (var k in s.map) { var st = s.map[k], lk = st.toLowerCase(); if (!canon[lk]) canon[lk] = st; volume[lk] = (volume[lk] || 0) + 1; } });
    var orderIdx = {}; c.statusOrder.forEach(function (s, i) { orderIdx[s.toLowerCase()] = i; });
    var keys = Object.keys(canon).sort(function (a, b) {
      var ia = a in orderIdx ? orderIdx[a] : 999, ib = b in orderIdx ? orderIdx[b] : 999;
      return ia - ib || volume[b] - volume[a] || a.localeCompare(b);
    });
    var fold = {};
    if (keys.length > c.maxStatuses) {
      var keep = keys.slice().sort(function (a, b) { return volume[b] - volume[a]; }).slice(0, c.maxStatuses - 1);
      keys.forEach(function (k) { if (keep.indexOf(k) < 0) fold[k] = true; });
      keys = keys.filter(function (k) { return !fold[k]; }).concat(['__other']);
      canon.__other = 'Other';
    }
    var statuses = keys.map(function (k, i) {
      return { id: k, label: canon[k], color: k === '__other' ? OTHER_COLOR : PALETTE[i % PALETTE.length], folded: k === '__other' ? Object.keys(fold).map(function (f) { return canon[f]; }) : null };
    });
    var sidOf = function (st) { var lk = st.toLowerCase(); return fold[lk] ? '__other' : lk; };

    var points = list.map(function (s, i) {
      var counts = {}; statuses.forEach(function (st) { counts[st.id] = 0; });
      var total = 0;
      for (var k in s.map) { counts[sidOf(s.map[k])]++; total++; }
      var prev = i > 0 ? list[i - 1].map : null, closed = [], added = [], moved = [];
      if (prev) {
        for (var pk in prev) if (!(pk in s.map)) closed.push({ key: pk, status: prev[pk] });
        for (var ck in s.map) {
          if (!(ck in prev)) added.push({ key: ck, status: s.map[ck] });
          else if (prev[ck].toLowerCase() !== s.map[ck].toLowerCase()) moved.push({ key: ck, from: prev[ck], to: s.map[ck] });
        }
      }
      var srt = function (a, b) { return a.key.localeCompare(b.key, undefined, { numeric: true }); };
      return { idx: i, when: s.when, label: s.label, title: s.title, version: s.version, counts: counts, total: total, closed: closed.sort(srt), added: added.sort(srt), moved: moved.sort(srt) };
    });

    var first = list[0] ? list[0].map : {}, last = list.length ? list[list.length - 1].map : {};
    var closedSinceStart = 0; for (var fk in first) if (!(fk in last)) closedSinceStart++;
    var addedSinceStart = 0; for (var lk2 in last) if (!(lk2 in first)) addedSinceStart++;

    // forecast: least squares on the last N points (days → total)
    var forecast = null, velocity = null;
    if (hasDates && points.length >= 3) {
      var lastT = points[points.length - 1].when.getTime();
      var win = points.filter(function (p) { return lastT - p.when.getTime() <= c.trendWindow * 7 * DAY; });
      if (win.length < 3) win = points.slice(-3);
      var t0 = win[0].when.getTime(), xs = win.map(function (p) { return (p.when - t0) / DAY; }), ys = win.map(function (p) { return p.total; });
      var n = xs.length, mx = xs.reduce(function (a, b) { return a + b; }) / n, my = ys.reduce(function (a, b) { return a + b; }) / n;
      var num = 0, den = 0; for (var q = 0; q < n; q++) { num += (xs[q] - mx) * (ys[q] - my); den += (xs[q] - mx) * (xs[q] - mx); }
      var slope = den ? num / den : 0;
      velocity = -slope * 7;
      var lastP = points[points.length - 1];
      if (slope < 0 && lastP.total > 0) {
        var days = lastP.total / -slope;
        if (days < 730) forecast = new Date(lastP.when.getTime() + days * DAY);
      }
    }
    var target = null;
    if (c.targetDate && /^\d{4}-\d{2}-\d{2}$/.test(c.targetDate)) { var tp = c.targetDate.split('-'); target = new Date(+tp[0], +tp[1] - 1, +tp[2]); }
    // projection: each open ticket of the last upload is expected to close on its due date
    var proj = null, lastS = list[list.length - 1];
    if (lastS && lastS.due && Object.keys(lastS.due).length) {
      var ref = lastS.when instanceof Date && !isNaN(lastS.when) ? lastS.when : new Date();
      var t0 = new Date(ref.getFullYear(), ref.getMonth(), ref.getDate());
      var keysL = Object.keys(lastS.map), future = [], overdue = [], noDue = 0, noDueKeys = [];
      keysL.forEach(function (k) {
        var iso = lastS.due[k]; if (!iso) { noDue++; noDueKeys.push({ key: k, status: lastS.map[k] }); return; }
        var d = dayOf(iso); (d < t0 ? overdue : future).push({ key: k, d: d });
      });
      future.sort(function (a, b) { return a.d - b.d; });
      var maxH = new Date(t0.getFullYear(), t0.getMonth() + c.projectionMonths + 1, 0);
      var lastDue = future.length ? future[future.length - 1].d : t0;
      var horizon = new Date(Math.min(maxH, new Date(lastDue.getFullYear(), lastDue.getMonth() + 1, 0)));
      if (horizon - t0 < 28 * DAY) horizon = new Date(t0.getFullYear(), t0.getMonth() + 2, 0);
      var beyond = future.filter(function (f) { return f.d > horizon; }).length;
      var openAfter = function (day) { var n = 0; future.forEach(function (f) { if (f.d > day) n++; }); return n; };
      var steps = [], seen = {};
      future.forEach(function (f) { if (f.d > horizon) return; var k = f.d.getTime(); if (seen[k]) return; seen[k] = 1; steps.push({ d: f.d, open: openAfter(f.d) }); });
      var months = [];
      for (var mc = new Date(t0.getFullYear(), t0.getMonth(), 1); mc <= horizon; mc = new Date(mc.getFullYear(), mc.getMonth() + 1, 1)) {
        var me = new Date(mc.getFullYear(), mc.getMonth() + 1, 0);
        var inM = future.filter(function (f) { return f.d >= mc && f.d <= me; });
        months.push({ start: mc, end: me, due: inM.length, keys: inM.map(function (f) { return f.key; }), openEnd: openAfter(me) });
      }
      noDueKeys.sort(function (a, b) { return a.key.localeCompare(b.key, undefined, { numeric: true }); });
      proj = { t0: t0, horizon: horizon, total: keysL.length, base: keysL.length - noDue, overdue: overdue.length, overdueKeys: overdue.map(function (f) { return f.key; }).sort(), noDue: noDue, noDueKeys: noDueKeys, beyond: beyond,
        start: keysL.length - noDue - overdue.length, floor: beyond, steps: steps, months: months, dueBad: lastS.dueBad || 0,
        next30: future.filter(function (f) { return f.d - t0 <= 30 * DAY; }).length, lastDue: future.length ? lastDue : null };
    }
    // ticket list of the last upload: overdue / upcoming due date / no due date
    var tickets = [];
    if (lastS) {
      var tRef = lastS.when instanceof Date && !isNaN(lastS.when) ? lastS.when : new Date();
      var tDay = new Date(tRef.getFullYear(), tRef.getMonth(), tRef.getDate());
      Object.keys(lastS.map).forEach(function (k) {
        var iso = lastS.due && lastS.due[k], d = iso ? dayOf(iso) : null, inf = (lastS.info && lastS.info[k]) || {};
        var cIso = inf.c || (lastS.cre && lastS.cre[k]) || '';
        tickets.push({ created: cIso ? dayOf(cIso) : null, key: k, url: inf.u || '', status: lastS.map[k], assignee: inf.a || '', manager: inf.g || '', summary: inf.s || '', due: d, cat: !d ? 'nodue' : d < tDay ? 'overdue' : 'upcoming' });
      });
    }
    var urlOf = {}, browseBase = '';
    tickets.forEach(function (t) { if (t.url) { urlOf[t.key] = t.url; if (!browseBase && t.url.slice(-t.key.length).toUpperCase() === t.key) browseBase = t.url.slice(0, -t.key.length); } });
    if (!browseBase && c.jiraUrl) browseBase = c.jiraUrl.replace(/\/?$/, '/');
    var keyUrl = function (k) { return urlOf[k] || (browseBase ? browseBase + k : ''); };
    return { keyUrl: keyUrl, tickets: tickets, proj: proj, points: points, statuses: statuses, hasDates: hasDates, collapsed: collapsed, closedSinceStart: closedSinceStart, addedSinceStart: addedSinceStart, forecast: forecast, velocity: velocity, target: target };
  }

  /* ------------------------------------------------------------------ DEMO DATA */
  function demoSnapshots() {
    var sts = ['To Do', 'Blocked', 'In Progress', 'In Review', 'Testing'];
    var mix = [0.42, 0.08, 0.25, 0.13, 0.12];
    var seed = 11; var rnd = function () { seed = (seed * 9301 + 49297) % 233280; return seed / 233280; };
    var map = {}, next = 1;
    for (var i = 0; i < 140; i++) { var r = rnd(), acc = 0, s = sts[0]; for (var j = 0; j < sts.length; j++) { acc += mix[j]; if (r < acc) { s = sts[j]; break; } } map['A6PMO-' + (next++)] = s; }
    var out = [], d0 = weekStart(new Date()); d0.setDate(d0.getDate() - 7 * 11);
    for (var w = 0; w < 12; w++) {
      var copy = {}; for (var k in map) copy[k] = map[k];
      out.push({ version: w + 1, when: new Date(d0.getTime() + w * 7 * DAY + 3 * DAY), map: copy });
      // evolve: close tickets in Testing, move others forward, add a few new
      for (var k2 in map) {
        var st = map[k2], x = rnd();
        if (st === 'Testing' && x < 0.6) delete map[k2];
        else if (st === 'In Review' && x < 0.45) map[k2] = 'Testing';
        else if (st === 'In Progress' && x < 0.35) map[k2] = 'In Review';
        else if (st === 'Blocked' && x < 0.25) map[k2] = 'In Progress';
        else if (st === 'To Do' && x < 0.16) map[k2] = x < 0.03 ? 'Blocked' : 'In Progress';
      }
      var adds = Math.floor(rnd() * 4); for (var a = 0; a < adds; a++) map['A6PMO-' + (next++)] = 'To Do';
    }
    return out;
  }

  /* ------------------------------------------------------------------ START */
  function start(root) {
    injectCSS();
    var c = readConfig(root);
    var saved = cacheGet('kbd:ui') || {};
    var state = { flowMin: !!saved.flowMin, lmon: 'all', trend: saved.trend !== false, tm: null, changes: saved.changes !== false, hist: true, win: 'all', until: null, list: saved.list !== false, lcat: 'all', lq: '', lsort: { k: 'due', dir: 1 }, proj: true, view: 'stack', mode: 'chart', hidden: {}, sel: null, source: null, model: null };

    root.innerHTML = '';
    var head = h('div', 'kbd-head');
    var titles = h('div'); var tEl = h('h3', 'kbd-title'); tEl.textContent = c.title; var sub = h('div', 'kbd-sub', 'Loading…');
    titles.appendChild(tEl); titles.appendChild(sub);
    var tools = h('div', 'kbd-tools');
    head.appendChild(titles); head.appendChild(tools);
    var kpis = h('div', 'kbd-kpis'), bar = h('div', 'kbd-bar'), legend = h('div', 'kbd-legend'), body = h('div'), trendWrap = h('div', 'kbd-tr'), listWrap = h('div', 'kbd-tl'), detail = h('div', 'kbd-detail'), note = h('div', 'kbd-note');
    [head, kpis, bar, legend, body, listWrap, trendWrap, detail, note].forEach(function (e) { root.appendChild(e); });
    body.innerHTML = '<div class="kbd-progress">Reading the weekly Excel history…</div>';

    var chip = h('span', 'kbd-chip'), seg = h('div', 'kbd-seg'), seg2 = h('div', 'kbd-seg');
    var mkSeg = function (parent, items, key) {
      items.forEach(function (it) {
        var b = h('button'); b.type = 'button'; b.textContent = it[1]; b.setAttribute('data-v', it[0]);
        b.addEventListener('click', function () { state[key] = it[0]; render(); });
        parent.appendChild(b);
      });
    };
    mkSeg(seg, [['stack', 'Stacked'], ['lines', 'By status']], 'view');
    mkSeg(seg2, [['chart', 'Chart'], ['table', 'Table']], 'mode');
    var projBtn = h('button', 'kbd-btn', '<i style="display:inline-block;width:14px;height:3px;background:' + PROJ_COLOR + ';opacity:.75"></i><span>Projection</span>'); projBtn.type = 'button';
    projBtn.title = 'Projection of closures based on the Due Date column';
    projBtn.addEventListener('click', function () { state.proj = !state.proj; if (!state.proj) state.hist = true; render(); });
    var histBtn = h('button', 'kbd-btn', '<i style="display:inline-block;width:8px;height:12px;background:#257de0"></i><span>History</span>'); histBtn.type = 'button';
    histBtn.title = 'Show or hide the actual bars (uploads)';
    histBtn.addEventListener('click', function () { state.hist = !state.hist; if (!state.hist) state.proj = true; render(); });
    var winBox = h('div', 'kbd-win'), winLbl = h('span', 'kbd-lbl'); winLbl.textContent = 'Window';
    var seg3 = h('div', 'kbd-seg');
    [['3', '3M'], ['6', '6M'], ['12', '12M'], ['all', 'All']].forEach(function (it) {
      var b = h('button'); b.type = 'button'; b.textContent = it[1]; b.setAttribute('data-v', it[0]);
      b.addEventListener('click', function () { state.win = it[0]; state.until = null; untilIn.value = ''; render(); });
      seg3.appendChild(b);
    });
    var untilIn = document.createElement('input'); untilIn.type = 'date'; untilIn.className = 'kbd-date'; untilIn.title = 'Show the projection until this date';
    untilIn.addEventListener('change', function () {
      var v = untilIn.value; if (!/^\d{4}-\d{2}-\d{2}$/.test(v)) return;
      state.win = 'date'; state.until = dayOf(v); render();
    });
    var untilLbl = h('span', 'kbd-lbl'); untilLbl.textContent = 'until';
    [winLbl, seg3, untilLbl, untilIn].forEach(function (e) { winBox.appendChild(e); });
    var spacer = h('span', 'kbd-sp');
    var pngBtn = h('button', 'kbd-btn', ICON.dl + '<span>PNG</span>'); pngBtn.type = 'button'; pngBtn.title = 'Export the chart as PNG';
    var pdfBtn = h('button', 'kbd-btn', ICON.dl + '<span>PDF</span>'); pdfBtn.type = 'button'; pdfBtn.title = 'Export the chart as PDF (A4 landscape)';
    pngBtn.addEventListener('click', function () { exportChart('png'); });
    pdfBtn.addEventListener('click', function () { exportChart('pdf'); });
    [seg, histBtn, projBtn, winBox, spacer, pngBtn, pdfBtn].forEach(function (e) { bar.appendChild(e); });
    var hbar = h('div', 'kbd-bar kbd-hbar');
    var hLbl = h('span', 'kbd-lbl kbd-strong'); hLbl.textContent = 'History';
    var segH = h('div', 'kbd-seg'), fromIn = document.createElement('input'), toIn = document.createElement('input');
    fromIn.type = toIn.type = 'date'; fromIn.className = toIn.className = 'kbd-date';
    fromIn.title = 'History start'; toIn.title = 'History end (empty = today)';
    var fromLbl = h('span', 'kbd-lbl'), toLbl = h('span', 'kbd-lbl'); fromLbl.textContent = 'from'; toLbl.textContent = 'to';
    var gLbl = h('span', 'kbd-lbl kbd-strong'); gLbl.textContent = 'Bars';
    var segG = h('div', 'kbd-seg');
    var setPreset = function (v) {
      var t = new Date(), t0 = new Date(t.getFullYear(), t.getMonth(), t.getDate());
      state.hpreset = v; state.hto = null;
      if (v === 'all') state.hfrom = state.src === 'jira' ? new Date(t0.getFullYear() - 5, t0.getMonth(), t0.getDate()) : null;
      else { var mo = { '3m': 3, '6m': 6, '1y': 12, '2y': 24 }[v]; state.hfrom = new Date(t0.getFullYear(), t0.getMonth() - mo, t0.getDate()); }
      if (v === '2y' || v === 'all') { if (state.gran === 'week' && state.src === 'jira') state.gran = 'month'; }
      applyHistory();
    };
    var mkBtns = function (parent, items, onClick) {
      items.forEach(function (it) { var b = h('button'); b.type = 'button'; b.textContent = it[1]; b.setAttribute('data-v', it[0]); b.addEventListener('click', function () { onClick(it[0]); }); parent.appendChild(b); });
    };
    mkBtns(segH, [['3m', '3M'], ['6m', '6M'], ['1y', '1Y'], ['2y', '2Y'], ['all', 'All']], setPreset);
    mkBtns(segG, [['upload', 'Upload'], ['week', 'Week'], ['month', 'Month'], ['year', 'Year']], function (v) { state.gran = v; applyHistory(); });
    fromIn.addEventListener('change', function () { if (!/^\d{4}-\d{2}-\d{2}$/.test(fromIn.value)) return; state.hpreset = 'custom'; state.hfrom = dayOf(fromIn.value); applyHistory(); });
    toIn.addEventListener('change', function () { state.hpreset = 'custom'; state.hto = /^\d{4}-\d{2}-\d{2}$/.test(toIn.value) ? dayOf(toIn.value) : null; applyHistory(); });
    [hLbl, segH, fromLbl, fromIn, toLbl, toIn, h('span', 'kbd-gap'), gLbl, segG].forEach(function (e) { hbar.appendChild(e); });
    root.insertBefore(hbar, legend);
    var listBtn = h('button', 'kbd-btn', ICON.list + '<span>Tickets</span>'); listBtn.type = 'button'; listBtn.title = 'Show or hide the ticket list';
    listBtn.addEventListener('click', function () { state.list = !state.list; saveUi(); render(); });
    var chgBtn = h('button', 'kbd-btn', ICON.list + '<span>Changes</span>'); chgBtn.type = 'button'; chgBtn.title = 'Show or hide the changes between uploads (closed / status changes / new)';
    chgBtn.addEventListener('click', function () { state.changes = !state.changes; saveUi(); render(); });
    function saveUi() { cacheSet('kbd:ui', { list: state.list, changes: state.changes, trend: state.trend, flowMin: state.flowMin }); }
    var trBtn = h('button', 'kbd-btn', ICON.trend + '<span>Opened vs closed</span>'); trBtn.type = 'button'; trBtn.title = 'Show or hide the opened vs closed trend';
    trBtn.addEventListener('click', function () { state.trend = !state.trend; saveUi(); render(); });
    var refresh = h('button', 'kbd-btn', ICON.refresh + '<span>Refresh</span>'); refresh.type = 'button';
    refresh.addEventListener('click', function () { DATA = {}; root.removeAttribute('data-kbd-mounted'); root.innerHTML = ''; mountOne(root); });
    [chip, seg2, trBtn, listBtn, chgBtn, refresh].forEach(function (e) { tools.appendChild(e); });

    var ro = null, lastW = 0;
    if (window.ResizeObserver) { ro = new ResizeObserver(function () { var w = root.clientWidth; if (Math.abs(w - lastW) > 8 && state.model) { lastW = w; render(); } }); ro.observe(root); }

    function setSource(live, text, label) { chip.className = 'kbd-chip' + (live ? ' live' : ''); chip.textContent = live ? (label || 'Live · Confluence') : 'Demo data'; sub.textContent = text; }

    function useDemo(reason) {
      state.src = null;
      state.model = buildModel(demoSnapshots(), c);
      setSource(false, reason);
      render();
    }

    if (!c.pageId) { useDemo('Not inside a Confluence page — showing demo data.'); return Promise.resolve(); }

    var now0 = new Date(), today0 = new Date(now0.getFullYear(), now0.getMonth(), now0.getDate());
    state.src = c.jql ? 'jira' : 'excel';
    state.gran = c.jql ? 'week' : 'upload';
    state.hpreset = c.jql ? 'w' + c.historyWeeks : 'all';
    state.hfrom = c.jql ? new Date(today0.getTime() - c.historyWeeks * 7 * DAY) : null;
    state.hto = null;
    function unitName() { return { week: 'week', month: 'month', year: 'year', upload: 'upload' }[state.gran] || 'point'; }

    function getJira(from) {
      var k = ['jira', c.jiraBase, c.jql, c.scopeJql, c.managerField, isoOf(from)].join('|');
      if (!DATA[k]) {
        var L = [];
        DATA[k] = { progress: L, p: loadJira(c, from, function (d, n) { L.forEach(function (f) { f(d, n); }); }) };
        DATA[k].p.catch(function () { delete DATA[k]; });
      }
      DATA[k].progress.push(function (d, n) { body.innerHTML = '<div class="kbd-progress">Reading Jira: ' + d + ' / ' + n + ' tickets…</div>'; });
      return DATA[k].p;
    }
    function getExcel() {
      var k = [c.ctx, c.pageId, c.file, c.sheet, c.keyCol, c.statusCol, c.dueCol, c.libPage].join('|');
      if (!DATA[k]) {
        var L = [];
        DATA[k] = { progress: L, p: findAttachment(c).then(function (att) {
          if (!att) return { att: null };
          return Promise.all([listVersions(c, att), loadLib(libUrls(c), 'XLSX')])
            .then(function (r) { return loadSnapshots(c, att, r[0], r[1], function (d, n) { L.forEach(function (f) { f(d, n, att); }); }); })
            .then(function (snaps) { return { att: att, snaps: snaps }; });
        }) };
        DATA[k].p.catch(function () { delete DATA[k]; });
      }
      DATA[k].progress.push(function (d, n, att) { body.innerHTML = '<div class="kbd-progress">Reading version ' + d + ' / ' + n + ' of ' + esc(att.title) + '…</div>'; });
      return DATA[k].p;
    }

    // rebuild the model for the chosen period and bar size (no new download unless Jira needs older data)
    function rebuild() {
      var now = new Date(), to = state.hto ? new Date(Math.min(state.hto.getTime() + DAY - 1000, now.getTime())) : now;
      var snaps;
      if (state.src === 'jira') {
        var from = state.hfrom < state.jd.from ? state.jd.from : state.hfrom;
        snaps = jiraSnaps(state.jd, buckets(from, to, state.gran));
      } else {
        var f0 = state.hfrom || new Date(0);
        snaps = excelSnaps(state.raw, f0, to, state.gran);
      }
      if (!snaps.length) { body.innerHTML = '<div class="kbd-empty" style="padding:30px 0">No upload in this period. Choose a wider history period.</div>'; return; }
      var m = buildModel(snaps, c);
      if (state.src === 'excel' && state.gran !== 'upload') m.collapsed = 0;
      // closures (date each ticket was closed) and due dates, for the monthly closure trend
      var closures = [], dues = [];
      if (state.src === 'jira') {
        state.jd.items.forEach(function (it) {
          var rd = it.resolved && it.f.resolutiondate ? jdate(it.f.resolutiondate) : null;
          if (rd && !isNaN(rd)) closures.push({ key: it.key, d: rd });
          if (it.f.duedate) dues.push({ key: it.key, d: dayOf(String(it.f.duedate).slice(0, 10)) });
        });
      } else if (state.raw) {
        var rs = state.raw.filter(function (x) { return x.when instanceof Date; }).sort(function (a, b) { return a.when - b.when; });
        for (var ri = 1; ri < rs.length; ri++) for (var kk in rs[ri - 1].map) if (!(kk in rs[ri].map)) closures.push({ key: kk, d: rs[ri].when });
        var lastR = rs[rs.length - 1];
        if (lastR && lastR.due) for (var dk in lastR.due) dues.push({ key: dk, d: dayOf(lastR.due[dk]) });
      }
      var opened = [];
      if (state.src === 'jira') state.jd.items.forEach(function (it) { if (it.created && !isNaN(it.created)) opened.push({ key: it.key, d: it.created }); });
      else if (state.raw) {
        var seenK = {}, rs2 = state.raw.filter(function (x) { return x.when instanceof Date; }).sort(function (a, b) { return a.when - b.when; });
        rs2.forEach(function (sn, si) {
          for (var k2 in sn.map) {
            if (seenK[k2]) continue;
            var cIso = (sn.cre && sn.cre[k2]) || '';
            if (cIso) { seenK[k2] = 1; opened.push({ key: k2, d: dayOf(cIso) }); }
            else if (si > 0) { seenK[k2] = 1; opened.push({ key: k2, d: sn.when }); }   // no Created column: first upload where it appears
          }
        });
      }
      m.closures = closures; m.dues = dues; m.opened = opened;
      m.jira = state.src === 'jira'; m.scopeFull = state.jd && state.jd.scopeFull; m.managerField = state.jd && state.jd.mgr;
      state.model = m; state.sel = null;
      var last = m.points[m.points.length - 1], first = m.points[0];
      var per = first && first.when ? ' · history ' + fmtDate(first.when, true) + ' → ' + (state.hto ? fmtDate(to, true) : 'now') : '';
      if (m.jira) setSource(true, 'Source: Jira (live)' + per + ' · read ' + fmtDate(now, true) + ' ' + fmtTime(now), 'Live · Jira');
      else setSource(true, 'Source: ' + state.attTitle + ' · ' + m.points.length + ' bar' + (m.points.length > 1 ? 's' : '') + per +
        (last && last.when ? ' · last upload ' + fmtDate(last.when, true) : ''));
      render();
    }
    // called by the history controls
    function applyHistory() {
      if (state.src === 'jira' && state.jd && state.hfrom < state.jd.from) {
        body.innerHTML = '<div class="kbd-progress">Loading older Jira history…</div>';
        return getJira(state.hfrom).then(function (jd) { state.jd = jd; rebuild(); })
          .catch(function (e) { showFatal(root, e && e.message ? e.message : String(e)); });
      }
      rebuild();
    }
    state.applyHistory = applyHistory;

    if (c.jql) {
      body.innerHTML = '<div class="kbd-progress">Connecting to Jira…</div>';
      return getJira(state.hfrom).then(function (jd) { state.jd = jd; state.attTitle = 'Jira'; rebuild(); });
    }
    return getExcel().then(function (res) {
      var att = res.att;
      if (!att) { useDemo('No attachment named "' + (c.file || '*.xlsx') + '" on this page yet — demo data. Download the Jira export, rename it ' + (c.file || 'JIRA') + ' and attach it.'); return; }
      state.raw = res.snaps; state.attTitle = att.title; state.versions = res.snaps.length;
      rebuild();
    });

    /* ---------------------------------------------------------------- RENDER */
    function render() {
      var m = state.model; if (!m) return;
      lastW = root.clientWidth;
      [].forEach.call(seg.children, function (b) { b.setAttribute('aria-pressed', String(b.getAttribute('data-v') === state.view)); });
      [].forEach.call(seg2.children, function (b) { b.setAttribute('aria-pressed', String(b.getAttribute('data-v') === state.mode)); });
      var projOK = !!(m.proj && state.view === 'stack');
      bar.style.display = state.mode === 'chart' ? '' : 'none';
      hbar.style.display = state.src && (state.mode === 'table' || !(state.proj && m.proj && state.view === 'stack' && !state.hist)) ? '' : 'none';
      [].forEach.call(segH.children, function (b) { b.setAttribute('aria-pressed', String(b.getAttribute('data-v') === state.hpreset)); });
      [].forEach.call(segG.children, function (b) {
        var v = b.getAttribute('data-v'); b.setAttribute('aria-pressed', String(v === state.gran));
        b.style.display = v === 'upload' && state.src === 'jira' ? 'none' : '';
      });
      var p0 = m.points[0];
      fromIn.value = state.hfrom ? isoOf(state.hfrom) : (p0 && p0.when ? isoOf(p0.when) : '');
      toIn.value = state.hto ? isoOf(state.hto) : '';
      toIn.max = isoOf(new Date());
      projBtn.style.display = histBtn.style.display = projOK ? '' : 'none';
      winBox.style.display = projOK && state.proj ? '' : 'none';
      projBtn.setAttribute('aria-pressed', String(!!state.proj));
      histBtn.setAttribute('aria-pressed', String(!projOK || !!state.hist));
      listBtn.setAttribute('aria-pressed', String(!!state.list));
      chgBtn.setAttribute('aria-pressed', String(!!state.changes));
      trBtn.setAttribute('aria-pressed', String(!!state.trend));
      detail.style.display = state.changes ? '' : 'none';
      [].forEach.call(seg3.children, function (b) { b.setAttribute('aria-pressed', String(state.win !== 'date' && b.getAttribute('data-v') === state.win)); });
      if (m.proj && !untilIn.min) { untilIn.min = isoOf(new Date(m.proj.t0.getTime() + 7 * DAY)); }
      if (state.sel == null || state.sel >= m.points.length) state.sel = m.points.length - 1;
      renderKpis(m); renderLegend(m);
      body.innerHTML = '';
      if (!m.points.length) { body.innerHTML = '<div class="kbd-empty">The Excel has no rows in columns ' + esc(c.keyCol) + '/' + esc(c.statusCol) + '.</div>'; detail.innerHTML = ''; return; }
      if (state.mode === 'table') renderTable(m); else renderChart(m);
      renderTrend(m);
      renderList(m);
      renderDetail(m);
      var notes = [];
      if (m.jira) notes.push('Live from Jira: history rebuilt from each ticket\'s changelog (status and resolution changes), one bar per ' + unitName() + (m.scopeFull ? '' : '; the JQL has no "resolution = Unresolved" clause to remove, so tickets closed in the past are not shown in the history') + (m.managerField ? '' : '; no "Manager" field found in Jira') + '.');
      if (!m.jira && m.points.length === 1) notes.push('Only one upload day so far: a new bar appears with the next upload on another day. Attach the new export with the same name (' + c.file + ') so Confluence keeps the history as versions.');
      if (m.collapsed) notes.push(m.collapsed + ' extra upload(s) on an existing day updated that day\'s bar (last upload of the day kept).');
      if (!m.hasDates) notes.push('Upload dates could not be read from Confluence: snapshots are shown by version number, no forecast.');
      var other = m.statuses.filter(function (s) { return s.folded; })[0];
      if (other) notes.push('"Other" groups: ' + other.folded.join(', ') + '.');
      if (m.proj) {
        notes.push('Projection = ' + (m.jira ? 'currently open tickets' : 'open tickets of the last upload') + ' that have a Due Date (overdue ones included, counted as closing at once); each one closes on its Due Date' +
          (m.proj.noDue ? '. ' + m.proj.noDue + ' ticket(s) without due date are excluded (see the "No due date" tile)' : '') + (m.proj.beyond ? '. ' + m.proj.beyond + ' due after ' + fmtDate(m.proj.horizon, true) : '') + '.');
        if (m.proj.dueBad) notes.push(m.proj.dueBad + ' due date(s) could not be read.');
      } else notes.push('No due date found (column "Due Date" or ' + c.dueCol + '): projection unavailable.');
      if (!m.jira) notes.push('Burndown = tickets still open in each export. A key that disappears from the file counts as closed.');
      note.textContent = notes.join('  ·  ');
    }

    function kpiTiles(m) {
      var P = m.points, last = P[P.length - 1], prev = P[P.length - 2];
      var d = prev ? last.total - prev.total : null;
      var arrow = d == null ? '' : d < 0 ? ICON.down : d > 0 ? ICON.up : ICON.flat;
      var tiles = [
        [last ? last.total : 0, 'Open tickets now'],
        [d == null ? '—' : arrow + (d > 0 ? '+' : '') + d, 'vs. previous ' + unitName()],
        [prev ? last.closed.length : '—', 'Closed since previous ' + unitName()],
        [prev ? last.added.length : '—', 'New since previous ' + unitName()],
        [P.length > 1 ? m.closedSinceStart : '—', 'Closed since ' + (P[0] && P[0].when ? fmtDate(P[0].when) : 'v' + (P[0] ? P[0].version : 1))],
        [m.forecast ? fmtDate(m.forecast, true) : '—', m.velocity != null ? 'Forecast at zero · ' + (m.velocity > 0 ? m.velocity.toFixed(1) + '/wk' : 'no decrease') : 'Forecast at zero (3+ uploads)']
      ];
      if (m.proj) tiles.push([m.proj.overdue, 'Overdue (due date passed)', 'overdue'], [m.proj.next30, 'Due in the next 30 days'], [m.proj.noDue, 'No due date', 'nodue']);
      return tiles;
    }

    function renderKpis(m) {
      var tiles = kpiTiles(m);
      kpis.innerHTML = tiles.map(function (t) {
        var on = t[2] && state.list && state.lcat === t[2];
        return '<div class="kbd-kpi' + (t[2] ? ' kbd-kpi-act' + (on ? ' on' : '') : '') + '"' + (t[2] ? ' data-act="' + t[2] + '" role="button" tabindex="0" title="Show these tickets in the list"' : '') + '><b>' + t[0] + '</b><span>' + esc(t[1]) + '</span></div>';
      }).join('');
      [].forEach.call(kpis.querySelectorAll('[data-act]'), function (el) {
        var go = function () {
          var cat = el.getAttribute('data-act');
          if (state.list && state.lcat === cat) state.lcat = 'all'; else { state.list = true; state.lcat = cat; saveUi(); }
          render(); listWrap.scrollIntoView({ block: 'nearest', behavior: 'smooth' });
        };
        el.addEventListener('click', go); el.addEventListener('keydown', function (e) { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); go(); } });
      });
    }

    function renderLegend(m) {
      legend.innerHTML = '';
      m.statuses.forEach(function (s) {
        var b = h('button'); b.type = 'button'; b.setAttribute('aria-pressed', String(!state.hidden[s.id]));
        b.title = state.hidden[s.id] ? 'Show' : 'Hide';
        b.innerHTML = '<i style="background:' + s.color + '"></i>' + esc(s.label);
        b.addEventListener('click', function () { state.hidden[s.id] = !state.hidden[s.id]; render(); });
        legend.appendChild(b);
      });
      var projOnly = !!(state.proj && m.proj && state.view === 'stack' && !state.hist);
      legend.style.display = state.mode === 'chart' && !projOnly ? '' : 'none';
    }

    function renderChart(m) {
      var P = m.points, vis = m.statuses.filter(function (s) { return !state.hidden[s.id]; });
      var W = Math.max(320, body.clientWidth || root.clientWidth - 44), H = W < 560 ? 300 : 360;
      var endLabels = state.view === 'lines' && vis.length <= 4;
      var M = { t: 18, r: endLabels ? 120 : 24, b: 0, l: 44 };
      var iw = W - M.l - M.r;
      var wrap = h('div', 'kbd-plot'); body.appendChild(wrap);
      var s = svg('svg', { viewBox: '0 0 ' + W + ' ' + H, height: H, role: 'img', 'aria-label': 'Burndown of open tickets by status' }, wrap);
      var tip = h('div', 'kbd-tip'); wrap.appendChild(tip);

      var visTotal = function (p) { return vis.reduce(function (a, st) { return a + p.counts[st.id]; }, 0); };
      var ymaxRaw = state.view === 'stack' ? Math.max.apply(null, P.map(visTotal)) : Math.max.apply(null, P.map(function (p) { return Math.max.apply(null, vis.map(function (st) { return p.counts[st.id]; }).concat([0])); }));
      var showGuides = false;   // x is not a time scale anymore: forecast is shown in the KPI row
      var PR = state.proj && m.proj && state.view === 'stack' ? m.proj : null;
      var HIST = !PR || state.hist;
      if (!HIST) ymaxRaw = PR.base;
      var ymax = niceMax(Math.max(ymaxRaw, showGuides ? P[0].total : 0, 1) * 1.08);
      var ih = 0; var y = function (v) { return M.t + ih - v / ymax * ih; };

      // x scale: one evenly spaced slot per upload day (daily and weekly uploads can be mixed)
      var barsW = PR ? (HIST ? Math.max(iw * 0.24, Math.min(iw * 0.55, P.length * 72)) : 0) : iw;
      var band = Math.max(barsW, 1) / P.length;
      var x = function (d, idx) { return M.l + band * (idx + 0.5); };
      var px = function (p) { return x(null, p.idx); };
      var bw = Math.max(6, Math.min(52, band * 0.62));
      M.b = HIST && band < 50 ? 58 : 30; ih = H - M.t - M.b;

      // grid + y axis
      var g = svg('g', {}, s);
      for (var k = 0; k <= 4; k++) {
        var v = ymax / 4 * k, yy = Math.round(y(v)) + 0.5;
        svg('line', { x1: M.l, x2: W - M.r, y1: yy, y2: yy, stroke: k === 0 ? '#bdbdbd' : '#eeeeee', 'stroke-width': 1 }, g);
        var tx = svg('text', { x: M.l - 8, y: yy + 4, 'text-anchor': 'end', 'font-size': 11, fill: '#666' }, g); tx.textContent = Math.round(v);
      }
      // x labels
      var tilt = band < 50;
      if (HIST) P.forEach(function (p) {
        var lx = px(p), ly = M.t + ih + 16;
        var t = svg('text', { x: lx, y: ly, 'text-anchor': tilt ? 'end' : 'middle', 'font-size': 11, fill: '#444',
          transform: tilt ? 'rotate(-40 ' + lx + ' ' + ly + ')' : null }, g);
        t.textContent = p.label || (p.when ? fmtUpload(p.when) : 'v' + p.version);
      });

      // highlight band for selection
      var hl = svg('rect', { y: M.t, height: ih, width: Math.max(bw + 14, 18), fill: HIST ? '#f1f3f5' : 'none' }, s);
      var placeHl = function (i) { hl.setAttribute('x', px(P[i]) - (Math.max(bw + 14, 18)) / 2); };
      placeHl(state.sel);

      var marks = svg('g', {}, s);
      if (state.view === 'stack') {
        if (HIST) P.forEach(function (p) {
          var base = 0, cx = px(p);
          vis.forEach(function (st) {
            var v = p.counts[st.id]; if (!v) return;
            var y0 = y(base), y1 = y(base + v), hgt = Math.max(0, y0 - y1 - (base > 0 ? 2 : 0));
            if (hgt > 0) svg('rect', { x: cx - bw / 2, y: y1, width: bw, height: hgt, fill: st.color, 'class': 'kbd-grow' }, marks);
            base += v;
          });
          if (bw >= 16) { var tl = svg('text', { x: cx, y: y(base) - 6, 'text-anchor': 'middle', 'font-size': 11.5, 'font-weight': 600, fill: '#191919' }, marks); tl.textContent = base; }
        });
        if (showGuides) {
          var lp = P[P.length - 1];
          if (m.target) {
            var il = svg('line', { x1: px(P[0]), y1: y(P[0].total), x2: x(m.target), y2: y(0), stroke: '#8a8a8a', 'stroke-width': 1.5, 'stroke-dasharray': '5 4' }, marks);
            var it = svg('text', { x: x(m.target), y: y(0) - 8, 'text-anchor': 'middle', 'font-size': 11, fill: '#666' }, marks); it.textContent = 'Target ' + fmtDate(m.target);
            void il;
          }
          if (m.forecast && P.length >= 3) {
            var fx = Math.min(x(m.forecast), W - M.r);
            var fy = fx < x(m.forecast) ? y(lp.total * (1 - (fx - px(lp)) / (x(m.forecast) - px(lp)))) : y(0);
            svg('line', { x1: px(lp) + bw / 2 + 2, y1: y(lp.total), x2: fx, y2: fy, stroke: '#191919', 'stroke-width': 1.6, 'stroke-dasharray': '1.5 3.5', 'stroke-linecap': 'round' }, marks);
            var mx0 = (px(lp) + fx) / 2, my0 = (y(lp.total) + fy) / 2;
            var ft = svg('text', { x: mx0 + 4, y: my0 - 10, 'text-anchor': 'start', 'font-size': 11, fill: '#191919' }, marks); ft.textContent = 'Forecast ' + fmtDate(m.forecast) + (fx < x(m.forecast) ? ' →' : '');
          }
        }
      } else {
        vis.forEach(function (st) {
          var d = P.map(function (p, i) { return (i ? 'L' : 'M') + px(p).toFixed(1) + ' ' + y(p.counts[st.id]).toFixed(1); }).join(' ');
          svg('path', { d: d, fill: 'none', stroke: st.color, 'stroke-width': 2, 'stroke-linejoin': 'round', 'stroke-linecap': 'round' }, marks);
          P.forEach(function (p) { svg('circle', { cx: px(p), cy: y(p.counts[st.id]), r: 4, fill: st.color, stroke: '#fff', 'stroke-width': 2 }, marks); });
        });
        if (endLabels) {
          var lp2 = P[P.length - 1], placed = [];
          vis.slice().sort(function (a, b) { return lp2.counts[b.id] - lp2.counts[a.id]; }).forEach(function (st) {
            var ly = y(lp2.counts[st.id]) + 4; placed.forEach(function (q) { if (Math.abs(q - ly) < 14) ly = q + 14; }); placed.push(ly);
            var t = svg('text', { x: px(lp2) + 10, y: ly, 'font-size': 11.5, fill: '#191919' }, marks); t.textContent = st.label + ' ' + lp2.counts[st.id];
          });
        }
      }

      // projection zone (time scale from the last upload to the end of the chosen window)
      if (PR) {
        var lpP = P[P.length - 1], zx0 = HIST ? M.l + barsW + 10 : M.l + 4, zx1 = M.l + iw, t0 = PR.t0;
        var winEnd = state.win === 'date' && state.until ? state.until : state.win !== 'all' && state.win !== 'date' ? new Date(t0.getFullYear(), t0.getMonth() + (+state.win), t0.getDate()) : PR.horizon;
        if (winEnd - t0 < 7 * DAY) winEnd = new Date(t0.getTime() + 7 * DAY);
        state.winEnd = winEnd;
        var span = winEnd - t0;
        var tx = function (d) { return zx0 + Math.max(0, Math.min(1, (d - t0) / span)) * (zx1 - zx0); };
        var zg = svg('g', {}, s);
        if (HIST) svg('line', { x1: zx0 - 5, x2: zx0 - 5, y1: M.t - 6, y2: M.t + ih, stroke: '#bdbdbd', 'stroke-dasharray': '3 3' }, zg);
        var zt = svg('text', { x: zx0, y: M.t - 4, 'font-size': 11, fill: '#666' }, zg);
        zt.textContent = 'Projection by due date · ' + fmtDate(t0, true) + ' → ' + fmtDate(winEnd, true);
        // time ticks: weeks for short windows, months otherwise
        var ticks = [];
        if (span <= 75 * DAY) {
          for (var wd = weekStart(new Date(t0.getTime() + 7 * DAY)); wd <= winEnd; wd = new Date(wd.getFullYear(), wd.getMonth(), wd.getDate() + 7)) ticks.push({ d: wd, l: fmtDate(wd) });
        } else {
          for (var md = new Date(t0.getFullYear(), t0.getMonth() + 1, 1); md <= winEnd; md = new Date(md.getFullYear(), md.getMonth() + 1, 1)) ticks.push({ d: md, l: MONTHS[md.getMonth()] + ' ' + String(md.getFullYear()).slice(-2) });
        }
        var stepT = Math.max(1, Math.ceil(ticks.length / Math.max(1, Math.floor((zx1 - zx0) / 50))));
        ticks.forEach(function (tk, i) {
          if (i % stepT) return;
          var mx = Math.round(tx(tk.d)) + 0.5;
          if (!HIST && mx - zx0 < 80) return;   // keep clear of the start-date label
          svg('line', { x1: mx, x2: mx, y1: M.t, y2: M.t + ih, stroke: '#f1f1f1' }, zg);
          var ml = svg('text', { x: mx, y: M.t + ih + 16, 'text-anchor': 'middle', 'font-size': 11, fill: '#666' }, zg); ml.textContent = tk.l;
        });
        if (!HIST) { var t0l = svg('text', { x: zx0, y: M.t + ih + 16, 'text-anchor': 'start', 'font-size': 11, fill: '#444' }, zg); t0l.textContent = fmtUpload(t0); }
        // step curve, clipped to the window
        var sx = px(lpP) + bw / 2 + 2, line = (HIST ? 'M' + sx + ' ' + y(PR.base) + ' H' + zx0 : 'M' + zx0 + ' ' + y(PR.base)) + ' V' + y(PR.start);
        var valEnd = PR.start, lastIn = null;
        PR.steps.forEach(function (st) { if (st.d > winEnd) return; line += ' H' + tx(st.d).toFixed(1) + ' V' + y(st.open).toFixed(1); valEnd = st.open; lastIn = st.d; });
        if (winEnd > PR.horizon) valEnd = PR.floor;
        line += ' H' + zx1;
        svg('path', { d: line + ' V' + y(0) + ' H' + zx0 + ' V' + y(PR.start) + ' Z', fill: PROJ_COLOR, 'fill-opacity': 0.14, stroke: 'none' }, zg);
        svg('path', { d: line, fill: 'none', stroke: PROJ_COLOR, 'stroke-opacity': 0.8, 'stroke-width': 2, 'stroke-linejoin': 'round' }, zg);
        if (PR.noDue) { var ndT = svg('text', { x: HIST ? sx + 2 : zx0 + 6, y: y(PR.base) - 7, 'font-size': 11, fill: '#666' }, zg); ndT.textContent = PR.noDue + ' without due date excluded'; }
        if (PR.overdue) { var od = svg('text', { x: zx0 + 6, y: (y(PR.base) + y(PR.start)) / 2 + 4, 'font-size': 11, fill: '#191919' }, zg); od.textContent = '−' + PR.overdue + ' overdue'; }
        var endTxt = valEnd ? valEnd + ' still open on ' + fmtDate(winEnd, true) : '0 open on ' + fmtDate(lastIn || winEnd, true);
        var labW = endTxt.length * 6.6, openAtX = function (xx) { var v = PR.start; PR.steps.forEach(function (st) { if (st.d <= winEnd && tx(st.d) <= xx) v = st.open; }); return v; };
        var endT = svg('text', { x: zx1, y: Math.max(M.t + 12, y(openAtX(zx1 - labW)) - 8), 'text-anchor': 'end', 'font-size': 11.5, 'font-weight': 600, fill: '#191919' }, zg);
        endT.textContent = endTxt;
        // month hover (clipped to the window)
        PR.months.forEach(function (mo) {
          if (mo.start > winEnd) return;
          var a = tx(mo.start < t0 ? t0 : mo.start), b = tx(new Date(Math.min(mo.end.getTime() + DAY, winEnd.getTime())));
          if (b - a < 1) return;
          var r = svg('rect', { x: a, y: M.t, width: b - a, height: ih, fill: 'transparent', 'class': 'kbd-hit' }, zg);
          r.addEventListener('mousemove', function (ev) {
            var ks = mo.keys.slice(0, 8).map(esc).join(', ') + (mo.keys.length > 8 ? '…' : '');
            tip.innerHTML = '<div class="t">' + MONTHS[mo.start.getMonth()] + ' ' + mo.start.getFullYear() + ' · projection</div>' +
              '<div class="r"><span>Due this month</span><b>' + mo.due + '</b></div>' +
              '<div class="r tot"><span>Projected open at month end</span><span>' + mo.openEnd + '</span></div>' +
              (ks ? '<div style="margin-top:4px;color:#666;max-width:240px;white-space:normal">' + ks + '</div>' : '');
            var bx = wrap.getBoundingClientRect(), lx = ev.clientX - bx.left + 14, ly = ev.clientY - bx.top - 10;
            if (lx + 250 > bx.width) lx = ev.clientX - bx.left - 264;
            tip.style.left = lx + 'px'; tip.style.top = Math.max(0, ly) + 'px'; tip.style.opacity = 1;
          });
          r.addEventListener('mouseleave', function () { tip.style.opacity = 0; });
        });
      }

      // hit targets + tooltip
      var hits = svg('g', {}, s);
      if (HIST) P.forEach(function (p, i) {
        var cx = px(p), hw = Math.max(band, 24);
        var r = svg('rect', { x: cx - hw / 2, y: M.t, width: hw, height: ih, fill: 'transparent', style: 'cursor:pointer', 'class': 'kbd-hit' }, hits);
        r.addEventListener('mousemove', function (ev) {
          var rows = vis.slice().reverse().map(function (st) { return '<div class="r"><span><i style="background:' + st.color + '"></i>' + esc(st.label) + '</span><b>' + p.counts[st.id] + '</b></div>'; }).join('');
          tip.innerHTML = '<div class="t">' + (p.title ? esc(p.title) : p.when ? (m.jira ? 'Situation on ' + fmtDate(p.when, true) : 'Upload of ' + fmtDate(p.when, true) + ', ' + fmtTime(p.when)) : 'Version ' + p.version) + '</div>' + rows +
            '<div class="r tot"><span>Total open</span><span>' + p.total + '</span></div>' +
            (i ? '<div class="r"><span>Closed / new vs. prev.</span><span>' + p.closed.length + ' / ' + p.added.length + '</span></div>' : '');
          var bx = wrap.getBoundingClientRect(), lx = ev.clientX - bx.left + 14, ly = ev.clientY - bx.top - 10;
          if (lx + 200 > bx.width) lx = ev.clientX - bx.left - 214;
          tip.style.left = lx + 'px'; tip.style.top = Math.max(0, ly) + 'px'; tip.style.opacity = 1;
        });
        r.addEventListener('mouseleave', function () { tip.style.opacity = 0; });
        r.addEventListener('click', function () { state.sel = i; placeHl(i); renderDetail(m); if (state.gran === 'month' && p.when) { state.tm = new Date(p.when.getFullYear(), p.when.getMonth(), 1); renderTrend(m); } });
      });
    }

    /* ---------------- opened vs closed (trend) */
    function inMonth(d, M) { return d.getFullYear() === M.getFullYear() && d.getMonth() === M.getMonth(); }
    function renderTrend(m) {
      trendWrap.innerHTML = '';
      var show = state.trend && state.mode === 'chart' && ((m.closures && m.closures.length) || (m.opened && m.opened.length));
      trendWrap.style.display = show ? '' : 'none';
      if (!show) return;
      var now = new Date(), curM = new Date(now.getFullYear(), now.getMonth(), 1), M0 = state.tm || curM;
      var P0 = new Date(M0.getFullYear(), M0.getMonth() - 1, 1);
      var cnt = function (list, M) { return list.filter(function (e) { return inMonth(e.d, M); }).length; };
      var op = cnt(m.opened, M0), cl = cnt(m.closures, M0), opP = cnt(m.opened, P0), clP = cnt(m.closures, P0);
      var ratio = op ? cl / op : null, ratioP = opP ? clP / opP : null, net = op - cl;
      var isCur = M0.getTime() === curM.getTime(), mName = MONTHS[M0.getMonth()] + ' ' + M0.getFullYear();

      var hd = h('div', 'kbd-tr-head');
      var ttl = h('h4', 'kbd-tr-title'); ttl.textContent = 'Opened vs closed';
      var prevB = h('button', 'kbd-btn kbd-ico', ICON.prev); prevB.type = 'button'; prevB.title = 'Previous month';
      var mLbl = h('span', 'kbd-tr-month'); mLbl.textContent = mName + (isCur ? ' (so far)' : '');
      var nextB = h('button', 'kbd-btn kbd-ico', ICON.next); nextB.type = 'button'; nextB.title = 'Next month';
      prevB.addEventListener('click', function () { state.tm = new Date(M0.getFullYear(), M0.getMonth() - 1, 1); renderTrend(m); });
      nextB.addEventListener('click', function () { state.tm = new Date(M0.getFullYear(), M0.getMonth() + 1, 1); renderTrend(m); });
      var minB = h('button', 'kbd-btn', state.flowMin ? 'Expand' : 'Collapse'); minB.type = 'button'; minB.title = 'Show only the figures, or the figures and the chart';
      minB.addEventListener('click', function () { state.flowMin = !state.flowMin; saveUi(); renderTrend(m); });
      [ttl, prevB, mLbl, nextB, h('span', 'kbd-sp'), minB].forEach(function (e) { hd.appendChild(e); });
      trendWrap.appendChild(hd);

      var rTxt = ratio == null ? (cl ? '∞' : '—') : ratio.toFixed(2);
      var trendIc = ratio == null || ratioP == null ? '' : ratio > ratioP ? ICON.up : ratio < ratioP ? ICON.down : ICON.flat;
      var tiles = [
        [op, 'Opened (created) in ' + MONTHS[M0.getMonth()]],
        [cl, 'Closed in ' + MONTHS[M0.getMonth()]],
        [trendIc + rTxt, 'Closed ÷ opened' + (ratioP != null ? ' · ' + MONTHS[P0.getMonth()] + ' ' + ratioP.toFixed(2) : '') + (ratio != null ? (ratio >= 1 ? ' · backlog shrinking' : ' · backlog growing') : '')],
        [(net > 0 ? '+' : '') + net, 'Backlog change (opened − closed)'],
        [opP + ' / ' + clP, 'Opened / closed in ' + MONTHS[P0.getMonth()]]
      ];
      var tk = h('div', 'kbd-kpis kbd-tr-kpis');
      tk.innerHTML = tiles.map(function (t) { return '<div class="kbd-kpi"><b>' + t[0] + '</b><span>' + esc(t[1]) + '</span></div>'; }).join('');
      trendWrap.appendChild(tk);
      if (state.flowMin) return;

      // curves per period of the history window (same bars as the burndown: week / month / year)
      var g = state.gran === 'upload' ? 'week' : state.gran, pts = m.points;
      var from = pts[0] && pts[0].when ? periodStart(pts[0].when, g) : new Date(now.getFullYear(), now.getMonth() - 5, 1);
      var bks = buckets(from, now, g).map(function (bk) { var st = periodStart(bk.end, g); return { st: st < from ? from : st, end: bk.end, label: bk.label, title: bk.title }; });
      bks.forEach(function (bk) {
        var inB = function (e) { return e.d >= bk.st && e.d <= bk.end; };
        bk.op = m.opened.filter(inB).length; bk.cl = m.closures.filter(inB).length;
      });
      var W = Math.max(320, trendWrap.clientWidth || root.clientWidth - 44), H = 230, Mg = { t: 16, r: 96, b: bks.length > 14 ? 52 : 30, l: 40 };
      var iw = W - Mg.l - Mg.r, ih = H - Mg.t - Mg.b, n = bks.length;
      var ymax = niceMax(Math.max.apply(null, bks.map(function (b) { return Math.max(b.op, b.cl); }).concat([1])) * 1.1);
      var X = function (i) { return Mg.l + (n > 1 ? i / (n - 1) : 0.5) * iw; }, Y = function (v) { return Mg.t + ih - v / ymax * ih; };
      var leg = h('div', 'kbd-legend');
      leg.innerHTML = '<span style="display:inline-flex;align-items:center;gap:6px"><i style="width:14px;height:3px;background:#f47230"></i>Opened (created)</span>' +
        '<span style="display:inline-flex;align-items:center;gap:6px"><i style="width:14px;height:3px;background:#257de0"></i>Closed</span>' +
        '<span class="kbd-lbl">per ' + { week: 'week', month: 'month', year: 'year' }[g] + ' · hover a point for the ratio</span>';
      trendWrap.appendChild(leg);
      var wrap = h('div', 'kbd-plot'); trendWrap.appendChild(wrap);
      var sv = svg('svg', { viewBox: '0 0 ' + W + ' ' + H, height: H, role: 'img', 'aria-label': 'Tickets opened versus closed' }, wrap);
      var tip = h('div', 'kbd-tip'); wrap.appendChild(tip);
      for (var k = 0; k <= 4; k++) {
        var v = ymax / 4 * k, yy = Math.round(Y(v)) + 0.5;
        svg('line', { x1: Mg.l, x2: Mg.l + iw, y1: yy, y2: yy, stroke: k ? '#eeeeee' : '#bdbdbd' }, sv);
        var tl = svg('text', { x: Mg.l - 8, y: yy + 4, 'text-anchor': 'end', 'font-size': 11, fill: '#666' }, sv); tl.textContent = Math.round(v);
      }
      var tilt = n > 14, every = Math.max(1, Math.ceil(n / Math.max(2, Math.floor(iw / (tilt ? 26 : 56)))));
      bks.forEach(function (bk, i) {
        if (i % every && i !== n - 1) return;
        var lx = X(i), ly = Mg.t + ih + 16;
        var t = svg('text', { x: lx, y: ly, 'text-anchor': tilt ? 'end' : 'middle', 'font-size': 11, fill: '#444', transform: tilt ? 'rotate(-40 ' + lx + ' ' + ly + ')' : null }, sv);
        t.textContent = bk.label;
      });
      // area between the curves is left empty on purpose: two clean lines read better
      [['op', '#f47230'], ['cl', '#257de0']].forEach(function (sr) {
        var d = bks.map(function (bk, i) { return (i ? 'L' : 'M') + X(i).toFixed(1) + ' ' + Y(bk[sr[0]]).toFixed(1); }).join(' ');
        svg('path', { d: d, fill: 'none', stroke: sr[1], 'stroke-width': 2, 'stroke-linejoin': 'round', 'stroke-linecap': 'round' }, sv);
        bks.forEach(function (bk, i) { svg('circle', { cx: X(i), cy: Y(bk[sr[0]]), r: 3.5, fill: sr[1], stroke: '#fff', 'stroke-width': 1.5 }, sv); });
      });
      var lb = bks[n - 1], lab = [['Opened ' + lb.op, lb.op], ['Closed ' + lb.cl, lb.cl]].sort(function (a, b) { return b[1] - a[1]; }), ly0 = null;
      lab.forEach(function (lbx) { var yy = Y(lbx[1]) + 4; if (ly0 != null && Math.abs(yy - ly0) < 13) yy = ly0 + 13; ly0 = yy; var t = svg('text', { x: X(n - 1) + 8, y: yy, 'font-size': 11.5, fill: '#191919' }, sv); t.textContent = lbx[0]; });
      bks.forEach(function (bk, i) {
        var hw = n > 1 ? iw / (n - 1) : iw;
        var r = svg('rect', { x: X(i) - hw / 2, y: Mg.t, width: hw, height: ih, fill: 'transparent', 'class': 'kbd-hit' }, sv);
        r.addEventListener('mousemove', function (ev) {
          var rt = bk.op ? (bk.cl / bk.op).toFixed(2) : (bk.cl ? '∞' : '—');
          tip.innerHTML = '<div class="t">' + esc(bk.title.replace(' (now)', '')) + '</div>' +
            '<div class="r"><span><i style="background:#f47230"></i>Opened</span><b>' + bk.op + '</b></div>' +
            '<div class="r"><span><i style="background:#257de0"></i>Closed</span><b>' + bk.cl + '</b></div>' +
            '<div class="r tot"><span>Closed ÷ opened</span><span>' + rt + '</span></div>' +
            '<div class="r"><span>Backlog change</span><span>' + (bk.op - bk.cl > 0 ? '+' : '') + (bk.op - bk.cl) + '</span></div>';
          var bx = wrap.getBoundingClientRect(), lx = ev.clientX - bx.left + 14, ly = ev.clientY - bx.top - 10;
          if (lx + 200 > bx.width) lx = ev.clientX - bx.left - 214;
          tip.style.left = lx + 'px'; tip.style.top = Math.max(0, ly) + 'px'; tip.style.opacity = 1;
        });
        r.addEventListener('mouseleave', function () { tip.style.opacity = 0; });
        if (g === 'month') r.addEventListener('click', function () { state.tm = new Date(bk.st.getFullYear(), bk.st.getMonth(), 1); renderTrend(m); });
      });
      var nt = h('div', 'kbd-note');
      nt.textContent = 'Opened = creation date' + (m.jira ? ' in Jira' : ' (Created column of the export, otherwise the first upload where the ticket appears)') +
        '. Closed = ' + (m.jira ? 'resolution date in Jira' : 'ticket missing from the next upload') + '. Ratio above 1: more tickets closed than opened, the backlog shrinks.' +
        (m.jira ? ' Only tickets matching the JQL are counted.' : '');
      trendWrap.appendChild(nt);
    }

    /* ---------------- ticket list (last upload) */
    function keyLink(m, k) {
      var u = m.keyUrl ? m.keyUrl(k) : '';
      return u ? '<a class="kbd-link" href="' + esc(u) + '" target="_blank" rel="noopener" title="Open in Jira">' + esc(k) + '</a>' : esc(k);
    }
    function renderList(m) {
      listWrap.innerHTML = '';
      listWrap.style.display = state.list && m.tickets.length ? '' : 'none';
      if (!state.list || !m.tickets.length) return;
      var T = m.tickets, n = { all: T.length, overdue: 0, upcoming: 0, nodue: 0 };
      T.forEach(function (t) { n[t.cat]++; });
      var lp = m.points[m.points.length - 1];
      var hd = h('div', 'kbd-tl-head');
      hd.innerHTML = '<h4>' + (m.jira ? 'Open tickets in Jira (now)' : 'Tickets of the last upload' + (lp && lp.when ? ' (' + fmtDate(lp.when, true) + ')' : '')) + '</h4>';
      var segL = h('div', 'kbd-seg');
      [['all', 'All'], ['overdue', 'Overdue'], ['upcoming', 'With due date'], ['nodue', 'No due date']].forEach(function (it) {
        var b = h('button'); b.type = 'button'; b.innerHTML = esc(it[1]) + ' <span class="kbd-n">' + n[it[0]] + '</span>';
        b.setAttribute('aria-pressed', String(state.lcat === it[0]));
        b.addEventListener('click', function () { state.lcat = it[0]; render(); });
        segL.appendChild(b);
      });
      var q = document.createElement('input'); q.type = 'search'; q.className = 'kbd-q'; q.placeholder = 'Filter: key, assignee, manager, summary, status…'; q.value = state.lq;
      var cnt = h('span', 'kbd-lbl');
      var months = {}; T.forEach(function (t) { if (t.created) { var mk = t.created.getFullYear() * 100 + t.created.getMonth(); months[mk] = (months[mk] || 0) + 1; } });
      var mSel = document.createElement('select'); mSel.className = 'kbd-date'; mSel.title = 'Filter by creation month';
      var noCre = T.filter(function (t) { return !t.created; }).length;
      mSel.innerHTML = '<option value="all">Created: all months</option>' + Object.keys(months).sort().reverse().map(function (mk) {
        return '<option value="' + mk + '">Created in ' + MONTHS[mk % 100] + ' ' + Math.floor(mk / 100) + ' (' + months[mk] + ')</option>';
      }).join('') + (noCre ? '<option value="none">No creation date (' + noCre + ')</option>' : '');
      if (state.lmon !== 'all' && !months[state.lmon] && state.lmon !== 'none') state.lmon = 'all';
      mSel.value = String(state.lmon);
      mSel.style.display = Object.keys(months).length ? '' : 'none';
      hd.appendChild(segL); hd.appendChild(mSel); hd.appendChild(q); hd.appendChild(cnt);
      listWrap.appendChild(hd);
      var box = h('div', 'kbd-tl-box'), tbl = document.createElement('table'); box.appendChild(tbl); listWrap.appendChild(box);
      var cols = [['key', 'Key'], ['assignee', 'Assignee'], ['manager', 'Manager'], ['summary', 'Summary'], ['status', 'Status'], ['created', 'Created'], ['due', 'Due date']];
      var thead = '<thead><tr>' + cols.map(function (cl) {
        var arrow = state.lsort.k === cl[0] ? (state.lsort.dir > 0 ? ' ↑' : ' ↓') : '';
        return '<th data-k="' + cl[0] + '">' + cl[1] + arrow + '</th>';
      }).join('') + '</tr></thead>';
      mSel.addEventListener('change', function () { state.lmon = mSel.value === 'all' || mSel.value === 'none' ? mSel.value : +mSel.value; draw(); });
      var draw = function () {
        var qq = state.lq.trim().toLowerCase();
        var rows = T.filter(function (t) {
          if (state.lcat !== 'all' && t.cat !== state.lcat) return false;
          if (state.lmon === 'none' ? !!t.created : state.lmon !== 'all' && (!t.created || t.created.getFullYear() * 100 + t.created.getMonth() !== +state.lmon)) return false;
          return !qq || (t.key + ' ' + t.assignee + ' ' + t.manager + ' ' + t.summary + ' ' + t.status + ' ' + (t.created ? fmtDate(t.created, true) : '')).toLowerCase().indexOf(qq) >= 0;
        });
        var k = state.lsort.k, dir = state.lsort.dir;
        rows.sort(function (a, b) {
          if (k === 'created') { var xc = a.created ? a.created.getTime() : Infinity, zc = b.created ? b.created.getTime() : Infinity; return (xc - zc || a.key.localeCompare(b.key, undefined, { numeric: true })) * (xc === zc ? 1 : dir); }
          if (k === 'due') { var x = a.due ? a.due.getTime() : Infinity, z = b.due ? b.due.getTime() : Infinity; return (x - z || a.key.localeCompare(b.key, undefined, { numeric: true })) * (x === z ? 1 : dir); }
          return String(a[k]).localeCompare(String(b[k]), undefined, { numeric: true, sensitivity: 'base' }) * dir;
        });
        cnt.textContent = rows.length + ' of ' + T.length + ' tickets';
        tbl.innerHTML = thead + '<tbody>' + (rows.length ? rows.map(function (t) {
          var keyH = keyLink(m, t.key);
          return '<tr><td><code>' + keyH + '</code></td><td>' + (esc(t.assignee) || '<span class="kbd-mute">Unassigned</span>') + '</td><td>' + (esc(t.manager) || '<span class="kbd-mute">—</span>') + '</td><td class="kbd-sum">' + esc(t.summary) + '</td><td>' + esc(t.status) + '</td><td>' + (t.created ? fmtDate(t.created, true) : '<span class="kbd-mute">—</span>') + '</td>' +
            '<td><i class="kbd-dot" style="background:' + CAT[t.cat][1] + '"></i>' + (t.due ? fmtDate(t.due, true) : '<span class="kbd-mute">—</span>') + (t.cat === 'overdue' ? ' <span class="kbd-late">overdue</span>' : '') + '</td></tr>';
        }).join('') : '<tr><td colspan="7" class="kbd-mute">No ticket matches.</td></tr>') + '</tbody>';
        [].forEach.call(tbl.querySelectorAll('th[data-k]'), function (th) {
          th.addEventListener('click', function () { var kk = th.getAttribute('data-k'); state.lsort = { k: kk, dir: state.lsort.k === kk ? -state.lsort.dir : 1 }; render(); });
        });
      };
      q.addEventListener('input', function () { state.lq = q.value; draw(); });
      draw();
    }

    /* ---------------- export PNG / PDF (no library: canvas + minimal PDF writer) */
    function download(blob, name) {
      var u = URL.createObjectURL(blob), a = document.createElement('a');
      a.href = u; a.download = name; a.style.display = 'none'; document.body.appendChild(a); a.click();
      setTimeout(function () { URL.revokeObjectURL(u); a.remove(); }, 1500);
    }
    function bytesOf(str) { var b = new Uint8Array(str.length); for (var i = 0; i < str.length; i++) b[i] = str.charCodeAt(i) & 255; return b; }
    function makePdf(jpg, iw, ih) {
      var pw = 842, ph = 595, mg = 24, sc = Math.min((pw - 2 * mg) / iw, (ph - 2 * mg) / ih), dw = iw * sc, dh = ih * sc, dx = (pw - dw) / 2, dy = (ph - dh) / 2;
      var content = 'q ' + dw.toFixed(2) + ' 0 0 ' + dh.toFixed(2) + ' ' + dx.toFixed(2) + ' ' + dy.toFixed(2) + ' cm /Im0 Do Q';
      var parts = [], offs = [], len = 0;
      var push = function (x) { var b = typeof x === 'string' ? bytesOf(x) : x; parts.push(b); len += b.length; };
      var obj = function (n, items) { offs[n] = len; push(n + ' 0 obj\n'); items.forEach(push); push('\nendobj\n'); };
      push('%PDF-1.4\n%âãÏÓ\n');
      obj(1, ['<< /Type /Catalog /Pages 2 0 R >>']);
      obj(2, ['<< /Type /Pages /Kids [3 0 R] /Count 1 >>']);
      obj(3, ['<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ' + pw + ' ' + ph + '] /Resources << /XObject << /Im0 4 0 R >> >> /Contents 5 0 R >>']);
      obj(4, ['<< /Type /XObject /Subtype /Image /Width ' + iw + ' /Height ' + ih + ' /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /DCTDecode /Length ' + jpg.length + ' >>\nstream\n', jpg, '\nendstream']);
      obj(5, ['<< /Length ' + content.length + ' >>\nstream\n' + content + '\nendstream']);
      var xref = len, xr = 'xref\n0 6\n0000000000 65535 f \n';
      for (var i = 1; i <= 5; i++) xr += ('0000000000' + offs[i]).slice(-10) + ' 00000 n \n';
      push(xr + 'trailer\n<< /Size 6 /Root 1 0 R >>\nstartxref\n' + xref + '\n%%EOF');
      return new Blob(parts, { type: 'application/pdf' });
    }
    function exportChart(kind) {
      var m = state.model, svgEl = body.querySelector('svg[role=img]');
      if (!m || !svgEl) return;
      var FF = 'Segoe UI Variable Text, Segoe UI, SF Pro Text, Inter, system-ui, sans-serif';
      var vb = svgEl.viewBox.baseVal, W = vb.width, Hc = vb.height, S = 2, pad = 28;
      var tiles = kpiTiles(m), vis = m.statuses.filter(function (st) { return !state.hidden[st.id]; });
      var showBars = !(state.proj && m.proj && state.view === 'stack') || state.hist, showProj = !!(state.proj && m.proj && state.view === 'stack');
      var headH = 58, kpiH = 62, legH = 30, noteH = 34, CW = W + pad * 2, CH = pad + headH + kpiH + legH + Hc + noteH + pad / 2;
      var cv = document.createElement('canvas'); cv.width = Math.round(CW * S); cv.height = Math.round(CH * S);
      var g = cv.getContext('2d'); g.scale(S, S);
      g.fillStyle = '#ffffff'; g.fillRect(0, 0, CW, CH);
      g.fillStyle = '#191919'; g.fillRect(pad, pad - 12, W, 3);
      g.textBaseline = 'alphabetic';
      g.font = '600 20px ' + FF; g.fillText(c.title, pad, pad + 16);
      g.font = '12px ' + FF; g.fillStyle = '#666666';
      var subT = sub.textContent + (showProj && state.winEnd ? ' · projection until ' + fmtDate(state.winEnd, true) : '');
      g.fillText(subT, pad, pad + 36);
      var ky = pad + headH, tw = W / tiles.length;
      g.fillStyle = '#dcdcdc'; g.fillRect(pad, ky - 8, W, 1); g.fillRect(pad, ky + kpiH - 14, W, 1);
      tiles.forEach(function (t, i) {
        var x0 = pad + i * tw + (i ? 8 : 0), val = String(t[0]).replace(/<[^>]+>/g, '');
        g.fillStyle = '#191919'; g.font = '600 18px ' + FF; g.fillText(val, x0, ky + 16);
        g.fillStyle = '#666666'; g.font = '10.5px ' + FF;
        var words = String(t[1]).split(' '), line = '', ly = ky + 32;
        words.forEach(function (w) { var test = line ? line + ' ' + w : w; if (g.measureText(test).width > tw - 12 && line) { g.fillText(line, x0, ly); line = w; ly += 13; } else line = test; });
        if (line) g.fillText(line, x0, ly);
        if (i) { g.fillStyle = '#eeeeee'; g.fillRect(pad + i * tw, ky - 4, 1, kpiH - 14); }
      });
      var lx = pad, lyy = ky + kpiH + 8; g.font = '12px ' + FF;
      var items = (showBars ? vis.map(function (st) { return [st.color, st.label, 'sq']; }) : []).concat(showProj ? [[PROJ_COLOR, 'Projection by due date', 'ln']] : []);
      items.forEach(function (it) {
        g.fillStyle = it[0]; g.globalAlpha = it[2] === 'ln' ? 0.8 : 1;
        if (it[2] === 'ln') g.fillRect(lx, lyy - 5, 16, 3); else g.fillRect(lx, lyy - 9, 10, 10);
        g.globalAlpha = 1; g.fillStyle = '#191919'; var off = it[2] === 'ln' ? 22 : 15; g.fillText(it[1], lx + off, lyy);
        lx += off + g.measureText(it[1]).width + 16;
      });
      var clone = svgEl.cloneNode(true);
      clone.setAttribute('xmlns', SVGNS); clone.setAttribute('width', W); clone.setAttribute('height', Hc); clone.setAttribute('font-family', FF);
      [].forEach.call(clone.querySelectorAll('.kbd-hit'), function (n) { n.parentNode.removeChild(n); });
      var xml = new XMLSerializer().serializeToString(clone);
      var img = new Image();
      new Promise(function (res, rej) {
        img.onload = res;
        img.onerror = function () { rej(new Error('the browser refused to render the chart image (security policy).')); };
        img.src = 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(xml);
      }).then(function () {
        var cy = ky + kpiH + legH;
        g.drawImage(img, pad, cy, W, Hc);
        g.fillStyle = '#8a8a8a'; g.font = '10.5px ' + FF;
        var nt = 'Exported ' + fmtDate(new Date(), true) + ' ' + fmtTime(new Date()) + ' · source: ' + (state.attTitle || 'demo data') +
          (showProj && m.proj ? ' · projection: open tickets with a due date close on that date; ' + m.proj.noDue + ' without due date excluded' : '');
        g.fillText(nt, pad, cy + Hc + 20);
        var name = 'jira-burndown-' + isoOf(new Date());
        if (kind === 'png') cv.toBlob(function (b) { download(b, name + '.png'); }, 'image/png');
        else {
          var data = cv.toDataURL('image/jpeg', 0.93), bin = atob(data.split(',')[1]);
          download(makePdf(bytesOf(bin), cv.width, cv.height), name + '.pdf');
        }
      }).catch(function (e) { note.textContent = 'Export failed: ' + e.message + '  ·  ' + note.textContent; });
    }

    function renderTable(m) {
      var P = m.points, wrapT = h('div', 'kbd-table');
      var hd = '<tr><th>Status</th>' + P.map(function (p) { return '<th>' + (p.when ? fmtDate(p.when) : 'v' + p.version) + '</th>'; }).join('') + '</tr>';
      var rows = m.statuses.map(function (st) {
        return '<tr><td><i style="display:inline-block;width:9px;height:9px;margin-right:7px;background:' + st.color + '"></i>' + esc(st.label) + '</td>' +
          P.map(function (p) { return '<td>' + p.counts[st.id] + '</td>'; }).join('') + '</tr>';
      }).join('');
      var tot = '<tr class="tot"><td>Total open</td>' + P.map(function (p) { return '<td>' + p.total + '</td>'; }).join('') + '</tr>';
      var cl = '<tr><td>Closed vs. prev.</td>' + P.map(function (p, i) { return '<td>' + (i ? p.closed.length : '—') + '</td>'; }).join('') + '</tr>';
      var ad = '<tr><td>New vs. prev.</td>' + P.map(function (p, i) { return '<td>' + (i ? p.added.length : '—') + '</td>'; }).join('') + '</tr>';
      wrapT.innerHTML = '<table><thead>' + hd + '</thead><tbody>' + rows + tot + cl + ad + '</tbody></table>';
      if (m.proj) {
        var pr = m.proj;
        wrapT.innerHTML += '<h4 style="margin:18px 0 6px;font-size:13px">Projection by due date (from the upload of ' + fmtDate(pr.t0, true) + ')</h4>' +
          '<table><thead><tr><th>Month</th><th>Due in month</th><th>Projected open at month end</th></tr></thead><tbody>' +
          '<tr><td>Overdue at last upload</td><td>' + pr.overdue + '</td><td>' + pr.start + '</td></tr>' +
          pr.months.map(function (mo) { return '<tr><td>' + MONTHS[mo.start.getMonth()] + ' ' + mo.start.getFullYear() + '</td><td>' + mo.due + '</td><td>' + mo.openEnd + '</td></tr>'; }).join('') +
          '<tr class="tot"><td>Without due date (excluded)</td><td>' + pr.noDue + '</td><td></td></tr>' +
          (pr.beyond ? '<tr><td>Due after horizon</td><td>' + pr.beyond + '</td><td></td></tr>' : '') + '</tbody></table>';
      }
      body.appendChild(wrapT);
    }

    function renderDetail(m) {
      var p = m.points[state.sel]; if (!p) { detail.innerHTML = ''; return; }
      var lbl = p.title || (p.when ? (m.jira ? 'Situation on ' + fmtDate(p.when, true) : 'Upload of ' + fmtDate(p.when, true)) : 'Version ' + p.version);
      if (p.idx === 0) { detail.innerHTML = '<h4>' + esc(lbl) + ' — first snapshot</h4><div class="kbd-empty">Changes appear from the second upload day. Click a bar on the chart to see its changes.</div>'; return; }
      var list = function (arr, fn) { return arr.length ? '<div class="kbd-list">' + arr.map(fn).join('') + '</div>' : '<div class="kbd-empty">None</div>'; };
      detail.innerHTML = '<h4>' + esc(lbl) + ' — changes vs. previous snapshot <span style="font-weight:400;color:#8a8a8a">(click a bar to change)</span></h4><div class="kbd-cols">' +
        '<div><h5>Closed (' + p.closed.length + ')</h5>' + list(p.closed, function (r) { return '<div><code>' + keyLink(m, r.key) + '</code><span>was ' + esc(r.status) + '</span></div>'; }) + '</div>' +
        '<div><h5>Status changes (' + p.moved.length + ')</h5>' + list(p.moved, function (r) { return '<div><code>' + keyLink(m, r.key) + '</code><span>' + esc(r.from) + ' → ' + esc(r.to) + '</span></div>'; }) + '</div>' +
        '<div><h5>New (' + p.added.length + ')</h5>' + list(p.added, function (r) { return '<div><code>' + keyLink(m, r.key) + '</code><span>' + esc(r.status) + '</span></div>'; }) + '</div></div>';
    }
  }

  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', boot); else boot();
})();
