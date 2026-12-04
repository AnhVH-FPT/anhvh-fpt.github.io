/* Research topics page. Everything comes from data/database.xlsx, the same workbook the main page uses:
   sheets Directions, Topics, Conferences, Journals and Venue Notes (see its Instructions sheet). */
(() => {
  'use strict';
  const root = document.documentElement;
  const $ = (s, c = document) => c.querySelector(s);
  const $$ = (s, c = document) => [...c.querySelectorAll(s)];
  const store = {
    get: k => { try { return localStorage.getItem(k); } catch { return null; } },
    set: (k, v) => { try { localStorage.setItem(k, v); } catch { /* storage unavailable */ } }
  };
  const DB_FILE = 'data/database.xlsx';
  const EMAIL = 'AnhVH54@fe.edu.vn';
  // Cells typed or pasted in Excel may use Windows line breaks (CR LF): turn every line break into LF
  const txt = v => String(v == null ? '' : v).replace(/\r\n?/g, '\n').trim();
  const esc = s => txt(s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  const linkify = s => esc(s).replace(/https?:\/\/[^\s<]+[^\s<.,;)]/g, u => `<a href="${u}" target="_blank" rel="noopener">${u.replace(/^https?:\/\/(www\.)?/, '').replace(/\/$/, '')}</a>`);

  /* ---------- theme (shared with the main page) ---------- */
  const applyTheme = t => { root.dataset.theme = t; };
  applyTheme(store.get('theme') || (matchMedia('(prefers-color-scheme: dark)').matches ? 'dark' : 'light'));
  $('#theme').addEventListener('click', () => {
    const t = root.dataset.theme === 'dark' ? 'light' : 'dark';
    applyTheme(t); store.set('theme', t);
  });

  /* ---------- reading sheets ---------- */
  // Rows of a sheet as objects keyed by the lower-case header. The header is found by its column names,
  // so title rows above it do no harm. A missing column reads as ''.
  const table = (ws, test) => {
    const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '', blankrows: false });
    const h = rows.findIndex(r => test(r.map(c => txt(c).toLowerCase())));
    if (h < 0) return null;
    const head = rows[h].map(c => txt(c).toLowerCase());
    return rows.slice(h + 1).map(r => {
      const o = {}; head.forEach((k, i) => { if (k) o[k] = txt(r[i]); });
      return new Proxy(o, { get: (t, k) => (k in t ? t[k] : '') });
    });
  };
  // The sheet with this name if it exists, otherwise the first sheet whose header passes the test.
  // The instructions sheet is never read as data (its example tables use the same column names).
  const findTable = (wb, name, test) => {
    const named = wb.SheetNames.find(n => n.trim().toLowerCase() === name.toLowerCase());
    const others = wb.SheetNames.filter(n => n !== named && !/instruction|hướng dẫn|huong dan/i.test(n));
    for (const n of named ? [named, ...others] : others) { const t = table(wb.Sheets[n], test); if (t) return t; }
    return [];
  };
  const pick = (r, ...keys) => { for (const k of keys) if (r[k]) return r[k]; return ''; };

  // "• Name\nhttps://..." -> [{name, url}]
  const datasets = s => {
    const out = [];
    txt(s).split('\n').map(l => l.trim()).filter(Boolean).forEach(l => {
      if (/^https?:\/\//.test(l)) { const last = out[out.length - 1]; if (last && !last.url) last.url = l; else out.push({ name: l.replace(/^https?:\/\/(www\.)?/, ''), url: l }); }
      else out.push({ name: l.replace(/^[•\-*]\s*/, ''), url: '' });
    });
    return out;
  };


  // Research Description and Research Expectation follow a fixed template (see the Hướng dẫn sheet):
  //   Context: text            <- "Label:" at the start of a line opens a field
  //   Implementation steps:
  //   (1) first step           <- "(1) ..." lines become a numbered list
  // Only these labels are shown, always in this order; a missing or empty field is skipped,
  // and text that is not under one of these labels is not shown.
  const DESC_FIELDS = ['Context', 'Problem formulation', 'Gap', 'Proposed approach', 'Implementation steps', 'Key knowledge to learn'];
  const EXP_FIELDS = ['Deliverables', 'Expected results', 'Baselines', 'Metrics', 'Experimental protocol', 'Minimum success criteria'];
  const parseFields = (text, fields) => {
    const keys = new Map(fields.map(f => [f.toLowerCase(), f])), out = {}, skipped = [];
    let cur = null;
    txt(text).split('\n').forEach(line => {
      const m = line.match(/^\s*([A-Za-z][A-Za-z /&-]*?)\s*:\s*(.*)$/), key = m && keys.get(m[1].toLowerCase().replace(/\s+/g, ' '));
      if (key) { cur = key; out[cur] = m[2].trim(); return; }
      if (!line.trim()) return;
      if (cur) out[cur] += '\n' + line.trim(); else skipped.push(line.trim());
    });
    return { out, skipped };
  };
  // A field: plain lines become a paragraph, "(1) ..." lines a numbered list
  const fieldHtml = (label, value) => {
    const lines = txt(value).split('\n').map(l => l.trim()).filter(Boolean);
    if (!lines.length) return '';
    const items = lines.filter(l => /^\(?\d+[).]\s/.test(l)), text = lines.filter(l => !/^\(?\d+[).]\s/.test(l));
    return `<div class="blk"><h5>${esc(label)}</h5>${text.length ? `<p>${linkify(text.join(' '))}</p>` : ''}${
      items.length ? `<ol>${items.map(l => `<li>${linkify(l.replace(/^\(?\d+[).]\s*/, ''))}</li>`).join('')}</ol>` : ''}</div>`;
  };
  const fieldsHtml = (t, fields) => fields.map(f => fieldHtml(f, t.fields[f])).join('') || '<p class="muted">Details coming soon.</p>';

  /* ---------- pagination ---------- */
  // Page buttons: 1 … 4 5 [6] 7 8 … 25
  const pagerHtml = (page, pages) => {
    if (pages <= 1) return '';
    const nums = [...new Set([1, pages, page - 2, page - 1, page, page + 1, page + 2])].filter(n => n >= 1 && n <= pages).sort((a, b) => a - b);
    const out = [`<button type="button" data-p="${page - 1}" ${page === 1 ? 'disabled' : ''} aria-label="Previous page">&lsaquo;</button>`];
    nums.forEach((n, i) => {
      if (i && n - nums[i - 1] > 1) out.push('<span class="gap">…</span>');
      out.push(`<button type="button" data-p="${n}" class="${n === page ? 'on' : ''}" ${n === page ? 'aria-current="page"' : ''}>${n}</button>`);
    });
    out.push(`<button type="button" data-p="${page + 1}" ${page === pages ? 'disabled' : ''} aria-label="Next page">&rsaquo;</button>`);
    return out.join('');
  };
  // Remembered "per page" choice (5/10/15/20/25)
  const savedPer = id => {
    const sel = $('#' + id), v = store.get(id);
    if (v && [...sel.options].some(o => o.text === v)) sel.value = v;
    return +sel.value || 10;
  };

  /* ---------- directions (sheet "Directions": Code, Direction, Focus) ---------- */
  let DIRS = [];                                        // [{code, name, focus, count}] in sheet order
  const dirByCode = code => DIRS.find(d => d.code.toLowerCase() === txt(code).toLowerCase());
  // "CV, MI" / "All" / "" -> list of direction codes ('All' and blank match every direction)
  const dirCodes = s => /^\s*(all\b.*)?$/i.test(s) ? DIRS.map(d => d.code)
    : txt(s).split(/[,;/]+/).map(x => (dirByCode(x) || {}).code).filter(Boolean);

  /* ---------- topics (sheet "Topics") ---------- */
  let TOPICS = [], dir = 'all', page = 1, per = savedPer('per');
  let tsort = (() => { const v = store.get('tsort'), sel = $('#tsort'); if (sel && [...sel.options].some(o => o.value === v)) sel.value = v; return sel ? sel.value : ''; })();
  const wantDir = new URLSearchParams(location.search).get('dir');            // research.html?dir=MI preselects a direction
  const isClosed = t => /taken|assigned|closed|full/i.test(t.status);

  const mailParts = t => {
    const subject = `[Research Topic ${t.code}] ${t.en}`;
    const body = `Dear Mr. Ha Anh Vu,\n\nI would like to apply for the research topic below.\n\nTopic: ${t.code} - ${t.en}\n(${t.vi})\n\nFull name:\nStudent ID:\nMajor and semester:\nTeam members (if any):\nWhy I am interested in this topic:\nRelevant experience (Python, PyTorch, courses, projects):\n\nI have attached my CV and transcript.\n\nBest regards,\n`;
    return { subject, body };
  };
  const mailto = t => {
    const { subject, body } = mailParts(t);
    return `mailto:${EMAIL}?subject=${encodeURIComponent(subject)}&body=${encodeURIComponent(body)}`;
  };

  // Potential column: "Journal: Q1, Q2" and "Conference: A, B, Not ranked" (one line each, either may be missing;
  // the database manager writes it with checkboxes). Older forms such as "Q1–Q2" and "CORE A" are read too.
  const J_RANKS = ['Q1', 'Q2', 'Q3', 'Q4'], C_RANKS = ['A*', 'A', 'B', 'C', 'Not ranked'];
  const potOf = s => {
    const line = k => (txt(s).split('\n').find(l => new RegExp('^\\s*' + k + '\\s*:', 'i').test(l)) || '').replace(/^[^:]*:/, '');
    const jl = line('journal').toUpperCase(), cl = line('conference').replace(/core/ig, '');
    const range = jl.match(/Q([1-4])\s*[–-]\s*Q([1-4])/);
    const j = J_RANKS.filter((q, i) => jl.includes(q) || (range && i + 1 >= +range[1] && i + 1 <= +range[2]));
    const c = C_RANKS.filter(r => r === 'Not ranked' ? /not\s*ranked|unranked/i.test(cl)
      : new RegExp('(^|[\\s,/;])' + r.replace('*', '\\*') + (r === 'A' ? '(?!\\*)' : '') + '(?=$|[\\s,/;])', 'i').test(cl.replace(/not\s*ranked|unranked/ig, '')));
    return { j, c };
  };
  const orList = a => a.length < 2 ? a.join('') : a.slice(0, -1).join(', ') + ' or ' + a[a.length - 1];
  // Tooltip text: "Potential to be published at Q1 or Q2 journals and CORE A or B conferences"
  const potText = p => {
    const ranked = p.c.filter(r => r !== 'Not ranked'), nr = p.c.includes('Not ranked');
    const conf = ranked.length ? 'CORE ' + orList([...ranked, ...(nr ? ['unranked'] : [])]) : nr ? 'unranked (Scopus-indexed)' : '';
    const parts = [p.j.length && `${orList(p.j)} journals`, conf && `${conf} conferences`].filter(Boolean);
    return parts.length ? 'Potential to be published at ' + parts.join(' and ') : '';
  };
  // Compact badges next to the title: "Q1–Q2" (journals) and "CORE A/B" (conferences)
  const jLabel = j => j.length > 1 && J_RANKS.indexOf(j[j.length - 1]) - J_RANKS.indexOf(j[0]) === j.length - 1 ? `${j[0]}–${j[j.length - 1]}` : j.join('/');
  const cLabel = c => {
    const ranked = c.filter(r => r !== 'Not ranked'), nr = c.includes('Not ranked');
    // three or more neighbouring ranks become a range: A*, A, B, C -> "A*–C"
    const run = ranked.length > 2 && C_RANKS.indexOf(ranked[ranked.length - 1]) - C_RANKS.indexOf(ranked[0]) === ranked.length - 1;
    return ranked.length ? 'CORE ' + (run ? ranked[0] + '–' + ranked[ranked.length - 1] : ranked.join('/')) + (nr ? '/NR' : '') : nr ? 'Unranked' : '';
  };
  const potBadges = p => (p.j.length ? `<span class="pot pj">${esc(jLabel(p.j))}</span>` : '') + (p.c.length ? `<span class="pot pc">${esc(cLabel(p.c))}</span>` : '');
  const potHtml = t => {
    const p = t.pot; if (!p.j.length && !p.c.length) return '';
    const btn = (tab, rank, label) => `<button type="button" class="btn sm pven" data-tab="${tab}" data-dir="${esc(t.dir)}" data-rank="${esc(rank)}">${esc(label)}</button>`;
    return `<h4>Publication potential</h4><div class="potbox">
      <div class="potbtns">${p.j.map(q => btn('jour', q, `${q} journals`)).join('')}${p.c.map(r => btn('conf', r, r === 'Not ranked' ? 'Unranked conferences' : `CORE ${r} conferences`)).join('')}</div></div>`;
  };
  // Sort = by potential: best (lowest) journal quartile or CORE rank first; topics without one go last
  const bestJ = t => t.pot.j.length ? J_RANKS.indexOf(t.pot.j[0]) : 9, bestC = t => t.pot.c.length ? C_RANKS.indexOf(t.pot.c[0]) : 9;
  const TSORT = { j: (a, b) => bestJ(a) - bestJ(b) || bestC(a) - bestC(b), c: (a, b) => bestC(a) - bestC(b) || bestJ(a) - bestJ(b) };

  const card = t => {
    const closed = isClosed(t);
    const ds = datasets(t.dataset);
    return `<details class="topic${closed ? ' closed' : ''}" id="${esc(t.code)}">
      <summary>
        <div class="tside"><span class="tcode">${esc(t.code)}</span>${t.pot.j.length || t.pot.c.length ? `<span class="pots" title="${esc(potText(t.pot))}">${potBadges(t.pot)}</span>` : ''}</div>
        <div class="thead">
          <h3 class="clamp" title="${esc(t.en)}">${esc(t.en)}</h3>
          ${t.vi ? `<p class="vi clamp">${esc(t.vi)}</p>` : '<p class="vi"></p>'}
          <p class="teaser clamp">${esc((t.fields.Context || '').split('\n')[0])}</p>
          <div class="tmeta">
            <span class="tdir">${esc(t.dirName)}</span>
            ${closed ? `<span class="badge thesis">${esc(t.status)}</span>` : ''}
            ${ds.slice(0, 3).map(d => `<span class="dtag">${esc(d.name.replace(/\s*\(.*?\)\s*/g, ' ').trim())}</span>`).join('')}
          </div>
        </div>
      </summary>
      <div class="tbody">
        <div class="tcols">
          <div><h4>Research description</h4>${fieldsHtml(t, DESC_FIELDS)}</div>
          <div><h4>Research expectation</h4>${fieldsHtml(t, EXP_FIELDS)}
            ${potHtml(t)}
            ${ds.length ? `<h4>Datasets</h4><ul class="dlist">${ds.map(d => `<li>${d.url ? `<a href="${esc(d.url)}" target="_blank" rel="noopener">${esc(d.name)}</a>` : esc(d.name)}</li>`).join('')}</ul>` : ''}
          </div>
        </div>
        <div class="tact">
          ${closed ? '<span class="muted">This topic is already taken.</span>'
            : `<a class="btn pri apply" data-code="${esc(t.code)}" href="${mailto(t)}">Apply for this topic</a>`}
          ${closed ? '' : `<button type="button" class="btn copy-mail" data-code="${esc(t.code)}">Copy application text</button>`}
          <button type="button" class="btn copy" data-code="${esc(t.code)}">Copy link</button>
          ${closed ? '' : `<p class="tnote">Email app did not open? Copy the application text and send it to <strong>${EMAIL}</strong> from Outlook or Gmail, or message me on Zalo: <strong>0366765835</strong>.</p>`}
        </div>
      </div>
    </details>`;
  };

  const norm = s => s.toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/đ/g, 'd');
  // Journal / Conference selects: topics whose Potential includes that rank; they combine with the direction chips and search
  const POTF = [['tj', 'j', J_RANKS, 'Any', q => q], ['tc', 'c', C_RANKS, 'Any', r => r === 'Not ranked' ? 'Unranked' : 'CORE ' + r]];
  const potOk = (t, skip) => POTF.every(([id, k]) => id === skip || !$('#' + id).value || t.pot[k].includes($('#' + id).value));
  const baseList = () => {
    // Taken topics appear only under the "Taken" chip; every other view lists open topics only
    const q = norm($('#q').value.trim());
    return TOPICS.filter(t => (dir === 'taken' ? isClosed(t) : !isClosed(t) && (dir === 'all' || t.dir === dir)) && (!q || t.hay.includes(q)));
  };
  const filtered = () => {
    const list = baseList().filter(t => potOk(t));
    return TSORT[tsort] ? list.sort((a, b) => TSORT[tsort](a, b) || a.ord - b.ord) : list;
  };
  // Options show how many topics each rank would give with the other filters as they are
  const drawPotFilters = () => {
    const base = baseList();
    POTF.forEach(([id, k, ranks, any, label]) => {
      const sel = $('#' + id), v = sel.value, rest = base.filter(t => potOk(t, id));
      sel.innerHTML = `<option value="">${any}</option>` + ranks.map(r => [r, rest.filter(t => t.pot[k].includes(r)).length])
        .filter(([r, n]) => n || r === v).map(([r, n]) => `<option value="${esc(r)}">${esc(label(r))} (${n})</option>`).join('');
      sel.value = v; sel.classList.toggle('on', !!v);
    });
  };
  const drawTopics = () => {
    const list = filtered(), pages = Math.max(1, Math.ceil(list.length / per));
    page = Math.min(Math.max(1, page), pages);
    const from = (page - 1) * per, shown = list.slice(from, from + per);
    const potOn = POTF.some(([id]) => $('#' + id).value);
    $('#list').innerHTML = shown.map(card).join('') || `<div class="empty tempty">No topic matches your search${dir !== 'all' ? ' in this group' : ''}${potOn ? ' with these publication ranks' : ''}.
      ${dir !== 'all' ? '<button type="button" class="linkbtn" data-tfix="all">Search all directions</button>' : ''}${potOn ? '<button type="button" class="linkbtn" data-tfix="pot">Any publication rank</button>' : ''}<button type="button" class="linkbtn" data-tfix="clear">Clear search</button></div>`;
    drawPotFilters();
    $('#pager').innerHTML = pagerHtml(page, pages);
    $('#count').innerHTML = list.length ? `Showing <b>${from + 1}–${from + shown.length}</b> of <b>${list.length}</b> topic${list.length === 1 ? '' : 's'}` : '';
    $$('#dirs button').forEach(b => b.classList.toggle('on', b.dataset.dir === dir));
    const d = dirByCode(dir);
    $('#dirfocus').innerHTML = dir === 'taken' ? 'These topics are already taken by students and are no longer open for applications. They are listed for reference with their original codes.'
      : d && d.focus ? `<strong>Current trends:</strong> ${esc(d.focus)}` : '';
  };

  const renderTopics = wb => {
    DIRS = findTable(wb, 'Directions', h => h.includes('code') && h.includes('direction') && !h.includes('english title'))
      .filter(r => r.code && r.direction)
      .map(r => ({ code: r.code, name: r.direction, focus: pick(r, 'focus (current research trends)', 'focus'), count: 0 }));
    const rows = findTable(wb, 'Topics', h => h.includes('english title')).filter(r => r['english title']);
    rows.forEach((r, i) => {
      let d = dirByCode(r.direction) || DIRS.find(x => x.name.toLowerCase() === r.direction.toLowerCase());
      if (!d) {                                                     // a direction code missing from the Directions sheet
        d = { code: r.direction || 'Other', name: r.direction || 'Other', focus: '', count: 0 };
        DIRS.push(d);
      }
      d.count++;
      // The code is not stored in Excel: it is the direction code + the topic's position among that direction's rows
      // (first row of MI = MI-01). Deleting or moving a row therefore renumbers the topics after it.
      TOPICS.push({ i, code: `${d.code}-${String(d.count).padStart(2, '0')}`, dir: d.code, dirName: d.name,
        en: r['english title'], vi: r['vietnamese title'], dataset: r.dataset, status: r.status,
        desc: r['research description'], expect: r['research expectation'], pot: potOf(r.potential) });
    });
    DIRS = DIRS.filter(d => d.count);
    if (wantDir && dirByCode(wantDir)) dir = dirByCode(wantDir).code;
    if (wantDir && wantDir.toLowerCase() === 'taken') dir = 'taken';
    // Order: directions as in the Directions sheet, then row order in the Topics sheet (= code number)
    const rank = new Map(DIRS.map((d, i) => [d.code, i]));
    TOPICS.sort((a, b) => rank.get(a.dir) - rank.get(b.dir) || a.i - b.i);
    TOPICS.forEach((x, k) => { x.ord = k; });                    // default order, the tie-break of the potential sorts
    TOPICS.forEach(x => {
      const d = parseFields(x.desc, DESC_FIELDS), e = parseFields(x.expect, EXP_FIELDS);
      x.fields = { ...d.out, ...e.out };
      // Help the editor: lines that do not follow the template are listed in the browser console (F12)
      if (d.skipped.length || e.skipped.length) console.warn(`Topic ${x.code}: text outside the template is not shown:`, [...d.skipped, ...e.skipped]);
      x.hay = norm([x.code, x.en, x.vi, x.dataset, x.desc, x.expect, potText(x.pot)].join(' '));
    });
    // Chip counts are open topics; taken ones get their own chip (shown only when there are some)
    const open = TOPICS.filter(t => !isClosed(t)), taken = TOPICS.length - open.length;
    $('#dirs').innerHTML = `<button type="button" data-dir="all">All directions <em>${open.length}</em></button>` +
      DIRS.map(d => `<button type="button" data-dir="${esc(d.code)}">${esc(d.name)} <em>${open.filter(t => t.dir === d.code).length}</em></button>`).join('') +
      (taken ? `<button type="button" data-dir="taken" class="taken-chip">Taken <em>${taken}</em></button>` : '');
    if (dir === 'taken' && !taken) dir = 'all';
    drawTopics();
    openFromHash();
  };

  const openFromHash = ev => {
    const id = decodeURIComponent(location.hash.slice(1)); if (!id) return;
    let el = document.getElementById(id);
    if (!el && TOPICS.some(t => t.code === id)) {                              // go to the page that holds this topic
      if (!filtered().some(t => t.code === id)) { dir = isClosed(TOPICS.find(t => t.code === id)) ? 'taken' : 'all'; $('#q').value = ''; POTF.forEach(([sid]) => { $('#' + sid).value = ''; }); }
      page = Math.floor(filtered().findIndex(t => t.code === id) / per) + 1;
      drawTopics(); el = document.getElementById(id);
    }
    if (el && el.classList.contains('topic')) { el.open = true; el.scrollIntoView({ block: 'start' }); }
    else if (el && el.tagName === 'SECTION' && !ev) requestAnimationFrame(() => el.scrollIntoView({ block: 'start' }));   // #venues etc.: the page grew after the browser jumped
  };
  addEventListener('hashchange', openFromHash);

  $('#dirs').addEventListener('click', e => { const b = e.target.closest('button'); if (b) { dir = b.dataset.dir; page = 1; drawTopics(); } });
  let qt; $('#q').addEventListener('input', () => { clearTimeout(qt); qt = setTimeout(() => { page = 1; drawTopics(); }, 120); });
  $('#per').addEventListener('change', () => { per = +$('#per').value; store.set('per', per); page = 1; drawTopics(); });
  POTF.forEach(([id]) => $('#' + id).addEventListener('change', () => { page = 1; drawTopics(); }));
  $('#tsort').addEventListener('change', () => { tsort = $('#tsort').value; store.set('tsort', tsort); page = 1; drawTopics(); });
  $('#pager').addEventListener('click', e => {
    const b = e.target.closest('button[data-p]'); if (!b || b.disabled) return;
    page = +b.dataset.p; drawTopics();
    $('#dirs').scrollIntoView({ block: 'start' });
  });

  // Copy to clipboard, with a manual fallback for browsers that block it
  const copy = async (b, text, done) => {
    const label = b.textContent;
    try { await navigator.clipboard.writeText(text); b.textContent = done; }
    catch {
      const ta = Object.assign(document.createElement('textarea'), { value: text });
      document.body.appendChild(ta); ta.select();
      const ok = document.execCommand && document.execCommand('copy');
      document.body.removeChild(ta);
      if (ok) b.textContent = done; else prompt('Copy this text:', text);
    }
    setTimeout(() => { b.textContent = label; }, 1800);
  };
  // GoatCounter events (see the script at the end of research.html): which topics students open and apply for.
  // Shown in the dashboard as paths like "apply/MI-07"; nothing is sent when the counter is blocked or on localhost.
  const track = (path, title) => { try { window.goatcounter && goatcounter.count && goatcounter.count({ path, title, event: true }); } catch { } };
  $('#list').addEventListener('toggle', e => {
    const d = e.target; if (d.classList && d.classList.contains('topic') && d.open) track('open/' + d.id, 'Opened topic ' + d.id);
  }, true);
  $('#list').addEventListener('click', e => {
    const a = e.target.closest('a.apply'); if (a) { track('apply/' + a.dataset.code, 'Apply email ' + a.dataset.code); return; }
    const b = e.target.closest('.copy, .copy-mail'); if (!b) return;
    if (b.classList.contains('copy-mail')) track('copy-application/' + b.dataset.code, 'Copied application text ' + b.dataset.code);
    if (b.classList.contains('copy')) return copy(b, location.href.split('#')[0] + '#' + b.dataset.code, 'Link copied');
    const { subject, body } = mailParts(TOPICS.find(t => t.code === b.dataset.code));
    copy(b, `To: ${EMAIL}\nSubject: ${subject}\n\n${body}`, 'Copied');
  });

  // Buttons in the "no topic matches" message
  $('#list').addEventListener('click', e => {
    const b = e.target.closest('[data-tfix]'); if (!b) return;
    if (b.dataset.tfix === 'clear') $('#q').value = ''; else if (b.dataset.tfix === 'pot') POTF.forEach(([id]) => { $('#' + id).value = ''; }); else dir = 'all';
    page = 1; drawTopics();
  });

  /* ---------- venues (sheets "Conferences", "Journals", "Venue Notes") ---------- */
  const MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
  // "Mid December – January" -> [12, 1]; "February–March" -> [2, 3]; "July (round 1) / September (round 2)" -> [7, 9]
  const monthsOf = s => {
    const out = new Set();
    txt(s).replace(/\(.*?\)/g, ' ').split('/').forEach(part => {
      const found = [...part.matchAll(/jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec/gi)]
        .map(m => MONTHS.findIndex(x => x.slice(0, 3).toLowerCase() === m[0].toLowerCase()) + 1);
      if (found.length === 2 && /[–—-]|\bto\b/.test(part)) {                      // a range, possibly across the new year
        for (let m = found[0], n = 0; n < 12; m = m % 12 + 1, n++) { out.add(m); if (m === found[1]) break; }
      } else found.forEach(m => out.add(m));
    });
    return [...out];
  };
  const thisMonth = new Date().getMonth() + 1;
  const soon = new Set([0, 1, 2].map(k => (thisMonth - 1 + k) % 12 + 1));       // this month and the next two

  /* Venue table state. Each tab keeps its own filters and sort, so switching tabs does not lose them. */
  let CONF = [], JOUR = [], NOTES = [], tab = 'conf', vpage = 1, vper = savedPer('vper');
  const RANK_ORDER = { 'A*': 0, A: 1, B: 2, C: 3, Q1: 0, Q2: 1, Q3: 2, Q4: 3 };
  const rankKey = r => r in RANK_ORDER ? RANK_ORDER[r] : 9;
  const rankOf = x => x.rank || (tab === 'conf' ? 'Not ranked' : '');
  const dlKey = x => x.dl.length ? x.dl[0] * 10 + (/^\s*early/i.test(x.deadline) ? 0 : /^\s*late/i.test(x.deadline) ? 2 : 1) : Infinity;
  // Months until the next deadline, counted from this month (this month = 0)
  const upKey = x => x.dl.length ? Math.min(...x.dl.map(m => (m - thisMonth + 12) % 12)) * 10 + dlKey(x) % 10 : Infinity;
  const DEF = {
    conf: { q: '', rank: 'all', dir: 'all', dl: 'any', held: 'any', fmt: 'any', fee: 'any' },
    jour: { q: '', rank: 'all', dir: 'all', ttp: 'any', fee: 'any', pub: 'all' },
  };
  const F = { conf: { ...DEF.conf }, jour: { ...DEF.jour } };
  // Multi-level sort: the latest choice comes first, earlier choices stay as 2nd and 3rd levels (e.g. Fee, then Rank)
  const SORT0 = { conf: [{ key: 'deadline', dir: 1 }], jour: [{ key: 'rank', dir: 1 }] };
  const SORT = { conf: [...SORT0.conf], jour: [...SORT0.jour] };
  const SHORT = { deadline: 'Deadline', upcoming: 'Upcoming deadline', rank: 'Rank', fee: 'Fee', apc: 'Open-access fee', held: 'Held in', name: 'Name', ttp: 'Time to publish', publisher: 'Publisher' };
  const pushSort = (key, toggle) => {
    const list = SORT[tab], first = list[0];
    if (toggle && first.key === key) { list[0] = { key, dir: -first.dir }; return; }
    SORT[tab] = [{ key, dir: 1 }, ...list.filter(s => s.key !== key)].slice(0, 3);
  };

  // Sort keys: a value per row (number or text); Infinity = unknown, always listed last
  const SORTS = {
    conf: { deadline: ['Deadline (Jan → Dec)', dlKey], upcoming: ['Upcoming deadline first', upKey],
      rank: ['Rank (best first)', x => rankKey(x.rank)], fee: ['Lowest fee first', x => x.feeReg],
      held: ['Held in (Jan → Dec)', x => x.held.length ? x.held[0] : Infinity], name: ['Name (A → Z)', x => x.name.toLowerCase()] },
    jour: { rank: ['Rank (Q1 first)', x => rankKey(x.rank)], ttp: ['Fastest to publish', x => x.ttpMax * 100 + x.ttpMin],
      fee: ['Free first, then lowest APC', x => x.diamond ? 0 : (x.free ? 1 : 1e7) + Math.min(x.apc, 1e6)],
      apc: ['Lowest open-access fee (APC)', x => x.apc], name: ['Name (A → Z)', x => x.name.toLowerCase()],
      publisher: ['Publisher (A → Z)', x => (x.publisher || '').toLowerCase() || Infinity] },
  };
  const cmpVal = (x, y, d) => x === y ? 0 : x === Infinity ? 1 : y === Infinity ? -1 : (typeof x === 'string' ? x.localeCompare(y) : x - y) * d;
  const sorted = rows => {
    const tie = tab === 'conf' ? [dlKey, x => rankKey(x.rank)] : [x => rankKey(x.rank)];
    return rows.slice().sort((a, b) => SORT[tab].reduce((r, { key, dir }) => r || cmpVal(SORTS[tab][key][1](a), SORTS[tab][key][1](b), dir), 0) || tie.reduce((r, f) => r || cmpVal(f(a), f(b), 1), 0)
      || a.name.localeCompare(b.name, undefined, { sensitivity: 'base' }));
  };

  // Filter fields per tab: [key, label, options(rows) -> [[value, text]], test(row, value)]
  const monthOpts = (first) => [...first, ...MONTHS.map((m, i) => [String(i + 1), m])];
  const FIELDS = {
    conf: [
      ['rank', 'Rank', null, (x, v) => rankOf(x) === v],
      ['dir', 'Direction', null, (x, v) => x.dirs.includes(v)],
      ['dl', 'Deadline', () => monthOpts([['any', 'Any month'], ['soon', 'Next 3 months']]), (x, v) => v === 'soon' ? x.dl.some(m => soon.has(m)) : x.dl.includes(+v)],
      ['held', 'Held in', () => monthOpts([['any', 'Any month']]), (x, v) => x.held.includes(+v)],
      ['fmt', 'Hybrid', () => [['any', 'Any'], ['online', 'Yes'], ['onsite', 'No']], (x, v) => /yes/i.test(x.hybrid) === (v === 'online')],
      ['fee', 'Regular fee', () => [['any', 'Any fee'], ...[400, 600, 800, 1000].map(n => [String(n), `Up to ≈ USD ${n.toLocaleString('en-US')}`])], (x, v) => x.feeReg <= +v],
    ],
    jour: [
      ['rank', 'Rank', null, (x, v) => rankOf(x) === v],
      ['dir', 'Direction', null, (x, v) => x.dirs.includes(v)],
      ['ttp', 'Time to publish', () => [['any', 'Any time'], ['9', 'Up to 9 months'], ['12', 'Up to 12 months'], ['15', 'Up to 15 months'], ['over', 'Over 15 months']],
        (x, v) => v === 'over' ? x.ttpMax > 15 && x.ttpMax < 999 : x.ttpMax <= +v],
      ['fee', 'Publication fee', () => [['any', 'Any'], ['free', 'Free option available'], ['paid', 'Paid only (no free option)'],
        ...[2000, 3000].map(n => [String(n), `Open access up to ≈ USD ${n.toLocaleString('en-US')}`])],
        (x, v) => v === 'free' ? x.free : v === 'paid' ? !x.free : x.apc <= +v],
      ['pub', 'Publisher', null, (x, v) => x.pub === v],
    ],
  };
  const isDef = (k, v) => v === DEF[tab][k];
  const passes = (x, skip) => {
    const f = F[tab];
    if (f.q && !x.hay.includes(norm(f.q))) return false;
    return FIELDS[tab].every(([k, , , test]) => k === skip || isDef(k, f[k]) || test(x, f[k]));
  };
  // Options whose list depends on the data (rank, direction, publisher) show how many rows each would give
  const dynOpts = (k, data) => {
    const base = data.filter(x => passes(x, k)), n = test => base.filter(test).length;
    const anyText = { rank: 'All ranks', dir: 'All directions', pub: 'All publishers' }[k];
    let vals;
    if (k === 'rank') {
      const order = r => ({ 'A*': '0', A: '1', B: '2', C: '3' }[r] || (/^Q\d/.test(r) ? r : 'z' + r));
      vals = [...new Set(data.map(rankOf))].filter(Boolean).sort((a, b) => order(a).localeCompare(order(b)))
        .map(r => [r, (tab === 'conf' && /^[A-C]/.test(r) ? 'CORE ' : '') + r, n(x => rankOf(x) === r)]);
    } else if (k === 'dir') vals = DIRS.map(d => [d.code, d.name, n(x => x.dirs.includes(d.code))]);
    else vals = [...new Set(data.map(x => x.pub).filter(Boolean))].sort((a, b) => a.localeCompare(b))
      .map(p => [p, p, n(x => x.pub === p)]);
    return [['all', `${anyText} (${base.length})`], ...vals.map(([v, l, c]) => [v, `${l} (${c})`])];
  };
  const optText = (k, v) => {
    const fld = FIELDS[tab].find(f => f[0] === k);
    const list = fld[2] ? fld[2]() : dynOpts(k, tab === 'conf' ? CONF : JOUR);
    return ((list.find(o => o[0] === v) || [])[1] || v).replace(/ \(\d+\)$/, '');
  };

  const buildFields = () => {
    $('#vfields').innerHTML = FIELDS[tab].map(([k, label]) =>
      `<label class="fld"><span>${label}</span><select data-k="${k}" aria-label="${label}"></select></label>`).join('');
    $('#vq').value = F[tab].q;
    $('#vq').placeholder = tab === 'conf' ? 'Search name, full name or proceedings…' : 'Search journal or publisher…';
  };

  const drawVenues = () => {
    const data = tab === 'conf' ? CONF : JOUR, f = F[tab];
    $$('#venues .seg button').forEach(b => b.classList.toggle('on', b.dataset.tab === tab));
    $('#vtabConf').textContent = CONF.length; $('#vtabJour').textContent = JOUR.length;
    // filter selects (counts follow the other filters)
    $$('#vfields select').forEach(sel => {
      const k = sel.dataset.k, fld = FIELDS[tab].find(x => x[0] === k);
      const list = fld[2] ? fld[2]() : dynOpts(k, data);
      sel.innerHTML = list.map(([v, l]) => `<option value="${esc(v)}">${esc(l)}</option>`).join('');
      sel.value = f[k];
      sel.closest('.fld').classList.toggle('set', !isDef(k, f[k]));
    });
    // active filters as removable chips
    const act = FIELDS[tab].filter(([k]) => !isDef(k, f[k])).map(([k, label]) =>
      `<button type="button" class="pill" data-k="${k}" title="Remove this filter">${label}: <b>${esc(optText(k, f[k]))}</b> <span aria-hidden="true">×</span></button>`);
    if (f.q) act.unshift(`<button type="button" class="pill" data-k="q" title="Clear search">Search: <b>${esc(f.q)}</b> <span aria-hidden="true">×</span></button>`);
    $('#vactive').innerHTML = act.length ? act.join('') + '<button type="button" class="linkbtn" id="vclear">Clear all</button>' : '';
    // sort select
    $('#vsort').innerHTML = Object.entries(SORTS[tab]).map(([k, [l]]) => `<option value="${k}">${l}</option>`).join('');
    $('#vsort').value = SORT[tab][0].key;
    const lvl = SORT[tab];
    $('#vsortinfo').innerHTML = lvl.length > 1 ? 'Sorted by ' + lvl.map((s, i) => `${i ? 'then ' : ''}<b>${SHORT[s.key]}</b> ${s.dir > 0 ? '↑' : '↓'}`).join(', ')
      + ' <button type="button" class="linkbtn" id="vsortreset">Reset sort</button>' : '';

    const all = sorted(data.filter(x => passes(x)));
    const pages = Math.max(1, Math.ceil(all.length / vper));
    vpage = Math.min(Math.max(1, vpage), pages);
    const rows = all.slice((vpage - 1) * vper, vpage * vper);
    $('#vpager').innerHTML = pagerHtml(vpage, pages);
    const noun = tab === 'conf' ? 'conference' : 'journal';
    $('#vcount').innerHTML = all.length ? `Showing <b>${(vpage - 1) * vper + 1}–${(vpage - 1) * vper + rows.length}</b> of <b>${all.length}</b> ${noun}${all.length === 1 ? '' : 's'}`
      + (all.length < data.length ? ` <span class="muted">(${data.length} in total)</span>` : '') : `No ${noun}s match`;

    const a = (u, l) => u ? `<a href="${esc(u)}" target="_blank" rel="noopener">${esc(l)}</a>` : esc(l);
    const dirTags = x => x.all ? '<span class="dtag">All directions</span>' : x.dirs.map(c => `<span class="dtag" title="${esc((dirByCode(c) || {}).name)}">${esc(c)}</span>`).join(' ');
    const th = (label, key) => {
      if (!key) return `<th>${label}</th>`;
      const i = SORT[tab].findIndex(s => s.key === key), on = i >= 0, d = on ? SORT[tab][i].dir : 1;
      const mark = on ? (d > 0 ? '↑' : '↓') + (SORT[tab].length > 1 ? `<sup>${i + 1}</sup>` : '') : '↕';
      return `<th aria-sort="${i === 0 ? (d > 0 ? 'ascending' : 'descending') : 'none'}"><button type="button" class="sortbtn${i === 0 ? ' on' : on ? ' on2' : ''}" data-sort="${key}" title="Sort by this column (keeps the previous order as a tie-breaker)">${label}<i aria-hidden="true">${mark}</i></button></th>`;
    };
    const rankBadge = x => tab === 'jour' ? `<span class="q q${esc(x.rank).slice(1)}">${esc(x.rank) || '–'}</span>`
      : `<span class="rk${/^[A-C]/.test(rankOf(x)) ? '' : ' nr'}">${esc(rankOf(x))}</span>`;
    if (!rows.length) {
      $('#venueBox').innerHTML = `<div class="empty vempty">No ${noun} matches these filters. <button type="button" class="linkbtn" id="vclear2">Clear all filters</button></div>`;
    } else if (tab === 'conf') {
      $('#venueBox').innerHTML = `<table class="vt"><thead><tr>${th('Conference', 'name')}${th('Rank', 'rank')}${th('Deadline', 'deadline')}${th('Held in', 'held')}<th>Hybrid</th>${th('Registration fee', 'fee')}</tr></thead><tbody>${
        rows.map(r => `<tr>
          <td class="vname"><strong>${a(r.website, r.name)}</strong><small>${esc(r.full)}</small><div class="dtags">${dirTags(r)}</div></td>
          <td data-label="Rank">${rankBadge(r)}</td>
          <td data-label="Deadline">${esc(r.deadline) || '–'}</td>
          <td data-label="Held in">${esc(r.heldText) || '–'}</td>
          <td data-label="Hybrid">${/yes/i.test(r.hybrid) ? '<span class="badge published">Yes</span>' : '<span class="badge thesis">No</span>'}</td>
          <td data-label="Fee" class="fee">${feeHtml(r.feeText)}</td></tr>`).join('')}</tbody></table>`;
    } else {
      $('#venueBox').innerHTML = `<table class="vt"><thead><tr>${th('Journal', 'name')}${th('Publisher', 'publisher')}${th('Rank', 'rank')}${th('Time to publish', 'ttp')}${th('Publication fee', 'fee')}</tr></thead><tbody>${
        rows.map(r => `<tr>
          <td class="vname"><strong>${a(r.link, r.name)}</strong><div class="dtags">${dirTags(r)}</div></td>
          <td data-label="Publisher">${esc(r.publisher) || '–'}</td>
          <td data-label="Rank">${rankBadge(r)}</td>
          <td data-label="Time to publish" class="nowrap">${esc(r.ttp) || '–'}</td>
          <td data-label="Fee" class="fee">${feeHtml(r.feeText)}</td></tr>`).join('')}</tbody></table>`;
    }
    const notes = NOTES.filter(n => /^all$/i.test(n.to) || n.to.toLowerCase().startsWith(tab === 'conf' ? 'conf' : 'journ'));
    $('#vnotes').innerHTML = notes.length ? `<details><summary>Notes on these ${noun}s (${notes.length})</summary><ul>${notes.map(n => `<li>${linkify(n.note)}</li>`).join('')}</ul></details>` : '';
  };

  // "4–8 months" -> [4, 8]; "6 months" -> [6, 6]; blank or no number -> unknown (sorted last, kept only by "Any time")
  const ttpOf = s => { const n = (txt(s).match(/\d+(\.\d+)?/g) || []).map(Number); return n.length ? [Math.min(...n), Math.max(...n)] : [999, 999]; };
  // Fees: "Regular: ≈USD 900" / "Student: ≈USD 600" (one per line) or "Free". Amounts are turned into USD with rough rates, only for sorting and filtering.
  const RATE = { USD: 1, EUR: 1.1, GBP: 1.3, AUD: 0.66, NZD: 0.6, CAD: 0.73, SGD: 0.75, CNY: 0.14, JPY: 0.0067, KRW: 0.00073, INR: 0.012, VND: 0.00004 };
  const usd = line => {
    if (/\bfree\b/i.test(line)) return 0;
    const m = line.replace(/\$/, 'USD ').match(/\b([A-Z]{3})\s*([\d.,]+)/);
    return m && RATE[m[1]] ? parseFloat(m[2].replace(/,/g, '')) * RATE[m[1]] : Infinity;
  };
  const feeOf = s => {
    const lines = txt(s).split('\n').map(l => l.trim()).filter(Boolean);
    const reg = lines.find(l => !/student/i.test(l)) || lines[0] || '', stu = lines.find(l => /student/i.test(l)) || '';
    return { feeText: lines.join('\n'), feeReg: reg ? usd(reg) : Infinity, feeStu: stu ? usd(stu) : Infinity };
  };
  // Journal fee: "Free (subscription)" / "Free" (no-fee route) and "Open access: USD 3,270" (APC), one per line
  const jfeeOf = s => {
    const lines = txt(s).split('\n').map(l => l.trim()).filter(Boolean), oaLine = lines.find(l => /open access/i.test(l)) || '';
    return { feeText: lines.join('\n'), free: lines.some(l => /^free\b/i.test(l)), diamond: lines.length === 1 && /^free$/i.test(lines[0]), apc: oaLine ? usd(oaLine.replace(/^open access\s*:/i, '')) : Infinity };
  };
  const feeHtml = t => !t ? '–' : t.split('\n').map(l => {
      const f = l.match(/^free\s*(\(.*\))?$/i);
      if (f) return `<span class="fl"><em>${f[1] ? 'Subscription' : 'Open access'}</em><b class="free">Free</b></span>`;
      const o = l.match(/^open access\s*:\s*(.*)$/i);
      if (o) return `<span class="fl"><em>Open access</em><b>${esc(o[1])}</b></span>`;
      const m = l.match(/^(regular|student)\s*:\s*(.*)$/i); return m ? `<span class="fl"><em>${esc(m[1])}</em><b>${esc(m[2])}</b></span>` : `<span class="fl">${esc(l)}</span>`; }).join('');

  const renderVenues = wb => {
    const dirsOf = s => ({ dirs: dirCodes(s), all: /^\s*(all\b.*)?$/i.test(s) });
    CONF = findTable(wb, 'Conferences', h => h.includes('conference') && h.includes('website')).filter(r => r.conference).map((r, i) => {
      const deadline = pick(r, 'submission deadline', 'typical submission deadline'), heldText = pick(r, 'held in', 'typical conference month');
      return { i, name: r.conference, full: r['full name'], rank: r['core rank'], deadline, heldText, hybrid: r.hybrid, website: r.website,
        dl: monthsOf(deadline), held: monthsOf(heldText),
        hay: norm([r.conference, r['full name'], r.proceedings].join(' ')),
        ...dirsOf(pick(r, 'directions', 'research directions')), ...feeOf(pick(r, 'registration fee', 'fee')) };
    });
    JOUR = findTable(wb, 'Journals', h => h.some(x => /^journal( name)?$/.test(x)) && h.includes('rank'))
      .map(r => ({ name: pick(r, 'journal', 'journal name'), publisher: r.publisher, rank: r.rank.toUpperCase(), link: r.link, ...dirsOf(r.directions),
        hay: norm([pick(r, 'journal', 'journal name'), r.publisher].join(' ')),
        pub: txt(r.publisher).split('/')[0].trim(),   // main publisher, for the Publisher filter ("Springer / KOSOMBE" -> Springer)
        ttp: pick(r, 'time to publish'), ...(([a, b]) => ({ ttpMin: a, ttpMax: b }))(ttpOf(pick(r, 'time to publish'))),
        ...jfeeOf(pick(r, 'publication fee', 'apc', 'fee')) }))
      .filter(r => r.name && !/^notes?:?$/i.test(r.name) && !r.name.startsWith('•'));
    NOTES = findTable(wb, 'Venue Notes', h => h.includes('note') && h.includes('applies to')).filter(r => r.note).map(r => ({ to: r['applies to'] || 'All', note: r.note }));

    if (!CONF.length && !JOUR.length) { $('#venues').hidden = true; $('a[href="#venues"]').hidden = true; return; }
    if (!CONF.length) tab = 'jour';
    buildFields(); drawVenues();
  };

  const resetAll = () => { F[tab] = { ...DEF[tab] }; vpage = 1; buildFields(); drawVenues(); };
  $('#venues .seg').addEventListener('click', e => { const b = e.target.closest('button'); if (b && b.dataset.tab !== tab) { tab = b.dataset.tab; vpage = 1; buildFields(); drawVenues(); } });
  $('#vfields').addEventListener('change', e => { const k = e.target.dataset.k; if (k) { F[tab][k] = e.target.value; vpage = 1; drawVenues(); } });
  let qTimer;
  $('#vq').addEventListener('input', e => { clearTimeout(qTimer); qTimer = setTimeout(() => { F[tab].q = e.target.value.trim(); vpage = 1; drawVenues(); }, 150); });
  $('#venues').addEventListener('click', e => {
    const pill = e.target.closest('.pill[data-k]');
    if (pill) { const k = pill.dataset.k; F[tab][k] = DEF[tab][k]; if (k === 'q') $('#vq').value = ''; vpage = 1; drawVenues(); return; }
    if (e.target.closest('#vclear, #vclear2')) { resetAll(); return; }
    const sb = e.target.closest('.sortbtn');
    if (sb) { pushSort(sb.dataset.sort, true); vpage = 1; drawVenues(); return; }
    if (e.target.closest('#vsortreset')) { SORT[tab] = [...SORT0[tab]]; vpage = 1; drawVenues(); }
  });
  // "Publication potential" buttons in an opened topic: show the venues of that direction and rank
  $('#list').addEventListener('click', e => {
    const b = e.target.closest('.pven'); if (!b) return;
    tab = b.dataset.tab; F[tab] = { ...DEF[tab], dir: b.dataset.dir, rank: b.dataset.rank };
    vpage = 1; buildFields(); drawVenues();
    $('#venues').scrollIntoView({ block: 'start' });
  });
  $('#vsort').addEventListener('change', e => { pushSort(e.target.value, false); vpage = 1; drawVenues(); });
  $('#vper').addEventListener('change', () => { vper = +$('#vper').value; store.set('vper', vper); vpage = 1; drawVenues(); });
  $('#vpager').addEventListener('click', e => {
    const b = e.target.closest('button[data-p]'); if (!b || b.disabled) return;
    vpage = +b.dataset.p; drawVenues();
    $('#venues .seg').scrollIntoView({ block: 'start' });
  });

  /* ---------- load ---------- */
  /* ---------- page texts (sheet "Page Text", rows with Page = Research) ----------
     Elements marked data-db="<field in lower case>" keep their HTML text as a fallback. In a value,
     **text** is bold and [text](link) is a link; "... list" fields take one item per line. */
  const inline = t => esc(t).replace(/\*\*(.+?)\*\*/g, '<strong>$1</strong>')
    .replace(/\[([^\]]+)\]\(((?:https?:\/\/|mailto:|#|[\w.\/-]+\.html)[^)\s]*)\)/g, (m, a, u) => `<a href="${u}"${/^https?:/.test(u) ? ' target="_blank" rel="noopener"' : ''}>${a}</a>`)
    .replace(/\n/g, '<br>');
  const renderPage = wb => {
    const n = wb.SheetNames.find(x => x.trim().toLowerCase() === 'page text'); if (!n) return;
    XLSX.utils.sheet_to_json(wb.Sheets[n], { header: 1, defval: '' }).slice(1).forEach(([pg, f, v]) => {
      const key = txt(f).toLowerCase(), val = txt(v); if (txt(pg).toLowerCase() !== 'research' || !key || !val) return;
      const el = $(`[data-db="${key}"]`); if (!el) return;
      el.innerHTML = el.tagName === 'UL' ? val.split('\n').map(x => x.trim()).filter(Boolean).map(x => `<li>${inline(x)}</li>`).join('') : inline(val);
    });
  };
  const pageReady = () => document.documentElement.classList.remove('dbwait');
  const show = wb => { try { renderPage(wb); } catch (e) { console.error(e); } pageReady(); renderTopics(wb); renderVenues(wb); };
  (async () => {
    try {
      if (!window.XLSX) throw new Error('The Excel reader library (SheetJS from cdnjs) did not load. Check your internet connection or ad blocker.');
      const res = await fetch(DB_FILE + '?v=' + Date.now());
      if (!res.ok) throw new Error(res.status === 404 ? DB_FILE + ' was not found in the repository.' : 'HTTP ' + res.status);
      show(XLSX.read(await res.arrayBuffer(), { type: 'array' }));
      if (!TOPICS.length) $('#list').innerHTML = '<p class="empty">No topics yet: add rows to the Topics sheet of data/database.xlsx.</p>';
    } catch (err) {
      console.error(err);
      pageReady();                                                      // keep the fallback texts
      const msg = location.protocol === 'file:'
        ? 'Opened from disk: browsers block reading ' + DB_FILE + '. Run a local server (python -m http.server) or view the GitHub Pages site.'
        : 'Could not load the topic list: ' + err.message;
      $('#list').innerHTML = $('#venueBox').innerHTML = `<p class="empty">${esc(msg)}</p>`;
    }
  })();
})();
