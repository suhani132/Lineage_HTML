// Shared live-data loader: fetches /api/stm, re-renders when the Excel file changes.
window.STM = (() => {
  let mtime = null, onData = null;
  const badge = () => document.getElementById('live-badge');

  async function load() {
    const r = await fetch('/api/stm', {cache: 'no-store'});
    const d = await r.json();
    if (d.error) throw new Error(d.error);
    mtime = d.mtime;
    if (onData) onData(d);
    setBadge(d.warning ? 'warn' : 'ok', d.warning || `Live · ${d.file} · loaded ${d.loadedAt.slice(11)}`, d.filePath);
  }

  async function poll() {
    try {
      const v = await (await fetch('/api/version', {cache: 'no-store'})).json();
      if (v.mtime && v.mtime !== mtime) { await load(); flash(); }
      else if (v.error) setBadge('warn', v.error);
    } catch { setBadge('err', 'Server offline — run: python3 serve.py'); }
  }

  function setBadge(kind, text, fullPath) {
    const b = badge();
    if (b) {
      b.dataset.kind = kind;
      b.title = fullPath ? `Source file: ${fullPath}\nStatus: ${text}` : text;
      b.querySelector('span').textContent = text;
    }
  }

  function flash() {
    document.body.classList.add('stm-updated');
    setTimeout(() => document.body.classList.remove('stm-updated'), 1600);
  }

  // --- Type suggestions and popover logic ---
  const STANDARD_TYPES = [
    'string', 'bigint', 'int', 'integer', 'timestamp', 'datetime', 'date',
    'boolean', 'double', 'decimal(10,2)', 'float', 'smallint', 'tinyint',
    'binary', 'varchar(255)', 'nvarchar(255)'
  ];

  const SYNONYMS = {
    str: ['string'],
    txt: ['string'],
    text: ['string'],
    char: ['string', 'varchar(255)'],
    varchar2: ['varchar(255)', 'string'],
    number: ['int', 'bigint', 'double', 'decimal(10,2)'],
    numeric: ['decimal(10,2)', 'double'],
    int64: ['bigint'],
    int32: ['int', 'integer'],
    int16: ['smallint'],
    int8: ['tinyint'],
    float64: ['double'],
    float32: ['float'],
    bool: ['boolean'],
    ts: ['timestamp'],
    dt: ['datetime', 'date', 'timestamp'],
  };

  function lev(a, b) {
    a = String(a || '').toLowerCase(); b = String(b || '').toLowerCase();
    const m = a.length, n = b.length;
    const d = Array.from({length: m + 1}, () => new Uint8Array(n + 1));
    for (let i = 0; i <= m; i++) d[i][0] = i;
    for (let j = 0; j <= n; j++) d[0][j] = j;
    for (let i = 1; i <= m; i++) {
      for (let j = 1; j <= n; j++) {
        const cost = a[i - 1] === b[j - 1] ? 0 : 1;
        d[i][j] = Math.min(d[i - 1][j] + 1, d[i][j - 1] + 1, d[i - 1][j - 1] + cost);
      }
    }
    return d[m][n];
  }

  function suggestTypes(bad) {
    const s = String(bad || '').trim().toLowerCase();
    const rec = new Set(SYNONYMS[s] || []);
    const sorted = [...STANDARD_TYPES].sort((a, b) => lev(s, a) - lev(s, b));
    for (const t of sorted.slice(0, 3)) rec.add(t);
    return [...rec];
  }

  async function updateTypeInExcel(sheet, cell, newType) {
    const res = await fetch('/api/update-type', {
      method: 'POST',
      headers: {'Content-Type': 'application/json'},
      body: JSON.stringify({sheet, cell, newType}),
    });
    const contentType = res.headers.get('content-type') || '';
    if (!contentType.includes('application/json')) {
      const text = await res.text();
      if (res.status === 501 || text.includes('501')) {
        throw new Error('Server needs restart: Please restart serve.py (python serve.py) to enable Excel updates.');
      }
      throw new Error(`Server returned HTTP ${res.status}: ${text.slice(0, 100)}`);
    }
    const d = await res.json();
    if (!res.ok || d.error) {
      throw new Error(d.error || `HTTP ${res.status}`);
    }
    await load();
    flash();
    return d;
  }

  let activePopover = null;

  function closePopover() {
    if (activePopover) {
      activePopover.remove();
      activePopover = null;
    }
  }

  function showTypePopover(targetEl, opts) {
    closePopover();
    const {sheet, cell, currType, col, onDone} = opts;
    const recs = suggestTypes(currType);

    const pop = document.createElement('div');
    pop.className = 'stm-popover';

    const recPills = recs.map(t =>
      `<button class="pop-pill pop-rec" data-val="${STM.esc(t)}" title="Suggested correction">★ ${STM.esc(t)}</button>`
    ).join('');

    const otherPills = STANDARD_TYPES.filter(t => !recs.includes(t)).map(t =>
      `<button class="pop-pill" data-val="${STM.esc(t)}">${STM.esc(t)}</button>`
    ).join('');

    pop.innerHTML = `
      <div class="pop-hd">
        <span class="pop-warn">⚠</span>
        <div>
          <div class="pop-title">Invalid Type: <code>${STM.esc(currType || '(blank)')}</code></div>
          <div class="pop-meta">${STM.esc(sheet || '')} · Cell <b>${STM.esc(cell || '')}</b>${col ? ' · ' + STM.esc(col) : ''}</div>
        </div>
        <button class="pop-close" title="Close (Esc)">✕</button>
      </div>
      <div class="pop-sec">
        <div class="pop-lbl">Recommended Corrections:</div>
        <div class="pop-pills">${recPills}</div>
      </div>
      <div class="pop-sec">
        <div class="pop-lbl">Or Choose Valid Type:</div>
        <div class="pop-pills">${otherPills}</div>
      </div>
      <div class="pop-sec">
        <div class="pop-lbl">Custom Type:</div>
        <div class="pop-custom">
          <input type="text" placeholder="e.g. decimal(18,2)" value="${STM.esc(currType)}">
          <button class="pop-btn-save">Save to Excel</button>
        </div>
      </div>
      <div class="pop-status"></div>
    `;

    document.body.appendChild(pop);
    activePopover = pop;

    // Position popover
    const rect = targetEl.getBoundingClientRect();
    const popRect = pop.getBoundingClientRect();
    let left = rect.left + window.scrollX;
    let top = rect.bottom + window.scrollY + 6;

    if (left + popRect.width > window.innerWidth - 16) {
      left = Math.max(16, window.innerWidth - popRect.width - 16);
    }
    if (top + popRect.height > window.innerHeight - 16) {
      top = Math.max(16, rect.top + window.scrollY - popRect.height - 6);
    }
    pop.style.left = `${left}px`;
    pop.style.top = `${top}px`;

    const statusEl = pop.querySelector('.pop-status');
    const inputEl = pop.querySelector('.pop-custom input');

    async function applyUpdate(newType) {
      newType = (newType || '').trim();
      if (!newType) {
        statusEl.className = 'pop-status err';
        statusEl.textContent = 'Please enter a valid type name.';
        return;
      }
      statusEl.className = 'pop-status';
      statusEl.textContent = `Saving '${newType}' to Excel (${cell})...`;
      pop.querySelectorAll('button, input').forEach(el => el.disabled = true);
      try {
        await updateTypeInExcel(sheet, cell, newType);
        statusEl.className = 'pop-status ok';
        statusEl.textContent = `✓ Saved in Excel! File updated.`;
        setTimeout(() => {
          closePopover();
          if (onDone) onDone(newType);
        }, 600);
      } catch (err) {
        pop.querySelectorAll('button, input').forEach(el => el.disabled = false);
        statusEl.className = 'pop-status err';
        statusEl.textContent = `Error: ${err.message}`;
      }
    }

    pop.querySelectorAll('.pop-pill').forEach(btn => {
      btn.onclick = e => { e.stopPropagation(); applyUpdate(btn.dataset.val); };
    });

    pop.querySelector('.pop-btn-save').onclick = e => {
      e.stopPropagation();
      applyUpdate(inputEl.value);
    };

    inputEl.onkeydown = e => {
      if (e.key === 'Enter') { e.preventDefault(); applyUpdate(inputEl.value); }
      if (e.key === 'Escape') { closePopover(); }
    };

    pop.querySelector('.pop-close').onclick = e => { e.stopPropagation(); closePopover(); };
  }

  // Close popover when clicking outside or pressing Escape
  document.addEventListener('pointerdown', e => {
    if (activePopover && !activePopover.contains(e.target) && !e.target.closest('.bad-type')) {
      closePopover();
    }
  });

  document.addEventListener('keydown', e => {
    if (e.key === 'Escape' && activePopover) {
      closePopover();
    }
  });

  // Inject styles if needed
  const styleEl = document.createElement('style');
  styleEl.textContent = `
    .ty.bad-type, i.bad-type {
      background: rgba(239, 68, 68, 0.28) !important;
      color: #fca5a5 !important;
      border: 1px solid #ef4444 !important;
      border-radius: 4px !important;
      padding: 1px 6px !important;
      font-weight: 700 !important;
      cursor: pointer !important;
      display: inline-flex !important;
      align-items: center !important;
      gap: 3px !important;
      box-shadow: 0 0 8px rgba(239, 68, 68, 0.4) !important;
      transition: all 0.15s !important;
    }
    .ty.bad-type:hover, i.bad-type:hover {
      background: #ef4444 !important;
      color: #ffffff !important;
      box-shadow: 0 0 12px rgba(239, 68, 68, 0.8) !important;
      transform: scale(1.05) !important;
    }
    .ibad {
      display: inline-flex;
      align-items: center;
      background: rgba(239, 68, 68, 0.25);
      border: 1px solid #ef4444;
      color: #f87171;
      font-size: 10px;
      font-weight: 700;
      padding: 0 5px;
      border-radius: 99px;
      margin-left: 6px;
    }
    .kpi.kpi-bad {
      border-color: rgba(239, 68, 68, 0.5);
      background: rgba(239, 68, 68, 0.1);
    }
    .kpi.kpi-bad b {
      color: #f87171;
    }
    .c-bad {
      background: rgba(239, 68, 68, 0.22) !important;
      color: #fca5a5 !important;
      border: 1px solid rgba(239, 68, 68, 0.6) !important;
      font-weight: 600 !important;
    }
    .stm-popover {
      position: fixed;
      z-index: 10000;
      width: 330px;
      background: #111827;
      border: 1px solid #374151;
      border-radius: 12px;
      box-shadow: 0 16px 40px rgba(0,0,0,0.7), 0 0 0 1px rgba(239,68,68,0.3);
      color: #f3f4f6;
      font-family: Inter, system-ui, sans-serif;
      font-size: 12px;
      padding: 14px;
      animation: stm-pop-in 0.15s cubic-bezier(0.16, 1, 0.3, 1);
    }
    @keyframes stm-pop-in {
      from { opacity: 0; transform: translateY(-4px) scale(0.96); }
      to { opacity: 1; transform: translateY(0) scale(1); }
    }
    .stm-popover .pop-hd {
      display: flex;
      align-items: flex-start;
      gap: 9px;
      margin-bottom: 10px;
      border-bottom: 1px solid #1f2937;
      padding-bottom: 8px;
    }
    .stm-popover .pop-warn {
      font-size: 16px;
      color: #ef4444;
      line-height: 1.2;
    }
    .stm-popover .pop-title {
      font-weight: 600;
      font-size: 13px;
      color: #f87171;
    }
    .stm-popover .pop-title code {
      background: #030712;
      padding: 1px 5px;
      border-radius: 4px;
      color: #fca5a5;
    }
    .stm-popover .pop-meta {
      font-size: 11px;
      color: #9ca3af;
      margin-top: 2px;
      font-family: ui-monospace, monospace;
    }
    .stm-popover .pop-close {
      margin-left: auto;
      color: #9ca3af;
      cursor: pointer;
      background: none;
      border: 0;
      font-size: 14px;
      padding: 0 4px;
      border-radius: 4px;
    }
    .stm-popover .pop-close:hover { color: #fff; background: #374151; }
    .stm-popover .pop-sec {
      margin-top: 10px;
    }
    .stm-popover .pop-lbl {
      font-size: 10px;
      text-transform: uppercase;
      letter-spacing: 0.06em;
      color: #9ca3af;
      margin-bottom: 6px;
      font-weight: 600;
    }
    .stm-popover .pop-pills {
      display: flex;
      flex-wrap: wrap;
      gap: 5px;
    }
    .stm-popover .pop-pill {
      background: #1f2937;
      border: 1px solid #374151;
      color: #e5e7eb;
      border-radius: 6px;
      padding: 3px 8px;
      font-family: ui-monospace, monospace;
      font-size: 11px;
      cursor: pointer;
      transition: all 0.15s;
    }
    .stm-popover .pop-pill:hover {
      background: #2563eb;
      border-color: #3b82f6;
      color: #fff;
    }
    .stm-popover .pop-pill.pop-rec {
      background: rgba(16, 185, 129, 0.18);
      border-color: rgba(16, 185, 129, 0.6);
      color: #6ee7b7;
      font-weight: 600;
    }
    .stm-popover .pop-pill.pop-rec:hover {
      background: #059669;
      color: #fff;
    }
    .stm-popover .pop-custom {
      display: flex;
      gap: 6px;
      margin-top: 6px;
    }
    .stm-popover .pop-custom input {
      flex: 1;
      background: #030712;
      border: 1px solid #374151;
      border-radius: 6px;
      padding: 5px 8px;
      color: #fff;
      font-family: ui-monospace, monospace;
      font-size: 11px;
      outline: none;
    }
    .stm-popover .pop-custom input:focus {
      border-color: #3b82f6;
    }
    .stm-popover .pop-custom button {
      background: #2563eb;
      color: #fff;
      border: 0;
      border-radius: 6px;
      padding: 5px 10px;
      font-size: 11px;
      font-weight: 600;
      cursor: pointer;
    }
    .stm-popover .pop-custom button:hover {
      background: #1d4ed8;
    }
    .stm-popover .pop-status {
      margin-top: 8px;
      font-size: 11px;
      min-height: 16px;
    }
    .stm-popover .pop-status.err {
      color: #f87171;
    }
    .stm-popover .pop-status.ok {
      color: #34d399;
    }
  `;
  document.head.appendChild(styleEl);

  return {
    start(cb) { onData = cb; load().catch(e => setBadge('err', e.message)); setInterval(poll, 2000); },
    allObjects: d => d.systems.flatMap(s => s.objects.map(o => ({...o, system: s.name}))),
    esc: s => String(s ?? '').replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c])),
    updateType: updateTypeInExcel,
    suggestTypes,
    showTypePopover,
    closePopover,
  };
})();
