/* M365 Performance Test - static web app for GitHub Pages (no backend). */
(function () {
  'use strict';

  const $ = (sel, root) => (root || document).querySelector(sel);
  const $$ = (sel, root) => Array.from((root || document).querySelectorAll(sel));

  // ---------------------------------------------------------------- helpers
  function toast(msg) {
    const t = $('#toast');
    t.textContent = msg;
    t.classList.add('show');
    clearTimeout(toast._t);
    toast._t = setTimeout(() => t.classList.remove('show'), 2200);
  }

  async function copyText(text) {
    try {
      await navigator.clipboard.writeText(text);
    } catch (e) {
      const ta = document.createElement('textarea');
      ta.value = text; document.body.appendChild(ta); ta.select();
      document.execCommand('copy'); ta.remove();
    }
    toast('คัดลอกแล้ว');
  }

  function esc(s) {
    return String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  }

  // GitHub-style heading slug: keep letters, marks, numbers, '-', '_' and spaces
  function slug(text) {
    return text.trim().toLowerCase().replace(/[^\p{L}\p{M}\p{N}\-_ ]/gu, '').replace(/ /g, '-');
  }

  const fmt = v => (v == null ? 'n/a' : v.toFixed(1));

  // Repository links follow the GitHub Pages address (owner.github.io/repo)
  (function setRepoLinks() {
    let owner = 'DekBaCom', repo = 'm365-performance-test';
    if (location.hostname.endsWith('.github.io')) {
      owner = location.hostname.split('.')[0];
      const first = location.pathname.split('/').filter(Boolean)[0];
      if (first) repo = first;
    }
    const base = `https://github.com/${owner}/${repo}`;
    ['#repo-link', '#footer-repo'].forEach(s => { const a = $(s); if (a) a.href = base; });
    const z = $('#zip-link'); if (z) z.href = `${base}/archive/refs/heads/main.zip`;
  })();

  // ---------------------------------------------------------------- router
  const views = ['home', 'check', 'builder', 'manual', 'download'];
  let manualLoaded = false;

  function route() {
    const h = decodeURIComponent(location.hash || '');
    if (h && !h.startsWith('#/')) return;            // plain anchors are handled by the click handler
    const parts = h.replace(/^#\//, '').split('/');
    const view = views.includes(parts[0]) ? parts[0] : 'home';
    views.forEach(v => { $('#view-' + v).hidden = v !== view; });
    $$('#nav a').forEach(a => a.classList.toggle('active', a.dataset.view === view));
    if (view === 'manual') {
      loadManual().then(() => { if (parts[1]) scrollToId(parts.slice(1).join('/')); else window.scrollTo(0, 0); });
    } else {
      window.scrollTo(0, 0);
    }
  }
  window.addEventListener('hashchange', route);

  function scrollToId(id) {
    const el = document.getElementById(id);
    if (el) el.scrollIntoView({ behavior: 'smooth', block: 'start' });
  }

  // In-page anchors (#heading) scroll instead of changing the route
  document.addEventListener('click', e => {
    const a = e.target.closest('a[href^="#"]');
    if (!a) return;
    const href = a.getAttribute('href');
    if (href.startsWith('#/')) return;
    e.preventDefault();
    const id = decodeURIComponent(href.slice(1));
    history.replaceState(null, '', '#/manual/' + encodeURIComponent(id));
    scrollToId(id);
  });

  // ---------------------------------------------------------------- browser check
  const thresholds = { warn: 300, crit: 800 };

  function targets(tenant) {
    const t = (tenant || '').trim().toLowerCase().replace(/[^a-z0-9-]/g, '');
    const list = [
      ['Exchange Online', 'https://outlook.office365.com/'],
      ['Microsoft Teams', 'https://teams.microsoft.com/'],
      ['Entra ID (sign-in)', 'https://login.microsoftonline.com/'],
      ['Microsoft Graph', 'https://graph.microsoft.com/v1.0/$metadata'],
      ['Office.com', 'https://www.office.com/'],
      ['Intune admin center', 'https://intune.microsoft.com/'],
      ['Microsoft Defender portal', 'https://security.microsoft.com/'],
      ['Office CDN (updates)', 'https://officecdn.microsoft.com/'],
    ];
    if (t) {
      list.splice(5, 0, ['SharePoint Online', `https://${t}.sharepoint.com/`], ['OneDrive for Business', `https://${t}-my.sharepoint.com/`]);
    }
    return list.map(([name, url]) => ({ name, url, host: new URL(url).host }));
  }

  async function timedFetch(url, timeoutMs) {
    const ctrl = new AbortController();
    const timer = setTimeout(() => ctrl.abort(), timeoutMs);
    const u = url + (url.includes('?') ? '&' : '?') + '_m365pt=' + Math.random().toString(36).slice(2);
    const t0 = performance.now();
    try {
      // no-cors: the response is opaque, but the request completes and can be timed
      await fetch(u, { mode: 'no-cors', cache: 'no-store', credentials: 'omit', referrerPolicy: 'no-referrer', signal: ctrl.signal });
      return performance.now() - t0;
    } catch (e) {
      return null;
    } finally {
      clearTimeout(timer);
    }
  }

  let lastResults = [];

  function statusOf(r) {
    if (r.ok.length === 0) return 'DOWN';
    const v = r.warm != null ? r.warm : r.first;
    if (v >= thresholds.crit) return 'CRIT';
    if (v >= thresholds.warn || r.fail > 0) return 'WARN';
    return 'OK';
  }

  function renderRows(rows, running) {
    const max = Math.max(thresholds.crit, ...rows.map(r => r.warm || r.first || 0));
    $('#ck-table tbody').innerHTML = rows.map((r, i) => {
      const st = r.done ? r.status : (i === running ? 'RUN' : 'WAIT');
      const label = { RUN: 'กำลังวัด', WAIT: 'รอ' }[st] || st;
      const v = r.warm != null ? r.warm : r.first;
      const pct = v ? Math.min(100, v / max * 100) : 0;
      return `<tr>
        <td><b>${esc(r.name)}</b></td><td class="mono">${esc(r.host)}</td>
        <td class="num">${r.done ? fmt(r.first) : ''}</td>
        <td class="num"><b>${r.done ? fmt(r.warm) : ''}</b></td>
        <td class="num">${r.done && r.ok.length ? fmt(r.min) + ' / ' + fmt(r.max) : ''}</td>
        <td class="num">${r.done ? r.fail + ' / ' + r.samples : ''}</td>
        <td><span class="badge b-${st}">${label}</span></td>
        <td><div class="bar"><span style="width:${pct}%"></span></div></td></tr>`;
    }).join('');
  }

  async function runCheck() {
    const samples = parseInt($('#ck-samples').value, 10);
    const list = targets($('#ck-tenant').value);
    const rows = list.map(t => ({ ...t, samples, ok: [], fail: 0, first: null, warm: null, min: null, max: null, done: false }));
    $('#ck-run').disabled = true; $('#ck-copy').disabled = true; $('#ck-csv').disabled = true;
    renderRows(rows, 0);

    for (let i = 0; i < rows.length; i++) {
      const r = rows[i];
      for (let s = 1; s <= samples; s++) {
        $('#ck-status').textContent = `กำลังวัด ${r.name} (${s}/${samples}) ...`;
        const ms = await timedFetch(r.url, 10000);
        if (ms == null) r.fail++; else r.ok.push(ms);
        if (s === 1) r.first = ms;
        await new Promise(res => setTimeout(res, 150));
      }
      const warm = r.ok.slice(r.first != null ? 1 : 0);
      r.warm = warm.length ? warm.reduce((a, b) => a + b, 0) / warm.length : null;
      if (r.ok.length) { r.min = Math.min(...r.ok); r.max = Math.max(...r.ok); }
      r.done = true;
      r.status = statusOf(r);
      renderRows(rows, i + 1);
    }

    lastResults = rows;
    const bad = rows.filter(r => r.status !== 'OK').length;
    $('#ck-status').textContent = `เสร็จ ${new Date().toLocaleTimeString()} · ${bad === 0 ? 'ทุก endpoint ปกติ' : bad + ' endpoint ต้องตรวจ ให้รันสคริปต์เพื่อดูสาเหตุ'}`;
    $('#ck-run').disabled = false; $('#ck-copy').disabled = false; $('#ck-csv').disabled = false;
  }

  function resultsText() {
    const lines = [`M365 browser latency check - ${new Date().toISOString()}`, `User agent: ${navigator.userAgent}`, ''];
    lastResults.forEach(r => lines.push(`${r.status.padEnd(5)} ${r.name.padEnd(26)} first ${fmt(r.first).padStart(7)} ms  warm avg ${fmt(r.warm).padStart(7)} ms  fail ${r.fail}/${r.samples}`));
    return lines.join('\n');
  }

  function downloadCsv() {
    const head = 'Timestamp,Service,Host,First_ms,WarmAvg_ms,Min_ms,Max_ms,Failures,Samples,Status';
    const ts = new Date().toISOString();
    const body = lastResults.map(r => [ts, r.name, r.host, fmt(r.first), fmt(r.warm), fmt(r.min), fmt(r.max), r.fail, r.samples, r.status]
      .map(v => `"${String(v).replace(/"/g, '""')}"`).join(','));
    const blob = new Blob(['\ufeff' + [head, ...body].join('\r\n')], { type: 'text/csv;charset=utf-8' });
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = `m365-browser-check-${ts.slice(0, 19).replace(/[:T]/g, '')}.csv`;
    a.click();
    setTimeout(() => URL.revokeObjectURL(a.href), 1000);
  }

  $('#ck-run').addEventListener('click', runCheck);
  $('#ck-copy').addEventListener('click', () => copyText(resultsText()));
  $('#ck-csv').addEventListener('click', downloadCsv);
  renderRows(targets('').map(t => ({ ...t, done: false })), -1);
  $('#ck-tenant').addEventListener('input', () => { if (!lastResults.length) renderRows(targets($('#ck-tenant').value).map(t => ({ ...t, done: false })), -1); });

  // ---------------------------------------------------------------- command builder
  const TESTS = {
    Network: ['Exchange Online', 'Microsoft Teams', 'Entra ID (sign-in)', 'Microsoft Graph', 'Office.com', 'SharePoint Online',
      'OneDrive for Business', 'Intune admin center', 'Microsoft Defender portal', 'Office CDN (updates)', 'Teams media (UDP 3478)'],
    Service: ['Graph API (signed-in)', 'Entra ID - read profile', 'Exchange Online - read inbox', 'SharePoint Online - root site',
      'SharePoint Online - list files', 'Teams - joined teams', 'OneDrive - upload/download', 'Service health'],
    App: ['Outlook (desktop app)', 'Word (desktop app)', 'Excel (desktop app)', 'PowerPoint (desktop app)', 'OneNote (desktop app)', 'Teams (new, desktop app)'],
    Diagnostics: ['Office client and add-ins', 'Network path (proxy, VPN, DNS)', 'Machine health'],
  };
  $('#b-tests').innerHTML = Object.entries(TESTS).map(([g, names]) =>
    `<div class="grp"><b>[${g}]</b>${names.map(n => `<label><input type="checkbox" data-group="${g}" value="${esc(n)}"> ${esc(n)}</label>`).join('')}</div>`).join('');

  const q = s => "'" + String(s).replace(/'/g, "''") + "'";   // PowerShell single-quoted string

  function buildArgs() {
    const mode = $('input[name="mode"]:checked').value;
    const headless = mode === 'headless';
    const a = [];
    const notes = [];
    const tenant = $('#b-tenant').value.trim();
    if (tenant) a.push('-TenantName ' + q(tenant));
    const samples = parseInt($('#b-samples').value, 10);
    if (samples && samples !== 3) a.push('-Samples ' + Math.min(20, Math.max(1, samples)));

    let picked = [];
    if (headless) {
      a.push('-NoGui');
      picked = $$('#b-tests input:checked');
      if (picked.length) a.push('-Include ' + picked.map(i => q(i.value)).join(','));
      if ($('#b-signin').checked) a.push('-SignIn');
      if ($('#b-device').checked) a.push('-UseDeviceCode');
      if ($('#b-bundle').checked) a.push('-SupportBundle');
    }
    if ($('#b-safe').checked) a.push('-CompareSafeMode');
    if ($('#b-trace').checked) a.push('-TraceSlow');

    const hook = $('#b-webhook').value.trim();
    const mail = $('#b-email').value.trim();
    if (hook) a.push('-TeamsWebhookUrl ' + q(hook));
    if (mail) a.push('-AlertEmail ' + q(mail));
    if ((hook || mail) && $('#b-level').value !== 'CRIT') a.push('-AlertLevel WARN');

    [['#b-warn', 'WarnMs'], ['#b-crit', 'CritMs'], ['#b-pwarn', 'PerfWarnMs'], ['#b-pcrit', 'PerfCritMs'],
     ['#b-awarn', 'AppWarnMs'], ['#b-acrit', 'AppCritMs'], ['#b-size', 'TransferSizeMB']].forEach(([id, p]) => {
      const v = $(id).value.trim(); if (v) a.push(`-${p} ${parseInt(v, 10)}`);
    });
    const out = $('#b-out').value.trim();
    if (out) a.push('-OutputPath ' + q(out));

    // Notes that prevent common mistakes
    if (!headless) notes.push('โหมด GUI: เลือกเทสและกด Sign in ในหน้าต่าง ตัวเลือก -Include และ -SignIn ใช้ได้เฉพาะ headless');
    if (headless) {
      const groups = new Set(picked.map(i => i.dataset.group));
      if (groups.has('Service') && !$('#b-signin').checked) notes.push('เลือกเทส [Service] แต่ไม่ได้ใส่ -SignIn เทสเหล่านี้จะขึ้น SKIPPED');
      if (groups.has('App')) notes.push('เทส [App] จะเปิดและปิดแอป Office จริง ให้ปิดแอปและบันทึกงานก่อน และแนะนำ Samples = 1');
      if (mail && !$('#b-signin').checked) notes.push('การส่งอีเมล alert ต้อง sign in (ใส่ -SignIn)');
      if ($('#b-sched').checked && $('#b-signin').checked && !$('#b-device').checked) notes.push('งานตั้งเวลาไม่มีคนกด sign in ให้ ควรใช้เฉพาะเทสที่ไม่ต้อง sign in');
      if ($('#b-device').checked && !$('#b-signin').checked) notes.push('-UseDeviceCode มีผลเมื่อใช้คู่กับ -SignIn');
    }
    if (tenant && !/^[a-z0-9-]+$/i.test(tenant)) notes.push('Tenant ควรเป็นชื่อสั้น เช่น contoso (จาก contoso.sharepoint.com) ไม่ใช่โดเมนเต็ม');
    if ($('#b-sched').checked && !headless) notes.push('การตั้งเวลาต้องใช้โหมด Headless');
    return { args: a, notes, headless };
  }

  function updateBuilder() {
    const { args, notes, headless } = buildArgs();
    $('#b-headless-only').style.display = headless ? '' : 'none';
    const cmd = 'Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass -Force\n.\\Test-M365Latency.ps1' + (args.length ? ' ' + args.join(' ') : '');
    $('#b-cmd').textContent = cmd;

    const sched = $('#b-sched').checked && headless;
    $('#b-sched-wrap').hidden = !sched;
    if (sched) {
      const hours = Math.max(1, parseInt($('#b-hours').value, 10) || 1);
      const dir = $('#b-path').value.trim().replace(/[\\/]+$/, '') || 'C:\\Tools\\m365-performance-test';
      // -Command keeps arrays (for -Include) intact; quotes are doubled for the outer single-quoted string
      const inner = `& ${q(dir + '\\Test-M365Latency.ps1')}${args.length ? ' ' + args.join(' ') : ''}`;
      const argument = `-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -Command "${inner.replace(/"/g, '\\"')}"`;
      $('#b-sched-cmd').textContent =
`$action  = New-ScheduledTaskAction -Execute 'powershell.exe' -Argument ${q(argument)}
$trigger = New-ScheduledTaskTrigger -Once -At (Get-Date) -RepetitionInterval (New-TimeSpan -Hours ${hours})
Register-ScheduledTask -TaskName 'M365 Performance Test' -Action $action -Trigger $trigger -Description 'Microsoft 365 latency check every ${hours} hour(s)'`;
    }
    $('#b-notes').innerHTML = notes.map(n => `<p>${esc(n)}</p>`).join('');
  }

  $('#view-builder').addEventListener('input', updateBuilder);
  $('#view-builder').addEventListener('change', updateBuilder);
  $$('[data-copy]').forEach(b => b.addEventListener('click', () => copyText($('#' + b.dataset.copy).textContent)));
  updateBuilder();

  // ---------------------------------------------------------------- manual
  async function loadManual() {
    if (manualLoaded) return;
    const body = $('#manual-body');
    try {
      const res = await fetch('docs/MANUAL.md', { cache: 'no-cache' });
      if (!res.ok) throw new Error('HTTP ' + res.status);
      const md = await res.text();
      body.innerHTML = marked.parse(md, { gfm: true });
    } catch (e) {
      body.innerHTML = `<p>โหลดคู่มือไม่ได้ (${esc(e.message)}) อ่านได้ที่ <a href="docs/MANUAL.md">docs/MANUAL.md</a></p>`;
      return;
    }
    manualLoaded = true;

    // Paths in MANUAL.md are relative to docs/
    $$('img', body).forEach(img => {
      const src = img.getAttribute('src');
      if (src && !/^(https?:|data:|\/)/.test(src)) img.setAttribute('src', 'docs/' + src);
      img.loading = 'lazy';
      img.addEventListener('click', () => {
        const lb = document.createElement('div');
        lb.className = 'lightbox';
        lb.innerHTML = `<img src="${img.src}" alt="">`;
        lb.addEventListener('click', () => lb.remove());
        document.body.appendChild(lb);
      });
    });
    $$('a', body).forEach(a => {
      const href = a.getAttribute('href') || '';
      if (href.startsWith('../')) a.setAttribute('href', href.slice(3));
      else if (!/^(https?:|#|mailto:)/.test(href)) a.setAttribute('href', 'docs/' + href);
      if (/\.ps1$/.test(a.getAttribute('href'))) a.setAttribute('download', '');
      if (/^https?:/.test(href)) { a.target = '_blank'; a.rel = 'noopener'; }
    });

    // Heading ids (same rules as GitHub) and side table of contents
    const heads = $$('h2, h3', body);
    heads.forEach(h => { h.id = slug(h.textContent); });
    const tocItems = $$('h2', body).filter(h => h.textContent.trim() !== 'สารบัญ');
    $('#manual-toc').innerHTML = '<b class="small muted">สารบัญ</b>' +
      tocItems.map(h => `<a href="#${esc(h.id)}" data-id="${esc(h.id)}">${esc(h.textContent)}</a>`).join('');
    // The in-document table of contents duplicates the side one
    const tocHead = $$('h2', body).find(h => h.textContent.trim() === 'สารบัญ');
    if (tocHead) {
      let n = tocHead.nextElementSibling;
      while (n && n.tagName !== 'H2') { const next = n.nextElementSibling; n.remove(); n = next; }
      tocHead.remove();
    }

    // Highlight the current section in the side TOC
    const obs = new IntersectionObserver(entries => {
      entries.forEach(en => {
        if (en.isIntersecting) {
          $$('#manual-toc a').forEach(a => a.classList.toggle('active', a.dataset.id === en.target.id));
        }
      });
    }, { rootMargin: '-80px 0px -70% 0px' });
    tocItems.forEach(h => obs.observe(h));
  }

  // ---------------------------------------------------------------- download sizes
  [['Test-M365Latency.ps1', '#size-main'], ['Intune-Detect-M365Latency.ps1', '#size-intune']].forEach(([f, id]) => {
    fetch(f, { method: 'HEAD' }).then(r => {
      const n = parseInt(r.headers.get('content-length') || '0', 10);
      if (r.ok && n) $(id).textContent = (n / 1024).toFixed(0) + ' KB';
    }).catch(() => {});
  });

  route();
})();
