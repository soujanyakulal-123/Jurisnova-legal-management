// ---------- theme + stylesheet ----------
(function () { const t = localStorage.getItem('jn-theme') || 'light'; document.documentElement.setAttribute('data-bs-theme', t); })();
// the server already puts app.css in <head> (faster, no flash of unstyled page); this is only a fallback
if (!document.querySelector('link[href*="/static/app.css"]'))
  document.head.insertAdjacentHTML('beforeend', '<link rel="stylesheet" href="/static/app.css?t=' + Math.floor(Date.now() / 3600000) + '">');

// ---------- session + role guard ----------
const me = JSON.parse(localStorage.getItem('jn') || 'null');
(function guard() {
  const P = location.pathname;
  if (!me || !me.access_token) { localStorage.removeItem('jn'); location = '/static/login.html'; return; }
  if (me.role === 'admin' && !/admin\.html$/.test(P)) location = '/static/admin.html';
  else if (me.role === 'client' && !/(portal|progress|messages|profile)\.html$/.test(P)) location = '/static/portal.html';
  else if (me.role === 'lawyer' && /(admin|portal)\.html$/.test(P)) location = '/static/dashboard.html';
})();

// ---------- log out ----------
function logout() {
  localStorage.removeItem('jn');                       // keeps the light / dark choice
  location.replace('/static/login.html');
}
window.addEventListener('pageshow', e => {              // Back button after logging out
  if (e.persisted && !localStorage.getItem('jn')) location.replace('/static/login.html');
});
window.addEventListener('storage', e => {               // logged out in another tab
  if (e.key === 'jn' && !e.newValue) location.replace('/static/login.html');
});

// ---------- helpers ----------
let jnPending = 0, jnTimer = null;
function jnBar(delta) {                                // a thin bar at the top shows while data is loading (after a short delay, so quick calls never flash)
  if (!document.body) return;
  let b = document.getElementById('jnBar');
  if (!b) { b = document.createElement('div'); b.id = 'jnBar'; b.innerHTML = '<i></i>'; document.body.appendChild(b); }
  jnPending = Math.max(0, jnPending + delta);
  clearTimeout(jnTimer);
  if (jnPending > 0) jnTimer = setTimeout(() => b.classList.add('on'), 200); else b.classList.remove('on');
}
async function api(url, method = 'GET', body) {
  jnBar(1);
  try { return await apiCall(url, method, body); } finally { jnBar(-1); }
}
async function apiCall(url, method, body) {
  const r = await fetch(url, { method, body: body ? JSON.stringify(body) : undefined,
    headers: { Authorization: 'Bearer ' + me.access_token, 'Content-Type': 'application/json' } });
  if (r.status === 401) { localStorage.clear(); location = '/static/login.html'; }
  const d = await r.json().catch(() => ({}));
  if (!r.ok) {
    const first = Array.isArray(d.detail) ? d.detail[0] : null;
    throw new Error(typeof d.detail === 'string' ? d.detail
      : first ? `${(first.loc || []).slice(-1)[0]}: ${first.msg}` : 'Please check the form fields');
  }
  return d;
}
const esc = s => String(s ?? '').replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
const money = n => '₹' + Number(n).toLocaleString('en-IN', { minimumFractionDigits: 2, maximumFractionDigits: 2 });

function toast(msg, type = 'success') {
  let box = document.getElementById('jnToasts');
  if (!box) { box = document.createElement('div'); box.id = 'jnToasts'; document.body.appendChild(box); }
  const t = document.createElement('div');
  t.className = `jn-toast alert alert-${type} shadow${type === 'danger' ? ' danger-shake' : ''}`; t.setAttribute('role', type === 'danger' ? 'alert' : 'status');
  t.innerHTML = (type === 'success' ? '<svg class="jn-ck" viewBox="0 0 24 24" aria-hidden="true"><path d="M5 13l4 4L19 7"/></svg>' : '') + '<span></span>';
  t.lastChild.textContent = msg; box.appendChild(t);
  const kill = () => { if (t.classList.contains('out')) return; t.classList.add('out'); setTimeout(() => t.remove(), 250); };
  t.onclick = kill; setTimeout(kill, 3500);
}

async function getFile(url, name) {            // authenticated download
  const r = await fetch(url, { headers: { Authorization: 'Bearer ' + me.access_token } });
  if (!r.ok) return toast('Download failed', 'danger');
  const a = document.createElement('a'); a.href = URL.createObjectURL(await r.blob()); a.download = name; a.click();
}

async function previewFile(url, name) {        // PDF / image preview in a modal
  if (!/\.(pdf|jpe?g|png)$/i.test(name)) return toast('Preview works for PDF and image files. Use download for Word files.', 'info');
  const r = await fetch(url, { headers: { Authorization: 'Bearer ' + me.access_token } });
  if (!r.ok) return toast('Preview failed', 'danger');
  const src = URL.createObjectURL(await r.blob());
  let m = document.getElementById('pvm');
  if (!m) {
    document.body.insertAdjacentHTML('beforeend', `<div class="modal fade" id="pvm"><div class="modal-dialog modal-xl modal-dialog-centered"><div class="modal-content">
      <div class="modal-header"><h6 class="modal-title" id="pvt"></h6><button class="btn-close" data-bs-dismiss="modal"></button></div>
      <div class="modal-body p-0 text-center bg-light" id="pvb" style="min-height:70vh"></div></div></div></div>`);
    m = document.getElementById('pvm');
    m.addEventListener('hidden.bs.modal', () => {
      const el = document.querySelector('#pvb [src]'); if (el) URL.revokeObjectURL(el.src);
      document.getElementById('pvb').innerHTML = '';
    });
  }
  document.getElementById('pvt').textContent = name;
  document.getElementById('pvb').innerHTML = /\.pdf$/i.test(name)
    ? `<iframe src="${src}" style="width:100%;height:78vh;border:0"></iframe>`
    : `<img src="${src}" style="max-width:100%;max-height:78vh">`;
  bootstrap.Modal.getOrCreateInstance(m).show();
}

function mapsLink(loc) {                       // plain Google Maps search, no API key
  const q = String(loc || '').split(' · ')[0].trim();
  if (!q || /^https?:\/\//i.test(q) || /^(online|zoom|video call|phone)$/i.test(q)) return '';
  return 'https://www.google.com/maps/search/?api=1&query=' + encodeURIComponent(q);
}

// ---------- shared layout: sidebar + header (same for lawyer, client and admin) ----------
const NAV = {
  lawyer: [['dashboard', 'house-door', 'Dashboard', '/static/dashboard.html'], ['clients', 'people', 'Clients', '/static/clients.html'],
    ['cases', 'briefcase', 'Cases', '/static/cases.html'], ['courts', 'bank', 'Courts', '/static/courts.html'],
    ['calendar', 'calendar3', 'Calendar', '/static/calendar.html'],
    ['finance', 'cash-coin', 'Payments & Expenses', '/static/payments.html'],
    ['reports', 'bar-chart-line', 'Reports', '/static/reports.html'],
    ['profile', 'person-circle', 'My Profile', '/static/profile.html']],
  client: [['dashboard', 'house-door', 'Dashboard', '/static/portal.html'], ['cases', 'briefcase', 'My Cases', '/static/portal.html#sec-cases'],
    ['hearings', 'bank', 'Hearings', '/static/portal.html#sec-hearings'], ['documents', 'file-earmark-text', 'Documents', '/static/portal.html#sec-documents'],
    ['appointments', 'calendar-check', 'Appointments', '/static/portal.html#sec-appointments'], ['payments', 'cash-coin', 'Payments', '/static/portal.html#sec-payments'],
    ['messages', 'chat-dots', 'Messages', '/static/messages.html'], ['profile', 'person-circle', 'My Profile', '/static/profile.html']]
};
// which sidebar item each lawyer page belongs to; related pages become tabs inside their module instead of extra sidebar links
const MODULE = { dashboard: 'dashboard', planner: 'dashboard', tasks: 'dashboard', clients: 'clients', consultations: 'clients', cases: 'cases', 'new-case': 'cases',
  courts: 'courts', judges: 'courts', 'my-courts': 'courts', calendar: 'calendar', hearings: 'calendar', documents: 'documents', payments: 'finance', expenses: 'finance',
  messages: 'messages', reports: 'reports', profile: 'profile' };
const TABS = { dashboard: [['dashboard', 'Overview'], ['planner', 'Daily Planner']],
  clients: [['clients', 'Client Profiles'], ['consultations', 'Consultations']],
  courts: [['courts', 'Court Details'], ['judges', 'Judges'], ['my-courts', 'Court-wise Case Statistics']],
  calendar: [['calendar', 'Calendar'], ['hearings', 'Hearings']] };

// on laptop-sized windows the menu starts as a narrow icon strip so the page gets the room; the menu button still opens it
// (once you press the menu button yourself, your choice is remembered and this no longer applies)
function autoCollapse() {
  if (!document.body.classList.contains('has-side') || localStorage.getItem('jn-side') !== null) return;
  document.body.classList.toggle('side-collapsed', window.innerWidth > 900 && window.innerWidth < 1200);
}
window.addEventListener('resize', autoCollapse);

function shell(active) {
  const role = me.role === 'client' ? 'client' : 'lawyer';
  const mod = role === 'client' ? active : (MODULE[active] || active);
  // pages that no longer have their own sidebar link light up the item they belong under
  const hi = role === 'client' ? mod : ({ documents: 'cases', messages: 'clients' }[mod] || mod);
  const items = NAV[role];
  document.body.classList.add('has-side');
  if (localStorage.getItem('jn-side') === '1') document.body.classList.add('side-collapsed'); else autoCollapse();
  document.body.insertAdjacentHTML('afterbegin', `<aside class="side" id="side">
    <a class="logo" href="${items[0][3]}"><b><i class="bi bi-hammer"></i></b><span>JurisNova<small>Lawyer-Client Management</small></span></a>
    <nav class="side-nav">${items.map(([k, i, l, h]) => `<a class="nav-i ${k === hi ? 'active' : ''}" href="${h}" title="${l}"><i class="bi bi-${i}"></i><span>${l}</span></a>`).join('')}</nav>
    <div class="side-foot">${avt(me.id, me.name, 34)}<div class="side-who"><b>${esc(me.name)}</b><small>${role === 'client' ? 'Client' : me.verified === true ? 'Verified lawyer' : me.verified === false ? 'Awaiting verification' : 'Lawyer'}</small></div></div>
  </aside><div class="side-scrim" id="scrim"></div>`);
  const label = (items.find(x => x[0] === mod) || [0, 0, { finance: 'Finance', documents: 'Documents', messages: 'Messages' }[mod] || ''])[2];
  topbar(role === 'client' ? 'client' : 'lawyer', label, role === 'lawyer');
  const tabs = role === 'lawyer' && TABS[mod];                       // sub-pages of this module
  if (tabs) document.querySelector('.topbar').insertAdjacentHTML('afterend', `<div class="mod-tabs">${tabs.map(([k, l]) =>
    `<a href="/static/${k}.html" class="${k === active ? 'on' : ''}">${l}</a>`).join('')}</div>`);
}

// header row: menu button, breadcrumb, search, theme, bell and the profile menu (the only place with Log out)
function topbar(role, crumb, withSearch) {
  const main = document.querySelector('.main') || document.body;
  main.insertAdjacentHTML('afterbegin', `<header class="topbar">
    <button class="icon-btn" id="sideBtn" title="Show or hide the menu"><i class="bi bi-list"></i></button>
    <div class="crumb"><span>JurisNova</span><i class="bi bi-chevron-right"></i><b>${esc(crumb)}</b></div>
    <div class="tb-search" id="tbSearch"></div>
    <div class="tb-actions" id="tbActions">
      <button class="icon-btn" id="tbtn" title="Light / dark mode"><i class="bi bi-moon-stars"></i></button>
      <div class="bell" id="bellBox"></div>
      <div class="pmenu"><button class="avt-btn" id="pbtn" title="Account">${avt(me.id, me.name, 38)}</button>
        <div class="pmenu-p" id="ppanel"><div class="px-3 py-2 border-bottom"><div class="fw-semibold text-truncate">${esc(me.name)}</div><div class="small text-secondary text-truncate">${esc(me.email || '')}</div></div>
          ${role === 'admin' ? '' : '<a href="/static/profile.html"><i class="bi bi-person-circle"></i>My Profile</a><a href="/static/profile.html#settings"><i class="bi bi-gear"></i>Settings</a>'}
          <a href="#" id="logoutBtn" class="text-danger"><i class="bi bi-box-arrow-right"></i>Log out</a></div></div>
    </div></header>`);
  const $b = id => document.getElementById(id);
  $b('logoutBtn').onclick = e => { e.preventDefault(); logout(); };
  $b('pbtn').onclick = e => { e.stopPropagation(); $b('ppanel').classList.toggle('open'); document.getElementById('bpanel').classList.remove('open'); };
  $b('sideBtn').onclick = () => {
    if (window.innerWidth <= 900) return document.body.classList.toggle('side-open');
    const c = document.body.classList.toggle('side-collapsed'); localStorage.setItem('jn-side', c ? '1' : '0');
  };
  const sc = $b('scrim'); if (sc) sc.onclick = () => document.body.classList.remove('side-open');
  document.addEventListener('click', e => { if (!e.target.closest('.pmenu')) $b('ppanel').classList.remove('open'); });
  bell(); if (withSearch) gsearch(); cmdk(role);
}

// ---------- notification bell + theme toggle ----------
function bell() {
  document.getElementById('bellBox').innerHTML = `
    <button class="icon-btn" id="bbtn" title="Notifications"><i class="bi bi-bell"></i><span id="bdot" class="dot badge rounded-pill bg-danger" style="display:none"></span></button>
    <div class="bpanel" id="bpanel">
      <div class="d-flex align-items-center px-3 py-2 border-bottom">
        <b class="me-auto">Notifications</b>
        <button class="btn btn-sm btn-link" id="bread">Mark all read</button>
        <button class="btn btn-sm btn-link text-dark" id="bgear" title="Reminder settings"><i class="bi bi-gear"></i></button></div>
      <div id="bset" class="p-3 border-bottom bg-light" style="display:none">
        <label class="small text-secondary">Remind me before events</label>
        <select id="blead" class="form-select form-select-sm mb-2"><option value="15">15 minutes</option><option value="30">30 minutes</option>
          <option value="60">1 hour</option><option value="120">2 hours</option><option value="1440">1 day</option></select>
        <div class="form-check mb-2"><input class="form-check-input" type="checkbox" id="bmail"><label class="form-check-label small" for="bmail">Also send email reminders</label></div>
        <button class="btn btn-sm btn-navy" id="bsave">Save</button></div>
      <div class="blist" id="blist"></div></div>`;
  const $b = id => document.getElementById(id);
  const ago = iso => { const m = Math.round((Date.now() - new Date(iso)) / 60000);
    return m < 1 ? 'just now' : m < 60 ? m + ' min ago' : m < 1440 ? Math.round(m / 60) + ' h ago' : new Date(iso).toLocaleDateString(); };
  let last = null;
  async function poll() {
    try {
      const d = await api('/api/notifications');
      $b('bdot').textContent = d.unread; $b('bdot').style.display = d.unread ? '' : 'none';
      if (window.__prevUnread != null && d.unread > window.__prevUnread) { $b('bdot').classList.remove('pop'); void $b('bdot').offsetWidth; $b('bdot').classList.add('pop'); }
      window.__prevUnread = d.unread;
      // each notification opens the page it is about (the client, the case, the document...)
      $b('blist').innerHTML = d.items.map((n, ix) => `<${n.link ? 'a href="' + esc(n.link) + '" data-nid="' + n.id + '"' : 'div'} style="--i:${Math.min(ix, 8)}" class="bitem ${n.read ? '' : 'unread'} ${n.link ? 'go' : ''}"><div class="fw-semibold">${esc(n.title)}</div>
        <div class="text-secondary">${esc(n.message)}</div><small class="text-muted">${ago(n.at)}${n.link ? ' &middot; open' : ''}</small></${n.link ? 'a' : 'div'}>`).join('')
        || '<div class="p-3 text-secondary">No notifications yet</div>';
      const top = d.items.length ? d.items[0].id : 0;
      if (last !== null && top > last) toast(d.items[0].title, 'info');
      last = top;
    } catch (e) {}
  }
  $b('tbtn').onclick = () => {
    const t = document.documentElement.getAttribute('data-bs-theme') === 'dark' ? 'light' : 'dark';
    localStorage.setItem('jn-theme', t); location.reload();
  };
  $b('bbtn').onclick = e => { e.stopPropagation(); $b('bpanel').classList.toggle('open'); document.getElementById('ppanel').classList.remove('open'); };
  document.addEventListener('click', e => { if (!e.target.closest('.bell')) $b('bpanel').classList.remove('open'); });
  $b('bread').onclick = async () => { await api('/api/notifications/read', 'POST'); poll(); };
  $b('blist').addEventListener('click', e => {
    const a = e.target.closest('a.bitem'); if (!a) return;
    fetch('/api/notifications/' + a.dataset.nid + '/read', { method: 'POST', headers: { Authorization: 'Bearer ' + me.access_token }, keepalive: true });
    $b('bpanel').classList.remove('open');
  });
  $b('bgear').onclick = async () => {
    const s = $b('bset'); s.style.display = s.style.display === 'none' ? '' : 'none';
    const p = await api('/api/reminder-settings'); $b('blead').value = p.lead_minutes; $b('bmail').checked = p.email_on;
  };
  $b('bsave').onclick = async () => {
    try { await api('/api/reminder-settings', 'PUT', { lead_minutes: +$b('blead').value, email_on: $b('bmail').checked });
      toast('Reminder settings saved'); $b('bset').style.display = 'none';
    } catch (e) { toast(e.message, 'danger'); }
  };
  poll(); setInterval(poll, 30000);
}

// ---------- global search ----------
// wraps the letters you typed in <mark> (safe: every piece of the text is escaped on its own)
function hl(text, q) {
  const t = String(text == null ? '' : text); if (!q) return esc(t);
  try { return t.split(new RegExp('(' + q.replace(/[.*+?^${}()|[\]\\]/g, '\\$&') + ')', 'ig')).map((p, i) => i % 2 ? '<mark>' + esc(p) + '</mark>' : esc(p)).join(''); } catch (e) { return esc(t); }
}
function gsearch() {
  document.getElementById('tbSearch').innerHTML = `<div class="gs"><i class="bi bi-search"></i>
    <input id="gsi" class="form-control" placeholder="Search cases, clients..." autocomplete="off" maxlength="60"><kbd class="gs-k" title="Quick actions" onclick="openQuickActions()">Ctrl K</kbd>
    <div class="gs-p" id="gsp"></div></div>`;
  const inp = document.getElementById('gsi'), pnl = document.getElementById('gsp');
  const G = { clients: ['people', 'Clients'], cases: ['briefcase', 'Cases'], documents: ['file-earmark-text', 'Documents'], appointments: ['calendar-event', 'Appointments'] };
  let tm, seq = 0;
  const box = inp.closest('.gs');
  async function run() {
    const q = inp.value.trim();
    if (q.length < 2) return pnl.classList.remove('open');
    const my = ++seq; let ix = 0; box.classList.add('loading');
    try {
      const d = await api('/api/search?q=' + encodeURIComponent(q));
      if (my !== seq) return;
      pnl.innerHTML = Object.keys(G).map(k => d[k].length ? `<div class="gs-h">${G[k][1]}</div>` +
        d[k].map(r => `<a class="gs-i" style="--i:${ix++}" href="${esc(r.url)}"><i class="bi bi-${G[k][0]} me-2 text-secondary"></i><b>${hl(r.title, q)}</b>
          <div class="small text-secondary ms-4">${hl(r.sub, q)}</div></a>`).join('') : '').join('')
        || `<div class="p-3 text-secondary">No results for “${esc(q)}”</div>`;
      pnl.classList.add('open');
    } catch (e) {} finally { if (my === seq) box.classList.remove('loading'); }
  }
  inp.oninput = () => { clearTimeout(tm); tm = setTimeout(run, 250); };
  inp.onfocus = run;
  inp.onkeydown = e => { if (e.key === 'Enter') { const a = pnl.querySelector('.gs-i'); if (a) location = a.href; } };
  document.addEventListener('click', e => { if (!e.target.closest('.gs')) pnl.classList.remove('open'); });
  document.addEventListener('keydown', e => {
    if (e.key === '/' && !/INPUT|TEXTAREA|SELECT/.test(document.activeElement.tagName)) { e.preventDefault(); inp.focus(); }
    if (e.key === 'Escape') { pnl.classList.remove('open'); inp.blur(); }
  });
}


// ---------- quick actions: press Ctrl+K (or Cmd+K) anywhere to jump to a page, start something new or search ----------
function cmdk(role) {
  const A = role === 'client' ? [['Dashboard', 'house-door', '/static/portal.html'], ['My cases', 'briefcase', '/static/portal.html#sec-cases'], ['Hearings', 'bank', '/static/portal.html#sec-hearings'],
      ['Documents', 'file-earmark-text', '/static/portal.html#sec-documents'], ['Book an appointment', 'calendar-check', '/static/portal.html#sec-appointments'], ['Payments', 'cash-coin', '/static/portal.html#sec-payments'],
      ['Messages', 'chat-dots', '/static/messages.html'], ['My profile', 'person-circle', '/static/profile.html']]
    : role === 'admin' ? [['Dashboard', 'speedometer2', '/static/admin.html#overview'], ['User management', 'people', '/static/admin.html#users'], ['Lawyer verification', 'patch-check', '/static/admin.html#lawyers'],
      ['Court management', 'bank', '/static/admin.html#courts'], ['Case monitoring', 'eye', '/static/admin.html#cases'], ['Reports', 'bar-chart-line', '/static/admin.html#reports'],
      ['Audit logs', 'activity', '/static/admin.html#activity'], ['Settings', 'gear', '/static/admin.html#settings']]
    : [['New case', 'plus-circle', '/static/new-case.html', 'create start'], ['Add a client', 'person-plus', '/static/clients.html', 'create new'], ['Daily planner', 'sun', '/static/planner.html', 'today'],
      ['Tasks and deadlines', 'check2-square', '/static/tasks.html', 'todo'], ['Dashboard', 'house-door', '/static/dashboard.html'], ['Clients', 'people', '/static/clients.html'], ['Cases', 'briefcase', '/static/cases.html'],
      ['Closed cases', 'archive', '/static/cases.html', 'disposed'], ['Courts', 'bank', '/static/courts.html'], ['Judges', 'person-badge', '/static/judges.html'], ['Calendar', 'calendar3', '/static/calendar.html'],
      ['Hearings', 'hammer', '/static/hearings.html'], ['Documents', 'file-earmark-text', '/static/documents.html'], ['Payments and expenses', 'cash-coin', '/static/payments.html', 'invoice receipt fees expense money'], ['Messages', 'chat-dots', '/static/messages.html'], ['Reports', 'bar-chart-line', '/static/reports.html'], ['My profile', 'person-circle', '/static/profile.html']];
  document.body.insertAdjacentHTML('beforeend', `<div class="cmdk" id="cmdk" hidden><div class="cmdk-box" role="dialog" aria-label="Quick actions">
    <div class="cmdk-in"><i class="bi bi-search"></i><input id="cmdkIn" placeholder="${role === 'lawyer' ? 'Type a command, or search clients and cases...' : 'Where do you want to go?'}" autocomplete="off" aria-label="Quick actions"><kbd>Esc</kbd></div>
    <div class="cmdk-list" id="cmdkList" role="listbox"></div><div class="cmdk-foot"><span><kbd>&uarr;</kbd><kbd>&darr;</kbd> move</span><span><kbd>Enter</kbd> open</span><span><kbd>Ctrl</kbd><kbd>K</kbd> toggle</span></div></div></div>`);
  const box = document.getElementById('cmdk'), inp = document.getElementById('cmdkIn'), list = document.getElementById('cmdkList');
  let items = [], at = 0, tm, seq = 0, found = [];
  const paint = () => {
    const q = inp.value.trim().toLowerCase();
    const acts = A.filter(a => !q || (a[0] + ' ' + (a[3] || '')).toLowerCase().includes(q));
    items = [...acts.map(a => ({ t: a[0], i: a[1], u: a[2] })), ...found.map(f => ({ t: f.title, i: f.i, u: f.url, s: f.sub }))];
    at = Math.min(at, Math.max(0, items.length - 1));
    list.innerHTML = items.length ? items.map((x, n) => `<a class="cmdk-i ${n === at ? 'on' : ''}" href="${esc(x.u)}" role="option" data-n="${n}"><i class="bi bi-${x.i}"></i><span>${hl(x.t, inp.value.trim())}${x.s ? `<small>${esc(x.s)}</small>` : ''}</span><em>${n < acts.length ? 'Go' : 'Result'}</em></a>`).join('')
      : '<div class="p-3 text-secondary">Nothing matches that.</div>';
  };
  const G = { clients: 'person', cases: 'briefcase', documents: 'file-earmark-text', appointments: 'calendar-event' };
  async function look() {                                        // lawyers can also search their own clients, cases and documents from here
    const q = inp.value.trim(); found = [];
    if (role !== 'lawyer' || q.length < 2) return paint();
    const my = ++seq, bar = inp.closest('.cmdk-in'); bar.classList.add('loading');
    try { const d = await api('/api/search?q=' + encodeURIComponent(q)); if (my !== seq) return;
      Object.keys(G).forEach(k => (d[k] || []).slice(0, 4).forEach(r => found.push({ title: r.title, sub: r.sub, url: r.url, i: G[k] }))); } catch (e) { }
    if (my === seq) bar.classList.remove('loading');
    paint();
  }
  const open = () => { box.hidden = false; inp.value = ''; found = []; at = 0; paint(); setTimeout(() => inp.focus(), 20); };
  const close = () => { box.hidden = true; };
  inp.oninput = () => { at = 0; paint(); clearTimeout(tm); tm = setTimeout(look, 250); };
  box.addEventListener('mousedown', e => { if (e.target === box) close(); });
  list.addEventListener('click', () => setTimeout(close, 0));
  document.addEventListener('keydown', e => {
    if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'k') { e.preventDefault(); box.hidden ? open() : close(); return; }
    if (box.hidden) return;
    if (e.key === 'Escape') { e.preventDefault(); close(); }
    else if (e.key === 'ArrowDown') { e.preventDefault(); at = Math.min(items.length - 1, at + 1); paint(); list.querySelector('.on')?.scrollIntoView({ block: 'nearest' }); }
    else if (e.key === 'ArrowUp') { e.preventDefault(); at = Math.max(0, at - 1); paint(); list.querySelector('.on')?.scrollIntoView({ block: 'nearest' }); }
    else if (e.key === 'Enter' && items[at]) { e.preventDefault(); close(); location.href = items[at].u; }
  });
  window.openQuickActions = open;
}

// ---------- sortable tables ----------
function sortBy(list, key, dir) {
  return [...list].sort((a, b) => {
    const x = a[key] ?? '', y = b[key] ?? '';
    const r = typeof x === 'number' && typeof y === 'number' ? x - y
      : String(x).localeCompare(String(y), undefined, { numeric: true, sensitivity: 'base' });
    return dir * r;
  });
}
function sortable(table, onChange) {
  let key = null, dir = 1;
  table.querySelectorAll('th[data-k]').forEach(th => {
    th.style.cursor = 'pointer'; th.title = 'Click to sort';
    th.onclick = () => {
      dir = key === th.dataset.k ? -dir : 1; key = th.dataset.k;
      table.querySelectorAll('th .arr').forEach(a => a.remove());
      th.insertAdjacentHTML('beforeend', `<span class="arr ms-1 small">${dir > 0 ? '▲' : '▼'}</span>`);
      onChange();
    };
  });
  return { apply: list => key ? sortBy(list, key, dir) : list };
}

// ---------- profile photos ----------
const _av = {};
async function avatarSrc(uid) {
  if (_av[uid] !== undefined) return _av[uid];
  try {
    const r = await fetch('/api/avatar/' + uid, { headers: { Authorization: 'Bearer ' + me.access_token } });
    _av[uid] = r.ok ? URL.createObjectURL(await r.blob()) : '';
  } catch (e) { _av[uid] = ''; }
  return _av[uid];
}
function avt(uid, name, size = 36) {
  const ini = esc(((name || '?').trim()[0] || '?').toUpperCase());
  return `<span class="avt" data-av="${uid ?? ''}" data-init="${ini}" style="width:${size}px;height:${size}px;font-size:${Math.round(size * .42)}px">${ini}</span>`;
}
async function hydrateAvatars() {
  for (const el of document.querySelectorAll('.avt[data-av]:not([data-done])')) {
    el.dataset.done = '1';
    if (!el.dataset.av) continue;
    const src = await avatarSrc(el.dataset.av);
    if (src) el.innerHTML = `<img src="${src}" alt="">`;
  }
}
function refreshAvatar(uid) {                  // call after changing a photo
  delete _av[uid];
  document.querySelectorAll(`.avt[data-av="${uid}"]`).forEach(el => { el.textContent = el.dataset.init; delete el.dataset.done; });
  hydrateAvatars();
}
let _avT; new MutationObserver(() => { clearTimeout(_avT); _avT = setTimeout(hydrateAvatars, 40); })
  .observe(document.documentElement, { childList: true, subtree: true });

// ---------- charts follow the theme ----------
if (window.Chart && document.documentElement.getAttribute('data-bs-theme') === 'dark') {
  Chart.defaults.color = '#D9CCDA'; Chart.defaults.borderColor = 'rgba(255,255,255,.1)';
}

// ---------- courts and hearings (shared by several pages) ----------
const COURT_COLORS = ['#3E263F', '#B49A65', '#2a9d8f', '#e76f51', '#7A5C80', '#88758A', '#d62828', '#6a994e'];
const courtColor = id => id ? COURT_COLORS[id % COURT_COLORS.length] : '#A895AB';
const HB = { Scheduled: 'primary', Completed: 'success', Postponed: 'warning', Cancelled: 'secondary' };
const hearingBadge = (st, missed) => missed ? '<span class="badge text-bg-danger">Missed - record outcome</span>' : `<span class="badge text-bg-${HB[st] || 'secondary'}">${esc(st)}</span>`;
const dtFmt = iso => iso ? new Date(iso).toLocaleString([], { weekday: 'short', day: 'numeric', month: 'short', year: 'numeric', hour: '2-digit', minute: '2-digit' }) : '-';
const dateFmt = iso => iso ? new Date(iso.length === 10 ? iso + 'T00:00' : iso).toLocaleDateString([], { day: 'numeric', month: 'short', year: 'numeric' }) : '-';
const timeFmt = iso => iso ? new Date(iso).toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' }) : '-';

// =====================================================================================================
// MOTION LAYER: confirmation dialogs, upload progress, drag and drop, slide-out panels, previews and
// small interactions. Nothing here changes how a page looks when it is at rest. Skipped entirely for
// people who prefer reduced motion (the dialogs, panels and uploads still work, just without movement).
// =====================================================================================================
const RM = matchMedia('(prefers-reduced-motion: reduce)').matches;

// ---- confirmation dialog (replaces the browser's plain confirm box): await jnConfirm('Delete this task?')
window.jnConfirm = (msg, opts = {}) => new Promise(res => {
  const danger = opts.danger != null ? opts.danger : /delet|remov|withdraw|cancel|disable|deactivat|permanent/i.test(msg), prev = document.activeElement;
  const el = document.createElement('div'); el.className = 'jn-cf'; el.setAttribute('role', 'alertdialog'); el.setAttribute('aria-modal', 'true');
  el.innerHTML = `<div class="jn-cf-box"><p></p><div class="d-flex"><button type="button" class="btn btn-outline-secondary" data-v="0">Cancel</button><button type="button" class="btn ${danger ? 'btn-danger' : 'btn-navy'}" data-v="1">${opts.ok || 'OK'}</button></div></div>`;
  el.querySelector('p').textContent = msg;
  const done = v => { document.removeEventListener('keydown', key, true); el.classList.add('out'); setTimeout(() => { el.remove(); if (prev && prev.focus) prev.focus(); res(v); }, RM ? 0 : 200); };
  const key = e => {
    if (e.key === 'Escape') { e.preventDefault(); e.stopPropagation(); done(false); }
    else if (e.key === 'Enter' && !(document.activeElement && document.activeElement.dataset && document.activeElement.dataset.v === '0')) { e.preventDefault(); e.stopPropagation(); done(true); }
    else if (e.key === 'Tab') { const b = [...el.querySelectorAll('button')], i = b.indexOf(document.activeElement); e.preventDefault(); b[(i + (e.shiftKey ? -1 : 1) + b.length) % b.length].focus(); }
  };
  el.addEventListener('mousedown', e => { if (e.target === el) done(false); });
  el.addEventListener('click', e => { const b = e.target.closest('button[data-v]'); if (b) done(b.dataset.v === '1'); });
  document.addEventListener('keydown', key, true); document.body.appendChild(el); el.querySelector('[data-v="1"]').focus();
});

(function () {
  const $1 = (sel, root = document) => root.querySelector(sel);

  // ---- uploads show a progress bar while the file travels (every page that sends a file gets this)
  const realFetch = window.fetch.bind(window);
  window.fetch = function (input, init) {
    if (init && init.body instanceof FormData && String(init.method || 'GET').toUpperCase() === 'POST') return xhrUpload(typeof input === 'string' ? input : input.url, init);
    return realFetch(input, init);
  };
  function xhrUpload(url, init) {
    return new Promise((resolve, reject) => {
      const xhr = new XMLHttpRequest(); xhr.open('POST', url); xhr.responseType = 'arraybuffer';
      const h = init.headers || {}; (h instanceof Headers ? [...h.entries()] : Object.entries(h)).forEach(([k, v]) => xhr.setRequestHeader(k, v));
      const file = [...init.body.values()].find(v => v instanceof File); let ui = null;
      const tm = setTimeout(() => { ui = progressToast(file ? file.name : 'file'); }, 250);        // quick uploads never flash a bar
      xhr.upload.onprogress = e => { if (e.lengthComputable && ui) ui.set(e.loaded / e.total); };
      xhr.onload = () => { clearTimeout(tm); if (ui) ui.done(); const st = xhr.status;
        resolve(new Response([101, 204, 205, 304].includes(st) ? null : xhr.response, { status: st, statusText: xhr.statusText, headers: { 'Content-Type': xhr.getResponseHeader('Content-Type') || 'application/json' } })); };
      xhr.onerror = () => { clearTimeout(tm); if (ui) ui.fail(); reject(new TypeError('Network error')); };
      xhr.send(init.body);
    });
  }
  function progressToast(name) {
    let box = document.getElementById('jnToasts'); if (!box) { box = document.createElement('div'); box.id = 'jnToasts'; document.body.appendChild(box); }
    const t = document.createElement('div'); t.className = 'jn-toast alert alert-info shadow'; t.style.flexDirection = 'column'; t.style.alignItems = 'stretch';
    t.innerHTML = '<div class="small fw-semibold" data-l></div><div class="jn-bar"><i></i></div>'; box.appendChild(t);
    const top = document.createElement('div'); top.className = 'jn-up'; document.body.appendChild(top);
    const lab = $1('[data-l]', t), bar = $1('.jn-bar i', t), nm = String(name).length > 28 ? String(name).slice(0, 25) + '...' : name; lab.textContent = 'Uploading ' + nm;
    const gone = () => { t.classList.add('out'); top.style.opacity = 0; setTimeout(() => { t.remove(); top.remove(); }, 300); };
    return { set(p) { const w = Math.round(p * 100); bar.style.width = w + '%'; top.style.width = w + '%'; lab.textContent = `Uploading ${nm} - ${w}%`; },
      done() { bar.style.width = '100%'; top.style.width = '100%'; lab.textContent = 'Upload complete'; setTimeout(gone, 500); }, fail() { gone(); } };
  }

  // ---- drag a file onto an open upload dialog
  document.addEventListener('dragover', e => {
    if (!e.dataTransfer || ![...e.dataTransfer.types].includes('Files')) return;
    const m = $1('.modal.show'); const inp = m && [...m.querySelectorAll('input[type=file]')].find(i => !i.classList.contains('d-none')); if (!inp) return;
    e.preventDefault(); $1('.modal-body', m).classList.add('jn-dz');
  });
  const undrag = () => document.querySelectorAll('.jn-dz').forEach(x => x.classList.remove('jn-dz'));
  document.addEventListener('dragleave', e => { if (!e.relatedTarget) undrag(); });
  document.addEventListener('drop', e => {
    const m = $1('.modal.show'); const inp = m && [...m.querySelectorAll('input[type=file]')].find(i => !i.classList.contains('d-none')); undrag();
    if (!inp || !e.dataTransfer || !e.dataTransfer.files.length) return;
    e.preventDefault(); inp.files = e.dataTransfer.files; inp.dispatchEvent(new Event('change', { bubbles: true })); toast('Added ' + e.dataTransfer.files[0].name, 'info');
  });

  // ---- buttons show a spinner while their form is being sent; fields that fail validation shake
  document.addEventListener('submit', e => {
    const b = e.submitter || (e.target.querySelector && e.target.querySelector('button[type=submit],button:not([type])')); if (!b || RM) return;
    const mo = new MutationObserver(() => { b.classList.toggle('is-loading', b.disabled); if (!b.disabled) mo.disconnect(); });
    mo.observe(b, { attributes: true, attributeFilter: ['disabled'] }); setTimeout(() => { mo.disconnect(); b.classList.remove('is-loading'); }, 15000);
  }, true);
  document.addEventListener('invalid', e => { if (RM) return; const el = e.target; el.classList.add('jn-shake'); setTimeout(() => el.classList.remove('jn-shake'), 420); }, true);

  // ---- numbers in statistic tiles count up the first time they appear
  function countEl(el) {
    if (RM || el.dataset.cu || el.dataset.v || el.closest('.modal')) return;
    const m = /^([^\d-]*)(-?[\d,]*\.?\d+)\s*(%?)$/.exec(el.textContent.trim()); if (!m) return;
    const raw = m[2], target = parseFloat(raw.replace(/,/g, '')); if (!isFinite(target) || target === 0) return;
    el.dataset.cu = 1; const dec = raw.includes('.') ? raw.split('.')[1].length : 0, grp = raw.includes(','), t0 = performance.now();
    const fmt = v => (grp ? v.toLocaleString('en-IN', { minimumFractionDigits: dec, maximumFractionDigits: dec }) : v.toFixed(dec));
    (function tick(now) { const p = Math.min(1, (now - t0) / 700); el.textContent = m[1] + fmt(target * (1 - Math.pow(1 - p, 3))) + m[3]; if (p < 1) requestAnimationFrame(tick); else el.textContent = m[1] + raw + m[3]; })(t0);
  }

  // ---- rows that change flash briefly; tables that are still loading show shimmer rows
  const sigs = new WeakMap(), pend = new Set();
  function flushRows() {
    pend.forEach(tb => {
      const rows = [...tb.rows].filter(r => !r.classList.contains('sk-row') && r.cells.length > 1), now = rows.map(r => r.innerText.replace(/\s+/g, ' ').trim()), prev = sigs.get(tb); sigs.set(tb, now);
      if (RM || !prev || !prev.length) return;
      const seen = new Set(prev), changed = rows.filter((r, i) => !seen.has(now[i]));
      if (changed.length && changed.length < rows.length && changed.length <= 3) changed.forEach(r => { r.classList.add('jn-flash'); setTimeout(() => r.classList.remove('jn-flash'), 1900); });
    }); pend.clear();
  }
  function skeletons() {
    document.querySelectorAll('.main table tbody[id]').forEach(tb => {
      if (tb.rows.length || tb.closest('.modal,.d-none') || RM) return; const cols = (tb.closest('table').tHead && tb.closest('table').tHead.rows[0].cells.length) || 1;
      tb.innerHTML = ('<tr class="sk-row"><td colspan="' + cols + '"><i></i></td></tr>').repeat(3); setTimeout(() => tb.querySelectorAll('.sk-row').forEach(r => r.remove()), 8000);
    });
  }
  const mo = new MutationObserver(ms => {
    for (const m of ms) {
      const tb = m.target.nodeType === 1 && m.target.closest && m.target.closest('tbody'); if (tb && !tb.closest('.modal')) pend.add(tb);
      m.addedNodes.forEach(n => { if (n.nodeType === 1) { if (n.matches && n.matches('.stat h2,.stat h4,.wc h4,.stat h3')) countEl(n); n.querySelectorAll && n.querySelectorAll('.stat h2,.stat h4,.wc h4,.stat h3').forEach(countEl); } });
    }
    if (pend.size) requestAnimationFrame(flushRows);
  });
  document.addEventListener('DOMContentLoaded', () => {
    const main = $1('.main'); if (!main) return; mo.observe(main, { childList: true, subtree: true });
    skeletons(); main.querySelectorAll('.stat h2,.stat h4,.wc h4,.stat h3').forEach(countEl);
    if (window.Chart && !RM) { Chart.defaults.animation = { duration: 800, easing: 'easeOutQuart' }; } else if (window.Chart) Chart.defaults.animation = false;
  });

  // ---- calendar pages slide when you move to the next or previous month
  document.addEventListener('click', e => {
    const b = e.target.closest('.fc-prev-button,.fc-next-button'); if (!b || RM) return; const fc = b.closest('.fc'), cls = b.classList.contains('fc-next-button') ? 'jn-next' : 'jn-prev';
    setTimeout(() => { const hv = fc && fc.querySelector('.fc-view-harness'); if (!hv) return; hv.classList.remove('jn-next', 'jn-prev'); void hv.offsetWidth; hv.classList.add(cls); setTimeout(() => hv.classList.remove(cls), 350); }, 0);
  }, true);

  // ---- expandable details open and close smoothly
  document.addEventListener('click', e => {
    const sm = e.target.closest('summary'); if (!sm || RM) return; const d = sm.parentElement; if (!d || d.tagName !== 'DETAILS') return; e.preventDefault();
    if (d._a) d._a.cancel(); const h0 = sm.offsetHeight, closing = d.open; let from, to;
    if (closing) { from = d.offsetHeight; to = h0; } else { d.open = true; to = d.offsetHeight; from = h0; }
    d.style.overflow = 'hidden'; d._a = d.animate({ height: [from + 'px', to + 'px'] }, { duration: 260, easing: 'cubic-bezier(.22,.61,.36,1)' });
    d._a.onfinish = () => { if (closing) d.open = false; d.style.overflow = ''; d._a = null; }; d._a.oncancel = () => { d.style.overflow = ''; };
  });

  // ---- slide-out details panel. Double-click any table row for a quick view; case and client rows show more
  let pn = null;
  function panel() {
    if (pn) return pn;
    document.body.insertAdjacentHTML('beforeend', '<div class="jn-pn-back" id="jnPnBack"></div><aside class="jn-pn" id="jnPn" role="dialog" aria-modal="true" aria-label="Details"><header><div><h5 id="jnPnT"></h5><small id="jnPnS"></small></div><button type="button" aria-label="Close" id="jnPnX"><i class="bi bi-x-lg"></i></button></header><div class="body" id="jnPnB"></div><footer id="jnPnF"></footer></aside>');
    pn = { el: $1('#jnPn'), back: $1('#jnPnBack'), t: $1('#jnPnT'), s: $1('#jnPnS'), b: $1('#jnPnB'), f: $1('#jnPnF') };
    const close = () => { pn.el.classList.remove('open'); pn.back.classList.remove('open'); if (pn.prev && pn.prev.focus) pn.prev.focus(); };
    pn.close = close; $1('#jnPnX').onclick = close; pn.back.onclick = close;
    document.addEventListener('keydown', e => { if (e.key === 'Escape' && pn.el.classList.contains('open')) { e.stopPropagation(); close(); } }, true);
    return pn;
  }
  const rowsHtml = rows => '<dl>' + rows.map(([k, v], i) => `<dt style="--i:${i}">${esc(k)}</dt><dd style="--i:${i}">${v === '' || v == null ? '<span class="text-muted">-</span>' : esc(v)}</dd>`).join('') + '</dl>';
  window.jnPanel = {
    open(o) {
      const p = panel(); p.prev = document.activeElement; p.t.textContent = o.title || 'Details'; p.s.textContent = o.sub || '';
      p.b.innerHTML = rowsHtml(o.rows || []); p.f.innerHTML = (o.links || []).map(([l, h]) => `<a class="btn btn-navy btn-sm" href="${esc(h)}">${esc(l)}</a>`).join('') + '<button type="button" class="btn btn-outline-secondary btn-sm" onclick="jnPanel.close()">Close</button>';
      p.el.classList.add('open'); p.back.classList.add('open'); setTimeout(() => $1('#jnPnX').focus(), 30); return p;
    }, close() { if (pn) pn.close(); }
  };
  async function openRow(tr) {
    const tbl = tr.closest('table'), heads = [...(tbl.tHead ? tbl.tHead.rows[0].cells : [])].map(c => c.innerText.trim()), rows = [];
    [...tr.cells].forEach((c, i) => { const v = c.innerText.replace(/\s*\n\s*/g, ' - ').trim(), k = heads[i] || ''; if (v && k && !c.querySelector('input[type=checkbox]')) rows.push([k, v]); });
    const link = tr.querySelector('a[href]'), caseA = tr.querySelector('a[href*="workspace.html?id="],a[href*="progress.html?id="]'), cliA = tr.querySelector('a[href*="client.html?id="]');
    const title = (rows[0] && rows[0][1].split(' - ')[0]) || 'Details', crumb = (document.querySelector('.crumb b') || {}).textContent || '';
    const links = []; if (caseA) links.push(['Open case workspace', '/static/workspace.html?id=' + new URL(caseA.href).searchParams.get('id')]); if (cliA) links.push(['Open client panel', cliA.getAttribute('href')]);
    if (!links.length && link && !link.getAttribute('href').startsWith('#') && !/^(javascript|mailto|tel)/.test(link.getAttribute('href'))) links.push(['Open', link.getAttribute('href')]);
    const p = jnPanel.open({ title, sub: crumb, rows, links });
    if (me.role !== 'lawyer') return;
    try {
      if (caseA) { const id = new URL(caseA.href).searchParams.get('id'), w = await api(`/api/cases/${id}/workspace`);
        p.b.innerHTML = rowsHtml([['Case', w.case.case_no + ' - ' + w.case.title], ['Client', w.client.name], ['Court', w.case.court], ['Judge', w.case.judge], ['Status', (w.case.status_group || '') + ' (' + w.case.status + ')'],
          ['Current stage', w.progress.current || 'Not started'], ['Next hearing', (w.hearings.find(h => h.upcoming) || {}).at ? dtFmt(w.hearings.filter(h => h.upcoming).sort((a, b) => a.at.localeCompare(b.at))[0].at) : 'None scheduled'],
          ['Fees pending', '\u20B9' + Number(w.payments.pending).toLocaleString('en-IN')], ['Documents awaiting review', w.documents.filter(d => ['Uploaded', 'Under Review'].includes(d.status)).length], ['Open tasks', w.tasks.filter(t => t.status !== 'Completed').length]]); }
      else if (cliA) { const id = new URL(cliA.href, location).searchParams.get('id'), c = await api('/api/clients/' + id);
        p.b.innerHTML = rowsHtml([['Name', c.name], ['Client ID', c.code || 'CL-' + String(id).padStart(4, '0')], ['Phone', c.phone], ['Email', c.email], ['Address', c.address], ['Cases', (c.cases || []).length]]); }
    } catch (x) { }
  }
  document.addEventListener('dblclick', e => {
    const tr = e.target.closest && e.target.closest('.main tbody tr'); if (!tr || e.target.closest('a,button,input,select,textarea,label,summary') || tr.classList.contains('sk-row') || tr.cells.length < 2 || tr.closest('.modal,[data-no-qv]')) return;
    getSelection().removeAllRanges(); openRow(tr);
  });

  // ---- hover over a client's name to see a small preview of them
  let pv = null, pt = null; const cache = {};
  function hidePv() { clearTimeout(pt); if (pv) pv.classList.remove('open'); }
  document.addEventListener('mouseover', e => {
    const a = e.target.closest && e.target.closest('a[href*="client.html?id="]'); if (!a || !window.me || me.role !== 'lawyer' || RM || a.closest('.jn-pn,.jn-pv')) return;
    clearTimeout(pt); pt = setTimeout(async () => {
      const id = new URL(a.href, location).searchParams.get('id'); if (!id) return;
      try { const c = cache[id] || (cache[id] = await api('/api/clients/' + id));
        if (!pv) { pv = document.createElement('div'); pv.className = 'jn-pv'; document.body.appendChild(pv); pv.onmouseleave = hidePv; pv.onmouseenter = () => clearTimeout(pt); }
        pv.innerHTML = `<b></b><small></small><div class="mt-1"></div><div class="small text-secondary"></div>`; pv.children[0].textContent = c.name; pv.children[1].textContent = c.code || 'CL-' + String(id).padStart(4, '0');
        pv.children[2].textContent = [c.phone, c.email].filter(Boolean).join(' - '); pv.children[3].textContent = (c.cases || []).length + ' case' + ((c.cases || []).length === 1 ? '' : 's');
        const r = a.getBoundingClientRect(); pv.style.left = Math.max(8, Math.min(innerWidth - 306, r.left + scrollX)) + 'px'; pv.style.top = (r.bottom + scrollY + 8) + 'px'; requestAnimationFrame(() => pv.classList.add('open')); } catch (x) { }
    }, 450);
  });
  document.addEventListener('mouseout', e => { const a = e.target.closest && e.target.closest('a[href*="client.html?id="]'); if (a) { clearTimeout(pt); pt = setTimeout(hidePv, 250); } });
})();