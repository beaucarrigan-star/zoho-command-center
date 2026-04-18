// ============================================================
// Email Triage Agent — Frontend
// Karpathy principles: show the AI's work, keep the human in
// the loop, tight feedback cycle, observable at every step.
// ============================================================

// Update BACKEND_URL to your deployed server address.
const BACKEND_URL = 'http://localhost:3001';
const API_KEY = '';  // Set if you configured API_KEY in .env

const HEADERS = {
  'Content-Type': 'application/json',
  ...(API_KEY ? { 'x-api-key': API_KEY } : {})
};

// ── Persona definitions ──────────────────────────────────────
// Each persona has: keywords to match, label, CSS class, and
// a description of the lens it applies to action items.
const PERSONAS = {
  cs: {
    label: 'Customer Service',
    cls: 'cs',
    keywords: ['support', 'issue', 'problem', 'bug', 'ticket', 'complaint', 'broken', 'error', 'help', 'refund', 'cancel'],
    actionLens: 'Resolve issue fast, log case, update account history.'
  },
  csuccess: {
    label: 'Customer Success',
    cls: 'csuccess',
    keywords: ['renewal', 'onboard', 'health', 'adoption', 'expand', 'upsell', 'qbr', 'review', 'checkin', 'check-in', 'success'],
    actionLens: 'Drive adoption, identify expansion, protect renewal.'
  },
  bd: {
    label: 'Biz Dev',
    cls: 'bd',
    keywords: ['partnership', 'partner', 'integration', 'collaborate', 'opportunity', 'proposal', 'intro', 'explore', 'demo', 'pricing', 'quote'],
    actionLens: 'Qualify opportunity, advance deal, create CRM records.'
  }
};

// ── State ────────────────────────────────────────────────────
let allEmails     = [];
let currentFilter  = 'all';
let currentPersona = 'all';

// ── Init ─────────────────────────────────────────────────────
ZOHO.embeddedApp.init().then(() => loadEmails()).catch(() => loadEmails());

// ── Data loading ─────────────────────────────────────────────
async function loadEmails() {
  try {
    const res = await fetch(`${BACKEND_URL}/api/emails?limit=200`, { headers: HEADERS });
    if (!res.ok) throw new Error(`HTTP ${res.status}`);
    const data = await res.json();
    allEmails = data.emails || [];
    renderEmails();
    updateStats();
    document.getElementById('lastFetched').textContent =
      `${allEmails.length} emails · last refreshed ${new Date().toLocaleTimeString()}`;
  } catch (e) {
    showStatus(`Cannot reach backend (${e.message}). Is the server running on ${BACKEND_URL}?`, 'warning');
    document.getElementById('lastFetched').textContent = 'Backend not connected';
  }
}

async function fetchEmails() {
  const btn = document.getElementById('fetchBtn');
  btn.disabled = true;
  btn.textContent = 'Fetching…';
  showLoading(true);
  try {
    const res = await fetch(`${BACKEND_URL}/api/emails/fetch`, { method: 'POST', headers: HEADERS });
    if (!res.ok) {
      const err = await res.json().catch(() => ({ error: `HTTP ${res.status}` }));
      throw new Error(err.error || `HTTP ${res.status}`);
    }
    const data = await res.json();
    showStatus(`Fetched ${data.fetched} new email${data.fetched !== 1 ? 's' : ''}.`, 'success');
    await loadEmails();
  } catch (e) {
    showStatus('Fetch failed: ' + e.message, 'danger');
  } finally {
    btn.disabled = false;
    btn.textContent = 'Fetch Emails';
    showLoading(false);
  }
}

async function sendSummary() {
  showLoading(true);
  try {
    const res = await fetch(`${BACKEND_URL}/api/summary/send`, { method: 'POST', headers: HEADERS });
    if (!res.ok) throw new Error(`HTTP ${res.status}`);
    const data = await res.json();
    showStatus(`Daily summary sent! (${data.emailsIncluded} emails included)`, 'success');
  } catch (e) {
    showStatus('Failed to send summary: ' + e.message, 'danger');
  } finally {
    showLoading(false);
  }
}

// ── Persona detection ─────────────────────────────────────────
function detectPersona(email) {
  const text = `${email.subject} ${email.body} ${email.from} ${(email.analysis?.tags || []).join(' ')}`.toLowerCase();
  for (const [key, p] of Object.entries(PERSONAS)) {
    if (p.keywords.some(kw => text.includes(kw))) return key;
  }
  return null;
}

// ── Filtering ─────────────────────────────────────────────────
function setFilter(f) {
  currentFilter = f;
  ['all','HIGH','MEDIUM','LOW','pending'].forEach(id => {
    const btn = document.getElementById(`filter-${id}`);
    if (!btn) return;
    const active = id === f;
    const map = { all:'primary', HIGH:'danger', MEDIUM:'warning', LOW:'success', pending:'info' };
    const color = map[id] || 'primary';
    btn.className = `btn btn-sm ${active ? `btn-${color}` : `btn-outline-${color}`}`;
  });
  renderEmails();
}

function setPersona(p) {
  currentPersona = p;
  ['all','cs','csuccess','bd'].forEach(id => {
    const btn = document.getElementById(`persona-${id}`);
    if (!btn) return;
    const active = id === p;
    if (id === 'all') {
      btn.className = `btn btn-sm ${active ? 'btn-secondary' : 'btn-outline-secondary'}`;
    } else {
      const styles = { cs: '#0ea5e9', csuccess: '#10b981', bd: '#8b5cf6' };
      const color = styles[id] || '#6c757d';
      btn.style.borderColor = color;
      btn.style.color = active ? 'white' : color;
      btn.style.background = active ? color : '';
    }
  });
  renderEmails();
}

function getFilteredEmails() {
  let list = allEmails;

  if (currentPersona !== 'all') {
    list = list.filter(e => detectPersona(e) === currentPersona);
  }

  if (currentFilter === 'all') return list;
  if (currentFilter === 'pending') {
    return list.filter(e => {
      const z = e.analysis?.zoho_records;
      return z && (
        (z.contact?.create && !e.pushed.contact) ||
        (z.account?.create && !e.pushed.account) ||
        (z.deal?.create    && !e.pushed.deal)
      );
    });
  }
  return list.filter(e => e.analysis?.priority === currentFilter);
}

// ── Stats ─────────────────────────────────────────────────────
function updateStats() {
  document.getElementById('statTotal').textContent   = allEmails.length;
  document.getElementById('statHigh').textContent    = allEmails.filter(e => e.analysis?.priority === 'HIGH').length;
  document.getElementById('statActions').textContent = allEmails.reduce((n, e) => n + (e.analysis?.action_items?.length || 0), 0);
  document.getElementById('statPending').textContent = allEmails.filter(e => {
    const z = e.analysis?.zoho_records;
    return z && (
      (z.contact?.create && !e.pushed.contact) ||
      (z.account?.create && !e.pushed.account) ||
      (z.deal?.create    && !e.pushed.deal)
    );
  }).length;
}

// ── Rendering ─────────────────────────────────────────────────
function renderEmails() {
  const emails = getFilteredEmails();
  const container = document.getElementById('emailList');

  if (!emails.length) {
    container.innerHTML = `<div class="no-emails"><div style="font-size:28px" class="mb-2">📭</div><div>No emails match this filter.</div></div>`;
    return;
  }

  const priorityOrder = { HIGH: 0, MEDIUM: 1, LOW: 2 };
  const sorted = [...emails].sort((a, b) => {
    const pa = priorityOrder[a.analysis?.priority] ?? 1;
    const pb = priorityOrder[b.analysis?.priority] ?? 1;
    return pa !== pb ? pa - pb : new Date(b.date) - new Date(a.date);
  });

  container.innerHTML = sorted.map(renderEmailCard).join('');
}

function renderEmailCard(email) {
  const a       = email.analysis;
  const priority = a?.priority  || 'LOW';
  const sentiment = a?.sentiment || 'NEUTRAL';
  const persona  = detectPersona(email);
  const pDef     = persona ? PERSONAS[persona] : null;

  const date = new Date(email.date).toLocaleDateString('en-US', {
    month: 'short', day: 'numeric', hour: '2-digit', minute: '2-digit'
  });

  const tagsHtml = (a?.tags || [])
    .map(t => `<span class="badge bg-light text-dark border me-1" style="font-size:11px">${esc(t)}</span>`)
    .join('');

  const actionsHtml = (a?.action_items || []).map(item => `
    <div class="action-item">
      ${esc(item.description)}
      <span class="badge bg-secondary ms-1" style="font-size:10px">${item.type}</span>
      ${item.due ? `<span class="badge bg-info text-dark ms-1" style="font-size:10px">${item.due}</span>` : ''}
    </div>`).join('');

  const crmHtml = renderCrmSection(email);

  return `
<div class="widget-card p-${priority}" id="email-${email.id}">
  <div class="d-flex justify-content-between align-items-start gap-2 mb-2">
    <div class="flex-grow-1 overflow-hidden">
      <div class="fw-semibold text-truncate">${esc(email.subject)}</div>
      <div style="font-size:12px;color:#6c757d">${esc(email.from)} · ${date}</div>
    </div>
    <div class="d-flex gap-1 flex-shrink-0 flex-wrap justify-content-end">
      <span class="badge bg-${priority}">${priority}</span>
      <span class="badge bg-${sentiment}" style="opacity:.85">${sentiment}</span>
      ${pDef ? `<span class="badge bg-${pDef.cls}" title="${pDef.actionLens}">${pDef.label}</span>` : ''}
    </div>
  </div>

  ${a ? `
    <p class="mb-2" style="font-size:13px;color:#333">${esc(a.summary)}</p>
    ${tagsHtml ? `<div class="mb-2">${tagsHtml}</div>` : ''}
    ${a.action_items?.length ? `
      <div class="mb-1">
        <small class="fw-semibold text-uppercase text-muted">Action Items</small>
        ${actionsHtml}
      </div>` : ''}
    ${crmHtml}
  ` : `
    <div class="text-muted" style="font-size:13px">
      ${email.analysisError ? `⚠️ Analysis error: ${esc(email.analysisError)}` : '⏳ Analysis pending…'}
    </div>
  `}
</div>`;
}

function renderCrmSection(email) {
  const z = email.analysis?.zoho_records;
  if (!z) return '';
  if (!z.contact?.create && !z.account?.create && !z.deal?.create) return '';

  let rows = '';
  let anyUnpushed = false;

  if (z.contact?.create) {
    const d = z.contact.data;
    const name = [d.First_Name, d.Last_Name].filter(Boolean).join(' ') || 'Contact';
    if (email.pushed?.contact) {
      rows += crmPushedRow('Contact', name);
    } else {
      anyUnpushed = true;
      rows += crmCheckboxRow(email.id, 'contact', 'Contact',
        `${esc(name)}${d.Title ? ` (${esc(d.Title)})` : ''}`,
        `${esc(d.Email || '')} · ${esc(z.contact.reason)}`);
    }
  }

  if (z.account?.create) {
    const d = z.account.data;
    const name = d.Account_Name || 'Account';
    if (email.pushed?.account) {
      rows += crmPushedRow('Account', name);
    } else {
      anyUnpushed = true;
      rows += crmCheckboxRow(email.id, 'account', 'Account',
        `${esc(name)}${d.Industry ? ` · ${esc(d.Industry)}` : ''}`,
        esc(z.account.reason));
    }
  }

  if (z.deal?.create) {
    const d = z.deal.data;
    const name = d.Deal_Name || 'Deal';
    const amount = d.Amount ? ` · $${Number(d.Amount).toLocaleString()}` : '';
    if (email.pushed?.deal) {
      rows += crmPushedRow('Deal', name + amount);
    } else {
      anyUnpushed = true;
      rows += crmCheckboxRow(email.id, 'deal', 'Deal',
        `${esc(name)}${amount}${d.Stage ? ` · ${esc(d.Stage)}` : ''}`,
        esc(z.deal.reason));
    }
  }

  return `
<div class="crm-section">
  <small class="fw-semibold text-uppercase text-muted d-block mb-1" style="font-size:11px">Suggested CRM Records</small>
  ${rows}
  ${anyUnpushed ? `
    <div class="text-end mt-2">
      <button onclick="pushToZoho('${email.id}')" class="btn btn-sm btn-primary">
        Push Selected to Zoho CRM →
      </button>
    </div>` : ''}
</div>`;
}

function crmPushedRow(type, name) {
  return `<div class="crm-record"><span class="pushed-tag">✓ Pushed</span>
    <div class="crm-record-info"><strong>${type}:</strong> ${name}</div></div>`;
}

function crmCheckboxRow(emailId, type, label, primary, secondary) {
  return `<div class="crm-record">
    <input type="checkbox" class="form-check-input mt-0" id="chk-${type}-${emailId}"
      data-email="${emailId}" data-type="${type}">
    <div class="crm-record-info">
      <strong>${label}:</strong> ${primary}<br>
      <span class="text-muted">${secondary}</span>
    </div>
  </div>`;
}

// ── Zoho CRM Push ─────────────────────────────────────────────
async function pushToZoho(emailId) {
  const email = allEmails.find(e => e.id === emailId);
  if (!email?.analysis) return;

  const z = email.analysis.zoho_records;
  const pushed = { ...email.pushed };
  const errors = [];

  // Helper: call Zoho and return success boolean
  async function insertRecord(entity, data) {
    try {
      const result = await ZOHO.CRM.API.insertRecord({ Entity: entity, APIData: data });
      if (result?.data?.[0]?.code === 'SUCCESS') return true;
      errors.push(`${entity}: ${result?.data?.[0]?.message || 'unknown error'}`);
      return false;
    } catch (e) {
      errors.push(`${entity}: ${e.message}`);
      return false;
    }
  }

  // Contact
  const contactChk = document.getElementById(`chk-contact-${emailId}`);
  if (contactChk?.checked && z.contact?.create && !email.pushed.contact) {
    const d = z.contact.data;
    const ok = await insertRecord('Contacts', {
      First_Name:   d.First_Name  || '',
      Last_Name:    d.Last_Name   || 'Unknown',
      Email:        d.Email       || '',
      Phone:        d.Phone       || '',
      Title:        d.Title       || '',
      Account_Name: d.Account_Name|| ''
    });
    if (ok) pushed.contact = true;
  }

  // Account
  const accountChk = document.getElementById(`chk-account-${emailId}`);
  if (accountChk?.checked && z.account?.create && !email.pushed.account) {
    const d = z.account.data;
    const ok = await insertRecord('Accounts', {
      Account_Name: d.Account_Name || 'Unknown Account',
      Industry:     d.Industry     || '',
      Website:      d.Website      || '',
      Phone:        d.Phone        || ''
    });
    if (ok) pushed.account = true;
  }

  // Deal (Zoho API uses "Deals" entity name for Opportunities)
  const dealChk = document.getElementById(`chk-deal-${emailId}`);
  if (dealChk?.checked && z.deal?.create && !email.pushed.deal) {
    const d = z.deal.data;
    const ok = await insertRecord('Deals', {
      Deal_Name:    d.Deal_Name   || 'New Opportunity',
      Amount:       d.Amount      || null,
      Stage:        d.Stage       || 'Qualification',
      Closing_Date: d.Closing_Date|| '',
      Account_Name: d.Account_Name|| ''
    });
    if (ok) pushed.deal = true;
  }

  // Persist push state to backend
  try {
    await fetch(`${BACKEND_URL}/api/emails/${emailId}`, {
      method: 'PATCH',
      headers: HEADERS,
      body: JSON.stringify({ pushed })
    });
  } catch (e) {
    console.warn('Could not save push state:', e.message);
  }

  // Update local state and re-render
  const idx = allEmails.findIndex(e => e.id === emailId);
  if (idx !== -1) allEmails[idx].pushed = pushed;
  renderEmails();
  updateStats();

  if (errors.length) {
    showStatus('Some records failed: ' + errors.join(' | '), 'warning');
  } else if (Object.values(pushed).some(Boolean)) {
    showStatus('Records pushed to Zoho CRM!', 'success');
  }
}

// ── UI Helpers ────────────────────────────────────────────────
function showStatus(msg, type) {
  const el = document.getElementById('statusMsg');
  el.className = `alert alert-${type}`;
  el.textContent = msg;
  el.classList.remove('d-none');
  setTimeout(() => el.classList.add('d-none'), 6000);
}

function showLoading(show) {
  document.getElementById('loadingOverlay').classList.toggle('show', show);
}

// Simple HTML escape — prevents XSS from email content rendered in the widget
function esc(str) {
  if (str == null) return '';
  return String(str)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}
