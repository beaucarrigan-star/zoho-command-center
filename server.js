'use strict';

require('dotenv').config();
const express = require('express');
const cors = require('cors');
const cron = require('node-cron');
const fs = require('fs');
const path = require('path');
const { ImapFlow } = require('imapflow');
const { simpleParser } = require('mailparser');
const Anthropic = require('@anthropic-ai/sdk');
const nodemailer = require('nodemailer');
const { v4: uuidv4 } = require('uuid');

const app = express();
app.use(cors());
app.use(express.json());
app.use(express.static(path.join(__dirname)));

const anthropic = new Anthropic({ apiKey: process.env.ANTHROPIC_API_KEY });

// --- Storage ---
const DATA_DIR = path.join(__dirname, 'data');
const EMAILS_FILE = path.join(DATA_DIR, 'emails.json');

if (!fs.existsSync(DATA_DIR)) fs.mkdirSync(DATA_DIR, { recursive: true });
if (!fs.existsSync(EMAILS_FILE)) fs.writeFileSync(EMAILS_FILE, '[]');

function readEmails() {
  try { return JSON.parse(fs.readFileSync(EMAILS_FILE, 'utf8')); }
  catch { return []; }
}

function writeEmails(emails) {
  fs.writeFileSync(EMAILS_FILE, JSON.stringify(emails, null, 2));
}

// --- Auth ---
function requireApiKey(req, res, next) {
  const key = process.env.API_KEY;
  if (key && req.headers['x-api-key'] !== key) {
    return res.status(401).json({ error: 'Unauthorized' });
  }
  next();
}

// --- Claude Analysis (Karpathy: tight loop, show reasoning, structured output) ---

// System prompt is stable across all emails → cache it to save ~90% on repeated analysis costs.
const SYSTEM_PROMPT = `You are an expert email triage assistant for a B2B sales professional using Zoho CRM.
Analyze incoming emails and return structured JSON so the user can act fast.
Extract real data: actual names, companies, phone numbers, deal amounts from the email body.
Be specific and actionable. Return only valid JSON — no markdown fences, no extra text.`;

async function analyzeEmail(email) {
  const prompt = `Analyze this email and return ONLY a JSON object with this exact structure:

{
  "summary": "2-3 sentence plain-English summary of what this email is about and what action the sender expects",
  "priority": "HIGH" | "MEDIUM" | "LOW",
  "sentiment": "POSITIVE" | "NEUTRAL" | "NEGATIVE" | "URGENT",
  "action_items": [
    {
      "description": "specific verb-first action (e.g. 'Reply with pricing proposal by Friday')",
      "due": "today" | "this week" | "this month" | null,
      "type": "reply" | "call" | "meeting" | "task" | "follow-up" | "review"
    }
  ],
  "zoho_records": {
    "contact": {
      "create": true | false,
      "reason": "one sentence why",
      "data": { "First_Name": "", "Last_Name": "", "Email": "", "Phone": "", "Title": "", "Account_Name": "" }
    },
    "account": {
      "create": true | false,
      "reason": "one sentence why",
      "data": { "Account_Name": "", "Industry": "", "Website": "", "Phone": "" }
    },
    "deal": {
      "create": true | false,
      "reason": "one sentence why",
      "data": { "Deal_Name": "", "Amount": null, "Stage": "Qualification" | "Needs Analysis" | "Value Proposition" | "Proposal/Price Quote" | "Negotiation/Review", "Closing_Date": "", "Account_Name": "" }
    }
  },
  "tags": ["string"]
}

EMAIL:
From: ${email.from}
Subject: ${email.subject}
Date: ${email.date}

${email.body.slice(0, 4000)}`;

  // Adaptive thinking: Claude decides how much reasoning to spend per email.
  // Prompt caching on the stable system prompt saves cost across many emails.
  const response = await anthropic.messages.create({
    model: 'claude-opus-4-7',
    max_tokens: 2048,
    thinking: { type: 'adaptive' },
    system: [
      {
        type: 'text',
        text: SYSTEM_PROMPT,
        cache_control: { type: 'ephemeral' }
      }
    ],
    messages: [{ role: 'user', content: prompt }]
  });

  // Skip thinking blocks, find the text output
  let text = '';
  for (const block of response.content) {
    if (block.type === 'text') { text = block.text; break; }
  }

  const match = text.match(/\{[\s\S]*\}/);
  if (!match) throw new Error('Model returned no JSON');
  return JSON.parse(match[0]);
}

// --- Email Fetching ---
async function fetchNewEmails() {
  const existing = readEmails();
  const seenIds = new Set(existing.map(e => e.messageId).filter(Boolean));
  const newEmails = [];

  const client = new ImapFlow({
    host: process.env.IMAP_HOST || 'imap.gmail.com',
    port: parseInt(process.env.IMAP_PORT || '993'),
    secure: true,
    auth: { user: process.env.IMAP_USER, pass: process.env.IMAP_PASS },
    logger: false
  });

  await client.connect();
  const lock = await client.getMailboxLock('INBOX');

  try {
    const since = new Date();
    since.setDate(since.getDate() - 1);

    for await (const message of client.fetch({ since }, { source: true })) {
      const parsed = await simpleParser(message.source);
      const msgId = parsed.messageId || String(message.uid);

      if (seenIds.has(msgId)) continue;

      const emailData = {
        id: uuidv4(),
        messageId: msgId,
        from: parsed.from?.text || 'Unknown',
        subject: parsed.subject || '(no subject)',
        date: parsed.date?.toISOString() || new Date().toISOString(),
        body: parsed.text || parsed.html?.replace(/<[^>]+>/g, ' ') || '',
        fetchedAt: new Date().toISOString(),
        analysis: null,
        analysisError: null,
        pushed: { contact: false, account: false, deal: false }
      };

      try {
        emailData.analysis = await analyzeEmail(emailData);
        console.log(`Analyzed: "${emailData.subject}" → ${emailData.analysis.priority}`);
      } catch (err) {
        emailData.analysisError = err.message;
        console.error(`Analysis failed for "${emailData.subject}":`, err.message);
      }

      newEmails.push(emailData);
      seenIds.add(msgId);
    }
  } finally {
    lock.release();
  }

  await client.logout();

  if (newEmails.length > 0) {
    writeEmails([...newEmails, ...existing]);
  }

  console.log(`Fetch complete: ${newEmails.length} new emails`);
  return newEmails;
}

// --- Daily Summary Email ---
function buildSummaryHtml(emails) {
  const high = emails.filter(e => e.analysis?.priority === 'HIGH');
  const allActions = emails.flatMap(e =>
    (e.analysis?.action_items || []).map(a => ({
      ...a, from: e.from, subject: e.subject
    }))
  );

  const badgeStyle = {
    HIGH: 'background:#dc3545;color:white',
    MEDIUM: 'background:#fd7e14;color:white',
    LOW: 'background:#198754;color:white'
  };

  return `<!DOCTYPE html><html><head><style>
    body{font-family:-apple-system,sans-serif;max-width:680px;margin:0 auto;padding:24px;color:#1a1a2e}
    h1{font-size:22px;border-bottom:3px solid #e94560;padding-bottom:12px}
    h2{font-size:15px;font-weight:600;margin:20px 0 10px;border-left:4px solid #0d6efd;padding-left:10px}
    .stats{display:flex;gap:12px;margin:16px 0}
    .stat{flex:1;background:#f8f9fa;border-radius:8px;padding:12px;text-align:center}
    .stat-n{font-size:28px;font-weight:700}
    .stat-l{font-size:12px;color:#6c757d;margin-top:2px}
    .action{background:#f8f9fa;border-left:3px solid #0d6efd;padding:8px 12px;margin:5px 0;border-radius:0 5px 5px 0;font-size:13px}
    .action .meta{color:#6c757d;font-size:12px;margin-top:3px}
    .card{border:1px solid #dee2e6;border-radius:8px;padding:14px;margin:8px 0}
    .badge{display:inline-block;padding:2px 8px;border-radius:10px;font-size:11px;font-weight:600}
  </style></head><body>
  <h1>Email Triage Summary</h1>
  <p style="color:#6c757d;margin-top:4px">${new Date().toLocaleDateString('en-US',{weekday:'long',year:'numeric',month:'long',day:'numeric'})}</p>

  <div class="stats">
    <div class="stat"><div class="stat-n">${emails.length}</div><div class="stat-l">Emails</div></div>
    <div class="stat"><div class="stat-n" style="color:#dc3545">${high.length}</div><div class="stat-l">High Priority</div></div>
    <div class="stat"><div class="stat-n" style="color:#0d6efd">${allActions.length}</div><div class="stat-l">Action Items</div></div>
  </div>

  <h2>All Action Items</h2>
  ${allActions.length ? allActions.map(a =>
    `<div class="action"><strong>${a.description}</strong><div class="meta">${a.from} · Due: ${a.due || 'open'} · ${a.type}</div></div>`
  ).join('') : '<p style="color:#6c757d;font-size:13px">None.</p>'}

  <h2>All Emails</h2>
  ${emails.map(e => {
    const p = e.analysis?.priority || 'LOW';
    return `<div class="card" style="border-left:4px solid ${p==='HIGH'?'#dc3545':p==='MEDIUM'?'#fd7e14':'#198754'}">
      <div style="display:flex;justify-content:space-between;align-items:flex-start;margin-bottom:6px">
        <div><strong style="font-size:14px">${e.subject}</strong><br><span style="color:#6c757d;font-size:12px">${e.from}</span></div>
        <span class="badge" style="${badgeStyle[p]||badgeStyle.LOW}">${p}</span>
      </div>
      <p style="font-size:13px;color:#444;margin:0">${e.analysis?.summary || 'Analysis unavailable.'}</p>
    </div>`;
  }).join('')}
  </body></html>`;
}

async function sendDailySummary() {
  const all = readEmails();

  const yesterday = new Date();
  yesterday.setDate(yesterday.getDate() - 1);
  yesterday.setHours(0, 0, 0, 0);

  const todayMidnight = new Date();
  todayMidnight.setHours(0, 0, 0, 0);

  const emails = all.filter(e => {
    const d = new Date(e.date);
    return d >= yesterday && d < todayMidnight;
  });

  if (!emails.length) {
    console.log('No emails yesterday — skipping summary');
    return 0;
  }

  const transporter = nodemailer.createTransport({
    host: process.env.SMTP_HOST || 'smtp.gmail.com',
    port: parseInt(process.env.SMTP_PORT || '587'),
    secure: false,
    auth: { user: process.env.SMTP_USER, pass: process.env.SMTP_PASS }
  });

  await transporter.sendMail({
    from: process.env.SMTP_USER,
    to: process.env.SUMMARY_RECIPIENT || process.env.SMTP_USER,
    subject: `Email Triage Summary — ${new Date().toLocaleDateString()}`,
    html: buildSummaryHtml(emails)
  });

  console.log(`Daily summary sent: ${emails.length} emails`);
  return emails.length;
}

// --- Scheduling ---
cron.schedule('0 8 * * *', async () => {
  try { await sendDailySummary(); }
  catch (e) { console.error('Summary error:', e.message); }
});

cron.schedule('0 * * * *', async () => {
  if (!process.env.IMAP_USER) return;
  try { await fetchNewEmails(); }
  catch (e) { console.error('Fetch error:', e.message); }
});

// --- API Routes ---
app.get('/api/health', (req, res) =>
  res.json({ ok: true, time: new Date().toISOString(), emailCount: readEmails().length })
);

app.get('/api/emails', requireApiKey, (req, res) => {
  const emails = readEmails();
  const limit = Math.min(parseInt(req.query.limit || '100'), 500);
  res.json({ total: emails.length, emails: emails.slice(0, limit) });
});

// Must be defined before /:id to avoid 'fetch' matching as an id
app.post('/api/emails/fetch', requireApiKey, async (req, res) => {
  if (!process.env.IMAP_USER) {
    return res.status(400).json({ error: 'IMAP not configured — set IMAP_USER and IMAP_PASS in .env' });
  }
  try {
    const newEmails = await fetchNewEmails();
    res.json({ fetched: newEmails.length });
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

app.get('/api/emails/:id', requireApiKey, (req, res) => {
  const email = readEmails().find(e => e.id === req.params.id);
  if (!email) return res.status(404).json({ error: 'Not found' });
  res.json(email);
});

app.patch('/api/emails/:id', requireApiKey, (req, res) => {
  const emails = readEmails();
  const idx = emails.findIndex(e => e.id === req.params.id);
  if (idx === -1) return res.status(404).json({ error: 'Not found' });
  if (req.body.pushed) {
    emails[idx].pushed = { ...emails[idx].pushed, ...req.body.pushed };
  }
  writeEmails(emails);
  res.json(emails[idx]);
});

app.post('/api/summary/send', requireApiKey, async (req, res) => {
  try {
    const count = await sendDailySummary();
    res.json({ ok: true, emailsIncluded: count });
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

const PORT = process.env.PORT || 3001;
app.listen(PORT, () =>
  console.log(`Email Triage Agent running on http://localhost:${PORT}`)
);
