require('dotenv').config();
const express = require('express');
const bodyParser = require('body-parser');
const fs = require('fs');
const path = require('path');
const fetch = require('node-fetch');
const cors = require('cors');

const app = express();
app.use(cors());
app.use(bodyParser.json({ limit: '10mb' }));
app.use(express.static(path.join(__dirname, 'public')));

const DATA_DIR = path.join(__dirname, 'data');
if (!fs.existsSync(DATA_DIR)) fs.mkdirSync(DATA_DIR);
const USERS_FILE = path.join(DATA_DIR, 'users.json');
const TRANSCRIPTS_FILE = path.join(DATA_DIR, 'transcripts.json');

function readJson(file, fallback) {
  try {
    if (!fs.existsSync(file)) return fallback;
    return JSON.parse(fs.readFileSync(file, 'utf8') || 'null') || fallback;
  } catch (e) {
    return fallback;
  }
}

function writeJson(file, obj) {
  fs.writeFileSync(file, JSON.stringify(obj, null, 2));
}

// User endpoints
app.get('/api/users/:id', (req, res) => {
  const users = readJson(USERS_FILE, []);
  const u = users.find(x => x.id === req.params.id);
  if (!u) return res.status(404).json({ error: 'User not found' });
  res.json(u);
});

app.post('/api/users', (req, res) => {
  const { id, name } = req.body;
  if (!id || !name) return res.status(400).json({ error: 'id and name required' });
  const users = readJson(USERS_FILE, []);
  if (users.find(x => x.id === id)) return res.status(400).json({ error: 'User exists' });
  const u = { id, name, createdAt: new Date().toISOString() };
  users.push(u);
  writeJson(USERS_FILE, users);
  res.json(u);
});

// Simple categorization logic
function categorizeTranscript(text) {
  const keys = {
    'Family History': ["father", "mother", "sister", "brother", "family history", "grand"],
    'Allergies': ["allergy", "allergic", "hives", "anaphylaxis", "rash"],
    'Timeframe': ["today", "yesterday", "week", "month", "year", "since"],
    'Main complaints': ["pain", "ache", "cough", "fever", "headache", "nausea", "symptom"],
    'Other keynotes': ["note", "social", "smoker", "alcohol", "medication", "taking"]
  };
  const lower = text.toLowerCase();
  const result = {};
  for (const cat of Object.keys(keys)) {
    result[cat] = [];
    for (const kw of keys[cat]) {
      if (lower.includes(kw)) result[cat].push(kw);
    }
  }
  return result;
}

// Upload to SharePoint via Microsoft Graph using client credentials
async function uploadToSharePoint(filename, contentBuffer) {
  const tenant = process.env.TENANT_ID;
  const clientId = process.env.CLIENT_ID;
  const clientSecret = process.env.CLIENT_SECRET;
  const siteId = process.env.SHAREPOINT_SITE_ID; // e.g. {tenant}.sharepoint.com, but prefer siteId
  const folderPath = process.env.SHAREPOINT_FOLDER_PATH || 'Mediscribe';
  if (!tenant || !clientId || !clientSecret || !siteId) {
    console.warn('SharePoint credentials not fully configured; skipping upload');
    return { ok: false, reason: 'missing-credentials' };
  }

  // Get token
  const tokenRes = await fetch(`https://login.microsoftonline.com/${tenant}/oauth2/v2.0/token`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
    body: new URLSearchParams({
      client_id: clientId,
      client_secret: clientSecret,
      scope: 'https://graph.microsoft.com/.default',
      grant_type: 'client_credentials'
    })
  });
  if (!tokenRes.ok) {
    const t = await tokenRes.text();
    return { ok: false, reason: 'token-fail', details: t };
  }
  const tokenJson = await tokenRes.json();
  const token = tokenJson.access_token;

  // Build upload path: upload to drive root under folderPath
  const uploadUrl = `https://graph.microsoft.com/v1.0/sites/${siteId}/drive/root:/${folderPath}/${filename}:/content`;

  const upRes = await fetch(uploadUrl, {
    method: 'PUT',
    headers: { Authorization: `Bearer ${token}`, 'Content-Type': 'application/octet-stream' },
    body: contentBuffer
  });
  if (!upRes.ok) {
    const t = await upRes.text();
    return { ok: false, reason: 'upload-fail', details: t };
  }
  const upJson = await upRes.json();
  return { ok: true, details: upJson };
}

app.post('/api/transcript', async (req, res) => {
  const { userId, name, transcript } = req.body;
  if (!transcript) return res.status(400).json({ error: 'transcript required' });
  const ts = new Date().toISOString();
  const record = { id: `${Date.now()}`, userId: userId || null, name: name || null, transcript, categorized: categorizeTranscript(transcript), timestamp: ts };

  const transcripts = readJson(TRANSCRIPTS_FILE, []);
  transcripts.push(record);
  writeJson(TRANSCRIPTS_FILE, transcripts);

  // Save local pdf/text file
  const filename = `transcript-${record.id}.txt`;
  const contentBuffer = Buffer.from(`Timestamp: ${ts}\nUser: ${name || ''} (${userId || ''})\n\n${transcript}`, 'utf8');
  fs.writeFileSync(path.join(DATA_DIR, filename), contentBuffer);

  // Attempt upload
  try {
    const up = await uploadToSharePoint(filename, contentBuffer);
    record.upload = up;
  } catch (e) {
    record.upload = { ok: false, error: e.message };
  }
  // persist updated record
  writeJson(TRANSCRIPTS_FILE, transcripts);

  res.json(record);
});

const PORT = process.env.PORT || 3000;
app.listen(PORT, () => console.log(`Server listening on ${PORT}`));
