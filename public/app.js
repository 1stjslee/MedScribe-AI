const nameInput = document.getElementById('name');
const userIdInput = document.getElementById('userId');
const checkUserBtn = document.getElementById('checkUser');
const userStatus = document.getElementById('userStatus');

const startBtn = document.getElementById('startBtn');
const stopBtn = document.getElementById('stopBtn');
const status = document.getElementById('status');
const transcriptEl = document.getElementById('transcript');
const saveBtn = document.getElementById('saveBtn');
const uploadClientBtn = document.getElementById('uploadClientBtn');
const catsEl = document.getElementById('cats');
const signInBtn = document.getElementById('signInBtn');
const signOutBtn = document.getElementById('signOutBtn');
const accountNameEl = document.getElementById('accountName');

let recognition;
let finalTranscript = '';
let msalInstance = null;
let activeAccount = null;

// Initialize MSAL if available
try {
  if (window.msal && window.msalConfig) {
    msalInstance = new msal.PublicClientApplication(window.msalConfig);
    const accounts = msalInstance.getAllAccounts();
    if (accounts && accounts.length > 0) {
      activeAccount = accounts[0];
      accountNameEl.textContent = activeAccount.username || activeAccount.name || '';
      signOutBtn.disabled = false;
      signInBtn.disabled = true;
      uploadClientBtn.disabled = false;
    }
  } else {
    const msg = !window.msal ? 'MSAL library not loaded.' : 'MSAL configuration not loaded.';
    console.warn(msg);
    status.textContent = msg + ' Please check public/msal-config.js and the MSAL script include.';
    signInBtn.disabled = true;
    uploadClientBtn.disabled = true;
  }
} catch (e) {
  console.warn('MSAL initialization error', e);
  status.textContent = 'MSAL initialization error: ' + (e.message || e);
  signInBtn.disabled = true;
}

function supportsSpeech() {
  return !!(window.SpeechRecognition || window.webkitSpeechRecognition);
}

checkUserBtn.onclick = async () => {
  const id = userIdInput.value.trim();
  const name = nameInput.value.trim();
  if (!id || !name) { userStatus.textContent = 'Enter name and user ID'; return; }
  const res = await fetch(`/api/users/${encodeURIComponent(id)}`);
  if (res.ok) {
    const u = await res.json();
    userStatus.textContent = `Found user: ${u.name}`;
  } else {
    const ok = confirm('User not found — create new account?');
    if (!ok) return;
    const create = await fetch('/api/users', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ id, name }) });
    if (create.ok) { const u = await create.json(); userStatus.textContent = `Created user: ${u.name}`; } else { userStatus.textContent = 'Create failed'; }
  }
};

if (!supportsSpeech()) {
  status.textContent = 'Speech Recognition not supported in this browser. Use Chrome or Edge.';
  startBtn.disabled = true;
}

startBtn.onclick = () => {
  finalTranscript = '';
  transcriptEl.textContent = '';
  catsEl.innerHTML = '';
  startRecognition();
};
stopBtn.onclick = () => stopRecognition();

function startRecognition() {
  const SR = window.SpeechRecognition || window.webkitSpeechRecognition;
  recognition = new SR();
  recognition.continuous = true;
  recognition.interimResults = true;
  recognition.lang = 'en-US';

  recognition.onstart = () => { status.textContent = 'Listening...'; startBtn.disabled = true; stopBtn.disabled = false; };
  recognition.onerror = (e) => { console.error(e); status.textContent = 'Error: ' + e.error; };
  recognition.onend = () => { status.textContent = 'Stopped'; startBtn.disabled = false; stopBtn.disabled = true; saveBtn.disabled = finalTranscript.trim() === ''; };

  recognition.onresult = (event) => {
    let interim = '';
    for (let i = event.resultIndex; i < event.results.length; ++i) {
      const r = event.results[i];
      if (r.isFinal) finalTranscript += r[0].transcript + ' ';
      else interim += r[0].transcript;
    }
    transcriptEl.textContent = finalTranscript + '\n' + interim;
  };
  recognition.start();
}

function stopRecognition() {
  if (recognition) recognition.stop();
}

saveBtn.onclick = async () => {
  const payload = { userId: userIdInput.value.trim(), name: nameInput.value.trim(), transcript: finalTranscript || transcriptEl.textContent };
  const res = await fetch('/api/transcript', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(payload) });
  if (!res.ok) { alert('Save failed'); return; }
  const json = await res.json();
  displayCategories(json.categorized);
  alert('Saved to server. Upload status: ' + (json.upload && json.upload.ok ? 'ok' : JSON.stringify(json.upload)));
};

signInBtn.onclick = async () => {
  if (!msalInstance) {
    const msg = 'MSAL is not available. Confirm msal-browser script is loaded and public/msal-config.js defines window.msalConfig.';
    alert(msg);
    console.warn(msg);
    return;
  }
  try {
    const resp = await msalInstance.loginPopup(window.msalLoginRequest || msalLoginRequest);
    activeAccount = resp.account;
    accountNameEl.textContent = activeAccount.username || activeAccount.name || '';
    signOutBtn.disabled = false;
    signInBtn.disabled = true;
    uploadClientBtn.disabled = false;
  } catch (e) {
    console.error('MSAL loginPopup error', e);
    alert('Sign-in failed: ' + (e.errorMessage || e.message || e));
  }
};

signOutBtn.onclick = async () => {
  if (!msalInstance || !activeAccount) return;
  try {
    await msalInstance.logoutPopup({ account: activeAccount });
  } catch (e) { console.warn(e); }
  activeAccount = null;
  accountNameEl.textContent = '';
  signOutBtn.disabled = true;
  signInBtn.disabled = false;
  uploadClientBtn.disabled = true;
};

async function acquireToken() {
  if (!msalInstance || !activeAccount) throw new Error('not-signed-in');
  const silentRequest = { account: activeAccount, scopes: msalLoginRequest.scopes };
  try {
    const resp = await msalInstance.acquireTokenSilent(silentRequest);
    return resp.accessToken;
  } catch (e) {
    const resp = await msalInstance.acquireTokenPopup(msalLoginRequest);
    return resp.accessToken;
  }
}

async function uploadToSharePointClient(filename, contentStr) {
  if (!window.graphSiteId) throw new Error('graphSiteId not configured in msal-config.js');
  const token = await acquireToken();
  const folder = window.graphFolderPath || 'Mediscribe';
  const uploadUrl = `https://graph.microsoft.com/v1.0/sites/${window.graphSiteId}/drive/root:/${folder}/${filename}:/content`;
  const res = await fetch(uploadUrl, { method: 'PUT', headers: { Authorization: `Bearer ${token}`, 'Content-Type': 'text/plain' }, body: contentStr });
  if (!res.ok) throw new Error('Upload failed: ' + await res.text());
  return await res.json();
}

uploadClientBtn.onclick = async () => {
  try {
    const content = `Timestamp: ${new Date().toISOString()}\nUser: ${nameInput.value} (${userIdInput.value})\n\n${finalTranscript || transcriptEl.textContent}`;
    const filename = `transcript-client-${Date.now()}.txt`;
    const r = await uploadToSharePointClient(filename, content);
    alert('Upload OK: ' + (r.id || JSON.stringify(r)));
  } catch (e) {
    console.error(e);
    alert('Upload failed: ' + e.message);
  }
};

function displayCategories(obj) {
  catsEl.innerHTML = '';
  for (const k of Object.keys(obj)) {
    const items = obj[k];
    const div = document.createElement('div');
    div.innerHTML = `<strong>${k}:</strong> ${items.length ? items.join(', ') : '<em>none</em>'}`;
    catsEl.appendChild(div);
  }
}

// Enable save button when transcript exists
setInterval(() => {
  saveBtn.disabled = (transcriptEl.textContent.trim() === '');
  if (uploadClientBtn) uploadClientBtn.disabled = (transcriptEl.textContent.trim() === '' || !activeAccount);
}, 1000);
