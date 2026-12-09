import { meetings, loadSettings, saveSettings } from './store.js';
import { Recorder } from './recorder.js';
import { transcribe } from './transcribe.js';
import { summarize, friendlyApiError, fmtTime, transcriptText } from './summarize.js';
import { buildDocx, fileName } from './docx-export.js';

const $ = (s, el = document) => el.querySelector(s);
const app = $('#app');
const esc = (v) => String(v ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[c]);
const uid = () => (crypto.randomUUID ? crypto.randomUUID() : String(Date.now()) + Math.random().toString(16).slice(2));
let settings = loadSettings();
let current = null;
let recorder = null;
let busy = null;

function toast(msg, kind = '') {
  const t = $('#toast');
  t.textContent = msg;
  t.className = `toast show ${kind}`;
  clearTimeout(toast.h);
  toast.h = setTimeout(() => (t.className = 'toast'), kind === 'err' ? 7000 : 3000);
}

const fmtDate = (ts) =>
  new Date(ts).toLocaleString(undefined, {
    month: 'short', day: 'numeric', year: 'numeric',
    hour: 'numeric', minute: '2-digit',
  });

const keysReady = () =>
  !!(settings.anthropicKey && (settings.assemblyKey || settings.assemblyBase.startsWith('/')));

/* Priority helpers — P1–P4 */
const PRIORITY_ORDER = { P1: 0, P2: 1, P3: 2, P4: 3 };
const PRIORITY_CLASS = { P1: 'priority-1', P2: 'priority-2', P3: 'priority-3', P4: 'priority-4' };
const PRIORITY_BADGE = { P1: 'p1', P2: 'p2', P3: 'p3', P4: 'p4' };
const PRIORITY_LABEL = {
  P1: 'P1 · Critical',
  P2: 'P2 · Urgent',
  P3: 'P3 · Important',
  P4: 'P4 · Track',
};

function priorityBadge(p) {
  const cls = PRIORITY_BADGE[p] || 'p4';
  return `<span class="p-badge ${cls}">${esc(p)}</span>`;
}

/* ---------- shell / routing ---------- */
const TYPES = { group: 'Group Meeting', '1on1': '1:1', solo: 'Solo Debrief / Dictation' };
const TYPE_SHORT = { group: 'Group', '1on1': '1:1', solo: 'Solo' };
const typeOf = (m) => (TYPES[m.meetingType] ? m.meetingType : 'group');
let searchQ = '';
let lastId = null;

function go(view, id) {
  location.hash = id ? `${view}-${id}` : view;
}

function sessionMatches(m, q) {
  if (!q) return true;
  const hay = [
    m.title,
    m.draft?.title,
    m.attendees,
    m.context,
    m.draft?.summary,
    fmtDate(m.createdAt),
    new Date(m.createdAt).toISOString().slice(0, 10),
    m.transcript?.utterances?.map((u) => u.text).join(' '),
  ]
    .filter(Boolean)
    .join(' ')
    .toLowerCase();
  return q.toLowerCase().split(/\s+/).every((t) => hay.includes(t));
}

async function renderSidebar() {
  const el = $('#sessions');
  if (!el) return;
  const list = (await meetings.all()).filter((m) => sessionMatches(m, searchQ));
  el.innerHTML = list.length
    ? list
        .map((m) => {
          const n = m.draft?.action_items?.length || 0;
          return `<a class="session-item ${current?.id === m.id ? 'active' : ''}" href="#m-${esc(m.id)}">
            <div class="session-date">${esc(fmtDate(m.createdAt))}</div>
            <div class="session-title">${esc(m.draft?.title || m.title || 'Untitled')}</div>
            <div class="session-meta"><span class="session-tag tag-${typeOf(m)}">${esc(TYPE_SHORT[typeOf(m)])}</span>${n ? `<span class="session-actions-count">${n} action${n > 1 ? 's' : ''}</span>` : ''}</div>
          </a>`;
        })
        .join('')
    : `<div class="empty-state">${searchQ ? 'No matching sessions.' : 'No sessions yet.<br>Record your first meeting.'}</div>`;
}

function chrome(tab) {
  document.querySelectorAll('.tab-btn').forEach((a) => a.classList.toggle('active', a.dataset.tab === tab));
  const ok = keysReady();
  $('#apiDot').className = `status-dot ${ok ? 'ok' : 'warn'}`;
  $('#apiText').textContent = ok ? 'API Keys Configured' : 'Configure API Keys';
  renderSidebar();
}

async function route() {
  const h = location.hash.slice(1) || 'record';
  if (recorder && recorder.state !== 'idle' && h !== 'record') {
    toast('Stop the recording first.');
    location.hash = 'record';
    return;
  }
  if (h === 'settings') return renderSettings();
  if (h === 'history') return renderHistory();
  if (h === 'results') {
    const m = lastId ? await meetings.get(lastId) : (await meetings.all())[0];
    return m ? renderMeeting(m) : renderResultsEmpty();
  }
  if (h.startsWith('m-')) {
    const m = await meetings.get(h.slice(2));
    if (m) return renderMeeting(m);
    return renderHistory();
  }
  return renderRecord();
}
window.addEventListener('hashchange', route);

function renderResultsEmpty() {
  current = null;
  chrome('results');
  app.innerHTML = `<div class="empty-results"><div class="er-icon">📋</div>
    <p>No results yet.<br>Record or upload a session to generate a summary and action plan.</p></div>`;
}

/* ---------- history ---------- */
async function renderHistory() {
  current = null;
  chrome('history');
  const all = await meetings.all();
  const list = all.filter((m) => sessionMatches(m, searchQ));
  const total = all.length;
  const summarized = all.filter((m) => !!m.draft).length;
  const p1Count = all.reduce((n, m) => n + (m.draft?.action_items?.filter((a) => a.priority === 'P1').length || 0), 0);

  app.innerHTML = `
    <div class="section-header"><div class="section-title">Session History</div>
      <div class="section-sub">Every session is stored on this device only.</div></div>
    ${total ? `<div class="stats-strip">
      <div class="stat-card"><div class="stat-num">${total}</div><div class="stat-lbl">Total</div></div>
      <div class="stat-card"><div class="stat-num">${summarized}</div><div class="stat-lbl">Summarized</div></div>
      <div class="stat-card" style="border-left:3px solid var(--p1)"><div class="stat-num" style="color:var(--p1)">${p1Count}</div><div class="stat-lbl">P1 Open</div></div>
    </div>` : ''}
    <div class="history-grid">${
      list.length
        ? list
            .map((m) => {
              const items = m.draft?.action_items || [];
              const p1s = items.filter((a) => a.priority === 'P1').length;
              const summary = m.draft?.summary ? m.draft.summary.slice(0, 220) + (m.draft.summary.length > 220 ? '…' : '') : '';
              return `<a class="history-card" href="#m-${esc(m.id)}">
                <div class="history-card-header">
                  <div class="history-title">${esc(m.draft?.title || m.title || 'Untitled')}</div>
                  <div class="history-date">${esc(fmtDate(m.createdAt))}</div>
                </div>
                ${summary ? `<div class="history-summary">${esc(summary)}</div>` : ''}
                <div class="history-meta">
                  <span class="session-tag tag-${typeOf(m)}">${esc(TYPE_SHORT[typeOf(m)])}</span>
                  <span>${esc(fmtTime((m.duration || 0) * 1000))}</span>
                  ${items.length ? `<span>${items.length} action item${items.length > 1 ? 's' : ''}</span>` : ''}
                  ${p1s ? `<span class="p-badge p1">${p1s} P1</span>` : ''}
                  <em class="tag ${m.draft ? 'ok' : m.transcript ? 'mid' : ''}">${m.draft ? 'Summarized' : m.transcript ? 'Transcribed' : m.partial ? 'Recovered' : 'Audio'}</em>
                </div>
              </a>`;
            })
            .join('')
        : `<div class="empty-state">${searchQ ? 'No matching sessions.' : 'No sessions yet. Everything stays on this device.'}</div>`
    }</div>`;
}

function probeDuration(blob) {
  return new Promise((res) => {
    const a = new Audio();
    a.preload = 'metadata';
    a.onloadedmetadata = () => res(isFinite(a.duration) ? a.duration : 0);
    a.onerror = () => res(0);
    a.src = URL.createObjectURL(blob);
  });
}

/* ---------- record ---------- */
const SR = window.SpeechRecognition || window.webkitSpeechRecognition;
function renderRecord() {
  current = null;
  chrome('record');
  if (recorder && recorder.state !== 'idle') return;
  const supported = Recorder.supported();
  const defType = settings.defaultMeetingType || 'group';

  app.innerHTML = `
    <div class="section-header">
      <div class="section-title">New Session</div>
      <div class="section-sub">Configure your meeting, then record or upload audio.</div>
    </div>
    ${keysReady() ? '' : `<div class="notice">Add your AssemblyAI and Claude API keys in <a href="#settings" style="color:var(--accent)">Settings</a> before transcribing and summarizing.</div>`}

    <div class="meeting-setup"><div class="setup-grid">
      <div class="form-group"><label class="form-label" for="f-title">Meeting Title</label>
        <input class="form-input" id="f-title" placeholder="e.g. Weekly Ops Review" maxlength="120"></div>
      <div class="form-group"><label class="form-label" for="f-type">Meeting Type</label>
        <select class="form-select" id="f-type">${Object.entries(TYPES)
          .map(([v, l]) => `<option value="${v}" ${v === defType ? 'selected' : ''}>${l}</option>`)
          .join('')}</select></div>
      <div class="form-group full"><label class="form-label" for="f-attendees">Attendees (comma-separated)</label>
        <input class="form-input" id="f-attendees" placeholder="e.g. John Smith, Sarah Lee, Marcus Jones"></div>
      <div class="form-group full"><label class="form-label" for="f-context">Context / Agenda (optional)</label>
        <textarea class="form-textarea" id="f-context" placeholder="Brief context helps the AI produce more accurate summaries and action items…"></textarea></div>
    </div></div>

    <div class="recorder-zone" id="zone">
      ${
        supported
          ? `<button class="mic-btn idle" id="mic" aria-label="Start recording">🎙️</button>`
          : `<div class="notice" style="text-align:left">This browser cannot record audio. Use Chrome, Edge, Safari, or Firefox, or upload an audio file below.</div>`
      }
      <div class="rec-timer" id="clock">00:00</div>
      <div class="rec-status" id="status">Press the mic to begin recording</div>
      <canvas id="meter" height="40" aria-hidden="true"></canvas>
      <label class="consent" id="consent-wrap" ${defType === 'solo' ? 'hidden' : ''}><input type="checkbox" id="consent"> Everyone being recorded knows and agrees to it.</label>
      ${SR ? `<label class="consent"><input type="checkbox" id="live-on" ${settings.liveTranscript ? 'checked' : ''}> Show live transcript preview <small>(uses your browser's speech service)</small></label>` : ''}
      <div class="rec-controls"><button class="btn btn-danger" id="stop" disabled>⏹ Stop &amp; Process</button></div>
    </div>

    <div class="live-transcript" id="live" hidden>
      <div class="lt-header"><span>🔴 Live Transcript Preview</span><button class="btn small ghost" id="lt-clear" type="button">Clear</button></div>
      <div class="lt-body" id="lt-body">Listening…</div>
      <div class="lt-note">Preview only and less accurate than the final transcript, which is produced after you press Stop &amp; Process.</div>
    </div>

    <label class="upload-zone" id="drop">
      <span>📂</span>
      <p>Or upload an existing audio file (MP3, M4A, WAV, WEBM)</p>
      <input type="file" id="import" accept="audio/*,video/mp4,video/webm" hidden>
    </label>`;

  const formMeta = () => ({
    title: $('#f-title')?.value.trim() || '',
    meetingType: $('#f-type')?.value || 'group',
    attendees: $('#f-attendees')?.value.trim() || '',
    context: $('#f-context')?.value.trim() || '',
  });

  $('#f-type').onchange = (e) => ($('#consent-wrap').hidden = e.target.value === 'solo');

  /* import / drop */
  const importFile = async (f) => {
    if (!f) return;
    const meta = formMeta();
    const duration = await probeDuration(f);
    const m = {
      id: uid(),
      createdAt: f.lastModified || Date.now(),
      ...meta,
      title: meta.title || f.name.replace(/\.[^.]+$/, ''),
      audio: f,
      mime: f.type,
      duration,
      autoTx: true,
    };
    await meetings.put(m);
    go('m', m.id);
  };
  $('#import').onchange = (e) => importFile(e.target.files[0]);
  const drop = $('#drop');
  drop.ondragover = (e) => {
    e.preventDefault();
    drop.classList.add('over');
  };
  drop.ondragleave = () => drop.classList.remove('over');
  drop.ondrop = (e) => {
    e.preventDefault();
    drop.classList.remove('over');
    importFile(e.dataTransfer.files[0]);
  };

  /* waveform */
  const canvas = $('#meter');
  const levels = [];
  const draw = () => {
    if (!canvas.isConnected) return;
    const w = (canvas.width = canvas.clientWidth * devicePixelRatio);
    const h = (canvas.height = 40 * devicePixelRatio);
    const g = canvas.getContext('2d');
    g.clearRect(0, 0, w, h);
    const live = recorder && recorder.state === 'recording';
    g.fillStyle = live ? '#F85149' : '#4A9EFF';
    const bw = 3 * devicePixelRatio, gap = 3 * devicePixelRatio;
    const n = Math.floor(w / (bw + gap));
    const show = levels.slice(-n);
    for (let i = 0; i < n; i++) {
      const l = show[i - (n - show.length)] ?? 0;
      const bh = Math.max(2 * devicePixelRatio, l * h);
      g.globalAlpha = l > 0 ? 1 : 0.4;
      g.fillRect(i * (bw + gap), (h - bh) / 2, bw, bh);
    }
    g.globalAlpha = 1;
  };
  draw();

  if (!supported) return;

  /* live transcript preview (browser speech recognition; optional) */
  let rec = null, wantLive = false, liveDead = false;
  const liveFinal = [];
  const ltBody = $('#lt-body');
  const paintLive = (interim = '') => {
    ltBody.innerHTML =
      liveFinal.map((l) => `<p><span class="ts">${esc(l.t)}</span> ${esc(l.text)}</p>`).join('') +
        (interim ? `<p class="interim">${esc(interim)}</p>` : '') || 'Listening…';
    ltBody.scrollTop = ltBody.scrollHeight;
  };
  const startLive = () => {
    if (!SR || !$('#live-on')?.checked || liveDead) return;
    $('#live').hidden = false;
    paintLive();
    wantLive = true;
    rec = new SR();
    rec.continuous = true;
    rec.interimResults = true;
    rec.lang = !settings.language || settings.language === 'auto' ? navigator.language || 'en-US' : settings.language === 'en' ? 'en-US' : settings.language;
    rec.onresult = (e) => {
      let interim = '';
      for (let i = e.resultIndex; i < e.results.length; i++) {
        const r = e.results[i];
        if (r.isFinal) {
          const text = r[0].transcript.trim();
          if (text && recorder) liveFinal.push({ t: fmtTime(recorder.time() * 1000), text });
        } else interim += r[0].transcript;
      }
      paintLive(interim);
    };
    rec.onerror = (e) => {
      if (['not-allowed', 'service-not-allowed', 'audio-capture', 'language-not-supported'].includes(e.error)) {
        liveDead = true;
        wantLive = false;
        ltBody.innerHTML += '<p class="interim">Live preview is unavailable on this device. Recording continues normally.</p>';
      }
    };
    rec.onend = () => {
      if (wantLive && recorder && recorder.state === 'recording') {
        try { rec.start(); } catch { /* already started */ }
      }
    };
    try { rec.start(); } catch { liveDead = true; }
  };
  const stopLive = () => {
    wantLive = false;
    try { rec?.stop(); } catch { /* not running */ }
    rec = null;
  };
  $('#live-on') && ($('#live-on').onchange = (e) => {
    settings.liveTranscript = e.target.checked;
    saveSettings(settings);
  });
  $('#lt-clear').onclick = () => {
    liveFinal.length = 0;
    paintLive();
  };

  let lastPush = 0;
  const draftId = uid();
  const createdAt = Date.now();
  const zone = $('#zone');
  const mic = $('#mic');
  const status = $('#status');
  const live = '<span class="live">● Recording</span> — press the mic to pause';

  recorder = new Recorder({
    onLevel: (l) => {
      const now = performance.now();
      if (now - lastPush > 70) {
        levels.push(l);
        if (levels.length > 400) levels.shift();
        lastPush = now;
        draw();
      }
      const c = $('#clock');
      if (c && recorder) c.textContent = fmtTime(recorder.time() * 1000);
    },
    onCheckpoint: (blob, t) =>
      meetings
        .put({ id: draftId, createdAt, ...formMeta(), audio: blob, mime: blob.type, duration: t, partial: true })
        .catch(() => {}),
  });

  mic.onclick = async () => {
    if (recorder.state === 'idle') {
      if ($('#f-type').value !== 'solo' && !$('#consent').checked) return toast('Confirm that everyone agrees to be recorded.', 'err');
      try {
        await recorder.start();
      } catch (e) {
        return toast(
          e.name === 'NotAllowedError'
            ? 'Microphone permission was denied. Allow it in your browser settings.'
            : `Could not start the microphone: ${e.message}`,
          'err',
        );
      }
      mic.classList.replace('idle', 'recording');
      zone.classList.add('recording');
      mic.setAttribute('aria-label', 'Pause recording');
      $('#stop').disabled = false;
      $('#consent').disabled = true;
      $('#f-type').disabled = true;
      if ($('#live-on')) $('#live-on').disabled = true;
      status.innerHTML = live;
      startLive();
    } else if (recorder.state === 'recording') {
      recorder.pause();
      mic.classList.replace('recording', 'paused');
      zone.classList.remove('recording');
      mic.setAttribute('aria-label', 'Resume recording');
      status.textContent = 'Paused — press the mic to resume';
      stopLive();
    } else if (recorder.state === 'paused') {
      recorder.resume();
      mic.classList.replace('paused', 'recording');
      zone.classList.add('recording');
      mic.setAttribute('aria-label', 'Pause recording');
      status.innerHTML = live;
      startLive();
    }
  };

  $('#stop').onclick = async () => {
    $('#stop').disabled = true;
    mic.disabled = true;
    status.textContent = 'Saving…';
    stopLive();
    const meta = formMeta();
    const { blob, mime, duration } = await recorder.stop();
    recorder = null;
    const m = { id: draftId, createdAt, ...meta, audio: blob, mime, duration, autoTx: true };
    await meetings.put(m);
    go('m', m.id);
  };
}

window.addEventListener('beforeunload', (e) => {
  if (recorder && recorder.state !== 'idle') e.preventDefault();
});

/* ---------- meeting ---------- */
let saveT;
function saveSoon() {
  clearTimeout(saveT);
  saveT = setTimeout(() => current && meetings.put(current).then(renderSidebar), 400);
}

function speakers(m) {
  const map = new Map();
  for (const u of m.transcript.utterances) {
    const s = map.get(u.speaker) || { id: u.speaker, count: 0, words: 0, sample: '' };
    s.count++;
    s.words += u.text.split(/\s+/).length;
    if (!s.sample || (s.sample.length < 40 && u.text.length > s.sample.length)) s.sample = u.text.slice(0, 160);
    map.set(u.speaker, s);
  }
  return [...map.values()];
}

function renderMeeting(m) {
  current = m;
  lastId = m.id;
  chrome('results');
  delete m.partial;
  const url = m.audio ? URL.createObjectURL(m.audio) : '';
  const hasT = !!m.transcript;
  const d = m.draft;
  app.innerHTML = `
    <div class="section-header" style="display:flex;justify-content:space-between;align-items:flex-start;gap:12px">
      <div><div class="section-title">Results</div><div class="section-sub">Transcript, summary, and prioritized action plan.</div></div>
      <button class="icon-btn danger" id="del">Delete</button>
    </div>
    <section class="meta">
      <input class="title-in big" id="mtitle" value="${esc(m.title)}" placeholder="Untitled meeting" maxlength="120">
      <p>${esc(fmtDate(m.createdAt))} · ${esc(fmtTime((m.duration || 0) * 1000))} · <span class="session-tag tag-${typeOf(m)}">${esc(TYPE_SHORT[typeOf(m)])}</span>${m.attendees ? ` · ${esc(m.attendees)}` : ''}</p>
      ${url ? `<audio controls preload="metadata" src="${url}"></audio>` : ''}
    </section>

    <section class="step ${hasT ? 'done' : 'active'}">
      <h2><span class="n">1</span> Transcribe</h2>
      ${
        hasT
          ? `<p class="muted">${m.transcript.utterances.length} passages · ${speakers(m).length} speaker(s).
              <button class="link-btn" id="retx">Transcribe again</button></p>`
          : `<div class="row">
              <label>Speakers expected?
                <select id="nspk">
                  <option value="0">Detect automatically</option>
                  ${[1,2,3,4,5,6,7,8,9,10].map((n) => `<option>${n}</option>`).join('')}
                </select>
              </label>
            </div>
            <button class="btn primary" id="tx">Transcribe recording</button>`
      }
      <div class="progress" id="txp" hidden><div class="bar-fill"></div><span></span></div>
    </section>

    ${hasT ? speakerStep(m) : ''}
    ${hasT ? summaryStep(m) : ''}
    ${d ? draftStep(m) : ''}
    ${
      hasT
        ? `<details class="transcript">
            <summary>Full transcript</summary>
            <div>${m.transcript.utterances
              .map(
                (u) =>
                  `<p><span class="ts">${esc(fmtTime(u.start))}</span> <b>${esc(m.speakerNames?.[u.speaker] || `Speaker ${u.speaker}`)}</b> ${esc(u.text)}</p>`,
              )
              .join('')}</div>
          </details>`
        : ''
    }`;
  bindMeeting(m);
}

function speakerStep(m) {
  m.speakerNames ||= {};
  return `<section class="step ${m.draft ? 'done' : 'active'}">
    <h2><span class="n">2</span> Name the speakers</h2>
    <p class="muted" style="font-size:14px">Label each voice so the action plan attributes items to real names.</p>
    <div class="speakers">${speakers(m)
      .map(
        (s) => `<div class="spk">
          <label for="spk-${esc(s.id)}">Speaker ${esc(s.id)} <small>${s.count} turns · ${s.words} words</small></label>
          <input id="spk-${esc(s.id)}" data-spk="${esc(s.id)}" value="${esc(m.speakerNames[s.id] || '')}" placeholder="Name" list="names">
          <q>${esc(s.sample)}</q>
        </div>`,
      )
      .join('')}</div>
    <datalist id="names">${[...new Set([settings.yourName, ...String(m.attendees || '').split(',').map((x) => x.trim())].filter(Boolean))].map((n) => `<option value="${esc(n)}">`).join('')}</datalist>
    <label class="block">Meeting context (optional)
      <textarea id="ctx" rows="2" placeholder="e.g. Weekly ops review, Corpus Christi market">${esc(m.context || '')}</textarea>
    </label>
  </section>`;
}

function summaryStep(m) {
  return `<section class="step ${m.draft ? 'done' : 'active'}">
    <h2><span class="n">3</span> Summary and action plan</h2>
    <button class="btn primary" id="sum">${m.draft ? 'Regenerate summary' : 'Generate summary'}</button>
    ${m.draft ? '<span class="muted small"> Regenerating replaces your edits below.</span>' : ''}
    <div class="progress" id="sump" hidden><div class="bar-fill indet"></div><span>Analyzing meeting…</span></div>
  </section>`;
}

const lines = (arr) => (arr || []).join('\n');

function draftStep(m) {
  const d = m.draft;
  const sorted = [...(d.action_items || [])].sort(
    (a, b) => (PRIORITY_ORDER[a.priority] ?? 9) - (PRIORITY_ORDER[b.priority] ?? 9),
  );
  // Update d.action_items to match sorted order
  d.action_items = sorted;

  return `<section class="step active draft">
    <h2><span class="n">4</span> Review and export</h2>
    <p class="muted" style="font-size:14px">Review the draft before exporting. All fields are editable.</p>
    <label class="block">Title<input data-f="title" value="${esc(d.title)}"></label>
    <label class="block">Summary<textarea data-f="summary" rows="6">${esc(d.summary)}</textarea></label>
    <label class="block">Key points <small>(one per line)</small><textarea data-f="key_points" data-lines rows="5">${esc(lines(d.key_points))}</textarea></label>
    <label class="block">Decisions <small>(one per line — "decision — who")</small>
      <textarea data-f="decisions" data-pairs rows="4">${esc((d.decisions || []).map((x) => `${x.decision} — ${x.made_by}`).join('\n'))}</textarea>
    </label>
    <h3 class="sub">Action items</h3>
    <div class="actions" id="actions">${(d.action_items || []).map(actionRow).join('')}</div>
    <button class="btn ghost small" id="add-ai">+ Add action item</button>
    <label class="block">Open questions <small>(one per line)</small><textarea data-f="open_questions" data-lines rows="3">${esc(lines(d.open_questions))}</textarea></label>
    <div class="export">
      <button class="btn primary" id="docx">Download Word (.docx)</button>
      <button class="btn ghost" id="share" hidden>Share…</button>
      <button class="btn ghost" id="copy">Copy as text</button>
    </div>
  </section>`;
}

function actionRow(a, i) {
  const names = [...new Set([...Object.values(current?.speakerNames || {}).filter(Boolean), a.owner, 'Unassigned'])];
  const pClass = PRIORITY_CLASS[a.priority] || '';
  return `<div class="ai ${pClass}" data-i="${i}">
    <textarea data-a="task" rows="2" aria-label="Action">${esc(a.task)}</textarea>
    <div class="ai-row">
      <input data-a="owner" value="${esc(a.owner)}" list="owners-${i}" aria-label="Owner">
      <datalist id="owners-${i}">${names.map((n) => `<option value="${esc(n)}">`).join('')}</datalist>
      <input data-a="due" value="${esc(a.due)}" aria-label="Due">
      <select data-a="priority" aria-label="Priority">
        ${['P1', 'P2', 'P3', 'P4'].map(
          (p) => `<option value="${p}" ${p === a.priority ? 'selected' : ''}>${PRIORITY_LABEL[p] || p}</option>`,
        ).join('')}
      </select>
      <button class="icon-btn danger" data-rm="${i}" aria-label="Remove action item" style="font-size:12px">Remove</button>
    </div>
    ${a.source ? `<small class="muted">${esc(a.source)}</small>` : ''}
  </div>`;
}

function bindMeeting(m) {
  $('#mtitle').oninput = (e) => {
    m.title = e.target.value;
    saveSoon();
  };

  $('#del').onclick = async () => {
    const b = $('#del');
    if (b.dataset.confirm) {
      await meetings.remove(m.id);
      toast('Recording deleted.');
      lastId = null;
      return go('history');
    }
    b.dataset.confirm = '1';
    b.textContent = 'Tap again to delete';
    setTimeout(() => {
      if (b.isConnected) {
        delete b.dataset.confirm;
        b.textContent = 'Delete';
      }
    }, 4000);
  };

  const startTx = async () => {
    if (!settings.assemblyKey && !settings.assemblyBase.startsWith('/'))
      return toast('Add your AssemblyAI key in Settings first.', 'err');
    if (busy) return;
    const p = $('#txp');
    p.hidden = false;
    $('#tx') && ($('#tx').disabled = true);
    busy = new AbortController();
    try {
      const t = await transcribe(settings, m.audio, {
        speakersExpected: Number($('#nspk')?.value || 0),
        signal: busy.signal,
        onStatus: (label, f) => {
          p.querySelector('span').textContent = f == null ? label : `${label} ${Math.round(f * 100)}%`;
          p.querySelector('.bar-fill').classList.toggle('indet', f == null);
          if (f != null) p.querySelector('.bar-fill').style.width = `${f * 100}%`;
        },
      });
      m.transcript = t;
      if (t.duration && !m.duration) m.duration = t.duration;
      m.speakerNames = {};
      delete m.draft;
      await meetings.put(m);
      renderMeeting(m);
      toast('Transcript ready. Name the speakers next.');
    } catch (e) {
      toast(e.message, 'err');
      p.hidden = true;
      $('#tx') && ($('#tx').disabled = false);
    } finally {
      busy = null;
    }
  };

  $('#tx') && ($('#tx').onclick = startTx);
  if (m.autoTx) {
    delete m.autoTx;
    meetings.put(m).catch(() => {});
    if (!m.transcript) startTx();
  }
  $('#retx') &&
    ($('#retx').onclick = () => {
      delete m.transcript;
      delete m.draft;
      renderMeeting(m);
    });

  app.querySelectorAll('[data-spk]').forEach((inp) => {
    inp.oninput = () => {
      m.speakerNames[inp.dataset.spk] = inp.value.trim();
      saveSoon();
    };
  });

  $('#ctx') &&
    ($('#ctx').oninput = (e) => {
      m.context = e.target.value;
      saveSoon();
    });

  $('#sum') &&
    ($('#sum').onclick = async () => {
      if (busy) return;
      if (!settings.anthropicKey) return toast('Add your Claude API key in Settings first.', 'err');
      $('#sum').disabled = true;
      $('#sump').hidden = false;
      busy = new AbortController();
      try {
        m.draft = await summarize(settings, m, { signal: busy.signal });
        if (!m.title) m.title = m.draft.title;
        await meetings.put(m);
        renderMeeting(m);
        $('.draft')?.scrollIntoView({ behavior: 'smooth' });
      } catch (e) {
        toast(friendlyApiError(e), 'err');
        $('#sum').disabled = false;
        $('#sump').hidden = true;
      } finally {
        busy = null;
      }
    });

  if (!m.draft) return;
  const d = m.draft;

  app.querySelectorAll('[data-f]').forEach((el) => {
    el.oninput = () => {
      const f = el.dataset.f;
      if ('lines' in el.dataset) d[f] = el.value.split('\n').map((s) => s.trim()).filter(Boolean);
      else if ('pairs' in el.dataset)
        d[f] = el.value
          .split('\n')
          .map((s) => s.trim())
          .filter(Boolean)
          .map((s) => {
            const [decision, made_by = 'Group'] = s.split(/\s+[—-]\s+(?=[^—-]*$)/);
            return { decision, made_by };
          });
      else d[f] = el.value;
      saveSoon();
    };
  });

  const bindActions = () => {
    app.querySelectorAll('.ai').forEach((row) => {
      const i = Number(row.dataset.i);
      row.querySelectorAll('[data-a]').forEach((el) => {
        el.oninput = el.onchange = () => {
          d.action_items[i][el.dataset.a] = el.value;
          // Update priority border class on change
          if (el.dataset.a === 'priority') {
            row.className = `ai ${PRIORITY_CLASS[el.value] || ''}`;
          }
          saveSoon();
        };
      });
      row.querySelector('[data-rm]').onclick = () => {
        d.action_items.splice(i, 1);
        $('#actions').innerHTML = d.action_items.map(actionRow).join('');
        bindActions();
        saveSoon();
      };
    });
  };
  bindActions();

  $('#add-ai').onclick = () => {
    d.action_items.push({ task: '', owner: 'Unassigned', due: 'Not stated', priority: 'P3', source: '' });
    $('#actions').innerHTML = d.action_items.map(actionRow).join('');
    bindActions();
    $('#actions .ai:last-child textarea').focus();
  };

  const makeFile = async () => {
    await meetings.put(m);
    const blob = await buildDocx(m);
    return new File([blob], fileName(m, 'docx'), {
      type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    });
  };

  $('#docx').onclick = async () => {
    try {
      const f = await makeFile();
      const a = document.createElement('a');
      a.href = URL.createObjectURL(f);
      a.download = f.name;
      document.body.appendChild(a);
      a.click();
      a.remove();
      setTimeout(() => URL.revokeObjectURL(a.href), 10000);
    } catch (e) {
      toast(`Could not create the document: ${e.message}`, 'err');
    }
  };

  if (navigator.canShare) {
    const probe = new File(['x'], 'x.docx', {
      type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    });
    if (navigator.canShare({ files: [probe] })) {
      $('#share').hidden = false;
      $('#share').onclick = async () => {
        try {
          const f = await makeFile();
          await navigator.share({ files: [f], title: d.title });
        } catch (e) {
          if (e.name !== 'AbortError') toast(`Sharing failed: ${e.message}`, 'err');
        }
      };
    }
  }

  $('#copy').onclick = async () => {
    try {
      await navigator.clipboard.writeText(plainText(m));
      toast('Copied.');
    } catch {
      toast('Copy was blocked by the browser.', 'err');
    }
  };
}

function plainText(m) {
  const d = m.draft;
  const out = [d.title, fmtDate(m.createdAt), '', 'SUMMARY', d.summary, ''];
  if (d.key_points?.length) out.push('KEY POINTS', ...d.key_points.map((x) => `• ${x}`), '');
  if (d.decisions?.length) out.push('DECISIONS', ...d.decisions.map((x) => `• ${x.decision} (${x.made_by})`), '');
  out.push('ACTION PLAN', ...(d.action_items || []).map((a, i) => `${i + 1}. [${a.priority}] ${a.task} — ${a.owner}; due: ${a.due}`), '');
  if (d.open_questions?.length) out.push('OPEN QUESTIONS', ...d.open_questions.map((x) => `• ${x}`), '');
  out.push('TRANSCRIPT', transcriptText(m.transcript.utterances, m.speakerNames || {}));
  return out.join('\n');
}

/* ---------- settings ---------- */
function renderSettings() {
  const s = settings;
  current = null;
  chrome('settings');
  app.innerHTML = `
    <div class="section-header"><div class="section-title">Settings</div><div class="section-sub">Keys are stored only on this device.</div></div>
    <form id="sf" class="settings" autocomplete="off">
      <fieldset><legend>Transcription — AssemblyAI</legend>
        <label class="block">API key
          <input type="password" name="assemblyKey" value="${esc(s.assemblyKey)}" placeholder="Leave blank if server.mjs holds the key">
        </label>
        <label class="block">Service address
          <input name="assemblyBase" value="${esc(s.assemblyBase)}">
          <small>Use <code>https://api.assemblyai.com</code>, or <code>/aai</code> when running through server.mjs.</small>
        </label>
        <label class="block">Language
          <select name="language">
            ${[['en','English'],['auto','Detect automatically'],['es','Spanish'],['fr','French'],['de','German'],['pt','Portuguese'],['it','Italian'],['nl','Dutch']]
              .map(([v,l]) => `<option value="${v}" ${s.language === v ? 'selected' : ''}>${l}</option>`)
              .join('')}
          </select>
        </label>
      </fieldset>
      <fieldset><legend>Summaries — Claude</legend>
        <label class="block">Claude API key
          <input type="password" name="anthropicKey" value="${esc(s.anthropicKey)}" placeholder="sk-ant-api03-…">
          <small>Obtain at <code>console.anthropic.com</code> — separate from your Claude.ai Pro subscription.</small>
        </label>
        <label class="block">Model
          <select name="model">
            ${[['claude-opus-5-5','Claude Opus 5.5 (best quality)'],['claude-sonnet-5-5','Claude Sonnet 5.5 (lower cost)']]
              .map(([v,l]) => `<option value="${v}" ${s.model === v ? 'selected' : ''}>${l}</option>`)
              .join('')}
          </select>
        </label>
      </fieldset>
      <fieldset><legend>Session defaults</legend>
        <label class="block">Default meeting type
          <select name="defaultMeetingType">
            ${Object.entries(TYPES).map(([v, l]) => `<option value="${v}" ${(s.defaultMeetingType || 'group') === v ? 'selected' : ''}>${l}</option>`).join('')}
          </select>
        </label>
      </fieldset>
      <fieldset><legend>Your profile</legend>
        <label class="block">Your name
          <input name="yourName" value="${esc(s.yourName)}">
          <small>Suggested when labeling speakers in a transcript.</small>
        </label>
      </fieldset>
      <p class="muted small" style="margin-top:20px">Keys are stored only in this browser on this device and are never shared with any third party. Audio is sent to AssemblyAI for transcription; transcript text is sent to Anthropic for summarization.</p>
      <button class="btn primary" style="margin-top:16px">Save settings</button>
    </form>`;

  $('#sf').onsubmit = (e) => {
    e.preventDefault();
    const f = new FormData(e.target);
    settings = { ...settings, ...Object.fromEntries([...f.entries()].map(([k, v]) => [k, String(v).trim()])) };
    saveSettings(settings);
    toast('Settings saved.');
    go('record');
  };
}

/* ---------- boot ---------- */
if ('serviceWorker' in navigator && location.protocol !== 'file:')
  navigator.serviceWorker.register('sw.js').catch(() => {});
navigator.storage?.persist?.().catch(() => {});
$('#search').oninput = (e) => {
  searchQ = e.target.value.trim();
  renderSidebar();
  if (location.hash === '#history') renderHistory();
};
$('#apiStatus').onclick = () => go('settings');
route();
