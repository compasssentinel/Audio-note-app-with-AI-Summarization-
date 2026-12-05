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

/* ---------- routing ---------- */
function go(view, id) {
  location.hash = id ? `${view}-${id}` : view;
}

async function route() {
  const h = location.hash.slice(1);
  if (recorder && recorder.state !== 'idle' && h !== 'record') return;
  if (h === 'settings') return renderSettings();
  if (h === 'record') return renderRecord();
  if (h.startsWith('m-')) {
    const m = await meetings.get(h.slice(2));
    if (m) return renderMeeting(m);
  }
  return renderHome();
}
window.addEventListener('hashchange', route);

/* ---------- home ---------- */
async function renderHome() {
  current = null;
  const list = await meetings.all();

  // Compute quick stats
  const total = list.length;
  const summarized = list.filter((m) => !!m.draft).length;
  const p1Count = list.reduce((n, m) => n + (m.draft?.action_items?.filter((a) => a.priority === 'P1').length || 0), 0);

  app.innerHTML = `
    <header class="bar">
      <div class="bar-brand"><span class="brand-dot"></span><h1>The Scribe</h1></div>
      <a class="icon-btn" href="#settings" aria-label="Settings" style="color:var(--ink-muted);font-size:13px;font-weight:600;">Settings</a>
    </header>

    ${keysReady() ? '' : `<div class="notice">Add your AssemblyAI and Claude API keys in <a href="#settings" style="color:var(--accent)">Settings</a> before transcribing and summarizing.</div>`}

    <section class="hero">
      <button class="rec-big" id="new-rec" aria-label="Start a new recording"><span class="dot"></span></button>
      <div>
        <h2>New recording</h2>
        <p>Record any meeting or voice note on this device.</p>
        <label class="link-btn" style="font-size:13px;">Or import an audio file<input type="file" id="import" accept="audio/*,video/mp4,video/webm" hidden></label>
      </div>
    </section>

    ${total > 0 ? `
    <div class="stats-strip">
      <div class="stat-card"><div class="stat-num">${total}</div><div class="stat-lbl">Total</div></div>
      <div class="stat-card"><div class="stat-num">${summarized}</div><div class="stat-lbl">Summarized</div></div>
      <div class="stat-card" style="border-left:3px solid var(--p1)"><div class="stat-num" style="color:var(--p1)">${p1Count}</div><div class="stat-lbl">P1 Open</div></div>
    </div>` : ''}

    <h3 class="section-h">Recordings</h3>
    <ul class="list">${
      list.length
        ? list.map((m) => {
            const aiCount = m.draft?.action_items?.length || 0;
            const p1s = m.draft?.action_items?.filter((a) => a.priority === 'P1').length || 0;
            return `<li><a href="#m-${esc(m.id)}">
              <strong>${esc(m.draft?.title || m.title || 'Untitled')}</strong>
              <span>${esc(fmtDate(m.createdAt))} · ${esc(fmtTime((m.duration || 0) * 1000))}${aiCount ? ` · ${aiCount} action item${aiCount > 1 ? 's' : ''}${p1s ? ` <span style="color:var(--p1);font-weight:700">(${p1s} P1)</span>` : ''}` : ''}</span>
              <em class="tag ${m.draft ? 'ok' : m.transcript ? 'mid' : ''}">${m.draft ? 'Summarized' : m.transcript ? 'Transcribed' : m.partial ? 'Recovered' : 'Audio'}</em>
            </a></li>`;
          }).join('')
        : '<li class="empty">No recordings yet. Everything stays on this device.</li>'
    }</ul>`;

  $('#new-rec').onclick = () => go('record');
  $('#import').onchange = async (e) => {
    const f = e.target.files[0];
    if (!f) return;
    const duration = await probeDuration(f);
    const m = { id: uid(), createdAt: f.lastModified || Date.now(), title: f.name.replace(/\.[^.]+$/, ''), audio: f, mime: f.type, duration };
    await meetings.put(m);
    go('m', m.id);
  };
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
function renderRecord() {
  if (recorder && recorder.state !== 'idle') return;
  if (!Recorder.supported()) {
    app.innerHTML = `
      <header class="bar"><a class="back" href="#">Back</a></header>
      <div class="notice">This browser cannot record audio. Use Chrome, Edge, Safari, or Firefox — or import an audio file from the home screen.</div>`;
    return;
  }
  app.innerHTML = `
    <header class="bar"><a class="back" href="#" id="back">Back</a><h1>New recording</h1><span></span></header>
    <div class="recorder">
      <input class="title-in" id="title" placeholder="Meeting title (optional)" maxlength="120">
      <div class="clock" id="clock">0:00</div>
      <canvas id="meter" height="80" aria-hidden="true"></canvas>
      <label class="consent"><input type="checkbox" id="consent"> Everyone being recorded knows and agrees to it.</label>
      <div class="controls">
        <button class="btn ghost" id="pause" disabled>Pause</button>
        <button class="rec-big" id="toggle" aria-label="Start recording"><span class="dot"></span></button>
        <button class="btn ghost" id="stop" disabled>Stop</button>
      </div>
      <p class="hint" id="hint">Place the device in the center of the room. Keep this screen open while recording.</p>
    </div>`;

  const canvas = $('#meter');
  const levels = [];
  const draw = () => {
    const w = (canvas.width = canvas.clientWidth * devicePixelRatio);
    const h = (canvas.height = 80 * devicePixelRatio);
    const g = canvas.getContext('2d');
    g.clearRect(0, 0, w, h);
    g.fillStyle = getComputedStyle(document.documentElement).getPropertyValue('--rec').trim() || '#F85149';
    const bw = 4 * devicePixelRatio, gap = 3 * devicePixelRatio;
    const n = Math.floor(w / (bw + gap));
    const show = levels.slice(-n);
    show.forEach((l, i) => {
      const bh = Math.max(2 * devicePixelRatio, l * h);
      g.fillRect(w - (show.length - i) * (bw + gap), (h - bh) / 2, bw, bh);
    });
  };

  let lastPush = 0;
  const draftId = uid();
  const createdAt = Date.now();
  recorder = new Recorder({
    onLevel: (l) => {
      const now = performance.now();
      if (now - lastPush > 70) {
        levels.push(l);
        if (levels.length > 400) levels.shift();
        lastPush = now;
        draw();
      }
      $('#clock') && ($('#clock').textContent = fmtTime(recorder.time() * 1000));
    },
    onCheckpoint: (blob, t) =>
      meetings
        .put({ id: draftId, createdAt, title: $('#title')?.value || '', audio: blob, mime: blob.type, duration: t, partial: true })
        .catch(() => {}),
  });

  $('#toggle').onclick = async () => {
    if (recorder.state === 'idle') {
      if (!$('#consent').checked) return toast('Confirm that everyone agrees to be recorded.', 'err');
      try {
        await recorder.start();
      } catch (e) {
        recorder = null;
        return toast(
          e.name === 'NotAllowedError'
            ? 'Microphone permission was denied. Allow it in your browser settings.'
            : `Could not start the microphone: ${e.message}`,
          'err',
        );
      }
      $('#toggle').classList.add('on');
      $('#toggle').setAttribute('aria-label', 'Recording');
      $('#pause').disabled = $('#stop').disabled = false;
      $('#consent').disabled = true;
      $('#back').classList.add('disabled');
    } else if (recorder.state === 'paused') {
      $('#pause').click();
    }
  };

  $('#pause').onclick = () => {
    if (recorder.state === 'recording') {
      recorder.pause();
      $('#pause').textContent = 'Resume';
      $('#toggle').classList.replace('on', 'paused');
    } else if (recorder.state === 'paused') {
      recorder.resume();
      $('#pause').textContent = 'Pause';
      $('#toggle').classList.replace('paused', 'on');
    }
  };

  $('#stop').onclick = async () => {
    $('#stop').disabled = $('#pause').disabled = true;
    const { blob, mime, duration } = await recorder.stop();
    recorder = null;
    const m = { id: draftId, createdAt, title: $('#title').value.trim(), audio: blob, mime, duration };
    await meetings.put(m);
    go('m', m.id);
  };

  $('#back').onclick = (e) => {
    if (recorder && recorder.state !== 'idle') {
      e.preventDefault();
      toast('Stop the recording first.');
    } else {
      recorder = null;
    }
  };
}

window.addEventListener('beforeunload', (e) => {
  if (recorder && recorder.state !== 'idle') e.preventDefault();
});

/* ---------- meeting ---------- */
let saveT;
function saveSoon() {
  clearTimeout(saveT);
  saveT = setTimeout(() => current && meetings.put(current), 400);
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
  delete m.partial;
  const url = m.audio ? URL.createObjectURL(m.audio) : '';
  const hasT = !!m.transcript;
  const d = m.draft;
  app.innerHTML = `
    <header class="bar">
      <a class="back" href="#">Back</a>
      <h1 class="sr">Recording</h1>
      <button class="icon-btn danger" id="del">Delete</button>
    </header>
    <section class="meta">
      <input class="title-in big" id="mtitle" value="${esc(m.title)}" placeholder="Untitled meeting" maxlength="120">
      <p>${esc(fmtDate(m.createdAt))} · ${esc(fmtTime((m.duration || 0) * 1000))}</p>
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
    <datalist id="names">${settings.yourName ? `<option value="${esc(settings.yourName)}">` : ''}</datalist>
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
      return go('');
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
  app.innerHTML = `
    <header class="bar"><a class="back" href="#">Back</a><h1>Settings</h1><span></span></header>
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
    go('');
  };
}

/* ---------- boot ---------- */
if ('serviceWorker' in navigator && location.protocol !== 'file:')
  navigator.serviceWorker.register('sw.js').catch(() => {});
navigator.storage?.persist?.().catch(() => {});
route();
