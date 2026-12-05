// AssemblyAI pre-recorded transcription with speaker labels (diarization).
// Docs: https://www.assemblyai.com/docs  (upload -> create transcript -> poll)

function base(settings) {
  return (settings.assemblyBase || 'https://api.assemblyai.com').replace(/\/+$/, '');
}

function authHeaders(settings) {
  // When the app is served through server.mjs with ASSEMBLYAI_API_KEY set, the
  // proxy adds the key and the browser may leave it blank.
  return settings.assemblyKey ? { authorization: settings.assemblyKey } : {};
}

async function apiError(res) {
  let detail = '';
  try {
    const j = await res.json();
    detail = j.error || JSON.stringify(j);
  } catch {
    detail = res.statusText;
  }
  return new Error(`Transcription service error ${res.status}: ${detail}`);
}

// Upload with progress (fetch has no upload progress events).
function upload(settings, blob, onProgress) {
  return new Promise((resolve, reject) => {
    const xhr = new XMLHttpRequest();
    xhr.open('POST', `${base(settings)}/v2/upload`);
    for (const [k, v] of Object.entries(authHeaders(settings))) xhr.setRequestHeader(k, v);
    xhr.setRequestHeader('content-type', 'application/octet-stream');
    xhr.upload.onprogress = (e) => e.lengthComputable && onProgress(e.loaded / e.total);
    xhr.onload = () => {
      if (xhr.status >= 200 && xhr.status < 300) {
        try {
          resolve(JSON.parse(xhr.responseText).upload_url);
        } catch (e) {
          reject(e);
        }
      } else {
        reject(new Error(`Upload failed (${xhr.status}): ${xhr.responseText || xhr.statusText}`));
      }
    };
    xhr.onerror = () =>
      reject(
        new Error(
          'Upload could not reach the transcription service. Check your connection; if this persists in this browser, run the app through server.mjs (see README).',
        ),
      );
    xhr.send(blob);
  });
}

const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

/**
 * Transcribe an audio blob. Returns { id, utterances:[{speaker,text,start,end}], text, duration }.
 * onStatus(label, fraction|null) reports progress.
 */
export async function transcribe(settings, blob, { speakersExpected, onStatus, signal } = {}) {
  onStatus?.('Uploading audio', 0);
  const audioUrl = await upload(settings, blob, (f) => onStatus?.('Uploading audio', f));

  const body = { audio_url: audioUrl, speaker_labels: true, punctuate: true, format_text: true };
  if (settings.language === 'auto') body.language_detection = true;
  else body.language_code = settings.language || 'en';
  if (speakersExpected > 0) body.speakers_expected = speakersExpected;

  onStatus?.('Starting transcription', null);
  const res = await fetch(`${base(settings)}/v2/transcript`, {
    method: 'POST',
    headers: { ...authHeaders(settings), 'content-type': 'application/json' },
    body: JSON.stringify(body),
    signal,
  });
  if (!res.ok) throw await apiError(res);
  const { id } = await res.json();

  const started = Date.now();
  for (;;) {
    await sleep(3000);
    if (signal?.aborted) throw new Error('Cancelled');
    const r = await fetch(`${base(settings)}/v2/transcript/${id}`, { headers: authHeaders(settings), signal });
    if (!r.ok) throw await apiError(r);
    const t = await r.json();
    if (t.status === 'completed') {
      const utterances = (t.utterances || []).map((u) => ({
        speaker: u.speaker,
        text: u.text,
        start: u.start,
        end: u.end,
      }));
      if (!utterances.length && t.text) utterances.push({ speaker: 'A', text: t.text, start: 0, end: 0 });
      return { id, utterances, text: t.text || '', duration: t.audio_duration || 0 };
    }
    if (t.status === 'error') throw new Error(`Transcription failed: ${t.error}`);
    const secs = Math.round((Date.now() - started) / 1000);
    onStatus?.(`Transcribing (${t.status}, ${secs}s)`, null);
  }
}
