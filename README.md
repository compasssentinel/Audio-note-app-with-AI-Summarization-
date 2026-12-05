# Audio Notes — personal audio note app with AI summarization

Record a meeting or voice note on your phone, tablet or laptop, then get a
speaker-attributed transcript, an editable summary and action plan, and a
Word (.docx) report.

## How it works

1. **Record** in the app (or import an audio file from any recorder app).
   Recording keeps the screen awake and saves a recovery copy every ~15 s.
2. **Transcribe**: the audio is uploaded to AssemblyAI with speaker labels on.
3. **Name the speakers**: each voice ("Speaker A", "B" …) is shown with a sample
   quote; type the person's name.
4. **Summarize**: the transcript goes to Claude (Opus 5.5 by default), which
   returns a summary, key points, decisions, action items (owner, due date,
   priority, timestamp basis), open questions and per-speaker highlights.
5. **Review and export**: edit anything, then download Word, share it
   (phones/tablets), or copy it as text.

Everything is stored on the device (IndexedDB). Nothing is stored on a server.

## What you need

| Item | Where | Notes |
|---|---|---|
| AssemblyAI API key | assemblyai.com → dashboard | Pay-as-you-go; check current per-hour pricing. |
| Claude API key | platform.claude.com → API keys | Separate from a Claude.ai subscription; usage billed per token. |
| HTTPS hosting | see below | Browsers allow the microphone only on HTTPS (or localhost). |

Enter both keys under **Settings** in the app. They are saved only in that
browser on that device; enter them once on each device you use.

## Put it on your devices (pick one)

**A. Netlify Drop (no account setup beyond sign-in, ~2 minutes)**
1. Go to app.netlify.com/drop and drag the `dist` folder onto the page.
2. Open the https link it gives you on each device.
3. Phone/tablet: *Share → Add to Home Screen* (iPhone/iPad Safari) or
   *⋮ → Install app* (Android Chrome). Laptop: the install icon in the address bar.

**B. GitHub Pages (this repository)**: the built site is in `docs/`. In the repository go to
*Settings → Pages → Build and deployment*: Source **Deploy from a branch**, Branch **main**, folder **/docs**, Save.
The site appears at `https://<your-username>.github.io/<repository-name>/` within a few minutes.
After changing `src/` or `static/`, run `npm run build` (it refreshes `docs/`) and commit.

**C. Run locally (laptop only)**: `node server.mjs`, then open http://localhost:8080.

## If transcription upload fails in the browser

The app calls AssemblyAI directly from the browser. If a browser blocks that,
run `server.mjs` somewhere (any Node 18+ host), set Settings → Service address
to `/aai`, and optionally set `ASSEMBLYAI_API_KEY` on the server so the key is
not stored on your devices.

## Developing

```
npm install
npm run build      # writes dist/ and refreshes docs/ (the GitHub Pages copy)
npm start          # serves dist/ with the /aai relay on :8080
```

Source: `src/` (app.js UI, recorder.js, transcribe.js, summarize.js,
docx-export.js, store.js), `static/` (HTML/CSS, manifest, service worker, icons).

## Known limits of this prototype

- **Phone screen lock**: recording relies on the browser. The app keeps the
  screen awake, but if the phone locks or you switch apps, iPhone Safari in
  particular may pause recording. For long meetings, keep the app open, or
  record with the phone's built-in voice recorder and use *Import audio file*.
- **Speaker accuracy** drops with crosstalk, distant voices or similar voices.
  An external or conference microphone helps most.
- **Keys on the device**: acceptable for a single user; a shared or commercial
  version needs a server that holds the keys and a sign-in.
- **Recording consent**: the app asks you to confirm consent before each
  recording; the legal obligation stays with you.
- Not yet tested against the live AssemblyAI and Claude services from this
  build environment (no keys here); the full flow was tested with simulated
  responses in a headless browser.
