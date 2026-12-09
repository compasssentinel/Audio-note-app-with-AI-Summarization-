import Anthropic from '@anthropic-ai/sdk';

export function fmtTime(ms) {
  const s = Math.floor(ms / 1000);
  const m = Math.floor(s / 60);
  const h = Math.floor(m / 60);
  if (h) return `${h}:${String(m % 60).padStart(2, '0')}:${String(s % 60).padStart(2, '0')}`;
  return `${m}:${String(s % 60).padStart(2, '0')}`;
}

export function transcriptText(utterances, names) {
  return utterances.map((u) => `[${fmtTime(u.start)}] ${names[u.speaker] || `Speaker ${u.speaker}`}: ${u.text}`).join('\n');
}

const SCHEMA = {
  type: 'object',
  required: ['title', 'summary', 'key_points', 'decisions', 'action_items', 'open_questions', 'speaker_highlights'],
  additionalProperties: false,
  properties: {
    title: { type: 'string', description: 'Concise meeting title (max 10 words)' },
    summary: { type: 'string', description: 'Executive summary: purpose, outcome, and key themes (3–6 sentences)' },
    key_points: { type: 'array', items: { type: 'string' }, description: 'Most important facts or updates discussed' },
    decisions: {
      type: 'array',
      items: {
        type: 'object',
        required: ['decision', 'made_by'],
        additionalProperties: false,
        properties: {
          decision: { type: 'string' },
          made_by: { type: 'string' },
        },
      },
    },
    action_items: {
      type: 'array',
      items: {
        type: 'object',
        required: ['owner', 'task', 'due', 'priority', 'source'],
        additionalProperties: false,
        properties: {
          owner: { type: 'string', description: 'Full name of person responsible' },
          task: { type: 'string', description: 'Clear, actionable description of what must be done' },
          due: { type: 'string', description: 'Deadline stated in meeting, e.g. "Friday" or "EOD Monday", else "Not stated"' },
          priority: {
            type: 'string',
            enum: ['P1', 'P2', 'P3', 'P4'],
            description: 'P1=Critical/Do Today, P2=Urgent/This Week, P3=Important/Soon, P4=Track/Backlog',
          },
          source: { type: 'string', description: 'Timestamp [mm:ss] and brief basis for the action item' },
        },
      },
    },
    open_questions: { type: 'array', items: { type: 'string' }, description: 'Unresolved questions or items needing follow-up' },
    speaker_highlights: {
      type: 'array',
      items: {
        type: 'object',
        required: ['speaker', 'points'],
        additionalProperties: false,
        properties: {
          speaker: { type: 'string' },
          points: { type: 'array', items: { type: 'string' } },
        },
      },
    },
  },
};

const SYSTEM = `You are a professional meeting intelligence assistant. Analyze meeting transcripts and extract structured intelligence with precision.

## Priority Classification Framework
Every action item must be assigned a priority using this framework:

**P1 — Critical / Do Today**
Immediate threats to operations, compliance, patient safety, revenue, or key relationships. Missed deadlines with serious consequences. Issues already past due.

**P2 — Urgent / This Week**
Time-sensitive items with near-term impact. Commitments made in the meeting with explicit short deadlines. Blockers to critical work.

**P3 — Important / Soon**
Important but not immediately urgent. Items that have consequences if not addressed within 2–4 weeks. Standard project deliverables.

**P4 — Track / Backlog**
Useful to do but no defined urgency. Nice-to-haves, long-range items, things to revisit in a future meeting.

## Instructions
- Assign priority based on operational urgency, not speaker enthusiasm
- Extract every committed action item with owner attribution
- Use real speaker names from the transcript where provided
- Source timestamps must reference the actual transcript timecode
- Err toward P1/P2 for healthcare, compliance, or patient-facing items
- If a deadline is explicitly stated, weight that heavily in priority assignment`;

export async function summarize(settings, meeting, { signal } = {}) {
  const client = new Anthropic({ apiKey: settings.anthropicKey, dangerouslyAllowBrowser: true });

  const names = meeting.speakerNames || {};
  const tx = transcriptText(meeting.transcript.utterances, names);
  const typeLabel = { group: 'Group meeting', '1on1': 'One-on-one meeting', solo: 'Solo debrief / dictation' }[meeting.meetingType];
  const ctx = [
    typeLabel && `Meeting type: ${typeLabel}`,
    meeting.attendees && `Attendees: ${meeting.attendees}`,
    meeting.context && `Meeting context: ${meeting.context}`,
  ]
    .filter(Boolean)
    .map((l) => `\n\n${l}`)
    .join('');

  const prompt = `Analyze this meeting transcript and extract structured intelligence.${ctx}\n\n--- TRANSCRIPT ---\n${tx}\n--- END TRANSCRIPT ---`;

  const msg = await client.messages.create(
    {
      model: settings.model || 'claude-opus-5-5',
      max_tokens: 16000,
      system: SYSTEM,
      messages: [{ role: 'user', content: prompt }],
      betas: ['server-side-fallback-2026-07-01'],
      output_config: {
        effort: 'high',
        format: { type: 'json_schema', schema: SCHEMA },
      },
    },
    { signal },
  );

  const raw = msg.content[0]?.text || msg.content[0]?.value || '';
  try {
    return JSON.parse(raw);
  } catch {
    throw new Error('Claude returned malformed JSON. Try regenerating the summary.');
  }
}

export function friendlyApiError(e) {
  if (e?.status === 401) return 'Invalid Claude API key. Check Settings.';
  if (e?.status === 429) return 'Claude rate limit reached. Wait a moment and try again.';
  if (e?.status === 400) return `Claude request error: ${e.message}`;
  if (e?.status >= 500) return 'Claude service error. Try again shortly.';
  if (e?.name === 'AbortError') return 'Summary cancelled.';
  return e?.message || 'Unknown error from Claude API.';
}
