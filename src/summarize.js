// Meeting summary + action plan via the Claude API (structured JSON output).
import Anthropic from '@anthropic-ai/sdk';

const str = { type: 'string' };
const SCHEMA = {
  type: 'object',
  additionalProperties: false,
  required: ['title', 'summary', 'key_points', 'decisions', 'action_items', 'open_questions', 'speaker_highlights'],
  properties: {
    title: { type: 'string', description: 'Short descriptive meeting title' },
    summary: { type: 'string', description: 'Executive summary, 1-3 short paragraphs separated by blank lines' },
    key_points: { type: 'array', items: str },
    decisions: {
      type: 'array',
      items: {
        type: 'object',
        additionalProperties: false,
        required: ['decision', 'made_by'],
        properties: { decision: str, made_by: { type: 'string', description: 'Name, or "Group"' } },
      },
    },
    action_items: {
      type: 'array',
      items: {
        type: 'object',
        additionalProperties: false,
        required: ['owner', 'task', 'due', 'priority', 'source'],
        properties: {
          owner: { type: 'string', description: 'Speaker name responsible, or "Unassigned"' },
          task: { type: 'string', description: 'Concrete action starting with a verb' },
          due: { type: 'string', description: 'Due date/timeframe as stated, or "Not stated"' },
          priority: { type: 'string', enum: ['High', 'Medium', 'Low'] },
          source: { type: 'string', description: 'Timestamp [mm:ss] and brief basis in the discussion' },
        },
      },
    },
    open_questions: { type: 'array', items: str },
    speaker_highlights: {
      type: 'array',
      items: {
        type: 'object',
        additionalProperties: false,
        required: ['speaker', 'points'],
        properties: { speaker: str, points: { type: 'array', items: str } },
      },
    },
  },
};

const SYSTEM = `You write meeting minutes and action plans from diarized transcripts.
Rules:
- Use only what was said. Do not invent facts, owners, or dates. If an owner or due date was not stated or clearly implied, use "Unassigned" or "Not stated".
- Attribute action items to the speaker who committed to them or was explicitly asked and agreed. Use the speaker names exactly as given.
- Each action item: one concrete task starting with a verb, with the timestamp it came from.
- Priority: High if tied to a deadline, blocker, or explicit urgency; Low if optional or "nice to have"; otherwise Medium.
- Transcripts contain recognition errors; interpret sensibly, but do not guess at unclear names or numbers—flag them as open questions instead.
- For a single-speaker recording (a voice memo), treat the speaker's own intentions as action items owned by them.
- Plain business English. No filler.`;

export function fmtTime(ms) {
  const s = Math.floor((ms || 0) / 1000);
  const h = Math.floor(s / 3600);
  const m = Math.floor((s % 3600) / 60);
  const sec = String(s % 60).padStart(2, '0');
  return h ? `${h}:${String(m).padStart(2, '0')}:${sec}` : `${m}:${sec}`;
}

export function transcriptText(utterances, names) {
  return utterances.map((u) => `[${fmtTime(u.start)}] ${names[u.speaker] || `Speaker ${u.speaker}`}: ${u.text}`).join('\n');
}

export async function summarize(settings, meeting, { signal } = {}) {
  if (!settings.anthropicKey) throw new Error('Add your Claude API key in Settings first.');
  const client = new Anthropic({ apiKey: settings.anthropicKey, dangerouslyAllowBrowser: true, maxRetries: 2 });
  const names = meeting.speakerNames || {};
  const roster = [...new Set(meeting.transcript.utterances.map((u) => u.speaker))]
    .map((s) => `- ${names[s] || `Speaker ${s}`}`)
    .join('\n');
  const when = new Date(meeting.createdAt).toLocaleString();
  const user = `Meeting: ${meeting.title || 'Untitled'}
Recorded: ${when}
${meeting.context ? `Context from the organizer: ${meeting.context}\n` : ''}Participants:
${roster}

Transcript:
${transcriptText(meeting.transcript.utterances, names)}`;

  const stream = client.beta.messages.stream(
    {
      model: settings.model || 'claude-opus-5-5',
      max_tokens: 32000,
      betas: ['server-side-fallback-2026-07-01'],
      fallbacks: 'default',
      output_config: { effort: 'high', format: { type: 'json_schema', schema: SCHEMA } },
      system: SYSTEM,
      messages: [{ role: 'user', content: user }],
    },
    { signal },
  );
  const msg = await stream.finalMessage();

  if (msg.stop_reason === 'refusal') throw new Error('Claude declined to summarize this transcript.');
  if (msg.stop_reason === 'max_tokens') throw new Error('The summary was cut off (transcript too long). Try a shorter recording.');
  const text = msg.content.filter((b) => b.type === 'text').map((b) => b.text).join('');
  try {
    return JSON.parse(text);
  } catch {
    throw new Error('Could not read the summary returned by Claude. Please try again.');
  }
}

export function friendlyApiError(e) {
  if (e instanceof Anthropic.AuthenticationError) return 'Claude API key was rejected. Check it in Settings.';
  if (e instanceof Anthropic.RateLimitError) return 'Claude API rate limit reached. Wait a minute and retry.';
  if (e instanceof Anthropic.APIConnectionError) return 'Could not reach the Claude API. Check your connection.';
  if (e instanceof Anthropic.APIError) return `Claude API error ${e.status ?? ''}: ${e.message}`;
  return e?.message || String(e);
}
