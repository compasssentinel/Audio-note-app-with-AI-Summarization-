// Builds the Word (.docx) meeting report.
import {
  Document, Packer, Paragraph, TextRun, HeadingLevel, Table, TableRow, TableCell,
  WidthType, ShadingType, AlignmentType, Footer, PageNumber,
} from 'docx';
import { fmtTime } from './summarize.js';

const FONT = 'Calibri';
const ACCENT = 'B3261E';
const P = (text, opts = {}) => new Paragraph({ spacing: { after: 120 }, ...opts, children: [new TextRun({ text, ...(opts.run || {}) })] });
const H = (text, level = HeadingLevel.HEADING_1) => new Paragraph({ heading: level, spacing: { before: 280, after: 120 }, children: [new TextRun(text)] });
const bullet = (text) => new Paragraph({ bullet: { level: 0 }, spacing: { after: 60 }, children: [new TextRun(text)] });

function cell(text, { header = false, width } = {}) {
  return new TableCell({
    width: width ? { size: width, type: WidthType.DXA } : undefined,
    shading: header ? { type: ShadingType.CLEAR, color: 'auto', fill: 'F1F1F1' } : undefined,
    margins: { top: 60, bottom: 60, left: 100, right: 100 },
    children: [new Paragraph({ children: [new TextRun({ text: text || '', bold: header, size: 20 })] })],
  });
}

function table(headers, rows, widths) {
  return new Table({
    width: { size: widths.reduce((a, b) => a + b, 0), type: WidthType.DXA },
    columnWidths: widths,
    rows: [
      new TableRow({ tableHeader: true, children: headers.map((h, i) => cell(h, { header: true, width: widths[i] })) }),
      ...rows.map((r) => new TableRow({ children: r.map((c, i) => cell(c, { width: widths[i] })) })),
    ],
  });
}

const PRIORITY_ORDER = { High: 0, Medium: 1, Low: 2 };

export async function buildDocx(meeting) {
  const d = meeting.draft;
  const names = meeting.speakerNames || {};
  const date = new Date(meeting.createdAt);
  const participants = [...new Set(meeting.transcript.utterances.map((u) => names[u.speaker] || `Speaker ${u.speaker}`))];
  const items = [...(d.action_items || [])].sort((a, b) => (PRIORITY_ORDER[a.priority] ?? 1) - (PRIORITY_ORDER[b.priority] ?? 1));

  const children = [
    new Paragraph({ spacing: { after: 60 }, children: [new TextRun({ text: 'MEETING SUMMARY & ACTION PLAN', bold: true, size: 18, color: ACCENT })] }),
    new Paragraph({ heading: HeadingLevel.TITLE, spacing: { after: 120 }, children: [new TextRun(d.title || meeting.title || 'Meeting')] }),
    P(`${date.toLocaleDateString(undefined, { weekday: 'long', year: 'numeric', month: 'long', day: 'numeric' })} · ${date.toLocaleTimeString([], { hour: 'numeric', minute: '2-digit' })} · Duration ${fmtTime((meeting.duration || 0) * 1000)}`, { run: { color: '555555' } }),
    P(`Participants: ${participants.join(', ')}`, { run: { color: '555555' } }),

    H('Summary'),
    ...(d.summary || '').split(/\n\s*\n/).filter(Boolean).map((t) => P(t.trim())),
  ];

  if (d.key_points?.length) children.push(H('Key points'), ...d.key_points.map(bullet));
  if (d.decisions?.length) children.push(H('Decisions'), table(['Decision', 'Made by'], d.decisions.map((x) => [x.decision, x.made_by]), [7000, 2360]));

  children.push(H('Action plan'));
  if (!items.length) children.push(P('No action items were identified.'));
  else {
    children.push(table(['#', 'Action', 'Owner', 'Due', 'Priority'], items.map((a, i) => [String(i + 1), a.task, a.owner, a.due, a.priority]), [500, 4660, 1600, 1500, 1100]));
    children.push(H('Action plan by person', HeadingLevel.HEADING_2));
    const byOwner = new Map();
    for (const a of items) {
      const k = a.owner || 'Unassigned';
      if (!byOwner.has(k)) byOwner.set(k, []);
      byOwner.get(k).push(a);
    }
    for (const [owner, list] of byOwner) {
      children.push(new Paragraph({ spacing: { before: 200, after: 80 }, children: [new TextRun({ text: `${owner} (${list.length})`, bold: true })] }));
      children.push(table(['Action', 'Due', 'Priority', 'Basis'], list.map((a) => [a.task, a.due, a.priority, a.source]), [4160, 1500, 1100, 2600]));
    }
  }

  if (d.open_questions?.length) children.push(H('Open questions'), ...d.open_questions.map(bullet));
  if (d.speaker_highlights?.length) {
    children.push(H('Contributions by speaker'));
    for (const s of d.speaker_highlights) {
      children.push(new Paragraph({ spacing: { before: 160, after: 60 }, children: [new TextRun({ text: s.speaker, bold: true })] }));
      children.push(...(s.points || []).map(bullet));
    }
  }

  children.push(H('Appendix: transcript'));
  children.push(P('Automatically transcribed; may contain recognition errors.', { run: { italics: true, color: '777777', size: 18 } }));
  for (const u of meeting.transcript.utterances) {
    children.push(
      new Paragraph({
        spacing: { after: 80 },
        children: [
          new TextRun({ text: `[${fmtTime(u.start)}] `, color: '888888', size: 18 }),
          new TextRun({ text: `${names[u.speaker] || `Speaker ${u.speaker}`}: `, bold: true, size: 20 }),
          new TextRun({ text: u.text, size: 20 }),
        ],
      }),
    );
  }

  const doc = new Document({
    creator: 'Audio Notes',
    title: d.title || meeting.title || 'Meeting summary',
    styles: {
      default: { document: { run: { font: FONT, size: 22 } } },
      paragraphStyles: [
        { id: 'Title', name: 'Title', basedOn: 'Normal', run: { size: 44, bold: true, font: FONT } },
        { id: 'Heading1', name: 'Heading 1', basedOn: 'Normal', next: 'Normal', run: { size: 28, bold: true, color: '1A1A1A', font: FONT } },
        { id: 'Heading2', name: 'Heading 2', basedOn: 'Normal', next: 'Normal', run: { size: 24, bold: true, color: '333333', font: FONT } },
      ],
    },
    sections: [
      {
        properties: { page: { margin: { top: 1080, bottom: 1080, left: 1440, right: 1440 } } },
        footers: {
          default: new Footer({
            children: [new Paragraph({ alignment: AlignmentType.RIGHT, children: [new TextRun({ children: ['Page ', PageNumber.CURRENT], size: 16, color: '888888' })] })],
          }),
        },
        children,
      },
    ],
  });
  return Packer.toBlob(doc);
}

export function fileName(meeting, ext) {
  const t = (meeting.draft?.title || meeting.title || 'meeting').replace(/[^\w\- ]+/g, '').trim().replace(/\s+/g, '-').slice(0, 60);
  const dt = new Date(meeting.createdAt);
  const ymd = `${dt.getFullYear()}-${String(dt.getMonth() + 1).padStart(2, '0')}-${String(dt.getDate()).padStart(2, '0')}`;
  return `${ymd}_${t || 'meeting'}.${ext}`;
}
