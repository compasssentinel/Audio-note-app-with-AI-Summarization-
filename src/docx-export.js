// Builds the Word (.docx) meeting report with Compass-style P1–P4 priority formatting.
import {
  Document, Packer, Paragraph, TextRun, HeadingLevel, Table, TableRow, TableCell,
  WidthType, ShadingType, AlignmentType, Footer, PageNumber,
} from 'docx';
import { fmtTime } from './summarize.js';

const FONT = 'Calibri';
const ACCENT = '1F5FAA'; // Compass navy accent

// Priority color map (hex without #) aligned to Compass P1–P4 tokens
const PRIORITY_COLORS = {
  P1: 'F85149', // Critical — red
  P2: 'F0A500', // Urgent — amber
  P3: '4A9EFF', // Important — blue
  P4: '3FB950', // Track — green
};

// Sort order for action items
const PRIORITY_ORDER = { P1: 0, P2: 1, P3: 2, P4: 3 };

const P = (text, opts = {}) =>
  new Paragraph({ spacing: { after: 120 }, ...opts, children: [new TextRun({ text, ...(opts.run || {}) })] });

const H = (text, level = HeadingLevel.HEADING_1) =>
  new Paragraph({ heading: level, spacing: { before: 280, after: 120 }, children: [new TextRun(text)] });

const bullet = (text) =>
  new Paragraph({ bullet: { level: 0 }, spacing: { after: 60 }, children: [new TextRun(text)] });

function cell(text, { header = false, width, fill, textColor } = {}) {
  return new TableCell({
    width: width ? { size: width, type: WidthType.DXA } : undefined,
    shading:
      fill
        ? { type: ShadingType.CLEAR, color: 'auto', fill }
        : header
        ? { type: ShadingType.CLEAR, color: 'auto', fill: '2D3748' }
        : undefined,
    margins: { top: 60, bottom: 60, left: 100, right: 100 },
    children: [
      new Paragraph({
        children: [
          new TextRun({
            text: text || '',
            bold: header,
            size: 20,
            color: header ? 'FFFFFF' : textColor || undefined,
          }),
        ],
      }),
    ],
  });
}

function priorityCell(priority, width) {
  const fill = PRIORITY_COLORS[priority] || 'CCCCCC';
  return new TableCell({
    width: width ? { size: width, type: WidthType.DXA } : undefined,
    shading: { type: ShadingType.CLEAR, color: 'auto', fill },
    margins: { top: 60, bottom: 60, left: 100, right: 100 },
    children: [
      new Paragraph({
        children: [new TextRun({ text: priority || '', bold: true, size: 20, color: 'FFFFFF' })],
      }),
    ],
  });
}

function tableWithPriority(headers, rows, widths, priorityCol) {
  // priorityCol: 0-based column index that should use priority cell shading
  return new Table({
    width: { size: widths.reduce((a, b) => a + b, 0), type: WidthType.DXA },
    columnWidths: widths,
    rows: [
      new TableRow({
        tableHeader: true,
        children: headers.map((h, i) => cell(h, { header: true, width: widths[i] })),
      }),
      ...rows.map((r) =>
        new TableRow({
          children: r.map((c, i) =>
            i === priorityCol
              ? priorityCell(c, widths[i])
              : cell(c, { width: widths[i] }),
          ),
        }),
      ),
    ],
  });
}

function plainTable(headers, rows, widths) {
  return new Table({
    width: { size: widths.reduce((a, b) => a + b, 0), type: WidthType.DXA },
    columnWidths: widths,
    rows: [
      new TableRow({
        tableHeader: true,
        children: headers.map((h, i) => cell(h, { header: true, width: widths[i] })),
      }),
      ...rows.map((r) =>
        new TableRow({ children: r.map((c, i) => cell(c, { width: widths[i] })) }),
      ),
    ],
  });
}

export async function buildDocx(meeting) {
  const d = meeting.draft;
  const names = meeting.speakerNames || {};
  const date = new Date(meeting.createdAt);
  const participants = [
    ...new Set(meeting.transcript.utterances.map((u) => names[u.speaker] || `Speaker ${u.speaker}`)),
  ];
  // Sort by P1→P4
  const items = [...(d.action_items || [])].sort(
    (a, b) => (PRIORITY_ORDER[a.priority] ?? 9) - (PRIORITY_ORDER[b.priority] ?? 9),
  );

  const children = [
    new Paragraph({
      spacing: { after: 60 },
      children: [new TextRun({ text: 'MEETING SUMMARY & ACTION PLAN', bold: true, size: 18, color: ACCENT })],
    }),
    new Paragraph({
      heading: HeadingLevel.TITLE,
      spacing: { after: 120 },
      children: [new TextRun(d.title || meeting.title || 'Meeting')],
    }),
    P(
      `${date.toLocaleDateString(undefined, { weekday: 'long', year: 'numeric', month: 'long', day: 'numeric' })} · ${date.toLocaleTimeString([], { hour: 'numeric', minute: '2-digit' })} · Duration ${fmtTime((meeting.duration || 0) * 1000)}`,
      { run: { color: '555555' } },
    ),
    P(`Participants: ${participants.join(', ')}`, { run: { color: '555555' } }),
    H('Summary'),
    ...(d.summary || '').split(/\n\s*\n/).filter(Boolean).map((t) => P(t.trim())),
  ];

  if (d.key_points?.length) children.push(H('Key points'), ...d.key_points.map(bullet));

  if (d.decisions?.length) {
    children.push(
      H('Decisions'),
      plainTable(
        ['Decision', 'Made by'],
        d.decisions.map((x) => [x.decision, x.made_by]),
        [7000, 2360],
      ),
    );
  }

  // Priority legend before action plan
  children.push(H('Action plan'));
  children.push(
    new Paragraph({
      spacing: { after: 100 },
      children: [
        new TextRun({ text: 'Priority: ', bold: true, size: 18 }),
        new TextRun({ text: 'P1 Critical  ', color: PRIORITY_COLORS.P1, bold: true, size: 18 }),
        new TextRun({ text: 'P2 Urgent  ', color: PRIORITY_COLORS.P2, bold: true, size: 18 }),
        new TextRun({ text: 'P3 Important  ', color: PRIORITY_COLORS.P3, bold: true, size: 18 }),
        new TextRun({ text: 'P4 Track', color: PRIORITY_COLORS.P4, bold: true, size: 18 }),
      ],
    }),
  );

  if (!items.length) {
    children.push(P('No action items were identified.'));
  } else {
    // columnWidths (DXA): # | Action | Owner | Due | Priority
    children.push(
      tableWithPriority(
        ['#', 'Action', 'Owner', 'Due', 'Priority'],
        items.map((a, i) => [String(i + 1), a.task, a.owner, a.due, a.priority]),
        [500, 4660, 1600, 1500, 1100],
        4, // priority is column 4
      ),
    );

    children.push(H('Action plan by person', HeadingLevel.HEADING_2));
    const byOwner = new Map();
    for (const a of items) {
      const k = a.owner || 'Unassigned';
      if (!byOwner.has(k)) byOwner.set(k, []);
      byOwner.get(k).push(a);
    }
    for (const [owner, list] of byOwner) {
      children.push(
        new Paragraph({
          spacing: { before: 200, after: 80 },
          children: [new TextRun({ text: `${owner} (${list.length})`, bold: true })],
        }),
      );
      children.push(
        tableWithPriority(
          ['Action', 'Due', 'Priority', 'Basis'],
          list.map((a) => [a.task, a.due, a.priority, a.source]),
          [4160, 1500, 1100, 2600],
          2, // priority is column 2
        ),
      );
    }
  }

  if (d.open_questions?.length) children.push(H('Open questions'), ...d.open_questions.map(bullet));

  if (d.speaker_highlights?.length) {
    children.push(H('Contributions by speaker'));
    for (const s of d.speaker_highlights) {
      children.push(
        new Paragraph({
          spacing: { before: 160, after: 60 },
          children: [new TextRun({ text: s.speaker, bold: true })],
        }),
      );
      children.push(...(s.points || []).map(bullet));
    }
  }

  children.push(H('Appendix: transcript'));
  children.push(
    P('Automatically transcribed; may contain recognition errors.', {
      run: { italics: true, color: '777777', size: 18 },
    }),
  );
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
    creator: 'The Scribe — Audio Notes',
    title: d.title || meeting.title || 'Meeting summary',
    styles: {
      default: { document: { run: { font: FONT, size: 22 } } },
      paragraphStyles: [
        { id: 'Title', name: 'Title', basedOn: 'Normal', run: { size: 44, bold: true, font: FONT } },
        {
          id: 'Heading1',
          name: 'Heading 1',
          basedOn: 'Normal',
          next: 'Normal',
          run: { size: 28, bold: true, color: '1A1A1A', font: FONT },
        },
        {
          id: 'Heading2',
          name: 'Heading 2',
          basedOn: 'Normal',
          next: 'Normal',
          run: { size: 24, bold: true, color: '333333', font: FONT },
        },
      ],
    },
    sections: [
      {
        properties: { page: { margin: { top: 1080, bottom: 1080, left: 1440, right: 1440 } } },
        footers: {
          default: new Footer({
            children: [
              new Paragraph({
                alignment: AlignmentType.RIGHT,
                children: [
                  new TextRun({ children: ['Page ', PageNumber.CURRENT], size: 16, color: '888888' }),
                ],
              }),
            ],
          }),
        },
        children,
      },
    ],
  });
  return Packer.toBlob(doc);
}

export function fileName(meeting, ext) {
  const t = (meeting.draft?.title || meeting.title || 'meeting')
    .replace(/[^\w\- ]+/g, '')
    .trim()
    .replace(/\s+/g, '-')
    .slice(0, 60);
  const dt = new Date(meeting.createdAt);
  const ymd = `${dt.getFullYear()}-${String(dt.getMonth() + 1).padStart(2, '0')}-${String(dt.getDate()).padStart(2, '0')}`;
  return `${ymd}_${t || 'meeting'}.${ext}`;
}
