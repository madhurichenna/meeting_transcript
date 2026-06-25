const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  HeadingLevel, AlignmentType, BorderStyle, WidthType, ShadingType,
  LevelFormat, Header, Footer, PageNumber
} = require('docx');
const fs = require('fs');

const data = JSON.parse(fs.readFileSync('/tmp/meeting_data.json', 'utf8'));

const border = { style: BorderStyle.SINGLE, size: 1, color: "CCCCCC" };
const borders = { top: border, bottom: border, left: border, right: border };
const cellMargins = { top: 100, bottom: 100, left: 140, right: 140 };

function headingPara(text, level) {
  const sizes = { 1: 36, 2: 28, 3: 24 };
  return new Paragraph({
    heading: level === 1 ? HeadingLevel.HEADING_1 : level === 2 ? HeadingLevel.HEADING_2 : HeadingLevel.HEADING_3,
    children: [new TextRun({ text, bold: true, size: sizes[level] || 24, font: "Arial" })],
    spacing: { before: 240, after: 120 }
  });
}

function bodyPara(text, opts = {}) {
  return new Paragraph({
    children: [new TextRun({ text, size: 22, font: "Arial", ...opts })],
    spacing: { before: 60, after: 60 }
  });
}

function bulletPara(text) {
  return new Paragraph({
    numbering: { reference: "bullets", level: 0 },
    children: [new TextRun({ text, size: 22, font: "Arial" })],
    spacing: { before: 40, after: 40 }
  });
}

function sectionDivider(title) {
  return new Paragraph({
    children: [new TextRun({ text: title, bold: true, size: 24, font: "Arial", color: "2E75B6" })],
    spacing: { before: 320, after: 100 },
    border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: "2E75B6", space: 1 } }
  });
}

function labelValueRow(label, value, colWidths) {
  return new TableRow({
    children: [
      new TableCell({
        borders, width: { size: colWidths[0], type: WidthType.DXA }, margins: cellMargins,
        shading: { fill: "EBF3FB", type: ShadingType.CLEAR },
        children: [new Paragraph({ children: [new TextRun({ text: label, bold: true, size: 20, font: "Arial" })] })]
      }),
      new TableCell({
        borders, width: { size: colWidths[1], type: WidthType.DXA }, margins: cellMargins,
        children: [new Paragraph({ children: [new TextRun({ text: value || "—", size: 20, font: "Arial" })] })]
      })
    ]
  });
}

const metaColWidths = [2800, 6560];
const metaRows = [
  labelValueRow("Meeting Date", data.date || new Date().toLocaleDateString('en-IN'), metaColWidths),
  labelValueRow("Attendees", (data.attendees || []).join(", ") || "—", metaColWidths),
  labelValueRow("Generated On", new Date().toLocaleString('en-IN'), metaColWidths),
];

const actionsRows = (data.actions || []).map((action, i) =>
  new TableRow({
    children: [
      new TableCell({
        borders, width: { size: 720, type: WidthType.DXA }, margins: cellMargins,
        shading: { fill: "EBF3FB", type: ShadingType.CLEAR },
        children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: String(i+1), bold: true, size: 20, font: "Arial", color: "2E75B6" })] })]
      }),
      new TableCell({
        borders, width: { size: 8640, type: WidthType.DXA }, margins: cellMargins,
        children: [new Paragraph({ children: [new TextRun({ text: action, size: 20, font: "Arial" })] })]
      })
    ]
  })
);

const transcriptParas = data.transcript
  ? data.transcript.split('\n').filter(l => l.trim()).map(line => bodyPara(line))
  : [bodyPara("No transcript available.")];

const doc = new Document({
  numbering: {
    config: [{
      reference: "bullets",
      levels: [{ level: 0, format: LevelFormat.BULLET, text: "•", alignment: AlignmentType.LEFT,
        style: { paragraph: { indent: { left: 720, hanging: 360 } } } }]
    }]
  },
  styles: {
    default: { document: { run: { font: "Arial", size: 22 } } },
    paragraphStyles: [
      { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 36, bold: true, font: "Arial", color: "1F3864" },
        paragraph: { spacing: { before: 240, after: 120 }, outlineLevel: 0 } },
      { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 28, bold: true, font: "Arial", color: "2E75B6" },
        paragraph: { spacing: { before: 180, after: 80 }, outlineLevel: 1 } },
    ]
  },
  sections: [{
    properties: {
      page: {
        size: { width: 12240, height: 15840 },
        margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 }
      }
    },
    headers: {
      default: new Header({
        children: [new Paragraph({
          children: [new TextRun({ text: "Meeting Summary Report", size: 18, font: "Arial", color: "888888" })],
          alignment: AlignmentType.RIGHT,
          border: { bottom: { style: BorderStyle.SINGLE, size: 4, color: "CCCCCC", space: 1 } }
        })]
      })
    },
    footers: {
      default: new Footer({
        children: [new Paragraph({
          children: [
            new TextRun({ text: "Confidential  |  ", size: 16, font: "Arial", color: "888888" }),
            new TextRun({ children: ["Page ", PageNumber.CURRENT], size: 16, font: "Arial", color: "888888" })
          ],
          alignment: AlignmentType.CENTER,
          border: { top: { style: BorderStyle.SINGLE, size: 4, color: "CCCCCC", space: 1 } }
        })]
      })
    },
    children: [
      // Title block
      new Paragraph({
        children: [new TextRun({ text: "Meeting Summary Report", bold: true, size: 48, font: "Arial", color: "1F3864" })],
        alignment: AlignmentType.CENTER,
        spacing: { before: 0, after: 160 }
      }),
      new Paragraph({
        children: [new TextRun({ text: data.title || "Zoom Session Summary", size: 28, font: "Arial", color: "2E75B6" })],
        alignment: AlignmentType.CENTER,
        spacing: { before: 0, after: 400 }
      }),

      // Meeting Details
      sectionDivider("Meeting Details"),
      new Paragraph({ spacing: { before: 120, after: 120 }, children: [] }),
      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: metaColWidths,
        rows: metaRows
      }),

      // Summary
      new Paragraph({ spacing: { before: 0, after: 0 }, children: [] }),
      sectionDivider("Summary"),
      new Paragraph({ spacing: { before: 120, after: 0 }, children: [] }),
      bodyPara(data.summary || "No summary available."),

      // Action Items
      new Paragraph({ spacing: { before: 0, after: 0 }, children: [] }),
      sectionDivider("Action Items"),
      new Paragraph({ spacing: { before: 120, after: 120 }, children: [] }),
      ...(actionsRows.length > 0 ? [
        new Table({
          width: { size: 9360, type: WidthType.DXA },
          columnWidths: [720, 8640],
          rows: [
            new TableRow({
              children: [
                new TableCell({
                  borders, width: { size: 720, type: WidthType.DXA }, margins: cellMargins,
                  shading: { fill: "1F3864", type: ShadingType.CLEAR },
                  children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "#", bold: true, size: 20, font: "Arial", color: "FFFFFF" })] })]
                }),
                new TableCell({
                  borders, width: { size: 8640, type: WidthType.DXA }, margins: cellMargins,
                  shading: { fill: "1F3864", type: ShadingType.CLEAR },
                  children: [new Paragraph({ children: [new TextRun({ text: "Action Item", bold: true, size: 20, font: "Arial", color: "FFFFFF" })] })]
                })
              ]
            }),
            ...actionsRows
          ]
        })
      ] : [bodyPara("No action items recorded.")]),

      // Key Decisions
      new Paragraph({ spacing: { before: 0, after: 0 }, children: [] }),
      sectionDivider("Key Decisions"),
      new Paragraph({ spacing: { before: 120, after: 0 }, children: [] }),
      ...(data.decisions && data.decisions.length > 0
        ? data.decisions.map(d => bulletPara(d))
        : [bodyPara("No key decisions recorded.")]),

      // Full Transcript
      new Paragraph({ spacing: { before: 0, after: 0 }, children: [] }),
      sectionDivider("Full Transcript"),
      new Paragraph({ spacing: { before: 120, after: 0 }, children: [] }),
      ...transcriptParas
    ]
  }]
});

Packer.toBuffer(doc).then(buffer => {
  fs.writeFileSync('/tmp/meeting_summary.docx', buffer);
  console.log('Done');
});
