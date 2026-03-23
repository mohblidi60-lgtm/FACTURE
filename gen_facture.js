const fs = require('fs');
const path = require('path');

const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  AlignmentType, WidthType, BorderStyle, ShadingType, VerticalAlign,
  ImageRun, Header, Footer
} = require('docx');

// Read JSON input from args
const dataPath = process.argv[2];
const outPath  = process.argv[3];

if (!dataPath || !outPath) {
  process.stderr.write('Usage: node gen_facture.js <input.json> <output.docx>\n');
  process.exit(1);
}

const data = JSON.parse(fs.readFileSync(dataPath, 'utf8'));

// ── Logo
const logoB64 = data.logoB64 || '';
const logoBytes = Buffer.from(logoB64, 'base64');

// ── Borders helpers
const bNone  = { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' };
const bThin  = { style: BorderStyle.SINGLE, size: 4, color: '999999' };
const bMed   = { style: BorderStyle.SINGLE, size: 6, color: '333333' };
const bLight = { style: BorderStyle.SINGLE, size: 4, color: 'CCCCCC' };
const bordersNone = { top: bNone, bottom: bNone, left: bNone, right: bNone };
const bordersTable = { top: bThin, bottom: bThin, left: bThin, right: bThin };

// ── Simple cell helper
function mkCell(text, width, opts = {}) {
  const children = [new Paragraph({
    alignment: opts.align || AlignmentType.LEFT,
    children: [new TextRun({
      text: String(text ?? ''),
      font: 'Arial',
      size: opts.size || 20,
      bold: opts.bold || false,
      color: opts.color || undefined,
    })],
  })];
  return new TableCell({
    children,
    width: width ? { size: width, type: WidthType.DXA } : undefined,
    borders: opts.borders || bordersNone,
    margins: { top: opts.mt ?? 60, bottom: opts.mb ?? 60, left: opts.ml ?? 100, right: opts.mr ?? 100 },
    shading: opts.fill ? { fill: opts.fill, type: ShadingType.CLEAR } : undefined,
    verticalAlign: VerticalAlign.CENTER,
    columnSpan: opts.span || 1,
  });
}

// ── Cells with mixed runs
function mkCellRuns(runs, width, opts = {}) {
  return new TableCell({
    children: [new Paragraph({ alignment: opts.align || AlignmentType.LEFT, children: runs })],
    width: width ? { size: width, type: WidthType.DXA } : undefined,
    borders: opts.borders || bordersNone,
    margins: { top: 60, bottom: 60, left: 100, right: 100 },
    shading: opts.fill ? { fill: opts.fill, type: ShadingType.CLEAR } : undefined,
    verticalAlign: VerticalAlign.CENTER,
    columnSpan: opts.span || 1,
  });
}

function run(text, opts = {}) {
  return new TextRun({ text: String(text ?? ''), font: 'Arial', size: opts.size || 20, bold: opts.bold || false, italics: opts.italic || false, color: opts.color || undefined, superScript: opts.sup || false });
}

// ── Number formatting
function fmtDA(n) {
  if (!n && n !== 0) return '0,00';
  return n.toLocaleString('fr-FR', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
}

// ── Build document
const rows    = data.rows || [];
const ht      = rows.reduce((s, r) => s + (r.mt || 0), 0);
const tva     = ht * 0.19;
const ttc     = ht + tva;
const lettres = data.lettres || '';

// ── Header
const headerParagraphs = [
  new Table({
    width: { size: 10500, type: WidthType.DXA },
    borders: { top: bNone, bottom: bNone, left: bNone, right: bNone, insideH: bNone, insideV: bNone },
    rows: [new TableRow({ children: [
      new TableCell({
        width: { size: 1800, type: WidthType.DXA },
        borders: bordersNone,
        margins: { top: 0, bottom: 0, left: 0, right: 0 },
        children: [new Paragraph({
          children: [new ImageRun({ data: logoBytes, transformation: { width: 110, height: 55 }, type: 'png' })]
        })],
      }),
      new TableCell({
        width: { size: 8700, type: WidthType.DXA },
        borders: bordersNone,
        margins: { top: 40, bottom: 40, left: 160, right: 0 },
        children: [
          new Paragraph({ children: [run('SARL MEPAM', { size: 22, bold: true })] }),
          new Paragraph({ children: [run('RC: 24 B 105239301   NIF: 002416105239333', { size: 18 })] }),
          new Paragraph({ children: [run('Capital social : 30 000 000 DA   Article : 1620989780   NIS: 002416200050461', { size: 18 })] }),
        ],
      }),
    ]})]
  }),
  new Paragraph({
    border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: '2B5EA7', space: 1 } },
    spacing: { after: 0, before: 80 },
    children: [],
  }),
];

// ── Footer
const footerParagraphs = [
  new Paragraph({
    border: { top: { style: BorderStyle.SINGLE, size: 4, color: '2B5EA7', space: 1 } },
    spacing: { before: 60, after: 40 },
    alignment: AlignmentType.CENTER,
    children: [run('Tel : 00213(0)25 318260   Mobile : 00213(0)560 371633   Email: sarlmepam@hotmail.com', { size: 16 })],
  }),
  new Paragraph({
    alignment: AlignmentType.CENTER,
    children: [run('Siège : Cité 420 logements Bâtiment 10, No.01, El Hamiz, Alger', { size: 16 })],
  }),
  new Paragraph({
    alignment: AlignmentType.CENTER,
    children: [run('Usine : Rue Meddah Mohamed N°82 Zaouia Sud, Beni Tamou, Blida', { size: 16 })],
  }),
];

// ── Product table header row
function mkHdrCell(text, width) {
  return new TableCell({
    width: { size: width, type: WidthType.DXA },
    shading: { fill: '2B5EA7', type: ShadingType.CLEAR },
    borders: { top: bMed, bottom: bMed, left: bMed, right: bMed },
    margins: { top: 80, bottom: 80, left: 100, right: 100 },
    verticalAlign: VerticalAlign.CENTER,
    children: [new Paragraph({
      alignment: AlignmentType.CENTER,
      children: [run(text, { size: 19, bold: true, color: 'FFFFFF' })],
    })],
  });
}

// ── Product data rows
const productRows = rows.map((r, i) => new TableRow({
  children: [
    mkCell(i + 1,          600,  { align: AlignmentType.CENTER, borders: bordersTable }),
    mkCell(r.desig || '',  4000, { borders: bordersTable }),
    mkCell(fmtDA(r.qty || 0), 1000, { align: AlignmentType.RIGHT, borders: bordersTable }),
    mkCell(r.unite || 'Ml',   600,  { align: AlignmentType.CENTER, borders: bordersTable }),
    mkCell(fmtDA(r.pu || 0),  1500, { align: AlignmentType.RIGHT, borders: bordersTable }),
    mkCell(fmtDA(r.mt || 0),  1660, { align: AlignmentType.RIGHT, borders: bordersTable }),
  ],
}));

// ── Filler rows
const fillerCount = Math.max(0, 8 - rows.length);
const fillerRows = Array.from({ length: fillerCount }, () => new TableRow({
  height: { value: 340, rule: 'exact' },
  children: [600, 4000, 1000, 600, 1500, 1660].map(w => new TableCell({
    width: { size: w, type: WidthType.DXA },
    borders: bordersTable,
    margins: { top: 60, bottom: 60, left: 100, right: 100 },
    children: [new Paragraph({ children: [run(' ')] })],
  })),
}));

// ── Total rows
function mkTotalRow(label, val, highlight) {
  const fill = highlight ? 'FFF3CD' : 'F5F5F5';
  return new TableRow({ children: [
    new TableCell({
      width: { size: 6700, type: WidthType.DXA },
      borders: { top: bNone, bottom: bNone, left: bNone, right: bNone },
      children: [new Paragraph({ children: [] })],
      margins: { top: 0, bottom: 0, left: 0, right: 0 },
    }),
    new TableCell({
      width: { size: 1500, type: WidthType.DXA },
      shading: { fill, type: ShadingType.CLEAR },
      borders: { top: bLight, bottom: bLight, left: bLight, right: bLight },
      margins: { top: 70, bottom: 70, left: 120, right: 120 },
      children: [new Paragraph({ children: [run(label, { size: 19, bold: true })] })],
    }),
    new TableCell({
      width: { size: 1660, type: WidthType.DXA },
      shading: { fill, type: ShadingType.CLEAR },
      borders: { top: bLight, bottom: bLight, left: bLight, right: bLight },
      margins: { top: 70, bottom: 70, left: 120, right: 120 },
      children: [new Paragraph({ alignment: AlignmentType.RIGHT, children: [run(val, { size: 19, bold: highlight })] })],
    }),
  ]});
}

// ── Full document
const doc = new Document({
  sections: [{
    properties: {
      page: {
        size: { width: 11906, height: 16838 },
        margin: { top: 1000, right: 720, bottom: 900, left: 720 },
      },
    },
    headers: { default: new Header({ children: headerParagraphs }) },
    footers: { default: new Footer({ children: footerParagraphs }) },
    children: [

      // ── Title
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 160, after: 120 },
        children: [
          run('Facture N', { size: 32, bold: true }),
          run('o', { size: 24, bold: true, sup: true }),
          run('.' + (data.num || '—'), { size: 32, bold: true }),
        ],
      }),

      // ── Date
      new Paragraph({
        spacing: { after: 80 },
        children: [run('Date de la facturation : ' + (data.date || ''), { size: 20 })],
      }),

      // ── DOIT
      new Paragraph({
        spacing: { after: 80 },
        children: [run('DOIT : ' + (data.clientNom || '—'), { size: 21, bold: true })],
      }),

      // ── Client info
      new Table({
        width: { size: 10500, type: WidthType.DXA },
        borders: { top: bNone, bottom: bNone, left: bNone, right: bNone, insideH: bNone, insideV: bNone },
        rows: [
          new TableRow({ children: [
            mkCellRuns([run('RC: ', { bold: true }), run(data.clientRC || '')], 3000),
            mkCellRuns([run('NIF: ', { bold: true }), run(data.clientNIF || '')], 7500),
          ]}),
          new TableRow({ children: [
            mkCellRuns([run('Article: ', { bold: true }), run(data.clientArticle || '')], 3000),
            mkCellRuns([run('NIS: ', { bold: true }), run(data.clientNIS || '')], 7500),
          ]}),
          new TableRow({ children: [
            mkCellRuns([run('ADRESSE: ', { bold: true }), run(data.clientAdresse || '')], 10500, { span: 2 }),
          ]}),
        ],
      }),

      new Paragraph({ spacing: { before: 120, after: 120 }, children: [] }),

      // ── Products
      new Table({
        width: { size: 10360, type: WidthType.DXA },
        rows: [
          new TableRow({ tableHeader: true, children: [
            mkHdrCell('N°', 600),
            mkHdrCell('Désignation', 4000),
            mkHdrCell('Quantité', 1000),
            mkHdrCell('Unité', 600),
            mkHdrCell('Prix Unit. HT', 1500),
            mkHdrCell('Montant HT', 1660),
          ]}),
          ...productRows,
          ...fillerRows,
        ],
      }),

      new Paragraph({ spacing: { before: 100, after: 80 }, children: [] }),

      // ── Totals
      new Table({
        width: { size: 10360, type: WidthType.DXA },
        borders: { top: bNone, bottom: bNone, left: bNone, right: bNone, insideH: bNone, insideV: bNone },
        rows: [
          mkTotalRow('Montant HT',  fmtDA(ht)  + ' DA', false),
          mkTotalRow('TVA 19%',     fmtDA(tva) + ' DA', false),
          mkTotalRow('Montant TTC', fmtDA(ttc) + ' DA', true),
        ],
      }),

      new Paragraph({ spacing: { before: 120, after: 80 }, children: [] }),

      // ── Montant en lettres
      new Paragraph({
        spacing: { after: 80 },
        children: [
          run('Arrêtée la présente facture à la somme de ', { size: 20 }),
          run(lettres, { size: 20, italic: true }),
        ],
      }),

      // ── Mode paiement
      new Paragraph({
        spacing: { after: 200 },
        children: [run('Mode de paiement : ' + (data.mode || ''), { size: 20 })],
      }),

      // ── Signature
      new Paragraph({
        alignment: AlignmentType.RIGHT,
        spacing: { before: 300 },
        children: [run('La Direction', { size: 20, bold: true })],
      }),
    ],
  }],
});

Packer.toBuffer(doc).then(buf => {
  fs.writeFileSync(outPath, buf);
  process.stdout.write('OK:' + outPath + '\n');
}).catch(err => {
  process.stderr.write('ERROR: ' + err.message + '\n');
  process.exit(1);
});
