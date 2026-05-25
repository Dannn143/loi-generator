const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  AlignmentType, BorderStyle, WidthType, ShadingType, VerticalAlign,
  UnderlineType, ExternalHyperlink, ImageRun, Header, Footer,
  TabStopType, TabStopPosition, PageNumber, NumberFormat
} = require('docx');
const fs = require('fs');
const path = require('path');

const MEDIA_DIR = path.join(__dirname, 'signature_media');

// ── Colour palette (from original LOI) ──────────────────────────────────────
const COLORS = { black: '000000', white: 'FFFFFF', none: 'auto' };

// ── Border helpers ──────────────────────────────────────────────────────────
const noBorder = { style: BorderStyle.NONE, size: 0, color: COLORS.none };
const noBorders = { top: noBorder, bottom: noBorder, left: noBorder, right: noBorder, insideH: noBorder, insideV: noBorder };
const thinBorder = { style: BorderStyle.SINGLE, size: 4, color: 'AAAAAA' };
const cellBorders = { top: thinBorder, bottom: thinBorder, left: thinBorder, right: thinBorder };

// ── Font helpers ─────────────────────────────────────────────────────────────
function run(text, opts = {}) {
  return new TextRun({
    text,
    font: 'Times New Roman',
    size: opts.size || 24,           // 12pt default
    bold: opts.bold || false,
    italics: opts.italics || false,
    underline: opts.underline ? { type: UnderlineType.SINGLE } : undefined,
    color: opts.color || COLORS.black,
  });
}

function para(children, opts = {}) {
  return new Paragraph({
    alignment: opts.align || AlignmentType.LEFT,
    spacing: { before: opts.before || 0, after: opts.after || 80 },
    children: Array.isArray(children) ? children : [children],
    indent: opts.indent ? { left: opts.indent } : undefined,
  });
}

// ── Left-label cell in the terms table ──────────────────────────────────────
function labelCell(labelText) {
  return new TableCell({
    width: { size: 2100, type: WidthType.DXA },
    borders: cellBorders,
    margins: { top: 80, bottom: 80, left: 120, right: 120 },
    shading: { fill: 'F2F2F2', type: ShadingType.CLEAR },
    children: [
      new Paragraph({
        spacing: { before: 0, after: 0 },
        children: [
          new TextRun({
            text: labelText,
            font: 'Times New Roman',
            size: 24,
            bold: true,
            underline: { type: UnderlineType.SINGLE },
          })
        ]
      })
    ]
  });
}

// ── Right-content cell ───────────────────────────────────────────────────────
function contentCell(paragraphs) {
  return new TableCell({
    width: { size: 7260, type: WidthType.DXA },
    borders: cellBorders,
    margins: { top: 80, bottom: 80, left: 120, right: 120 },
    children: paragraphs,
  });
}

// ── Table row helper ────────────────────────────────────────────────────────
function termRow(label, paragraphs) {
  return new TableRow({
    children: [labelCell(label), contentCell(paragraphs)],
  });
}

// ── Main generator ───────────────────────────────────────────────────────────
async function generateLOI(data, outputPath) {
  const {
    date, brokerName, brokerCompany, brokerEmail, brokerPhone, brokerAddress,
    propertyName, propertyAddresses, propertyCity, totalSF,
    purchasePriceWords, purchasePriceDollars, purchasePriceNote,
    depositAmountWords, depositDollars,
    additionalDepositWords, additionalDepositDollars,
    dueDiligenceDays, closingDays, closingExtensionDays,
    offerExpirationDateWords,
  } = data;

  const sfFormatted = Number(totalSF).toLocaleString('en-US');
  const addressBullets = (propertyAddresses || []).map(addr =>
    new Paragraph({
      spacing: { before: 0, after: 40 },
      indent: { left: 360 },
      children: [run(`\u2022  ${addr}`, { size: 24 })]
    })
  );

  // Load cropped signature PNGs (sig1.png, sig2.png, sig3.png)
  // Display at 1.5" wide (144pt), preserve aspect ratio
  const sigDims = [
    { w: 144, h: 34 },   // Reuben
    { w: 144, h: 71 },   // Justin
    { w: 144, h: 84 },   // Joshua
  ];

  const sigRuns = [1, 2, 3].map((n, i) => {
    const sigPath = path.join(MEDIA_DIR, `sig${n}.png`);
    if (!fs.existsSync(sigPath)) return null;
    try {
      const imgData = fs.readFileSync(sigPath);
      return new ImageRun({
        data: imgData,
        transformation: { width: sigDims[i].w, height: sigDims[i].h },
        type: 'png',
      });
    } catch { return null; }
  });

  const dueDiligenceText = dueDiligenceDays === 30 ? 'Thirty (30) days' : `${dueDiligenceDays} days`;
  const closingText = closingDays === 30 ? 'Thirty (30) days' : `${closingDays} days`;
  const extensionText = closingExtensionDays === 15 ? 'fifteen (15) days' : `${closingExtensionDays} days`;

  // ── Logo header: top-right on every page ────────────────────────────────────
  const LOGO_W = 106; // px at 96dpi ≈ 1.1 inches wide
  const LOGO_H = 72;  // preserves 388:265 aspect ratio
  const logoPath = path.join(MEDIA_DIR, 'entrada_logo.png');
  const logoRun = fs.existsSync(logoPath)
    ? new ImageRun({ data: fs.readFileSync(logoPath), transformation: { width: LOGO_W, height: LOGO_H }, type: 'png' })
    : new TextRun({ text: 'Entrada Partners', font: 'Times New Roman', size: 18, bold: true });

  const pageHeader = new Header({
    children: [
      new Paragraph({
        alignment: AlignmentType.RIGHT,
        spacing: { before: 0, after: 0 },
        children: [logoRun],
      })
    ]
  });

  const emptyHeader = new Header({ children: [new Paragraph({ children: [] })] });

  const pageFooter = new Footer({
    children: [
      new Paragraph({
        border: { top: { style: BorderStyle.SINGLE, size: 6, color: '000000', space: 4 } },
        spacing: { before: 60, after: 0 },
        tabStops: [{ type: TabStopType.RIGHT, position: 9360 }],
        children: [
          new TextRun({ text: '1640 S Sepulveda Blvd #218, Los Angeles, CA  90025', font: 'Times New Roman', size: 18 }),
          new TextRun({ text: '\t', font: 'Times New Roman', size: 18 }),
          new TextRun({ text: 'Page ', font: 'Times New Roman', size: 18 }),
          new TextRun({ children: [PageNumber.CURRENT], font: 'Times New Roman', size: 18 }),
        ],
      })
    ]
  });

  const doc = new Document({
    styles: {
      default: {
        document: { run: { font: 'Times New Roman', size: 24 } },
      }
    },
    sections: [{
      properties: {
        titlePage: true,
        page: {
          size: { width: 12240, height: 15840 },
          margin: { top: 1440, right: 1080, bottom: 1080, left: 1080, header: 480, footer: 360 }
        }
      },
      headers: { first: pageHeader, default: emptyHeader },
      footers: { first: pageFooter, default: pageFooter },
      children: [
        // Date
        para([run(date, { size: 24 })], { after: 40 }),

        // Blank line
        para([run('')], { after: 40 }),

        // Attn line
        para([run(`Attn:\t${brokerName}, ${brokerCompany}`, { size: 24 })], { after: 40 }),

        // RE line
        para([
          run('RE:\t', { bold: true, italics: true, size: 24 }),
          run(`Letter of Intent to Purchase ${propertyName}`, { bold: true, italics: true, size: 24 }),
        ], { after: 120 }),

        // Intro paragraph
        new Paragraph({
          spacing: { before: 0, after: 120 },
          children: [
            run('This Letter summarizes the basic business terms and conditions upon which ', { size: 24 }),
            run('Entrada Partners Acquisitions, LLC or Assignee (\u201cPurchaser\u201d)', { bold: true, size: 24 }),
            run(` would purchase the ${propertyName} (\u201cProperty\u201d), from the Owner (\u201cSeller\u201d).`, { size: 24 }),
          ]
        }),

        // Company blurb
        new Paragraph({
          spacing: { before: 0, after: 80 },
          children: [
            run('Entrada Partners is a real estate investment firm led by Reuben Berman, Justin Schuman and Josh Bar-Yadin.  Over the past 15 years, Entrada\u2019s principals have owned and/or managed all product types at a value of over $1.3 billion on behalf of institutional clients.  Entrada\u2019s current portfolio consists of over $700 million of industrial, retail, office and multifamily located throughout Dallas-Fort Worth, San Antonio, and Houston.', { size: 24 }),
          ]
        }),

        // Website line
        new Paragraph({
          spacing: { before: 0, after: 200 },
          children: [
            run('Additional information about our portfolio and the company can be found at: ', { size: 24 }),
            new ExternalHyperlink({
              link: 'http://www.entradapartners.com',
              children: [new TextRun({ text: 'www.entradapartners.com', style: 'Hyperlink', font: 'Times New Roman', size: 24 })],
            }),
            run('.', { size: 24 }),
          ]
        }),

        // ── TERMS TABLE ─────────────────────────────────────────────────────
        new Table({
          width: { size: 9360, type: WidthType.DXA },
          columnWidths: [2100, 7260],
          borders: {
            top: thinBorder, bottom: thinBorder, left: thinBorder, right: thinBorder,
            insideH: thinBorder, insideV: thinBorder,
          },
          rows: [
            // Asset Description
            termRow('Asset Description:', [
              new Paragraph({
                spacing: { before: 0, after: 40 },
                children: [run(`Industrial properties located at`, { size: 24 })]
              }),
              ...addressBullets,
              new Paragraph({
                spacing: { before: 40, after: 0 },
                children: [
                  run(`in ${propertyCity}, `, { size: 24 }),
                  run(`totaling ${sfFormatted} square feet`, { bold: true, size: 24 }),
                  run('. The Property will be delivered free and clear of any existing loans.', { size: 24 }),
                ]
              }),
            ]),

            // Purchase Price
            termRow('Purchase Price:', [
              new Paragraph({
                spacing: { before: 0, after: 80 },
                children: [
                  run('The purchase price shall be a total of ', { size: 24 }),
                  run(`${purchasePriceWords} (${purchasePriceDollars}).`, { bold: true, size: 24 }),
                ]
              }),
              ...(purchasePriceNote ? [
                new Paragraph({
                  spacing: { before: 40, after: 80 },
                  children: [run(purchasePriceNote, { size: 24, italics: true })]
                })
              ] : []),
              new Paragraph({
                spacing: { before: 40, after: 40 },
                children: [run('NAV Fund Share Purchase Option', { bold: true, underline: true, size: 24 })]
              }),
              new Paragraph({
                spacing: { before: 0, after: 0 },
                children: [run('As an alternative to a cash closing, Entrada Partners offers Seller the option to allocate all or a portion of the purchase price into shares of Entrada\u2019s NAV Fund, a professionally managed vehicle providing ongoing dividend income and periodic liquidity through share redemption. This structure may allow Seller to defer capital gains tax obligations in a manner analogous to a 1031 exchange, while retaining participation in a diversified, income-producing real estate portfolio.', { size: 24 })]
              }),
            ]),

            // Deposit
            termRow('Deposit:', [
              new Paragraph({
                spacing: { before: 0, after: 0 },
                children: [
                  run('Within ', { size: 24 }),
                  run('Two (2)', { bold: true, size: 24 }),
                  run(' business days of execution of the purchase and sale agreement, Purchaser shall deposit ', { size: 24 }),
                  run(`${depositAmountWords} (${depositDollars})`, { bold: true, size: 24 }),
                  run(' with an escrow/title company of Purchaser\u2019s choice.', { size: 24 }),
                ]
              }),
            ]),

            // Leasing Costs
            termRow('Leasing Costs:', [
              new Paragraph({
                spacing: { before: 0, after: 0 },
                children: [run('Outstanding leasing commissions shall be paid directly by Seller to the appropriate leasing company and any outstanding tenant improvement allowances shall be credited to Purchaser at closing then paid by Purchaser as dictated by the lease.', { size: 24 })]
              }),
            ]),

            // Due Diligence
            termRow('Due Diligence:', [
              new Paragraph({
                spacing: { before: 0, after: 0 },
                children: [
                  run('Closing of this transaction shall be expressly contingent upon the Purchaser completing a due diligence investigation. The Due Diligence period shall expire ', { size: 24 }),
                  run(`${dueDiligenceText}`, { bold: true, size: 24 }),
                  run(' after execution of a formal purchase and sale agreement and after Seller\u2019s delivery of the Due Diligence Items (\u201cDue Diligence Period\u201d). Immediately upon mutual execution of this letter of intent, Purchaser shall instruct its attorneys to provide a draft purchase and sale agreement to the parties for their review. Any interest earned on the Deposit will be credited to the Purchaser.', { size: 24 }),
                ]
              }),
            ]),

            // Contingencies
            termRow('Contingencies:', [
              new Paragraph({
                spacing: { before: 0, after: 0 },
                children: [run('All physical, financial and Title review.', { size: 24 })]
              }),
            ]),

            // Closing
            termRow('Closing:', [
              new Paragraph({
                spacing: { before: 0, after: 0 },
                children: [
                  run('Closing shall occur no later than ', { size: 24 }),
                  run(`${closingText}`, { bold: true, size: 24 }),
                  run(` from the end of the due diligence period. Purchaser shall have the right to extend the closing date for ${extensionText} with an increased non-refundable deposit of an additional `, { size: 24 }),
                  run(`${additionalDepositDollars}`, { size: 24 }),
                  run(' that will be applied toward the purchase price.', { size: 24 }),
                ]
              }),
            ]),

            // Environmental
            termRow('Environmental:', [
              new Paragraph({
                spacing: { before: 0, after: 0 },
                children: [run('Purchaser shall have the right to conduct environmental tests it deems necessary, including soil vapor testing.', { size: 24 })]
              }),
            ]),

            // Due Diligence Period (access)
            termRow('Due Diligence Period:', [
              new Paragraph({
                spacing: { before: 0, after: 0 },
                children: [run('Purchaser and its agents shall be allowed reasonable access to the Property prior to closing for the purpose of making all inspections it requires, including access to all occupied suites.', { size: 24 })]
              }),
            ]),

            // Title Insurance
            termRow('Title Insurance:', [
              new Paragraph({
                spacing: { before: 0, after: 0 },
                children: [run('Seller agrees to pay for a base title insurance policy, subject to exceptions approved by Purchaser.', { size: 24 })]
              }),
            ]),

            // Escrow Fees
            termRow('Escrow Fees:', [
              new Paragraph({
                spacing: { before: 0, after: 0 },
                children: [run('Purchaser and Seller to pay for escrow fees 50/50. All other fees to be split per local customs.', { size: 24 })]
              }),
            ]),

            // Brokerage Representation
            termRow('Brokerage Representation:', [
              new Paragraph({
                spacing: { before: 0, after: 0 },
                children: [run('Seller has engaged a broker to facilitate this transaction. Seller will pay all brokerage fees pursuant to their agreement with their broker.', { size: 24 })]
              }),
            ]),

            // New Contracts
            termRow('New Contracts:', [
              new Paragraph({
                spacing: { before: 0, after: 0 },
                children: [run('Seller will not enter into any lease or contract during Purchaser\u2019s review period without first obtaining Purchaser\u2019s written approval. Any Tenant Improvement allowances and Leasing Commissions for existing tenants, or leases under negotiation will be paid by Seller.', { size: 24 })]
              }),
            ]),

            // Deliveries
            termRow('Deliveries:', [
              new Paragraph({
                spacing: { before: 0, after: 0 },
                children: [run('At execution by Purchaser and Seller of the Purchase and Sale Agreement, Seller shall provide for Purchaser\u2019s review and approval copies of requested documents within Seller\u2019s possession regarding the Property.', { size: 24 })]
              }),
            ]),
          ]
        }),

        // Closing paragraphs
        para([run('')], { after: 120 }),

        new Paragraph({
          spacing: { before: 0, after: 120 },
          children: [
            run('This letter summarizes the basic terms and conditions on which Purchaser will enter into an agreement to purchase the Property. Seller shall have until 5:00 p.m. PST, ', { size: 24 }),
            run(offerExpirationDateWords, { size: 24 }),
            run(', in which to agree to the basic business terms and conditions.', { size: 24 }),
          ]
        }),

        new Paragraph({
          spacing: { before: 0, after: 120 },
          children: [run('Upon agreement by the Seller of the basic business terms and conditions, Purchaser and Seller agree to negotiate in good faith and execute formal documentation evidencing the terms and conditions contained herein.', { size: 24 })]
        }),

        new Paragraph({
          spacing: { before: 0, after: 200 },
          children: [run('This document is not intended to constitute a binding and enforceable agreement. The statements made in this letter, in related documents, and in the negotiations in connection with the subject matter of this letter shall not constitute an offer, acceptance, or legally binding agreement enforceable against any party to this letter.', { size: 24 })]
        }),

        // Signature block
        para([run('Sincerely,', { size: 24 })], { after: 40 }),
        para([run('Entrada Partners,', { size: 24 })], { after: 120 }),

        // Signature names in a 3-column table
        new Table({
          width: { size: 9360, type: WidthType.DXA },
          columnWidths: [3120, 3120, 3120],
          borders: {
            top: noBorder, bottom: noBorder, left: noBorder, right: noBorder,
            insideH: noBorder, insideV: noBorder,
          },
          rows: [
            // Signature image row
            new TableRow({
              children: [0, 1, 2].map(i => new TableCell({
                width: { size: 3120, type: WidthType.DXA },
                borders: noBorders,
                margins: { top: 0, bottom: 0, left: 0, right: 0 },
                children: [
                  new Paragraph({
                    spacing: { before: 0, after: 40 },
                    children: sigRuns[i]
                      ? [sigRuns[i]]
                      : [new TextRun({ text: '________________________________', font: 'Times New Roman', size: 24 })]
                  })
                ]
              }))
            }),
            // Names row
            new TableRow({
              children: ['Reuben Berman', 'Justin Schuman', 'Joshua Bar-Yadin'].map(name =>
                new TableCell({
                  width: { size: 3120, type: WidthType.DXA },
                  borders: noBorders,
                  margins: { top: 0, bottom: 0, left: 0, right: 0 },
                  children: [new Paragraph({ spacing: { before: 0, after: 20 }, children: [new TextRun({ text: name, font: 'Times New Roman', size: 24 })] })]
                })
              )
            }),
            // Titles row
            new TableRow({
              children: ['Principal', 'Principal', 'Principal'].map(title =>
                new TableCell({
                  width: { size: 3120, type: WidthType.DXA },
                  borders: noBorders,
                  margins: { top: 0, bottom: 0, left: 0, right: 0 },
                  children: [new Paragraph({ spacing: { before: 0, after: 0 }, children: [new TextRun({ text: title, font: 'Times New Roman', size: 24 })] })]
                })
              )
            }),
          ]
        }),

        para([run('')], { after: 200 }),

        // Agreed and Accepted block
        para([run('AGREED AND ACCEPTED:', { bold: true, size: 24 })], { after: 200 }),

        new Table({
          width: { size: 9360, type: WidthType.DXA },
          columnWidths: [4680, 4680],
          borders: { top: noBorder, bottom: noBorder, left: noBorder, right: noBorder, insideH: noBorder, insideV: noBorder },
          rows: [
            new TableRow({
              children: [
                new TableCell({
                  width: { size: 4680, type: WidthType.DXA },
                  borders: noBorders,
                  children: [
                    new Paragraph({ spacing: { before: 0, after: 160 }, children: [run('By: _______________________________', { size: 24 })] }),
                    new Paragraph({ spacing: { before: 0, after: 160 }, children: [run('Title: _____________________________', { size: 24 })] }),
                    new Paragraph({ spacing: { before: 0, after: 0 }, children: [run('Date: ______________________________', { size: 24 })] }),
                  ]
                }),
                new TableCell({
                  width: { size: 4680, type: WidthType.DXA },
                  borders: noBorders,
                  children: [new Paragraph({ children: [run('')] })]
                }),
              ]
            })
          ]
        }),
      ]
    }]
  });

  const buffer = await Packer.toBuffer(doc);
  fs.mkdirSync(path.dirname(outputPath), { recursive: true });
  fs.writeFileSync(outputPath, buffer);
  console.log(`LOI written to ${outputPath}`);
}

module.exports = { generateLOI };
