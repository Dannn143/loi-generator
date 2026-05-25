# LOI Generator — Entrada Partners

A local web app that generates commercial real estate Letters of Intent from an OM (PDF) + acquisition model (Excel).

## Stack
- **Backend**: Node.js / Express
- **Document generation**: `docx` npm library
- **AI extraction**: Anthropic Claude API (claude-sonnet-4-20250514)
- **Excel parsing**: `xlsx` npm library
- **Frontend**: Vanilla HTML/CSS/JS (no build step)

## Running

```bash
export ANTHROPIC_API_KEY=your_key_here
npm install
npm start
# → http://localhost:3333
```

## File Structure

```
loi-generator/
├── server.js           # Express app — 3 API routes
├── extractors.js       # OM PDF → Claude extraction; Excel C19 reader
├── loiGenerator.js     # Builds the .docx using the docx library
├── public/
│   └── index.html      # Single-page UI
├── signature_media/    # Signature PNGs (sig1/2/3.png) + originals
├── outputs/            # Generated LOI .docx files (auto-created)
└── uploads/            # Temp upload storage (auto-cleaned)
```

## API Routes

| Method | Path | Description |
|--------|------|-------------|
| POST | `/api/generate` | Upload OM + Excel → returns `{ sessionId, loiData, downloadUrl }` |
| POST | `/api/chat` | Chat message to patch LOI → returns `{ reply, loiData, patched }` |
| GET | `/api/download/:sessionId` | Stream the current .docx for that session |

## LOI Data Schema (loiData)

```js
{
  date,                    // "4/3/2026"
  brokerName,              // "Jamie Jennings"
  brokerCompany,           // "Stream Realty Partners"
  brokerEmail,
  brokerPhone,
  brokerAddress,
  propertyName,            // "NDP Garden Brook Portfolio"
  propertyAddresses,       // ["3313 Garden Brook Dr.", "3355 Garden Brook Dr."]
  propertyCity,            // "Farmers Branch, TX 75234"
  totalSF,                 // 81394
  purchasePrice,           // 10900000
  purchasePriceWords,      // "Ten Million Nine Hundred Thousand Dollars"
  purchasePriceDollars,    // "$10,900,000"
  purchasePriceNote,       // "" — editable via chat
  depositAmount,           // auto-computed: nearest $10k to 2% of price
  depositAmountWords,
  depositDollars,
  additionalDepositAmount, // 50000 (fixed)
  additionalDepositWords,
  additionalDepositDollars,
  dueDiligenceDays,        // 30
  closingDays,             // 30
  closingExtensionDays,    // 15
  offerExpirationDate,     // today + 14 days
  offerExpirationDateWords
}
```

## Business Rules (baked into buildLOIData in server.js)

- **Deposit**: nearest $10,000 to 2% of purchase price
- **Additional deposit**: $50,000 for 15-day closing extension
- **Due diligence**: 30 days (default)
- **Closing**: 30 days after DD expiry (default)
- **Offer expiration**: 14 days from LOI date
- **Purchase price source**: `General Inputs` tab, cell `C19`

## Extending / Modifying

### Adding a new LOI field
1. Add field to `loiData` in `buildLOIData()` in `server.js`
2. Add it to the `validFields` comment in the chat system prompt
3. Reference it in `loiGenerator.js` where appropriate

### Changing the DD/closing defaults
Edit `buildLOIData()` in `server.js` — `dueDiligenceDays` and `closingDays`.

### Updating signature images
Drop new `sig1.png`, `sig2.png`, `sig3.png` into `signature_media/`.
Dimensions are set in `loiGenerator.js` `sigDims` array (in pts at 96dpi).

### Changing the Excel cell for purchase price
Edit `extractors.js` → `extractFromExcel()` → change `'C19'` and/or `'General Inputs'`.

## Sessions

Sessions are stored in-memory (`loiSessions` object in `server.js`). They persist for the lifetime of the process. For production use, persist to a database or add TTL cleanup.
