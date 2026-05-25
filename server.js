require('dotenv').config();

const express = require('express');
const multer = require('multer');
const path = require('path');
const fs = require('fs');
const Anthropic = require('@anthropic-ai/sdk');

const { extractFromOM, extractFromExcel } = require('./extractors');
const { generateLOI } = require('./loiGenerator');

// ── Startup check ────────────────────────────────────────────────────────────
if (!process.env.ANTHROPIC_API_KEY) {
  console.error('\n❌  ANTHROPIC_API_KEY is not set.');
  console.error('    Copy .env.example to .env and add your key, or run:');
  console.error('    export ANTHROPIC_API_KEY=sk-ant-...\n');
  process.exit(1);
}

const app = express();
const client = new Anthropic();

// ── Multer (temp uploads) ────────────────────────────────────────────────────
const upload = multer({
  dest: 'uploads/',
  limits: { fileSize: 50 * 1024 * 1024 },
});

app.use(express.json({ limit: '1mb' }));
app.use(express.static('public'));

// ── Ensure dirs exist ────────────────────────────────────────────────────────
['outputs', 'uploads'].forEach(d => fs.mkdirSync(d, { recursive: true }));

// ── In-memory session store ──────────────────────────────────────────────────
const sessions = new Map();

// Clean up sessions + files older than 4 hours
setInterval(() => {
  const cutoff = Date.now() - 4 * 60 * 60 * 1000;
  for (const [id, session] of sessions) {
    if (session.createdAt < cutoff) {
      if (session.outputPath && fs.existsSync(session.outputPath)) {
        try { fs.unlinkSync(session.outputPath); } catch {}
      }
      sessions.delete(id);
    }
  }
}, 30 * 60 * 1000);

function cleanUpload(file) {
  if (file?.path && fs.existsSync(file.path)) {
    try { fs.unlinkSync(file.path); } catch {}
  }
}

function buildLOIData(omData, modelData) {
  const today = new Date();
  const pp = modelData.purchasePrice;
  const deposit = Math.round((pp * 0.02) / 10000) * 10000;
  const expDate = new Date(today);
  expDate.setDate(expDate.getDate() + 14);

  return {
    date: formatDate(today),
    brokerName: omData.brokerName || '',
    brokerTitle: omData.brokerTitle || '',
    brokerCompany: omData.brokerCompany || '',
    brokerEmail: omData.brokerEmail || '',
    brokerPhone: omData.brokerPhone || '',
    brokerAddress: omData.brokerAddress || '',
    propertyName: omData.propertyName || '',
    propertyAddresses: omData.propertyAddresses || [],
    propertyCity: omData.propertyCity || '',
    totalSF: omData.totalSF || 0,
    purchasePrice: pp,
    purchasePriceWords: numberToWords(pp),
    purchasePriceDollars: formatDollars(pp),
    purchasePriceNote: '',
    depositAmount: deposit,
    depositAmountWords: numberToWords(deposit),
    depositDollars: formatDollars(deposit),
    additionalDepositAmount: 50000,
    additionalDepositWords: 'Fifty Thousand Dollars',
    additionalDepositDollars: '$50,000',
    dueDiligenceDays: 30,
    closingDays: 30,
    closingExtensionDays: 15,
    offerExpirationDate: formatDate(expDate),
    offerExpirationDateWords: formatDateWords(expDate),
  };
}

// ── Routes ───────────────────────────────────────────────────────────────────

app.post('/api/generate', upload.fields([
  { name: 'om', maxCount: 1 },
  { name: 'model', maxCount: 1 },
]), async (req, res) => {
  const omFile = req.files?.['om']?.[0];
  const modelFile = req.files?.['model']?.[0];

  try {
    if (!omFile) return res.status(400).json({ error: 'OM PDF is required.' });
    if (!modelFile) return res.status(400).json({ error: 'Excel model is required.' });

    console.log(`[generate] OM: ${omFile.originalname} | Model: ${modelFile.originalname}`);

    const [omData, modelData] = await Promise.all([
      extractFromOM(omFile.path),
      extractFromExcel(modelFile.path),
    ]);

    console.log(`[generate] Property: "${omData.propertyName}" | Price: $${modelData.purchasePrice.toLocaleString()}`);

    const loiData = buildLOIData(omData, modelData);
    const outputPath = path.join('outputs', `LOI_${Date.now()}.docx`);
    await generateLOI(loiData, outputPath);

    const sessionId = `${Date.now()}_${Math.random().toString(36).slice(2, 8)}`;
    sessions.set(sessionId, { loiData, outputPath, createdAt: Date.now() });

    res.json({ sessionId, loiData });

  } catch (err) {
    console.error('[generate] Error:', err.message);
    res.status(500).json({ error: err.message });
  } finally {
    cleanUpload(omFile);
    cleanUpload(modelFile);
  }
});

app.post('/api/chat', async (req, res) => {
  const { sessionId, message, history = [] } = req.body;
  if (!sessionId || !message) return res.status(400).json({ error: 'sessionId and message required.' });

  const session = sessions.get(sessionId);
  if (!session) return res.status(404).json({ error: 'Session not found or expired.' });

  try {
    const systemPrompt = `You are an assistant helping edit a commercial real estate Letter of Intent (LOI).

CURRENT LOI DATA:
${JSON.stringify(session.loiData, null, 2)}

The user will ask you to make changes. Respond ONLY with a valid JSON object:
{
  "reply": "Brief confirmation of what changed (1-2 sentences)",
  "patch": { ...only the fields that need to change... }
}

EDITABLE FIELDS:
- date (string "M/D/YYYY")
- brokerName, brokerTitle, brokerCompany, brokerEmail, brokerPhone, brokerAddress
- propertyName
- propertyAddresses (array of strings)
- propertyCity (string "City, State ZIP")
- totalSF (number)
- purchasePrice (number) — also update purchasePriceWords and purchasePriceDollars
- purchasePriceWords (written out, e.g. "Ten Million Nine Hundred Thousand Dollars")
- purchasePriceDollars (formatted, e.g. "$10,900,000")
- purchasePriceNote (string — appears as italicized note below the purchase price paragraph)
- depositAmount (number) — also update depositAmountWords and depositDollars
- depositAmountWords, depositDollars
- additionalDepositAmount (number) — also update additionalDepositWords and additionalDepositDollars
- additionalDepositWords, additionalDepositDollars
- dueDiligenceDays (number)
- closingDays (number)
- closingExtensionDays (number)
- offerExpirationDate (string "M/D/YYYY")
- offerExpirationDateWords (string "Month Dth, YYYY")

RULES:
- Changing purchasePrice: recalculate deposit = nearest $10,000 to 2% of new price (unless user specifies deposit)
- purchasePriceNote: set to full note text when user wants to add an assumption or note
- Return ONLY the JSON. No markdown fences, no extra text.`;

    const response = await client.messages.create({
      model: 'claude-sonnet-4-20250514',
      max_tokens: 1000,
      system: systemPrompt,
      messages: [
        ...history.slice(-8).map(h => ({ role: h.role, content: h.content })),
        { role: 'user', content: message },
      ],
    });

    const rawText = response.content[0].text.trim()
      .replace(/^```json\s*/m, '').replace(/\s*```$/m, '').trim();

    let parsed;
    try {
      parsed = JSON.parse(rawText);
    } catch {
      return res.json({ reply: rawText, loiData: session.loiData, patched: false });
    }

    const patched = !!(parsed.patch && Object.keys(parsed.patch).length > 0);
    if (patched) {
      session.loiData = { ...session.loiData, ...parsed.patch };
      const newPath = path.join('outputs', `LOI_${Date.now()}.docx`);
      await generateLOI(session.loiData, newPath);
      if (session.outputPath && fs.existsSync(session.outputPath)) {
        try { fs.unlinkSync(session.outputPath); } catch {}
      }
      session.outputPath = newPath;
      console.log(`[chat] Patched session ${sessionId}: ${Object.keys(parsed.patch).join(', ')}`);
    }

    res.json({ reply: parsed.reply || 'Done.', loiData: session.loiData, patched });

  } catch (err) {
    console.error('[chat] Error:', err.message);
    res.status(500).json({ error: err.message });
  }
});

app.get('/api/download/:sessionId', (req, res) => {
  const session = sessions.get(req.params.sessionId);
  if (!session) return res.status(404).json({ error: 'Session not found or expired.' });
  if (!fs.existsSync(session.outputPath)) return res.status(404).json({ error: 'File not found.' });

  const safeName = (session.loiData.propertyName || 'LOI')
    .replace(/[^a-zA-Z0-9\s]/g, '').replace(/\s+/g, '_').slice(0, 60);
  const date = (session.loiData.date || '').replace(/\//g, '-');

  res.download(session.outputPath, `LOI_${safeName}_${date}.docx`);
});

app.post('/api/generate-manual', async (req, res) => {
  const {
    brokerName, brokerTitle, brokerCompany, brokerEmail, brokerPhone, brokerAddress,
    propertyName, propertyAddresses, propertyCity, totalSF, purchasePrice,
    dueDiligenceDays, closingDays, closingExtensionDays,
  } = req.body;

  if (!purchasePrice || isNaN(Number(purchasePrice))) {
    return res.status(400).json({ error: 'Purchase price is required.' });
  }
  if (!propertyName) {
    return res.status(400).json({ error: 'Property name is required.' });
  }

  const addresses = Array.isArray(propertyAddresses)
    ? propertyAddresses
    : (propertyAddresses || '').split('\n').map(s => s.trim()).filter(Boolean);

  const omData = {
    brokerName: brokerName || '',
    brokerTitle: brokerTitle || '',
    brokerCompany: brokerCompany || '',
    brokerEmail: brokerEmail || '',
    brokerPhone: brokerPhone || '',
    brokerAddress: brokerAddress || '',
    propertyName: propertyName || '',
    propertyAddresses: addresses,
    propertyCity: propertyCity || '',
    totalSF: Number(totalSF) || 0,
  };

  const loiData = buildLOIData(omData, { purchasePrice: Number(purchasePrice) });
  if (dueDiligenceDays) loiData.dueDiligenceDays = Number(dueDiligenceDays);
  if (closingDays) loiData.closingDays = Number(closingDays);
  if (closingExtensionDays) loiData.closingExtensionDays = Number(closingExtensionDays);

  try {
    const outputPath = path.join('outputs', `LOI_${Date.now()}.docx`);
    await generateLOI(loiData, outputPath);

    const sessionId = `${Date.now()}_${Math.random().toString(36).slice(2, 8)}`;
    sessions.set(sessionId, { loiData, outputPath, createdAt: Date.now() });

    console.log(`[manual] Property: "${loiData.propertyName}" | Price: $${Number(purchasePrice).toLocaleString()}`);
    res.json({ sessionId, loiData });
  } catch (err) {
    console.error('[manual] Error:', err.message);
    res.status(500).json({ error: err.message });
  }
});

app.get('/api/health', (req, res) => {
  res.json({ status: 'ok', sessions: sessions.size, uptime: process.uptime() });
});

// ── Start ────────────────────────────────────────────────────────────────────
const PORT = process.env.PORT || 3333;
app.listen(PORT, () => {
  console.log(`\n✅  Entrada LOI Generator running`);
  console.log(`   → http://localhost:${PORT}\n`);
});

// ── Formatting helpers ────────────────────────────────────────────────────────
function formatDate(d) {
  return `${d.getMonth() + 1}/${d.getDate()}/${d.getFullYear()}`;
}

function formatDateWords(d) {
  const months = ['January','February','March','April','May','June',
    'July','August','September','October','November','December'];
  const day = d.getDate();
  const suffix = [11,12,13].includes(day) ? 'th'
    : day % 10 === 1 ? 'st' : day % 10 === 2 ? 'nd' : day % 10 === 3 ? 'rd' : 'th';
  return `${months[d.getMonth()]} ${day}${suffix}, ${d.getFullYear()}`;
}

function formatDollars(n) {
  return '$' + Number(n).toLocaleString('en-US');
}

function numberToWords(n) {
  n = Math.round(Number(n));
  if (n === 0) return 'Zero Dollars';

  const ones = ['','One','Two','Three','Four','Five','Six','Seven','Eight','Nine',
    'Ten','Eleven','Twelve','Thirteen','Fourteen','Fifteen','Sixteen',
    'Seventeen','Eighteen','Nineteen'];
  const tens = ['','','Twenty','Thirty','Forty','Fifty','Sixty','Seventy','Eighty','Ninety'];

  function convertHundreds(num) {
    let r = '';
    if (num >= 100) { r += ones[Math.floor(num / 100)] + ' Hundred '; num %= 100; }
    if (num >= 20)  { r += tens[Math.floor(num / 10)] + ' '; num %= 10; }
    if (num > 0)    r += ones[num] + ' ';
    return r.trim();
  }

  let result = '';
  if (n >= 1000000) { result += convertHundreds(Math.floor(n / 1000000)) + ' Million '; n %= 1000000; }
  if (n >= 1000)    { result += convertHundreds(Math.floor(n / 1000)) + ' Thousand '; n %= 1000; }
  if (n > 0)        result += convertHundreds(n) + ' ';

  return result.trim() + ' Dollars';
}
