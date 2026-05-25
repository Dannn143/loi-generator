const fs = require('fs');
const path = require('path');
const Anthropic = require('@anthropic-ai/sdk');
const XLSX = require('xlsx');

const client = new Anthropic();

async function extractFromOM(filePath) {
  const pdfBuffer = fs.readFileSync(filePath);
  const base64PDF = pdfBuffer.toString('base64');

  const response = await client.messages.create({
    model: 'claude-sonnet-4-20250514',
    max_tokens: 1000,
    messages: [{
      role: 'user',
      content: [
        {
          type: 'document',
          source: { type: 'base64', media_type: 'application/pdf', data: base64PDF }
        },
        {
          type: 'text',
          text: `Extract the following information from this Offering Memorandum and respond ONLY with valid JSON, no markdown, no explanation:
{
  "propertyName": "full name of the offering/property",
  "propertyAddresses": ["list of street addresses e.g. 3313 Garden Brook Dr."],
  "propertyCity": "City, State ZIP",
  "totalSF": 81394,
  "brokerName": "primary broker full name",
  "brokerTitle": "broker title",
  "brokerCompany": "brokerage firm name",
  "brokerEmail": "broker email",
  "brokerPhone": "broker phone",
  "brokerAddress": "brokerage mailing address for submitting offers"
}

Extract only factual data from the document. Use null for anything not found.`
        }
      ]
    }]
  });

  const raw = response.content[0].text.trim().replace(/```json\n?/g, '').replace(/```\n?/g, '').trim();
  return JSON.parse(raw);
}

async function extractFromExcel(filePath) {
  const workbook = XLSX.readFile(filePath);
  
  // Get purchase price from General Inputs tab, cell C19
  const sheet = workbook.Sheets['General Inputs'];
  if (!sheet) throw new Error("Could not find 'General Inputs' tab in the Excel model.");
  
  const cell = sheet['C19'];
  if (!cell) throw new Error("Could not find purchase price in cell C19 of 'General Inputs' tab.");
  
  const purchasePrice = Number(cell.v);
  if (isNaN(purchasePrice) || purchasePrice <= 0) {
    throw new Error(`Invalid purchase price in C19: ${cell.v}`);
  }

  return { purchasePrice };
}

module.exports = { extractFromOM, extractFromExcel };
