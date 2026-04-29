require('dotenv').config();

const express = require('express');
const multer  = require('multer');
const mammoth = require('mammoth');
const { buildDocx } = require('./buildDocx');

const app     = express();
const upload  = multer({ storage: multer.memoryStorage(), limits: { fileSize: 10 * 1024 * 1024 } });

app.use(express.json({ limit: '10mb' }));
app.use(express.static('public'));

const GROQ_API_KEY = process.env.GROQ_API_KEY;
const GROQ_URL     = 'https://api.groq.com/openai/v1/chat/completions';
const MODEL        = 'llama-3.3-70b-versatile';

if (!GROQ_API_KEY) { console.error('❌  No GROQ_API_KEY in .env'); process.exit(1); }
console.log('✅  Key loaded:', GROQ_API_KEY.substring(0, 12) + '...');

const SYSTEM = `You are a document formatting engine. You receive either:
1. Raw text to format into a document, OR
2. Existing document text + user instruction to edit/fix it

You must return ONLY a valid JSON object. No explanation. No markdown. No code fences. Just raw JSON.

JSON schema:
{
  "filename": "short_filename_no_spaces",
  "blocks": [ array of block objects ]
}

Block types:
{ "type": "title", "text": "..." }
{ "type": "subtitle", "text": "..." }
{ "type": "info_row", "fields": ["Name", "Date", "Class"] }
{ "type": "heading", "text": "..." }
{ "type": "subheading", "text": "..." }
{ "type": "paragraph", "text": "..." }
{ "type": "note", "label": "Instructions", "text": "..." }
{ "type": "section", "text": "Section A — MCQ (1 mark each)" }
{ "type": "question", "number": 1, "text": "Question here?", "marks": 2, "options": ["A) opt1", "B) opt2", "C) opt3", "D) opt4"], "answer_lines": 0 }
{ "type": "bullets", "items": ["point 1", "point 2"] }
{ "type": "numbered", "items": ["item 1", "item 2"] }
{ "type": "table", "headers": ["Col1", "Col2"], "rows": [["a", "b"], ["c", "d"]] }
{ "type": "space" }

Rules for CREATING new document from raw text:
- Detect document type automatically
- Question paper: title + subtitle (class, time, marks) + info_row + instructions + sections + questions
  - MCQ: fill options[], answer_lines = 0
  - Short answer: options [], answer_lines = 2
  - Long answer: options [], answer_lines = 6
- Notes: heading per topic, bullets for key points
- Report: heading per section, paragraphs, tables
- Resume: title=name, sections for Summary/Skills/Experience/Education

Rules for EDITING existing document:
- Read the existing content carefully
- Apply EXACTLY what the user instruction says:
  - "add X" → add that content in the right place
  - "remove X" → remove that section/question
  - "fix alignment" → restructure properly
  - "change X to Y" → make that change
  - "add introduction" → add intro section at top
  - "fix spelling" → correct all spelling errors
  - "reorder" → reorder as instructed
- Keep everything else exactly the same
- Return the complete updated document

Always fix spelling. Return ONLY the JSON.`;

// ── Route 1: Create new document from raw text ─────────────────────────────
app.post('/generate', async (req, res) => {
  const { text } = req.body;
  if (!text || !text.trim()) return res.status(400).json({ error: 'No text provided' });
  await callAI(text.trim(), res);
});

// ── Route 2: Edit uploaded document ────────────────────────────────────────
app.post('/edit', upload.single('file'), async (req, res) => {
  const instruction = (req.body.instruction || '').trim();
  if (!instruction) return res.status(400).json({ error: 'No instruction provided' });

  let existingText = '';

  if (req.file) {
    // Extract text from uploaded Word file
    try {
      const result = await mammoth.extractRawText({ buffer: req.file.buffer });
      existingText = result.value;
    } catch (e) {
      return res.status(400).json({ error: 'Could not read the uploaded file. Make sure it is a .docx file.' });
    }
  }

  const prompt = existingText
    ? `EXISTING DOCUMENT CONTENT:\n${existingText}\n\nUSER INSTRUCTION: ${instruction}`
    : `USER INSTRUCTION: ${instruction}`;

  await callAI(prompt, res);
});

// ── Shared AI call ──────────────────────────────────────────────────────────
async function callAI(prompt, res) {
  try {
    const groqRes = await fetch(GROQ_URL, {
      method: 'POST',
      headers: {
        'Content-Type': 'application/json',
        'Authorization': `Bearer ${GROQ_API_KEY}`
      },
      body: JSON.stringify({
        model: MODEL,
        temperature: 0.1,
        max_tokens: 8000,
        messages: [
          { role: 'system', content: SYSTEM },
          { role: 'user',   content: prompt }
        ]
      })
    });

    const groqData = await groqRes.json();
    if (groqData.error) return res.status(500).json({ error: groqData.error.message });

    let raw = groqData.choices[0].message.content.trim();
    raw = raw.replace(/^```json\s*/i, '').replace(/^```\s*/i, '').replace(/```\s*$/i, '').trim();

    const start = raw.indexOf('{');
    const end   = raw.lastIndexOf('}');
    if (start !== -1 && end !== -1) raw = raw.slice(start, end + 1);

    let structure;
    try { structure = JSON.parse(raw); }
    catch (e) { return res.status(500).json({ error: 'AI returned invalid format. Try again.' }); }

    const buffer   = await buildDocx(structure);
    const filename = (structure.filename || 'document').replace(/[^a-zA-Z0-9_-]/g, '_') + '.docx';

    res.setHeader('Content-Disposition', `attachment; filename="${filename}"`);
    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.wordprocessingml.document');
    res.send(buffer);

  } catch (err) {
    console.error('Error:', err);
    res.status(500).json({ error: err.message });
  }
}

const PORT = process.env.PORT || 3000;
app.listen(PORT, () => console.log(`\n🚀  Running at http://localhost:${PORT}\n`));
