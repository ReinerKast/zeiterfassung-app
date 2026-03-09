import express from 'express';
import cors from 'cors';
import multer from 'multer';
import fs from 'fs';
import path from 'path';
import XLSX from 'xlsx';
import { fileURLToPath } from 'url';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

const app = express();
const PORT = process.env.PORT || 3000;
const DATA_DIR = path.join(__dirname, 'data');
const WORKBOOK_PATH = path.join(DATA_DIR, 'zeiterfassung.xlsx');
const SHEET_NAME = 'Zeiterfassung';
const upload = multer({ dest: path.join(__dirname, 'uploads') });

fs.mkdirSync(DATA_DIR, { recursive: true });

app.use(cors());
app.use(express.json());
app.use(express.static(path.join(__dirname, 'public')));

function ensureWorkbook() {
  if (!fs.existsSync(WORKBOOK_PATH)) {
    const wb = XLSX.utils.book_new();
    const rows = [[
      'datum',
      'name',
      'stunden',
      'taetigkeit',
      'auslagen',
      'auslagenFuer'
    ]];
    const ws = XLSX.utils.aoa_to_sheet(rows);
    XLSX.utils.book_append_sheet(wb, ws, SHEET_NAME);
    XLSX.writeFile(wb, WORKBOOK_PATH);
  }
}

function readEntries() {
  ensureWorkbook();
  const wb = XLSX.readFile(WORKBOOK_PATH);
  const ws = wb.Sheets[SHEET_NAME];
  if (!ws) {
    throw new Error(`Tabellenblatt "${SHEET_NAME}" fehlt.`);
  }
  return XLSX.utils.sheet_to_json(ws, { defval: '' }).map((row) => ({
    datum: row.datum || '',
    name: row.name || '',
    stunden: Number(row.stunden || 0),
    taetigkeit: row.taetigkeit || '',
    auslagen: Number(row.auslagen || 0),
    auslagenFuer: row.auslagenFuer || ''
  }));
}

function writeEntries(entries) {
  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.json_to_sheet(entries, {
    header: ['datum', 'name', 'stunden', 'taetigkeit', 'auslagen', 'auslagenFuer']
  });
  XLSX.utils.book_append_sheet(wb, ws, SHEET_NAME);
  XLSX.writeFile(wb, WORKBOOK_PATH);
}

function summary(entries) {
  const grouped = new Map();
  for (const entry of entries) {
    const key = entry.name || 'Ohne Name';
    if (!grouped.has(key)) {
      grouped.set(key, { name: key, stunden: 0, auslagen: 0, anzahl: 0 });
    }
    const bucket = grouped.get(key);
    bucket.stunden += Number(entry.stunden || 0);
    bucket.auslagen += Number(entry.auslagen || 0);
    bucket.anzahl += 1;
  }
  return Array.from(grouped.values()).sort((a, b) => a.name.localeCompare(b.name, 'de'));
}

app.get('/api/entries', (_req, res) => {
  try {
    const entries = readEntries();
    res.json(entries);
  } catch (error) {
    res.status(500).json({ error: error.message });
  }
});

app.get('/api/summary', (_req, res) => {
  try {
    const entries = readEntries();
    res.json(summary(entries));
  } catch (error) {
    res.status(500).json({ error: error.message });
  }
});

app.post('/api/entries', (req, res) => {
  try {
    const { datum, name, stunden, taetigkeit, auslagen, auslagenFuer } = req.body ?? {};
    if (!datum || !name || !taetigkeit || !stunden) {
      return res.status(400).json({ error: 'datum, name, stunden und taetigkeit sind Pflichtfelder.' });
    }
    const entries = readEntries();
    entries.push({
      datum,
      name: String(name).trim(),
      stunden: Number(stunden),
      taetigkeit: String(taetigkeit).trim(),
      auslagen: Number(auslagen || 0),
      auslagenFuer: String(auslagenFuer || '').trim()
    });
    writeEntries(entries);
    res.status(201).json({ ok: true });
  } catch (error) {
    res.status(500).json({ error: error.message });
  }
});

app.post('/api/upload-xlsx', upload.single('file'), (req, res) => {
  try {
    if (!req.file) {
      return res.status(400).json({ error: 'Keine Datei hochgeladen.' });
    }
    const ext = path.extname(req.file.originalname).toLowerCase();
    if (!['.xlsx', '.xlsm', '.xlsb'].includes(ext)) {
      fs.unlinkSync(req.file.path);
      return res.status(400).json({ error: 'Nur Excel-Dateien sind erlaubt.' });
    }
    const wb = XLSX.readFile(req.file.path);
    const sheetName = wb.SheetNames.includes(SHEET_NAME) ? SHEET_NAME : wb.SheetNames[0];
    const ws = wb.Sheets[sheetName];
    const entries = XLSX.utils.sheet_to_json(ws, { defval: '' }).map((row) => ({
      datum: row.datum || '',
      name: row.name || '',
      stunden: Number(row.stunden || 0),
      taetigkeit: row.taetigkeit || '',
      auslagen: Number(row.auslagen || 0),
      auslagenFuer: row.auslagenFuer || ''
    }));
    writeEntries(entries);
    fs.unlinkSync(req.file.path);
    res.json({ ok: true, imported: entries.length, sheetName });
  } catch (error) {
    res.status(500).json({ error: error.message });
  }
});

app.get('/api/download-xlsx', (_req, res) => {
  try {
    ensureWorkbook();
    res.download(WORKBOOK_PATH, 'zeiterfassung.xlsx');
  } catch (error) {
    res.status(500).json({ error: error.message });
  }
});

app.listen(PORT, () => {
  ensureWorkbook();
  console.log(`Zeiterfassung läuft auf http://localhost:${PORT}`);
});
