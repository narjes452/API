import express from 'express';
import XLSX from 'xlsx';
import cors from 'cors';

const app = express();
app.use(cors());
app.use(express.json());


const FILE = 'data.xlsx';
const SHEET = 'students';

function readAll() {
  const wb = XLSX.readFile(FILE);
  const ws = wb.Sheets[SHEET];
  return XLSX.utils.sheet_to_json(ws, { defval: '' });
}

function writeAll(rows) {
  const wb = XLSX.readFile(FILE);
  const ws = XLSX.utils.json_to_sheet(rows, { header: ['name','unit'] }); 
  wb.Sheets[SHEET] = ws;
  XLSX.writeFile(wb, FILE);
}

app.get('/heartbeat', (req, res) => {
  res.send('API is runniung')
});

app.get('/students', (req, res) => {
  try {
    const rows = readAll();
    res.json(rows);
  } catch (e) {
    res.status(500).json({ error: 'READ_FAILED', details: String(e) });
  }
});

app.post('/students', (req, res) => {
  try {    
    const rows = readAll();
    const item = { name: req.body.name, uni: req.body.uni };
    rows.push(item);
    writeAll(rows);
    res.status(201).json(item);
  } catch (e) {
    res.status(500).json({ error: 'WRITE_FAILED', details: String(e) });
  }
});

app.put('/students', (req, res) => {
  try {
    const rows = readAll();    
    console.log(rows);
    console.log(`Searching for ${req.body.name}`);
    const idx = rows.findIndex(r => r.name == req.body.name);
    console.log(idx);
    if (idx === -1) return res.status(404).json({ error: 'NOT_FOUND' });

    rows[idx] = {
      name: req.body.name,
      uni: req.body.uni
    };
    writeAll(rows);
    res.json(rows[idx]);
  } catch (e) {
    res.status(500).json({ error: 'WRITE_FAILED', details: String(e) });
  }
});

app.delete('/students', (req, res) => {
  try {
    
    const rows = readAll();
    const idx = rows.findIndex(r => r.name === req.body.name);
    if (idx === -1) return res.status(404).json({ error: 'NOT_FOUND' });

    const removed = rows.splice(idx, 1)[0];
    writeAll(rows);
    res.json({ deleted: removed });
  } catch (e) {
    res.status(500).json({ error: 'WRITE_FAILED', details: String(e) });
  }
});

app.listen(3000, () => console.log('API on http://localhost:3000'));
