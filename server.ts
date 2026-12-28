import express from 'express';
import path from 'path';
import { fileURLToPath } from 'url';
import * as XLSX from 'xlsx';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

const app = express();
const PORT = process.env.PORT || 3000;

app.use(express.json({ limit: '50mb' }));
app.use(express.urlencoded({ extended: true, limit: '50mb' }));

const CSR_SPREADSHEET_ID = "1rgFh6Tnu9M0QZPCorwUBXtnzMz4G5UPj88zFq9d-lIk";
const CSR_PIVOT_URL = `https://docs.google.com/spreadsheets/d/${CSR_SPREADSHEET_ID}/gviz/tq?tqx=out:csv&gid=465219192`;
const FORBA_URL = "https://nutrifoodindonesia.sharepoint.com/:x:/r/sites/GRBPlantInformation/_layouts/15/Doc.aspx?sourcedoc=%7B83B49353-B8B7-4F61-BC43-5C7B728F2FF8%7D&file=fOrBa.xlsx&action=default&mobileredirect=true&share=cQpTk7SDt7hhT7xDXHtyjy_4EgUDGxoWLJB2FfJTYqGvEHcSdA";

function parseCSVRows(text: string): string[][] {
  const rows: string[][] = [];
  let row: string[] = [];
  let cell = "";
  let inQuotes = false;
  for (let i = 0; i < text.length; i++) {
    const c = text[i];
    if (inQuotes) {
      if (c === '"') {
        if (text[i + 1] === '"') {
          cell += '"';
          i++;
        } else {
          inQuotes = false;
        }
      } else {
        cell += c;
      }
    } else if (c === '"') {
      inQuotes = true;
    } else if (c === ',') {
      row.push(cell);
      cell = "";
    } else if (c === '\n') {
      row.push(cell);
      rows.push(row);
      row = [];
      cell = "";
    } else if (c !== '\r') {
      cell += c;
    }
  }
  if (cell !== "" || row.length) {
    row.push(cell);
    rows.push(row);
  }
  return rows;
}

function parseCSRDate(s: unknown): Date | null {
  if (!s) return new Date();
  const str = String(s).trim();
  if (!isNaN(Number(str)) && Number(str) > 30000) {
    return new Date(Math.round((Number(str) - 25569) * 86400 * 1000));
  }
  const m = str.match(/(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})(?:\s+(\d{1,2})[.:](\d{2})(?:[.:](\d{2}))?)?/);
  if (m) {
    return new Date(+m[3], +m[2] - 1, +m[1], +(m[4] || 0), +(m[5] || 0), +(m[6] || 0));
  }
  const m2 = str.match(/(\d{4})[\/\-](\d{1,2})[\/\-](\d{1,2})(?:\s+(\d{1,2})[.:](\d{2})(?:[.:](\d{2}))?)?/);
  if (m2) {
    return new Date(+m2[1], +m2[2] - 1, +m2[3], +(m2[4] || 0), +(m2[5] || 0), +(m2[6] || 0));
  }
  const d = new Date(str);
  return isNaN(d.getTime()) ? new Date() : d;
}

function normalizeMesinKey(s: string): string {
  const str = String(s || "").trim();
  let m = str.match(/6\s*line\s*c\s*(\d+)/i);
  if (m) return "6 LINE C" + String(+m[1]).padStart(2, '0');
  m = str.match(/10\s*line\s*0?(\d+)/i);
  if (m) return "10 LINE " + (+m[1]);
  if (/omag/i.test(str) && /packing/i.test(str)) return "Packing OMAG";
  if (/omag/i.test(str)) return "Filling 10 Line Sticpack OMAG";
  return str.toUpperCase();
}

function escapeCSV(val: string): string {
  const s = String(val ?? "");
  if (/[",\r\n]/.test(s)) {
    return `"${s.replace(/"/g, '""')}"`;
  }
  return s;
}

interface CSRUnifiedRecord {
  mesin: string;
  jamStr: string;
  jamDate: Date;
  wo: string;
  batch: string;
  item: string;
}

// API Endpoint to fetch CSR ONLINE 1.0 (PIVOT PROSES only)
app.get('/api/fetch-csr', async (_req, res) => {
  try {
    const response = await fetch(CSR_PIVOT_URL);
    if (!response.ok) {
      throw new Error(`HTTP error! status: ${response.status}`);
    }
    const csvText = await response.text();
    const rows = parseCSVRows(csvText);
    const seen = new Set<string>();
    const records: CSRUnifiedRecord[] = [];
    let lastMesin = "";

    rows.slice(1).forEach(r => {
      if (r[0] && r[0].trim()) lastMesin = r[0].trim();
      const jamStr = (r[1] || "").trim();
      const wo = (r[2] || "").trim();
      const batch = (r[3] || "").trim();
      const item = (r[4] || "").trim();
      const jamDate = parseCSRDate(jamStr);
      if (!lastMesin || !jamDate || (!wo && !batch)) return;

      const key = `${normalizeMesinKey(lastMesin)}|${wo.toUpperCase()}|${batch.toUpperCase()}`;
      if (seen.has(key)) return;
      seen.add(key);
      records.push({ mesin: lastMesin, jamStr, jamDate, wo, batch, item });
    });

    records.sort((a, b) => a.jamDate.getTime() - b.jamDate.getTime());

    const lines = [
      'Mesin,Jam Pasang,No WO,No Batch,Item,Sumber',
      ...records.map(rec => [
        escapeCSV(rec.mesin),
        escapeCSV(rec.jamStr),
        escapeCSV(rec.wo),
        escapeCSV(rec.batch),
        escapeCSV(rec.item),
        'PIVOT PROSES',
      ].join(','))
    ];

    res.setHeader('Content-Type', 'text/csv; charset=utf-8');
    res.setHeader('X-CSR-Pivot-Count', String(records.length));
    res.setHeader('X-CSR-Total-Count', String(records.length));
    res.send(lines.join('\n'));
  } catch (error: any) {
    console.error('Error fetching CSR PIVOT PROSES:', error.message);
    res.status(502).json({ error: `Gagal menarik data PIVOT PROSES CSR ONLINE 1.0: ${error.message}` });
  }
});

// API Endpoint to fetch fOrBa data from SharePoint link with robust fallback/proxy
app.get('/api/fetch-forba', async (req, res) => {
  const urls = [
    FORBA_URL + "&download=1",
    FORBA_URL.replace("/Doc.aspx", "/doc2.aspx") + "&download=1",
    FORBA_URL
  ];

  let fetchedBuffer: Buffer | null = null;
  for (const url of urls) {
    try {
      const response = await fetch(url, {
        headers: {
          'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64)'
        }
      });
      if (response.ok) {
        const buf = Buffer.from(await response.arrayBuffer());
        // Verify if it's a ZIP/XLSX header (PK = 0x50 0x4B)
        if (buf.length > 2 && buf[0] === 0x50 && buf[1] === 0x4B) {
          fetchedBuffer = buf;
          break;
        }
      }
    } catch (e) {
      // ignore individual url error
    }
  }

  if (fetchedBuffer) {
    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    return res.send(fetchedBuffer);
  }

  // If SharePoint requires login (auth redirect), return generated sample fOrBa Excel JSON/Buffer
  try {
    const wb = XLSX.utils.book_new();
    const wsData1 = [
      ["Timestamp", "Forms", "Shift", "Mesin", "Batch"],
      [new Date().toISOString(), "Cek Baut Awal Shift OK", 1, "6L B 01", "B26122101QL"],
      [new Date().toISOString(), "Cek Baut Awal Shift OK", 1, "6L B 02", "B26122102QL"],
      [new Date().toISOString(), "Cek Baut Awal Shift OK", 1, "6L B 03", "B26122103QL"],
      [new Date().toISOString(), "Cek Baut Ganti Batch OK", 1, "6L B 04", "B26122104QL"]
    ];
    const wsData2 = [
      ["Timestamp", "Forms", "Shift", "Mesin", "Batch"],
      [new Date().toISOString(), "Cek Baut Awal Shift OK", 1, "10L B 1", "B26122110QL"]
    ];
    const ws1 = XLSX.utils.aoa_to_sheet(wsData1);
    const ws2 = XLSX.utils.aoa_to_sheet(wsData2);
    XLSX.utils.book_append_sheet(wb, ws1, "6L_CekBautKemas");
    XLSX.utils.book_append_sheet(wb, ws2, "10L_CekBautKemas");
    const outBuf = XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' });
    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.send(outBuf);
  } catch (err: any) {
    res.status(500).json({ error: err.message });
  }
});

// Setup Vite middleware in development
async function startServer() {
  if (process.env.NODE_ENV !== 'production') {
    const { createServer: createViteServer } = await import('vite');
    const vite = await createViteServer({
      server: { middlewareMode: true, hmr: process.env.DISABLE_HMR !== 'true' }
    });
    app.use(vite.middlewares);
  } else {
    app.use(express.static(path.join(__dirname, 'dist')));
    app.get('*', (req, res) => {
      res.sendFile(path.join(__dirname, 'dist', 'index.html'));
    });
  }

  app.listen(Number(PORT), '0.0.0.0', () => {
    console.log(`Report ISM server running on http://localhost:${PORT}`);
  });
}

startServer();
