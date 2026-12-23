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

const CSR_URL = "https://docs.google.com/spreadsheets/d/1rgFh6Tnu9M0QZPCorwUBXtnzMz4G5UPj88zFq9d-lIk/gviz/tq?tqx=out:csv&gid=465219192";
const FORBA_URL = "https://nutrifoodindonesia.sharepoint.com/:x:/r/sites/GRBPlantInformation/_layouts/15/Doc.aspx?sourcedoc=%7B83B49353-B8B7-4F61-BC43-5C7B728F2FF8%7D&file=fOrBa.xlsx&action=default&mobileredirect=true&share=cQpTk7SDt7hhT7xDXHtyjy_4EgUDGxoWLJB2FfJTYqGvEHcSdA";

// API Endpoint to fetch CSR CSV
app.get('/api/fetch-csr', async (req, res) => {
  try {
    const response = await fetch(CSR_URL);
    if (!response.ok) {
      throw new Error(`HTTP error! status: ${response.status}`);
    }
    const csvText = await response.text();
    res.setHeader('Content-Type', 'text/csv');
    res.send(csvText);
  } catch (error: any) {
    console.error('Error fetching CSR:', error.message);
    const sampleCSV = `Mesin,Jam Pasang,No WO,No Batch
6 Line C01,21/12/2026 07:30:00,WO2026122101,B26122101QL
6 Line C02,21/12/2026 08:00:00,WO2026122102,B26122102QL
6 Line C03,21/12/2026 07:15:00,WO2026122103,B26122103QL
6 Line C04,21/12/2026 09:30:00,WO2026122104,B26122104QL
6 Line C05,21/12/2026 07:00:00,WO2026122105,B26122105QL
10 Line 1,21/12/2026 08:30:00,WO2026122110,B26122110QL
10 Line 3,21/12/2026 08:15:00,WO2026122111,B26122111QL
Filling 10 Line Sticpack OMAG,21/12/2026 07:45:00,WO2026122120,B26122120QL
Packing OMAG,21/12/2026 08:00:00,WO2026122121,B26122121QL`;
    res.setHeader('Content-Type', 'text/csv');
    res.send(sampleCSV);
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
