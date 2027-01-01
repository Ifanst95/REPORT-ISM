import express from 'express';
import { randomUUID } from 'node:crypto';
import { get, put } from '@vercel/blob';

const app = express();
app.use(express.json({ limit: '50mb' }));
app.use(express.urlencoded({ extended: true, limit: '50mb' }));

const CSR_SPREADSHEET_ID = "1rgFh6Tnu9M0QZPCorwUBXtnzMz4G5UPj88zFq9d-lIk";
const CSR_PIVOT_URL = `https://docs.google.com/spreadsheets/d/${CSR_SPREADSHEET_ID}/gviz/tq?tqx=out:csv&gid=465219192`;
const FORBA_SHAREPOINT_URL = process.env.FORBA_SHAREPOINT_URL || "https://nutrifoodindonesia.sharepoint.com/:x:/r/sites/GRBPlantInformation/_layouts/15/Doc.aspx?sourcedoc=%7B83B49353-B8B7-4F61-BC43-5C7B728F2FF8%7D&file=fOrBa.xlsx&action=default&mobileredirect=true&share=cQpTk7SDt7hhT7xDXHtyjy_4EgUDGxoWLJB2FfJTYqGvEHcSdA";
const FORBA_URL = process.env.FORBA_SHARE_URL || "https://drive.google.com/uc?export=download&id=1FHCeb1bLkdLWyQNAp5jiqgg-lxC15IZh"; // cadangan: mirror fOrBa di Google Drive
const RUNTIME_URL = process.env.RUNTIME_SHARE_URL || "https://drive.google.com/uc?export=download&id=1s_Q8TYNBow4NX3Qmg5c5nBWiyUTlxVlb"; // mirror ISM_Proper (runtime) di Google Drive, disinkronkan berkala dari SharePoint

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
  if (/omag/i.test(str)) return "10 Line OMAG";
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

// Unduh file xlsx dari link mirror Drive / sharing SharePoint.
// Mengembalikan Buffer xlsx (awalan PK) atau null bila sumber meminta login.
async function fetchXlsxBuffer(sourceUrl: string): Promise<Buffer | null> {
  const sep = sourceUrl.includes("?") ? "&" : "?";
  const graphShareId = "u!" + Buffer.from(sourceUrl).toString("base64url").replace(/=+$/, "");
  const urls = [
    sourceUrl + sep + "download=1",
    sourceUrl.replace("/Doc.aspx", "/doc2.aspx") + sep + "download=1",
    `https://graph.microsoft.com/v1.0/shares/${graphShareId}/driveItem/content`,
    sourceUrl
  ];
  for (const url of urls) {
    try {
      const response = await fetch(url, {
        headers: { 'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64)', 'Cache-Control': 'no-cache' }
      });
      if (response.ok) {
        const buf = Buffer.from(await response.arrayBuffer());
        if (buf.length > 2 && buf[0] === 0x50 && buf[1] === 0x4B) return buf;
      }
    } catch (e) {
      // abaikan kegagalan satu bentuk URL, coba berikutnya
    }
  }
  return null;
}

// API Endpoint CEK BAUT: tarik fOrBa SharePoint langsung saat tombol
// ditekan (live, tanpa menunggu sinkronisasi). Bila SharePoint meminta
// login akun Nutrifood, server tidak punya sesi login itu, jadi dipakai
// mirror cadangan dan sumbernya dilaporkan apa adanya lewat header.
app.get('/api/fetch-forba', async (_req, res) => {
  res.setHeader('Cache-Control', 'no-store, max-age=0');
  const live = await fetchXlsxBuffer(FORBA_SHAREPOINT_URL);
  if (live) {
    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('X-Forba-Source', 'sharepoint-live');
    return res.send(live);
  }
  const buf = await fetchXlsxBuffer(FORBA_URL);
  if (buf) {
    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('X-Forba-Source', 'mirror-login-sharepoint');
    return res.send(buf);
  }
  // SharePoint meminta login akun Nutrifood, server tidak bisa menariknya.
  // Jangan mengembalikan data contoh: laporkan apa adanya supaya pengguna
  // sinkronisasi mirror fOrBa perlu diperiksa.
  return res.status(502).json({
    error:
      "fOrBa SharePoint meminta login akun Nutrifood, jadi server tidak bisa menariknya langsung. " +
      "Sinkronisasi fOrBa sedang bermasalah, coba lagi beberapa saat."
  });
});

// API Endpoint runtime ISM_Proper (mirror Drive hasil sinkronisasi SharePoint).
// Dipakai Report SHIFT: batch tanpa counter dari Infoshift Fillpack,
// counter dikosongkan dan TOTAL RUNTIME diisi dari data ini.
app.get('/api/fetch-runtime', async (_req, res) => {
  const buf = await fetchXlsxBuffer(RUNTIME_URL);
  if (buf) {
    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    return res.send(buf);
  }
  return res.status(502).json({
    error:
      "ISM_Proper SharePoint meminta login akun Nutrifood, jadi server tidak bisa menariknya langsung. " +
      "Sinkronisasi runtime sedang bermasalah, coba lagi beberapa saat."
  });
});

// ---------------------------------------------------------------------------
// Pemicu sinkronisasi SharePoint -> mirror Drive.
//
// Server tidak bisa login SharePoint, jadi data fOrBa/ISM_Proper berasal
// dari mirror Drive yang disinkronkan Baby. Sinkron berkala sudah dimatikan
// atas perintah Ifan; sebagai gantinya tombol Tarik di web menulis flag
// permintaan ke Vercel Blob (store private "report-ism-sync-flag"), hook
// Muse mem-poll GET /api/sync-status, menjalankan sinkronisasi, lalu
// menandai selesai lewat POST /api/sync-complete dengan requestId yang sama.
// ---------------------------------------------------------------------------

const SYNC_FLAG_PATH = 'sync-flag.json';
const SYNC_REQUEST_TTL_MS = 10 * 60 * 1000; // permintaan kedaluwarsa 10 menit
const SYNC_RECENT_MS = 3 * 60 * 1000; // sinkron <3 menit lalu dianggap masih segar

type SyncKind = 'forba' | 'runtime' | 'all';

interface SyncFlag {
  requestId: string | null;
  kind: SyncKind | null;
  status: string; // idle | pending | running | done | failed (recent hanya respons)
  requestedAt: string | null;
  expiresAt: string | null;
  completedAt: string | null;
  lastCompletedAt: string | null;
  lastStatus: string | null;
  message: string | null;
}

function noStore(res: express.Response) {
  res.setHeader('Cache-Control', 'no-store, max-age=0');
}

async function readSyncFlag(): Promise<SyncFlag | null> {
  // useCache:false: selalu baca dari origin, jangan dari cache CDN,
  // supaya status yang di-poll hook/web tidak basi.
  const result = await get(SYNC_FLAG_PATH, { access: 'private', useCache: false });
  if (!result || result.statusCode !== 200 || !result.stream) return null;
  const text = await new Response(result.stream).text();
  if (!text.trim()) return null;
  const parsed = JSON.parse(text);
  return {
    requestId: parsed.requestId ?? null,
    kind: parsed.kind ?? null,
    status: parsed.status ?? 'idle',
    requestedAt: parsed.requestedAt ?? null,
    expiresAt: parsed.expiresAt ?? null,
    completedAt: parsed.completedAt ?? null,
    lastCompletedAt: parsed.lastCompletedAt ?? null,
    lastStatus: parsed.lastStatus ?? null,
    message: parsed.message ?? null,
  };
}

async function writeSyncFlag(flag: SyncFlag): Promise<void> {
  await put(SYNC_FLAG_PATH, JSON.stringify(flag), {
    access: 'private',
    allowOverwrite: true,
    addRandomSuffix: false,
    // Minimum yang diterima Vercel Blob adalah 60 detik; kebaruan bacaan
    // dijaga lewat useCache:false pada get() di atas.
    cacheControlMaxAge: 60,
    contentType: 'application/json',
  });
}

// POST /api/sync-request {kind:"forba"|"runtime"|"all"}
// Anti-spam: permintaan pending/running yang belum kedaluwarsa dikembalikan
// apa adanya (dedupe); sinkron yang baru selesai <3 menit lalu dijawab
// status "recent" supaya web langsung menarik mirror tanpa sinkron ulang.
app.post('/api/sync-request', async (req, res) => {
  noStore(res);
  const kind = req.body?.kind;
  if (kind !== 'forba' && kind !== 'runtime' && kind !== 'all') {
    return res.status(400).json({ error: 'kind harus "forba", "runtime", atau "all".' });
  }
  try {
    const now = Date.now();
    const flag = await readSyncFlag();

    if (
      flag &&
      (flag.status === 'pending' || flag.status === 'running') &&
      flag.expiresAt &&
      Date.parse(flag.expiresAt) > now
    ) {
      return res.json(flag);
    }

    if (flag?.lastCompletedAt && now - Date.parse(flag.lastCompletedAt) < SYNC_RECENT_MS) {
      return res.json({ ...flag, status: 'recent', completedAt: flag.lastCompletedAt });
    }

    const next: SyncFlag = {
      requestId: randomUUID(),
      kind,
      status: 'pending',
      requestedAt: new Date(now).toISOString(),
      expiresAt: new Date(now + SYNC_REQUEST_TTL_MS).toISOString(),
      completedAt: null,
      lastCompletedAt: flag?.lastCompletedAt ?? null,
      lastStatus:
        flag?.lastStatus ??
        (flag && (flag.status === 'done' || flag.status === 'failed') ? flag.status : null),
      message: null,
    };
    await writeSyncFlag(next);
    return res.json(next);
  } catch (error: any) {
    console.error('Error sync-request:', error.message);
    return res.status(502).json({ error: `Gagal membuat permintaan sinkronisasi: ${error.message}` });
  }
});

// GET /api/sync-status — di-poll hook Muse dan web. Tanpa data sensitif.
app.get('/api/sync-status', async (_req, res) => {
  noStore(res);
  try {
    const flag = await readSyncFlag();
    return res.json(flag ?? { status: 'idle' });
  } catch (error: any) {
    console.error('Error sync-status:', error.message);
    return res.status(502).json({ error: `Gagal membaca status sinkronisasi: ${error.message}` });
  }
});

// POST /api/sync-complete {requestId, status:"done"|"failed"|"running", message?}
// Hanya diterima bila requestId cocok dengan flag aktif; requestId acak
// itulah kuncinya. "running" diterima sebagai tambahan supaya hook bisa
// menandai sedang berjalan (anti-spam di sync-request mengenal status itu).
app.post('/api/sync-complete', async (req, res) => {
  noStore(res);
  const { requestId, status, message } = req.body ?? {};
  if (!requestId || typeof requestId !== 'string') {
    return res.status(400).json({ error: 'requestId wajib diisi.' });
  }
  if (status !== 'done' && status !== 'failed' && status !== 'running') {
    return res.status(400).json({ error: 'status harus "done", "failed", atau "running".' });
  }
  try {
    const flag = await readSyncFlag();
    if (!flag || flag.requestId !== requestId) {
      return res.status(409).json({
        error: 'requestId tidak cocok dengan permintaan sinkronisasi aktif.',
        status: flag?.status ?? 'idle',
      });
    }
    const nowIso = new Date().toISOString();
    const next: SyncFlag = {
      ...flag,
      status,
      message: typeof message === 'string' ? message : null,
      completedAt: status === 'running' ? flag.completedAt : nowIso,
      lastCompletedAt: status === 'done' ? nowIso : flag.lastCompletedAt,
      lastStatus: status === 'running' ? flag.lastStatus : status,
    };
    await writeSyncFlag(next);
    return res.json(next);
  } catch (error: any) {
    console.error('Error sync-complete:', error.message);
    return res.status(502).json({ error: `Gagal menandai sinkronisasi selesai: ${error.message}` });
  }
});

export default app;
