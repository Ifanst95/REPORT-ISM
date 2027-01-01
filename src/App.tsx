/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import React, { useState, useRef } from 'react';
import * as XLSX from 'xlsx';
import { 
  FileSpreadsheet, 
  RefreshCw, 
  Download,
  Upload,
  Calendar, 
  Clock, 
  User, 
  CheckCircle2, 
  HelpCircle,
  Database,
  ExternalLink
} from 'lucide-react';
import { applyCekBaut, parseFOrBaWorkbook, type CekBautEvent } from './cekBaut';

interface BatchItem {
  wo: string;
  batch: string;
  item: string;
  cek: string; // Used for Item in SHIFT
  status: string; // STATUS REPORT PORTAL (Report ISM)
  counter: string; // COUNTER dari Qty Counter/Batch (Report SHIFT)
  runtime: string; // TOTAL RUNTIME langsung dari ISM_Proper, dipakai bila counter kosong
  jumlahBox: string; // JUMLAH BOX samping TOTAL RUNTIME (PACKING TABLET SWEETENER dari Jumlah Box Packing ISM_Proper)
  ket: string;
  isCarryOver: boolean;
}

interface MachineBlock {
  name: string;
  start: number;
  slots: number;
  defaultStatus?: string;
}

const BLOCKS_BASE: MachineBlock[] = [];
(function () {
  let row = 6;
  const enam = ["C01", "C02", "C03", "C04", "C05", "C06", "C07", "C08", "C09", "C10", "C11", "C12", "C13", "C14", "C15", "C16", "C18", "C19"];
  enam.forEach(c => { BLOCKS_BASE.push({ name: "6 LINE " + c, start: row, slots: 5 }); row += 5; });
  BLOCKS_BASE.push({ name: "10 LINE 1", start: 96, slots: 5 });
  BLOCKS_BASE.push({ name: "10 LINE 2", start: 101, slots: 5 });
  BLOCKS_BASE.push({ name: "10 LINE 3", start: 106, slots: 5 });
  BLOCKS_BASE.push({ name: "10 LINE 4", start: 111, slots: 5 });
})();

// REPORT ISM: 10 LINE 2 dihapus (30 Des 2026, khusus ISM; REPORT SHIFT
// tetap ada), baris Excel blok sesudahnya naik 5. Lalu 10 Line OMAG,
// Packing OMAG + blok pendingan seperti semula.
const BLOCKS_ISM: MachineBlock[] = [
  ...BLOCKS_BASE.filter(b => b.name !== "10 LINE 2").map(b =>
    b.start > 101 ? { ...b, start: b.start - 5 } : b),
  { name: "10 Line OMAG", start: 111, slots: 7 },
  { name: "Packing OMAG", start: 118, slots: 5 },
  { name: "Packing OMAG", start: 123, slots: 14, defaultStatus: "Pendingan " },
];

// REPORT SHIFT (30 Des 2026): deskripsi OMAG kapital "10 LINE OMAG",
// di bawahnya tambah blok mesin format baris/kolom sama,
// Packing OMAG cukup 1 blok dan dikosongkan (tidak diisi dari mana pun).
const BLOCKS_SHIFT: MachineBlock[] = [
  ...BLOCKS_BASE,
  { name: "10 LINE OMAG", start: 116, slots: 7 },
  { name: "FORMING KORSCH", start: 123, slots: 5 },
  { name: "FORMING JCMCO", start: 128, slots: 5 },
  { name: "PACKING TABLET SWEETENER", start: 133, slots: 5 },
  { name: "BONGKAR", start: 138, slots: 5 },
  { name: "SORTIR", start: 143, slots: 5 },
  { name: "PRINT MANUAL", start: 148, slots: 5 },
  { name: "PACKING OMAG", start: 153, slots: 5 },
];

const CSR_URL = "https://docs.google.com/spreadsheets/d/1rgFh6Tnu9M0QZPCorwUBXtnzMz4G5UPj88zFq9d-lIk/gviz/tq?tqx=out:csv&gid=465219192";
const FORBA_URL = "https://nutrifoodindonesia.sharepoint.com/:x:/r/sites/GRBPlantInformation/_layouts/15/Doc.aspx?sourcedoc=%7B83B49353-B8B7-4F61-BC43-5C7B728F2FF8%7D&file=fOrBa.xlsx&action=default&mobileredirect=true&share=cQpTk7SDt7hhT7xDXHtyjy_4EgUDGxoWLJB2FfJTYqGvEHcSdA";
const PORTAL_URL = "http://reportportal/Reports/report/PLANT/ISM/Report%20Monitoring%20WO%20ISM";

export default function App() {
  const [activeMenu, setActiveMenu] = useState<'ISM' | 'SHIFT' | null>(null);
  const [tanggal, setTanggal] = useState<string>(() => {
    const now = new Date();
    return `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, '0')}-${String(now.getDate()).padStart(2, '0')}`;
  });
  const [shift, setShift] = useState<string>("1");
  const [pj, setPj] = useState<string>("Ifan Setiawan");
  const [jam1, setJam1] = useState<number>(6);
  const [jam2, setJam2] = useState<number>(14);
  const [jam3, setJam3] = useState<number>(22);

  const BLOCKS = activeMenu === 'SHIFT' ? BLOCKS_SHIFT : BLOCKS_ISM;
  const lastMenuRef = useRef<'ISM' | 'SHIFT' | null>(null);
  const chooseMenu = (menu: 'ISM' | 'SHIFT' | null) => {
    // Blok setelah 10 LINE 1 beda antara ISM dan SHIFT (ISM tanpa
    // 10 LINE 2, ekor OMAG/packing juga beda): kosongkan mulai indeks
    // 19 saat pindah laporan supaya data tidak tertukar blok.
    if (menu && lastMenuRef.current && menu !== lastMenuRef.current) {
      const cleared = stateRef.current.map((block, i) =>
        i > 18 ? { batches: [] } : block);
      stateRef.current = cleared;
      setState(cleared);
    }
    if (menu) lastMenuRef.current = menu;
    setActiveMenu(menu);
  };

  const [state, setState] = useState<{ batches: BatchItem[] }[]>(
    BLOCKS_SHIFT.map(() => ({ batches: [] }))
  );

  const [msg, setMsg] = useState<string>("Siap. Tarik CSR Google Sheets dan data pendukung.");
  const [isLoading, setIsLoading] = useState<boolean>(false);
  const [activeTab, setActiveTab] = useState<'preview' | 'instructions'>('preview');
  // Seleksi sel langsung di tabel preview (seret + Ctrl+C), seperti
  // spreadsheet: hasil salin TSV rapi ditempel ke Excel/Sheets.
  const [sel, setSel] = useState<{ a: { r: number; c: number }; b: { r: number; c: number } } | null>(null);
  const dragSelRef = useRef<{
    start: { r: number; c: number }; cur: { r: number; c: number }; active: boolean;
    rows: { top: number; bottom: number }[]; cols: { left: number; right: number }[];
    raf: number; x: number; y: number;
  } | null>(null);
  const tableRef = useRef<HTMLTableElement>(null);
  const tableWrapRef = useRef<HTMLDivElement>(null);
  const selOverlayRef = useRef<HTMLDivElement>(null);

  const fileInputRef = useRef<HTMLInputElement>(null);
  const stateRef = useRef<{ batches: BatchItem[] }[]>(state);
  stateRef.current = state;
  const statusMapRef = useRef<Record<string, string>>({});
  const counterMapRef = useRef<Record<string, string>>({});
  const infoshiftUploadedRef = useRef<boolean>(false); // patokan fallback CPF6L/CPF10L
  const runtimeMapRef = useRef<Record<string, string>>({}); // kunci: batchKey dan "WO:"+woKey
  const cekEventsRef = useRef<CekBautEvent[]>([]);
  const perMesinRef = useRef<Record<string, { jam: Date; wo: string; batch: string; item: string }[]>>({});
  // Blok proper REPORT SHIFT sumbernya ISM_Proper per tanggal+shift.
  // Kunci ini menandai tanggal+shift data proper yang sedang tampil,
  // supaya data basi tidak dipertahankan/ditampilkan untuk tanggal lain.
  const properKeyRef = useRef<string>("");
  const PROPER_SHIFT_BLOCKS = ["FORMING KORSCH", "PACKING TABLET SWEETENER"];
  // Ifan (30 Des 2026): BONGKAR, SORTIR, PRINT MANUAL, PACKING OMAG
  // dikosongkan dulu di REPORT SHIFT — tidak diisi otomatis dari
  // CSR, ISM_Proper, maupun upload Infoshift.
  const EMPTY_SHIFT_BLOCKS = ["BONGKAR", "SORTIR", "PRINT MANUAL", "PACKING OMAG"];
  const clearProperBlocks = () => {
    properKeyRef.current = "";
    const cleared = stateRef.current.map((block, i) =>
      PROPER_SHIFT_BLOCKS.includes(BLOCKS_SHIFT[i]?.name || "") ||
      EMPTY_SHIFT_BLOCKS.includes(BLOCKS_SHIFT[i]?.name || "") ? { batches: [] } : block);
    stateRef.current = cleared;
    setState(cleared);
  };

  const addMsg = (text: string) => {
    setMsg(prev => prev + "\n" + text);
  };

  // Pemicu sinkronisasi SharePoint -> mirror Drive. Server tidak bisa login
  // SharePoint dan sinkron berkala sudah dimatikan, jadi sebelum menarik
  // mirror fOrBa/runtime web meminta sinkronisasi terbaru (POST
  // /api/sync-request) lalu menunggu statusnya (poll GET /api/sync-status
  // tiap 5 detik, maks 4 menit). Bila sinkron belum selesai/gagal, mirror
  // tetap ditarik apa adanya sebagai data sinkron terakhir — tidak ada
  // data palsu — dan pengguna bisa klik lagi.
  const syncInFlightRef = useRef<Promise<string> | null>(null);
  const mintaSinkron = (kind: 'forba' | 'runtime' | 'all'): Promise<string> => {
    if (syncInFlightRef.current) return syncInFlightRef.current;
    const run = (async (): Promise<string> => {
      try {
        addMsg("Meminta sinkronisasi data terbaru dari SharePoint, menunggu...");
        const res = await fetch('/api/sync-request', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          cache: 'no-store',
          body: JSON.stringify({ kind }),
        });
        if (!res.ok) {
          let errDetail = `HTTP ${res.status}`;
          try {
            const errJson = await res.json();
            if (errJson?.error) errDetail = errJson.error;
          } catch { /* abaikan body non-JSON */ }
          throw new Error(errDetail);
        }
        const data = await res.json();
        if (data.status === 'recent') {
          const jam = data.completedAt ? new Date(data.completedAt) : null;
          addMsg("Data SharePoint baru saja disinkronkan" +
            (jam && !isNaN(jam.getTime()) ? ` pukul ${jam.toLocaleTimeString('id-ID')}` : "") +
            ", langsung menarik data terbaru.");
          return 'recent';
        }
        if (data.status === 'done' || data.status === 'idle') return 'done';
        if (data.status === 'failed') {
          addMsg("Sinkronisasi terakhir gagal, menampilkan data sinkron terakhir. Klik lagi untuk mencoba sinkron ulang.");
          return 'failed';
        }
        // pending/running: tunggu sampai selesai, maks 4 menit.
        const deadline = Date.now() + 4 * 60 * 1000;
        while (Date.now() < deadline) {
          await new Promise(r => setTimeout(r, 5000));
          let s: any = null;
          try {
            const sres = await fetch('/api/sync-status', { cache: 'no-store' });
            if (sres.ok) s = await sres.json();
          } catch { /* jaringan sesaat, lanjut poll sampai batas waktu */ }
          if (!s) continue;
          const cocok = !data.requestId || !s.requestId || s.requestId === data.requestId;
          if (s.status === 'done' && cocok) {
            addMsg("Sinkronisasi selesai, menarik data terbaru.");
            return 'done';
          }
          if (s.status === 'failed' && cocok) {
            addMsg("Sinkronisasi gagal" + (s.message ? `: ${s.message}` : "") +
              ". Menampilkan data sinkron terakhir, klik lagi untuk mencoba lagi.");
            return 'failed';
          }
          if (s.status === 'idle') return 'done';
          if ((s.status === 'pending' || s.status === 'running') &&
              s.expiresAt && Date.parse(s.expiresAt) < Date.now()) break;
        }
        addMsg("Sinkronisasi belum selesai dalam 4 menit, menampilkan data sinkron terakhir. Klik lagi untuk memeriksa/mencoba lagi.");
        return 'timeout';
      } catch (e: any) {
        addMsg(`Permintaan sinkronisasi gagal: ${e.message}. Menampilkan data sinkron terakhir.`);
        return 'error';
      }
    })();
    syncInFlightRef.current = run;
    run.finally(() => {
      if (syncInFlightRef.current === run) syncInFlightRef.current = null;
    });
    return run;
  };

  const shiftWindow = () => {
    const d = tanggal.split("-").map(Number);
    const jVal = shift === "1" ? jam1 : shift === "2" ? jam2 : jam3;
    const start = new Date(d[0], d[1] - 1, d[2], Number(jVal) || 0, 0, 0);
    return { start, end: new Date(start.getTime() + 8 * 3600 * 1000) };
  };

  const parseJamPasang = (s: any): Date | null => {
    if (!s) return null;
    const str = String(s).trim();
    if (!isNaN(Number(str)) && Number(str) > 30000) {
      return new Date(Math.round((Number(str) - 25569) * 86400 * 1000));
    }
    const m = str.match(/(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})(?:\s+(\d{1,2})[.:](\d{2})(?:[.:](\d{2}))?)?/);
    if (m) return new Date(+m[3], +m[2] - 1, +m[1], +(m[4] || 0), +(m[5] || 0), +(m[6] || 0));
    const m2 = str.match(/(\d{4})[\/\-](\d{1,2})[\/\-](\d{1,2})(?:\s+(\d{1,2})[.:](\d{2})(?:[.:](\d{2}))?)?/);
    if (m2) return new Date(+m2[1], +m2[2] - 1, +m2[3], +(m2[4] || 0), +(m2[5] || 0), +(m2[6] || 0));
    const d = new Date(str);
    return isNaN(d.getTime()) ? new Date() : d;
  };

  const mapMesinCSR = (s: string): string => {
    const str = String(s || "").trim();
    let m = str.match(/6\s*line\s*c\s*(\d+)/i);
    if (m) return "6 LINE C" + String(+m[1]).padStart(2, '0');
    m = str.match(/10\s*line\s*0?(\d+)/i);
    if (m) return "10 LINE " + (+m[1]);
    if (/korsch/i.test(str)) return "FORMING KORSCH";
    if (/jcmco/i.test(str)) return "FORMING JCMCO";
    // Kode mesin di ISM_Proper: F TBLT = forming tablet,
    // PACK MANUAL = packing tablet sweetener, P OMAGSTICK = packing OMAG.
    if (/f\s*tblt|forming\s*tablet/i.test(str)) return "FORMING KORSCH";
    if (/pack\s*manual/i.test(str)) return "PACKING TABLET SWEETENER";
    if (/omagstick|p\s*omag/i.test(str)) return activeMenu === 'SHIFT' ? "PACKING OMAG" : "Packing OMAG";
    if (/tablet|sweetener/i.test(str)) return "PACKING TABLET SWEETENER";
    if (/bongkar/i.test(str)) return "BONGKAR";
    if (/sortir/i.test(str)) return "SORTIR";
    if (/print/i.test(str)) return "PRINT MANUAL";
    if (/omag/i.test(str) && /packing/i.test(str)) return activeMenu === 'SHIFT' ? "PACKING OMAG" : "Packing OMAG";
    if (/omag/i.test(str)) return activeMenu === 'SHIFT' ? "10 LINE OMAG" : "10 Line OMAG";
    return str.toUpperCase();
  };

  const calcTotalRuntime = (machineName: string, counterStr: string): string => {
    const val = parseFloat(counterStr);
    if (isNaN(val)) return "";
    let divisor = 0;
    const upper = machineName.toUpperCase();
    if (upper.startsWith("6 LINE C")) {
      const numStr = upper.replace("6 LINE C", "");
      const num = parseInt(numStr, 10);
      if (num >= 1 && num <= 12) {
        divisor = 420;
      } else if (num >= 13 && num <= 19) {
        divisor = 510;
      }
    } else if (upper.includes("10 LINE OMAG")) {
      divisor = 600;
    } else if (upper.startsWith("10 LINE")) {
      divisor = 1000;
    } else if (upper.includes("PACKING OMAG")) {
      divisor = 600;
    }
    if (!divisor) return "";
    const res = val / divisor;
    return res % 1 === 0 ? res.toString() : res.toFixed(2);
  };

  // Runtime dari ISM_Proper bisa berupa angka jam desimal, fraksi hari Excel,
  // atau teks jam "7:30". Normalkan jadi jam desimal seperti hasil counter.
  const formatRuntime = (raw: any): string => {
    if (raw === null || raw === undefined) return "";
    if (raw instanceof Date) {
      const hours = raw.getHours() + raw.getMinutes() / 60 + raw.getSeconds() / 3600;
      return hours % 1 === 0 ? String(hours) : hours.toFixed(2);
    }
    const str = String(raw).trim();
    if (!str) return "";
    // Kolom Total Runtime ISM_Proper (mis. CPT_Forming) berbentuk teks
    // "TOTAL: 1 jam 30 menit 44 detik": ambil tiap satuan di mana pun
    // posisinya, jangan berhenti di kata "TOTAL:".
    if (/jam|menit|detik/i.test(str)) {
      const jam = str.match(/(\d+(?:[.,]\d+)?)\s*jam/i);
      const menit = str.match(/(\d+(?:[.,]\d+)?)\s*menit/i);
      const detik = str.match(/(\d+(?:[.,]\d+)?)\s*detik/i);
      const num = (m: RegExpMatchArray | null) => m ? parseFloat(m[1].replace(",", ".")) : 0;
      const hours = num(jam) + num(menit) / 60 + num(detik) / 3600;
      if (hours <= 0) return "";
      return hours % 1 === 0 ? String(hours) : hours.toFixed(2);
    }
    const hm = str.match(/^(\d+)[:.](\d{2})(?:[:.](\d{2}))?$/);
    if (hm && Number(hm[2]) < 60) {
      const hours = Number(hm[1]) + Number(hm[2]) / 60 + Number(hm[3] || 0) / 3600;
      return hours % 1 === 0 ? String(hours) : hours.toFixed(2);
    }
    const val = parseFloat(str.replace(",", "."));
    if (isNaN(val) || val <= 0) return "";
    const hours = val < 1 ? val * 24 : val; // fraksi hari Excel -> jam
    return hours % 1 === 0 ? String(hours) : hours.toFixed(2);
  };

  // Ifan (30 Des 2026): satuan runtime FORMING KORSCH khusus menit;
  // TOTAL RUNTIME PACKING TABLET SWEETENER dari Jumlah_SDM
  // ISM_Proper CPP_TABLET per shift, dibulatkan di displayRuntime.
  // Keduanya tidak dihitung dari counter.
  const isRuntimeMinutesBlock = (machineName: string): boolean =>
    machineName === "FORMING KORSCH" || machineName === "PACKING TABLET SWEETENER";
  const formatRuntimeMinutes = (raw: any): string => {
    // Hitung menit langsung dari Total Runtime ISM_Proper supaya detik
    // tidak hilang kena pembulatan jam desimal (1j30m44d = 90.73 menit).
    let minutes = NaN;
    if (raw instanceof Date) {
      minutes = raw.getHours() * 60 + raw.getMinutes() + raw.getSeconds() / 60;
    } else {
      const str = String(raw ?? "").trim();
      if (!str) return "";
      if (/jam|menit|detik/i.test(str)) {
        const num = (re: RegExp) => {
          const m = str.match(re);
          return m ? parseFloat(m[1].replace(",", ".")) : 0;
        };
        minutes = num(/(\d+(?:[.,]\d+)?)\s*jam/i) * 60
          + num(/(\d+(?:[.,]\d+)?)\s*menit/i)
          + num(/(\d+(?:[.,]\d+)?)\s*detik/i) / 60;
      } else {
        // Hanya titik dua yang berarti jam:menit; titik adalah desimal
        // (mis. "3.10" jam desimal = 186 menit, bukan 3 jam 10 menit).
        const hm = str.match(/^(\d+):(\d{2})(?::(\d{2}))?$/);
        if (hm && Number(hm[2]) < 60) {
          minutes = Number(hm[1]) * 60 + Number(hm[2]) + Number(hm[3] || 0) / 60;
        } else {
          const hours = parseFloat(formatRuntime(raw));
          if (!isNaN(hours)) minutes = hours * 60;
        }
      }
    }
    if (isNaN(minutes) || minutes <= 0) return "";
    return minutes % 1 === 0 ? String(minutes) : minutes.toFixed(2);
  };

  // Ifan (30 Des 2026): TOTAL RUNTIME semua blok dibulatkan ke bilangan
  // bulat, tanpa koma/desimal, di preview maupun download Excel.
  // Pembulatan dilakukan di tampilan akhir supaya penjumlahan runtime
  // beberapa baris tetap akurat sebelum dibulatkan.
  const roundRuntime = (value: string): string => {
    const str = String(value || "").trim();
    if (!str) return "";
    let normalized = str.replace(/\s/g, "");
    if (normalized.includes(",") && normalized.includes(".")) {
      normalized = normalized.lastIndexOf(",") > normalized.lastIndexOf(".")
        ? normalized.replace(/\./g, "").replace(",", ".")
        : normalized.replace(/,/g, "");
    } else {
      normalized = normalized.replace(",", ".");
    }
    const num = Number(normalized);
    return Number.isFinite(num) ? String(Math.round(num)) : str;
  };

  // TOTAL RUNTIME: ada counter -> hitung dari counter. Tidak ada counter
  // dari Infoshift Fillpack -> counter kosong, runtime dari ISM_Proper.
  const displayRuntime = (machineName: string, bt: BatchItem): string => {
    const upper = machineName.toUpperCase();
    // Ifan (30 Des 2026): runtime PACKING TABLET SWEETENER dan
    // PACKING OMAG tidak dibagi 60, tetap dibulatkan tanpa koma.
    const finalize = (v: string): string => roundRuntime(v);
    // Runtime packing selalu dari ISM_Proper per No WO/No BATCH,
    // tidak dihitung dari counter walau counter terisi.
    if (isRuntimeMinutesBlock(machineName) || upper === "PACKING OMAG") return finalize(bt.runtime || "");
    if (String(bt.counter || "").trim()) {
      const calc = calcTotalRuntime(machineName, bt.counter);
      if (calc) return finalize(calc);
    }
    return finalize(bt.runtime || "");
  };

  // ISM_Proper: CPF6L untuk 6 LINE C01-C19, CPF10L untuk 10 Line 1-4
  // dan 10 Line OMAG. Runtime dicocokkan per grup mesin supaya batch yang
  // sama di grup lain tidak tertukar.
  const runtimeGroup = (mesin: string): string => {
    const m = String(mesin || "").toUpperCase();
    if (m.includes("CPF6L") || m.startsWith("6 LINE")) return "6L";
    if (m.includes("CPF10L") || m.startsWith("10 LINE") || m.includes("OMAG")) return "10L";
    return "";
  };

  // Ifan (30 Des 2026): fallback 6 LINE C01-C19 dari CPF6L dan
  // 10 LINE 1-4 dari CPF10L ISM_Proper sesuai tanggal+shift web;
  // TOTAL RUNTIME = Durasi (Runtime), dicocokkan WO BY CSR (web)
  // dengan No. WO (ISM_Proper), bukan nomer batch.
  const cpfSheetFor = (machineName: string): string => {
    const m = machineName.toUpperCase();
    if (/^6 LINE C(0[1-9]|1[0-9])$/.test(m)) return "CPF6L";
    if (/^10 LINE [1-4]$/.test(m)) return "CPF10L";
    return "";
  };

  const runtimeFor = (batch: string, wo: string, machineName = ""): string => {
    // Ifan (30 Des 2026): Runtime PACKING TABLET SWEETENER dan
    // PACKING OMAG tarikan per No WO / No BATCH dari ISM_Proper,
    // dibulatkan tanpa koma di displayRuntime (tidak dibagi 60).
    if (machineName === "PACKING TABLET SWEETENER") {
      // Per shift saja, jangan per hari/per WO: TOTAL RUNTIME =
      // Jumlah_SDM CPP_TABLET baris tanggal+shift terpilih,
      // kunci WO+BATCH baris itu, tanpa cadangan WO-saja/BATCH-saja.
      const wk = normalizeWO(wo), bk = normalizeBatchKey(batch);
      if (!wk || !bk) return "";
      return runtimeMapRef.current[`PACK:${machineName}|WO:${wk}|BATCH:${bk}`] ||
        runtimeMapRef.current[`PACK:${machineName}|WO:${getFourDigitWO(wk)}|BATCH:${bk}`] || "";
    }
    if (machineName === "PACKING OMAG") {
      const wk = normalizeWO(wo), bk = normalizeBatchKey(batch);
      return runtimeMapRef.current[`PACK:${machineName}|WO:${wk}|BATCH:${bk}`] ||
        runtimeMapRef.current[`PACK:${machineName}|WO:${getFourDigitWO(wk)}|BATCH:${bk}`] ||
        runtimeMapRef.current[`PACK:${machineName}|WO:${wk}`] ||
        runtimeMapRef.current[`PACK:${machineName}|WO:${getFourDigitWO(wk)}`] ||
        runtimeMapRef.current[`PACK:${machineName}|BATCH:${bk}`] || "";
    }
    const woKey = normalizeWO(wo);
    const cpf = cpfSheetFor(machineName);
    if (cpf) {
      return runtimeMapRef.current[`CPF:${cpf}|WO:${woKey}`] ||
        runtimeMapRef.current[`CPF:${cpf}|WO:${getFourDigitWO(woKey)}`] || "";
    }
    const batchKey = normalizeBatchKey(batch);
    const group = runtimeGroup(machineName);
    const found = (group && runtimeMapRef.current[batchKey + "|" + group]) ||
      runtimeMapRef.current[batchKey] ||
      runtimeMapRef.current["WO:" + woKey] ||
      runtimeMapRef.current["WO:" + getFourDigitWO(woKey)] || "";
    // Peta runtime generik menyimpan jam desimal; konversi ke menit
    // langsung (3.10 jam = 186 menit), jangan lewat formatRuntimeMinutes
    // yang menafsirkan ulang teksnya (3 jam 6 menit pernah jadi 191).
    if (isRuntimeMinutesBlock(machineName) && found) {
      const hours = parseFloat(found);
      if (!isNaN(hours) && hours > 0) {
        const minutes = hours * 60;
        return minutes % 1 === 0 ? String(minutes) : minutes.toFixed(2);
      }
      return "";
    }
    return found;
  };

  const parseCSV = (text: string): string[][] => {
    const rows: string[][] = [];
    let row: string[] = [], cell = "", q = false;
    for (let i = 0; i < text.length; i++) {
      const c = text[i];
      if (q) {
        if (c === '"') {
          if (text[i + 1] === '"') { cell += '"'; i++; }
          else q = false;
        } else cell += c;
      } else if (c === '"') q = true;
      else if (c === ',') { row.push(cell); cell = ""; }
      else if (c === '\n') { row.push(cell); rows.push(row); row = []; cell = ""; }
      else if (c !== '\r') cell += c;
    }
    if (cell !== "" || row.length) { row.push(cell); rows.push(row); }
    return rows;
  };

  const normalizeWO = (s: any): string =>
    String(s ?? "").trim().replace(/\s+/g, " ").toUpperCase();

  // Kunci nomer batch: FNQL24AJ, GQL24AJ, QL24AJ dianggap batch yang sama.
  const normalizeBatchKey = (s: any): string => {
    const clean = String(s ?? "").toUpperCase().replace(/[^A-Z0-9]/g, "");
    const qlIdx = clean.indexOf("QL");
    return qlIdx >= 0 ? clean.slice(qlIdx) : clean;
  };

  const getFourDigitWO = (s: any): string => {
    const clean = String(s ?? "").trim().toUpperCase();
    if (!clean) return "";
    return clean.length >= 4 ? clean.slice(-4) : clean;
  };

  const normalizeHeaderCell = (s: any): string =>
    String(s ?? "").toLowerCase().replace(/[._:\-/]+/g, " ").replace(/\s+/g, " ").trim();

  const getStatusColorClass = (st: string): string => {
    const s = String(st || "").trim().toLowerCase();
    if (!s) return "";
    if (s.includes("penyelia") || s.includes("administrator")) {
      return "bg-red-600 text-white font-semibold";
    }
    if (s.includes("packing") && s.includes("ready")) {
      return "bg-amber-400 text-black font-semibold";
    }
    if (s.includes("filling") && s.includes("ready")) {
      return "bg-yellow-300 text-black font-semibold";
    }
    if (s.includes("feeding") && s.includes("ready")) {
      return "bg-orange-200 text-black font-semibold";
    }
    if (s.includes("ld-gs") || s.includes("mixing") || s.includes("tipping") || (s.includes("ready") && !s.includes("packing") && !s.includes("filling") && !s.includes("feeding"))) {
      return "bg-green-600 text-white font-semibold";
    }
    if (s.includes("in process") || (s.includes("filling") && s.includes("process"))) {
      return "bg-gray-300 text-gray-900 font-semibold";
    }
    if (s.includes("complete in packing") || (s.includes("complete") && s.includes("packing"))) {
      return "bg-white text-gray-900 border border-gray-300";
    }
    if (s.includes("complete")) {
      return "bg-red-600 text-white font-semibold";
    }
    return "bg-[#e2efda] text-gray-800";
  };

  const applyCekBautToStateISM = (
    currentState: { batches: BatchItem[] }[],
    cekEventsList: CekBautEvent[]
  ) => {
    const win = shiftWindow();
    return applyCekBaut<BatchItem>(currentState, BLOCKS.map(b => b.name), cekEventsList, {
      shift,
      windowStart: win.start,
      windowEnd: win.end,
    });
  };

  const tarikCSR = async (): Promise<boolean> => {
    setMsg(`Menarik CSR ONLINE 1.0 (PIVOT PROSES) untuk ${tanggal} Shift ${shift}...`);
    try {
      const res = await fetch('/api/fetch-csr');
      if (!res.ok) {
        let errDetail = `HTTP ${res.status}`;
        try {
          const errJson = await res.json();
          if (errJson?.error) errDetail = errJson.error;
        } catch {
          // ignore non-JSON error body
        }
        throw new Error(errDetail);
      }
      const pivotCount = Number(res.headers.get('X-CSR-Pivot-Count') || 0);
      const text = await res.text();
      const rows = parseCSV(text);
      const win = shiftWindow();
      const perMesin: Record<string, { jam: Date; wo: string; batch: string; item: string }[]> = {};
      let mesin = "";

      rows.slice(1).forEach(r => {
        if (r[0] && r[0].trim()) mesin = mapMesinCSR(r[0]);
        const jam = parseJamPasang(r[1]);
        const wo = (r[2] || "").trim();
        const batch = (r[3] || "").trim();
        const item = (r[4] || "").trim();
        if (!mesin || !jam || (!wo && !batch)) return;
        if (!perMesin[mesin]) perMesin[mesin] = [];
        perMesin[mesin].push({ jam, wo, batch, item });
      });

      perMesinRef.current = perMesin;

      const isMondayShift1 = win.start.getDay() === 1 && shift === "1";
      const lookbackHours = isMondayShift1 ? 168 : 48;

      let total = 0, onCount = 0;
      const updatedState = BLOCKS.map((b, bi) => {
        // Blok proper REPORT SHIFT (FORMING KORSCH, PACKING TABLET
        // SWEETENER, PACKING OMAG) tidak diisi dari CSR; barisnya dari
        // ISM_Proper lewat Tarik Runtime. Tarik CSR saja sesudah Tarik
        // Runtime tidak boleh membangun ulangnya dari counter Infoshift
        // (COUNTER TABLET kosong, TOTAL RUNTIME TABLET = Jumlah_SDM, runtime KORSCH menit) — pertahankan
        // baris yang sudah tertarik untuk tanggal+shift yang sama, dan
        // kosongkan bila tanggal+shift-nya beda (data basi).
        if (activeMenu === 'SHIFT' && EMPTY_SHIFT_BLOCKS.includes(b.name)) {
          return { batches: [] };
        }
        if (activeMenu === 'SHIFT' && PROPER_SHIFT_BLOCKS.includes(b.name)) {
          return properKeyRef.current === `${tanggal}|${shift}`
            ? (stateRef.current[bi] || { batches: [] })
            : { batches: [] };
        }
        const list = (perMesin[b.name] || []).sort((a, c) => a.jam.getTime() - c.jam.getTime());
        const before = list.filter(x => x.jam < win.start && x.jam >= new Date(win.start.getTime() - lookbackHours * 3600 * 1000));
        const during = list.filter(x => x.jam >= win.start && x.jam < win.end);
        const picked: { jam: Date; wo: string; batch: string; item: string; isCarryOver: boolean }[] = [];
        if (before.length > 0) {
          picked.push({ ...before[before.length - 1], isCarryOver: true });
        }
        during.forEach(x => {
          if (!picked.some(p => p.wo === x.wo && p.batch === x.batch)) {
            picked.push({ ...x, isCarryOver: false });
          }
        });
        if (picked.length === 0 && list.length > 0) {
          const dParts = tanggal.split("-").map(Number);
          const targetDayStart = new Date(dParts[0], dParts[1] - 1, dParts[2], 0, 0, 0);
          const targetDayEnd = new Date(dParts[0], dParts[1] - 1, dParts[2], 23, 59, 59);
          const sameDayList = list.filter(x => x.jam >= targetDayStart && x.jam <= targetDayEnd);
          const sourceList = sameDayList.length > 0 ? sameDayList : [list[list.length - 1]];
          sourceList.forEach(x => {
            if (!picked.some(p => p.wo === x.wo && p.batch === x.batch)) {
              picked.push({ ...x, isCarryOver: false });
            }
          });
        }

        const batches = picked.map(x => ({
          wo: x.wo,
          batch: x.batch,
          item: x.item,
          cek: activeMenu === 'SHIFT' ? x.item : "",
          status: statusMapRef.current[normalizeWO(x.wo)] || "",
          counter: counterMapRef.current[normalizeBatchKey(x.batch)] || "",
          runtime: runtimeFor(x.batch, x.wo, b.name),
          jumlahBox: "",
          ket: "",
          isCarryOver: x.isCarryOver
        }));
        total += picked.length;
        if (picked.length) onCount++;
        return { batches };
      });

      let newState = updatedState;
      if (activeMenu === 'ISM') {
        const resCek = applyCekBautToStateISM(updatedState, cekEventsRef.current);
        newState = resCek.newState;
      }
      while (newState.length < BLOCKS_SHIFT.length) newState.push({ batches: [] });

      stateRef.current = newState;
      setState(newState);
      setMsg(
        `CSR ONLINE 1.0 berhasil ditarik: ${total} batch dari ${onCount} mesin ON untuk Tanggal ${tanggal} Shift ${shift}` +
        `${isMondayShift1 ? " (mode Senin Shift 1)" : ""} (${pivotCount} baris terbaca).`
      );
      return true;
    } catch (e: any) {
      setMsg(`Tarik CSR gagal: ${e.message}.`);
      return false;
    }
  };

  // Baca workbook fOrBa lalu isi CEK BAUT dengan mencocokkan nomer batch
  // fOrBa ke nomer batch WO CSR yang sudah ada di tabel laporan.
  const prosesFOrBa = (buf: ArrayBuffer, sumber: string): boolean => {
    const events = parseFOrBaWorkbook(buf);
    if (!events.length) {
      throw new Error(
        "tidak ada baris cek baut yang terbaca. Pastikan file fOrBa.xlsx berisi sheet cek baut " +
        "dengan kolom Timestamp, Forms, Mesin, dan Batch."
      );
    }
    cekEventsRef.current = events;
    const { newState, terisi, total, belum } = applyCekBautToStateISM(stateRef.current, events);
    stateRef.current = newState;
    setState(newState);
    let pesan = `Cek baut terbaca dari ${sumber}: ${events.length} baris fOrBa, ` +
      `${terisi} dari ${total} batch WO CSR terisi mengikuti data fOrBa.`;
    if (total === 0) {
      pesan += "\nTabel laporan masih kosong, data fOrBa disimpan. Tarik CSR berikutnya, " +
        "kolom CEK BAUT otomatis terisi dari data ini.";
    } else if (belum.length) {
      const tampil = belum.slice(0, 12).join(", ");
      pesan += `\nBelum ketemu di fOrBa (${belum.length}): ${tampil}` +
        (belum.length > 12 ? `, dan ${belum.length - 12} lainnya.` : ".");
    }
    addMsg(pesan);
    return true;
  };

  const tarikFOrBa = async (opts?: { skipSync?: boolean }): Promise<boolean> => {
    if (!opts?.skipSync) await mintaSinkron('forba');
    addMsg("Menarik cek baut dari link fOrBa SharePoint...");
    try {
      const res = await fetch('/api/fetch-forba', { cache: 'no-store' });
      if (!res.ok) {
        let errDetail = `HTTP ${res.status}`;
        try {
          const errJson = await res.json();
          if (errJson?.error) errDetail = errJson.error;
        } catch {
          // ignore non-JSON error body
        }
        throw new Error(errDetail);
      }
      const buf = await res.arrayBuffer();
      const sumber = res.headers.get('X-Forba-Source') === 'sharepoint-live'
        ? "fOrBa SharePoint live"
        : "fOrBa (SharePoint minta login, memakai data sinkronisasi terakhir)";
      return prosesFOrBa(buf, sumber);
    } catch (e: any) {
      addMsg(`Tarik fOrBa gagal: ${e.message}`);
      return false;
    }
  };

  // Tarik runtime ISM_Proper (mirror hasil sinkronisasi SharePoint).
  const tarikRuntime = async (opts?: { skipSync?: boolean }): Promise<boolean> => {
    if (!opts?.skipSync) await mintaSinkron('runtime');
    try {
      const res = await fetch('/api/fetch-runtime', { cache: 'no-store' });
      if (!res.ok) {
        let errDetail = `HTTP ${res.status}`;
        try {
          const errJson = await res.json();
          if (errJson?.error) errDetail = errJson.error;
        } catch { /* abaikan body non-JSON */ }
        throw new Error(errDetail);
      }
      const buf = await res.arrayBuffer();
      const wb = XLSX.read(buf, { type: "array", cellDates: true });
      const map: Record<string, string> = {};
      let rows = 0;
      // Ifan (30 Des 2026): FORMING KORSCH, PACKING TABLET SWEETENER,
      // dan PACKING OMAG di REPORT SHIFT diisi dari ISM_Proper langsung:
      // NO WO = No. WO, NO BATCH = No Batch, ITEM = Nama Produk,
      // TOTAL RUNTIME tarikan per No WO/No BATCH. Tanpa baris ini blok
      // PACKING OMAG selalu kosong sehingga runtime-nya tidak tertarik.
      const properBlocks = ["FORMING KORSCH", "PACKING TABLET SWEETENER"];
      const properRows: Record<string, { wo: string; batch: string; item: string; runtimeMin: string; jumlahSdm: string; jumlahBoxPacking: string }[]> = {};
      // CPF6L/CPF10L di ISM_Proper: baris detail membawa Tanggal+Shift
      // (runtime kosong), baris ringkasan per No. WO membawa Durasi
      // (Runtime) tanpa tanggal/shift. Keduanya dicocokkan per WO.
      const cpfDetailWO = new Set<string>();
      const packingDetailWO = new Set<string>();
      const packingRuntimeRows: { block: string; wo: string; batch: string; value: number; dated: boolean }[] = [];
      const cpfRuntimeRows: { sheet: string; wo: string; runtime: string; dated: boolean }[] = [];
      const cpfDateShiftMatch = (rowTanggalRaw: any, rowShift: string): boolean => {
        const shNum = String(rowShift || "").match(/\d+/);
        if (!shNum || Number(shNum[0]) !== Number(shift)) return false;
        const d = parseJamPasang(rowTanggalRaw);
        const pp = tanggal.split("-").map(Number);
        return !!d && d.getFullYear() === pp[0] && d.getMonth() + 1 === pp[1] && d.getDate() === pp[2];
      };
      wb.SheetNames.forEach(sn => {
        const data = XLSX.utils.sheet_to_json<any[]>(wb.Sheets[sn], { header: 1, raw: true, defval: "" });
        let headerIdx = -1, batchCol = -1, woCol = -1, runtimeCol = -1, mesinCol = -1, produkCol = -1, sheetCol = -1, tanggalCol = -1, shiftCol = -1, sdmCol = -1, boxCol = -1, jamCol = -1;
        for (let i = 0; i < data.length; i++) {
          const cells = (data[i] || []).map(normalizeHeaderCell);
          // Koreksi Ifan (30 Des 2026): runtime FORMING KORSCH dari kolom
          // "Durasi (Runtime)" ISM_Proper sheet CPT_Forming, bukan
          // "Total Runtime". Mirror membawa nilai kolom itu untuk CPT_Forming.
          let r = cells.findIndex(c => c === "durasi runtime" || (c.includes("durasi") && c.includes("runtime")));
          if (r < 0) r = cells.findIndex(c => c === "total runtime");
          if (r < 0) r = cells.findIndex(c => c.includes("runtime") || c.includes("run time") || c.includes("jam jalan") || c.includes("waktu jalan"));
          const b = cells.findIndex(c => c.includes("batch"));
          const w = cells.findIndex(c => c === "no wo" || c === "no wo by csr" || c.includes("wo"));
          const mc = cells.findIndex(c => c.includes("mesin") || c.includes("machine"));
          const pc = cells.findIndex(c => c === "nama produk" || c.includes("nama produk") || c === "produk" || c === "item");
          const sc = cells.findIndex(c => c === "sheet");
          const tc = cells.findIndex(c => c === "tanggal" || c === "date" || c === "tgl" || c.includes("tanggal"));
          const shc = cells.findIndex(c => c === "shift" || c.split(" ").includes("shift"));
          // Jumlah_SDM ISM_Proper: TOTAL RUNTIME PACKING TABLET
          // SWEETENER (COUNTER-nya dikosongkan) dan COUNTER PACKING
          // OMAG baris tanggal+shift terpilih.
          const sdc = cells.findIndex(c => c === "jumlah sdm" || c.split(" ").includes("sdm"));
          // Jumlah Box Packing ISM_Proper: TOTAL RUNTIME PACKING OMAG.
          const bxc = cells.findIndex(c => c === "jumlah box packing" || (c.split(" ").includes("box") && c.split(" ").includes("packing")));
          // Jam Selesai kegiatan (mirror ISM_Proper): batas tarikan
          // TOTAL RUNTIME PACKING TABLET SWEETENER shift 1 pas sampai
          // 14:00:00 (Ifan 30 Des 2026).
          const jc = cells.findIndex(c => c === "jam selesai" || c === "waktu selesai");
          if ((r >= 0 || pc >= 0) && (b >= 0 || w >= 0)) { headerIdx = i; runtimeCol = r; batchCol = b; woCol = w; mesinCol = mc; produkCol = pc; sheetCol = sc; tanggalCol = tc; shiftCol = shc; sdmCol = sdc; boxCol = bxc; jamCol = jc; break; }
        }
        if (headerIdx < 0) return;
        data.slice(headerIdx + 1).forEach(row => {
          const wo = woCol >= 0 ? String(row[woCol] ?? "").trim() : "";
          const batch = batchCol >= 0 ? String(row[batchCol] ?? "").trim() : "";
          const item = produkCol >= 0 ? String(row[produkCol] ?? "").trim() : "";
          const mesin = mesinCol >= 0 ? String(row[mesinCol] ?? "").trim() : "";
          const sheetName = sheetCol >= 0 ? String(row[sheetCol] ?? "").trim() : "";
          const rowTanggalRaw = tanggalCol >= 0 ? row[tanggalCol] : "";
          const rowShift = shiftCol >= 0 ? String(row[shiftCol] ?? "").trim() : "";
          // Sheet khusus menentukan blok: baris CPT_Forming nama mesinnya
          // "Gravity Feeder" di ISM_Proper, bukan FORMING KORSCH, jadi
          // pemetaan dari nama mesin saja membuat datanya tidak masuk.
          const blockName = /^cpt[_ ]?forming$/i.test(sheetName) ? "FORMING KORSCH"
            : /^cpp[_ ]?tablet$/i.test(sheetName) ? "PACKING TABLET SWEETENER"
            : /^cpp[_ ]?omag[_ ]?v2$/i.test(sheetName) ? "PACKING OMAG"
            : mapMesinCSR(mesin || sn);
          // Kode sheet CPF_/CPP_ bukan nama mesin blok proper.
          if (properBlocks.includes(blockName) && !/^(cpf|cpp)[_ ]/i.test(mesin || sn) && (wo || batch)) {
            // Ifan (30 Des 2026): FORMING KORSCH memakai sheet CPT_Forming
            // dan PACKING TABLET SWEETENER memakai sheet CPP_TABLET di
            // ISM_Proper, disesuaikan dengan shift serta isian di web
            // (tanggal + shift yang dipilih), termasuk runtime satuan menit.
            // Mirror lama tanpa kolom Sheet/Tanggal/Shift tetap diterima
            // sampai sinkronisasi berikutnya membawa kolom itu.
            const properSheet: Record<string, RegExp> = {
              "FORMING KORSCH": /^cpt[_ ]?forming$/i,
              "PACKING TABLET SWEETENER": /^cpp[_ ]?tablet$/i,
              "PACKING OMAG": /^cpp[_ ]?omag[_ ]?v2$/i,
            };
            let accept = true;
            if (properSheet[blockName]) {
              if (!sheetName || !properSheet[blockName].test(sheetName)) accept = false;
              // Baris blok proper wajib tanggal+shift sama dengan isian
              // web dan punya No Batch. Baris ringkasan tanpa
              // tanggal/batch (mis. Jumlah Box Packing CPP OMAG_V2)
              // bukan baris blok; nilainya masuk lewat packingRuntimeRows
              // yang dicocokkan per No WO ke baris detail tanggal+shift.
              if (accept && (!batch || !cpfDateShiftMatch(rowTanggalRaw, rowShift))) accept = false;
            }
            if (accept) {
              if (!properRows[blockName]) properRows[blockName] = [];
              const list = properRows[blockName];
              const sdmRaw = sdmCol >= 0 ? row[sdmCol] : "";
              const boxRaw = boxCol >= 0 ? row[boxCol] : "";
              const boxNum = boxRaw === null || boxRaw === undefined || String(boxRaw).trim() === "" ? NaN : Number(String(boxRaw).replace(",", "."));
              // Batas shift 1 pas 14:00:00 juga untuk cadangan
              // jumlahBoxPacking baris blok PACKING TABLET SWEETENER.
              let boxPastCutoff = false;
              if (blockName === "PACKING TABLET SWEETENER" && Number(shift) === 1 && jamCol >= 0) {
                const jm = String(row[jamCol] ?? "").match(/(\d{1,2})[:.](\d{2})(?:[:.](\d{2}))?/);
                if (jm) boxPastCutoff = Number(jm[1]) * 3600 + Number(jm[2]) * 60 + Number(jm[3] || 0) > 14 * 3600;
              }
              const entry = { wo, batch, item, runtimeMin: (isRuntimeMinutesBlock(blockName) || blockName === "PACKING OMAG") && runtimeCol >= 0 ? formatRuntimeMinutes(row[runtimeCol]) : "", jumlahSdm: sdmRaw === null || sdmRaw === undefined ? "" : String(sdmRaw).trim(), jumlahBoxPacking: boxPastCutoff ? "" : isNaN(boxNum) ? String(boxRaw ?? "").trim() : (boxNum % 1 === 0 ? String(boxNum) : String(boxNum)) };
              const dup = list.findIndex(x => x.wo === wo && x.batch === batch);
              if (dup >= 0) list[dup] = entry;
              else list.push(entry);
            }
          }
          const cpfSheetRow = /^cpf6l$/i.test(sheetName) ? "CPF6L" : /^cpf10l$/i.test(sheetName) ? "CPF10L" : "";
          if (cpfSheetRow && wo && cpfDateShiftMatch(rowTanggalRaw, rowShift)) {
            cpfDetailWO.add(`${cpfSheetRow}|${normalizeWO(wo)}`);
            cpfDetailWO.add(`${cpfSheetRow}|${getFourDigitWO(normalizeWO(wo))}`);
          }
          // Runtime packing per No WO/No BATCH: TABLET dari Jumlah_SDM
          // CPP_TABLET (Ifan 30 Des 2026) pada
          // tanggal+shift terpilih saja; OMAG dari Jumlah Box Packing
          // CPP OMAG_V2, cadangan Durasi (Runtime) dalam menit.
          const packingBlock = /^cpp[_ ]?tablet$/i.test(sheetName) ? "PACKING TABLET SWEETENER"
            : /^cpp[_ ]?omag[_ ]?v2$/i.test(sheetName) ? "PACKING OMAG" : "";
          if (packingBlock && (wo || batch)) {
            const dated = cpfDateShiftMatch(rowTanggalRaw, rowShift);
            if (dated && wo) {
              packingDetailWO.add(`${packingBlock}|${normalizeWO(wo)}`);
              packingDetailWO.add(`${packingBlock}|${getFourDigitWO(normalizeWO(wo))}`);
            }
            const boxRaw2 = boxCol >= 0 ? row[boxCol] : "";
            const boxNum2 = boxRaw2 === null || boxRaw2 === undefined || String(boxRaw2).trim() === "" ? NaN : Number(String(boxRaw2).replace(",", "."));
            const sdmRaw2 = sdmCol >= 0 ? row[sdmCol] : "";
            const sdmNum2 = sdmRaw2 === null || sdmRaw2 === undefined || String(sdmRaw2).trim() === "" ? NaN : Number(String(sdmRaw2).replace(",", "."));
            const minVal = runtimeCol >= 0 ? parseFloat(formatRuntimeMinutes(row[runtimeCol])) : NaN;
            const value = packingBlock === "PACKING TABLET SWEETENER" ? sdmNum2 : (!isNaN(boxNum2) ? boxNum2 : minVal);
            // PACKING TABLET SWEETENER per shift saja (Ifan 30 Des
            // 2026): baris CPP_TABLET yang tanggal+shift-nya tidak
            // sama dengan isian web tidak masuk sama sekali, termasuk
            // baris ringkasan tanpa tanggal/shift (itu total per
            // WO/per hari, bukan per shift).
            const tabletPerShift = packingBlock !== "PACKING TABLET SWEETENER" || dated;
            // Shift 1 pas sampai 14:00:00: baris CPP_TABLET yang jam
            // selesainya lewat 14:00:00 tidak masuk TOTAL RUNTIME
            // shift 1; tepat 14:00:00 ikut. Extractor mirror sudah
            // menyaring per baris kegiatan, ini penjaga di web.
            let tabletBeforeCutoff = true;
            if (packingBlock === "PACKING TABLET SWEETENER" && Number(shift) === 1 && jamCol >= 0) {
              const jamRaw = row[jamCol];
              const jm = String(jamRaw ?? "").match(/(\d{1,2})[:.](\d{2})(?:[:.](\d{2}))?/);
              if (jm) {
                const jamSecs = Number(jm[1]) * 3600 + Number(jm[2]) * 60 + Number(jm[3] || 0);
                tabletBeforeCutoff = jamSecs <= 14 * 3600;
              }
            }
            if (tabletPerShift && tabletBeforeCutoff && !isNaN(value) && value > 0) packingRuntimeRows.push({ block: packingBlock, wo: normalizeWO(wo), batch: normalizeBatchKey(batch), value, dated });
          }
          const runtime = runtimeCol >= 0 ? formatRuntime(row[runtimeCol]) : "";
          if (!runtime) return;
          const batchKey = normalizeBatchKey(batch);
          const woKey = normalizeWO(wo);
          // CPF6L/CPF10L: hanya tanggal+shift yang dipilih di web,
          // Durasi (Runtime) dijumlahkan per No. WO (beberapa baris
          // kegiatan per WO), kunci khusus supaya tidak tertukar grup.
          if (cpfSheetRow) {
            if (!woKey) return;
            cpfRuntimeRows.push({ sheet: cpfSheetRow, wo: woKey, runtime, dated: cpfDateShiftMatch(rowTanggalRaw, rowShift) });
            return;
          }
          // Baris CPP_TABLET tidak masuk peta runtime generik per
          // batch/WO: PACKING TABLET SWEETENER hanya dibaca per
          // shift lewat kunci WO+BATCH di atas.
          if (/^cpp[_ ]?tablet$/i.test(sheetName)) return;
          const group = runtimeGroup(mesin || sn);
          if (batchKey && group) map[batchKey + "|" + group] = runtime;
          else if (batchKey) map[batchKey] = runtime;
          if (woKey) { map["WO:" + woKey] = runtime; map["WO:" + getFourDigitWO(woKey)] = runtime; }
          if (batchKey || woKey) rows++;
        });
      });
      // Runtime CPF diterima bila barisnya sendiri tanggal+shift cocok,
      // atau No. WO-nya ada di baris detail CPF tanggal+shift terpilih.
      cpfRuntimeRows.forEach(r => {
        if (!r.dated && !cpfDetailWO.has(`${r.sheet}|${r.wo}`) && !cpfDetailWO.has(`${r.sheet}|${getFourDigitWO(r.wo)}`)) return;
        const add = (key: string) => {
          const prev = parseFloat(map[key] || "0");
          const total = (isNaN(prev) ? 0 : prev) + parseFloat(r.runtime);
          map[key] = total % 1 === 0 ? String(total) : total.toFixed(2);
        };
        add(`CPF:${r.sheet}|WO:${r.wo}`);
        const four = getFourDigitWO(r.wo);
        if (four !== r.wo) add(`CPF:${r.sheet}|WO:${four}`);
        rows++;
      });
      packingRuntimeRows.forEach(r => {
        if (!r.dated && r.wo && !packingDetailWO.has(`${r.block}|${r.wo}`) && !packingDetailWO.has(`${r.block}|${getFourDigitWO(r.wo)}`)) return;
        const addPack = (key: string) => {
          const prev = parseFloat(map[key] || "0");
          map[key] = String((isNaN(prev) ? 0 : prev) + r.value);
        };
        if (r.wo && r.batch) addPack(`PACK:${r.block}|WO:${r.wo}|BATCH:${r.batch}`);
        // PACKING TABLET SWEETENER per shift saja: tanpa kunci
        // WO-saja/BATCH-saja, supaya batch lain dengan WO yang sama
        // pada shift itu (atau batch sama di shift lain) tidak
        // ikut terjumlah ke baris ini.
        if (r.block !== "PACKING TABLET SWEETENER") {
          if (r.wo) addPack(`PACK:${r.block}|WO:${r.wo}`);
          if (r.batch) addPack(`PACK:${r.block}|BATCH:${r.batch}`);
        }
        rows++;
      });
      runtimeMapRef.current = map;
      let filled = 0;
      let properFilled = 0;
      const updatedState = stateRef.current.map((block, bi) => {
        const blockName = BLOCKS[bi]?.name || "";
        if (activeMenu === 'SHIFT' && EMPTY_SHIFT_BLOCKS.includes(blockName)) {
          return { batches: [] };
        }
        // Blok proper: ganti isi blok dengan baris ISM_Proper terbaru
        // (maksimal sejumlah slot blok), counter/runtime tetap dicocokkan.
        if (activeMenu === 'SHIFT' && properRows[blockName]?.length) {
          const picked = properRows[blockName].slice(-BLOCKS[bi].slots);
          properFilled += picked.length;
          return {
            batches: picked.map(x => ({
              wo: x.wo,
              batch: x.batch,
              item: x.item,
              cek: x.item,
              status: "",
              // COUNTER PACKING TABLET SWEETENER dikosongkan (Ifan
              // 30 Des 2026); COUNTER PACKING OMAG = Jumlah_SDM
              // ISM_Proper; blok proper lain counter Infoshift.
              counter: blockName === "PACKING TABLET SWEETENER" ? "" : blockName === "PACKING OMAG" ? x.jumlahSdm : (counterMapRef.current[normalizeBatchKey(x.batch)] || ""),
              // TOTAL RUNTIME PACKING TABLET = Jumlah_SDM CPP_TABLET
              // per shift terpilih; PACKING OMAG dari Jumlah Box
              // Packing. Dibulatkan di displayRuntime (tidak dibagi
              // 60, kosong bila Jumlah_SDM belum terisi).
              runtime: blockName === "PACKING TABLET SWEETENER" ? (runtimeFor(x.batch, x.wo, blockName) || x.jumlahSdm) : blockName === "PACKING OMAG" ? (runtimeFor(x.batch, x.wo, blockName) || x.jumlahBoxPacking || x.runtimeMin) : (x.runtimeMin || (isRuntimeMinutesBlock(blockName) ? "" : runtimeFor(x.batch, x.wo, blockName))),
              // JUMLAH BOX (Ifan 30 Des 2026): kolom di samping TOTAL
              // RUNTIME; PACKING TABLET SWEETENER dari Jumlah Box
              // Packing ISM_Proper sheet CPP_TABLET per shift terpilih.
              jumlahBox: blockName === "PACKING TABLET SWEETENER" ? x.jumlahBoxPacking : "",
              ket: "",
              isCarryOver: false,
            })),
          };
        }
        // Blok proper per tanggal+shift saja: bila ISM_Proper tidak
        // ada baris untuk tanggal+shift terpilih, bloknya dikosongkan,
        // jangan membawa baris/nilai tanggal atau shift sebelumnya
        // seolah data tanggal baru.
        if (activeMenu === 'SHIFT' && PROPER_SHIFT_BLOCKS.includes(blockName)) {
          return { batches: [] };
        }
        return {
          batches: block.batches.map(bt => {
            const runtime = runtimeFor(bt.batch, bt.wo, blockName) ||
              ((blockName === "PACKING TABLET SWEETENER" || blockName === "PACKING OMAG") ? bt.runtime : "");
            // Infoshift Fillpack tidak ada untuk 6/10 Line ini:
            // COUNTER dikosongkan, runtime dari CPF6L/CPF10L.
            const noInfoshift = !!cpfSheetFor(blockName) && infoshiftUploadedRef.current &&
              !counterMapRef.current[normalizeBatchKey(bt.batch)];
            const counter = noInfoshift ? "" : bt.counter;
            if (runtime && !String(counter || "").trim()) filled++;
            return { ...bt, counter, runtime };
          }),
        };
      });
      if (activeMenu === 'SHIFT') properKeyRef.current = `${tanggal}|${shift}`;
      stateRef.current = updatedState;
      setState(updatedState);
      addMsg(`Runtime ISM_Proper terbaca: ${rows} baris, ${filled} batch tanpa counter terisi runtime-nya.` +
        (properFilled ? ` FORMING KORSCH/PACKING TABLET SWEETENER terisi ${properFilled} baris dari ISM_Proper (No. WO, No Batch, Nama Produk, TOTAL RUNTIME per No WO/No BATCH).` : ""));
      return true;
    } catch (e: any) {
      addMsg(`Tarik runtime ISM_Proper gagal: ${e.message}`);
      return false;
    }
  };

  const handlePortalFileUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const files = e.target.files;
    if (!files || !files.length) return;
    const file = files[0];
    setIsLoading(true);
    const label = activeMenu === 'ISM' ? 'Report Portal (Status)' : 'Report Infoshift Fillpack (Counter)';
    setMsg(`Memproses file ${file.name} untuk ${label}...`);

    try {
      const data = await file.arrayBuffer();
      const wb = XLSX.read(data, { type: "array", cellDates: true });
      let foundRows = 0;
      const statusMap: Record<string, string> = {};
      const counterMap: Record<string, string> = {};

      wb.SheetNames.forEach(sn => {
        const rows = XLSX.utils.sheet_to_json<any[]>(wb.Sheets[sn], { header: 1, raw: true, defval: "" });
        let headerIdx = -1;
        let woCol = -1;
        let batchCol = -1;
        let statusCol = -1;
        let counterCol = -1;

        for (let i = 0; i < rows.length; i++) {
          const cells = (rows[i] || []).map(normalizeHeaderCell);
          const w = cells.findIndex(
            c => c === "no wo" || c === "wo number" || c === "wo no" || c === "nomor wo" || c === "no wo by csr" || c.includes("wo")
          );
          let s = cells.findIndex(
            c => c === "nama status" || c === "status name" || c === "statusname" || c === "status"
          );
          const bIdx = cells.findIndex(c => c.includes("batch"));
          // Counter diambil dari kolom Qty Counter/Batch.
          let cIdx = cells.findIndex(c => c === "qty counter batch");
          if (cIdx < 0) cIdx = cells.findIndex(c => c.includes("qty counter"));
          if (cIdx < 0) cIdx = cells.findIndex(c => c.includes("counter"));
          if (cIdx < 0) cIdx = cells.findIndex(c => c.includes("count") || c.includes("hasil") || c.includes("qty"));
          if (activeMenu === 'ISM' ? (w >= 0 && s >= 0) : (bIdx >= 0 && cIdx >= 0)) {
            headerIdx = i;
            woCol = w;
            batchCol = bIdx;
            statusCol = s;
            counterCol = cIdx;
            break;
          }
        }

        if (headerIdx < 0 && rows.length > 0) {
          headerIdx = 0;
          const cells = (rows[0] || []).map(normalizeHeaderCell);
          woCol = cells.findIndex(c => c.includes("wo"));
          batchCol = cells.findIndex(c => c.includes("batch"));
          statusCol = cells.findIndex(c => c.includes("status") || c.includes("nama"));
          counterCol = cells.findIndex(c => c.includes("qty counter"));
          if (counterCol < 0) counterCol = cells.findIndex(c => c.includes("counter") || c.includes("count") || c.includes("qty"));
          if (woCol < 0) woCol = 0;
          if (activeMenu === 'ISM' && statusCol < 0) statusCol = 1;
          if (activeMenu === 'SHIFT' && counterCol < 0) counterCol = 1;
        }

        if (headerIdx < 0) return;

        rows.slice(headerIdx + 1).forEach(r => {
          if (activeMenu === 'ISM') {
            const woKey = normalizeWO(r[woCol]);
            if (!woKey) return;
            const statusVal = statusCol >= 0 ? String(r[statusCol] ?? "").trim().replace(/\s+/g, " ") : "";
            if (statusVal) {
              statusMap[woKey] = statusVal;
              foundRows++;
            }
          } else {
            // Counter dicocokkan dengan nomer batch, bukan No WO.
            const batchKey = batchCol >= 0 ? normalizeBatchKey(r[batchCol]) : "";
            if (!batchKey) return;
            const counterVal = counterCol >= 0 ? String(r[counterCol] ?? "").trim() : "";
            if (counterVal) {
              counterMap[batchKey] = counterVal;
              foundRows++;
            }
          }
        });
      });

      let matched = 0;
      if (activeMenu === 'ISM') {
        statusMapRef.current = { ...statusMapRef.current, ...statusMap };
      } else {
        // File Infoshift terbaru jadi patokan: batch yang tidak ada
        // counter-nya di file ini counter-nya dikosongkan.
        counterMapRef.current = counterMap;
        infoshiftUploadedRef.current = true;
      }

      const updatedState = stateRef.current.map((block, bi) => ({
        // Blok proper REPORT SHIFT barisnya dari ISM_Proper; upload
        // Infoshift tidak menimpa COUNTER/runtime-nya (COUNTER TABLET
        // kosong, TOTAL RUNTIME TABLET Jumlah_SDM), Tarik Runtime sesudah
        // upload mengisi ulang per tanggal+shift.
        batches: activeMenu === 'SHIFT' && EMPTY_SHIFT_BLOCKS.includes(BLOCKS[bi]?.name || "") ? [] : activeMenu === 'SHIFT' && PROPER_SHIFT_BLOCKS.includes(BLOCKS[bi]?.name || "") ? block.batches : block.batches.map(bt => {
          if (activeMenu === 'ISM') {
            const key = normalizeWO(bt.wo);
            if (key && statusMap[key]) {
              matched++;
              return { ...bt, status: statusMap[key] };
            }
          } else {
            const key = normalizeBatchKey(bt.batch);
            if (key && counterMap[key]) {
              matched++;
              return { ...bt, counter: counterMap[key] };
            }
            // Tidak ada counter dari Infoshift Fillpack: kosongkan counter,
            // TOTAL RUNTIME nanti diisi dari ISM_Proper (CPF6L/CPF10L
            // untuk 6 LINE C01-C19 / 10 LINE 1-4, cocok WO BY CSR = No. WO).
            if (key || cpfSheetFor(BLOCKS[bi]?.name || "")) return { ...bt, counter: "" };
          }
          return bt;
        }),
      }));

      let newState = updatedState;
      if (activeMenu === 'ISM') {
        const resCek = applyCekBautToStateISM(updatedState, cekEventsRef.current);
        newState = resCek.newState;
      }

      stateRef.current = newState;
      setState(newState);
      setMsg(`File ${file.name} berhasil diunggah: ${foundRows} baris data dibaca, ${matched} ${activeMenu === 'ISM' ? 'No WO' : 'nomer batch'} cocok terisi (${activeMenu === 'ISM' ? 'Status Report Portal' : 'Counter Infoshift Fillpack dari Qty Counter/Batch; batch tanpa counter dikosongkan, runtime-nya dari ISM_Proper'}).`);
      if (activeMenu === 'SHIFT') await tarikRuntime({ skipSync: true });
    } catch (err: any) {
      setMsg(`Gagal memproses file: ${err.message}`);
    } finally {
      setIsLoading(false);
      if (fileInputRef.current) fileInputRef.current.value = "";
    }
  };

  const tarikSemua = async () => {
    setIsLoading(true);
    setMsg("Memulai penarikan data dari CSR Google Sheets...");
    const a = await tarikCSR();
    // Sinkronkan dulu mirror fOrBa+runtime dari SharePoint, baru tarik.
    await mintaSinkron('all');
    let b = true;
    if (activeMenu === 'ISM') {
      b = await tarikFOrBa({ skipSync: true });
    } else if (activeMenu === 'SHIFT') {
      b = await tarikRuntime({ skipSync: true });
    }
    setIsLoading(false);
    addMsg(`Penarikan Selesai: CSR ${a ? 'berhasil' : 'gagal'}${activeMenu === 'ISM' ? `, fOrBa ${b ? 'berhasil' : 'gagal'}` : `, runtime ISM_Proper ${b ? 'berhasil' : 'gagal'}`}.`);
  };

  const handleEdit = (blockIdx: number, batchIdx: number, field: keyof BatchItem, val: string) => {
    setState(prev => {
      const copy = [...prev];
      const batches = [...copy[blockIdx].batches];
      while (batches.length <= batchIdx) {
        batches.push({ wo: "", batch: "", item: "", cek: "", status: "", counter: "", runtime: "", jumlahBox: "", ket: "", isCarryOver: false });
      }
      batches[batchIdx] = { ...batches[batchIdx], [field]: val };
      copy[blockIdx] = { batches };
      stateRef.current = copy;
      return copy;
    });
  };

  // Susun tabel laporan (dipakai Download Excel dan Salin Tabel supaya
  // hasil copas sama persis dengan file Excel-nya).
  const buildReportAoa = () => {
    const p = tanggal.split("-");
    const tglDate = new Date(+p[0], +p[1] - 1, +p[2]);
    const shiftNum = Number(shift);
    const aoa: any[][] = [];
    aoa[0] = ["TANGGAL", tglDate];
    aoa[1] = ["SHIFT", shiftNum];
    aoa[2] = ["PENANGGUNG JAWAB", pj];
    aoa[3] = [];

    if (activeMenu === 'ISM') {
      aoa[4] = ["MESIN", "STATUS MESIN \nON/OFF", "NO WO BY CSR", "NO BATCH", "CEK BAUT AWAL SHIFT ATAU GANTI BATCH", "STATUS REPORT PORTAL"];
    } else {
      // Ifan (30 Des 2026): download Excel REPORT SHIFT kolom
      // COUNTER disembunyikan, di samping TOTAL RUNTIME ditambah
      // 2 kolom kosong, lalu kolom JUMLAH BOX.
      aoa[4] = ["MESIN", "NO WO BY CSR", "NO BATCH", "ITEM", "TOTAL RUNTIME", "", "", "JUMLAH BOX"];
    }

    const merges: XLSX.Range[] = [];

    // Batch melebihi slot blok (mis. 6 batch di blok 5 baris) tidak
    // boleh menimpa baris blok berikutnya: blok sesudahnya digeser
    // turun sejumlah kelebihan baris, sama seperti preview yang
    // menampilkan semua batch.
    let extraRows = 0;
    BLOCKS.forEach((b, i) => {
      const batches = state[i].batches;
      const rows = Math.max(b.slots, batches.length);
      const start = b.start + extraRows;
      extraRows += rows - b.slots;
      const st = b.defaultStatus || (batches.length ? "ON" : "OFF");

      if (activeMenu === 'ISM') {
        merges.push({ s: { r: start - 1, c: 0 }, e: { r: start + rows - 2, c: 0 } });
        merges.push({ s: { r: start - 1, c: 1 }, e: { r: start + rows - 2, c: 1 } });
      } else {
        merges.push({ s: { r: start - 1, c: 0 }, e: { r: start + rows - 2, c: 0 } });
      }

      for (let r = 0; r < rows; r++) {
        const bt = batches[r];
        const hasData = bt && (String(bt.wo || "").trim() !== "" || String(bt.batch || "").trim() !== "" || String(bt.status || "").trim() !== "" || String(bt.counter || "").trim() !== "");
        const woDisplay = hasData ? (activeMenu === 'SHIFT' ? getFourDigitWO(bt.wo) : bt.wo) : "";
        if (activeMenu === 'ISM') {
          aoa[start + r - 1] = [
            r === 0 ? b.name : "",
            r === 0 ? st : "",
            woDisplay,
            hasData ? bt.batch : "",
            hasData ? bt.cek : "",
            hasData ? bt.status : ""
          ];
        } else {
          // Ifan (30 Des 2026): kolom COUNTER disembunyikan pada
          // download Excel REPORT SHIFT; di samping TOTAL RUNTIME
          // ada 2 kolom kosong, lalu JUMLAH BOX (PACKING TABLET
          // SWEETENER dari Jumlah Box Packing ISM_Proper).
          aoa[start + r - 1] = [
            r === 0 ? b.name : "",
            woDisplay,
            hasData ? bt.batch : "",
            hasData ? bt.item : "",
            hasData ? displayRuntime(b.name, bt) : "",
            "",
            "",
            hasData && b.name === "PACKING TABLET SWEETENER" ? (bt.jumlahBox || "") : ""
          ];
        }
      }
    });

    return { aoa, merges, p };
  };

  // --- Salin langsung dari tabel preview ---
  // Ifan (30 Des 2026): bukan tombol, tapi seleksi sel/baris di
  // tabel webnya lalu Ctrl+C, paste rapi ke Excel. Sel tabel berupa
  // <input> sehingga seleksi teks biasa tidak menyalin nilainya;
  // karena itu seleksi dibuat ala spreadsheet (seret = pilih rentang
  // sel, klik satu sel = edit seperti biasa, Shift+klik = perluas,
  // Ctrl+A saat tabel terfokus = pilih semua).
  const blockRows = (i: number) => Math.max(BLOCKS[i].slots, state[i].batches.length);
  const gridRowOf = (i: number, r: number) =>
    5 + BLOCKS.slice(0, i).reduce((sum, _b, j) => sum + blockRows(j), 0) + r;
  const gridCols = activeMenu === 'ISM' ? 7 : 8;

  // Isi tabel persis seperti yang tampil di preview (baris 0 header,
  // 1-3 TANGGAL/SHIFT/PENANGGUNG JAWAB, 4 kosong, lalu blok mesin;
  // nama mesin/status diulang tiap baris supaya paste tetap rapi).
  const buildVisibleGrid = (): string[][] => {
    const grid: string[][] = [];
    grid.push(activeMenu === 'ISM'
      ? ["Baris", "MESIN", "STATUS MESIN", "NO WO BY CSR", "NO BATCH", "CEK BAUT (AWAL SHIFT / GANTI BATCH)", "STATUS REPORT PORTAL"]
      : ["Baris", "MESIN", "NO WO BY CSR", "NO BATCH", "ITEM", "COUNTER", "TOTAL RUNTIME", "JUMLAH BOX"]);
    const meta = (label: string, value: string) => {
      const row = Array(gridCols).fill("");
      row[1] = label;
      row[activeMenu === 'ISM' ? 3 : 2] = value;
      return row;
    };
    grid.push(["1", ...meta("TANGGAL", tanggal).slice(1)]);
    grid.push(["2", ...meta("SHIFT", shift).slice(1)]);
    grid.push(["3", ...meta("PENANGGUNG JAWAB", pj).slice(1)]);
    grid.push(Array(gridCols).fill(""));
    BLOCKS.forEach((b, i) => {
      const batches = state[i].batches;
      const status = b.defaultStatus || (batches.length ? "ON" : "OFF");
      for (let r = 0; r < blockRows(i); r++) {
        const bt = batches[r] || { wo: "", batch: "", item: "", cek: "", status: "", counter: "", runtime: "", jumlahBox: "", ket: "", isCarryOver: false };
        const woDisplay = activeMenu === 'SHIFT' ? getFourDigitWO(bt.wo) : bt.wo;
        grid.push(activeMenu === 'ISM'
          ? [String(b.start + r), b.name, status, woDisplay, bt.batch, bt.cek, bt.status]
          : [String(b.start + r), b.name, woDisplay, bt.batch, bt.item, bt.counter,
             displayRuntime(b.name, bt),
             b.name === "PACKING TABLET SWEETENER" ? (bt.jumlahBox || "") : ""]);
      }
    });
    return grid;
  };

  const selStyle = (r1: number, c1: number, r2 = r1, c2 = c1) => {
    if (!sel) return undefined;
    const hit = r2 >= Math.min(sel.a.r, sel.b.r) && r1 <= Math.max(sel.a.r, sel.b.r) &&
      c2 >= Math.min(sel.a.c, sel.b.c) && c1 <= Math.max(sel.a.c, sel.b.c);
    return hit ? { backgroundColor: "#bfdbfe" } : undefined;
  };

  // Seret seleksi dibuat halus (30 Des 2026, Ifan: "kurang smooth"):
  // selama seret TIDAK ada setState/re-render tabel dan tidak ada
  // pengukuran layout per gerakan mouse. Batas baris/kolom diukur
  // sekali saat mousedown, gerakan mouse diproses per frame
  // (requestAnimationFrame), sorotan digambar satu overlay yang
  // digeser langsung lewat DOM. State seleksi baru diset sekali
  // saat mouse dilepas (untuk Ctrl+C). Listener dipasang di window
  // supaya seret keluar tabel tidak putus, plus auto-scroll halus
  // saat kursor dekat tepi atas/bawah layar.
  const measureGrid = () => {
    const table = tableRef.current;
    if (!table || !table.rows.length) return null;
    const rows = Array.from(table.rows).map(tr => ({ top: tr.offsetTop, bottom: tr.offsetTop + tr.offsetHeight }));
    const cols = Array.from(table.rows[0].cells).map(td => ({ left: td.offsetLeft, right: td.offsetLeft + td.offsetWidth }));
    return { rows, cols };
  };

  const posFromPoint = (x: number, y: number) => {
    const drag = dragSelRef.current;
    const table = tableRef.current;
    if (!drag || !table) return null;
    const rect = table.getBoundingClientRect();
    const px = x - rect.left, py = y - rect.top;
    let r = drag.rows.length - 1;
    for (let i = 0; i < drag.rows.length; i++) if (py < drag.rows[i].bottom) { r = i; break; }
    let c = drag.cols.length - 1;
    for (let i = 0; i < drag.cols.length; i++) if (px < drag.cols[i].right) { c = i; break; }
    return { r: Math.max(0, r), c: Math.max(0, c) };
  };

  const paintOverlay = () => {
    const drag = dragSelRef.current;
    const ov = selOverlayRef.current;
    if (!drag || !ov) return;
    const r1 = Math.min(drag.start.r, drag.cur.r), r2 = Math.max(drag.start.r, drag.cur.r);
    const c1 = Math.min(drag.start.c, drag.cur.c), c2 = Math.max(drag.start.c, drag.cur.c);
    ov.style.display = "block";
    ov.style.left = `${drag.cols[c1].left}px`;
    ov.style.top = `${drag.rows[r1].top}px`;
    ov.style.width = `${drag.cols[c2].right - drag.cols[c1].left}px`;
    ov.style.height = `${drag.rows[r2].bottom - drag.rows[r1].top}px`;
  };

  const dragFrame = () => {
    const drag = dragSelRef.current;
    if (!drag) return;
    drag.raf = 0;
    // Auto-scroll halus dekat tepi layar supaya bisa seret jauh.
    const edge = 56;
    if (drag.y < edge) window.scrollBy(0, -Math.ceil((edge - drag.y) / 3));
    else if (drag.y > window.innerHeight - edge) window.scrollBy(0, Math.ceil((drag.y - (window.innerHeight - edge)) / 3));
    const pos = posFromPoint(drag.x, drag.y);
    if (!pos) return;
    if (!drag.active && pos.r === drag.start.r && pos.c === drag.start.c) return;
    if (!drag.active) {
      drag.active = true;
      tableWrapRef.current?.classList.add("tbl-dragging");
      window.getSelection()?.removeAllRanges();
      const ae = document.activeElement as HTMLElement | null;
      if (ae && ae.tagName === "INPUT" && tableRef.current?.contains(ae)) ae.blur();
      setSel(null); // sorotan lama digantikan overlay selama seret
    }
    if (pos.r !== drag.cur.r || pos.c !== drag.cur.c) {
      drag.cur = pos;
      paintOverlay();
    }
    if (drag.y < edge || drag.y > window.innerHeight - edge) {
      drag.raf = requestAnimationFrame(dragFrame);
    }
  };

  const onDragMove = (e: MouseEvent) => {
    const drag = dragSelRef.current;
    if (!drag || !(e.buttons & 1)) return;
    drag.x = e.clientX;
    drag.y = e.clientY;
    if (!drag.raf) drag.raf = requestAnimationFrame(dragFrame);
  };

  const onDragUp = () => {
    const drag = dragSelRef.current;
    window.removeEventListener("mousemove", onDragMove);
    window.removeEventListener("mouseup", onDragUp);
    if (!drag) return;
    if (drag.raf) cancelAnimationFrame(drag.raf);
    dragSelRef.current = null;
    tableWrapRef.current?.classList.remove("tbl-dragging");
    if (selOverlayRef.current) selOverlayRef.current.style.display = "none";
    if (drag.active) {
      setSel({ a: drag.start, b: drag.cur });
      // Fokus ke pembungkus tabel supaya Ctrl+C tertangkap handler
      // salin, bukan menyalin teks di dalam input.
      setTimeout(() => tableWrapRef.current?.focus(), 0);
    } else {
      setSel(null); // klik biasa: edit sel seperti semula
    }
  };

  const onTableMouseDown = (e: React.MouseEvent) => {
    if (e.button !== 0) return;
    const grid = measureGrid();
    if (!grid) return;
    dragSelRef.current = {
      start: { r: 0, c: 0 }, cur: { r: 0, c: 0 }, active: false,
      rows: grid.rows, cols: grid.cols, raf: 0, x: e.clientX, y: e.clientY,
    };
    const pos = posFromPoint(e.clientX, e.clientY);
    if (!pos) { dragSelRef.current = null; return; }
    if (e.shiftKey && sel) {
      dragSelRef.current.start = sel.a;
      dragSelRef.current.cur = pos;
      dragSelRef.current.active = true;
      tableWrapRef.current?.classList.add("tbl-dragging");
      paintOverlay();
      e.preventDefault();
    } else {
      dragSelRef.current.start = pos;
      dragSelRef.current.cur = pos;
    }
    window.addEventListener("mousemove", onDragMove);
    window.addEventListener("mouseup", onDragUp);
  };

  const onTableCopy = (e: React.ClipboardEvent) => {
    if (!sel) return;
    const ae = document.activeElement as HTMLInputElement | null;
    if (ae && ae.tagName === "INPUT" && ae.selectionStart !== ae.selectionEnd) return;
    const grid = buildVisibleGrid();
    const r1 = Math.min(sel.a.r, sel.b.r), r2 = Math.max(sel.a.r, sel.b.r);
    const c1 = Math.min(sel.a.c, sel.b.c), c2 = Math.max(sel.a.c, sel.b.c);
    const clean = (v: string) => String(v ?? "").replace(/[\t\r\n]+/g, " ");
    const tsv = grid.slice(r1, r2 + 1)
      .map(row => row.slice(c1, c2 + 1).map(clean).join("\t"))
      .join("\n");
    e.clipboardData.setData("text/plain", tsv);
    e.preventDefault();
    setMsg(`${r2 - r1 + 1} baris x ${c2 - c1 + 1} kolom tersalin dari tabel. Tinggal paste (Ctrl+V) ke Excel/Google Sheets.`);
  };

  const onTableKeyDown = (e: React.KeyboardEvent) => {
    const ae = document.activeElement as HTMLElement | null;
    if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "a" && ae?.tagName !== "INPUT") {
      e.preventDefault();
      const grid = buildVisibleGrid();
      setSel({ a: { r: 0, c: 0 }, b: { r: grid.length - 1, c: gridCols - 1 } });
    }
  };

  const downloadExcel = () => {
    const { aoa, merges, p } = buildReportAoa();
    const ws = XLSX.utils.aoa_to_sheet(aoa, { cellDates: true });
    ws["!merges"] = merges;
    if (activeMenu === 'ISM') {
      ws["!cols"] = [
        { wch: 24.08 }, { wch: 23.68 }, { wch: 19.5 }, { wch: 13.86 },
        { wch: 31.88 }, { wch: 34.44 }
      ];
    } else {
      ws["!cols"] = [
        { wch: 24.08 }, { wch: 19.5 }, { wch: 13.86 }, { wch: 35 },
        { wch: 18 }, { wch: 18 }, { wch: 18 }, { wch: 18 }
      ];
    }

    const wb = XLSX.utils.book_new();
    const sheet1Name = activeMenu === 'ISM' ? "INPUT ISM" : "INPUT SHIFT";
    XLSX.utils.book_append_sheet(wb, ws, sheet1Name);
    const prefix = activeMenu === 'ISM' ? 'REPORT_ISM' : 'REPORT_SHIFT';
    const fileName = `${prefix}_-_${p[2]}${p[1]}${p[0]}_-_SHIFT_${shift}.xlsx`;
    XLSX.writeFile(wb, fileName);
    setMsg(`File ${fileName} berhasil dibuat dan diunduh.`);
  };

  if (!activeMenu) {
    return (
      <div className="min-h-screen bg-[#f4f6f3] text-[#222] p-4 sm:p-8 font-sans flex items-center justify-center">
        <div className="max-w-xl w-full bg-white border border-[#cfd8cc] rounded-2xl p-6 sm:p-8 shadow-md space-y-6">
          <div className="text-center space-y-2">
            <div className="inline-flex p-3 bg-[#e2efda] text-[#385723] rounded-2xl mb-1">
              <FileSpreadsheet className="w-10 h-10" />
            </div>
            <h1 className="text-2xl sm:text-3xl font-bold text-[#385723]">LAPORAN PRODUKSI</h1>
            <p className="text-sm text-gray-600">Plant Nutrisari • Atur informasi tanggal, shift, dan penanggung jawab, lalu pilih jenis laporan.</p>
          </div>

          <div className="space-y-4 bg-gray-50 border border-gray-200 rounded-xl p-4">
            <div>
              <label className="block text-xs font-bold text-gray-700 uppercase mb-1 flex items-center gap-1">
                <Calendar className="w-3.5 h-3.5 text-[#548235]" /> Tanggal Laporan
              </label>
              <input 
                type="date" 
                value={tanggal} 
                onChange={e => { setTanggal(e.target.value); clearProperBlocks(); }}
                className="w-full p-2.5 border border-gray-300 rounded-lg text-sm bg-white focus:ring-2 focus:ring-[#548235] outline-none"
              />
            </div>
            <div>
              <label className="block text-xs font-bold text-gray-700 uppercase mb-1 flex items-center gap-1">
                <Clock className="w-3.5 h-3.5 text-[#548235]" /> Shift
              </label>
              <select 
                value={shift} 
                onChange={e => { setShift(e.target.value); clearProperBlocks(); }}
                className="w-full p-2.5 border border-gray-300 rounded-lg text-sm bg-white focus:ring-2 focus:ring-[#548235] outline-none"
              >
                <option value="1">Shift 1</option>
                <option value="2">Shift 2</option>
                <option value="3">Shift 3</option>
              </select>
            </div>
            <div>
              <label className="block text-xs font-bold text-gray-700 uppercase mb-1 flex items-center gap-1">
                <User className="w-3.5 h-3.5 text-[#548235]" /> Penanggung Jawab
              </label>
              <select 
                value={pj} 
                onChange={e => setPj(e.target.value)}
                className="w-full p-2.5 border border-gray-300 rounded-lg text-sm bg-white focus:ring-2 focus:ring-[#548235] outline-none"
              >
                <option>Ifan Setiawan</option>
                <option>Arief Al Imam</option>
                <option>Yulinda Ayunani Putri</option>
              </select>
            </div>
          </div>

          <div className="grid grid-cols-1 sm:grid-cols-2 gap-4 pt-2">
            <button 
              onClick={() => chooseMenu('ISM')}
              className="flex flex-col items-center justify-center p-5 bg-[#548235] hover:bg-[#436b2a] text-white rounded-xl shadow transition transform active:scale-95 group"
            >
              <FileSpreadsheet className="w-8 h-8 mb-2 group-hover:scale-110 transition-transform" />
              <span className="font-bold text-base">REPORT ISM</span>
              <span className="text-xs opacity-90 mt-0.5">Buka halaman Report ISM</span>
            </button>
            <button 
              onClick={() => chooseMenu('SHIFT')}
              className="flex flex-col items-center justify-center p-5 bg-[#2f5597] hover:bg-[#203764] text-white rounded-xl shadow transition transform active:scale-95 group"
            >
              <FileSpreadsheet className="w-8 h-8 mb-2 group-hover:scale-110 transition-transform" />
              <span className="font-bold text-base">REPORT SHIFT</span>
              <span className="text-xs opacity-90 mt-0.5">Buka halaman Report Shift</span>
            </button>
          </div>
        </div>
      </div>
    );
  }

  return (
    <div className="min-h-screen bg-[#f4f6f3] text-[#222] p-4 sm:p-6 font-sans">
      <header className="mb-6">
        <div className="flex flex-col md:flex-row md:items-center justify-between gap-4">
          <div>
            <div className="flex items-center gap-2 mb-1">
              <button 
                onClick={() => chooseMenu(null)}
                className="text-xs bg-gray-200 hover:bg-gray-300 text-gray-800 font-bold px-3 py-1 rounded-lg transition"
              >
                ← Kembali ke Menu Utama
              </button>
              <span className="text-xs font-semibold px-2.5 py-1 bg-[#e2efda] text-[#385723] rounded-lg">
                {activeMenu === 'ISM' ? 'REPORT ISM' : 'REPORT SHIFT'}
              </span>
            </div>
            <h1 className="text-2xl sm:text-3xl font-bold text-[#385723] flex items-center gap-2">
              <FileSpreadsheet className="w-8 h-8 text-[#548235]" />
              LAPORAN PRODUKSI — {activeMenu === 'ISM' ? 'REPORT ISM' : 'REPORT SHIFT'}
            </h1>
            <p className="text-sm text-[#555] mt-1">
              Tanggal: <span className="font-semibold">{tanggal}</span> | Shift: <span className="font-semibold">{shift}</span> | PJ: <span className="font-semibold">{pj}</span>
            </p>
          </div>
          <div className="flex gap-2">
            <button 
              onClick={() => setActiveTab('preview')}
              className={`px-4 py-2 rounded-lg font-medium text-sm transition-colors ${activeTab === 'preview' ? 'bg-[#548235] text-white' : 'bg-white border border-[#cfd8cc] text-[#555]'}`}
            >
              Tabel &amp; Data
            </button>
            <button 
              onClick={() => setActiveTab('instructions')}
              className={`px-4 py-2 rounded-lg font-medium text-sm transition-colors ${activeTab === 'instructions' ? 'bg-[#548235] text-white' : 'bg-white border border-[#cfd8cc] text-[#555]'}`}
            >
              Panduan Sumber Data
            </button>
          </div>
        </div>
      </header>



      {/* Action Buttons Panel */}
      <div className="bg-white border border-[#cfd8cc] rounded-xl p-5 shadow-sm mb-6">
        <div className="flex flex-wrap items-center gap-3 mb-4">
          <button 
            onClick={tarikSemua} 
            disabled={isLoading}
            className="flex items-center gap-2 bg-[#548235] hover:bg-[#436b2a] text-white px-5 py-2.5 rounded-xl font-medium text-sm shadow transition disabled:opacity-50"
          >
            <RefreshCw className={`w-4 h-4 ${isLoading ? 'animate-spin' : ''}`} /> Tarik Semua Data
          </button>
          
          <button 
            onClick={tarikCSR} 
            disabled={isLoading}
            className="flex items-center gap-2 bg-[#70ad47] hover:bg-[#5b9038] text-white px-4 py-2.5 rounded-xl font-medium text-sm shadow transition disabled:opacity-50"
          >
            <Database className="w-4 h-4" /> Tarik CSR Google Sheets
          </button>

          {activeMenu === 'SHIFT' && (
            <button
              onClick={async () => { setIsLoading(true); await tarikRuntime(); setIsLoading(false); }}
              disabled={isLoading}
              className="flex items-center gap-2 bg-[#70ad47] hover:bg-[#5b9038] text-white px-4 py-2.5 rounded-xl font-medium text-sm shadow transition disabled:opacity-50"
            >
              <Database className="w-4 h-4" /> Tarik Runtime ISM Proper
            </button>
          )}

          {activeMenu === 'ISM' && (
            <button
              onClick={async () => { setIsLoading(true); await tarikFOrBa(); setIsLoading(false); }}
              disabled={isLoading}
              className="flex items-center gap-2 bg-[#70ad47] hover:bg-[#5b9038] text-white px-4 py-2.5 rounded-xl font-medium text-sm shadow transition disabled:opacity-50"
            >
              <Database className="w-4 h-4" /> Tarik fOrBa SharePoint
            </button>
          )}

          <div className="flex items-center gap-2 bg-gray-100 border border-gray-300 px-3 py-1.5 rounded-xl">
            <span className="text-xs font-bold text-gray-700">
              {activeMenu === 'ISM' ? 'Upload Report Portal:' : 'Upload Report Infoshift Fillpack:'}
            </span>
            <input 
              type="file" 
              ref={fileInputRef} 
              onChange={handlePortalFileUpload} 
              accept=".xlsx,.xls" 
              className="hidden" 
            />
            <button 
              onClick={() => fileInputRef.current?.click()} 
              className="flex items-center gap-1 bg-[#333] hover:bg-black text-white px-3 py-1.5 rounded-lg text-xs font-medium transition"
            >
              <Upload className="w-3.5 h-3.5" /> Pilih File Excel
            </button>
          </div>

          <button
            onClick={downloadExcel}
            className="flex items-center gap-2 bg-[#2f5597] hover:bg-[#203764] text-white px-5 py-2.5 rounded-xl font-medium text-sm shadow transition ml-auto"
          >
            <Download className="w-4 h-4" /> Download Excel (.xlsx)
          </button>
        </div>

        <div id="msg" className="whitespace-pre-wrap bg-[#fff8e1] border border-[#e0c97a] rounded-xl p-3 text-xs sm:text-sm font-mono text-amber-900 leading-relaxed min-h-[44px]">
          {msg}
        </div>
      </div>

      {/* Main Content Area */}
      {activeTab === 'preview' ? (
        <div className="bg-white border border-[#cfd8cc] rounded-xl shadow-sm overflow-hidden">
          <div className="p-4 bg-[#e2efda] border-b border-[#cfd8cc] flex items-center justify-between">
            <h2 className="font-bold text-[#385723] text-sm uppercase tracking-wider flex items-center gap-2">
              <CheckCircle2 className="w-4 h-4 text-[#548235]" /> Preview Laporan {activeMenu === 'ISM' ? 'ISM' : 'Shift'} (Tanggal: {tanggal} | Shift: {shift})
            </h2>
            <span className="text-xs text-gray-600 bg-white px-2.5 py-1 rounded border border-[#cfd8cc]">
              {BLOCKS.length} blok mesin dikonfigurasi
            </span>
          </div>

          <p className="px-4 py-2 text-xs text-gray-600 bg-[#f4f8f0] border-b border-[#cfd8cc]">
            Salin langsung dari tabel: <b>seret</b> untuk memilih sel/baris, lalu <b>Ctrl+C</b> dan paste ke Excel. Klik satu sel untuk mengedit, Shift+klik untuk memperluas pilihan.
          </p>
          <div
            ref={tableWrapRef}
            tabIndex={0}
            onCopy={onTableCopy}
            onKeyDown={onTableKeyDown}
            className="overflow-x-auto outline-none"
          >
            <div className="relative">
            <table
              ref={tableRef}
              onMouseDown={onTableMouseDown}
              className="w-full border-collapse bg-white text-xs sm:text-sm"
            >
              <thead>
                <tr className="bg-[#70ad47] text-white">
                  <th style={selStyle(0, 0)} className="p-2 border border-gray-400 w-12 text-center">Baris</th>
                  <th style={selStyle(0, 1)} className="p-2 border border-gray-400 text-left">MESIN</th>
                  {activeMenu === 'ISM' && <th style={selStyle(0, 2)} className="p-2 border border-gray-400 text-center w-28">STATUS MESIN</th>}
                  <th style={selStyle(0, activeMenu === 'ISM' ? 3 : 2)} className="p-2 border border-gray-400 text-center">NO WO BY CSR</th>
                  <th style={selStyle(0, activeMenu === 'ISM' ? 4 : 3)} className="p-2 border border-gray-400 text-center">NO BATCH</th>
                  <th style={selStyle(0, activeMenu === 'ISM' ? 5 : 4)} className="p-2 border border-gray-400 text-center">{activeMenu === 'ISM' ? 'CEK BAUT (AWAL SHIFT / GANTI BATCH)' : 'ITEM'}</th>
                  <th style={selStyle(0, activeMenu === 'ISM' ? 6 : 5)} className="p-2 border border-gray-400 text-center">{activeMenu === 'ISM' ? 'STATUS REPORT PORTAL' : 'COUNTER'}</th>
                  {activeMenu === 'SHIFT' && <th style={selStyle(0, 6)} className="p-2 border border-gray-400 text-center">TOTAL RUNTIME</th>}
                  {activeMenu === 'SHIFT' && <th style={selStyle(0, 7)} className="p-2 border border-gray-400 text-center">JUMLAH BOX</th>}
                </tr>
              </thead>
              <tbody>
                <tr className="bg-gray-50">
                  <td style={selStyle(1, 0)} className="p-2 border border-gray-300 text-center text-gray-500 font-mono">1</td>
                  <td style={selStyle(1, 1, 1, activeMenu === 'ISM' ? 2 : 1)} colSpan={activeMenu === 'ISM' ? 2 : 1} className="p-2 border border-gray-300 font-bold">TANGGAL</td>
                  <td style={selStyle(1, activeMenu === 'ISM' ? 3 : 2, 1, gridCols - 1)} colSpan={activeMenu === 'ISM' ? 4 : 6} className="p-2 border border-gray-300 font-medium">{tanggal}</td>
                </tr>
                <tr className="bg-gray-50">
                  <td style={selStyle(2, 0)} className="p-2 border border-gray-300 text-center text-gray-500 font-mono">2</td>
                  <td style={selStyle(2, 1, 2, activeMenu === 'ISM' ? 2 : 1)} colSpan={activeMenu === 'ISM' ? 2 : 1} className="p-2 border border-gray-300 font-bold">SHIFT</td>
                  <td style={selStyle(2, activeMenu === 'ISM' ? 3 : 2, 2, gridCols - 1)} colSpan={activeMenu === 'ISM' ? 4 : 6} className="p-2 border border-gray-300 font-medium">{shift}</td>
                </tr>
                <tr className="bg-gray-50">
                  <td style={selStyle(3, 0)} className="p-2 border border-gray-300 text-center text-gray-500 font-mono">3</td>
                  <td style={selStyle(3, 1, 3, activeMenu === 'ISM' ? 2 : 1)} colSpan={activeMenu === 'ISM' ? 2 : 1} className="p-2 border border-gray-300 font-bold">PENANGGUNG JAWAB</td>
                  <td style={selStyle(3, activeMenu === 'ISM' ? 3 : 2, 3, gridCols - 1)} colSpan={activeMenu === 'ISM' ? 4 : 6} className="p-2 border border-gray-300 font-medium">{pj}</td>
                </tr>
                <tr className="bg-gray-50">
                  <td style={selStyle(4, 0, 4, gridCols - 1)} className="p-2 border border-gray-300 text-center text-gray-500 font-mono" colSpan={activeMenu === 'ISM' ? 7 : 8}></td>
                </tr>

                {BLOCKS.map((b, i) => {
                  const batches = state[i].batches;
                  const rows = Math.max(b.slots, batches.length);
                  const status = b.defaultStatus || (batches.length ? "ON" : "OFF");

                  return Array.from({ length: rows }).map((_, r) => {
                    const bt = batches[r] || { wo: "", batch: "", item: "", cek: "", status: "", counter: "", runtime: "", jumlahBox: "", ket: "", isCarryOver: false };
                    const hasBatch = Boolean(bt.batch);
                    const woDisplay = activeMenu === 'SHIFT' ? getFourDigitWO(bt.wo) : bt.wo;
                    const cekCls = hasBatch ? (bt.cek ? "bg-[#e2efda]" : "bg-[#fde2e2]") : "";
                    const stCls = hasBatch ? ((activeMenu === 'ISM' ? bt.status : bt.counter) ? "bg-[#e2efda]" : "bg-[#fde2e2]") : "";
                    const gr = gridRowOf(i, r);
                    const cWo = activeMenu === 'ISM' ? 3 : 2;

                    return (
                      <tr key={`${i}-${r}`} className="hover:bg-gray-50 transition-colors">
                        <td style={selStyle(gr, 0)} className="p-1.5 border border-gray-300 text-center text-gray-500 font-mono text-xs">
                          {b.start + r}
                        </td>
                        {r === 0 && (
                          <>
                            <td
                              style={selStyle(gr, 1, gr + rows - 1, 1)}
                              rowSpan={rows} 
                              className="p-2 border border-gray-300 font-bold bg-[#e2efda] text-[#2f5597] text-center align-middle"
                            >
                              {b.name}
                            </td>
                            {activeMenu === 'ISM' && (
                              <td
                                style={selStyle(gr, 2, gr + rows - 1, 2)}
                                rowSpan={rows} 
                                className={`p-2 border border-gray-300 font-bold text-center align-middle ${status === "ON" ? "bg-emerald-100 text-emerald-800" : "bg-gray-200 text-gray-600"}`}
                              >
                                {status}
                              </td>
                            )}
                          </>
                        )}
                        <td style={selStyle(gr, cWo)} className="p-1 border border-gray-300">
                          <input 
                            type="text" 
                            value={woDisplay} 
                            onChange={e => handleEdit(i, r, "wo", e.target.value)}
                            placeholder={activeMenu === 'SHIFT' ? "4 digit WO" : "No WO"}
                            className="w-full p-1 text-center bg-transparent outline-none focus:bg-white rounded"
                          />
                        </td>
                        <td style={selStyle(gr, cWo + 1)} className="p-1 border border-gray-300">
                          <input 
                            type="text" 
                            value={bt.batch} 
                            onChange={e => handleEdit(i, r, "batch", e.target.value)}
                            placeholder="No Batch"
                            className="w-full p-1 text-center bg-transparent outline-none focus:bg-white rounded font-mono text-xs"
                          />
                        </td>
                        <td style={selStyle(gr, cWo + 2)} className={`p-1 border border-gray-300 ${cekCls}`}>
                          <input 
                            type="text" 
                            value={activeMenu === 'SHIFT' ? bt.item : bt.cek} 
                            onChange={e => handleEdit(i, r, activeMenu === 'SHIFT' ? "item" : "cek", e.target.value)}
                            placeholder={activeMenu === 'SHIFT' ? "Item CSR" : "Cek baut"}
                            className="w-full p-1 text-center bg-transparent outline-none focus:bg-white rounded text-xs"
                          />
                        </td>
                        <td style={selStyle(gr, cWo + 3)} className={`p-1 border border-gray-300 ${stCls}`}>
                          <input 
                            type="text" 
                            value={activeMenu === 'ISM' ? bt.status : bt.counter} 
                            onChange={e => handleEdit(i, r, activeMenu === 'ISM' ? "status" : "counter", e.target.value)}
                            placeholder={activeMenu === 'ISM' ? "Status" : "Counter"}
                            className="w-full p-1 text-center bg-transparent outline-none focus:bg-white rounded text-xs"
                          />
                        </td>
                        {activeMenu === 'SHIFT' && (
                          <td style={selStyle(gr, 6)} className="p-1.5 border border-gray-300 bg-gray-50 text-center text-xs font-medium text-gray-700">
                            {displayRuntime(b.name, bt)}
                          </td>
                        )}
                        {activeMenu === 'SHIFT' && (
                          <td style={selStyle(gr, 7)} className="p-1 border border-gray-300">
                            <input
                              type="text"
                              value={b.name === "PACKING TABLET SWEETENER" ? (bt.jumlahBox || "") : ""}
                              onChange={e => handleEdit(i, r, "jumlahBox", e.target.value)}
                              placeholder="Jumlah Box"
                              className="w-full p-1 text-center bg-transparent outline-none focus:bg-white rounded text-xs"
                            />
                          </td>
                        )}
                      </tr>
                    );
                  });
                })}
              </tbody>
            </table>
            <div
              ref={selOverlayRef}
              aria-hidden="true"
              className="pointer-events-none absolute z-10 hidden border-2 border-blue-500 bg-blue-400/25"
            />
            </div>
          </div>
        </div>
      ) : (
        <div className="bg-white border border-[#cfd8cc] rounded-xl p-6 shadow-sm space-y-6">
          <h2 className="text-xl font-bold text-[#385723] flex items-center gap-2">
            <HelpCircle className="w-6 h-6 text-[#548235]" /> Panduan Sumber Data &amp; Integrasi
          </h2>
          <div className="grid grid-cols-1 md:grid-cols-2 gap-6">
            <div className="border border-gray-200 rounded-xl p-4 bg-gray-50 space-y-2">
              <h3 className="font-bold text-[#2f5597] flex items-center gap-1.5">
                <Database className="w-4 h-4" /> 1. CSR ONLINE 1.0 (Google Sheets)
              </h3>
              <p className="text-xs text-gray-600 leading-relaxed">
                Data Work Order (WO), No Batch, dan Item ditarik otomatis dari tab PIVOT PROSES di CSR ONLINE 1.0. Pada Report Shift, No WO hanya menampilkan 4 digit di belakang.
              </p>
              <a href={CSR_URL} target="_blank" rel="noreferrer" className="text-xs text-blue-600 hover:underline flex items-center gap-1 break-all">
                Buka Spreadsheet CSR ONLINE 1.0 <ExternalLink className="w-3 h-3" />
              </a>
            </div>

            <div className="border border-gray-200 rounded-xl p-4 bg-gray-50 space-y-2">
              <h3 className="font-bold text-[#2f5597] flex items-center gap-1.5">
                <Upload className="w-4 h-4" /> 2. Upload Report {activeMenu === 'ISM' ? 'Portal' : 'Infoshift Fillpack'}
              </h3>
              <p className="text-xs text-gray-600 leading-relaxed">
                {activeMenu === 'ISM' 
                  ? 'Unggah file Report Monitoring untuk mencocokkan Status.'
                  : 'Unggah file Report Infoshift Fillpack untuk mengisi kolom Counter dari Qty Counter/Batch sesuai nomer batch. Batch yang tidak ada counter-nya: counter dikosongkan dan TOTAL RUNTIME diisi langsung dari ISM_Proper SharePoint.'}
              </p>
            </div>
          </div>

          <div className="bg-[#e2efda] border border-[#cfd8cc] rounded-xl p-4 text-xs text-[#385723]">
            <p className="font-bold mb-1">Tips Penggunaan Cepat:</p>
            <ul className="list-disc list-inside space-y-1">
              <li>Pilih Tanggal Laporan dan Shift yang sesuai sebelum menarik data.</li>
              <li>Klik <span className="font-semibold">Tarik CSR Google Sheets</span> untuk mengisi WO, Batch, dan Item.</li>
              <li>Untuk CEK BAUT: klik <span className="font-semibold">Tarik fOrBa SharePoint</span>, data ditarik langsung. Kolom CEK BAUT terisi mengikuti data fOrBa dengan mencocokkan nomer batch WO CSR.</li>
              <li>Klik <span className="font-semibold">Download Excel (.xlsx)</span> untuk menghasilkan file siap-kirim berformat standar Nutrifood.</li>
            </ul>
          </div>
        </div>
      )}
    </div>
  );
}
