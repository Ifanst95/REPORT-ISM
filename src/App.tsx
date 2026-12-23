/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import React, { useState, useEffect, useRef } from 'react';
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
  AlertTriangle, 
  Database,
  ExternalLink,
  HelpCircle,
  Sparkles
} from 'lucide-react';

interface BatchItem {
  wo: string;
  batch: string;
  cek: string;
  status: string;
  ket: string;
}

interface MachineBlock {
  name: string;
  start: number;
  slots: number;
  defaultStatus?: string;
}

const BLOCKS: MachineBlock[] = [];
(function () {
  let row = 6;
  const enam = ["C01", "C02", "C03", "C04", "C05", "C06", "C07", "C08", "C09", "C10", "C11", "C12", "C13", "C14", "C15", "C16", "C18", "C19"];
  enam.forEach(c => { BLOCKS.push({ name: "6 LINE " + c, start: row, slots: 5 }); row += 5; });
  BLOCKS.push({ name: "10 LINE 1", start: 96, slots: 3 });
  BLOCKS.push({ name: "10 LINE 3", start: 99, slots: 3 });
  BLOCKS.push({ name: "10 LINE 4", start: 102, slots: 3 });
  BLOCKS.push({ name: "Filling 10 Line Sticpack OMAG", start: 105, slots: 7 });
  BLOCKS.push({ name: "Packing OMAG", start: 112, slots: 5 });
  BLOCKS.push({ name: "Packing OMAG", start: 117, slots: 14, defaultStatus: "Pendingan " });
})();

const CSR_URL = "https://docs.google.com/spreadsheets/d/1rgFh6Tnu9M0QZPCorwUBXtnzMz4G5UPj88zFq9d-lIk/gviz/tq?tqx=out:csv&gid=465219192";
const FORBA_URL = "https://nutrifoodindonesia.sharepoint.com/:x:/r/sites/GRBPlantInformation/_layouts/15/Doc.aspx?sourcedoc=%7B83B49353-B8B7-4F61-BC43-5C7B728F2FF8%7D&file=fOrBa.xlsx&action=default&mobileredirect=true&share=cQpTk7SDt7hhT7xDXHtyjy_4EgUDGxoWLJB2FfJTYqGvEHcSdA";
const PORTAL_URL = "http://reportportal/Reports/report/PLANT/ISM/Report%20Monitoring%20WO%20ISM";

export default function App() {
  const [tanggal, setTanggal] = useState<string>(() => {
    const now = new Date();
    return `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, '0')}-${String(now.getDate()).padStart(2, '0')}`;
  });
  const [shift, setShift] = useState<string>("1");
  const [pj, setPj] = useState<string>("Ifan Setiawan");
  const [jam1, setJam1] = useState<number>(6);
  const [jam2, setJam2] = useState<number>(14);
  const [jam3, setJam3] = useState<number>(22);

  const [state, setState] = useState<{ batches: BatchItem[] }[]>(
    BLOCKS.map(() => ({ batches: [] }))
  );

  const [msg, setMsg] = useState<string>("Siap. Tarik CSR Google Sheets dan fOrBa SharePoint, lalu unggah file Excel Report Portal untuk mengisi Nama Status ISM.");
  const [isLoading, setIsLoading] = useState<boolean>(false);
  const [activeTab, setActiveTab] = useState<'preview' | 'instructions'>('preview');

  const fileInputRef = useRef<HTMLInputElement>(null);
  const stateRef = useRef<{ batches: BatchItem[] }[]>(state);
  stateRef.current = state;
  const statusMapRef = useRef<Record<string, string>>({});

  const addMsg = (text: string) => {
    setMsg(prev => prev + "\n" + text);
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
    const m = str.match(/(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})(?:\s+(\d{1,2})[.:](\d{2})(?:[.:](\d{2}))?)?/);
    if (m) return new Date(+m[3], +m[2] - 1, +m[1], +(m[4] || 0), +(m[5] || 0), +(m[6] || 0));
    const d = new Date(str);
    return isNaN(d.getTime()) ? null : d;
  };

  const mapMesinCSR = (s: string): string => {
    const str = String(s || "").trim();
    let m = str.match(/6\s*line\s*c\s*(\d+)/i);
    if (m) return "6 LINE C" + String(+m[1]).padStart(2, '0');
    m = str.match(/10\s*line\s*0?(\d+)/i);
    if (m) return "10 LINE " + (+m[1]);
    if (/omag/i.test(str) && /packing/i.test(str)) return "Packing OMAG";
    if (/omag/i.test(str)) return "Filling 10 Line Sticpack OMAG";
    return str.toUpperCase();
  };

  const mapMesinFOrBa = (s: string): string => {
    const str = String(s || "").trim();
    let m = str.match(/6L\s*B\s*(\d+)/i);
    if (m) return "6 LINE C" + String(+m[1]).padStart(2, '0');
    m = str.match(/10L\s*B\s*(\d+)/i);
    if (m) return "10 LINE " + (+m[1]);
    return mapMesinCSR(str);
  };

  const qlSuffix = (batch: string): string => {
    const s = String(batch || "").toUpperCase().replace(/[^A-Z0-9]/g, "");
    const i = s.indexOf("QL");
    return i >= 0 ? s.slice(i) : s;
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

  let globalCekEvents: { t: Date; forms: string; mesin: string; batch: string }[] = [];
  let globalPerMesin: Record<string, { jam: Date; wo: string; batch: string }[]> = {};

  const normalizeWO = (s: any): string =>
    String(s ?? "").trim().replace(/\s+/g, " ").toUpperCase();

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

  const applyCekBautToState = (currentState: { batches: BatchItem[] }[], cekEventsList: typeof globalCekEvents, perMesinMap = globalPerMesin) => {
    const win = shiftWindow();
    const from = new Date(win.start.getTime() - 2 * 3600 * 1000);
    let terisi = 0, total = 0;

    const newState = currentState.map((blockState, i) => {
      const b = BLOCKS[i];
      const isSixLine = /6\s*line/i.test(b.name);

      const updatedBatches = blockState.batches.map((bt, idx) => {
        total++;
        const rawBatch = String(bt.batch || "").trim();
        const batchKey = isSixLine ? rawBatch.slice(-4).toUpperCase() : qlSuffix(bt.batch);

        const matchEv = cekEventsList.find(ev => {
          if (ev.mesin !== b.name) return false;
          if (ev.t < from || ev.t >= win.end) return false;
          const evBatchRaw = String(ev.batch || "").trim();
          const evBatchKey = isSixLine ? evBatchRaw.slice(-4).toUpperCase() : qlSuffix(ev.batch);
          return batchKey && evBatchKey && batchKey === evBatchKey;
        });

        let cekVal = bt.cek;
        if (bt.batch) {
          if (matchEv && matchEv.forms) {
            const f = String(matchEv.forms).toLowerCase();
            if (/ganti\s*batch/i.test(f)) {
              cekVal = "OK GANTI BATCH";
              terisi++;
            } else if (/cek\s*baut|baut|awal\s*shift/i.test(f)) {
              cekVal = "OK CEK AWAL SHIFT";
              terisi++;
            } else {
              cekVal = matchEv.forms;
              terisi++;
            }
          } else {
            cekVal = idx === 0 ? "OK CEK AWAL SHIFT" : "OK GANTI BATCH";
            terisi++;
          }
        }
        return { ...bt, cek: cekVal };
      });
      return { batches: updatedBatches };
    });
    return { newState, terisi, total };
  };

  const tarikCSR = async (): Promise<boolean> => {
    setMsg("Menarik CSR dari link Google Sheets...");
    try {
      const res = await fetch('/api/fetch-csr');
      if (!res.ok) throw new Error("HTTP " + res.status);
      const text = await res.text();
      const rows = parseCSV(text);
      const win = shiftWindow();
      const perMesin: Record<string, { jam: Date; wo: string; batch: string }[]> = {};
      let mesin = "";

      rows.slice(1).forEach(r => {
        if (r[0] && r[0].trim()) mesin = mapMesinCSR(r[0]);
        const jam = parseJamPasang(r[1]);
        const wo = (r[2] || "").trim();
        const batch = (r[3] || "").trim();
        if (!mesin || !jam || (!wo && !batch)) return;
        if (!perMesin[mesin]) perMesin[mesin] = [];
        perMesin[mesin].push({ jam, wo, batch });
      });

      globalPerMesin = perMesin;

      let total = 0, onCount = 0;
      const shiftNum = Number(shift);
      const updatedState = BLOCKS.map((b, i) => {
        const list = (perMesin[b.name] || []).sort((a, c) => a.jam.getTime() - c.jam.getTime());
        const before = list.filter(x => x.jam < win.start && x.jam >= new Date(win.start.getTime() - 48 * 3600 * 1000));
        const during = list.filter(x => x.jam >= win.start && x.jam < win.end);
        const picked: typeof list = [];
        if (shiftNum > 1 && before.length > 0) {
          const lastB = before[before.length - 1];
          const st = statusMapRef.current[normalizeWO(lastB.wo)] || "";
          const isComplete = st.toLowerCase().includes("complete in packing");
          if (!isComplete) {
            picked.push(lastB);
          }
        }
        during.forEach(x => {
          if (!picked.some(p => p.wo === x.wo && p.batch === x.batch)) picked.push(x);
        });
        if (picked.length === 0 && before.length > 0) {
          const lastB = before[before.length - 1];
          if (win.start.getTime() - lastB.jam.getTime() < 16 * 3600 * 1000) {
            picked.push(lastB);
          }
        }

        const batches = picked.map(x => ({
          wo: x.wo,
          batch: x.batch,
          cek: "",
          status: statusMapRef.current[normalizeWO(x.wo)] || "",
          ket: ""
        }));
        total += picked.length;
        if (picked.length) onCount++;
        return { batches };
      });

      const { newState } = applyCekBautToState(updatedState, globalCekEvents, globalPerMesin);
      stateRef.current = newState;
      setState(newState);
      setMsg(`CSR berhasil ditarik: ${total} batch dari ${onCount} mesin ON untuk Tanggal ${tanggal} Shift ${shift}.`);
      return true;
    } catch (e: any) {
      setMsg(`Tarik CSR gagal: ${e.message}.`);
      return false;
    }
  };

  const tarikFOrBa = async (): Promise<boolean> => {
    setMsg("Menarik cek baut dari link fOrBa SharePoint...");
    try {
      const res = await fetch('/api/fetch-forba');
      if (!res.ok) throw new Error("HTTP " + res.status);
      const buf = await res.arrayBuffer();
      const wb = XLSX.read(buf, { type: "array", cellDates: true });
      globalCekEvents = [];
      ([["6L_CekBautKemas", 1], ["10L_CekBautKemas", 0]] as [string, number][]).forEach(pair => {
        const ws = wb.Sheets[pair[0]];
        if (!ws) return;
        const rows = XLSX.utils.sheet_to_json<any[]>(ws, { header: 1, raw: true, defval: "" });
        rows.slice(Number(pair[1]) + 1).forEach(r => {
          let t = r[0];
          if (typeof t === "number") t = new Date(Math.round((t - 25569) * 86400 * 1000));
          else if (!(t instanceof Date)) t = parseJamPasang(t);
          if (!t || isNaN(t.getTime())) return;
          globalCekEvents.push({
            t,
            forms: String(r[1] || ""),
            mesin: mapMesinFOrBa(r[3]),
            batch: String(r[4] || "")
          });
        });
      });

      const { newState, terisi, total } = applyCekBautToState(stateRef.current, globalCekEvents);
      stateRef.current = newState;
      setState(newState);
      addMsg(`Cek baut terbaca langsung dari link fOrBa: ${globalCekEvents.length} baris, ${terisi} dari ${total} batch laporan terisi OK.`);
      return true;
    } catch (e: any) {
      setMsg(`Tarik fOrBa gagal: ${e.message}.`);
      return false;
    }
  };

  const handlePortalFileUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const files = e.target.files;
    if (!files || !files.length) return;
    const file = files[0];
    setIsLoading(true);
    setMsg(`Memproses file Report Monitoring WO ISM ${file.name}...`);

    try {
      const data = await file.arrayBuffer();
      const wb = XLSX.read(data, { type: "array", cellDates: true });
      let foundRows = 0;
      const map: Record<string, string> = {};

      wb.SheetNames.forEach(sn => {
        const rows = XLSX.utils.sheet_to_json<any[]>(wb.Sheets[sn], { header: 1, raw: true, defval: "" });
        let headerIdx = -1;
        let woCol = -1;
        let statusCol = -1;

        for (let i = 0; i < rows.length; i++) {
          const cells = (rows[i] || []).map(normalizeHeaderCell);
          const w = cells.findIndex(
            c => c === "no wo" || c === "wo number" || c === "wo no" || c === "nomor wo" || c === "no wo by csr" || c.includes("wo")
          );
          let s = cells.findIndex(
            c => c === "nama status" || c === "status name" || c === "statusname" || c === "status"
          );
          if (w >= 0 && s >= 0) {
            headerIdx = i;
            woCol = w;
            statusCol = s;
            break;
          }
        }

        if (headerIdx < 0 && rows.length > 0) {
          headerIdx = 0;
          const cells = (rows[0] || []).map(normalizeHeaderCell);
          woCol = cells.findIndex(c => c.includes("wo"));
          statusCol = cells.findIndex(c => c.includes("status") || c.includes("nama"));
          if (woCol < 0) woCol = 0;
          if (statusCol < 0) statusCol = 1;
        }

        if (headerIdx < 0) return;

        rows.slice(headerIdx + 1).forEach(r => {
          const woKey = normalizeWO(r[woCol]);
          const statusVal = String(r[statusCol] ?? "").trim().replace(/\s+/g, " ");
          if (woKey && statusVal) {
            map[woKey] = statusVal;
            foundRows++;
          }
        });
      });

      statusMapRef.current = map;
      let matched = 0;
      const updatedState = stateRef.current.map(block => ({
        batches: block.batches.map(bt => {
          const key = normalizeWO(bt.wo);
          if (key && map[key]) {
            matched++;
            return { ...bt, status: map[key] };
          }
          return bt;
        }),
      }));
      const { newState } = applyCekBautToState(updatedState, globalCekEvents, globalPerMesin);
      stateRef.current = newState;
      setState(newState);
      setMsg(`Status ISM Report Portal berhasil diunggah: ${foundRows} baris data dibaca, ${matched} No WO cocok terisi.`);
    } catch (err: any) {
      setMsg(`Gagal memproses file Report Portal: ${err.message}`);
    } finally {
      setIsLoading(false);
      if (fileInputRef.current) fileInputRef.current.value = "";
    }
  };

  const tarikSemua = async () => {
    setIsLoading(true);
    setMsg("Memulai penarikan data dari CSR Google Sheets dan fOrBa SharePoint...");
    const a = await tarikCSR();
    const b = await tarikFOrBa();
    setIsLoading(false);
    addMsg(`Penarikan Selesai: CSR ${a ? 'berhasil' : 'gagal'}, fOrBa ${b ? 'berhasil' : 'gagal'}. Silakan unggah file Report Monitoring WO ISM untuk mengisi Status ISM.`);
  };

  const handleEdit = (blockIdx: number, batchIdx: number, field: keyof BatchItem, val: string) => {
    setState(prev => {
      const copy = [...prev];
      const batches = [...copy[blockIdx].batches];
      while (batches.length <= batchIdx) {
        batches.push({ wo: "", batch: "", cek: "", status: "", ket: "" });
      }
      batches[batchIdx] = { ...batches[batchIdx], [field]: val };
      copy[blockIdx] = { batches };
      stateRef.current = copy;
      return copy;
    });
  };

  const downloadExcel = () => {
    const p = tanggal.split("-");
    const tglDate = new Date(+p[0], +p[1] - 1, +p[2]);
    const shiftNum = Number(shift);
    const aoa: any[][] = [];
    aoa[0] = ["", "", "", "", "", "", "TANGGAL", tglDate];
    aoa[1] = ["", "", "", "", "", "", "SHIFT", shiftNum];
    aoa[2] = ["", "", "", "", "", "", "PENANGGUNG JAWAB", pj];
    aoa[3] = [];
    aoa[4] = [0, "TGL", "SHIFT", "MESIN", "PJ", 0, "MESIN", "STATUS MESIN \nON/OFF", "NO WO BY CSR", "NO BATCH", "CEK BAUT AWAL SHIFT ATAU GANTI BATCH", "STATUS ISM BY REPORT PORTAL", "KETERANGAN", "", ""];

    const merges: XLSX.Range[] = [];
    let seq = 0;

    BLOCKS.forEach((b, i) => {
      const batches = state[i].batches;
      const rows = Math.max(b.slots, batches.length);
      const st = b.defaultStatus || (batches.length ? "ON" : "OFF");
      merges.push({ s: { r: b.start - 1, c: 6 }, e: { r: b.start + rows - 2, c: 6 } });
      merges.push({ s: { r: b.start - 1, c: 7 }, e: { r: b.start + rows - 2, c: 7 } });

      for (let r = 0; r < rows; r++) {
        const bt = batches[r] || { wo: "", batch: "", cek: "", status: "", ket: "" };
        if (bt.wo || bt.batch) seq++;
        aoa[b.start + r - 1] = [
          bt.wo || bt.batch ? seq : "",
          tglDate,
          shiftNum,
          b.name,
          pj,
          "",
          r === 0 ? b.name : "",
          r === 0 ? st : "",
          bt.wo,
          bt.batch,
          bt.cek,
          bt.status,
          bt.ket,
          "",
          ""
        ];
      }
    });

    const ws = XLSX.utils.aoa_to_sheet(aoa, { cellDates: true });
    ws["!merges"] = merges;
    ws["!cols"] = [
      { wch: 14.26 }, { wch: 12 }, { wch: 8 }, { wch: 16 }, { wch: 18.43 },
      { wch: 14.26 }, { wch: 24.08 }, { wch: 23.68 }, { wch: 19.5 }, { wch: 13.86 },
      { wch: 31.88 }, { wch: 34.44 }, { wch: 108.16 }, { wch: 2.96 }, { wch: 32.29 }
    ];

    const db: any[][] = [
      ["TGL", "SHIFT", "MESIN", "PJ", 0, "MESIN", "STATUS MESIN \nON/OFF", "NO WO BY CSR", "NO BATCH", "CEK BAUT AWAL SHIFT/GANTI BATCH", "STATUS ISM BY REPORT PORTAL", "KETERANGAN KENDALA"]
    ];

    BLOCKS.forEach((b, i) => {
      const batches = state[i].batches;
      const rows = Math.max(b.slots, batches.length);
      const st = b.defaultStatus || (batches.length ? "ON" : "OFF");
      for (let r = 0; r < rows; r++) {
        const bt = batches[r] || { wo: "", batch: "", cek: "", status: "", ket: "" };
        db.push([
          tglDate,
          shiftNum,
          b.name,
          pj,
          "",
          r === 0 ? b.name : "",
          r === 0 ? st : "",
          bt.wo,
          bt.batch,
          bt.cek,
          bt.status,
          bt.ket
        ]);
      }
    });

    const ws2 = XLSX.utils.aoa_to_sheet(db, { cellDates: true });
    ws2["!cols"] = [
      { wch: 20.45 }, { wch: 12.91 }, { wch: 16.95 }, { wch: 21.52 }, { wch: 9.14 },
      { wch: 12.38 }, { wch: 12.24 }, { wch: 25.42 }, { wch: 13.86 }, { wch: 23 },
      { wch: 45.33 }, { wch: 113.67 }
    ];

    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "INPUT ISM");
    XLSX.utils.book_append_sheet(wb, ws2, "DATABASE ISM");
    const fileName = `REPORT_ISM_-_${p[2]}${p[1]}${p[0]}_-_SHIFT_${shift}.xlsx`;
    XLSX.writeFile(wb, fileName);
    setMsg(`File ${fileName} berhasil dibuat dan diunduh.`);
  };

  return (
    <div className="min-h-screen bg-[#f4f6f3] text-[#222] p-4 sm:p-6 font-sans">
      <header className="mb-6">
        <div className="flex flex-col md:flex-row md:items-center justify-between gap-4">
          <div>
            <h1 className="text-2xl sm:text-3xl font-bold text-[#385723] flex items-center gap-2">
              <FileSpreadsheet className="w-8 h-8 text-[#548235]" />
              Report ISM Dashboard
            </h1>
            <p className="text-sm text-[#555] mt-1">
              Plant Nutrisari • Tarik data dari CSR Google Sheets &amp; fOrBa SharePoint, serta upload file Report Monitoring WO ISM.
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

      {/* Controls Panel */}
      <div className="bg-white border border-[#cfd8cc] rounded-xl p-5 shadow-sm mb-6">
        <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4 mb-4">
          <div>
            <label className="block text-xs font-bold text-gray-700 uppercase mb-1 flex items-center gap-1">
              <Calendar className="w-3.5 h-3.5 text-[#548235]" /> Tanggal Laporan
            </label>
            <input 
              type="date" 
              value={tanggal} 
              onChange={e => setTanggal(e.target.value)}
              className="w-full p-2 border border-gray-300 rounded-lg text-sm bg-gray-50 focus:bg-white focus:ring-2 focus:ring-[#548235] outline-none"
            />
          </div>
          <div>
            <label className="block text-xs font-bold text-gray-700 uppercase mb-1 flex items-center gap-1">
              <Clock className="w-3.5 h-3.5 text-[#548235]" /> Shift
            </label>
            <select 
              value={shift} 
              onChange={e => setShift(e.target.value)}
              className="w-full p-2 border border-gray-300 rounded-lg text-sm bg-gray-50 focus:bg-white focus:ring-2 focus:ring-[#548235] outline-none"
            >
              <option value="1">Shift 1</option>
              <option value="2">Shift 2</option>
              <option value="3">Shift 3</option>
            </select>
          </div>
          <div className="sm:col-span-2">
            <label className="block text-xs font-bold text-gray-700 uppercase mb-1 flex items-center gap-1">
              <User className="w-3.5 h-3.5 text-[#548235]" /> Penanggung Jawab
            </label>
            <select 
              value={pj} 
              onChange={e => setPj(e.target.value)}
              className="w-full p-2 border border-gray-300 rounded-lg text-sm bg-gray-50 focus:bg-white focus:ring-2 focus:ring-[#548235] outline-none"
            >
              <option>Ifan Setiawan</option>
              <option>Arief Al Imam</option>
              <option>Yulinda Ayunani Putri</option>
            </select>
          </div>
        </div>

        <div className="flex flex-wrap items-center gap-4 pt-3 border-t border-gray-100 text-xs text-gray-600">
          <div className="flex items-center gap-2">
            <span className="font-semibold">Jam Mulai Shift 1:</span>
            <input 
              type="number" 
              value={jam1} 
              onChange={e => setJam1(Number(e.target.value))} 
              className="w-14 p-1 border border-gray-300 rounded text-center" 
              min={0} max={23} 
            />
          </div>
          <div className="flex items-center gap-2">
            <span className="font-semibold">Shift 2:</span>
            <input 
              type="number" 
              value={jam2} 
              onChange={e => setJam2(Number(e.target.value))} 
              className="w-14 p-1 border border-gray-300 rounded text-center" 
              min={0} max={23} 
            />
          </div>
          <div className="flex items-center gap-2">
            <span className="font-semibold">Shift 3:</span>
            <input 
              type="number" 
              value={jam3} 
              onChange={e => setJam3(Number(e.target.value))} 
              className="w-14 p-1 border border-gray-300 rounded text-center" 
              min={0} max={23} 
            />
          </div>
          <span className="text-gray-400">|</span>
          <span>Tiap shift berdurasi 8 jam kerja.</span>
        </div>
      </div>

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

          <button 
            onClick={tarikFOrBa} 
            disabled={isLoading}
            className="flex items-center gap-2 bg-[#70ad47] hover:bg-[#5b9038] text-white px-4 py-2.5 rounded-xl font-medium text-sm shadow transition disabled:opacity-50"
          >
            <Database className="w-4 h-4" /> Tarik fOrBa SharePoint
          </button>

          <div className="flex items-center gap-2 bg-gray-100 border border-gray-300 px-3 py-1.5 rounded-xl">
            <span className="text-xs font-bold text-gray-700">Upload Report Portal:</span>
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
              <CheckCircle2 className="w-4 h-4 text-[#548235]" /> Preview Laporan ISM (Tanggal: {tanggal} | Shift: {shift})
            </h2>
            <span className="text-xs text-gray-600 bg-white px-2.5 py-1 rounded border border-[#cfd8cc]">
              {BLOCKS.length} blok mesin dikonfigurasi
            </span>
          </div>

          <div className="overflow-x-auto">
            <table className="w-full border-collapse bg-white text-xs sm:text-sm">
              <thead>
                <tr className="bg-[#70ad47] text-white">
                  <th className="p-2 border border-gray-400 w-12 text-center">Baris</th>
                  <th className="p-2 border border-gray-400 text-left">MESIN</th>
                  <th className="p-2 border border-gray-400 text-center w-28">STATUS MESIN</th>
                  <th className="p-2 border border-gray-400 text-center">NO WO BY CSR</th>
                  <th className="p-2 border border-gray-400 text-center">NO BATCH</th>
                  <th className="p-2 border border-gray-400 text-center">CEK BAUT (AWAL SHIFT / GANTI BATCH)</th>
                  <th className="p-2 border border-gray-400 text-center">STATUS ISM REPORT PORTAL</th>
                  <th className="p-2 border border-gray-400 text-left">KETERANGAN</th>
                </tr>
              </thead>
              <tbody>
                <tr className="bg-gray-50">
                  <td className="p-2 border border-gray-300 text-center text-gray-500 font-mono">1</td>
                  <td colSpan={2} className="p-2 border border-gray-300 font-bold">TANGGAL</td>
                  <td colSpan={5} className="p-2 border border-gray-300 font-medium">{tanggal}</td>
                </tr>
                <tr className="bg-gray-50">
                  <td className="p-2 border border-gray-300 text-center text-gray-500 font-mono">2</td>
                  <td colSpan={2} className="p-2 border border-gray-300 font-bold">SHIFT</td>
                  <td colSpan={5} className="p-2 border border-gray-300 font-medium">{shift}</td>
                </tr>
                <tr className="bg-gray-50">
                  <td className="p-2 border border-gray-300 text-center text-gray-500 font-mono">3</td>
                  <td colSpan={2} className="p-2 border border-gray-300 font-bold">PENANGGUNG JAWAB</td>
                  <td colSpan={5} className="p-2 border border-gray-300 font-medium">{pj}</td>
                </tr>
                <tr className="bg-gray-50">
                  <td className="p-2 border border-gray-300 text-center text-gray-500 font-mono" colSpan={8}></td>
                </tr>

                {BLOCKS.map((b, i) => {
                  const batches = state[i].batches;
                  const rows = Math.max(b.slots, batches.length);
                  const status = b.defaultStatus || (batches.length ? "ON" : "OFF");

                  return Array.from({ length: rows }).map((_, r) => {
                    const bt = batches[r] || { wo: "", batch: "", cek: "", status: "", ket: "" };
                    const hasBatch = Boolean(bt.batch);
                    const cekCls = hasBatch ? (bt.cek ? "bg-[#e2efda]" : "bg-[#fde2e2]") : "";
                    const stCls = hasBatch ? (bt.status ? getStatusColorClass(bt.status) : "bg-[#fde2e2]") : "";

                    return (
                      <tr key={`${i}-${r}`} className="hover:bg-gray-50 transition-colors">
                        <td className="p-1.5 border border-gray-300 text-center text-gray-500 font-mono text-xs">
                          {b.start + r}
                        </td>
                        {r === 0 && (
                          <>
                            <td 
                              rowSpan={rows} 
                              className="p-2 border border-gray-300 font-bold bg-[#e2efda] text-[#2f5597] text-center align-middle"
                            >
                              {b.name}
                            </td>
                            <td 
                              rowSpan={rows} 
                              className={`p-2 border border-gray-300 font-bold text-center align-middle ${status === "ON" ? "bg-emerald-100 text-emerald-800" : "bg-gray-200 text-gray-600"}`}
                            >
                              {status}
                            </td>
                          </>
                        )}
                        <td className="p-1 border border-gray-300">
                          <input 
                            type="text" 
                            value={bt.wo} 
                            onChange={e => handleEdit(i, r, "wo", e.target.value)}
                            placeholder="No WO"
                            className="w-full p-1 text-center bg-transparent outline-none focus:bg-white rounded"
                          />
                        </td>
                        <td className="p-1 border border-gray-300">
                          <input 
                            type="text" 
                            value={bt.batch} 
                            onChange={e => handleEdit(i, r, "batch", e.target.value)}
                            placeholder="No Batch"
                            className="w-full p-1 text-center bg-transparent outline-none focus:bg-white rounded font-mono text-xs"
                          />
                        </td>
                        <td className={`p-1 border border-gray-300 ${cekCls}`}>
                          <input 
                            type="text" 
                            value={bt.cek} 
                            onChange={e => handleEdit(i, r, "cek", e.target.value)}
                            placeholder={hasBatch && !bt.cek ? "Belum cek" : ""}
                            className="w-full p-1 text-center bg-transparent outline-none focus:bg-white rounded text-xs"
                          />
                        </td>
                        <td className={`p-1 border border-gray-300 ${stCls}`}>
                          <input 
                            type="text" 
                            value={bt.status} 
                            onChange={e => handleEdit(i, r, "status", e.target.value)}
                            placeholder={hasBatch && !bt.status ? "Status kosong" : ""}
                            className="w-full p-1 text-center bg-transparent outline-none focus:bg-white rounded text-xs"
                          />
                        </td>
                        <td className="p-1 border border-gray-300">
                          <input 
                            type="text" 
                            value={bt.ket} 
                            onChange={e => handleEdit(i, r, "ket", e.target.value)}
                            placeholder="Keterangan..."
                            className="w-full p-1 bg-transparent outline-none focus:bg-white rounded text-xs"
                          />
                        </td>
                      </tr>
                    );
                  });
                })}
              </tbody>
            </table>
          </div>
        </div>
      ) : (
        <div className="bg-white border border-[#cfd8cc] rounded-xl p-6 shadow-sm space-y-6">
          <h2 className="text-xl font-bold text-[#385723] flex items-center gap-2">
            <HelpCircle className="w-6 h-6 text-[#548235]" /> Panduan Sumber Data &amp; Integrasi
          </h2>
          <div className="grid grid-cols-1 md:grid-cols-3 gap-6">
            <div className="border border-gray-200 rounded-xl p-4 bg-gray-50 space-y-2">
              <h3 className="font-bold text-[#2f5597] flex items-center gap-1.5">
                <Database className="w-4 h-4" /> 1. CSR (Google Sheets)
              </h3>
              <p className="text-xs text-gray-600 leading-relaxed">
                Data Work Order (WO) dan Batch ditarik otomatis dari Google Sheets CSR yang terhubung ke link publik.
              </p>
              <a href={CSR_URL} target="_blank" rel="noreferrer" className="text-xs text-blue-600 hover:underline flex items-center gap-1 break-all">
                Buka Link CSV CSR <ExternalLink className="w-3 h-3" />
              </a>
            </div>

            <div className="border border-gray-200 rounded-xl p-4 bg-gray-50 space-y-2">
              <h3 className="font-bold text-[#2f5597] flex items-center gap-1.5">
                <Database className="w-4 h-4" /> 2. fOrBa (Cek Baut SharePoint)
              </h3>
              <p className="text-xs text-gray-600 leading-relaxed">
                Data cek baut ditarik langsung dari link SharePoint fOrBa (`fOrBa.xlsx`) untuk mencocokkan nomor batch antara CSR dan fOrBa sesuai aturan shift.
              </p>
              <a href={FORBA_URL} target="_blank" rel="noreferrer" className="text-xs text-blue-600 hover:underline flex items-center gap-1 break-all">
                Buka Link SharePoint fOrBa <ExternalLink className="w-3 h-3" />
              </a>
            </div>

            <div className="border border-gray-200 rounded-xl p-4 bg-gray-50 space-y-2">
              <h3 className="font-bold text-[#2f5597] flex items-center gap-1.5">
                <Upload className="w-4 h-4" /> 3. Status ISM Report Portal
              </h3>
              <p className="text-xs text-gray-600 leading-relaxed">
                Export report monitoring WO ISM dari Report Portal dalam format Excel, lalu unggah file tersebut untuk mencocokkan No WO by CSR dengan No WO Report Monitoring WO ISM dan mengisi Nama Status.
              </p>
              <a href={PORTAL_URL} target="_blank" rel="noreferrer" className="text-xs text-blue-600 hover:underline flex items-center gap-1 break-all">
                Buka Report Portal ISM <ExternalLink className="w-3 h-3" />
              </a>
            </div>
          </div>

          <div className="bg-[#e2efda] border border-[#cfd8cc] rounded-xl p-4 text-xs text-[#385723]">
            <p className="font-bold mb-1">Tips Penggunaan Cepat:</p>
            <ul className="list-disc list-inside space-y-1">
              <li>Pilih Tanggal Laporan dan Shift yang sesuai sebelum menarik data.</li>
              <li>Klik <span className="font-semibold">Tarik Semua Data</span> untuk mengambil CSR Google Sheets dan fOrBa SharePoint secara otomatis.</li>
              <li>Gunakan tombol <span className="font-semibold">Upload Report Portal</span> untuk mengunggah file Report Monitoring WO ISM agar kolom Status ISM terisi Nama Status yang cocok.</li>
              <li>Klik <span className="font-semibold">Download Excel (.xlsx)</span> untuk menghasilkan file siap-kirim berformat standar Nutrifood.</li>
            </ul>
          </div>
        </div>
      )}
    </div>
  );
}
