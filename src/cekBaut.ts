/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 *
 * Logika CEK BAUT (AWAL SHIFT / GANTI BATCH) untuk Report ISM.
 *
 * Data fOrBa dicocokkan ke baris laporan berdasarkan NOMER BATCH dari WO CSR.
 * Penulisan batch di fOrBa tidak selalu sama persis dengan CSR, contoh:
 *   CSR   : FNQL24AJ
 *   fOrBa : FNQL24AJ / QL24AJ / 24AJ / FNQ.24AJ
 * Semua bentuk itu dianggap batch yang sama. Mesin dipakai sebagai
 * penentu utama bila ada batch yang sama di mesin lain, tetapi batch yang
 * hanya ketemu di mesin lain tetap dipakai (nomer batch unik per produksi).
 */
import * as XLSX from 'xlsx';

export interface CekBautEvent {
  t: Date | null;
  forms: string;
  mesin: string;
  mesinRaw: string;
  batch: string;
  sheet: string;
}

export interface CekBautBatchLike {
  wo: string;
  batch: string;
  cek: string;
  status: string;
  isCarryOver: boolean;
}

const cleanAlnum = (s: unknown): string =>
  String(s ?? '').toUpperCase().replace(/[^A-Z0-9]/g, '');

/** Kunci pembanding batch: bentuk penuh, bagian QL.., dan 4 karakter terakhir. */
export const batchKeys = (batch: unknown) => {
  const clean = cleanAlnum(batch);
  const qlIdx = clean.indexOf('QL');
  const ql = qlIdx >= 0 ? clean.slice(qlIdx) : '';
  // Samakan awalan GQL (10 line) menjadi FNQL seperti penulisan CSR.
  const full = clean.startsWith('GQL') ? 'FN' + clean : clean;
  return { clean, full, ql, last4: clean.slice(-4) };
};

/** Skor kecocokan batch laporan (CSR) vs batch fOrBa. 0 = tidak cocok. */
export const batchMatchScore = (reportBatch: unknown, forbaBatch: unknown): number => {
  const a = batchKeys(reportBatch);
  const b = batchKeys(forbaBatch);
  if (!a.clean || !b.clean) return 0;
  if (a.full === b.full) return 3;
  if (a.ql && b.ql && a.ql === b.ql) return 2;
  // 4 karakter terakhir adalah pembeda batch (mis. 24AJ). Wajib campuran
  // angka+huruf supaya potongan generik seperti "01QL" tidak ikut cocok.
  if (
    a.last4.length === 4 &&
    a.last4 === b.last4 &&
    /\d/.test(a.last4) &&
    /[A-Z]/.test(a.last4)
  ) {
    return 1;
  }
  return 0;
};

/** Samakan penulisan mesin fOrBa ("6L B 01") dengan blok laporan ("6 LINE C01"). */
export const mapMesinFOrBa = (s: unknown): string => {
  const str = String(s ?? '').trim();
  let m = str.match(/6\s*L?\s*(?:LINE)?\s*[BC]\s*0*(\d+)/i);
  if (m) return '6 LINE C' + String(+m[1]).padStart(2, '0');
  m = str.match(/10\s*L?\s*(?:LINE)?\s*[BC]?\s*0*(\d+)/i);
  if (m) return '10 LINE ' + +m[1];
  if (/omag/i.test(str) && /packing/i.test(str)) return 'Packing OMAG';
  if (/omag/i.test(str)) return '10 Line OMAG';
  return str.toUpperCase();
};

const parseTanggal = (v: unknown): Date | null => {
  if (v instanceof Date) return isNaN(v.getTime()) ? null : v;
  if (typeof v === 'number' && v > 30000) {
    return new Date(Math.round((v - 25569) * 86400 * 1000));
  }
  const str = String(v ?? '').trim();
  if (!str) return null;
  const m = str.match(/(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})(?:\s+(\d{1,2})[.:](\d{2})(?:[.:](\d{2}))?)?/);
  if (m) return new Date(+m[3], +m[2] - 1, +m[1], +(m[4] || 0), +(m[5] || 0), +(m[6] || 0));
  const m2 = str.match(/(\d{4})[\/\-](\d{1,2})[\/\-](\d{1,2})(?:[T\s]+(\d{1,2})[.:](\d{2})(?:[.:](\d{2}))?)?/);
  if (m2) return new Date(+m2[1], +m2[2] - 1, +m2[3], +(m2[4] || 0), +(m2[5] || 0), +(m2[6] || 0));
  const d = new Date(str);
  return isNaN(d.getTime()) ? null : d;
};

const normalizeHeader = (s: unknown): string =>
  String(s ?? '').toLowerCase().replace(/[._:\-/]+/g, ' ').replace(/\s+/g, ' ').trim();

/**
 * Baca workbook fOrBa.xlsx menjadi daftar event cek baut.
 * Kolom dikenali dari nama header (Timestamp/Forms/Shift/Mesin/Batch),
 * jadi urutan kolom boleh berubah. Semua sheet dibaca, bukan hanya
 * 6L_CekBautKemas dan 10L_CekBautKemas.
 */
export const parseFOrBaWorkbook = (buf: ArrayBuffer): CekBautEvent[] => {
  const wb = XLSX.read(buf, { type: 'array', cellDates: true });
  const events: CekBautEvent[] = [];
  const seen = new Set<string>();

  wb.SheetNames.forEach((sheetName) => {
    const ws = wb.Sheets[sheetName];
    if (!ws) return;
    const rows = XLSX.utils.sheet_to_json<any[]>(ws, { header: 1, raw: true, defval: '' });
    if (!rows.length) return;

    let headerIdx = -1;
    let timeCol = -1, formsCol = -1, mesinCol = -1, batchCol = -1;
    for (let i = 0; i < Math.min(rows.length, 10); i++) {
      const cells = (rows[i] || []).map(normalizeHeader);
      const b = cells.findIndex((c) => c.includes('batch'));
      if (b < 0) continue;
      headerIdx = i;
      batchCol = b;
      mesinCol = cells.findIndex((c) => c.includes('mesin') || c.includes('machine') || c === 'line');
      formsCol = cells.findIndex(
        (c) => c.includes('form') || c.includes('cek baut') || c.includes('keterangan') || c.includes('status')
      );
      timeCol = cells.findIndex(
        (c) => c.includes('timestamp') || c.includes('waktu') || c.includes('tanggal') || c.includes('jam') || c.includes('time')
      );
      break;
    }

    if (headerIdx < 0) {
      // Layout lama tanpa header yang dikenali: Timestamp, Forms, Shift, Mesin, Batch.
      if (!/cek\s*baut/i.test(sheetName)) return;
      headerIdx = 0;
      timeCol = 0; formsCol = 1; mesinCol = 3; batchCol = 4;
    }

    rows.slice(headerIdx + 1).forEach((r) => {
      const batch = String(r[batchCol] ?? '').trim();
      if (!batch || normalizeHeader(batch).includes('batch')) return;
      const forms = formsCol >= 0 ? String(r[formsCol] ?? '').trim() : '';
      const mesinRaw = mesinCol >= 0 ? String(r[mesinCol] ?? '').trim() : '';
      const t = timeCol >= 0 ? parseTanggal(r[timeCol]) : null;
      const key = `${t?.getTime() ?? ''}|${mesinRaw}|${cleanAlnum(batch)}|${forms}`;
      if (seen.has(key)) return;
      seen.add(key);
      events.push({ t, forms, mesin: mapMesinFOrBa(mesinRaw), mesinRaw, batch, sheet: sheetName });
    });
  });

  return events;
};

export interface ApplyCekBautResult<T> {
  newState: { batches: T[] }[];
  terisi: number;
  total: number;
  belum: string[];
}

/**
 * Isi kolom CEK BAUT tiap baris laporan dari event fOrBa yang nomer
 * batch-nya cocok dengan batch WO CSR di baris tersebut.
 */
export const applyCekBaut = <T extends CekBautBatchLike>(
  currentState: { batches: T[] }[],
  blockNames: string[],
  events: CekBautEvent[],
  opts: { shift: string; windowStart: Date; windowEnd: Date }
): ApplyCekBautResult<T> => {
  const from = new Date(opts.windowStart.getTime() - 2 * 3600 * 1000);
  const until = new Date(opts.windowEnd.getTime() + 2 * 3600 * 1000);
  let terisi = 0;
  let total = 0;
  const belum: string[] = [];

  const newState = currentState.map((blockState, i) => {
    const blockName = blockNames[i] || '';
    const updatedBatches = blockState.batches.map((bt, idx) => {
      const rawBatch = String(bt.batch || '').trim();
      if (!rawBatch) return { ...bt, cek: '' };
      total++;

      const candidates = events
        .map((ev) => ({ ev, score: batchMatchScore(rawBatch, ev.batch) }))
        .filter((c) => c.score > 0 && c.ev.forms);

      let cekVal = '';
      if (candidates.length) {
        const sameMesin = candidates.filter((c) => c.ev.mesin === blockName);
        const pool = sameMesin.length ? sameMesin : candidates;
        const bestScore = Math.max(...pool.map((c) => c.score));
        const best = pool
          .filter((c) => c.score === bestScore)
          .sort((a, b) => {
            const aIn = a.ev.t && a.ev.t >= from && a.ev.t <= until ? 0 : 1;
            const bIn = b.ev.t && b.ev.t >= from && b.ev.t <= until ? 0 : 1;
            if (aIn !== bIn) return aIn - bIn;
            return (a.ev.t?.getTime() ?? 0) - (b.ev.t?.getTime() ?? 0);
          });
        // Utamakan form di sekitar jendela shift laporan ini.
        const inWindow = best.filter(({ ev }) => ev.t && ev.t >= from && ev.t <= until);
        const poolSorted = (inWindow.length ? inWindow : best)
          .slice()
          .sort((a, b) => (a.ev.t?.getTime() ?? 0) - (b.ev.t?.getTime() ?? 0));
        // Forms fOrBa asli: "Baut" (awal shift), "Ganti Batch",
        // "Ganti Batch, Roll Sama", "Ganti Roll", "Packing TS".
        // Satu batch sering punya form Baut lalu Ganti Batch beberapa menit
        // kemudian; tampilkan satu label saja dari form relevan paling awal.
        const firstRelevant = poolSorted.find(({ ev }) => {
          const f = ev.forms.trim().toLowerCase();
          return f === 'baut' || f.includes('awal') || f.includes('ganti batch');
        });
        // Shift 2: batch yang cek bautnya sudah dilakukan di shift 1 dan
        // tidak ada form cek baru di shift 2 berstatus LANJUTAN SHIFT 1.
        // Cut off tepat sebelum shift 2 mulai (shift 2 jam 14:00, cut off 13:59):
        // form sampai 13:59 milik shift 1, form 14:00 ke atas milik shift 2.
        const isRelevant = (f: string) =>
          f === 'baut' || f.includes('awal') || f.includes('ganti batch');
        const relevantAll = best.filter(({ ev }) => isRelevant(ev.forms.trim().toLowerCase()));
        const curFrom = opts.windowStart;
        const prevFrom = new Date(opts.windowStart.getTime() - 8 * 3600 * 1000);
        const hasCurrent = relevantAll.some(
          ({ ev }) => ev.t && ev.t >= curFrom && ev.t <= until
        );
        const hasPrevShift = relevantAll.some(
          ({ ev }) => ev.t && ev.t >= prevFrom && ev.t < curFrom
        );
        const firstCurrent =
          opts.shift === '2'
            ? relevantAll
                .filter(({ ev }) => ev.t && ev.t >= curFrom && ev.t <= until)
                .sort((a, b) => (a.ev.t?.getTime() ?? 0) - (b.ev.t?.getTime() ?? 0))[0]
            : undefined;
        if (opts.shift === '2' && !hasCurrent && hasPrevShift) {
          cekVal = 'LANJUTAN SHIFT 1';
        } else if (firstCurrent) {
          const f = firstCurrent.ev.forms.trim().toLowerCase();
          cekVal = f.includes('ganti batch') ? 'OK CEK GANTI BATCH' : 'OK CEK AWAL SHIFT';
        } else if (!firstRelevant) {
          cekVal = 'OK CEK BAUT';
        } else {
          const f = firstRelevant.ev.forms.trim().toLowerCase();
          cekVal = f.includes('ganti batch') ? 'OK CEK GANTI BATCH' : 'OK CEK AWAL SHIFT';
        }
        terisi++;
      } else if (
        opts.shift === '2' &&
        idx === 0 &&
        (bt.isCarryOver || /in\s*process|filling/i.test(bt.status))
      ) {
        cekVal = 'LANJUTAN SHIFT 1';
        terisi++;
      } else {
        // Tidak ada data fOrBa: kolom CEK BAUT dikosongkan saja.
        cekVal = '';
        belum.push(`${blockName} ${rawBatch}`);
      }
      return { ...bt, cek: cekVal };
    });
    return { batches: updatedBatches };
  });

  return { newState, terisi, total, belum };
};
