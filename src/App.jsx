import React, { useState, useMemo, useCallback } from "react";
import * as XLSX from "xlsx";
import {
  Upload, FileSpreadsheet, CheckCircle2, AlertTriangle, Download,
  ChevronDown, ChevronRight, ShieldCheck, X, Loader2, PlayCircle,
  FileWarning, FolderOpen, RefreshCw
} from "lucide-react";

/* ============================================================
   KONSTANTA & UTILITAS TANGGAL / HARI KERJA
   ============================================================ */

// Nama header kolom yang dicari di file Data SIKEU (deteksi otomatis posisi,
// supaya tidak patah kalau ada kolom tambahan seperti "Bulan" atau urutan berubah)
const HEADER_NOMOR_SPP = "Nomor SPP";
const HEADER_PENGUJI = "Nama Penguji";
const HEADER_TGL_DISTRIBUSI = "Tgl Distribusi";
const HEADER_JENIS_SPP = "Jenis SPP";
const HEADER_TGL_PENGUJIAN = "Tgl Pengujian";
const HEADER_TGL_TERIMA_KEMBALI = "Tgl Terima Kembali";
const HEADER_TGL_PENERBITAN_SPM = "Tgl Penerbitan SPM";
const HEADER_TGL_SPP = "Tanggal SPP";
const HEADER_END_CANDIDATES = [
  "Tgl Pengujian",
  "Tgl Pengembalian ke Penguji",
  "Tgl Dikembalikan ke PPK",
  "Tgl Pengajuan Kembali",
  "Tgl Terima Kembali",
  "Tgl Penerbitan SPM",
  "Tgl SP2D",
];

// Mapping Jenis SPP -> kode Peneliti, direname ke nama lengkap
const PENELITI_NAMES = {
  TAUFIK: "TAUFIK TRI UTOMO",
  KIMUL: "RIZKI MULYA",
  BLACK: "MUSLIM INDRA RIFAI",
};
const JENIS_SPP_TO_PENELITI_CODE = {
  "SPP Penggantian Uang Persediaan (SPP-GUP)": "TAUFIK",
  "SPP Pertanggungjawan Tambahan Uang Persediaan (SPP-PTUP)": "TAUFIK",
  "SPP Uang Persediaan (SPP-UP)": "TAUFIK",
  "SPP-LS Honorarium Narasumber": "KIMUL",
  "SPP-LS Honorarium Pjbt Pengadaan": "KIMUL",
  "SPP-LS Honorarium Tim Pelaksana Kegiatan": "KIMUL",
  "SPP-LS Honorarium Tim Pengelola Keuangan": "KIMUL",
  "SPP-LS Langganan Daya dan Jasa": "BLACK",
  "SPP-LS Perjalanan Dinas Jabatan": "KIMUL",
  "SPP-LS Perjalanan Dinas Jabatan Dalam Kota Kurang 8 Jam": "KIMUL",
  "SPP-LS Perjalanan Dinas Jabatan Diklat": "KIMUL",
  "SPP-LS Perjalanan Dinas Jabatan yang belum dilaksanakan (LS diawal)": "KIMUL",
  "SPP-LS Perjalanan Dinas Luar Negeri": "KIMUL",
  "SPP-LS Perjalanan Dinas Pindah Pensiun": "KIMUL",
  "SPP-LS Perjalanan Dinas Pindah Tipe A,B,C dan D": "KIMUL",
  "SPP-LS Perjalanan Dinas Pindah Tipe E dan F": "KIMUL",
  "SPP-LS Pesangon Pindah": "KIMUL",
  "SPP-LS RPATA Pembayaran Kontrak Non-Setditjen": "BLACK",
  "SPP-LS RPATA Pembayaran Kontrak Setditjen": "BLACK",
  "SPP-LS RPATA Penihilan Non-Setditjen": "BLACK",
  "SPP-LS RPATA Penihilan Setditjen": "BLACK",
  "SPP-LS Tagihan atas dasar Kuitansi": "TAUFIK",
  "SPP-LS Tagihan atas dasar Kuitansi (Bagian TIK dan Coretax)": "TAUFIK",
  "SPP-LS Tagihan atas dasar Kuitansi (Bagian Umum)": "BLACK",
  "SPP-LS Tagihan atas dasar Kuitansi (Sekretariat)": "BLACK",
  "SPP-LS Tagihan Kontraktual (Bagian TIK dan Coretax)": "TAUFIK",
  "SPP-LS Tagihan Kontraktual (Bagian Umum)": "BLACK",
  "SPP-LS Tagihan Kontraktual (Non Sekretariat)": "TAUFIK",
  "SPP-LS Tagihan Kontraktual (Sekretariat)": "BLACK",
  "SPP-LS Uang Lembur": "TAUFIK",
  "SPP-LS Uang Makan": "TAUFIK",
  "SPP-LS Perjalanan Dinas e-perjadin (LS ke Penerima)": "KIMUL",
  "SPP-LS Perjalanan Dinas e-Perjadin (Tunai)": "KIMUL",
  "SPP Penggantian Uang Persediaan KKP Belanja Barang": "TAUFIK",
  "SPP-LS Kekurangan Perjalanan Dinas Jabatan": "KIMUL",
  "SPP-LS Perjalanan Dinas e-Perjadin (Bagian UMUM)": "KIMUL",
  "SPP-LS Perjalanan Dinas KKP e-perjadin": "KIMUL",
  "SPP-LS Perjalanan Dinas Luar Negeri (LS diawal)": "KIMUL",
  "SPP Tambahan Uang Persediaan (SPP-TUP)": "TAUFIK",
  "SPP-LS Kuitansi E-Purchasing Sekretariat": "BLACK",
  "Kekurangan SPD Dit TPB": "KIMUL",
  "SPP-LS Kuitansi E-Purchasing Non Sekretariat": "TAUFIK",
  "SPP-LS Perjalanan Dinas e-Perjadin (Transfer PIC Kegiatan)": "KIMUL",
  "SPP-LS Perjalanan Dinas e-Perjadin (Transfer Ke Pelaksana SPD)": "KIMUL",
  "SPP-LS Pindah Pensiun": "KIMUL",
  "SPP Penggantian Uang Persediaan KKP Belanja Perjalanan Dinas Jabatan (e-perjadin)": "KIMUL",
  "SPP-LS RPATA Penampungan Non-Setditjen": "BLACK",
  "SPP-LS RPATA Penampungan Setditjen": "BLACK",
  "SPP-LS Honorarium Panitia Pengadaan": "KIMUL",
  "SPP-LS Perjalanan Dinas Kekurangan e-perjadin": "KIMUL",
};
function resolvePeneliti(jenisSPP) {
  if (!jenisSPP) return null;
  const code = JENIS_SPP_TO_PENELITI_CODE[String(jenisSPP).trim()];
  return code ? PENELITI_NAMES[code] : null;
}

function findColIndex(header, name) {
  const target = name.trim().toLowerCase();
  return header.findIndex(h => h != null && String(h).trim().toLowerCase() === target);
}

// Bangun peta kolom dari header suatu file (mencakup kolom untuk IKU Penguji & IKU Peneliti)
function buildColumnMap(header) {
  const nomorSPP = findColIndex(header, HEADER_NOMOR_SPP);
  const penguji = findColIndex(header, HEADER_PENGUJI);
  const tglDistribusi = findColIndex(header, HEADER_TGL_DISTRIBUSI);
  const endCols = HEADER_END_CANDIDATES.map(name => findColIndex(header, name)).filter(i => i !== -1);
  const jenisSPP = findColIndex(header, HEADER_JENIS_SPP);
  const tglPengujian = findColIndex(header, HEADER_TGL_PENGUJIAN);
  const tglTerimaKembali = findColIndex(header, HEADER_TGL_TERIMA_KEMBALI);
  const tglPenerbitanSPM = findColIndex(header, HEADER_TGL_PENERBITAN_SPM);
  const tglSPP = findColIndex(header, HEADER_TGL_SPP);

  const missing = [];
  if (nomorSPP === -1) missing.push(HEADER_NOMOR_SPP);
  if (penguji === -1) missing.push(HEADER_PENGUJI);
  if (tglDistribusi === -1) missing.push(HEADER_TGL_DISTRIBUSI);
  if (endCols.length === 0) missing.push("(salah satu kolom tanggal tindak lanjut)");
  if (jenisSPP === -1) missing.push(HEADER_JENIS_SPP);
  if (tglPengujian === -1) missing.push(HEADER_TGL_PENGUJIAN);
  if (tglTerimaKembali === -1) missing.push(HEADER_TGL_TERIMA_KEMBALI);
  if (tglPenerbitanSPM === -1) missing.push(HEADER_TGL_PENERBITAN_SPM);
  if (tglSPP === -1) missing.push(HEADER_TGL_SPP);

  return { nomorSPP, penguji, tglDistribusi, endCols, jenisSPP, tglPengujian, tglTerimaKembali, tglPenerbitanSPM, tglSPP, missing };
}

// Index kolom (0-based) di file MyIntress (header di baris 5 -> index 4)
const MYINTRESS_HEADER_ROW_INDEX = 4;
const MI_COL_NOSPPSPM = 4;  // E
const MI_COL_TGL_SPP = 7;   // H
const MI_COL_TGL_SPM = 8;   // I

function pad(n) { return String(n).padStart(2, "0"); }

function normalizeDate(d) {
  if (!d) return null;
  if (d instanceof Date && !isNaN(d)) {
    return new Date(Date.UTC(d.getFullYear(), d.getMonth(), d.getDate()));
  }
  return null;
}

function dateKey(d) {
  const n = normalizeDate(d);
  if (!n) return null;
  return `${n.getUTCFullYear()}-${pad(n.getUTCMonth() + 1)}-${pad(n.getUTCDate())}`;
}

function formatID(d) {
  const n = normalizeDate(d);
  if (!n) return "-";
  return `${pad(n.getUTCDate())}/${pad(n.getUTCMonth() + 1)}/${n.getUTCFullYear()}`;
}

// Parse string "YYYY-MM-DD" (format MyIntress) atau Date -> Date
function parseFlexibleDate(v) {
  if (v == null || v === "" || v === "-") return null;
  if (v instanceof Date && !isNaN(v)) return normalizeDate(v);
  const s = String(v).trim();
  let m = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (m) return new Date(Date.UTC(+m[1], +m[2] - 1, +m[3]));
  m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/);
  if (m) return new Date(Date.UTC(+m[3], +m[2] - 1, +m[1]));
  return null;
}

function businessDaysBetween(start, end, holidaySet) {
  const s = normalizeDate(start);
  const e = normalizeDate(end);
  if (!s || !e || e <= s) return 0;
  let count = 0;
  let cur = new Date(s);
  cur.setUTCDate(cur.getUTCDate() + 1);
  while (cur <= e) {
    const dow = cur.getUTCDay(); // 0=Sun, 6=Sat
    const key = dateKey(cur);
    if (dow !== 0 && dow !== 6 && !holidaySet.has(key)) count++;
    cur.setUTCDate(cur.getUTCDate() + 1);
  }
  return count;
}

// Ekstrak nomor SPP jadi integer, dari angka polos maupun string berpadding/suffix huruf ("000183", "04527T", 155)
function toIntSPP(v) {
  if (v == null) return null;
  if (typeof v === "number") return Math.round(v);
  const s = String(v).trim();
  const m = s.match(/(\d+)/);
  if (!m) return null;
  return parseInt(m[1], 10);
}

function fmtPct(x) {
  if (x == null || isNaN(x)) return "-";
  return x.toFixed(2).replace(".", ",") + "%";
}
function fmtNum(x) {
  if (x == null || isNaN(x)) return "-";
  return x.toFixed(2).replace(".", ",");
}

/* ============================================================
   BACA FILE XLSX
   ============================================================ */

function readFileAsArrayBuffer(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(reader.result);
    reader.onerror = reject;
    reader.readAsArrayBuffer(file);
  });
}

async function readSheetAOA(file, sheetIndex = 0) {
  const buf = await readFileAsArrayBuffer(file);
  const wb = XLSX.read(buf, { type: "array", cellDates: true });
  const ws = wb.Sheets[wb.SheetNames[sheetIndex]];
  return XLSX.utils.sheet_to_json(ws, { header: 1, defval: null, raw: true });
}

/* ============================================================
   PARSER TIAP JENIS FILE
   ============================================================ */

async function parseKertasKerjaFile(file) {
  const aoa = await readSheetAOA(file);
  const header = aoa[0] || [];
  const rows = aoa.slice(1).filter(r => r && r.some(c => c != null && c !== ""));
  return { fileName: file.name, header, rows };
}

async function parseHolidayFile(file) {
  const aoa = await readSheetAOA(file);
  const dates = [];
  for (const row of aoa) {
    for (const cell of row) {
      const d = parseFlexibleDate(cell);
      if (d) dates.push(d);
    }
  }
  return dates;
}

async function parseKeberatanFile(file) {
  const aoa = await readSheetAOA(file);
  const nums = new Set();
  for (const row of aoa) {
    for (const cell of row) {
      const n = toIntSPP(cell);
      if (n != null && !isNaN(n) && String(cell).trim() !== "") {
        // hindari header teks ikut kepasang; hanya terima yang benar2 mengandung digit dominan
        if (/\d/.test(String(cell))) nums.add(n);
      }
    }
  }
  return nums;
}

async function parseMyIntressFile(file) {
  const aoa = await readSheetAOA(file);
  const map = new Map();
  for (let i = MYINTRESS_HEADER_ROW_INDEX + 1; i < aoa.length; i++) {
    const row = aoa[i];
    if (!row) continue;
    const noSppSpm = row[MI_COL_NOSPPSPM];
    if (!noSppSpm) continue;
    const nomor = toIntSPP(noSppSpm);
    if (nomor == null) continue;
    map.set(nomor, {
      tglSPP: row[MI_COL_TGL_SPP],
      tglSPM: row[MI_COL_TGL_SPM],
    });
  }
  return map;
}

/* ============================================================
   ENGINE PERHITUNGAN
   ============================================================ */

function computeAll({ kkFiles, holidayDates, keberatan2hk, keberatan5hk, keberatanPeneliti, myIntressMap }) {
  const holidaySet = new Set(holidayDates.map(dateKey));

  // Gabungkan seluruh baris kertas kerja dari semua file (struktur asli dipertahankan utuh untuk export)
  const mergedHeader = kkFiles.length ? kkFiles[0].header : [];
  const mergedRows = [];
  for (const f of kkFiles) for (const r of f.rows) mergedRows.push(r);

  // Deteksi posisi kolom per file (robust terhadap kolom tambahan/berbeda urutan antar file)
  const fileColumnMaps = kkFiles.map(f => ({ file: f, cmap: buildColumnMap(f.header) }));
  const filesWithMissingCols = fileColumnMaps.filter(({ cmap }) => cmap.missing.length > 0);
  if (filesWithMissingCols.length > 0) {
    const msg = filesWithMissingCols
      .map(({ file, cmap }) => `"${file.fileName}" tidak menemukan kolom: ${cmap.missing.join(", ")}`)
      .join(" | ");
    throw new Error(`Struktur file Data SIKEU tidak sesuai. ${msg}`);
  }

  const perPenguji = {};
  const perPeneliti = {};
  const detailRows = [];
  const detailRowsPeneliti = [];
  const detailAll = [];
  const excludedList = [];
  const unmatchedJenisList = [];

  for (const { file, cmap } of fileColumnMaps) {
    for (const row of file.rows) {
      const pengujiRaw = row[cmap.penguji];
      if (!pengujiRaw || String(pengujiRaw).trim() === "") continue; // tanpa penguji -> diabaikan
      const penguji = String(pengujiRaw).trim();

      if (!perPenguji[penguji]) {
        perPenguji[penguji] = { tepat2: 0, terlambat2: 0, tepat5: 0, terlambat5: 0 };
      }

      const nomorSPP = toIntSPP(row[cmap.nomorSPP]);

      // ---------- KOMPONEN 2HK ----------
      let status2hk, hk2 = null, tglV = row[cmap.tglDistribusi], tglEnd2 = null;
      if (nomorSPP != null && keberatan2hk.has(nomorSPP)) {
        status2hk = "TEPAT (Keberatan)";
        perPenguji[penguji].tepat2++;
      } else {
        const candidates = cmap.endCols.map(c => normalizeDate(row[c])).filter(Boolean);
        const vDate = normalizeDate(tglV);
        if (vDate && candidates.length) {
          tglEnd2 = candidates.reduce((a, b) => (a < b ? a : b));
          hk2 = businessDaysBetween(vDate, tglEnd2, holidaySet);
          if (hk2 <= 2) {
            status2hk = "TEPAT";
            perPenguji[penguji].tepat2++;
          } else {
            status2hk = "TERLAMBAT";
            perPenguji[penguji].terlambat2++;
          }
        } else {
          status2hk = "DATA TIDAK LENGKAP";
          excludedList.push({
            nomorSPP: row[cmap.nomorSPP], penguji, komponen: "2HK",
            alasan: "Tanggal distribusi/tindak lanjut tidak lengkap",
          });
        }
      }

      // ---------- KOMPONEN 5HK ----------
      let status5hk, hk5 = null, tglSPP5 = null, tglSPM5 = null;
      const mi = nomorSPP != null ? myIntressMap.get(nomorSPP) : null;

      if (!mi) {
        status5hk = "TEPAT (Tidak Ditemukan di MyIntress)";
        perPenguji[penguji].tepat5++;
        excludedList.push({
          nomorSPP: row[cmap.nomorSPP], penguji, komponen: "5HK",
          alasan: "Nomor SPP tidak ditemukan di data MyIntress - otomatis dianggap TEPAT",
        });
      } else if (nomorSPP != null && keberatan5hk.has(nomorSPP)) {
        status5hk = "TEPAT (Keberatan)";
        perPenguji[penguji].tepat5++;
      } else {
        tglSPP5 = parseFlexibleDate(mi.tglSPP);
        tglSPM5 = parseFlexibleDate(mi.tglSPM);
        if (!tglSPM5) {
          status5hk = "TEPAT (SPM Belum Terbit)";
          perPenguji[penguji].tepat5++;
          excludedList.push({
            nomorSPP: row[cmap.nomorSPP], penguji, komponen: "5HK",
            alasan: "SPM belum terbit - otomatis dianggap TEPAT",
          });
        } else {
          hk5 = businessDaysBetween(tglSPP5, tglSPM5, holidaySet);
          if (hk5 <= 5) {
            status5hk = "TEPAT";
            perPenguji[penguji].tepat5++;
          } else {
            status5hk = "TERLAMBAT";
            perPenguji[penguji].terlambat5++;
          }
        }
      }

      detailRows.push({
        nomorSPP: row[cmap.nomorSPP], penguji,
        tglDistribusi: tglV, tglTindakLanjut2hk: tglEnd2, hk2, status2hk,
        tglSPP5, tglSPM5, hk5, status5hk,
      });

      // ---------- IKU PENELITI (3HK) ----------
      const jenisSPPRaw = row[cmap.jenisSPP];
      const peneliti = resolvePeneliti(jenisSPPRaw);
      let statusPeneliti = null, hkP = null;
      if (!peneliti) {
        unmatchedJenisList.push({ nomorSPP: row[cmap.nomorSPP], penguji, jenisSPP: jenisSPPRaw });
      } else {
        if (!perPeneliti[peneliti]) perPeneliti[peneliti] = { tepat: 0, terlambat: 0 };
        const tglMulai = normalizeDate(row[cmap.tglTerimaKembali]) || normalizeDate(row[cmap.tglPengujian]);
        const tglSelesai = normalizeDate(row[cmap.tglPenerbitanSPM]);
        if (nomorSPP != null && keberatanPeneliti.has(nomorSPP)) {
          statusPeneliti = "TEPAT (Keberatan)";
          perPeneliti[peneliti].tepat++;
        } else if (tglMulai && tglSelesai) {
          hkP = businessDaysBetween(tglMulai, tglSelesai, holidaySet);
          if (hkP <= 3) {
            statusPeneliti = "TEPAT";
            perPeneliti[peneliti].tepat++;
          } else {
            statusPeneliti = "TERLAMBAT";
            perPeneliti[peneliti].terlambat++;
          }
        } else {
          statusPeneliti = "TEPAT (Data Tidak Lengkap)";
          perPeneliti[peneliti].tepat++;
          excludedList.push({
            nomorSPP: row[cmap.nomorSPP], penguji: peneliti, komponen: "Peneliti (3HK)",
            alasan: "Tanggal terima kembali/pengujian atau tanggal penerbitan SPM tidak lengkap - otomatis dianggap TEPAT",
          });
        }
        detailRowsPeneliti.push({
          nomorSPP: row[cmap.nomorSPP], peneliti, jenisSPP: jenisSPPRaw,
          tglMulai, tglSelesai, hk: hkP, status: statusPeneliti,
        });
      }

      // Data gabungan per baris (untuk halaman detail ringkas di PDF)
      detailAll.push({
        nomorSPP: row[cmap.nomorSPP], tglSPP: normalizeDate(row[cmap.tglSPP]), penguji, peneliti,
        status2hk, hk2, status5hk, hk5, statusPeneliti, hkP,
      });
    }
  }

  // Rekap per penguji + IKU
  const names = Object.keys(perPenguji).sort((a, b) => a.localeCompare(b));
  const summary = names.map(name => {
    const d = perPenguji[name];
    const tot2 = d.tepat2 + d.terlambat2;
    const tot5 = d.tepat5 + d.terlambat5;
    const pct2 = tot2 ? (d.tepat2 / tot2) * 100 : null;
    const pct5 = tot5 ? (d.tepat5 / tot5) * 100 : null;
    const pctTotal = (pct2 != null && pct5 != null) ? (pct2 + pct5) / 2 : null;
    const iku = pctTotal != null ? 100 + ((pctTotal - 95) / 0.25) : null;
    return { name, ...d, tot2, tot5, pct2, pct5, pctTotal, iku };
  });

  const grand = summary.reduce((acc, s) => ({
    tepat2: acc.tepat2 + s.tepat2, terlambat2: acc.terlambat2 + s.terlambat2,
    tepat5: acc.tepat5 + s.tepat5, terlambat5: acc.terlambat5 + s.terlambat5,
  }), { tepat2: 0, terlambat2: 0, tepat5: 0, terlambat5: 0 });
  const gTot2 = grand.tepat2 + grand.terlambat2;
  const gTot5 = grand.tepat5 + grand.terlambat5;
  const gPct2 = gTot2 ? (grand.tepat2 / gTot2) * 100 : null;
  const gPct5 = gTot5 ? (grand.tepat5 / gTot5) * 100 : null;
  const gPctTotal = (gPct2 != null && gPct5 != null) ? (gPct2 + gPct5) / 2 : null;

  // Rekap per peneliti (IKU Peneliti - komponen tunggal 3HK)
  const penelitiNames = Object.keys(perPeneliti).sort((a, b) => a.localeCompare(b));
  const summaryPeneliti = penelitiNames.map(name => {
    const d = perPeneliti[name];
    const tot = d.tepat + d.terlambat;
    const pct = tot ? (d.tepat / tot) * 100 : null;
    const iku = pct != null ? 100 + ((pct - 95) / 0.25) : null;
    return { name, ...d, tot, pct, iku };
  });
  const grandPenelitiRaw = summaryPeneliti.reduce((acc, s) => ({
    tepat: acc.tepat + s.tepat, terlambat: acc.terlambat + s.terlambat,
  }), { tepat: 0, terlambat: 0 });
  const gTotP = grandPenelitiRaw.tepat + grandPenelitiRaw.terlambat;
  const gPctP = gTotP ? (grandPenelitiRaw.tepat / gTotP) * 100 : null;
  const grandPeneliti = { ...grandPenelitiRaw, tot: gTotP, pct: gPctP };

  // IKU Kepala Subbag Perbendaharaan - turunan langsung dari %Total Penguji & %Tepat Peneliti
  const pengujiPct = gPctTotal;
  const penelitiPct = gPctP;
  const gabunganPct = (pengujiPct != null && penelitiPct != null) ? pengujiPct * 0.5 + penelitiPct * 0.5 : null;
  const ikuKasubbag = gabunganPct != null ? 100 + ((gabunganPct - 95) / 0.25) : null;
  const kasubbag = { name: "CHRISTIAN YUSHIE", pengujiPct, penelitiPct, gabunganPct, iku: ikuKasubbag };

  // Urutkan data detail berdasarkan Tanggal SPP (menaik, dari awal tahun)
  detailAll.sort((a, b) => {
    if (!a.tglSPP && !b.tglSPP) return 0;
    if (!a.tglSPP) return 1;
    if (!b.tglSPP) return -1;
    return a.tglSPP - b.tglSPP;
  });

  return {
    summary,
    grand: { ...grand, tot2: gTot2, tot5: gTot5, pct2: gPct2, pct5: gPct5, pctTotal: gPctTotal },
    detailRows, excludedList, mergedHeader, mergedRows,
    summaryPeneliti, grandPeneliti, detailRowsPeneliti, unmatchedJenisList,
    kasubbag, detailAll,
  };
}

/* ============================================================
   EXPORT XLSX
   ============================================================ */

function downloadWorkbook(sheets, filename) {
  const wb = XLSX.utils.book_new();
  for (const { name, aoa } of sheets) {
    const ws = XLSX.utils.aoa_to_sheet(aoa);
    XLSX.utils.book_append_sheet(wb, ws, name);
  }
  XLSX.writeFile(wb, filename);
}

function exportRekapIKU(result) {
  const headerRow = ["NAMA PENGUJI", "2HK TEPAT", "2HK TERLAMBAT", "2HK %", "5HK TEPAT", "5HK TERLAMBAT", "5HK %", "% TOTAL", "IKU"];
  const summaryAOA = [
    ["REKAP IKU PENGUJI"],
    [`Dicetak: ${formatID(new Date())}`],
    [],
    headerRow,
    ...result.summary.map(s => [
      s.name, s.tepat2, s.terlambat2, s.pct2 != null ? +s.pct2.toFixed(2) : null,
      s.tepat5, s.terlambat5, s.pct5 != null ? +s.pct5.toFixed(2) : null,
      s.pctTotal != null ? +s.pctTotal.toFixed(2) : null,
      s.iku != null ? +s.iku.toFixed(2) : null,
    ]),
    ["TOTAL", result.grand.tepat2, result.grand.terlambat2,
      result.grand.pct2 != null ? +result.grand.pct2.toFixed(2) : null,
      result.grand.tepat5, result.grand.terlambat5,
      result.grand.pct5 != null ? +result.grand.pct5.toFixed(2) : null,
      result.grand.pctTotal != null ? +result.grand.pctTotal.toFixed(2) : null,
      null],
  ];

  const wsSummary = XLSX.utils.aoa_to_sheet(summaryAOA);
  const headerRowIdx = 3; // 0-based index of headerRow in summaryAOA
  const lastRowIdx = summaryAOA.length - 1;
  const lastCol = headerRow.length - 1;

  wsSummary["!cols"] = [
    { wch: 32 }, { wch: 10 }, { wch: 12 }, { wch: 8 },
    { wch: 10 }, { wch: 12 }, { wch: 8 }, { wch: 10 }, { wch: 9 },
  ];
  wsSummary["!merges"] = [
    { s: { r: 0, c: 0 }, e: { r: 0, c: lastCol } },
    { s: { r: 1, c: 0 }, e: { r: 1, c: lastCol } },
  ];
  wsSummary["!autofilter"] = { ref: XLSX.utils.encode_range({ s: { r: headerRowIdx, c: 0 }, e: { r: lastRowIdx, c: lastCol } }) };

  const titleStyle = { font: { bold: true, sz: 14, color: { rgb: "1B2A41" } } };
  const subtitleStyle = { font: { italic: true, sz: 9, color: { rgb: "2E4159" } } };
  const headerStyle = { font: { bold: true, color: { rgb: "FFFFFF" } }, fill: { fgColor: { rgb: "1B2A41" } }, alignment: { horizontal: "center", vertical: "center" } };
  const totalStyle = { font: { bold: true }, fill: { fgColor: { rgb: "EEEBE0" } } };
  const pctFmt = '0.00"%"';
  const numFmt = "0.00";

  const setCell = (r, c, style, z) => {
    const addr = XLSX.utils.encode_cell({ r, c });
    if (!wsSummary[addr]) return;
    wsSummary[addr].s = style;
    if (z) wsSummary[addr].z = z;
  };

  setCell(0, 0, titleStyle);
  setCell(1, 0, subtitleStyle);
  for (let c = 0; c <= lastCol; c++) setCell(headerRowIdx, c, headerStyle);
  for (let r = headerRowIdx + 1; r <= lastRowIdx; r++) {
    const isTotal = r === lastRowIdx;
    [3, 6, 7].forEach(c => setCell(r, c, isTotal ? totalStyle : {}, pctFmt));
    setCell(r, 8, isTotal ? totalStyle : {}, numFmt);
    if (isTotal) for (let c = 0; c <= lastCol; c++) setCell(r, c, totalStyle);
  }

  const detailAOA = [
    ["Nomor SPP", "Nama Penguji", "Tgl Distribusi", "Tgl Tindak Lanjut (2HK)", "HK 2HK", "Status 2HK",
      "Tgl SPP (5HK)", "Tgl SPM (5HK)", "HK 5HK", "Status 5HK"],
    ...result.detailRows.map(r => [
      r.nomorSPP, r.penguji, formatID(r.tglDistribusi), formatID(r.tglTindakLanjut2hk), r.hk2, r.status2hk,
      formatID(r.tglSPP5), formatID(r.tglSPM5), r.hk5, r.status5hk,
    ]),
  ];
  const wsDetail = XLSX.utils.aoa_to_sheet(detailAOA);
  wsDetail["!cols"] = [
    { wch: 12 }, { wch: 28 }, { wch: 14 }, { wch: 20 }, { wch: 8 }, { wch: 16 },
    { wch: 12 }, { wch: 12 }, { wch: 8 }, { wch: 20 },
  ];
  wsDetail["!autofilter"] = { ref: XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: detailAOA.length - 1, c: 9 } }) };
  for (let c = 0; c < 10; c++) {
    const addr = XLSX.utils.encode_cell({ r: 0, c });
    if (wsDetail[addr]) wsDetail[addr].s = headerStyle;
  }

  // ---- Sheet Summary Peneliti (% ditampilkan sebelum IKU sesuai permintaan) ----
  const headerRowP = ["NAMA PENELITI", "TEPAT", "TERLAMBAT", "% TEPAT", "IKU"];
  const summaryPAOA = [
    ["REKAP IKU PENELITI"],
    [`Dicetak: ${formatID(new Date())}`],
    [],
    headerRowP,
    ...result.summaryPeneliti.map(s => [
      s.name, s.tepat, s.terlambat,
      s.pct != null ? +s.pct.toFixed(2) : null,
      s.iku != null ? +s.iku.toFixed(2) : null,
    ]),
    ["TOTAL", result.grandPeneliti.tepat, result.grandPeneliti.terlambat,
      result.grandPeneliti.pct != null ? +result.grandPeneliti.pct.toFixed(2) : null,
      null],
  ];
  const wsSummaryP = XLSX.utils.aoa_to_sheet(summaryPAOA);
  const headerRowIdxP = 3;
  const lastRowIdxP = summaryPAOA.length - 1;
  const lastColP = headerRowP.length - 1;
  wsSummaryP["!cols"] = [{ wch: 26 }, { wch: 9 }, { wch: 11 }, { wch: 10 }, { wch: 9 }];
  wsSummaryP["!merges"] = [
    { s: { r: 0, c: 0 }, e: { r: 0, c: lastColP } },
    { s: { r: 1, c: 0 }, e: { r: 1, c: lastColP } },
  ];
  const setCellP = (r, c, style, z) => {
    const addr = XLSX.utils.encode_cell({ r, c });
    if (!wsSummaryP[addr]) return;
    wsSummaryP[addr].s = style;
    if (z) wsSummaryP[addr].z = z;
  };
  setCellP(0, 0, titleStyle);
  setCellP(1, 0, subtitleStyle);
  for (let c = 0; c <= lastColP; c++) setCellP(headerRowIdxP, c, headerStyle);
  for (let r = headerRowIdxP + 1; r <= lastRowIdxP; r++) {
    const isTotal = r === lastRowIdxP;
    setCellP(r, 3, isTotal ? totalStyle : {}, pctFmt);
    setCellP(r, 4, isTotal ? totalStyle : {}, numFmt);
    if (isTotal) for (let c = 0; c <= lastColP; c++) setCellP(r, c, totalStyle);
  }

  const detailPAOA = [
    ["Nomor SPP", "Nama Peneliti", "Jenis SPP", "Tgl Mulai", "Tgl Penerbitan SPM", "HK", "Status"],
    ...result.detailRowsPeneliti.map(r => [
      r.nomorSPP, r.peneliti, r.jenisSPP, formatID(r.tglMulai), formatID(r.tglSelesai), r.hk, r.status,
    ]),
  ];
  const wsDetailP = XLSX.utils.aoa_to_sheet(detailPAOA);
  wsDetailP["!cols"] = [{ wch: 12 }, { wch: 20 }, { wch: 40 }, { wch: 12 }, { wch: 16 }, { wch: 6 }, { wch: 16 }];
  wsDetailP["!autofilter"] = { ref: XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: detailPAOA.length - 1, c: 6 } }) };
  for (let c = 0; c < 7; c++) {
    const addr = XLSX.utils.encode_cell({ r: 0, c });
    if (wsDetailP[addr]) wsDetailP[addr].s = headerStyle;
  }

  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, wsSummary, "Summary Penguji");
  XLSX.utils.book_append_sheet(wb, wsDetail, "Data Detail Penguji");
  XLSX.utils.book_append_sheet(wb, wsSummaryP, "Summary Peneliti");
  XLSX.utils.book_append_sheet(wb, wsDetailP, "Data Detail Peneliti");
  XLSX.writeFile(wb, "Rekap_IKU_Penguji.xlsx", { cellStyles: true });
}

function exportKompilasiDataSikeu(result) {
  downloadWorkbook([
    { name: "KERTAS KERJA", aoa: [result.mergedHeader, ...result.mergedRows] },
  ], "Kompilasi_Data_SIKEU.xlsx");
}

function exportHariLibur(holidayDates) {
  const sorted = [...holidayDates].sort((a, b) => a - b);
  downloadWorkbook([
    { name: "Hari Libur", aoa: [["Tanggal"], ...sorted.map(d => [formatID(d)])] },
  ], "Daftar_Hari_Libur.xlsx");
}

function exportKeberatan(set, filename) {
  const sorted = [...set].sort((a, b) => a - b);
  downloadWorkbook([
    { name: "Keberatan", aoa: [["Nomor SPP"], ...sorted.map(n => [n])] },
  ], filename);
}

function downloadTemplateHariLibur() {
  downloadWorkbook([
    { name: "Hari Libur", aoa: [["Tanggal"], ["01/01/2026"], ["17/08/2026"]] },
  ], "Format_Impor_Hari_Libur.xlsx");
}

function downloadTemplateKeberatan(label, filename) {
  downloadWorkbook([
    { name: "Keberatan", aoa: [["Nomor SPP"], ["183"], ["1170"]] },
  ], filename);
}

function exportDikecualikan(excludedList) {
  downloadWorkbook([
    { name: "Dikecualikan", aoa: [["Nomor SPP", "Nama Penguji", "Komponen", "Alasan"],
      ...excludedList.map(e => [e.nomorSPP, e.penguji, e.komponen, e.alasan])] },
  ], "Daftar_Dikecualikan.xlsx");
}

function exportUnmatchedJenis(unmatchedJenisList) {
  downloadWorkbook([
    { name: "Jenis SPP Tidak Dikenali", aoa: [["Nomor SPP", "Nama Penguji", "Jenis SPP"],
      ...unmatchedJenisList.map(e => [e.nomorSPP, e.penguji, e.jenisSPP])] },
  ], "Jenis_SPP_Tidak_Dikenali.xlsx");
}

/* ============================================================
   KOMPONEN UI
   ============================================================ */

const INK = "#1B2A41";
const INK2 = "#2E4159";
const PAPER = "#EEEBE0";
const PAPER2 = "#F8F6EF";
const LINE = "#CBC3AA";
const GOLD = "#A9822F";
const TEPAT_C = "#3F6B4F";
const TERLAMBAT_C = "#A8432F";

function UploadSlot({ step, title, desc, multiple, accept, files, onFiles, onRemove, required, onDownloadTemplate }) {
  const inputId = `upload-${step}`;
  return (
    <div className="flex gap-4 py-5" style={{ borderBottom: `1px solid ${LINE}` }}>
      <div className="flex-shrink-0 w-9 h-9 rounded-full flex items-center justify-center font-serif text-sm"
        style={{ background: INK, color: PAPER2, fontFamily: "'IBM Plex Serif', serif" }}>
        {step}
      </div>
      <div className="flex-1 min-w-0">
        <div className="flex items-baseline gap-2 flex-wrap">
          <h3 className="font-semibold text-[15px]" style={{ color: INK, fontFamily: "'IBM Plex Serif', serif" }}>
            {title}
          </h3>
          {required && <span className="text-[11px] tracking-wide uppercase" style={{ color: GOLD }}>wajib</span>}
        </div>
        <p className="text-[13px] mt-0.5 mb-3" style={{ color: INK2 }}>{desc}</p>

        <div className="flex items-center gap-2 flex-wrap">
          <label htmlFor={inputId}
            className="inline-flex items-center gap-2 px-3 py-2 rounded cursor-pointer text-[13px] font-medium transition"
            style={{ background: PAPER2, border: `1px solid ${LINE}`, color: INK }}>
            <Upload size={14} />
            {multiple ? "Pilih file (bisa lebih dari satu)" : "Pilih file"}
          </label>
          {onDownloadTemplate && (
            <button onClick={onDownloadTemplate}
              className="inline-flex items-center gap-1.5 px-3 py-2 rounded text-[13px] font-medium transition"
              style={{ background: "transparent", border: `1px dashed ${LINE}`, color: INK2 }}>
              <Download size={13} />
              Unduh format impor
            </button>
          )}
        </div>
        <input id={inputId} type="file" accept={accept} multiple={multiple} className="hidden"
          onChange={(e) => { onFiles(Array.from(e.target.files || [])); e.target.value = ""; }} />

        {files && files.length > 0 && (
          <ul className="mt-3 space-y-1.5">
            {files.map((f, i) => (
              <li key={i} className="flex items-center gap-2 text-[13px] px-2.5 py-1.5 rounded"
                style={{ background: "#FFFFFF", border: `1px solid ${LINE}` }}>
                <FileSpreadsheet size={14} style={{ color: TEPAT_C }} className="flex-shrink-0" />
                <span className="truncate flex-1" style={{ color: INK }}>{f.name}</span>
                <button onClick={() => onRemove(i)} className="flex-shrink-0 opacity-60 hover:opacity-100">
                  <X size={13} />
                </button>
              </li>
            ))}
          </ul>
        )}
      </div>
    </div>
  );
}

function StatusPill({ status }) {
  const isTepat = status && status.startsWith("TEPAT");
  const isExcluded = status === "DATA TIDAK LENGKAP";
  const color = isExcluded ? INK2 : (isTepat ? TEPAT_C : TERLAMBAT_C);
  return (
    <span className="text-[11px] font-medium px-1.5 py-0.5 rounded" style={{ color, background: `${color}18` }}>
      {status}
    </span>
  );
}

function DetailPanel({ penguji, detailRows }) {
  const late2 = detailRows.filter(r => r.penguji === penguji && r.status2hk === "TERLAMBAT");
  const late5 = detailRows.filter(r => r.penguji === penguji && r.status5hk === "TERLAMBAT");

  return (
    <div className="px-4 py-4 grid md:grid-cols-2 gap-4" style={{ background: PAPER2 }}>
      <div>
        <p className="text-[12px] font-semibold uppercase tracking-wide mb-2" style={{ color: INK2 }}>
          Terlambat 2HK ({late2.length})
        </p>
        {late2.length === 0 ? (
          <p className="text-[13px] italic" style={{ color: INK2 }}>Tidak ada keterlambatan.</p>
        ) : (
          <table className="w-full text-[12px]">
            <thead>
              <tr style={{ color: INK2 }}>
                <th className="text-left font-medium pb-1">No. SPP</th>
                <th className="text-left font-medium pb-1">Distribusi</th>
                <th className="text-left font-medium pb-1">Tindak Lanjut</th>
                <th className="text-right font-medium pb-1">HK</th>
              </tr>
            </thead>
            <tbody>
              {late2.map((r, i) => (
                <tr key={i} style={{ borderTop: `1px solid ${LINE}` }}>
                  <td className="py-1 font-mono">{r.nomorSPP}</td>
                  <td className="py-1">{formatID(r.tglDistribusi)}</td>
                  <td className="py-1">{formatID(r.tglTindakLanjut2hk)}</td>
                  <td className="py-1 text-right font-mono" style={{ color: TERLAMBAT_C }}>{r.hk2}</td>
                </tr>
              ))}
            </tbody>
          </table>
        )}
      </div>
      <div>
        <p className="text-[12px] font-semibold uppercase tracking-wide mb-2" style={{ color: INK2 }}>
          Terlambat 5HK ({late5.length})
        </p>
        {late5.length === 0 ? (
          <p className="text-[13px] italic" style={{ color: INK2 }}>Tidak ada keterlambatan.</p>
        ) : (
          <table className="w-full text-[12px]">
            <thead>
              <tr style={{ color: INK2 }}>
                <th className="text-left font-medium pb-1">No. SPP</th>
                <th className="text-left font-medium pb-1">Tgl SPP</th>
                <th className="text-left font-medium pb-1">Tgl SPM</th>
                <th className="text-right font-medium pb-1">HK</th>
              </tr>
            </thead>
            <tbody>
              {late5.map((r, i) => (
                <tr key={i} style={{ borderTop: `1px solid ${LINE}` }}>
                  <td className="py-1 font-mono">{r.nomorSPP}</td>
                  <td className="py-1">{formatID(r.tglSPP5)}</td>
                  <td className="py-1">{formatID(r.tglSPM5)}</td>
                  <td className="py-1 text-right font-mono" style={{ color: TERLAMBAT_C }}>{r.hk5}</td>
                </tr>
              ))}
            </tbody>
          </table>
        )}
      </div>
    </div>
  );
}

/* ============================================================
   PDF GENERATOR MURNI JAVASCRIPT (tanpa library eksternal)
   Menulis langsung struktur file PDF (objek, content stream, xref)
   supaya bisa didownload lewat pola Blob yang sama seperti file xlsx.
   ============================================================ */

function pdfEscape(str) {
  return String(str)
    .replace(/[^\x20-\x7E]/g, "?") // amankan karakter non-ASCII (jaga byte-offset xref tetap akurat)
    .replace(/\\/g, "\\\\")
    .replace(/\(/g, "\\(")
    .replace(/\)/g, "\\)");
}

function buildPdfBytes(result) {
  const PAGE_W = 595, PAGE_H = 842; // A4 potrait, dalam point
  const MARGIN = 32;
  const ROW_H = 15;
  const HEADER_ROW_H = 17;
  const COLS = [148, 44, 54, 42, 44, 54, 42, 47, 41]; // Nama,T,L,%,T,L,%,%Total,IKU (muat di lebar A4 potrait)
  const COL_LABELS2 = ["Tepat", "Terlambat", "%", "Tepat", "Terlambat", "%"];
  const tableW = COLS.reduce((a, b) => a + b, 0);
  const inkC = [0.106, 0.165, 0.255];      // #1B2A41
  const ink2C = [0.180, 0.255, 0.349];     // #2E4159
  const lineC = [0.796, 0.765, 0.667];     // #CBC3AA
  const paperC = [0.933, 0.922, 0.878];    // #EEEBE0
  const stripeC = [0.973, 0.965, 0.937];   // #F8F6EF
  const terlambatC = [0.659, 0.263, 0.184]; // #A8432F
  const whiteC = [1, 1, 1];

  function colX(i) { return MARGIN + COLS.slice(0, i).reduce((a, b) => a + b, 0); }

  // Bangun daftar baris data (+ baris TOTAL di akhir)
  const rows = result.summary.map(s => ({
    cells: [s.name, String(s.tepat2), String(s.terlambat2 || "-"), fmtPct(s.pct2),
      String(s.tepat5), String(s.terlambat5 || "-"), fmtPct(s.pct5), fmtPct(s.pctTotal), fmtNum(s.iku)],
    lateFlags: [false, s.terlambat2 > 0, false, false, s.terlambat5 > 0, false, false, false, false],
  }));
  rows.push({
    cells: ["TOTAL", String(result.grand.tepat2), String(result.grand.terlambat2 || "-"), fmtPct(result.grand.pct2),
      String(result.grand.tepat5), String(result.grand.terlambat5 || "-"), fmtPct(result.grand.pct5),
      fmtPct(result.grand.pctTotal), "-"],
    isTotal: true,
  });

  // Hitung berapa baris muat di halaman pertama (ada judul) vs halaman berikutnya
  const titleBlockH = 62;
  const headerBlockH = HEADER_ROW_H * 2;
  const usableH = PAGE_H - MARGIN * 2;
  const firstPageRows = Math.max(1, Math.floor((usableH - titleBlockH - headerBlockH) / ROW_H));
  const otherPageRows = Math.max(1, Math.floor((usableH - headerBlockH) / ROW_H));

  const pages = [];
  let idx = 0, first = true;
  while (idx < rows.length) {
    const cap = first ? firstPageRows : otherPageRows;
    pages.push({ rows: rows.slice(idx, idx + cap), withTitle: first, startIdx: idx });
    idx += cap;
    first = false;
  }
  if (pages.length === 0) pages.push({ rows: [], withTitle: true, startIdx: 0 });

  // ---- Bangun content stream tiap halaman ----
  function rectOp(x, y, w, h, color) {
    return `${color[0]} ${color[1]} ${color[2]} rg\n${x.toFixed(2)} ${y.toFixed(2)} ${w.toFixed(2)} ${h.toFixed(2)} re f\n`;
  }
  function textOp(x, y, size, text, bold, color) {
    const font = bold ? "F2" : "F1";
    return `${color[0]} ${color[1]} ${color[2]} rg\nBT /${font} ${size} Tf 1 0 0 1 ${x.toFixed(2)} ${y.toFixed(2)} Tm (${pdfEscape(text)}) Tj ET\n`;
  }
  function lineOp(x1, y1, x2, y2, color, w) {
    return `${color[0]} ${color[1]} ${color[2]} RG\n${w} w\n${x1.toFixed(2)} ${y1.toFixed(2)} m ${x2.toFixed(2)} ${y2.toFixed(2)} l S\n`;
  }

  const contents = pages.map((page, pageIdx) => {
    let ops = "";
    let cursorTop = PAGE_H - MARGIN;

    if (page.withTitle) {
      ops += textOp(MARGIN, cursorTop - 10, 8, "SUBBAGIAN PERBENDAHARAAN - BAGIAN KEUANGAN", false, [0.663, 0.51, 0.184]);
      ops += textOp(MARGIN, cursorTop - 28, 16, "Rekap IKU Penguji", true, inkC);
      ops += textOp(MARGIN, cursorTop - 44, 8.5, `Dicetak: ${formatID(new Date())}`, false, ink2C);
      cursorTop -= 62;
    }

    // Header tabel (2 baris)
    ops += rectOp(MARGIN, cursorTop - HEADER_ROW_H, tableW, HEADER_ROW_H, inkC);
    ops += rectOp(MARGIN, cursorTop - HEADER_ROW_H * 2, tableW, HEADER_ROW_H, ink2C);
    ops += textOp(colX(0) + 3, cursorTop - HEADER_ROW_H - 6, 6.5, "NAMA PENGUJI", true, whiteC);
    const label2hkCenter = colX(1) + (COLS[1] + COLS[2] + COLS[3]) / 2;
    const label5hkCenter = colX(4) + (COLS[4] + COLS[5] + COLS[6]) / 2;
    const lbl2hk = "KECEPATAN 2HK", lbl5hk = "SPP KE SPM 5HK";
    ops += textOp(label2hkCenter - lbl2hk.length * 1.75, cursorTop - 11, 6.5, lbl2hk, true, whiteC);
    ops += textOp(label5hkCenter - lbl5hk.length * 1.75, cursorTop - 11, 6.5, lbl5hk, true, whiteC);
    ops += textOp(colX(7) + 4, cursorTop - HEADER_ROW_H - 6, 6.5, "%TOTAL", true, whiteC);
    ops += textOp(colX(8) + 10, cursorTop - HEADER_ROW_H - 6, 6.5, "IKU", true, whiteC);
    [1, 2, 3, 4, 5, 6].forEach((ci, i) => {
      const w = COLS[ci];
      const label = COL_LABELS2[i];
      ops += textOp(colX(ci) + w - 3 - label.length * 3.2, cursorTop - HEADER_ROW_H - 6, 6.3, label, true, whiteC);
    });
    cursorTop -= HEADER_ROW_H * 2;

    page.rows.forEach((row, i) => {
      const globalIdx = page.startIdx + i;
      const bg = row.isTotal ? paperC : (globalIdx % 2 ? stripeC : whiteC);
      ops += rectOp(MARGIN, cursorTop - ROW_H, tableW, ROW_H, bg);
      const baseline = cursorTop - ROW_H + 4.5;
      row.cells.forEach((cell, ci) => {
        const w = COLS[ci];
        const isLate = row.lateFlags && row.lateFlags[ci];
        const color = isLate ? terlambatC : inkC;
        if (ci === 0) {
          const name = String(cell).length > 26 ? String(cell).slice(0, 25) + "." : String(cell);
          ops += textOp(colX(0) + 3, baseline, 6.8, name, !!row.isTotal, color);
        } else {
          const textW = String(cell).length * (row.isTotal ? 3.7 : 3.5);
          ops += textOp(colX(ci) + w - 3 - textW, baseline, 6.8, cell, !!row.isTotal || ci === 8, color);
        }
      });
      cursorTop -= ROW_H;
    });

    // Garis luar tabel tipis
    ops += lineOp(MARGIN, cursorTop, MARGIN + tableW, cursorTop, lineC, 0.5);

    return ops;
  });

  // ---- Halaman IKU Peneliti (tabel komponen tunggal 3HK) ----
  const COLS_P = [220, 70, 80, 70, 60];
  const tableWP = COLS_P.reduce((a, b) => a + b, 0);
  function colXP(i) { return MARGIN + COLS_P.slice(0, i).reduce((a, b) => a + b, 0); }

  const rowsP = (result.summaryPeneliti || []).map(s => ({
    cells: [s.name, String(s.tepat), String(s.terlambat || "-"), fmtPct(s.pct), fmtNum(s.iku)],
    lateFlag: s.terlambat > 0,
  }));
  rowsP.push({
    cells: ["TOTAL", String(result.grandPeneliti.tepat), String(result.grandPeneliti.terlambat || "-"),
      fmtPct(result.grandPeneliti.pct), "-"],
    isTotal: true,
  });

  const titleBlockHP = 62;
  const headerBlockHP = HEADER_ROW_H;
  const firstPageRowsP = Math.max(1, Math.floor((usableH - titleBlockHP - headerBlockHP) / ROW_H));
  const otherPageRowsP = Math.max(1, Math.floor((usableH - headerBlockHP) / ROW_H));

  const pagesP = [];
  let idxP = 0, firstP = true;
  while (idxP < rowsP.length) {
    const cap = firstP ? firstPageRowsP : otherPageRowsP;
    pagesP.push({ rows: rowsP.slice(idxP, idxP + cap), withTitle: firstP, startIdx: idxP });
    idxP += cap;
    firstP = false;
  }
  if (pagesP.length === 0) pagesP.push({ rows: [], withTitle: true, startIdx: 0 });

  const contentsP = pagesP.map(page => {
    let ops = "";
    let cursorTop = PAGE_H - MARGIN;

    if (page.withTitle) {
      ops += textOp(MARGIN, cursorTop - 10, 8, "SUBBAGIAN PERBENDAHARAAN - BAGIAN KEUANGAN", false, [0.663, 0.51, 0.184]);
      ops += textOp(MARGIN, cursorTop - 28, 16, "Rekap IKU Peneliti", true, inkC);
      ops += textOp(MARGIN, cursorTop - 44, 8.5, `Dicetak: ${formatID(new Date())}`, false, ink2C);
      cursorTop -= 62;
    }

    ops += rectOp(MARGIN, cursorTop - HEADER_ROW_H, tableWP, HEADER_ROW_H, inkC);
    const headersP = ["NAMA PENELITI", "TEPAT", "TERLAMBAT", "% TEPAT", "IKU"];
    headersP.forEach((label, ci) => {
      if (ci === 0) ops += textOp(colXP(0) + 4, cursorTop - HEADER_ROW_H + 5, 8, label, true, whiteC);
      else {
        const w = COLS_P[ci];
        const textW = label.length * 4.2;
        ops += textOp(colXP(ci) + w - 4 - textW, cursorTop - HEADER_ROW_H + 5, 8, label, true, whiteC);
      }
    });
    cursorTop -= HEADER_ROW_H;

    page.rows.forEach((row, i) => {
      const globalIdx = page.startIdx + i;
      const bg = row.isTotal ? paperC : (globalIdx % 2 ? stripeC : whiteC);
      ops += rectOp(MARGIN, cursorTop - ROW_H, tableWP, ROW_H, bg);
      const baseline = cursorTop - ROW_H + 5;
      row.cells.forEach((cell, ci) => {
        const w = COLS_P[ci];
        const color = (ci === 2 && row.lateFlag) ? terlambatC : inkC;
        if (ci === 0) {
          ops += textOp(colXP(0) + 4, baseline, 8, cell, !!row.isTotal, color);
        } else {
          const textW = String(cell).length * (row.isTotal ? 4.3 : 4.1);
          ops += textOp(colXP(ci) + w - 4 - textW, baseline, 8, cell, !!row.isTotal || ci === 4, color);
        }
      });
      cursorTop -= ROW_H;
    });

    ops += lineOp(MARGIN, cursorTop, MARGIN + tableWP, cursorTop, lineC, 0.5);
    return ops;
  });

  // ---- Halaman IKU Kepala Subbag Perbendaharaan ----
  const contentKasubbag = (() => {
    let ops = "";
    let cursorTop = PAGE_H - MARGIN;
    ops += textOp(MARGIN, cursorTop - 10, 8, "SUBBAGIAN PERBENDAHARAAN - BAGIAN KEUANGAN", false, [0.663, 0.51, 0.184]);
    ops += textOp(MARGIN, cursorTop - 28, 16, "IKU Kepala Subbag Perbendaharaan", true, inkC);
    ops += textOp(MARGIN, cursorTop - 44, 8.5, `Dicetak: ${formatID(new Date())}`, false, ink2C);
    cursorTop -= 80;

    const k = result.kasubbag || {};
    ops += textOp(MARGIN, cursorTop, 12.5, k.name || "-", true, inkC);
    cursorTop -= 26;

    const boxW = 320;
    const rowsK = [
      ["% Penguji", fmtPct(k.pengujiPct)],
      ["% Peneliti", fmtPct(k.penelitiPct)],
      ["Gabungan (50% : 50%)", fmtPct(k.gabunganPct)],
    ];
    rowsK.forEach(([label, value], i) => {
      ops += rectOp(MARGIN, cursorTop - 22, boxW, 22, i % 2 ? stripeC : whiteC);
      ops += textOp(MARGIN + 8, cursorTop - 15, 9.5, label, false, inkC);
      ops += textOp(MARGIN + boxW - 8 - String(value).length * 5, cursorTop - 15, 9.5, value, false, inkC);
      cursorTop -= 22;
    });
    ops += lineOp(MARGIN, cursorTop, MARGIN + boxW, cursorTop, lineC, 0.5);
    cursorTop -= 16;

    ops += rectOp(MARGIN, cursorTop - 34, boxW, 34, paperC);
    ops += textOp(MARGIN + 8, cursorTop - 22, 11, "IKU", true, inkC);
    const ikuStr = fmtNum(k.iku);
    ops += textOp(MARGIN + boxW - 12 - ikuStr.length * 8, cursorTop - 24, 16, ikuStr, true, [0.663, 0.51, 0.184]);
    cursorTop -= 34;
    ops += lineOp(MARGIN, cursorTop, MARGIN + boxW, cursorTop, inkC, 1);

    return ops;
  })();

  // ---- Halaman Detail Data Tagihan (No.SPP, Tgl SPP, Penguji, Peneliti, status Kecepatan Uji/Jangka Waktu SPP-SPM/Kecepatan Penelitian) ----
  const COLS_D = [40, 50, 115, 95, 55, 75, 65];
  const tableWD = COLS_D.reduce((a, b) => a + b, 0);
  function colXD(i) { return MARGIN + COLS_D.slice(0, i).reduce((a, b) => a + b, 0); }

  function shortStatus(status, hk) {
    if (status == null) return "-";
    if (status.startsWith("TEPAT")) return hk != null ? `Y (${hk})` : "Y";
    if (status === "TERLAMBAT") return hk != null ? `N (${hk})` : "N";
    return "-";
  }
  function truncate(s, n) {
    s = String(s == null ? "-" : s);
    return s.length > n ? s.slice(0, n - 1) + "." : s;
  }
  function padNoSpp(n) {
    if (n == null) return "-";
    const digits = String(n).replace(/\D/g, "");
    return digits ? digits.padStart(5, "0") : String(n);
  }

  const rowsD = (result.detailAll || []).map(r => ({
    cells: [
      padNoSpp(r.nomorSPP),
      formatID(r.tglSPP),
      truncate(r.penguji, 20),
      truncate(r.peneliti, 16),
      shortStatus(r.status2hk, r.hk2),
      shortStatus(r.status5hk, r.hk5),
      shortStatus(r.statusPeneliti, r.hkP),
    ],
    lateFlags: [false, false, false, false,
      r.status2hk === "TERLAMBAT", r.status5hk === "TERLAMBAT", r.statusPeneliti === "TERLAMBAT"],
  }));

  const ROW_H_D = 12.5;
  const titleBlockHD = 58;
  const headerBlockHD = 24; // header 2 baris supaya label panjang muat tanpa perlu landscape
  const firstPageRowsD = Math.max(1, Math.floor((usableH - titleBlockHD - headerBlockHD) / ROW_H_D));
  const otherPageRowsD = Math.max(1, Math.floor((usableH - headerBlockHD) / ROW_H_D));

  const pagesD = [];
  let idxD = 0, firstD = true;
  while (idxD < rowsD.length) {
    const cap = firstD ? firstPageRowsD : otherPageRowsD;
    pagesD.push({ rows: rowsD.slice(idxD, idxD + cap), withTitle: firstD, startIdx: idxD });
    idxD += cap;
    firstD = false;
  }

  const HEADERS_D = [
    ["NO", "SPP"],
    ["TGL", "SPP"],
    ["PENGUJI"],
    ["PENELITI"],
    ["KECEPATAN", "UJI"],
    ["JANGKA WAKTU", "SPP KE SPM"],
    ["KECEPATAN", "PENELITIAN"],
  ];

  const contentsD = pagesD.map(page => {
    let ops = "";
    let cursorTop = PAGE_H - MARGIN;

    if (page.withTitle) {
      ops += textOp(MARGIN, cursorTop - 10, 8, "SUBBAGIAN PERBENDAHARAAN - BAGIAN KEUANGAN", false, [0.663, 0.51, 0.184]);
      ops += textOp(MARGIN, cursorTop - 26, 14, "Detail Data Tagihan", true, inkC);
      ops += textOp(MARGIN, cursorTop - 40, 7.5, `Y = Tepat waktu, N = Terlambat, angka dalam kurung = jumlah hari kerja. Diurutkan dari Tanggal SPP. Dicetak: ${formatID(new Date())}`, false, ink2C);
      cursorTop -= 58;
    }

    ops += rectOp(MARGIN, cursorTop - headerBlockHD, tableWD, headerBlockHD, inkC);
    HEADERS_D.forEach((lines, ci) => {
      const n = lines.length;
      lines.forEach((line, li) => {
        const yOffset = n === 1 ? headerBlockHD / 2 + 2 : 8 + li * 8;
        ops += textOp(colXD(ci) + 3, cursorTop - yOffset, 6, line, true, whiteC);
      });
    });
    cursorTop -= headerBlockHD;

    page.rows.forEach((row, i) => {
      const globalIdx = page.startIdx + i;
      const bg = globalIdx % 2 ? stripeC : whiteC;
      ops += rectOp(MARGIN, cursorTop - ROW_H_D, tableWD, ROW_H_D, bg);
      const baseline = cursorTop - ROW_H_D + 3.5;
      row.cells.forEach((cell, ci) => {
        const color = row.lateFlags[ci] ? terlambatC : inkC;
        ops += textOp(colXD(ci) + 3, baseline, 6.3, cell, row.lateFlags[ci], color);
      });
      cursorTop -= ROW_H_D;
    });

    ops += lineOp(MARGIN, cursorTop, MARGIN + tableWD, cursorTop, lineC, 0.4);
    return ops;
  });

  const allPages = pages.concat(pagesP, [{}], pagesD);
  const allContents = contents.concat(contentsP, [contentKasubbag], contentsD);

  // ---- Rakit file PDF (objek, xref, trailer) ----
  const numPages = allPages.length;
  const objects = [];
  // 1: Catalog, 2: Pages, 3: Font F1, 4: Font F2
  objects.push(`<< /Type /Catalog /Pages 2 0 R >>`);
  const pageObjNums = [];
  for (let i = 0; i < numPages; i++) pageObjNums.push(5 + i * 2);
  objects.push(`<< /Type /Pages /Kids [${pageObjNums.map(n => `${n} 0 R`).join(" ")}] /Count ${numPages} >>`);
  objects.push(`<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>`);
  objects.push(`<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold /Encoding /WinAnsiEncoding >>`);

  for (let i = 0; i < numPages; i++) {
    const contentObjNum = 6 + i * 2;
    objects.push(`<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${PAGE_W} ${PAGE_H}] /Resources << /Font << /F1 3 0 R /F2 4 0 R >> >> /Contents ${contentObjNum} 0 R >>`);
    const stream = allContents[i];
    objects.push({ stream });
  }

  // Serialize dengan tracking byte offset untuk xref
  const encoder = new TextEncoder();
  let pdf = "%PDF-1.4\n%\xE2\xE3\xCF\xD3\n";
  const offsets = [0]; // object 0 placeholder
  let bytesSoFar = encoder.encode(pdf).length;

  objects.forEach((obj, i) => {
    const objNum = i + 1;
    offsets.push(bytesSoFar);
    let objStr;
    if (typeof obj === "string") {
      objStr = `${objNum} 0 obj\n${obj}\nendobj\n`;
    } else {
      const streamBytes = encoder.encode(obj.stream);
      objStr = `${objNum} 0 obj\n<< /Length ${streamBytes.length} >>\nstream\n${obj.stream}\nendstream\nendobj\n`;
    }
    pdf += objStr;
    bytesSoFar += encoder.encode(objStr).length;
  });

  const xrefStart = bytesSoFar;
  const totalObjs = objects.length + 1;
  let xref = `xref\n0 ${totalObjs}\n0000000000 65535 f \n`;
  for (let i = 1; i < totalObjs; i++) {
    xref += `${String(offsets[i]).padStart(10, "0")} 00000 n \n`;
  }
  pdf += xref;
  pdf += `trailer\n<< /Size ${totalObjs} /Root 1 0 R >>\nstartxref\n${xrefStart}\n%%EOF`;

  return encoder.encode(pdf);
}

function downloadPdf(result) {
  const bytes = buildPdfBytes(result);
  const blob = new Blob([bytes], { type: "application/pdf" });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = "Rekap_IKU_Penguji.pdf";
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

export default function App() {
  const [step, setStep] = useState("upload"); // 'upload' | 'results'
  const [kkRaw, setKkRaw] = useState([]); // File[]
  const [holidayFile, setHolidayFile] = useState([]);
  const [keb2File, setKeb2File] = useState([]);
  const [keb5File, setKeb5File] = useState([]);
  const [kebPenelitiFile, setKebPenelitiFile] = useState([]);
  const [miFile, setMiFile] = useState([]);

  const [processing, setProcessing] = useState(false);
  const [error, setError] = useState(null);
  const [result, setResult] = useState(null);
  const [expandedRow, setExpandedRow] = useState(null);
  const [expandedRowPeneliti, setExpandedRowPeneliti] = useState(null);
  const [securityOpen, setSecurityOpen] = useState(false);

  // simpan data mentah untuk export ulang (hari libur / keberatan kumulatif)
  const [holidayDatesCache, setHolidayDatesCache] = useState([]);
  const [keb2Cache, setKeb2Cache] = useState(new Set());
  const [keb5Cache, setKeb5Cache] = useState(new Set());
  const [kebPenelitiCache, setKebPenelitiCache] = useState(new Set());

  const canProcess = kkRaw.length > 0 && miFile.length > 0 && !processing;

  const handleProcess = useCallback(async () => {
    setProcessing(true);
    setError(null);
    try {
      const kkFiles = [];
      for (const f of kkRaw) kkFiles.push(await parseKertasKerjaFile(f));

      let holidayDates = [];
      for (const f of holidayFile) holidayDates = holidayDates.concat(await parseHolidayFile(f));

      let keberatan2hk = new Set();
      for (const f of keb2File) {
        const s = await parseKeberatanFile(f);
        s.forEach(n => keberatan2hk.add(n));
      }
      let keberatan5hk = new Set();
      for (const f of keb5File) {
        const s = await parseKeberatanFile(f);
        s.forEach(n => keberatan5hk.add(n));
      }
      let keberatanPeneliti = new Set();
      for (const f of kebPenelitiFile) {
        const s = await parseKeberatanFile(f);
        s.forEach(n => keberatanPeneliti.add(n));
      }

      let myIntressMap = new Map();
      for (const f of miFile) {
        const m = await parseMyIntressFile(f);
        for (const [k, v] of m) myIntressMap.set(k, v);
      }

      const res = computeAll({ kkFiles, holidayDates, keberatan2hk, keberatan5hk, keberatanPeneliti, myIntressMap });
      setResult(res);
      setHolidayDatesCache(holidayDates);
      setKeb2Cache(keberatan2hk);
      setKeb5Cache(keberatan5hk);
      setKebPenelitiCache(keberatanPeneliti);
      setExpandedRow(null);
      setExpandedRowPeneliti(null);
      setStep("results");
    } catch (e) {
      console.error(e);
      setError("Gagal memproses file. Pastikan format file sesuai (data SIKEU, MyIntress, hari libur, keberatan). Detail: " + e.message);
    } finally {
      setProcessing(false);
    }
  }, [kkRaw, holidayFile, keb2File, keb5File, kebPenelitiFile, miFile]);

  const handleDownloadPDF = useCallback(() => {
    if (!result) return;
    try {
      downloadPdf(result);
    } catch (e) {
      console.error(e);
      setError("Gagal membuat PDF: " + e.message);
    }
  }, [result]);

  return (
    <div className="min-h-screen w-full" style={{ background: PAPER, fontFamily: "'IBM Plex Sans', sans-serif" }}>
      <style>{`
        @import url('https://fonts.googleapis.com/css2?family=IBM+Plex+Serif:wght@500;600;700&family=IBM+Plex+Sans:wght@400;500;600&family=IBM+Plex+Mono:wght@400;500&display=swap');
        .font-mono-num { font-family: 'IBM Plex Mono', monospace; }
      `}</style>

      <div className="max-w-5xl mx-auto px-5 py-10">
        {/* HEADER */}
        <div className="mb-8">
          <p className="text-[12px] uppercase tracking-[0.15em] mb-2" style={{ color: GOLD }}>
            Subbagian Perbendaharaan &middot; Bagian Keuangan
          </p>
          <h1 className="text-[28px] leading-tight font-bold" style={{ color: INK, fontFamily: "'IBM Plex Serif', serif" }}>
            Sistem Pengawasan IKU Tagihan
          </h1>
          <p className="text-[14px] mt-2 max-w-2xl" style={{ color: INK2 }}>
            Menghitung Indeks Kinerja Utama Penguji (kecepatan pengerjaan 2HK &amp; SPP ke SPM 5HK), Peneliti (kecepatan
            penelitian 3HK), dan Kepala Subbag Perbendaharaan. Seluruh proses berjalan langsung di perangkat Anda.
          </p>
        </div>

        {/* STEP INDICATOR */}
        <div className="flex items-center gap-3 mb-8">
          {[
            { key: "upload", label: "1. Unggah & Proses" },
            { key: "results", label: "2. Hasil & Unduh" },
          ].map((s, i) => (
            <React.Fragment key={s.key}>
              {i > 0 && <div className="flex-1 h-px" style={{ background: LINE }} />}
              <button
                onClick={() => { if (s.key === "results" && !result) return; setStep(s.key); }}
                disabled={s.key === "results" && !result}
                className="text-[12.5px] font-semibold uppercase tracking-wide px-3 py-1.5 rounded-full transition disabled:opacity-40 disabled:cursor-not-allowed"
                style={step === s.key
                  ? { background: INK, color: PAPER2 }
                  : { background: "transparent", color: INK2, border: `1px solid ${LINE}` }}>
                {s.label}
              </button>
            </React.Fragment>
          ))}
        </div>

        {step === "upload" && (
        <>
        {/* KEAMANAN DATA */}
        <div className="mb-8 rounded" style={{ border: `1px solid ${LINE}`, background: PAPER2 }}>
          <button onClick={() => setSecurityOpen(v => !v)}
            className="w-full flex items-center gap-2.5 px-4 py-3 text-left">
            <ShieldCheck size={17} style={{ color: TEPAT_C }} className="flex-shrink-0" />
            <span className="text-[13.5px] font-semibold flex-1" style={{ color: INK }}>
              Soal Keamanan Data
            </span>
            {securityOpen ? <ChevronDown size={16} style={{ color: INK2 }} /> : <ChevronRight size={16} style={{ color: INK2 }} />}
          </button>
          {securityOpen && (
            <div className="px-4 pb-4 text-[13.5px] leading-relaxed" style={{ color: INK2, borderTop: `1px solid ${LINE}` }}>
              <ol className="pt-3 space-y-3 list-decimal list-outside pl-4">
                <li>File yang Anda upload (Data SIKEU, MyIntress, daftar hari libur, daftar keberatan) <strong style={{ color: INK }}>tidak pernah dikirim ke internet</strong>. Semuanya dibaca dan dihitung langsung di dalam browser Anda sendiri &mdash; termasuk perhitungan hari kerja, pencocokan Nomor SPP, dan formula IKU. <strong style={{ color: INK }}>Tidak ada server, tidak ada database</strong>, tidak ada catatan/riwayat upload yang tersimpan di pihak manapun &mdash; termasuk pembuat aplikasi ini.</li>
                <li><strong style={{ color: INK }}>Menutup tab atau me-refresh halaman = semua hilang seketika.</strong> File yang diupload, hasil rekap IKU per penguji, daftar keterlambatan &mdash; semuanya cuma "hidup" di memori sementara komputer Anda selama halaman ini terbuka. Begitu ditutup, semuanya terhapus otomatis dan tidak bisa dipanggil kembali oleh siapapun &mdash; termasuk Anda sendiri.</li>
                <li>Tidak ada jejak yang tertinggal di komputer &mdash; aplikasi ini <strong style={{ color: INK }}>tidak menyimpan apapun secara diam-diam</strong> di perangkat Anda (tidak ada cookie atau penyimpanan lokal yang dipakai).</li>
                <li><strong style={{ color: INK }}>Tidak ada AI yang dipakai</strong> di aplikasi ini. Perhitungan hari kerja, pencocokan Nomor SPP ke MyIntress, dan formula IKU semuanya rumus matematis biasa yang tetap dan bisa dibaca langsung di kode program &mdash; tidak ada proses "menebak" dari mesin AI manapun, dan tidak ada data yang dikirim ke layanan AI manapun.</li>
              </ol>

              <div className="mt-4 pt-4" style={{ borderTop: `1px solid ${LINE}` }}>
                <p className="font-bold mb-1" style={{ color: INK }}>Konsekuensinya:</p>
                <p style={{ color: INK }}>
                  Pastikan Anda sudah <strong><u>download semua file yang diminta</u></strong> (rekap IKU, data SIKEU gabungan, daftar hari libur, daftar keberatan 2HK &amp; 5HK, daftar dikecualikan) <strong><u>sebelum menutup halaman</u></strong> &mdash; karena begitu ditutup, seluruh proses harus diulang dari awal, termasuk upload ulang semua file sumber.
                </p>
              </div>
            </div>
          )}
        </div>

        {/* UPLOAD */}
        <div className="rounded mb-6" style={{ border: `1px solid ${LINE}`, background: "#FFFFFF" }}>
          <div className="px-5 pt-5 pb-1 flex items-center gap-2">
            <FolderOpen size={16} style={{ color: INK2 }} />
            <h2 className="text-[13px] font-semibold uppercase tracking-wide" style={{ color: INK2 }}>
              Unggah Berkas Sumber
            </h2>
          </div>
          <div className="px-5">
            <UploadSlot step={1} title="Data SIKEU" required
              desc="Download data per bulan dari SIKEU menu Dashboard Tagihan, lalu upload di sini. Bisa upload beberapa file sekaligus (per bulan) atau satu file gabungan dari sesi sebelumnya."
              multiple accept=".xlsx,.xls"
              files={kkRaw} onFiles={(f) => setKkRaw(prev => [...prev, ...f])}
              onRemove={(i) => setKkRaw(prev => prev.filter((_, idx) => idx !== i))} />

            <UploadSlot step={2} title="Data MyIntress" required
              desc="Download data MyIntress sampai dengan periode terakhir di menu Pembayaran -> Monitoring SPP/SPM/SP2D. Selalu upload versi terbaru hasil unduh langsung dari MyIntress."
              accept=".xlsx,.xls"
              files={miFile} onFiles={(f) => setMiFile(f)}
              onRemove={() => setMiFile([])} />

            <UploadSlot step={3} title="Daftar Hari Libur"
              desc="Sabtu/Minggu dihitung otomatis. Upload data tanggal merah nasional dan cuti bersama selama tahun terkait (kumulatif, tinggal ditambah tiap periode)."
              accept=".xlsx,.xls"
              files={holidayFile} onFiles={(f) => setHolidayFile(f)}
              onRemove={() => setHolidayFile([])}
              onDownloadTemplate={downloadTemplateHariLibur} />

            <UploadSlot step={4} title="Daftar Keberatan Kecepatan Pengujian Tagihan (2HK)"
              desc="Upload nomor SPP yang diajukan keberatan atas kecepatan pengerjaan 2HK — otomatis dianggap TEPAT."
              accept=".xlsx,.xls"
              files={keb2File} onFiles={(f) => setKeb2File(f)}
              onRemove={() => setKeb2File([])}
              onDownloadTemplate={() => downloadTemplateKeberatan("2HK", "Format_Impor_Keberatan_2HK.xlsx")} />

            <UploadSlot step={5} title="Daftar Keberatan SPP ke SPM (5HK)"
              desc="Upload nomor SPP yang diajukan keberatan atas kecepatan SPP ke SPM 5HK — otomatis dianggap TEPAT. Terpisah dari daftar keberatan 2HK."
              accept=".xlsx,.xls"
              files={keb5File} onFiles={(f) => setKeb5File(f)}
              onRemove={() => setKeb5File([])}
              onDownloadTemplate={() => downloadTemplateKeberatan("5HK", "Format_Impor_Keberatan_5HK.xlsx")} />

            <div className="pb-1">
              <UploadSlot step={6} title="Daftar Keberatan Peneliti (3HK)"
                desc="Upload nomor SPP yang diajukan keberatan atas kecepatan penelitian 3HK — otomatis dianggap TEPAT. Terpisah dari daftar keberatan Penguji."
                accept=".xlsx,.xls"
                files={kebPenelitiFile} onFiles={(f) => setKebPenelitiFile(f)}
                onRemove={() => setKebPenelitiFile([])}
                onDownloadTemplate={() => downloadTemplateKeberatan("Peneliti", "Format_Impor_Keberatan_Peneliti.xlsx")} />
            </div>
          </div>
        </div>

        {error && (
          <div className="mb-6 px-4 py-3 rounded flex items-start gap-2.5 text-[13.5px]"
            style={{ background: `${TERLAMBAT_C}12`, border: `1px solid ${TERLAMBAT_C}40`, color: TERLAMBAT_C }}>
            <FileWarning size={16} className="flex-shrink-0 mt-0.5" />
            {error}
          </div>
        )}

        {/* PROSES */}
        <div className="mb-10 flex items-center gap-3">
          <button onClick={handleProcess} disabled={!canProcess}
            className="inline-flex items-center gap-2 px-5 py-2.5 rounded font-semibold text-[14px] transition disabled:opacity-40 disabled:cursor-not-allowed"
            style={{ background: INK, color: PAPER2 }}>
            {processing ? <Loader2 size={16} className="animate-spin" /> : <PlayCircle size={16} />}
            {processing ? "Memproses..." : "Proses Data & Lihat Hasil"}
          </button>
          {!kkRaw.length && <span className="text-[12.5px]" style={{ color: INK2 }}>Minimal upload Data SIKEU &amp; MyIntress</span>}
          {result && (
            <button onClick={() => setStep("results")} className="inline-flex items-center gap-1.5 text-[12.5px] font-medium"
              style={{ color: INK2 }}>
              Lihat hasil terakhir <ChevronRight size={14} />
            </button>
          )}
        </div>
        </>
        )}

        {step === "results" && result && (
          <>
            <div className="flex items-center gap-4 mb-5">
              <button onClick={() => setStep("upload")}
                className="inline-flex items-center gap-1.5 text-[13px] font-medium"
                style={{ color: INK2 }}>
                <ChevronRight size={14} className="rotate-180" /> Kembali ke Unggah Berkas
              </button>
              <button onClick={handleProcess} disabled={processing}
                className="inline-flex items-center gap-1.5 text-[13px] font-medium disabled:opacity-40"
                style={{ color: INK2 }}>
                {processing ? <Loader2 size={13} className="animate-spin" /> : <RefreshCw size={13} />} Proses Ulang
              </button>
            </div>
            <h2 className="text-[16px] font-bold mb-3" style={{ color: INK, fontFamily: "'IBM Plex Serif', serif" }}>
              Rekap IKU Penguji
            </h2>
            <div className="rounded overflow-hidden mb-6" style={{ border: `1px solid ${LINE}` }}>
              <table className="w-full text-[13px]" style={{ background: "#FFFFFF" }}>
                <thead>
                  <tr style={{ background: INK, color: PAPER2 }}>
                    <th className="text-left font-semibold px-3 py-2.5" rowSpan={2}>Nama Penguji</th>
                    <th className="text-center font-semibold px-2 py-1.5" colSpan={3}>Kecepatan Pengerjaan 2HK</th>
                    <th className="text-center font-semibold px-2 py-1.5" colSpan={3}>SPP ke SPM 5HK</th>
                    <th className="text-center font-semibold px-2 py-2.5" rowSpan={2}>% Total</th>
                    <th className="text-center font-semibold px-2 py-2.5" rowSpan={2}>IKU</th>
                    <th className="px-2 py-2.5" rowSpan={2}></th>
                  </tr>
                  <tr style={{ background: INK2, color: PAPER2 }}>
                    <th className="font-medium px-2 py-1.5 text-right">Tepat</th>
                    <th className="font-medium px-2 py-1.5 text-right">Terlambat</th>
                    <th className="font-medium px-2 py-1.5 text-right">%</th>
                    <th className="font-medium px-2 py-1.5 text-right">Tepat</th>
                    <th className="font-medium px-2 py-1.5 text-right">Terlambat</th>
                    <th className="font-medium px-2 py-1.5 text-right">%</th>
                  </tr>
                </thead>
                <tbody>
                  {result.summary.map((s, idx) => (
                    <React.Fragment key={s.name}>
                      <tr style={{ borderTop: `1px solid ${LINE}`, background: idx % 2 ? PAPER2 : "#FFFFFF" }}>
                        <td className="px-3 py-2 font-medium" style={{ color: INK }}>{s.name}</td>
                        <td className="px-2 py-2 text-right font-mono-num">{s.tepat2}</td>
                        <td className="px-2 py-2 text-right font-mono-num" style={{ color: s.terlambat2 ? TERLAMBAT_C : INK2 }}>{s.terlambat2 || "-"}</td>
                        <td className="px-2 py-2 text-right font-mono-num">{fmtPct(s.pct2)}</td>
                        <td className="px-2 py-2 text-right font-mono-num">{s.tepat5}</td>
                        <td className="px-2 py-2 text-right font-mono-num" style={{ color: s.terlambat5 ? TERLAMBAT_C : INK2 }}>{s.terlambat5 || "-"}</td>
                        <td className="px-2 py-2 text-right font-mono-num">{fmtPct(s.pct5)}</td>
                        <td className="px-2 py-2 text-right font-mono-num font-medium">{fmtPct(s.pctTotal)}</td>
                        <td className="px-2 py-2 text-right font-mono-num font-semibold" style={{ background: `${INK}0d`, color: INK }}>
                          {fmtNum(s.iku)}
                        </td>
                        <td className="px-2 py-2 text-center">
                          <button onClick={() => setExpandedRow(expandedRow === s.name ? null : s.name)}
                            className="opacity-60 hover:opacity-100">
                            {expandedRow === s.name ? <ChevronDown size={15} /> : <ChevronRight size={15} />}
                          </button>
                        </td>
                      </tr>
                      {expandedRow === s.name && (
                        <tr>
                          <td colSpan={10} className="p-0">
                            <DetailPanel penguji={s.name} detailRows={result.detailRows} />
                          </td>
                        </tr>
                      )}
                    </React.Fragment>
                  ))}
                  <tr style={{ borderTop: `2px solid ${INK}`, background: PAPER }}>
                    <td className="px-3 py-2.5 font-bold" style={{ color: INK }}>TOTAL</td>
                    <td className="px-2 py-2.5 text-right font-mono-num font-bold">{result.grand.tepat2}</td>
                    <td className="px-2 py-2.5 text-right font-mono-num font-bold">{result.grand.terlambat2 || "-"}</td>
                    <td className="px-2 py-2.5 text-right font-mono-num font-bold">{fmtPct(result.grand.pct2)}</td>
                    <td className="px-2 py-2.5 text-right font-mono-num font-bold">{result.grand.tepat5}</td>
                    <td className="px-2 py-2.5 text-right font-mono-num font-bold">{result.grand.terlambat5 || "-"}</td>
                    <td className="px-2 py-2.5 text-right font-mono-num font-bold">{fmtPct(result.grand.pct5)}</td>
                    <td className="px-2 py-2.5 text-right font-mono-num font-bold">{fmtPct(result.grand.pctTotal)}</td>
                    <td className="px-2 py-2.5 text-right font-mono-num">-</td>
                    <td></td>
                  </tr>
                </tbody>
              </table>
            </div>

            {result.excludedList.length > 0 && (
              <div className="mb-6 px-4 py-3 rounded text-[13px] flex items-start gap-2.5"
                style={{ background: `${GOLD}12`, border: `1px solid ${GOLD}50`, color: INK }}>
                <AlertTriangle size={16} style={{ color: GOLD }} className="flex-shrink-0 mt-0.5" />
                <span>{result.excludedList.length} baris SPP otomatis dianggap TEPAT di komponen 5HK karena tidak ditemukan pasangannya di MyIntress atau SPM belum terbit (tetap dihitung, bukan dibuang dari penilaian). Lihat daftarnya di file "Daftar Dikecualikan" pada panel unduh di bawah untuk penelusuran.</span>
              </div>
            )}

            {/* TABEL IKU PENELITI */}
            <h2 className="text-[16px] font-bold mb-3" style={{ color: INK, fontFamily: "'IBM Plex Serif', serif" }}>
              Rekap IKU Peneliti
            </h2>
            <div className="rounded overflow-hidden mb-4" style={{ border: `1px solid ${LINE}` }}>
              <table className="w-full text-[13px]" style={{ background: "#FFFFFF" }}>
                <thead>
                  <tr style={{ background: INK, color: PAPER2 }}>
                    <th className="text-left font-semibold px-3 py-2.5">Nama Peneliti</th>
                    <th className="font-semibold px-2 py-2.5 text-right">Tepat</th>
                    <th className="font-semibold px-2 py-2.5 text-right">Terlambat</th>
                    <th className="font-semibold px-2 py-2.5 text-right">% Tepat</th>
                    <th className="font-semibold px-2 py-2.5 text-right">IKU</th>
                    <th className="px-2 py-2.5"></th>
                  </tr>
                </thead>
                <tbody>
                  {result.summaryPeneliti.map((s, idx) => (
                    <React.Fragment key={s.name}>
                      <tr style={{ borderTop: `1px solid ${LINE}`, background: idx % 2 ? PAPER2 : "#FFFFFF" }}>
                        <td className="px-3 py-2 font-medium" style={{ color: INK }}>{s.name}</td>
                        <td className="px-2 py-2 text-right font-mono-num">{s.tepat}</td>
                        <td className="px-2 py-2 text-right font-mono-num" style={{ color: s.terlambat ? TERLAMBAT_C : INK2 }}>{s.terlambat || "-"}</td>
                        <td className="px-2 py-2 text-right font-mono-num font-medium">{fmtPct(s.pct)}</td>
                        <td className="px-2 py-2 text-right font-mono-num font-semibold" style={{ background: `${INK}0d`, color: INK }}>
                          {fmtNum(s.iku)}
                        </td>
                        <td className="px-2 py-2 text-center">
                          <button onClick={() => setExpandedRowPeneliti(expandedRowPeneliti === s.name ? null : s.name)}
                            className="opacity-60 hover:opacity-100">
                            {expandedRowPeneliti === s.name ? <ChevronDown size={15} /> : <ChevronRight size={15} />}
                          </button>
                        </td>
                      </tr>
                      {expandedRowPeneliti === s.name && (
                        <tr>
                          <td colSpan={6} className="p-0">
                            <div className="px-4 py-4" style={{ background: PAPER2 }}>
                              <p className="text-[12px] font-semibold uppercase tracking-wide mb-2" style={{ color: INK2 }}>
                                Terlambat 3HK ({result.detailRowsPeneliti.filter(r => r.peneliti === s.name && r.status === "TERLAMBAT").length})
                              </p>
                              {result.detailRowsPeneliti.filter(r => r.peneliti === s.name && r.status === "TERLAMBAT").length === 0 ? (
                                <p className="text-[13px] italic" style={{ color: INK2 }}>Tidak ada keterlambatan.</p>
                              ) : (
                                <table className="w-full text-[12px]">
                                  <thead>
                                    <tr style={{ color: INK2 }}>
                                      <th className="text-left font-medium pb-1">No. SPP</th>
                                      <th className="text-left font-medium pb-1">Jenis SPP</th>
                                      <th className="text-left font-medium pb-1">Tgl Mulai</th>
                                      <th className="text-left font-medium pb-1">Tgl SPM</th>
                                      <th className="text-right font-medium pb-1">HK</th>
                                    </tr>
                                  </thead>
                                  <tbody>
                                    {result.detailRowsPeneliti.filter(r => r.peneliti === s.name && r.status === "TERLAMBAT").map((r, i) => (
                                      <tr key={i} style={{ borderTop: `1px solid ${LINE}` }}>
                                        <td className="py-1 font-mono">{r.nomorSPP}</td>
                                        <td className="py-1">{r.jenisSPP}</td>
                                        <td className="py-1">{formatID(r.tglMulai)}</td>
                                        <td className="py-1">{formatID(r.tglSelesai)}</td>
                                        <td className="py-1 text-right font-mono" style={{ color: TERLAMBAT_C }}>{r.hk}</td>
                                      </tr>
                                    ))}
                                  </tbody>
                                </table>
                              )}
                            </div>
                          </td>
                        </tr>
                      )}
                    </React.Fragment>
                  ))}
                  <tr style={{ borderTop: `2px solid ${INK}`, background: PAPER }}>
                    <td className="px-3 py-2.5 font-bold" style={{ color: INK }}>TOTAL</td>
                    <td className="px-2 py-2.5 text-right font-mono-num font-bold">{result.grandPeneliti.tepat}</td>
                    <td className="px-2 py-2.5 text-right font-mono-num font-bold">{result.grandPeneliti.terlambat || "-"}</td>
                    <td className="px-2 py-2.5 text-right font-mono-num font-bold">{fmtPct(result.grandPeneliti.pct)}</td>
                    <td className="px-2 py-2.5 text-right font-mono-num">-</td>
                    <td></td>
                  </tr>
                </tbody>
              </table>
            </div>

            {/* IKU KEPALA SUBBAG PERBENDAHARAAN */}
            <h2 className="text-[16px] font-bold mb-3" style={{ color: INK, fontFamily: "'IBM Plex Serif', serif" }}>
              IKU Kepala Subbag Perbendaharaan
            </h2>
            <div className="rounded p-5 mb-6" style={{ border: `1px solid ${LINE}`, background: "#FFFFFF" }}>
              <p className="text-[14px] font-semibold mb-4" style={{ color: INK }}>{result.kasubbag.name}</p>
              <div className="grid sm:grid-cols-4 gap-4">
                <div>
                  <p className="text-[11px] uppercase tracking-wide mb-1" style={{ color: INK2 }}>% Penguji</p>
                  <p className="text-[18px] font-mono-num font-semibold" style={{ color: INK }}>{fmtPct(result.kasubbag.pengujiPct)}</p>
                </div>
                <div>
                  <p className="text-[11px] uppercase tracking-wide mb-1" style={{ color: INK2 }}>% Peneliti</p>
                  <p className="text-[18px] font-mono-num font-semibold" style={{ color: INK }}>{fmtPct(result.kasubbag.penelitiPct)}</p>
                </div>
                <div>
                  <p className="text-[11px] uppercase tracking-wide mb-1" style={{ color: INK2 }}>Gabungan (50%:50%)</p>
                  <p className="text-[18px] font-mono-num font-semibold" style={{ color: INK }}>{fmtPct(result.kasubbag.gabunganPct)}</p>
                </div>
                <div className="rounded px-3 py-2" style={{ background: `${INK}0d` }}>
                  <p className="text-[11px] uppercase tracking-wide mb-1" style={{ color: GOLD }}>IKU</p>
                  <p className="text-[22px] font-mono-num font-bold" style={{ color: INK }}>{fmtNum(result.kasubbag.iku)}</p>
                </div>
              </div>
            </div>

            {result.unmatchedJenisList.length > 0 && (
              <div className="mb-6 px-4 py-3 rounded text-[13px] flex items-start gap-2.5"
                style={{ background: `${TERLAMBAT_C}12`, border: `1px solid ${TERLAMBAT_C}40`, color: INK }}>
                <AlertTriangle size={16} style={{ color: TERLAMBAT_C }} className="flex-shrink-0 mt-0.5" />
                <span>{result.unmatchedJenisList.length} baris memiliki Jenis SPP yang tidak dikenali dalam mapping Peneliti — baris ini tidak masuk hitungan IKU Peneliti manapun. Cek dan unduh daftarnya di file "Jenis SPP Tidak Dikenali" pada panel unduh di bawah.</span>
              </div>
            )}

            {/* DOWNLOAD */}
            <div className="rounded p-5" style={{ border: `2px solid ${GOLD}`, background: `${GOLD}0d` }}>
              <div className="flex items-start gap-2.5 mb-4">
                <AlertTriangle size={18} style={{ color: GOLD }} className="flex-shrink-0 mt-0.5" />
                <p className="font-semibold text-[14px]" style={{ color: INK }}>Jangan lupa unduh sebelum menutup halaman</p>
              </div>

              {/* Rekap IKU - highlight utama */}
              <div className="mb-4 p-4 rounded" style={{ background: "#FFFFFF", border: `1.5px solid ${INK}` }}>
                <p className="text-[12px] font-semibold uppercase tracking-wide mb-0.5" style={{ color: GOLD }}>
                  Dokumen Pendukung IKU
                </p>
                <p className="text-[13.5px] font-semibold mb-3" style={{ color: INK }}>
                  Rekap IKU Penguji — bukti dukung capaian IKU
                </p>
                <div className="flex flex-wrap gap-2.5">
                  <button onClick={() => exportRekapIKU(result)}
                    className="flex items-center gap-2 px-4 py-2.5 rounded text-[13px] font-medium transition"
                    style={{ background: INK, color: PAPER2 }}>
                    <Download size={14} />
                    Unduh Excel (Summary + Data Detail)
                  </button>
                  <button onClick={handleDownloadPDF}
                    className="flex items-center gap-2 px-4 py-2.5 rounded text-[13px] font-medium transition"
                    style={{ background: "#FFFFFF", border: `1px solid ${INK}`, color: INK }}>
                    <Download size={14} />
                    Unduh PDF
                  </button>
                </div>
              </div>

              <div className="mb-3" style={{ borderTop: `1px solid ${LINE}` }} />
              <p className="text-[12px] font-semibold uppercase tracking-wide mb-0.5" style={{ color: INK2 }}>
                Berkas Kelanjutan Periode Berikutnya (Simpan File Ini)
              </p>
              <p className="text-[13px] mb-2.5" style={{ color: INK2 }}>
                File-file ini berfungsi sebagai titik lanjutan untuk periode berikutnya — tidak ada yang disimpan di server.
              </p>
              <div className="grid sm:grid-cols-2 gap-2.5">
                {[
                  { label: "Kompilasi Data SIKEU", fn: () => exportKompilasiDataSikeu(result) },
                  { label: "Daftar Hari Libur", fn: () => exportHariLibur(holidayDatesCache), disabled: holidayDatesCache.length === 0 },
                  { label: "Daftar Keberatan 2HK", fn: () => exportKeberatan(keb2Cache, "Keberatan_2HK.xlsx"), disabled: keb2Cache.size === 0 },
                  { label: "Daftar Keberatan 5HK", fn: () => exportKeberatan(keb5Cache, "Keberatan_5HK.xlsx"), disabled: keb5Cache.size === 0 },
                  { label: "Daftar Dikecualikan", fn: () => exportDikecualikan(result.excludedList), disabled: result.excludedList.length === 0 },
                  { label: "Daftar Keberatan Peneliti", fn: () => exportKeberatan(kebPenelitiCache, "Keberatan_Peneliti.xlsx"), disabled: kebPenelitiCache.size === 0 },
                  { label: "Jenis SPP Tidak Dikenali", fn: () => exportUnmatchedJenis(result.unmatchedJenisList), disabled: result.unmatchedJenisList.length === 0 },
                ].map((btn, i) => (
                  <button key={i} onClick={btn.fn} disabled={btn.disabled}
                    className="flex items-center gap-2 px-3.5 py-2.5 rounded text-[13px] font-medium transition disabled:opacity-40 disabled:cursor-not-allowed"
                    style={{ background: "#FFFFFF", border: `1px solid ${LINE}`, color: INK }}>
                    <Download size={14} />
                    {btn.label}
                  </button>
                ))}
              </div>
            </div>
          </>
        )}
      </div>
    </div>
  );
}
