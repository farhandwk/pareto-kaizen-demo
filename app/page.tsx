"use client";

import { useEffect, useMemo, useState } from "react";
import { createClient } from "@supabase/supabase-js";
import * as XLSX from "xlsx";
import {
  Bar,
  CartesianGrid,
  Cell,
  ComposedChart,
  Line,
  ReferenceLine,
  ResponsiveContainer,
  Tooltip,
  XAxis,
  YAxis,
} from "recharts";

/* ------------------------------------------------------------------ */
/* Setup & Tema Biru-Putih                                            */
/* ------------------------------------------------------------------ */

// Ganti dengan client Supabase Anda sendiri jika sudah ada (mis. @/lib/supabase).
const supabase = createClient(
  process.env.NEXT_PUBLIC_SUPABASE_URL!,
  process.env.NEXT_PUBLIC_SUPABASE_ANON_KEY!
);

// Definisi "jumlah produksi". Ubah di sini jika ingin hanya qty_out_ok.
const produced = (l: Log) => (l.qty_out_ok ?? 0) + (l.qty_out_ng ?? 0);

const TOP_N = 15; // maksimal bar saat Pareto per part, sisanya jadi "Lainnya"
const PARETO_LINE = 80;

// Palet biru & putih
const COLOR_VITAL = "#1d4ed8"; // blue-700
const COLOR_TRIVIAL = "#93c5fd"; // blue-300
const COLOR_CUM = "#0284c7"; // sky-600

type Part = {
  id: string;
  part_number: string;
  part_type: string;
  part_name?: string | null; // kategori part
};

type Log = {
  date: string;
  part_id: string;
  qty_out_ok: number | null;
  qty_out_ng: number | null;
};

type ParetoRow = {
  key: string;
  label: string;
  sub?: string;
  category?: string;
  total: number;
  ok: number;
  ng: number;
  share: number;
  cum: number;
  vital: boolean;
};

type PartSummaryRow = {
  part_id: string;
  part_number: string;
  part_type: string;
  category: string;
  ok: number;
  ng: number;
  total: number;
  okRate: number;
};

/* ------------------------------------------------------------------ */
/* Helpers                                                             */
/* ------------------------------------------------------------------ */

function shiftDate(iso: string, days: number) {
  const d = new Date(iso + "T00:00:00Z");
  d.setUTCDate(d.getUTCDate() + days);
  return d.toISOString().slice(0, 10);
}

const nf = new Intl.NumberFormat("id-ID");

function escapeHtml(v: string | number) {
  return String(v)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;");
}

function escapeXml(v: string | number) {
  return String(v)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

// Supabase membatasi 1000 baris per request, jadi ambil per halaman.
async function fetchLogs(start: string, end: string, partIds: string[]) {
  if (!start || !end) return [];
  const PAGE = 1000;
  const all: Log[] = [];
  let from = 0;
  while (true) {
    let q = supabase
      .from("production_logs")
      .select("date, part_id, qty_out_ok, qty_out_ng")
      .gte("date", start)
      .lte("date", end)
      .order("date")
      .order("id")
      .range(from, from + PAGE - 1);
    if (partIds.length) q = q.in("part_id", partIds);
    const { data, error } = await q;
    if (error) throw error;
    all.push(...((data ?? []) as Log[]));
    if (!data || data.length < PAGE) break;
    from += PAGE;
  }
  return all;
}

function buildParetoRows(
  sourceLogs: Log[],
  partMap: Map<string, Part>,
  single: boolean,
  chronological: boolean
) {
  const acc = new Map<string, Omit<ParetoRow, "share" | "cum" | "vital">>();

  for (const l of sourceLogs) {
    const key = single ? l.date : l.part_id;
    const part = partMap.get(l.part_id);
    const cur = acc.get(key) ?? {
      key,
      label: single ? l.date : part?.part_type ?? "(part tidak dikenal)",
      sub: single ? undefined : part?.part_number,
      category: single ? undefined : part?.part_name ?? "Umum",
      total: 0,
      ok: 0,
      ng: 0,
    };
    cur.total += produced(l);
    cur.ok += l.qty_out_ok ?? 0;
    cur.ng += l.qty_out_ng ?? 0;
    acc.set(key, cur);
  }

  let list = Array.from(acc.values());
  const grand = list.reduce((s, r) => s + r.total, 0);

  if (chronological) {
    list.sort((a, b) => a.label.localeCompare(b.label));
  } else {
    list.sort((a, b) => b.total - a.total || a.label.localeCompare(b.label));
    if (!single && list.length > TOP_N) {
      const head = list.slice(0, TOP_N);
      const tail = list.slice(TOP_N);
      head.push({
        key: "__other",
        label: `Lainnya (${tail.length} part)`,
        category: "Kategori Lainnya",
        total: tail.reduce((s, r) => s + r.total, 0),
        ok: tail.reduce((s, r) => s + r.ok, 0),
        ng: tail.reduce((s, r) => s + r.ng, 0),
      });
      list = head;
    }
  }

  let running = 0;
  const out: ParetoRow[] = list.map((r) => {
    const before = grand ? (running / grand) * 100 : 0;
    running += r.total;
    return {
      ...r,
      share: grand ? (r.total / grand) * 100 : 0,
      cum: grand ? (running / grand) * 100 : 0,
      vital: before < PARETO_LINE && r.key !== "__other",
    };
  });

  return {
    rows: out,
    grandTotal: grand,
    vitalCount: out.filter((r) => r.vital).length,
  };
}

function buildPartSummaryRows(
  sourceLogs: Log[],
  partMap: Map<string, Part>,
  search: string
): PartSummaryRow[] {
  const acc = new Map<
    string,
    {
      part_id: string;
      part_number: string;
      part_type: string;
      category: string;
      ok: number;
      ng: number;
      total: number;
    }
  >();

  for (const l of sourceLogs) {
    const part = partMap.get(l.part_id);
    const ok = l.qty_out_ok ?? 0;
    const ng = l.qty_out_ng ?? 0;
    const cur = acc.get(l.part_id) ?? {
      part_id: l.part_id,
      part_number: part?.part_number ?? "-",
      part_type: part?.part_type ?? "(part tidak dikenal)",
      category: part?.part_name ?? "Umum",
      ok: 0,
      ng: 0,
      total: 0,
    };
    cur.ok += ok;
    cur.ng += ng;
    cur.total += ok + ng;
    acc.set(l.part_id, cur);
  }

  const q = search.trim().toLowerCase();
  return Array.from(acc.values())
    .map((item) => ({
      ...item,
      okRate: item.total > 0 ? (item.ok / item.total) * 100 : 0,
    }))
    .filter((item) => {
      if (!q) return true;
      return (
        item.part_number.toLowerCase().includes(q) ||
        item.part_type.toLowerCase().includes(q) ||
        item.category.toLowerCase().includes(q)
      );
    })
    .sort((a, b) => b.total - a.total || a.part_type.localeCompare(b.part_type));
}

/* ------------------------------------------------------------------ */
/* Grafik SVG untuk Laporan PDF Resmi                                 */
/* ------------------------------------------------------------------ */

function buildParetoSvgString(rows: ParetoRow[], title: string) {
  const width = 920;
  const height = 250;
  const pad = { top: 34, right: 54, bottom: 64, left: 64 };
  const plotW = width - pad.left - pad.right;
  const plotH = height - pad.top - pad.bottom;

  if (rows.length === 0) {
    return `<svg xmlns="http://www.w3.org/2000/svg" width="${width}" height="${height}" viewBox="0 0 ${width} ${height}">
      <rect width="${width}" height="${height}" rx="6" fill="#ffffff" stroke="#bfdbfe"/>
      <text x="${width / 2}" y="${height / 2}" text-anchor="middle" fill="#64748b" font-family="sans-serif" font-size="12">Tidak ada data grafik Pareto</text>
    </svg>`;
  }

  const maxVal = Math.max(...rows.map((r) => r.total), 1);
  const stepX = plotW / rows.length;
  const barW = Math.max(8, Math.min(36, stepX * 0.62));

  const gridLines = [0, 0.25, 0.5, 0.75, 1]
    .map((t) => {
      const y = pad.top + plotH * (1 - t);
      const val = Math.round(maxVal * t);
      return `
        <line x1="${pad.left}" y1="${y}" x2="${pad.left + plotW}" y2="${y}" stroke="#e2e8f0" stroke-dasharray="3 3"/>
        <text x="${pad.left - 8}" y="${y + 4}" text-anchor="end" fill="#475569" font-family="sans-serif" font-size="10">${nf.format(val)}</text>
      `;
    })
    .join("");

  const bars = rows
    .map((r, i) => {
      const h = (r.total / maxVal) * plotH;
      const x = pad.left + i * stepX + (stepX - barW) / 2;
      const y = pad.top + plotH - h;
      const fill = r.vital ? "#1d4ed8" : "#93c5fd";
      const shortLabel =
        r.label.length > 14 ? r.label.slice(0, 13) + "…" : r.label;
      const cx = pad.left + i * stepX + stepX / 2;
      const cy = pad.top + plotH + 14;

      return `
        <rect x="${x}" y="${y}" width="${barW}" height="${h}" rx="3" fill="${fill}"/>
        <text x="${cx}" y="${cy}" text-anchor="end" fill="#1e3a8a" font-family="sans-serif" font-size="9.5" transform="rotate(-26, ${cx}, ${cy})">${escapeXml(shortLabel)}</text>
      `;
    })
    .join("");

  const points = rows
    .map((r, i) => {
      const x = pad.left + i * stepX + stepX / 2;
      const y =
        pad.top + plotH * (1 - Math.min(100, Math.max(0, r.cum)) / 100);
      return `${x},${y}`;
    })
    .join(" ");

  const dots = rows
    .map((r, i) => {
      const x = pad.left + i * stepX + stepX / 2;
      const y =
        pad.top + plotH * (1 - Math.min(100, Math.max(0, r.cum)) / 100);
      return `<circle cx="${x}" cy="${y}" r="3.2" fill="#0284c7" stroke="#ffffff" stroke-width="1.2"/>`;
    })
    .join("");

  const y80 = pad.top + plotH * (1 - PARETO_LINE / 100);
  const rightAxisTicks = [0, 25, 50, 75, 100]
    .map((pct) => {
      const y = pad.top + plotH * (1 - pct / 100);
      return `<text x="${pad.left + plotW + 8}" y="${y + 4}" text-anchor="start" fill="#0284c7" font-family="sans-serif" font-size="10">${pct}%</text>`;
    })
    .join("");

  return `<svg xmlns="http://www.w3.org/2000/svg" width="${width}" height="${height}" viewBox="0 0 ${width} ${height}">
    <rect width="${width}" height="${height}" rx="6" fill="#ffffff" stroke="#bfdbfe"/>
    <text x="${pad.left}" y="20" fill="#1e3a8a" font-family="sans-serif" font-size="12" font-weight="700">Grafik ${escapeXml(title)}</text>
    <g transform="translate(${width - pad.right - 230}, 10)">
      <rect x="0" y="2" width="10" height="10" rx="2" fill="#1d4ed8"/>
      <text x="14" y="11" fill="#334155" font-family="sans-serif" font-size="9.5">Vital</text>
      <rect x="46" y="2" width="10" height="10" rx="2" fill="#93c5fd"/>
      <text x="60" y="11" fill="#334155" font-family="sans-serif" font-size="9.5">Trivial</text>
      <line x1="102" y1="7" x2="116" y2="7" stroke="#0284c7" stroke-width="2"/>
      <text x="120" y="11" fill="#334155" font-family="sans-serif" font-size="9.5">Kumulatif (%)</text>
      <line x1="184" y1="7" x2="198" y2="7" stroke="#1e40af" stroke-dasharray="3 2"/>
      <text x="202" y="11" fill="#334155" font-family="sans-serif" font-size="9.5">${PARETO_LINE}%</text>
    </g>
    ${gridLines}
    ${rightAxisTicks}
    <line x1="${pad.left}" y1="${pad.top + plotH}" x2="${pad.left + plotW}" y2="${pad.top + plotH}" stroke="#94a3b8"/>
    <line x1="${pad.left}" y1="${y80}" x2="${pad.left + plotW}" y2="${y80}" stroke="#1e40af" stroke-dasharray="4 3"/>
    ${bars}
    <polyline fill="none" stroke="#0284c7" stroke-width="2.2" points="${points}"/>
    ${dots}
  </svg>`;
}

/* ------------------------------------------------------------------ */
/* Ekspor Dokumen Formal (.xlsx asli via SheetJS & PDF Print)          */
/* ------------------------------------------------------------------ */

function exportFormalXlsx(params: {
  paretoTitle: string;
  paretoStart: string;
  paretoEnd: string;
  paretoRows: ParetoRow[];
  paretoGrandTotal: number;
  historyStart: string;
  historyEnd: string;
  historyPartRows: PartSummaryRow[];
}) {
  const {
    paretoTitle,
    paretoStart,
    paretoEnd,
    paretoRows,
    paretoGrandTotal,
    historyStart,
    historyEnd,
    historyPartRows,
  } = params;

  const paretoOk = paretoRows.reduce((s, r) => s + r.ok, 0);
  const paretoNg = paretoRows.reduce((s, r) => s + r.ng, 0);

  const historyOk = historyPartRows.reduce((s, i) => s + i.ok, 0);
  const historyNg = historyPartRows.reduce((s, i) => s + i.ng, 0);
  const historyTotal = historyPartRows.reduce((s, i) => s + i.total, 0);
  const historyOkRate = historyTotal > 0 ? (historyOk / historyTotal) * 100 : 0;

  const wb = XLSX.utils.book_new();

  // Sheet 1: Laporan Gabungan Formal (Bagian I Pareto + Bagian II Rekap Per Part)
  const combinedAoa: (string | number)[][] = [
    ["LAPORAN RESMI ANALISIS PARETO & REKAP PRODUKSI PER PART"],
    [`Dicetak pada: ${new Date().toLocaleString("id-ID")}`],
    [],
    [
      "Periode Pareto:",
      `${paretoStart || "-"} s/d ${paretoEnd || "-"}`,
      "",
      "Periode Riwayat:",
      `${historyStart || "-"} s/d ${historyEnd || "-"}`,
    ],
    [],
    [`BAGIAN I — ${paretoTitle.toUpperCase()}`],
    [
      "No",
      "Item / Nama Part",
      "No. Part",
      "Kategori",
      "OK",
      "NG",
      "Total",
      "Kontribusi (%)",
      "Kumulatif (%)",
      "Klasifikasi",
    ],
    ...paretoRows.map((r, i) => [
      i + 1,
      r.label,
      r.sub ?? "-",
      r.category ?? "-",
      r.ok,
      r.ng,
      r.total,
      Number(r.share.toFixed(2)),
      Number(r.cum.toFixed(2)),
      r.vital ? `Vital (${PARETO_LINE}%)` : "Trivial",
    ]),
    [
      "TOTAL PARETO",
      "",
      "",
      "",
      paretoOk,
      paretoNg,
      paretoGrandTotal,
      100,
      Number((paretoRows[paretoRows.length - 1]?.cum ?? 0).toFixed(2)),
      "-",
    ],
    [],
    [],
    [
      `BAGIAN II — REKAP RIWAYAT PRODUKSI PER PART (${historyStart || "-"} s/d ${historyEnd || "-"})`,
    ],
    [
      "No",
      "No. Part",
      "Nama Part",
      "Kategori",
      "OK",
      "NG",
      "Total Produksi",
      "Yield OK (%)",
    ],
    ...historyPartRows.map((item, idx) => [
      idx + 1,
      item.part_number,
      item.part_type,
      item.category,
      item.ok,
      item.ng,
      item.total,
      Number(item.okRate.toFixed(1)),
    ]),
    [
      "TOTAL RIWAYAT",
      `${historyPartRows.length} part`,
      "",
      "",
      historyOk,
      historyNg,
      historyTotal,
      Number(historyOkRate.toFixed(1)),
    ],
  ];

  const wsCombined = XLSX.utils.aoa_to_sheet(combinedAoa);
  wsCombined["!cols"] = [
    { wch: 16 },
    { wch: 32 },
    { wch: 18 },
    { wch: 20 },
    { wch: 12 },
    { wch: 12 },
    { wch: 16 },
    { wch: 16 },
    { wch: 16 },
    { wch: 16 },
  ];
  XLSX.utils.book_append_sheet(wb, wsCombined, "Laporan Resmi");

  // Sheet 2: Khusus Pareto
  const paretoAoa: (string | number)[][] = [
    ["ANALISIS PARETO PRODUKSI"],
    [`Periode: ${paretoStart || "-"} s/d ${paretoEnd || "-"}`],
    [],
    [
      "No",
      "Item / Nama Part",
      "No. Part",
      "Kategori",
      "OK",
      "NG",
      "Total",
      "Kontribusi (%)",
      "Kumulatif (%)",
      "Klasifikasi",
    ],
    ...paretoRows.map((r, i) => [
      i + 1,
      r.label,
      r.sub ?? "-",
      r.category ?? "-",
      r.ok,
      r.ng,
      r.total,
      Number(r.share.toFixed(2)),
      Number(r.cum.toFixed(2)),
      r.vital ? `Vital (${PARETO_LINE}%)` : "Trivial",
    ]),
    [
      "TOTAL",
      "",
      "",
      "",
      paretoOk,
      paretoNg,
      paretoGrandTotal,
      100,
      Number((paretoRows[paretoRows.length - 1]?.cum ?? 0).toFixed(2)),
      "-",
    ],
  ];
  const wsPareto = XLSX.utils.aoa_to_sheet(paretoAoa);
  wsPareto["!cols"] = [
    { wch: 8 },
    { wch: 32 },
    { wch: 18 },
    { wch: 20 },
    { wch: 12 },
    { wch: 12 },
    { wch: 14 },
    { wch: 16 },
    { wch: 16 },
    { wch: 16 },
  ];
  XLSX.utils.book_append_sheet(wb, wsPareto, "Pareto Produksi");

  // Sheet 3: Rekap Per Part
  const historyAoa: (string | number)[][] = [
    ["REKAP RIWAYAT PRODUKSI PER PART"],
    [`Periode: ${historyStart || "-"} s/d ${historyEnd || "-"}`],
    [],
    [
      "No",
      "No. Part",
      "Nama Part",
      "Kategori",
      "OK",
      "NG",
      "Total Produksi",
      "Yield OK (%)",
    ],
    ...historyPartRows.map((item, idx) => [
      idx + 1,
      item.part_number,
      item.part_type,
      item.category,
      item.ok,
      item.ng,
      item.total,
      Number(item.okRate.toFixed(1)),
    ]),
    [
      "TOTAL",
      `${historyPartRows.length} part`,
      "",
      "",
      historyOk,
      historyNg,
      historyTotal,
      Number(historyOkRate.toFixed(1)),
    ],
  ];
  const wsHistory = XLSX.utils.aoa_to_sheet(historyAoa);
  wsHistory["!cols"] = [
    { wch: 8 },
    { wch: 18 },
    { wch: 32 },
    { wch: 20 },
    { wch: 12 },
    { wch: 12 },
    { wch: 16 },
    { wch: 14 },
  ];
  XLSX.utils.book_append_sheet(wb, wsHistory, "Rekap Per Part");

  XLSX.writeFile(
    wb,
    `laporan-pareto-riwayat-part_${paretoStart || "all"}_${historyEnd || "all"}.xlsx`
  );
}

function exportFormalPdf(params: {
  paretoTitle: string;
  paretoStart: string;
  paretoEnd: string;
  paretoRows: ParetoRow[];
  paretoGrandTotal: number;
  historyStart: string;
  historyEnd: string;
  historyPartRows: PartSummaryRow[];
}) {
  const {
    paretoTitle,
    paretoStart,
    paretoEnd,
    paretoRows,
    paretoGrandTotal,
    historyStart,
    historyEnd,
    historyPartRows,
  } = params;

  const paretoOk = paretoRows.reduce((s, r) => s + r.ok, 0);
  const paretoNg = paretoRows.reduce((s, r) => s + r.ng, 0);

  const historyOk = historyPartRows.reduce((s, i) => s + i.ok, 0);
  const historyNg = historyPartRows.reduce((s, i) => s + i.ng, 0);
  const historyTotal = historyPartRows.reduce((s, i) => s + i.total, 0);
  const historyOkRate = historyTotal > 0 ? (historyOk / historyTotal) * 100 : 0;

  const chartSvg = buildParetoSvgString(paretoRows, paretoTitle);

  const paretoHtmlRows = paretoRows
    .map(
      (r, idx) => `
      <tr>
        <td class="center">${idx + 1}</td>
        <td><strong>${escapeHtml(r.label)}</strong></td>
        <td class="mono">${escapeHtml(r.sub ?? "-")}</td>
        <td>${escapeHtml(r.category ?? "-")}</td>
        <td class="num">${nf.format(r.ok)}</td>
        <td class="num">${nf.format(r.ng)}</td>
        <td class="num bold">${nf.format(r.total)}</td>
        <td class="num">${r.share.toFixed(1)}%</td>
        <td class="num">${r.cum.toFixed(1)}%</td>
        <td class="center"><span class="badge ${r.vital ? "badge-vital" : "badge-trivial"}">${r.vital ? "Vital" : "Trivial"}</span></td>
      </tr>`
    )
    .join("");

  const historyHtmlRows = historyPartRows
    .map(
      (item, idx) => `
      <tr>
        <td class="center">${idx + 1}</td>
        <td class="mono">${escapeHtml(item.part_number)}</td>
        <td><strong>${escapeHtml(item.part_type)}</strong></td>
        <td>${escapeHtml(item.category)}</td>
        <td class="num">${nf.format(item.ok)}</td>
        <td class="num">${nf.format(item.ng)}</td>
        <td class="num bold">${nf.format(item.total)}</td>
        <td class="num">${item.okRate.toFixed(1)}%</td>
      </tr>`
    )
    .join("");

  const html = `<!DOCTYPE html>
<html lang="id">
<head>
  <meta charset="utf-8" />
  <title>Laporan Resmi Pareto & Riwayat Produksi Per Part</title>
  <style>
    @page { size: A4 landscape; margin: 14mm; }
    * { box-sizing: border-box; }
    body {
      font-family: "Segoe UI", Roboto, Helvetica, Arial, sans-serif;
      color: #0f172a;
      background: #ffffff;
      margin: 0;
      font-size: 11px;
      line-height: 1.45;
    }
    .doc-kop {
      display: flex;
      justify-content: space-between;
      align-items: flex-start;
      border-bottom: 3px solid #1d4ed8;
      padding-bottom: 12px;
      margin-bottom: 14px;
    }
    .doc-kop h1 {
      margin: 0;
      font-size: 18px;
      letter-spacing: 0.02em;
      color: #1e3a8a;
      text-transform: uppercase;
    }
    .doc-kop .desc {
      margin-top: 3px;
      color: #475569;
      font-size: 11px;
    }
    .doc-meta-box {
      text-align: right;
      font-size: 10.5px;
      color: #334155;
      background: #eff6ff;
      border: 1px solid #bfdbfe;
      border-radius: 6px;
      padding: 8px 12px;
    }
    .section-bar {
      background: #1e3a8a;
      color: #ffffff;
      padding: 7px 12px;
      font-size: 11.5px;
      font-weight: 700;
      letter-spacing: 0.04em;
      border-radius: 4px;
      margin-top: 14px;
      margin-bottom: 8px;
      display: flex;
      justify-content: space-between;
    }
    .section-bar span.period {
      font-weight: 400;
      color: #dbeafe;
    }
    .kpi-grid {
      display: grid;
      grid-template-columns: repeat(4, 1fr);
      gap: 8px;
      margin-bottom: 10px;
    }
    .kpi {
      border: 1px solid #cbd5e1;
      border-left: 4px solid #1d4ed8;
      border-radius: 4px;
      padding: 7px 10px;
      background: #f8fafc;
    }
    .kpi .lbl { font-size: 9.5px; text-transform: uppercase; color: #475569; font-weight: 600; }
    .kpi .val { font-size: 14px; font-weight: 700; color: #1e3a8a; margin-top: 2px; }
    .chart-box {
      margin-bottom: 12px;
      text-align: center;
    }
    .chart-box svg {
      max-width: 100%;
      height: auto;
    }
    table {
      width: 100%;
      border-collapse: collapse;
      margin-bottom: 14px;
      font-size: 10.5px;
    }
    th {
      background: #1d4ed8;
      color: #ffffff;
      padding: 6px 8px;
      text-align: left;
      font-weight: 600;
      border: 1px solid #1e40af;
    }
    td {
      padding: 5.5px 8px;
      border: 1px solid #e2e8f0;
      vertical-align: middle;
    }
    tr:nth-child(even) td { background: #f8fafc; }
    tfoot td {
      background: #eff6ff !important;
      font-weight: 700;
      color: #1e3a8a;
      border-top: 2px solid #1d4ed8;
      border-bottom: 2px solid #1d4ed8;
    }
    .num { text-align: right; font-variant-numeric: tabular-nums; }
    .center { text-align: center; }
    .bold { font-weight: 700; color: #0f172a; }
    .mono { font-family: ui-monospace, SFMono-Regular, Menlo, monospace; font-size: 10px; }
    .badge {
      display: inline-block;
      padding: 1.5px 7px;
      border-radius: 999px;
      font-size: 9.5px;
      font-weight: 600;
    }
    .badge-vital { background: #dbeafe; color: #1d4ed8; border: 1px solid #93c5fd; }
    .badge-trivial { background: #f1f5f9; color: #475569; border: 1px solid #cbd5e1; }
    .page-break { page-break-before: always; }
    .doc-footer {
      margin-top: 18px;
      padding-top: 10px;
      border-top: 1px solid #cbd5e1;
      display: flex;
      justify-content: space-between;
      font-size: 10px;
      color: #64748b;
    }
  </style>
</head>
<body>
  <div class="doc-kop">
    <div>
      <h1>Laporan Resmi Analisis Pareto &amp; Riwayat Produksi Per Part</h1>
      <div class="desc">Dokumen Rekapitulasi Kontribusi Part (Pareto ${PARETO_LINE}%) dan Ringkasan Produksi Per Part</div>
    </div>
    <div class="doc-meta-box">
      <div><strong>Tanggal Cetak:</strong> ${escapeHtml(new Date().toLocaleString("id-ID"))}</div>
      <div><strong>Pareto:</strong> ${escapeHtml(paretoStart || "-")} s/d ${escapeHtml(paretoEnd || "-")}</div>
      <div><strong>Riwayat:</strong> ${escapeHtml(historyStart || "-")} s/d ${escapeHtml(historyEnd || "-")}</div>
    </div>
  </div>

  <!-- BAGIAN I: PARETO -->
  <div class="section-bar">
    <span>BAGIAN I — ${escapeHtml(paretoTitle.toUpperCase())}</span>
    <span class="period">Periode: ${escapeHtml(paretoStart || "-")} s/d ${escapeHtml(paretoEnd || "-")}</span>
  </div>

  <div class="kpi-grid">
    <div class="kpi">
      <div class="lbl">Total Produksi Pareto</div>
      <div class="val">${nf.format(paretoGrandTotal)}</div>
    </div>
    <div class="kpi">
      <div class="lbl">Total OK Pareto</div>
      <div class="val">${nf.format(paretoOk)}</div>
    </div>
    <div class="kpi">
      <div class="lbl">Total NG Pareto</div>
      <div class="val">${nf.format(paretoNg)}</div>
    </div>
    <div class="kpi">
      <div class="lbl">Jumlah Baris Pareto</div>
      <div class="val">${nf.format(paretoRows.length)}</div>
    </div>
  </div>

  <div class="chart-box">${chartSvg}</div>

  <table>
    <thead>
      <tr>
        <th class="center" style="width:36px;">No</th>
        <th>Item / Nama Part</th>
        <th style="width:105px;">No. Part</th>
        <th style="width:115px;">Kategori</th>
        <th class="num" style="width:75px;">OK</th>
        <th class="num" style="width:75px;">NG</th>
        <th class="num" style="width:85px;">Total</th>
        <th class="num" style="width:80px;">Kontribusi</th>
        <th class="num" style="width:80px;">Kumulatif</th>
        <th class="center" style="width:72px;">Status</th>
      </tr>
    </thead>
    <tbody>
      ${paretoHtmlRows || `<tr><td colspan="10" class="center" style="padding:16px;color:#64748b;">Tidak ada data Pareto pada periode ini.</td></tr>`}
    </tbody>
    <tfoot>
      <tr>
        <td colspan="4">TOTAL ANALISIS PARETO</td>
        <td class="num">${nf.format(paretoOk)}</td>
        <td class="num">${nf.format(paretoNg)}</td>
        <td class="num">${nf.format(paretoGrandTotal)}</td>
        <td class="num">100.0%</td>
        <td class="num">${(paretoRows[paretoRows.length - 1]?.cum ?? 0).toFixed(1)}%</td>
        <td class="center">-</td>
      </tr>
    </tfoot>
  </table>

  <!-- BAGIAN II: RIWAYAT PRODUKSI PER PART -->
  <div class="section-bar page-break">
    <span>BAGIAN II — REKAP RIWAYAT PRODUKSI PER PART</span>
    <span class="period">Periode: ${escapeHtml(historyStart || "-")} s/d ${escapeHtml(historyEnd || "-")}</span>
  </div>

  <div class="kpi-grid">
    <div class="kpi">
      <div class="lbl">Jumlah Part Tercatat</div>
      <div class="val">${nf.format(historyPartRows.length)}</div>
    </div>
    <div class="kpi">
      <div class="lbl">Total OK Riwayat</div>
      <div class="val">${nf.format(historyOk)}</div>
    </div>
    <div class="kpi">
      <div class="lbl">Total NG Riwayat</div>
      <div class="val">${nf.format(historyNg)}</div>
    </div>
    <div class="kpi">
      <div class="lbl">Total Produksi Riwayat</div>
      <div class="val">${nf.format(historyTotal)}</div>
    </div>
  </div>

  <table>
    <thead>
      <tr>
        <th class="center" style="width:36px;">No</th>
        <th style="width:115px;">No. Part</th>
        <th>Nama Part</th>
        <th style="width:130px;">Kategori</th>
        <th class="num" style="width:85px;">OK</th>
        <th class="num" style="width:85px;">NG</th>
        <th class="num" style="width:95px;">Total</th>
        <th class="num" style="width:80px;">Yield OK</th>
      </tr>
    </thead>
    <tbody>
      ${historyHtmlRows || `<tr><td colspan="8" class="center" style="padding:16px;color:#64748b;">Tidak ada riwayat produksi pada periode ini.</td></tr>`}
    </tbody>
    <tfoot>
      <tr>
        <td colspan="4">TOTAL RIWAYAT PER PART</td>
        <td class="num">${nf.format(historyOk)}</td>
        <td class="num">${nf.format(historyNg)}</td>
        <td class="num">${nf.format(historyTotal)}</td>
        <td class="num">${historyOkRate.toFixed(1)}%</td>
      </tr>
    </tfoot>
  </table>

  <div class="doc-footer">
    <span>Dokumen resmi sistem informasi produksi — Biru &amp; Putih Report</span>
    <span>Dicetak otomatis pada ${escapeHtml(new Date().toLocaleString("id-ID"))}</span>
  </div>

  <script>
    window.onload = function () {
      window.print();
    };
  </script>
</body>
</html>`;

  const win = window.open("", "_blank", "width=1100,height=760");
  if (!win) return;
  win.document.open();
  win.document.write(html);
  win.document.close();
}

/* ------------------------------------------------------------------ */
/* Page                                                                */
/* ------------------------------------------------------------------ */

export default function Page() {
  const [parts, setParts] = useState<Part[]>([]);

  // Filter rentang tanggal khusus Pareto
  const [paretoStart, setParetoStart] = useState("");
  const [paretoEnd, setParetoEnd] = useState("");

  // Filter rentang tanggal terpisah khusus Tabel Riwayat Produksi (per part)
  const [historyStart, setHistoryStart] = useState("");
  const [historyEnd, setHistoryEnd] = useState("");

  const [selected, setSelected] = useState<string[]>([]);
  const [order, setOrder] = useState<"size" | "time">("size");

  const [paretoLogs, setParetoLogs] = useState<Log[]>([]);
  const [historyLogs, setHistoryLogs] = useState<Log[]>([]);

  const [ready, setReady] = useState(false);
  const [loadingPareto, setLoadingPareto] = useState(false);
  const [loadingHistory, setLoadingHistory] = useState(false);
  const [error, setError] = useState<string | null>(null);

  // Pencarian & paginasi tabel riwayat per part
  const [searchHistory, setSearchHistory] = useState("");
  const [pageSize, setPageSize] = useState<number>(15);
  const [page, setPage] = useState<number>(1);

  // Muat daftar part dan tentukan rentang awal (30 hari sampai data terbaru)
  useEffect(() => {
    (async () => {
      try {
        const [p, l] = await Promise.all([
          supabase
            .from("master_parts")
            .select("id, part_number, part_type, part_name")
            .order("part_type"),
          supabase
            .from("production_logs")
            .select("date")
            .order("date", { ascending: false })
            .limit(1),
        ]);
        if (p.error) throw p.error;
        if (l.error) throw l.error;
        const last =
          l.data?.[0]?.date ?? new Date().toISOString().slice(0, 10);
        const first = shiftDate(last, -29);
        setParts((p.data ?? []) as Part[]);
        setParetoEnd(last);
        setParetoStart(first);
        setHistoryEnd(last);
        setHistoryStart(first);
        setReady(true);
      } catch (e: any) {
        setError(e?.message ?? "Gagal memuat data awal");
      }
    })();
  }, []);

  // Fetch data Pareto berdasarkan rentang tanggal Pareto & part terpilih
  useEffect(() => {
    if (!ready || !paretoStart || !paretoEnd) return;
    let cancelled = false;
    setLoadingPareto(true);
    setError(null);
    fetchLogs(paretoStart, paretoEnd, selected)
      .then((d) => !cancelled && setParetoLogs(d))
      .catch((e) =>
        !cancelled && setError(e?.message ?? "Gagal memuat data Pareto")
      )
      .finally(() => !cancelled && setLoadingPareto(false));
    return () => {
      cancelled = true;
    };
  }, [ready, paretoStart, paretoEnd, selected]);

  // Fetch data Riwayat Produksi berdasarkan rentang tanggal riwayat terpisah & part terpilih
  useEffect(() => {
    if (!ready || !historyStart || !historyEnd) return;
    let cancelled = false;
    setLoadingHistory(true);
    setError(null);
    setPage(1);
    fetchLogs(historyStart, historyEnd, selected)
      .then((d) => !cancelled && setHistoryLogs(d))
      .catch((e) =>
        !cancelled && setError(e?.message ?? "Gagal memuat riwayat produksi")
      )
      .finally(() => !cancelled && setLoadingHistory(false));
    return () => {
      cancelled = true;
    };
  }, [ready, historyStart, historyEnd, selected]);

  const single = selected.length === 1;
  const chronological = single && order === "time";

  const partMap = useMemo(
    () => new Map(parts.map((p) => [p.id, p])),
    [parts]
  );

  const { rows: paretoRows, grandTotal, vitalCount } = useMemo(
    () => buildParetoRows(paretoLogs, partMap, single, chronological),
    [paretoLogs, partMap, single, chronological]
  );

  const historyPartRows = useMemo(
    () => buildPartSummaryRows(historyLogs, partMap, searchHistory),
    [historyLogs, partMap, searchHistory]
  );

  const totalPages = Math.max(1, Math.ceil(historyPartRows.length / pageSize));
  const safePage = Math.min(page, totalPages);
  const paginatedHistory = useMemo(() => {
    const startIdx = (safePage - 1) * pageSize;
    return historyPartRows.slice(startIdx, startIdx + pageSize);
  }, [historyPartRows, safePage, pageSize]);

  const average = paretoRows.length ? grandTotal / paretoRows.length : 0;

  const paretoTitle = single
    ? chronological
      ? "Produksi harian"
      : "Kontribusi produksi per hari"
    : "Pareto produksi per part";

  const canExport = paretoRows.length > 0 || historyPartRows.length > 0;

  return (
    <main className="min-h-screen bg-gradient-to-b from-blue-50/80 via-white to-blue-50/40 text-slate-900">
      <div className="mx-auto max-w-6xl px-4 py-8 sm:px-6">
        {/* Header Biru-Putih */}
        <header className="mb-6 rounded-2xl border border-blue-100 bg-white p-6 shadow-sm">
          <div className="flex flex-col justify-between gap-4 sm:flex-row sm:items-center">
            <div>
              <span className="inline-flex items-center gap-1.5 rounded-full bg-blue-50 px-3 py-1 text-xs font-semibold text-blue-700 ring-1 ring-inset ring-blue-200">
                <span className="h-2 w-2 rounded-full bg-blue-600" />
                Dashboard Produksi
              </span>
              <h1 className="mt-2.5 text-2xl font-bold tracking-tight text-blue-950">
                Pareto &amp; Riwayat Produksi
              </h1>
              <p className="mt-1 text-sm text-slate-600">
                Analisis kontribusi produksi (OK + NG) berdasarkan{" "}
                <strong className="font-medium text-blue-900">nama part</strong>{" "}
                serta rekap produksi per part pada rentang tanggal terpisah.
              </p>
            </div>

            {/* Tombol Export Formal (.xlsx & PDF) */}
            <div className="flex flex-wrap items-center gap-2.5">
              <button
                type="button"
                disabled={!canExport}
                onClick={() =>
                  exportFormalXlsx({
                    paretoTitle,
                    paretoStart,
                    paretoEnd,
                    paretoRows,
                    paretoGrandTotal: grandTotal,
                    historyStart,
                    historyEnd,
                    historyPartRows,
                  })
                }
                className="inline-flex items-center gap-2 rounded-xl border border-blue-200 bg-blue-50 px-4 py-2.5 text-sm font-semibold text-blue-800 transition hover:bg-blue-100 disabled:cursor-not-allowed disabled:opacity-50"
              >
                <svg
                  className="h-4 w-4 text-blue-700"
                  viewBox="0 0 24 24"
                  fill="none"
                  stroke="currentColor"
                  strokeWidth="2"
                >
                  <path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z" />
                  <polyline points="14 2 14 8 20 8" />
                  <path d="M8 13h8M8 17h8" />
                </svg>
                Export Excel (.xlsx)
              </button>

              <button
                type="button"
                disabled={!canExport}
                onClick={() =>
                  exportFormalPdf({
                    paretoTitle,
                    paretoStart,
                    paretoEnd,
                    paretoRows,
                    paretoGrandTotal: grandTotal,
                    historyStart,
                    historyEnd,
                    historyPartRows,
                  })
                }
                className="inline-flex items-center gap-2 rounded-xl bg-blue-700 px-4 py-2.5 text-sm font-semibold text-white shadow-sm transition hover:bg-blue-800 disabled:cursor-not-allowed disabled:opacity-50"
              >
                <svg
                  className="h-4 w-4"
                  viewBox="0 0 24 24"
                  fill="none"
                  stroke="currentColor"
                  strokeWidth="2"
                >
                  <polyline points="6 9 6 2 18 2 18 9" />
                  <path d="M6 18H4a2 2 0 0 1-2-2v-5a2 2 0 0 1 2-2h16a2 2 0 0 1 2 2v5a2 2 0 0 1-2 2h-2" />
                  <rect x="6" y="14" width="12" height="8" />
                </svg>
                Export PDF Resmi
              </button>
            </div>
          </div>
        </header>

        {/* Filter Pareto & Part */}
        <section className="mb-6 flex flex-wrap items-end gap-4 rounded-2xl border border-blue-100 bg-white p-4 shadow-sm sm:p-5">
          <div className="w-full border-b border-blue-50 pb-2 text-xs font-semibold uppercase tracking-wider text-blue-700">
            Filter Grafik Pareto &amp; Part
          </div>

          <label className="text-sm">
            <span className="mb-1.5 block font-medium text-blue-950">
              Dari tanggal (Pareto)
            </span>
            <input
              type="date"
              value={paretoStart}
              max={paretoEnd || undefined}
              onChange={(e) => setParetoStart(e.target.value)}
              className="rounded-xl border border-blue-200 bg-white px-3 py-2 text-sm text-slate-800 outline-none transition focus:border-blue-600 focus:ring-2 focus:ring-blue-100"
            />
          </label>
          <label className="text-sm">
            <span className="mb-1.5 block font-medium text-blue-950">
              Sampai tanggal (Pareto)
            </span>
            <input
              type="date"
              value={paretoEnd}
              min={paretoStart || undefined}
              onChange={(e) => setParetoEnd(e.target.value)}
              className="rounded-xl border border-blue-200 bg-white px-3 py-2 text-sm text-slate-800 outline-none transition focus:border-blue-600 focus:ring-2 focus:ring-blue-100"
            />
          </label>

          <PartPicker parts={parts} selected={selected} onChange={setSelected} />

          {single && (
            <div className="text-sm">
              <span className="mb-1.5 block font-medium text-blue-950">
                Urutan
              </span>
              <div className="inline-flex overflow-hidden rounded-xl border border-blue-200 bg-blue-50/50 p-0.5">
                {(
                  [
                    ["size", "Terbesar"],
                    ["time", "Kronologis"],
                  ] as const
                ).map(([v, label]) => (
                  <button
                    key={v}
                    type="button"
                    onClick={() => setOrder(v)}
                    className={`rounded-lg px-3.5 py-1.5 text-sm font-medium transition ${
                      order === v
                        ? "bg-blue-700 text-white shadow-xs"
                        : "text-blue-900 hover:bg-blue-100/70"
                    }`}
                  >
                    {label}
                  </button>
                ))}
              </div>
            </div>
          )}
        </section>

        {/* Ringkasan Pareto */}
        <section className="mb-6 grid grid-cols-1 gap-4 sm:grid-cols-3">
          <Stat
            label="Total produksi (Pareto)"
            value={nf.format(grandTotal)}
            accent="blue"
          />
          <Stat
            label={single ? "Jumlah hari" : "Jumlah part"}
            value={nf.format(
              paretoRows.filter((r) => r.key !== "__other").length
            )}
            accent="sky"
          />
          <Stat
            label={
              chronological
                ? "Rata-rata per hari"
                : `Part/hari yang membentuk ${PARETO_LINE}%`
            }
            value={
              chronological ? nf.format(Math.round(average)) : String(vitalCount)
            }
            accent="indigo"
          />
        </section>

        {/* Chart Pareto */}
        <section className="mb-8 rounded-2xl border border-blue-100 bg-white p-4 shadow-sm sm:p-6">
          <div className="mb-4 flex items-baseline justify-between gap-4 border-b border-blue-50 pb-3">
            <div>
              <h2 className="text-base font-bold text-blue-950">
                {paretoTitle}
              </h2>
              <p className="text-xs text-slate-500">
                {chronological
                  ? "Pergerakan harian dengan garis rata-rata"
                  : `Batang biru tua menandakan kontributor utama hingga ambang ${PARETO_LINE}%`}
              </p>
            </div>
            {loadingPareto && (
              <span className="rounded-full bg-blue-50 px-3 py-1 text-xs font-medium text-blue-700">
                Memuat data…
              </span>
            )}
          </div>

          {error ? (
            <p className="rounded-xl border border-red-200 bg-red-50 p-4 text-sm text-red-700">
              {error}. Periksa kebijakan RLS (perlu izin select untuk
              master_parts dan production_logs) dan variabel env Supabase.
            </p>
          ) : paretoRows.length === 0 && !loadingPareto ? (
            <p className="py-16 text-center text-sm text-slate-500">
              Tidak ada data produksi pada filter ini. Ubah rentang tanggal
              atau pilihan part.
            </p>
          ) : (
            <>
              <div className="h-[420px] w-full">
                <ResponsiveContainer width="100%" height="100%">
                  <ComposedChart
                    data={paretoRows}
                    margin={{ top: 10, right: 8, bottom: 8, left: 0 }}
                  >
                    <CartesianGrid
                      strokeDasharray="3 3"
                      stroke="#dbeafe"
                      vertical={false}
                    />
                    <XAxis
                      dataKey="label"
                      interval={0}
                      angle={-35}
                      textAnchor="end"
                      height={84}
                      tick={{ fontSize: 12, fill: "#1e3a8a" }}
                      tickFormatter={(v: string) =>
                        v.length > 16 ? v.slice(0, 15) + "…" : v
                      }
                    />
                    <YAxis
                      yAxisId="left"
                      tick={{ fontSize: 12, fill: "#334155" }}
                      tickFormatter={(v) => nf.format(v)}
                      width={64}
                    />
                    {!chronological && (
                      <YAxis
                        yAxisId="right"
                        orientation="right"
                        domain={[0, 100]}
                        tickFormatter={(v) => `${v}%`}
                        tick={{ fontSize: 12, fill: "#0284c7" }}
                        width={48}
                      />
                    )}
                    <Tooltip
                      content={<ChartTooltip chronological={chronological} />}
                    />
                    <Bar yAxisId="left" dataKey="total" radius={[6, 6, 0, 0]}>
                      {paretoRows.map((r) => (
                        <Cell
                          key={r.key}
                          fill={
                            chronological || r.vital
                              ? COLOR_VITAL
                              : COLOR_TRIVIAL
                          }
                        />
                      ))}
                    </Bar>
                    {chronological ? (
                      <ReferenceLine
                        yAxisId="left"
                        y={average}
                        stroke={COLOR_CUM}
                        strokeDasharray="5 4"
                        label={{
                          value: "Rata-rata",
                          position: "insideTopRight",
                          fontSize: 12,
                          fill: COLOR_CUM,
                        }}
                      />
                    ) : (
                      <>
                        <Line
                          yAxisId="right"
                          dataKey="cum"
                          type="monotone"
                          stroke={COLOR_CUM}
                          strokeWidth={2.5}
                          dot={{ r: 3.5, fill: COLOR_CUM, stroke: "#fff" }}
                        />
                        <ReferenceLine
                          yAxisId="right"
                          y={PARETO_LINE}
                          stroke="#1e40af"
                          strokeDasharray="5 4"
                        />
                      </>
                    )}
                  </ComposedChart>
                </ResponsiveContainer>
              </div>

              <Legend chronological={chronological} />
            </>
          )}
        </section>

        {/* Tabel Riwayat Produksi (1 Baris Per Part) */}
        <section className="rounded-2xl border border-blue-100 bg-white p-4 shadow-sm sm:p-6">
          <div className="mb-4 flex flex-col justify-between gap-3 border-b border-blue-50 pb-4 sm:flex-row sm:items-center">
            <div>
              <div className="flex items-center gap-2">
                <h2 className="text-base font-bold text-blue-950">
                  Riwayat Produksi (Per Part)
                </h2>
                {loadingHistory && (
                  <span className="rounded-full bg-blue-50 px-2.5 py-0.5 text-xs font-medium text-blue-700">
                    Memuat…
                  </span>
                )}
              </div>
              <p className="text-xs text-slate-500">
                Ringkasan {nf.format(historyPartRows.length)} part pada rentang
                tanggal riwayat ({historyStart || "-"} s/d {historyEnd || "-"})
              </p>
            </div>

            <div className="flex flex-wrap items-center gap-2.5">
              <input
                value={searchHistory}
                onChange={(e) => {
                  setSearchHistory(e.target.value);
                  setPage(1);
                }}
                placeholder="Cari no. part, nama part, kategori..."
                className="w-60 rounded-xl border border-blue-200 bg-blue-50/40 px-3.5 py-2 text-sm text-slate-800 outline-none transition focus:border-blue-600 focus:bg-white focus:ring-2 focus:ring-blue-100"
              />

              <select
                value={pageSize}
                onChange={(e) => {
                  setPageSize(Number(e.target.value));
                  setPage(1);
                }}
                aria-label="Jumlah baris per halaman"
                className="rounded-xl border border-blue-200 bg-white px-3 py-2 text-sm text-blue-950 outline-none transition focus:border-blue-600"
              >
                {[10, 15, 25, 50].map((n) => (
                  <option key={n} value={n}>
                    {n} / hal
                  </option>
                ))}
              </select>
            </div>
          </div>

          {/* Filter Rentang Tanggal Terpisah untuk Riwayat Produksi */}
          <div className="mb-5 flex flex-wrap items-end gap-4 rounded-xl border border-blue-100 bg-blue-50/50 p-3.5">
            <label className="text-sm">
              <span className="mb-1 block text-xs font-semibold text-blue-900">
                Dari tanggal (Riwayat)
              </span>
              <input
                type="date"
                value={historyStart}
                max={historyEnd || undefined}
                onChange={(e) => setHistoryStart(e.target.value)}
                className="rounded-xl border border-blue-200 bg-white px-3 py-1.5 text-sm text-slate-800 outline-none transition focus:border-blue-600 focus:ring-2 focus:ring-blue-100"
              />
            </label>

            <label className="text-sm">
              <span className="mb-1 block text-xs font-semibold text-blue-900">
                Sampai tanggal (Riwayat)
              </span>
              <input
                type="date"
                value={historyEnd}
                min={historyStart || undefined}
                onChange={(e) => setHistoryEnd(e.target.value)}
                className="rounded-xl border border-blue-200 bg-white px-3 py-1.5 text-sm text-slate-800 outline-none transition focus:border-blue-600 focus:ring-2 focus:ring-blue-100"
              />
            </label>

            <button
              type="button"
              onClick={() => {
                setHistoryStart(paretoStart);
                setHistoryEnd(paretoEnd);
              }}
              className="rounded-xl border border-blue-200 bg-white px-3 py-2 text-xs font-semibold text-blue-700 transition hover:bg-blue-100/60"
            >
              Samakan dengan tanggal Pareto
            </button>
          </div>

          <div className="overflow-x-auto rounded-xl border border-blue-100">
            <table className="min-w-full divide-y divide-blue-100 text-sm">
              <thead className="bg-blue-700 text-white">
                <tr>
                  <th className="px-4 py-3 text-left font-semibold">No. Part</th>
                  <th className="px-4 py-3 text-left font-semibold">
                    Nama Part
                  </th>
                  <th className="px-4 py-3 text-left font-semibold">
                    Kategori
                  </th>
                  <th className="px-4 py-3 text-right font-semibold">OK</th>
                  <th className="px-4 py-3 text-right font-semibold">NG</th>
                  <th className="px-4 py-3 text-right font-semibold">Total</th>
                  <th className="px-4 py-3 text-right font-semibold">
                    Yield OK
                  </th>
                </tr>
              </thead>
              <tbody className="divide-y divide-blue-50 bg-white">
                {paginatedHistory.length === 0 ? (
                  <tr>
                    <td
                      colSpan={7}
                      className="px-4 py-12 text-center text-sm text-slate-500"
                    >
                      {loadingHistory
                        ? "Memuat riwayat produksi…"
                        : "Tidak ada riwayat produksi yang sesuai."}
                    </td>
                  </tr>
                ) : (
                  paginatedHistory.map((item) => (
                    <tr
                      key={item.part_id}
                      className="transition hover:bg-blue-50/70"
                    >
                      <td className="whitespace-nowrap px-4 py-3 font-mono text-xs text-blue-800">
                        {item.part_number}
                      </td>
                      <td className="px-4 py-3 font-semibold text-blue-950">
                        {item.part_type}
                      </td>
                      <td className="whitespace-nowrap px-4 py-3">
                        <span className="inline-flex rounded-full bg-blue-50 px-2.5 py-0.5 text-xs font-medium text-blue-700 ring-1 ring-inset ring-blue-200">
                          {item.category}
                        </span>
                      </td>
                      <td className="whitespace-nowrap px-4 py-3 text-right font-medium text-blue-700 tabular-nums">
                        {nf.format(item.ok)}
                      </td>
                      <td className="whitespace-nowrap px-4 py-3 text-right font-medium text-sky-700 tabular-nums">
                        {nf.format(item.ng)}
                      </td>
                      <td className="whitespace-nowrap px-4 py-3 text-right font-bold text-blue-950 tabular-nums">
                        {nf.format(item.total)}
                      </td>
                      <td className="whitespace-nowrap px-4 py-3 text-right font-medium text-blue-800 tabular-nums">
                        {item.okRate.toFixed(1)}%
                      </td>
                    </tr>
                  ))
                )}
              </tbody>
            </table>
          </div>

          {/* Footer Paginasi */}
          {historyPartRows.length > 0 && (
            <div className="mt-4 flex flex-col items-center justify-between gap-3 text-xs text-slate-600 sm:flex-row">
              <div>
                Halaman{" "}
                <strong className="text-blue-950">{safePage}</strong> dari{" "}
                <strong className="text-blue-950">{totalPages}</strong> (
                {nf.format(historyPartRows.length)} part)
              </div>
              <div className="flex items-center gap-2">
                <button
                  type="button"
                  disabled={safePage <= 1}
                  onClick={() => setPage((p) => Math.max(1, p - 1))}
                  className="rounded-lg border border-blue-200 bg-white px-3 py-1.5 font-medium text-blue-800 transition hover:bg-blue-50 disabled:cursor-not-allowed disabled:opacity-40"
                >
                  Sebelumnya
                </button>
                <button
                  type="button"
                  disabled={safePage >= totalPages}
                  onClick={() => setPage((p) => Math.min(totalPages, p + 1))}
                  className="rounded-lg border border-blue-200 bg-white px-3 py-1.5 font-medium text-blue-800 transition hover:bg-blue-50 disabled:cursor-not-allowed disabled:opacity-40"
                >
                  Berikutnya
                </button>
              </div>
            </div>
          )}
        </section>
      </div>
    </main>
  );
}

/* ------------------------------------------------------------------ */
/* Komponen kecil                                                      */
/* ------------------------------------------------------------------ */

function Stat({
  label,
  value,
  accent = "blue",
}: {
  label: string;
  value: string;
  accent?: "blue" | "sky" | "indigo";
}) {
  const badgeColor =
    accent === "sky"
      ? "bg-sky-500"
      : accent === "indigo"
      ? "bg-indigo-600"
      : "bg-blue-700";

  return (
    <div className="rounded-2xl border border-blue-100 bg-white px-5 py-4 shadow-sm">
      <div className="flex items-center gap-2 text-sm font-medium text-slate-600">
        <span className={`h-2 w-2 rounded-full ${badgeColor}`} />
        <span>{label}</span>
      </div>
      <div className="mt-1.5 text-2xl font-bold text-blue-950 tabular-nums">
        {value}
      </div>
    </div>
  );
}

function Legend({ chronological }: { chronological: boolean }) {
  const item = (color: string, text: string, line = false) => (
    <span className="inline-flex items-center gap-2">
      <span
        className={line ? "h-0.5 w-4" : "h-3 w-3 rounded-sm"}
        style={{ background: color }}
      />
      {text}
    </span>
  );
  return (
    <div className="mt-3 flex flex-wrap gap-x-5 gap-y-1 text-sm text-slate-600">
      {chronological ? (
        <>
          {item(COLOR_VITAL, "Produksi per hari")}
          {item(COLOR_CUM, "Rata-rata", true)}
        </>
      ) : (
        <>
          {item(COLOR_VITAL, `Membentuk ${PARETO_LINE}% pertama`)}
          {item(COLOR_TRIVIAL, "Sisanya")}
          {item(COLOR_CUM, "Kumulatif %", true)}
        </>
      )}
    </div>
  );
}

function ChartTooltip({
  active,
  payload,
  chronological,
}: {
  active?: boolean;
  payload?: { payload: ParetoRow }[];
  chronological: boolean;
}) {
  if (!active || !payload?.length) return null;
  const r = payload[0].payload;
  return (
    <div className="rounded-xl border border-blue-200 bg-white p-3.5 text-sm shadow-lg">
      <div className="font-bold text-blue-950">{r.label}</div>
      {r.sub && (
        <div className="font-mono text-xs text-blue-700">{r.sub}</div>
      )}
      {r.category && (
        <div className="mt-0.5 text-xs text-slate-500">
          Kategori: {r.category}
        </div>
      )}
      <dl className="mt-2.5 grid grid-cols-[auto_auto] gap-x-4 gap-y-1 tabular-nums">
        <dt className="text-slate-600">Total</dt>
        <dd className="text-right font-bold text-blue-950">
          {nf.format(r.total)}
        </dd>
        <dt className="text-slate-600">OK</dt>
        <dd className="text-right font-medium text-blue-700">
          {nf.format(r.ok)}
        </dd>
        <dt className="text-slate-600">NG</dt>
        <dd className="text-right font-medium text-sky-700">
          {nf.format(r.ng)}
        </dd>
        <dt className="text-slate-600">Kontribusi</dt>
        <dd className="text-right">{r.share.toFixed(1)}%</dd>
        {!chronological && (
          <>
            <dt className="text-slate-600">Kumulatif</dt>
            <dd className="text-right font-medium text-sky-700">
              {r.cum.toFixed(1)}%
            </dd>
          </>
        )}
      </dl>
    </div>
  );
}

function PartPicker({
  parts,
  selected,
  onChange,
}: {
  parts: Part[];
  selected: string[];
  onChange: (ids: string[]) => void;
}) {
  const [open, setOpen] = useState(false);
  const [q, setQ] = useState("");

  const filtered = parts.filter((p) =>
    `${p.part_type} ${p.part_number} ${p.part_name ?? ""}`
      .toLowerCase()
      .includes(q.toLowerCase())
  );

  const toggle = (id: string) =>
    onChange(
      selected.includes(id)
        ? selected.filter((x) => x !== id)
        : [...selected, id]
    );

  const summary =
    selected.length === 0
      ? "Semua part"
      : selected.length === 1
      ? parts.find((p) => p.id === selected[0])?.part_type ?? "1 part"
      : `${selected.length} part dipilih`;

  return (
    <div className="relative text-sm">
      <span className="mb-1.5 block font-medium text-blue-950">Part</span>
      <button
        type="button"
        onClick={() => setOpen((o) => !o)}
        className="flex w-60 items-center justify-between rounded-xl border border-blue-200 bg-white px-3.5 py-2 text-left text-slate-800 transition hover:border-blue-400"
      >
        <span className="truncate font-medium">{summary}</span>
        <span className="ml-2 text-blue-600">▾</span>
      </button>

      {open && (
        <div className="absolute z-20 mt-1.5 w-80 rounded-xl border border-blue-200 bg-white p-2.5 shadow-xl">
          <input
            autoFocus
            value={q}
            onChange={(e) => setQ(e.target.value)}
            placeholder="Cari nama, nomor, atau kategori part"
            className="mb-2 w-full rounded-lg border border-blue-200 px-3 py-1.5 text-sm outline-none focus:border-blue-600"
          />
          <div className="mb-2 flex justify-between px-1 text-xs">
            <button
              type="button"
              className="font-semibold text-blue-700 hover:underline"
              onClick={() => onChange([])}
            >
              Semua part
            </button>
            <button
              type="button"
              className="font-medium text-slate-600 hover:underline"
              onClick={() => setOpen(false)}
            >
              Tutup
            </button>
          </div>
          <ul className="max-h-64 overflow-y-auto divide-y divide-blue-50">
            {filtered.map((p) => (
              <li key={p.id}>
                <label className="flex cursor-pointer items-start gap-2.5 rounded-lg px-2 py-2 hover:bg-blue-50">
                  <input
                    type="checkbox"
                    checked={selected.includes(p.id)}
                    onChange={() => toggle(p.id)}
                    className="mt-1 accent-blue-700"
                  />
                  <span className="min-w-0 flex-1">
                    <span className="block font-semibold text-blue-950">
                      {p.part_type}
                    </span>
                    <span className="block font-mono text-xs text-blue-700">
                      {p.part_number}
                    </span>
                    {p.part_name && (
                      <span className="mt-0.5 inline-block rounded bg-blue-50 px-1.5 py-0.5 text-[11px] text-slate-600">
                        {p.part_name}
                      </span>
                    )}
                  </span>
                </label>
              </li>
            ))}
            {filtered.length === 0 && (
              <li className="px-2 py-4 text-center text-slate-500">
                Part tidak ditemukan.
              </li>
            )}
          </ul>
        </div>
      )}
    </div>
  );
}