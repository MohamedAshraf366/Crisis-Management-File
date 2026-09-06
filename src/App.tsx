import React, { useState, useMemo, useCallback, useRef } from "react";
import * as XLSX from "xlsx";
import { Upload, Download, RotateCcw, Search, GripVertical, AlertTriangle, Cable, Phone, Linkedin } from "lucide-react";

// ---------------------------------------------------------------------------
// Types
// ---------------------------------------------------------------------------
type SheetKey = "term" | "b2b" | "notp";
type StatBucket = { count: number; cap: number };
type CustomerStat = Record<SheetKey, StatBucket>;
type StatsMap = Record<string, CustomerStat>;
type RawRow = { customer: string; service: string; type: SheetKey };

interface SummaryMetrics {
  passThroughUnprotected: number | null; // "Passing-Through Affected Circuits"
  backToBackAffected: number | null; // "Back to Back Affected Circuits"
  passThroughProtected: number | null; // "Passing-Through Protected Circuits"
  passThroughAson: number | null; // "Passing-Through ASON Protected Circuits"
  found: boolean;
}

interface ParsedWorkbook {
  stats: StatsMap;
  rawRows: RawRow[];
  unknownServices: string[];
  matchedSheets: number;
  totalRows: number;
  summary: SummaryMetrics;
}

interface CategoryDef {
  group: string | null;
  label: string;
}

interface CategoryComputed extends CategoryDef {
  names: string[];
  byType: Record<SheetKey, StatBucket>;
  totalCount: number;
  totalCap: number;
}

type Assignments = Record<string, string>;

// Display order + labels for the three order-status sheets, used for both
// the on-screen tooltip breakdown and the exported workbook's columns.
const DISPLAY_TYPES: { key: SheetKey; label: string }[] = [
  { key: "term", label: "Terminated" },
  { key: "b2b", label: "Back to Back" },
  { key: "notp", label: "Not_Protected" },
];

// ---------------------------------------------------------------------------
// Target categories (fixed rows of the report), grouped exactly like the
// customer-impact template: GSM / ISP / TE / OTHER / Others.
// ---------------------------------------------------------------------------
const CATEGORIES: CategoryDef[] = [
  { group: "GSM", label: "Vodafone" },
  { group: null, label: "Etisalat" },
  { group: null, label: "Orange" },
  { group: "ISP", label: "Vodafone Data" },
  { group: null, label: "Etisalat Data (NOL+Egynet)" },
  { group: null, label: "Orange Data" },
  { group: null, label: "Noor" },
  { group: "TE", label: "TE-IPCORE" },
  { group: null, label: "DWS-MOB" },
  { group: "OTHER", label: "ستالايت-جهات سيادية-سنترالات" },
  { group: null, label: "NATIONAL ROAMING" },
  { group: null, label: "TE_DCN" },
  { group: "Others", label: "VIP" },
  { group: null, label: "Enterprises" },
];
const UNASSIGNED = "__unassigned__";

// ---------------------------------------------------------------------------
// Service string -> circuit capacity in Gbps
// ---------------------------------------------------------------------------
function toGbps(serviceRaw: string | null | undefined): { value: number; known: boolean } {
  if (serviceRaw === null || serviceRaw === undefined || String(serviceRaw).trim() === "")
    return { value: 0, known: true };
  const s = String(serviceRaw).trim();
  // Some exports already give the capacity as a bare number in Gbps (e.g. "1", "10", "0.002")
  if (/^\d+(?:\.\d+)?$/.test(s)) return { value: parseFloat(s), known: true };
  let m: RegExpMatchArray | null;
  if ((m = s.match(/^(\d+(?:\.\d+)?)\s*Giga\s*Ether\s*\(GE\)$/i))) return { value: parseFloat(m[1]), known: true };
  if (/^Giga\s*Ether\s*\(GE\)$/i.test(s)) return { value: 1, known: true };
  if ((m = s.match(/^(\d+(?:\.\d+)?)\s*G\s*Ethernet$/i))) return { value: parseFloat(m[1]), known: true };
  if (/^1G$/i.test(s)) return { value: 1, known: true };
  if ((m = s.match(/^(\d+(?:\.\d+)?)\s*G$/i))) return { value: parseFloat(m[1]), known: true };
  if ((m = s.match(/^(\d+(?:\.\d+)?)\s*Mega/i))) return { value: parseFloat(m[1]) / 1000, known: true };
  if ((m = s.match(/^(\d+(?:\.\d+)?)\s*m-Optical$/i))) return { value: parseFloat(m[1]) / 1000, known: true };
  if ((m = s.match(/^(\d+(?:\.\d+)?)\s*STM-1/i))) return { value: (parseFloat(m[1]) * 155.52) / 1000, known: true };
  if ((m = s.match(/^(\d+(?:\.\d+)?)\s+of\s+(\d+(?:\.\d+)?)$/i)))
    return { value: (parseFloat(m[1]) * 2.048) / 1000, known: true };
  return { value: 0, known: false };
}

// ---------------------------------------------------------------------------
// Best-guess default category for a customer name, based on naming
// conventions seen in these reports. Anything that doesn't match a rule
// lands in the Unassigned pool for a human to place.
// ---------------------------------------------------------------------------
function defaultCategory(nameRaw: string): string | null {
  const name = nameRaw.toUpperCase();
  const has = (s: string) => name.includes(s);
  if (has("VODAFONE") && has("DATA")) return "Vodafone Data";
  if (has("VODAFONE")) return "Vodafone";
  if ((has("ETISALAT") || has("ETM")) && has("DATA")) return "Etisalat Data (NOL+Egynet)";
  if (has("ETISALAT") || has("ETM")) return "Etisalat";
  if (name === "NOL" || has("EGYNET")) return "Etisalat Data (NOL+Egynet)";
  if (has("ORANGE") && has("DATA")) return "Orange Data";
  if (has("ORANGE") || has("OEG")) return "Orange";
  if (has("NOOR")) return "Noor";
  if (has("TE-IPCORE") || has("TE_IPCORE") || has("TEIPCORE")) return "TE-IPCORE";
  if (has("DWS")) return "DWS-MOB";
  if (has("TE_DCN") || has("TEDCN")) return "TE_DCN";
  if (has("ROAMING")) return "NATIONAL ROAMING";
  if (has("VIP")) return "VIP";
  const govKeywords = ["الشرطة", "الدفاع", "الطوارئ", "ARMY", "سيادي"];
  if (govKeywords.some((k) => nameRaw.includes(k) || name.includes(k))) return "ستالايت-جهات سيادية-سنترالات";
  return null;
}

const SHEET_TYPES: { key: SheetKey; test: RegExp; short: string }[] = [
  { key: "term", test: /terminat/i, short: "Terminated" },
  { key: "b2b", test: /back.*back/i, short: "Back to Back" },
  { key: "notp", test: /not.?protect/i, short: "Not_Protected" },
];

function emptyStat(): CustomerStat {
  const zero = () => ({ count: 0, cap: 0 });
  return { term: zero(), b2b: zero(), notp: zero() };
}

// ---------------------------------------------------------------------------
// Summary tab — pulls the headline circuit counts straight from the
// workbook's own "Summary" sheet rather than re-deriving them, since that
// sheet is the source of truth for pass-through and back-to-back totals.
// Labels sit one row above their numeric value, in the same column.
// ---------------------------------------------------------------------------
const SUMMARY_LABELS: { key: keyof Omit<SummaryMetrics, "found">; label: string }[] = [
  { key: "passThroughProtected", label: "passing-through protected circuits" },
  { key: "passThroughAson", label: "passing-through ason protected circuits" },
  { key: "passThroughUnprotected", label: "passing-through affected circuits" },
  { key: "backToBackAffected", label: "back to back affected circuits" },
];

function parseSummarySheet(wb: XLSX.WorkBook): SummaryMetrics {
  const empty: SummaryMetrics = {
    passThroughUnprotected: null,
    backToBackAffected: null,
    passThroughProtected: null,
    passThroughAson: null,
    found: false,
  };
  const sheetName = wb.SheetNames.find((n) => /summary/i.test(n));
  if (!sheetName) return empty;
  const ws = wb.Sheets[sheetName];
  const aoa = XLSX.utils.sheet_to_json<unknown[]>(ws, { header: 1, defval: null, raw: false });

  const result = { ...empty, found: true };
  for (let r = 0; r < aoa.length; r++) {
    const row = aoa[r] || [];
    for (let c = 0; c < row.length; c++) {
      const cell = row[c];
      if (typeof cell !== "string") continue;
      const norm = cell.trim().toLowerCase();
      const match = SUMMARY_LABELS.find((l) => l.label === norm);
      if (!match) continue;
      const valueRow = aoa[r + 1] || [];
      const raw = valueRow[c];
      const num = raw === null || raw === undefined || raw === "" ? null : parseFloat(String(raw));
      result[match.key] = Number.isFinite(num as number) ? (num as number) : null;
    }
  }
  return result;
}

// ---------------------------------------------------------------------------
// Parse the uploaded workbook into per-customer stats
// ---------------------------------------------------------------------------
function parseWorkbook(wb: XLSX.WorkBook): ParsedWorkbook {
  const stats: StatsMap = {};
  const rawRows: RawRow[] = [];
  const unknownServices = new Set<string>();
  let matchedSheets = 0;
  let totalRows = 0;

  for (const sheetName of wb.SheetNames) {
    const typeInfo = SHEET_TYPES.find((t) => t.test.test(sheetName));
    if (!typeInfo) continue;
    matchedSheets++;
    const ws = wb.Sheets[sheetName];
    const aoa = XLSX.utils.sheet_to_json<unknown[]>(ws, { header: 1, defval: null, raw: false });

    let headerRowIdx = -1;
    let custCol = -1;
    let svcCol = -1;
    for (let r = 0; r < Math.min(aoa.length, 20); r++) {
      const row = aoa[r] || [];
      const ci = row.findIndex((v) => typeof v === "string" && v.trim().toLowerCase().includes("customer"));
      const si = row.findIndex((v) => typeof v === "string" && /service/i.test(v.trim()));
      // Require both columns in the same row — the report's title block also
      // has a lone "Customer" label, so matching on that alone picks the
      // wrong row. Real column headers always carry Customer + Service together.
      if (ci !== -1 && si !== -1) {
        headerRowIdx = r;
        custCol = ci;
        svcCol = si;
        break;
      }
    }
    if (headerRowIdx === -1) continue;

    for (let r = headerRowIdx + 1; r < aoa.length; r++) {
      const row = aoa[r] || [];
      const custRaw = row[custCol];
      if (custRaw === null || custRaw === undefined || String(custRaw).trim() === "") continue;
      const customer = String(custRaw).trim();
      const service = svcCol !== -1 ? (row[svcCol] as string | null) : null;
      const { value: cap, known } = toGbps(service);
      if (service && !known) unknownServices.add(String(service).trim());

      if (!stats[customer]) stats[customer] = emptyStat();
      stats[customer][typeInfo.key].count += 1;
      stats[customer][typeInfo.key].cap += cap;
      rawRows.push({ customer, service: service ? String(service).trim() : "", type: typeInfo.key });
      totalRows++;
    }
  }

  return {
    stats,
    rawRows,
    unknownServices: Array.from(unknownServices),
    matchedSheets,
    totalRows,
    summary: parseSummarySheet(wb),
  };
}

// ---------------------------------------------------------------------------
// Small helpers
// ---------------------------------------------------------------------------
const fmtNum = (n: number) => (Number.isFinite(n) ? n.toLocaleString(undefined, { maximumFractionDigits: 0 }) : "0");
const fmtCap = (n: number) => (Number.isFinite(n) ? n.toLocaleString(undefined, { maximumFractionDigits: 2 }) : "0");
const fmtPct = (n: number) => (Number.isFinite(n) ? (n * 100).toFixed(1) + "%" : "0%");
const round2 = (n: number) => Math.round(n * 100) / 100;

function sumStat(names: string[], stats: StatsMap, key: SheetKey): StatBucket {
  let count = 0;
  let cap = 0;
  for (const n of names) {
    const s = stats[n];
    if (!s) continue;
    count += s[key].count;
    cap += s[key].cap;
  }
  return { count, cap };
}

export default function App() {
  const [parsed, setParsed] = useState<ParsedWorkbook | null>(null);
  const [assignments, setAssignments] = useState<Assignments>({});
  const [fileName, setFileName] = useState("");
  const [search, setSearch] = useState("");
  const [dragOverCat, setDragOverCat] = useState<string | null>(null);
  const [error, setError] = useState("");
  const fileInputRef = useRef<HTMLInputElement>(null);

  const handleFile = useCallback((file: File) => {
    setError("");
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const data = e.target?.result;
        if (!data) return;
        const wb = XLSX.read(data, { type: "array" });
        const result = parseWorkbook(wb);
        if (result.matchedSheets === 0) {
          setError("No sheet names matched Terminated / Back to Back / Not_Protected. Check the workbook's sheet names.");
          return;
        }
        const initialAssignments: Assignments = {};
        Object.keys(result.stats).forEach((name) => {
          initialAssignments[name] = defaultCategory(name) || UNASSIGNED;
        });
        setParsed(result);
        setAssignments(initialAssignments);
        setFileName(file.name);
      } catch {
        setError("Couldn't read that file. Make sure it's a valid .xlsx workbook.");
      }
    };
    reader.readAsArrayBuffer(file);
  }, []);

  const onDropFile = (e: React.DragEvent<HTMLDivElement>) => {
    e.preventDefault();
    const file = e.dataTransfer.files?.[0];
    if (file) handleFile(file);
  };

  const customers = parsed ? Object.keys(parsed.stats) : [];

  const totalOf = (s: CustomerStat) => DISPLAY_TYPES.reduce((acc, t) => acc + s[t.key].count, 0);

  const grandTotals = useMemo(() => {
    if (!parsed) return null;
    const byType = {} as Record<SheetKey, StatBucket>;
    DISPLAY_TYPES.forEach((t) => {
      byType[t.key] = sumStat(customers, parsed.stats, t.key);
    });
    return byType;
  }, [parsed, customers]);

  // Headline circuit-impact figures, per the workbook's own Summary tab:
  //  1. Pass-through Unprotected  <- Summary "Passing-Through Affected Circuits"
  //  2. Back-to-Back Affected     <- Summary "Back to Back Affected Circuits"
  //  3. Terminated                <- count of circuits in the Terminated tab
  //  4. Affected circuits         <- sum of 1 + 2 + 3
  //  5. Protected service         <- Summary "Passing-Through Protected Circuits"
  //                                  + "Passing-Through ASON Protected Circuits"
  const circuitSummary = useMemo(() => {
    if (!parsed || !grandTotals) return null;
    const s = parsed.summary;
    const passThroughUnprotected = s.passThroughUnprotected ?? 0;
    const backToBackAffected = s.backToBackAffected ?? 0;
    const terminated = grandTotals.term.count;
    const affectedCircuits = passThroughUnprotected + backToBackAffected + terminated;
    const protectedService = (s.passThroughProtected ?? 0) + (s.passThroughAson ?? 0);
    const passThroughProtectedOnly = s.passThroughProtected ?? 0;
    const passThroughAsonOnly = s.passThroughAson ?? 0;

    // Traffic (Gbps) for each headline metric, drawn from that metric's own
    // detail tab: Pass-through Unprotected <- Not_Protected tab, Back-to-Back
    // Affected <- Back to Back tab, Terminated <- Terminated tab.
    const passThroughUnprotectedCap = grandTotals.notp.cap;
    const backToBackAffectedCap = grandTotals.b2b.cap;
    const terminatedCap = grandTotals.term.cap;
    const affectedCircuitsCap = passThroughUnprotectedCap + backToBackAffectedCap + terminatedCap;

    // Back-to-Back + Terminated combined (excluding Pass-through Unprotected)
    const backToBackPlusTerminated = backToBackAffected + terminated;
    const backToBackPlusTerminatedCap = backToBackAffectedCap + terminatedCap;

    // Each metric's traffic as a percentage of the total traffic across all
    // circuits (grandTotalCap), not an average — how much of the network's
    // affected capacity this slice represents.
    const totalCap = grandTotals.term.cap + grandTotals.b2b.cap + grandTotals.notp.cap;
    const pctOfTotal = (cap: number) => (totalCap ? cap / totalCap : 0);

    return {
      passThroughUnprotected,
      backToBackAffected,
      terminated,
      affectedCircuits,
      protectedService,
      passThroughProtectedOnly,
      passThroughAsonOnly,
      passThroughUnprotectedCap,
      backToBackAffectedCap,
      terminatedCap,
      affectedCircuitsCap,
      backToBackPlusTerminated,
      backToBackPlusTerminatedCap,
      passThroughUnprotectedPct: pctOfTotal(passThroughUnprotectedCap),
      backToBackAffectedPct: pctOfTotal(backToBackAffectedCap),
      terminatedPct: pctOfTotal(terminatedCap),
      backToBackPlusTerminatedPct: pctOfTotal(backToBackPlusTerminatedCap),
      affectedCircuitsPct: pctOfTotal(affectedCircuitsCap),
      summaryFound: s.found,
    };
  }, [parsed, grandTotals]);

  const categoryRows: CategoryComputed[] = useMemo(() => {
    if (!parsed) return [];
    return CATEGORIES.map((cat) => {
      const names = customers.filter((n) => assignments[n] === cat.label);
      const byType = {} as Record<SheetKey, StatBucket>;
      DISPLAY_TYPES.forEach((t) => {
        byType[t.key] = sumStat(names, parsed.stats, t.key);
      });
      const totalCount = DISPLAY_TYPES.reduce((acc, t) => acc + byType[t.key].count, 0);
      const totalCap = DISPLAY_TYPES.reduce((acc, t) => acc + byType[t.key].cap, 0);
      return { ...cat, names, byType, totalCount, totalCap };
    });
  }, [parsed, customers, assignments]);

  const grandTotalCount = grandTotals ? DISPLAY_TYPES.reduce((acc, t) => acc + grandTotals[t.key].count, 0) : 0;
  const grandTotalCap = grandTotals ? DISPLAY_TYPES.reduce((acc, t) => acc + grandTotals[t.key].cap, 0) : 0;

  const unassignedNames = useMemo(() => {
    if (!parsed) return [];
    const list = customers.filter((n) => assignments[n] === UNASSIGNED);
    const filtered = search.trim()
      ? list.filter((n) => n.toLowerCase().includes(search.trim().toLowerCase()))
      : list;
    return filtered.sort((a, b) => totalOf(parsed.stats[b]) - totalOf(parsed.stats[a]));
  }, [customers, assignments, search, parsed]);

  const moveCustomer = (name: string, label: string) => {
    setAssignments((prev) => ({ ...prev, [name]: label }));
  };

  const resetAll = () => {
    if (!parsed) return;
    const initial: Assignments = {};
    Object.keys(parsed.stats).forEach((name) => {
      initial[name] = defaultCategory(name) || UNASSIGNED;
    });
    setAssignments(initial);
  };

  const exportWorkbook = () => {
    if (!parsed || !grandTotals) return;
    const nTypes = DISPLAY_TYPES.length; // 5
    const rows: (string | number)[][] = [];

    // Row 1: section headers spanning the circuit columns and capacity columns
    const circuitsSpan = nTypes + 2; // status columns + Total + Percentage
    const capSpan = nTypes + 2;
    rows.push([
      "",
      "Number of Circuits",
      ...Array(circuitsSpan - 1).fill(""),
      "Capacity",
      ...Array(capSpan - 1).fill(""),
    ]);

    // Row 2: column labels
    rows.push([
      "Type",
      "Customer",
      ...DISPLAY_TYPES.map((t) => t.label),
      "Total",
      "Precentage",
      ...DISPLAY_TYPES.map((t) => t.label),
      "Total Capacity",
      "Precentage",
    ]);

    categoryRows.forEach((cat) => {
      const pctCount = grandTotalCount ? cat.totalCount / grandTotalCount : 0;
      const pctCap = grandTotalCap ? cat.totalCap / grandTotalCap : 0;
      rows.push([
        cat.group || "",
        cat.label,
        ...DISPLAY_TYPES.map((t) => cat.byType[t.key].count),
        cat.totalCount,
        pctCount,
        ...DISPLAY_TYPES.map((t) => round2(cat.byType[t.key].cap)),
        round2(cat.totalCap),
        pctCap,
      ]);
    });

    rows.push([
      "",
      "",
      ...Array(nTypes).fill(""),
      grandTotalCount,
      "",
      ...DISPLAY_TYPES.map((t) => round2(grandTotals[t.key].cap)),
      round2(grandTotalCap),
      "",
    ]);

    const ws = XLSX.utils.aoa_to_sheet(rows);
    const totalCols = 2 + circuitsSpan + capSpan;
    ws["!merges"] = [
      { s: { r: 0, c: 1 }, e: { r: 0, c: 1 + circuitsSpan } },
      { s: { r: 0, c: 2 + circuitsSpan }, e: { r: 0, c: totalCols - 1 } },
    ];
    ws["!cols"] = [
      { wch: 8 },
      { wch: 28 },
      ...Array(nTypes).fill({ wch: 13 }),
      { wch: 8 },
      { wch: 10 },
      ...Array(nTypes).fill({ wch: 13 }),
      { wch: 14 },
      { wch: 10 },
    ];
    const pctColCircuits = XLSX.utils.encode_col(2 + nTypes + 1); // after status cols + Total
    const pctColCap = XLSX.utils.encode_col(2 + circuitsSpan + nTypes + 1);
    for (let r = 3; r <= 3 + CATEGORIES.length; r++) {
      [pctColCircuits, pctColCap].forEach((col) => {
        const ref = `${col}${r}`;
        if (ws[ref]) ws[ref].z = "0.00%";
      });
    }
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Sheet1");

    // Second sheet: one row per raw circuit for every still-unassigned
    // customer, under a single "Customer" column — grouped by customer
    // exactly like a plain circuit listing.
    const unassignedRaw = parsed.rawRows
      .filter((r) => (assignments[r.customer] || UNASSIGNED) === UNASSIGNED)
      .map((r) => r.customer)
      .sort((a, b) => a.localeCompare(b));
    const unassignedRows: string[][] = [["Customer"], ...unassignedRaw.map((c) => [c])];
    const wsUnassigned = XLSX.utils.aoa_to_sheet(unassignedRows);
    wsUnassigned["!cols"] = [{ wch: 24 }];
    XLSX.utils.book_append_sheet(wb, wsUnassigned, "Unassigned");

    // Third sheet: the five headline circuit-impact figures pulled from the
    // workbook's own Summary tab (plus our own Terminated count), each with
    // its traffic in Gbps where we have the detail rows to compute it from.
    if (circuitSummary) {
      const summaryRows: (string | number)[][] = [
        ["Metric", "Circuits", "Traffic (Gbps)", "% of total traffic"],
        [
          "Pass-through Unprotected",
          circuitSummary.passThroughUnprotected,
          round2(circuitSummary.passThroughUnprotectedCap),
          circuitSummary.passThroughUnprotectedPct,
        ],
        [
          "Back-to-Back Affected",
          circuitSummary.backToBackAffected,
          round2(circuitSummary.backToBackAffectedCap),
          circuitSummary.backToBackAffectedPct,
        ],
        ["Terminated", circuitSummary.terminated, round2(circuitSummary.terminatedCap), circuitSummary.terminatedPct],
        [
          "Back-to-Back + Terminated",
          circuitSummary.backToBackPlusTerminated,
          round2(circuitSummary.backToBackPlusTerminatedCap),
          circuitSummary.backToBackPlusTerminatedPct,
        ],
        [
          "Affected circuits (sum of above)",
          circuitSummary.affectedCircuits,
          round2(circuitSummary.affectedCircuitsCap),
          circuitSummary.affectedCircuitsPct,
        ],
        ["Protected service", circuitSummary.protectedService, "", ""],
        ["Passing-Through Protected Circuits", circuitSummary.passThroughProtectedOnly, "", ""],
        ["Passing-Through ASON Protected Circuits", circuitSummary.passThroughAsonOnly, "", ""],
      ];
      const wsSummary = XLSX.utils.aoa_to_sheet(summaryRows);
      wsSummary["!cols"] = [{ wch: 30 }, { wch: 12 }, { wch: 14 }, { wch: 16 }];
      for (let r = 2; r <= 6; r++) {
        const ref = `D${r}`;
        if (wsSummary[ref]) wsSummary[ref].z = "0.00%";
      }
      XLSX.utils.book_append_sheet(wb, wsSummary, "Circuit Summary");
    }

    XLSX.writeFile(wb, "impacted-services-summary.xlsx");
  };

  // -------------------------------------------------------------------------
  // Empty state — upload prompt
  // -------------------------------------------------------------------------
  if (!parsed) {
    return (
      <div className="min-h-screen bg-slate-50 flex flex-col">
        <div className="flex-1 flex items-center justify-center p-6">
        <div className="w-full max-w-xl">
          <div className="flex items-center gap-3 mb-8">
            <div className="h-10 w-10 rounded bg-teal-800 flex items-center justify-center">
              <Cable className="h-5 w-5 text-teal-50" />
            </div>
            <div>
              <h1 className="text-xl font-semibold text-slate-900">Impacted services summary</h1>
              <p className="text-sm text-slate-500">Turn a circuit-level report into a customer impact table</p>
            </div>
          </div>

          <div
            onDragOver={(e) => e.preventDefault()}
            onDrop={onDropFile}
            className="border border-dashed border-slate-300 rounded-lg bg-white p-12 text-center hover:border-teal-600 transition-colors"
          >
            <Upload className="h-8 w-8 text-slate-400 mx-auto mb-4" />
            <p className="text-slate-700 font-medium mb-1">Drop the workbook here</p>
            <p className="text-sm text-slate-500 mb-6">
              Needs sheets named like Terminated, Back to Back, and Not_Protected
            </p>
            <button
              onClick={() => fileInputRef.current?.click()}
              className="px-4 py-2 bg-teal-800 text-white text-sm font-medium rounded hover:bg-teal-900 transition-colors"
            >
              Choose file
            </button>
            <input
              ref={fileInputRef}
              type="file"
              accept=".xlsx,.xls"
              className="hidden"
              onChange={(e) => e.target.files?.[0] && handleFile(e.target.files[0])}
            />
          </div>
          {error && (
            <div className="mt-4 flex items-start gap-2 text-sm text-amber-800 bg-amber-50 border border-amber-200 rounded p-3">
              <AlertTriangle className="h-4 w-4 mt-0.5 flex-shrink-0" />
              <span>{error}</span>
            </div>
          )}
        </div>
        </div>
        <Footer />
      </div>
    );
  }

  // -------------------------------------------------------------------------
  // Main dashboard
  // -------------------------------------------------------------------------
  return (
    <div className="min-h-screen bg-slate-50">
      {/* Header */}
      <div className="bg-white border-b border-slate-200">
        <div className="max-w-7xl mx-auto px-6 py-4 flex items-center justify-between">
          <div className="flex items-center gap-3">
            <div className="h-9 w-9 rounded bg-teal-800 flex items-center justify-center flex-shrink-0">
              <Cable className="h-4 w-4 text-teal-50" />
            </div>
            <div>
              <h1 className="text-base font-semibold text-slate-900">Impacted services summary</h1>
              <p className="text-xs text-slate-500">{fileName}</p>
            </div>
          </div>
          <div className="flex items-center gap-2">
            <button
              onClick={resetAll}
              className="flex items-center gap-1.5 px-3 py-2 text-sm text-slate-600 hover:text-slate-900 border border-slate-200 rounded hover:bg-slate-50 transition-colors"
            >
              <RotateCcw className="h-3.5 w-3.5" />
              Reset to default
            </button>
            <button
              onClick={() => fileInputRef.current?.click()}
              className="flex items-center gap-1.5 px-3 py-2 text-sm text-slate-600 hover:text-slate-900 border border-slate-200 rounded hover:bg-slate-50 transition-colors"
            >
              <Upload className="h-3.5 w-3.5" />
              Replace file
            </button>
            <input
              ref={fileInputRef}
              type="file"
              accept=".xlsx,.xls"
              className="hidden"
              onChange={(e) => e.target.files?.[0] && handleFile(e.target.files[0])}
            />
            <button
              onClick={exportWorkbook}
              className="flex items-center gap-1.5 px-3 py-2 text-sm text-white bg-teal-800 hover:bg-teal-900 rounded transition-colors"
            >
              <Download className="h-3.5 w-3.5" />
              Export summary
            </button>
          </div>
        </div>
      </div>

      {/* Circuit impact summary (from the workbook's Summary tab) */}
      <div className="max-w-7xl mx-auto px-6 pt-4">
        <div className="bg-white border border-slate-200 rounded-lg p-4">
          <div className="flex items-center justify-between mb-3">
            <p className="text-sm font-medium text-slate-900">Circuit impact summary</p>
            {circuitSummary && !circuitSummary.summaryFound && (
              <span className="text-xs text-slate-400">No Summary tab found — Pass-through/Back-to-Back totals unavailable</span>
            )}
          </div>
          <div className="grid grid-cols-4 gap-4">
            <SummaryCard
              label="Pass-through Unprotected"
              value={fmtNum(circuitSummary?.passThroughUnprotected ?? 0)}
              sublabel={`${fmtCap(circuitSummary?.passThroughUnprotectedCap ?? 0)} Gbps · ${fmtPct(
                circuitSummary?.passThroughUnprotectedPct ?? 0
              )}`}
            />
            <SummaryCard
              label="Back-to-Back Affected"
              value={fmtNum(circuitSummary?.backToBackAffected ?? 0)}
              sublabel={`${fmtCap(circuitSummary?.backToBackAffectedCap ?? 0)} Gbps · ${fmtPct(
                circuitSummary?.backToBackAffectedPct ?? 0
              )}`}
            />
            <SummaryCard
              label="Terminated"
              value={fmtNum(circuitSummary?.terminated ?? 0)}
              sublabel={`${fmtCap(circuitSummary?.terminatedCap ?? 0)} Gbps · ${fmtPct(circuitSummary?.terminatedPct ?? 0)}`}
            />
            <SummaryCard
              label="Back-to-Back + Terminated"
              value={fmtNum(circuitSummary?.backToBackPlusTerminated ?? 0)}
              sublabel={`${fmtCap(circuitSummary?.backToBackPlusTerminatedCap ?? 0)} Gbps · ${fmtPct(
                circuitSummary?.backToBackPlusTerminatedPct ?? 0
              )}`}
            />
            <SummaryCard
              label="Affected circuits"
              value={fmtNum(circuitSummary?.affectedCircuits ?? 0)}
              sublabel={`${fmtCap(circuitSummary?.affectedCircuitsCap ?? 0)} Gbps · ${fmtPct(
                circuitSummary?.affectedCircuitsPct ?? 0
              )}`}
              accent
            />
            <SummaryCard
              label="Passing-Through Protected Circuits"
              value={fmtNum(circuitSummary?.passThroughProtectedOnly ?? 0)}
            />
            <SummaryCard
              label="Passing-Through ASON Protected Circuits"
              value={fmtNum(circuitSummary?.passThroughAsonOnly ?? 0)}
            />
            <SummaryCard label="Protected service (both, combined)" value={fmtNum(circuitSummary?.protectedService ?? 0)} />
          </div>
          <p className="text-xs text-slate-400 mt-3">
            Percentages show each metric's traffic as a share of total traffic across all circuits ({fmtCap(grandTotalCap)} Gbps) —
            not an average.
          </p>
        </div>
      </div>

      {/* Summary strip */}
      <div className="max-w-7xl mx-auto px-6 py-4 grid grid-cols-4 gap-4">
        <SummaryCard label="Total circuits" value={fmtNum(grandTotalCount)} />
        <SummaryCard label="Total capacity" value={`${fmtCap(grandTotalCap)} Gbps`} />
        <SummaryCard label="Customers found" value={fmtNum(customers.length)} />
        <SummaryCard label="Unassigned" value={fmtNum(unassignedNames.length)} accent={unassignedNames.length > 0} />
      </div>

      {parsed.unknownServices.length > 0 && (
        <div className="max-w-7xl mx-auto px-6 mb-2">
          <div className="flex items-start gap-2 text-sm text-amber-800 bg-amber-50 border border-amber-200 rounded p-3">
            <AlertTriangle className="h-4 w-4 mt-0.5 flex-shrink-0" />
            <span>
              Couldn't recognize the capacity of {parsed.unknownServices.length} service type
              {parsed.unknownServices.length > 1 ? "s" : ""}, counted as 0 Gbps: {parsed.unknownServices.join(", ")}
            </span>
          </div>
        </div>
      )}

      {/* Main content */}
      <div className="max-w-7xl mx-auto px-6 pb-10 grid grid-cols-3 gap-6">
        {/* Category table */}
        <div className="col-span-2 bg-white border border-slate-200 rounded-lg overflow-hidden">
          <div className="grid grid-cols-12 gap-2 px-4 py-2 bg-slate-50 border-b border-slate-200 text-xs font-medium text-slate-500">
            <div className="col-span-4">Customer</div>
            <div className="col-span-2 text-right">Circuits</div>
            <div className="col-span-2 text-right">Capacity</div>
            <div className="col-span-2 text-right">Impact %</div>
            <div className="col-span-2 text-right">Cap %</div>
          </div>
          {categoryRows.map((cat) => (
            <CategoryRow
              key={cat.label}
              cat={cat}
              pctCount={grandTotalCount ? cat.totalCount / grandTotalCount : 0}
              pctCap={grandTotalCap ? cat.totalCap / grandTotalCap : 0}
              stats={parsed.stats}
              isDragOver={dragOverCat === cat.label}
              onDragOver={() => setDragOverCat(cat.label)}
              onDragLeave={() => setDragOverCat((c) => (c === cat.label ? null : c))}
              onDrop={(name) => {
                moveCustomer(name, cat.label);
                setDragOverCat(null);
              }}
            />
          ))}
          <div className="grid grid-cols-12 gap-2 px-4 py-3 bg-slate-50 border-t border-slate-200 text-sm font-semibold text-slate-900">
            <div className="col-span-4">Total</div>
            <div className="col-span-2 text-right font-mono">{fmtNum(grandTotalCount)}</div>
            <div className="col-span-2 text-right font-mono">{fmtCap(grandTotalCap)}</div>
            <div className="col-span-2 text-right font-mono">100%</div>
            <div className="col-span-2 text-right font-mono">100%</div>
          </div>
        </div>

        {/* Unassigned pool — sticky so it stays in view while the page scrolls */}
        <div
          className="bg-white border border-slate-200 rounded-lg overflow-hidden sticky top-4 self-start"
          onDragOver={(e) => e.preventDefault()}
          onDrop={(e) => {
            e.preventDefault();
            const name = e.dataTransfer.getData("text/plain");
            if (name) moveCustomer(name, UNASSIGNED);
          }}
        >
          <div className="px-4 py-3 bg-slate-50 border-b border-slate-200">
            <p className="text-sm font-medium text-slate-900 mb-2">Unassigned customers</p>
            <div className="relative">
              <Search className="h-3.5 w-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2" />
              <input
                value={search}
                onChange={(e) => setSearch(e.target.value)}
                placeholder="Filter"
                className="w-full pl-8 pr-2 py-1.5 text-sm border border-slate-200 rounded focus:outline-none focus:ring-1 focus:ring-teal-700"
              />
            </div>
          </div>
          <div className="p-3 flex flex-wrap gap-2 min-h-24 max-h-96 overflow-y-auto">
            {unassignedNames.length === 0 && (
              <p className="text-sm text-slate-400 py-4 w-full text-center">
                {customers.length === 0 ? "No customers" : "Nothing unassigned"}
              </p>
            )}
            {unassignedNames.map((name) => (
              <CustomerChip key={name} name={name} stats={parsed.stats} />
            ))}
          </div>
        </div>
      </div>
      <Footer />
    </div>
  );
}

function SummaryCard({
  label,
  value,
  sublabel,
  accent,
}: {
  label: string;
  value: string;
  sublabel?: string;
  accent?: boolean;
}) {
  return (
    <div className="bg-white border border-slate-200 rounded-lg px-4 py-3">
      <p className="text-xs text-slate-500 mb-1">{label}</p>
      <p className={`text-lg font-mono font-semibold ${accent ? "text-amber-700" : "text-slate-900"}`}>{value}</p>
      {sublabel && <p className="text-xs font-mono text-slate-400 mt-0.5">{sublabel}</p>}
    </div>
  );
}

function CustomerChip({ name, stats }: { name: string; stats: StatsMap }) {
  const s = stats[name];
  const total = DISPLAY_TYPES.reduce((acc, t) => acc + s[t.key].count, 0);
  const tooltip = DISPLAY_TYPES.filter((t) => s[t.key].count > 0)
    .map((t) => `${t.label} ${s[t.key].count}`)
    .join(", ");
  return (
    <div
      draggable
      onDragStart={(e) => {
        e.dataTransfer.setData("text/plain", name);
        e.dataTransfer.effectAllowed = "move";
      }}
      title={`${name} — ${tooltip || "no circuits"}`}
      className="flex items-center gap-1.5 pl-2 pr-2.5 py-1 bg-slate-50 border border-slate-200 rounded cursor-grab active:cursor-grabbing hover:border-teal-600 hover:bg-teal-50 transition-colors"
    >
      <GripVertical className="h-3 w-3 text-slate-400 flex-shrink-0" />
      <span className="text-xs text-slate-800 whitespace-nowrap">{name}</span>
      <span className="text-xs font-mono text-slate-500">{total}</span>
    </div>
  );
}

function CategoryRow({
  cat,
  pctCount,
  pctCap,
  stats,
  isDragOver,
  onDragOver,
  onDragLeave,
  onDrop,
}: {
  cat: CategoryComputed;
  pctCount: number;
  pctCap: number;
  stats: StatsMap;
  isDragOver: boolean;
  onDragOver: () => void;
  onDragLeave: () => void;
  onDrop: (name: string) => void;
}) {
  return (
    <div
      onDragOver={(e) => {
        e.preventDefault();
        onDragOver();
      }}
      onDragLeave={onDragLeave}
      onDrop={(e) => {
        e.preventDefault();
        const name = e.dataTransfer.getData("text/plain");
        if (name) onDrop(name);
      }}
      className={`border-b border-slate-100 last:border-b-0 transition-colors ${isDragOver ? "bg-teal-50" : ""}`}
    >
      <div className="grid grid-cols-12 gap-2 px-4 py-2.5 items-center">
        <div className="col-span-4 flex items-center gap-2 min-w-0">
          {cat.group && (
            <span className="text-xs font-medium text-teal-700 bg-teal-50 border border-teal-100 rounded px-1.5 py-0.5 flex-shrink-0">
              {cat.group}
            </span>
          )}
          <span className="text-sm text-slate-800 truncate">{cat.label}</span>
        </div>
        <div className="col-span-2 text-right font-mono text-sm text-slate-800">{fmtNum(cat.totalCount)}</div>
        <div className="col-span-2 text-right font-mono text-sm text-slate-800">{fmtCap(cat.totalCap)}</div>
        <div className="col-span-2 text-right font-mono text-sm text-slate-500">{fmtPct(pctCount)}</div>
        <div className="col-span-2 text-right font-mono text-sm text-slate-500">{fmtPct(pctCap)}</div>
      </div>
      <div className={`px-4 pb-2.5 flex flex-wrap gap-1.5 ${cat.names.length === 0 ? "min-h-8" : ""}`}>
        {cat.names.length === 0 ? (
          <span className={`text-xs italic px-2 ${isDragOver ? "text-teal-700" : "text-slate-300"}`}>
            {isDragOver ? "Drop to assign" : "No customers assigned — drag one here"}
          </span>
        ) : (
          cat.names.map((name) => <CustomerChip key={name} name={name} stats={stats} />)
        )}
      </div>
    </div>
  );
}

function Footer() {
  const whatsappLink = (num: string) => `https://wa.me/${num.replace(/^\+/, "")}`;
  return (
    <footer className="border-t border-slate-200 bg-white">
      <div className="max-w-7xl mx-auto px-6 py-4 flex flex-wrap items-center justify-center gap-x-6 gap-y-2 text-xs text-slate-500">
        <span>© All rights reserved — Mohamed Ashraf Abdalhafeez</span>
        <a
          href={whatsappLink("+201111166832")}
          target="_blank"
          rel="noopener noreferrer"
          className="flex items-center gap-1 hover:text-teal-700 transition-colors"
        >
          <Phone className="h-3 w-3" />
          +20 111 116 6832
        </a>
        <a
          href={whatsappLink("+201551096474")}
          target="_blank"
          rel="noopener noreferrer"
          className="flex items-center gap-1 hover:text-teal-700 transition-colors"
        >
          <Phone className="h-3 w-3" />
          +20 155 109 6474
        </a>
        <a
          href="https://www.linkedin.com/in/mohamed-ashraf-497a13170"
          target="_blank"
          rel="noopener noreferrer"
          className="flex items-center gap-1 hover:text-teal-700 transition-colors"
        >
          <Linkedin className="h-3 w-3" />
          LinkedIn
        </a>
      </div>
    </footer>
  );
}
