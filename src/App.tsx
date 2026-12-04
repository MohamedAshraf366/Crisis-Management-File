import React, { useState, useMemo, useCallback, useRef, useEffect } from "react";
import * as XLSX from "xlsx";
import {
  Upload,
  Download,
  RotateCcw,
  Search,
  GripVertical,
  AlertTriangle,
  Cable,
  Copy,
  Check,
  Trash2,
  FileSpreadsheet,
  Presentation,
} from "lucide-react";
import {
  generatePresentation,
  type PptxCategoryRow,
  type PptxEquipmentItem,
} from "./lib/pptx";

// ---------------------------------------------------------------------------
// Types
// ---------------------------------------------------------------------------
type SheetKey = "term" | "b2b" | "notp";
type StatBucket = { count: number; cap: number };
type CustomerStat = Record<SheetKey, StatBucket>;
type StatsMap = Record<string, CustomerStat>;
type RawRow = { customer: string; service: string; type: SheetKey };

interface SummaryMetrics {
  passThroughUnprotected: number | null;
  backToBackAffected: number | null;
  passThroughProtected: number | null;
  passThroughAson: number | null;
  found: boolean;
}

interface ParsedWorkbook {
  stats: StatsMap;
  rawRows: RawRow[];
  unknownServices: string[];
  matchedSheets: number;
  totalRows: number;
  summary: SummaryMetrics;
  protectedRows: number;
  asonRows: number;
  exchange: string;
  governorate: string;
}

interface ShelfRow {
  ne: string;
  vendor: string;
  neType: string;
  status: string;
  hall: string;
  exchange: string;
  governorate: string;
}

interface ShelvesData {
  rows: ShelfRow[];
  fileName: string;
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

const DISPLAY_TYPES: { key: SheetKey; label: string }[] = [
  { key: "term", label: "Terminated" },
  { key: "b2b", label: "Back to Back" },
  { key: "notp", label: "Not_Protected" },
];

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

function countSheetRows(wb: XLSX.WorkBook, test: RegExp): number {
  const sheetName = wb.SheetNames.find((n) => test.test(n));
  if (!sheetName) return 0;
  const ws = wb.Sheets[sheetName];
  const aoa = XLSX.utils.sheet_to_json<unknown[]>(ws, { header: 1, defval: null, raw: false });
  let headerRowIdx = -1;
  let custCol = -1;
  for (let r = 0; r < Math.min(aoa.length, 20); r++) {
    const row = aoa[r] || [];
    const ci = row.findIndex((v) => typeof v === "string" && v.trim().toLowerCase().includes("customer"));
    if (ci !== -1) {
      headerRowIdx = r;
      custCol = ci;
      break;
    }
  }
  if (headerRowIdx === -1) return 0;
  let n = 0;
  for (let r = headerRowIdx + 1; r < aoa.length; r++) {
    const row = aoa[r] || [];
    const v = row[custCol];
    if (v !== null && v !== undefined && String(v).trim() !== "") n++;
  }
  return n;
}

function parseWorkbook(wb: XLSX.WorkBook): ParsedWorkbook {
  const stats: StatsMap = {};
  const rawRows: RawRow[] = [];
  const unknownServices = new Set<string>();
  let matchedSheets = 0;
  let totalRows = 0;
  let exchange = "";
  let governorate = "";

  for (const sheetName of wb.SheetNames) {
    const typeInfo = SHEET_TYPES.find((t) => t.test.test(sheetName));
    if (!typeInfo) continue;
    matchedSheets++;
    const ws = wb.Sheets[sheetName];
    const aoa = XLSX.utils.sheet_to_json<unknown[]>(ws, { header: 1, defval: null, raw: false });

    let headerRowIdx = -1;
    let custCol = -1;
    let svcCol = -1;
    let govCol = -1;
    let exchCol = -1;
    for (let r = 0; r < Math.min(aoa.length, 20); r++) {
      const row = aoa[r] || [];
      const ci = row.findIndex((v) => typeof v === "string" && v.trim().toLowerCase().includes("customer"));
      const si = row.findIndex((v) => typeof v === "string" && /service/i.test(v.trim()));
      const gi = row.findIndex((v) => typeof v === "string" && /governorate/i.test(v.trim()));
      const ei = row.findIndex((v) => typeof v === "string" && v.trim().toLowerCase() === "exchange");
      if (ci !== -1 && si !== -1) {
        headerRowIdx = r;
        custCol = ci;
        svcCol = si;
        govCol = gi;
        exchCol = ei;
        break;
      }
    }
    if (headerRowIdx === -1) continue;

    for (let r = headerRowIdx + 1; r < aoa.length; r++) {
      const row = aoa[r] || [];
      const custRaw = row[custCol];
      if (custRaw === null || custRaw === undefined || String(custRaw).trim() === "") continue;
      const customer = String(custRaw).trim();
      if (!exchange && exchCol !== -1 && row[exchCol]) exchange = String(row[exchCol]).trim();
      if (!governorate && govCol !== -1 && row[govCol]) governorate = String(row[govCol]).trim();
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

  if (!exchange) {
    // Fallback: "Circuits Affected by exchange<name>" on the Summary sheet.
    const sheetName = wb.SheetNames.find((n) => /summary/i.test(n));
    if (sheetName) {
      const ws = wb.Sheets[sheetName];
      const aoa = XLSX.utils.sheet_to_json<unknown[]>(ws, { header: 1, defval: null, raw: false });
      for (const row of aoa) {
        for (const cell of row || []) {
          if (typeof cell === "string") {
            const m = cell.match(/exchange\s*(.+)$/i);
            if (m) exchange = m[1].trim();
          }
        }
      }
    }
  }

  return {
    stats,
    rawRows,
    unknownServices: Array.from(unknownServices),
    matchedSheets,
    totalRows,
    summary: parseSummarySheet(wb),
    protectedRows: countSheetRows(wb, /protect/i),
    asonRows: countSheetRows(wb, /ason/i),
    exchange,
    governorate,
  };
}

// ---------------------------------------------------------------------------
// Shelves Report parsing — one sheet "page": NE, Vendor, NE-Type,
// NE-Status, Hall, Floor, Exchange ID, Exchange, Governorate, Shelf.
// Station is matched by Exchange + Governorate (names repeat).
// ---------------------------------------------------------------------------
function parseShelves(wb: XLSX.WorkBook, fileName: string): ShelvesData {
  const sheetName = wb.SheetNames.find((n) => n.toLowerCase() === "page") ?? wb.SheetNames[0];
  const ws = wb.Sheets[sheetName];
  const aoa = XLSX.utils.sheet_to_json<unknown[]>(ws, { header: 1, defval: null, raw: false });
  const rows: ShelfRow[] = [];
  if (aoa.length === 0) return { rows, fileName };
  const header = (aoa[0] || []).map((v) => String(v ?? "").trim().toLowerCase());
  const col = (name: string) => header.findIndex((h) => h === name);
  const iNe = col("ne");
  const iVendor = col("vendor");
  const iType = col("ne-type");
  const iStatus = col("ne-status");
  const iHall = col("hall");
  const iExch = col("exchange");
  const iGov = col("governorate");
  for (let r = 1; r < aoa.length; r++) {
    const row = aoa[r] || [];
    const ne = iNe !== -1 ? String(row[iNe] ?? "").trim() : "";
    if (!ne) continue;
    rows.push({
      ne,
      vendor: iVendor !== -1 ? String(row[iVendor] ?? "").trim() : "",
      neType: iType !== -1 ? String(row[iType] ?? "").trim() : "",
      status: iStatus !== -1 ? String(row[iStatus] ?? "").trim() : "",
      hall: iHall !== -1 ? String(row[iHall] ?? "").trim() : "",
      exchange: iExch !== -1 ? String(row[iExch] ?? "").trim() : "",
      governorate: iGov !== -1 ? String(row[iGov] ?? "").trim() : "",
    });
  }
  return { rows, fileName };
}

// ---------------------------------------------------------------------------
// Small helpers
// ---------------------------------------------------------------------------
const fmtNum = (n: number) => (Number.isFinite(n) ? n.toLocaleString(undefined, { maximumFractionDigits: 0 }) : "0");
const fmtCap = (n: number) => (Number.isFinite(n) ? n.toLocaleString(undefined, { maximumFractionDigits: 2 }) : "0");
const fmtPct = (n: number) => (Number.isFinite(n) ? (n * 100).toFixed(1) + "%" : "0%");
const round2 = (n: number) => Math.round(n * 100) / 100;

/** Restoration days: default 2, +1 per extra 40 affected services. */
function restorationDays(affected: number): number {
  if (affected <= 40) return 2;
  return 2 + Math.ceil((affected - 40) / 40);
}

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

const LS_SHELVES = "cmf-shelves";
const LS_TEMPLATE = "cmf-template";

function bufToBase64(buf: ArrayBuffer): string {
  const bytes = new Uint8Array(buf);
  let bin = "";
  const chunk = 0x8000;
  for (let i = 0; i < bytes.length; i += chunk) {
    bin += String.fromCharCode.apply(null, Array.from(bytes.subarray(i, i + chunk)));
  }
  return btoa(bin);
}

function base64ToBuf(b64: string): ArrayBuffer {
  const bin = atob(b64);
  const bytes = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
  return bytes.buffer;
}

export default function App() {
  const [parsed, setParsed] = useState<ParsedWorkbook | null>(null);
  const [assignments, setAssignments] = useState<Assignments>({});
  const [fileName, setFileName] = useState("");
  const [search, setSearch] = useState("");
  const [dragOverCat, setDragOverCat] = useState<string | null>(null);
  const [error, setError] = useState("");
  const [shelves, setShelves] = useState<ShelvesData | null>(null);
  const [templateName, setTemplateName] = useState("");
  const [templateBuf, setTemplateBuf] = useState<ArrayBuffer | null>(null);
  const [ringsInput, setRingsInput] = useState("");
  const [templateStationName, setTemplateStationName] = useState("الغنيمية");
  const [exporting, setExporting] = useState(false);
  const [exportMsg, setExportMsg] = useState("");
  const [copied, setCopied] = useState(false);
  const fileInputRef = useRef<HTMLInputElement>(null);
  const shelvesInputRef = useRef<HTMLInputElement>(null);
  const templateInputRef = useRef<HTMLInputElement>(null);

  // Restore the once-uploaded files (Shelves Report + template) from the browser.
  useEffect(() => {
    try {
      const s = localStorage.getItem(LS_SHELVES);
      if (s) {
        const saved = JSON.parse(s) as { name: string; data: string };
        const buf = base64ToBuf(saved.data);
        setShelves(parseShelves(XLSX.read(buf, { type: "array" }), saved.name));
      }
    } catch {
      /* saved shelves unreadable — user can re-upload */
    }
    try {
      const t = localStorage.getItem(LS_TEMPLATE);
      if (t) {
        const saved = JSON.parse(t) as { name: string; data: string };
        setTemplateBuf(base64ToBuf(saved.data));
        setTemplateName(saved.name);
      }
    } catch {
      /* saved template unreadable — user can re-upload */
    }
  }, []);

  const handleImpactedFile = useCallback((file: File) => {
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

  const handleShelvesFile = useCallback((file: File) => {
    setError("");
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const data = e.target?.result as ArrayBuffer | undefined;
        if (!data) return;
        const wb = XLSX.read(data, { type: "array" });
        setShelves(parseShelves(wb, file.name));
        localStorage.setItem(LS_SHELVES, JSON.stringify({ name: file.name, data: bufToBase64(data) }));
      } catch {
        setError("Couldn't read the Shelves Report. Make sure it's a valid .xlsx workbook.");
      }
    };
    reader.readAsArrayBuffer(file);
  }, []);

  const handleTemplateFile = useCallback((file: File) => {
    setError("");
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const data = e.target?.result as ArrayBuffer | undefined;
        if (!data) return;
        setTemplateBuf(data);
        setTemplateName(file.name);
        localStorage.setItem(LS_TEMPLATE, JSON.stringify({ name: file.name, data: bufToBase64(data) }));
      } catch {
        setError("Couldn't read the PowerPoint template. Make sure it's a valid .pptx file.");
      }
    };
    reader.readAsArrayBuffer(file);
  }, []);

  const clearShelves = () => {
    setShelves(null);
    localStorage.removeItem(LS_SHELVES);
  };

  const clearTemplate = () => {
    setTemplateBuf(null);
    setTemplateName("");
    localStorage.removeItem(LS_TEMPLATE);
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

  // Headline circuit-impact figures. Pass-through / Back-to-Back counts come
  // from the workbook's own Summary tab; Terminated is counted from its tab.
  const circuitSummary = useMemo(() => {
    if (!parsed || !grandTotals) return null;
    const s = parsed.summary;
    const passThroughUnprotected = s.passThroughUnprotected ?? grandTotals.notp.count;
    const backToBackAffected = s.backToBackAffected ?? grandTotals.b2b.count;
    const terminated = grandTotals.term.count;
    const affectedCircuits = passThroughUnprotected + backToBackAffected + terminated;
    const protectedService = (s.passThroughProtected ?? parsed.protectedRows) + (s.passThroughAson ?? parsed.asonRows);
    const passThroughProtectedOnly = s.passThroughProtected ?? parsed.protectedRows;
    const passThroughAsonOnly = s.passThroughAson ?? parsed.asonRows;
    const passThroughUnprotectedCap = grandTotals.notp.cap;
    const backToBackAffectedCap = grandTotals.b2b.cap;
    const terminatedCap = grandTotals.term.cap;
    const affectedCircuitsCap = passThroughUnprotectedCap + backToBackAffectedCap + terminatedCap;
    const backToBackPlusTerminated = backToBackAffected + terminated;
    const backToBackPlusTerminatedCap = backToBackAffectedCap + terminatedCap;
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

  // Shelves for this station only (Exchange + Governorate — names repeat).
  const stationShelves = useMemo(() => {
    if (!shelves || !parsed) return [];
    return shelves.rows.filter(
      (r) => r.exchange === parsed.exchange && r.governorate === parsed.governorate,
    );
  }, [shelves, parsed]);

  const shelvesStats = useMemo(() => {
    // Hall names vary by ة/ه and ى/ي spelling in the report — normalise
    // before de-duplicating, or one hall counts as two.
    const normHall = (h: string) =>
      h.trim().replace(/ة/g, "ه").replace(/ى/g, "ي").replace(/\s+/g, " ");
    const halls = new Set(stationShelves.map((r) => normHall(r.hall)).filter(Boolean));
    const equipmentMap = new Map<string, PptxEquipmentItem>();
    for (const r of stationShelves) {
      const vendor = r.vendor.toUpperCase();
      const v: PptxEquipmentItem["vendor"] =
        vendor === "HUAWEI" ? "Huawei" : vendor === "ZTE" ? "ZTE" : "Nokia";
      const key = `${v}|${r.neType}`;
      const existing = equipmentMap.get(key);
      if (existing) existing.count += 1;
      else equipmentMap.set(key, { vendor: v, shelfType: r.neType, count: 1 });
    }
    return {
      halls: halls.size,
      devices: stationShelves.length,
      equipment: Array.from(equipmentMap.values()),
    };
  }, [stationShelves]);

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

  const days = circuitSummary ? restorationDays(circuitSummary.affectedCircuits) : 2;
  const stationName = parsed?.exchange || "";
  const exportFileName = stationName ? `${stationName}.pptx` : "Crisis-Management.pptx";
  const canExportPptx = Boolean(parsed && templateBuf && circuitSummary);

  const exportPowerPoint = async () => {
    if (!parsed || !templateBuf || !circuitSummary || !grandTotals) return;
    setExporting(true);
    setExportMsg("");
    try {
      const categories: PptxCategoryRow[] = categoryRows.map((cat) => ({
        group: cat.group ?? "",
        label: cat.label,
        count: cat.totalCount,
        cap: round2(cat.totalCap),
        pctCount: grandTotalCount ? cat.totalCount / grandTotalCount : 0,
        pctCap: grandTotalCap ? cat.totalCap / grandTotalCap : 0,
      }));
      const bytes = await generatePresentation(templateBuf, {
        stationName,
        templateStationName: templateStationName || stationName,
        halls: shelvesStats.halls,
        rings: ringsInput.trim(),
        devices: shelvesStats.devices,
        protectedCount: circuitSummary.protectedService,
        affectedCount: circuitSummary.affectedCircuits,
        passThroughUnprotected: circuitSummary.passThroughUnprotected,
        backToBackAffected: circuitSummary.backToBackAffected,
        terminated: circuitSummary.terminated,
        terminatedCap: round2(circuitSummary.terminatedCap),
        backToBackCap: round2(circuitSummary.backToBackAffectedCap),
        affectedCircuits: circuitSummary.affectedCircuits,
        affectedCap: round2(circuitSummary.affectedCircuitsCap),
        asonProtected: circuitSummary.passThroughAsonOnly,
        protectedService: circuitSummary.protectedService,
        categories,
        equipment: shelvesStats.equipment,
        restorationDays: days,
      });
      const blob = new Blob([bytes as unknown as BlobPart], {
        type: "application/vnd.openxmlformats-officedocument.presentationml.presentation",
      });
      const url = URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url;
      a.download = exportFileName;
      a.click();
      URL.revokeObjectURL(url);
      setExportMsg(`Exported ${exportFileName}`);
    } catch (err) {
      console.error(err);
      setExportMsg("Couldn't generate the PowerPoint. Check that the template is the crisis-management .pptx file.");
    } finally {
      setExporting(false);
    }
  };

  const exportWorkbook = () => {
    if (!parsed || !grandTotals) return;
    const nTypes = DISPLAY_TYPES.length;
    const rows: (string | number)[][] = [];
    const circuitsSpan = nTypes + 2;
    const capSpan = nTypes + 2;
    rows.push([
      "",
      "Number of Circuits",
      ...Array(circuitsSpan - 1).fill(""),
      "Capacity",
      ...Array(capSpan - 1).fill(""),
    ]);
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
    const pctColCircuits = XLSX.utils.encode_col(2 + nTypes + 1);
    const pctColCap = XLSX.utils.encode_col(2 + circuitsSpan + nTypes + 1);
    for (let r = 3; r <= 3 + CATEGORIES.length; r++) {
      [pctColCircuits, pctColCap].forEach((col) => {
        const ref = `${col}${r}`;
        if (ws[ref]) ws[ref].z = "0.00%";
      });
    }
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Sheet1");
    const unassignedRaw = parsed.rawRows
      .filter((r) => (assignments[r.customer] || UNASSIGNED) === UNASSIGNED)
      .map((r) => r.customer)
      .sort((a, b) => a.localeCompare(b));
    const unassignedRows: string[][] = [["Customer"], ...unassignedRaw.map((c) => [c])];
    const wsUnassigned = XLSX.utils.aoa_to_sheet(unassignedRows);
    wsUnassigned["!cols"] = [{ wch: 24 }];
    XLSX.utils.book_append_sheet(wb, wsUnassigned, "Unassigned");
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

  const copyTable = async () => {
    if (!parsed) return;
    const lines: string[] = [
      ["Group", "Customer", "Circuits", "Capacity (Gbps)", "Impact % - Count", "Impact % - Capacity"].join("\t"),
    ];
    categoryRows.forEach((cat) => {
      const pctCount = grandTotalCount ? cat.totalCount / grandTotalCount : 0;
      const pctCap = grandTotalCap ? cat.totalCap / grandTotalCap : 0;
      lines.push(
        [cat.group || "", cat.label, String(cat.totalCount), fmtCap(cat.totalCap), fmtPct(pctCount), fmtPct(pctCap)].join("\t"),
      );
    });
    lines.push(["", "Total", String(grandTotalCount), fmtCap(grandTotalCap), "100%", "100%"].join("\t"));
    const text = lines.join("\n");
    try {
      await navigator.clipboard.writeText(text);
      setCopied(true);
      setTimeout(() => setCopied(false), 2000);
    } catch {
      const ta = document.createElement("textarea");
      ta.value = text;
      document.body.appendChild(ta);
      ta.select();
      document.execCommand("copy");
      document.body.removeChild(ta);
      setCopied(true);
      setTimeout(() => setCopied(false), 2000);
    }
  };

  const onDropFile = (e: React.DragEvent<HTMLDivElement>) => {
    e.preventDefault();
    const file = e.dataTransfer.files?.[0];
    if (file) handleImpactedFile(file);
  };

  // -------------------------------------------------------------------------
  // Empty state — upload prompt
  // -------------------------------------------------------------------------
  if (!parsed) {
    return (
      <div className="min-h-screen bg-cream flex flex-col">
        <div className="flex-1 flex items-center justify-center p-6">
          <div className="w-full max-w-3xl">
            <div className="flex items-center gap-4 mb-8">
              <div className="h-12 w-12 rounded-xl bg-burnt shadow-tile flex items-center justify-center">
                <Cable className="h-6 w-6 text-cream" />
              </div>
              <div>
                <h1 className="text-2xl font-bold text-slate-900">Crisis Management File</h1>
                <p className="text-sm text-slate-500">Turn Shelves + Impacted Services workbooks into the crisis PowerPoint</p>
              </div>
            </div>
            <div className="h-1 w-full rounded-full bg-gradient-to-r from-burnt via-sand to-skyblue mb-8" />

            <div className="space-y-4">
              <UploadCard
                title="Shelves Report"
                code="TETX077 - Shelves Report"
                hint="Uploaded once — saved in this browser. Replace or delete it any time."
                fileName={shelves?.fileName ?? ""}
                onPick={() => shelvesInputRef.current?.click()}
                onClear={shelves ? clearShelves : undefined}
              />
              <input
                ref={shelvesInputRef}
                type="file"
                accept=".xlsx,.xls"
                className="hidden"
                onChange={(e) => e.target.files?.[0] && handleShelvesFile(e.target.files[0])}
              />
              <UploadCard
                title="PowerPoint template"
                code="Crisis Management template (.pptx)"
                hint="Uploaded once — saved in this browser. The export fills this exact file."
                fileName={templateName}
                onPick={() => templateInputRef.current?.click()}
                onClear={templateName ? clearTemplate : undefined}
              />
              <input
                ref={templateInputRef}
                type="file"
                accept=".pptx"
                className="hidden"
                onChange={(e) => e.target.files?.[0] && handleTemplateFile(e.target.files[0])}
              />
              <div
                onDragOver={(e) => e.preventDefault()}
                onDrop={onDropFile}
                className="border border-dashed border-sand rounded-xl bg-white p-8 text-center shadow-card hover:border-burnt transition-colors"
              >
                <Upload className="h-8 w-8 text-slate-400 mx-auto mb-4" />
                <p className="text-slate-700 font-medium mb-1">Drop the Impacted Services workbook here</p>
                <p className="text-sm text-slate-500 mb-1">TETX100 - Impacted Services (with Details)</p>
                <p className="text-sm text-slate-500 mb-6">
                  Needs sheets named like Terminated, Back to Back, and Not_Protected
                </p>
                <button
                  onClick={() => fileInputRef.current?.click()}
                  className="px-4 py-2 bg-burnt text-white text-sm font-medium rounded hover:opacity-90 transition-opacity"
                >
                  Choose file
                </button>
                <input
                  ref={fileInputRef}
                  type="file"
                  accept=".xlsx,.xls"
                  className="hidden"
                  onChange={(e) => e.target.files?.[0] && handleImpactedFile(e.target.files[0])}
                />
              </div>
            </div>
            {error && (
              <div className="mt-4 flex items-start gap-2 text-sm text-amber-800 bg-amber-50 border border-amber-200 rounded p-3">
                <AlertTriangle className="h-4 w-4 mt-0.5 flex-shrink-0" />
                <span>{error}</span>
              </div>
            )}
          </div>
        </div>
      </div>
    );
  }

  // -------------------------------------------------------------------------
  // Main dashboard
  // -------------------------------------------------------------------------
  return (
    <div className="min-h-screen bg-cream">
      <div className="bg-white border-b border-sand shadow-tile">
        <div className="max-w-7xl mx-auto px-6 py-5 flex flex-wrap items-center justify-between gap-3">
          <div className="flex items-center gap-3">
            <div className="h-11 w-11 rounded-xl bg-burnt shadow-tile flex items-center justify-center flex-shrink-0">
              <Cable className="h-5 w-5 text-cream" />
            </div>
            <div>
              <h1 className="text-xl font-bold text-slate-900">Crisis Management File</h1>
              <p className="text-xs text-slate-500">{fileName}</p>
            </div>
          </div>
          <div className="flex items-center gap-2">
            <button
              onClick={resetAll}
              className="flex items-center gap-1.5 px-3 py-2 text-sm text-slate-600 hover:text-slate-900 border border-sand rounded hover:bg-cream transition-colors"
            >
              <RotateCcw className="h-3.5 w-3.5" />
              Reset to default
            </button>
            <button
              onClick={() => fileInputRef.current?.click()}
              className="flex items-center gap-1.5 px-3 py-2 text-sm text-slate-600 hover:text-slate-900 border border-sand rounded hover:bg-cream transition-colors"
            >
              <Upload className="h-3.5 w-3.5" />
              Replace file
            </button>
            <input
              ref={fileInputRef}
              type="file"
              accept=".xlsx,.xls"
              className="hidden"
              onChange={(e) => e.target.files?.[0] && handleImpactedFile(e.target.files[0])}
            />
            <button
              onClick={exportWorkbook}
              className="flex items-center gap-1.5 px-3 py-2 text-sm text-white bg-burnt hover:opacity-90 rounded-lg shadow-tile transition-opacity"
            >
              <Download className="h-3.5 w-3.5" />
              Export summary
            </button>
          </div>
        </div>
      </div>

      {/* Station name + export — at the top */}
      <div className="max-w-7xl mx-auto px-6 pt-5">
        <div className="bg-white border border-sand rounded-xl p-5 shadow-card">
          <div className="flex flex-wrap items-center justify-between gap-2 mb-1">
            <p className="text-base font-semibold text-slate-900">
              اسم المحطة داخل القالب (يُستبدل بالاسم الجديد)
            </p>
            <span className="text-xs font-mono font-semibold text-burnt bg-cream border border-sand rounded-full px-3 py-1">
              {exportFileName}
            </span>
          </div>
          <p className="text-xs text-slate-500 mb-3">
            Station: <span className="font-semibold text-slate-800">{stationName || "—"}</span>
            {parsed.governorate ? ` — ${parsed.governorate}` : ""} · the template station name below is
            replaced everywhere in the PowerPoint, including the SmartArt diagrams.
          </p>
          <div className="flex flex-wrap items-end gap-3">
            <label className="text-xs text-slate-500">
              <span className="block mb-1">Template station name</span>
              <input
                value={templateStationName}
                onChange={(e) => setTemplateStationName(e.target.value)}
                className="px-2 py-1.5 text-sm border border-sand rounded focus:outline-none focus:ring-1 focus:ring-burnt"
              />
            </label>
            <label className="text-xs text-slate-500">
              <span className="block mb-1">عدد الحلقات (manual — leave empty to keep it blank on slide 3)</span>
              <input
                value={ringsInput}
                onChange={(e) => setRingsInput(e.target.value.replace(/[^0-9]/g, ""))}
                placeholder="—"
                className="w-24 px-2 py-1.5 text-sm border border-sand rounded focus:outline-none focus:ring-1 focus:ring-burnt"
              />
            </label>
            <button
              onClick={exportPowerPoint}
              disabled={!canExportPptx || exporting}
              className="flex items-center gap-1.5 px-4 py-2 text-sm text-white bg-burnt hover:opacity-90 rounded transition-opacity disabled:opacity-40 disabled:cursor-not-allowed"
            >
              <Presentation className="h-3.5 w-3.5" />
              {exporting ? "Exporting…" : `تصدير ${exportFileName}`}
            </button>
            {!templateBuf && (
              <span className="text-xs text-amber-700">Upload the PowerPoint template first to enable export.</span>
            )}
          </div>
          {exportMsg && <p className="text-xs text-slate-500 mt-2">{exportMsg}</p>}
          <p className="text-xs text-slate-400 mt-2">
            Restoration time: {days} days (default 2 days, +1 day per extra 40 affected services).
            Shelves for this station: {shelvesStats.devices} shelves, {shelvesStats.halls} hall
            {shelves ? "" : " — upload the Shelves Report (TETX077) to fill halls and devices"}.
          </p>
        </div>
      </div>

      {/* Slide-3 statistics — halls, rings, devices, protected, affected */}
      <div className="max-w-7xl mx-auto px-6 pt-4 grid grid-cols-2 sm:grid-cols-5 gap-4">
        <StatTile label="صالات التراسل" value={fmtNum(shelvesStats.halls)} />
        <StatTile label="عدد الحلقات" value={ringsInput.trim() || "—"} />
        <StatTile label="عدد الأجهزة" value={fmtNum(shelvesStats.devices)} />
        <StatTile label="الخدمات المؤمنة" value={fmtNum(circuitSummary?.protectedService ?? 0)} accent="sky" />
        <StatTile label="الخدمات المتأثرة" value={fmtNum(circuitSummary?.affectedCircuits ?? 0)} accent="burnt" />
      </div>

      {parsed.unknownServices.length > 0 && (
        <div className="max-w-7xl mx-auto px-6 mt-4">
          <div className="flex items-start gap-2 text-sm text-amber-800 bg-amber-50 border border-amber-200 rounded p-3">
            <AlertTriangle className="h-4 w-4 mt-0.5 flex-shrink-0" />
            <span>
              Couldn&apos;t recognize the capacity of {parsed.unknownServices.length} service type
              {parsed.unknownServices.length > 1 ? "s" : ""}, counted as 0 Gbps: {parsed.unknownServices.join(", ")}
            </span>
          </div>
        </div>
      )}

      {unassignedNames.length > 0 && (
        <div className="max-w-7xl mx-auto px-6 mt-4">
          <div className="flex items-start gap-2 text-sm text-amber-800 bg-amber-50 border border-amber-200 rounded-xl p-3 shadow-tile">
            <AlertTriangle className="h-4 w-4 mt-0.5 flex-shrink-0" />
            <span>
              {unassignedNames.length} customer{unassignedNames.length > 1 ? "s" : ""} could not be
              auto-classified — {unassignedNames.length > 1 ? "they are" : "it is"} in the Unassigned
              list on the right. Drag {unassignedNames.length > 1 ? "them" : "it"} into the correct
              category before exporting.
            </span>
          </div>
        </div>
      )}

      {/* Main content: per-customer table + unassigned pool */}
      <div className="max-w-7xl mx-auto px-6 py-4 grid grid-cols-3 gap-6">
        <div className="col-span-2">
          <div className="flex items-center justify-between mb-2">
            <p className="text-base font-semibold text-slate-900">Impacted services by customer</p>
            <button
              onClick={copyTable}
              className="flex items-center gap-1.5 px-3 py-1.5 text-sm text-slate-600 hover:text-slate-900 border border-sand rounded-lg bg-white shadow-tile hover:bg-cream transition-colors"
            >
              {copied ? <Check className="h-3.5 w-3.5 text-burnt" /> : <Copy className="h-3.5 w-3.5" />}
              {copied ? "Copied!" : "Copy table"}
            </button>
          </div>
          <div className="bg-white border border-sand rounded-xl overflow-hidden shadow-card">
            <div className="grid grid-cols-12 gap-2 px-4 py-2.5 bg-skyblue/40 border-b border-sand text-xs font-medium text-slate-600">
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
            <div className="grid grid-cols-12 gap-2 px-4 py-3 bg-skyblue/40 border-t border-sand text-sm font-semibold text-slate-900">
              <div className="col-span-4">Total</div>
              <div className="col-span-2 text-right font-mono">{fmtNum(grandTotalCount)}</div>
              <div className="col-span-2 text-right font-mono">{fmtCap(grandTotalCap)}</div>
              <div className="col-span-2 text-right font-mono">100%</div>
              <div className="col-span-2 text-right font-mono">100%</div>
            </div>
          </div>
        </div>

        {/* Unassigned pool — sticky so it stays in view while the page scrolls */}
        <div
          className="bg-white border border-sand rounded-xl overflow-hidden shadow-card sticky top-4 self-start"
          onDragOver={(e) => e.preventDefault()}
          onDrop={(e) => {
            e.preventDefault();
            const name = e.dataTransfer.getData("text/plain");
            if (name) moveCustomer(name, UNASSIGNED);
          }}
        >
          <div className="px-4 py-3 bg-skyblue/40 border-b border-sand">
            <p className="text-sm font-medium text-slate-900 mb-2">Unassigned customers</p>
            <div className="relative">
              <Search className="h-3.5 w-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2" />
              <input
                value={search}
                onChange={(e) => setSearch(e.target.value)}
                placeholder="Filter"
                className="w-full pl-8 pr-2 py-1.5 text-sm border border-sand rounded focus:outline-none focus:ring-1 focus:ring-burnt"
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

      {/* Circuit impact summary — at the very end, after the table */}
      {circuitSummary && (
        <div className="max-w-7xl mx-auto px-6 pb-10">
          <div className="bg-white border border-sand rounded-xl p-5 shadow-card">
            <div className="flex items-center justify-between mb-3">
              <p className="text-base font-semibold text-slate-900">Circuit impact summary</p>
              {!circuitSummary.summaryFound && (
                <span className="text-xs text-slate-400">No Summary tab found — Pass-through/Back-to-Back totals unavailable</span>
              )}
            </div>
            <div className="grid grid-cols-4 gap-4">
              <SummaryCard
                label="Pass-through Unprotected"
                value={fmtNum(circuitSummary.passThroughUnprotected)}
                sublabel={`${fmtCap(circuitSummary.passThroughUnprotectedCap)} Gbps · ${fmtPct(circuitSummary.passThroughUnprotectedPct)}`}
              />
              <SummaryCard
                label="Back-to-Back Affected"
                value={fmtNum(circuitSummary.backToBackAffected)}
                sublabel={`${fmtCap(circuitSummary.backToBackAffectedCap)} Gbps · ${fmtPct(circuitSummary.backToBackAffectedPct)}`}
              />
              <SummaryCard
                label="Terminated"
                value={fmtNum(circuitSummary.terminated)}
                sublabel={`${fmtCap(circuitSummary.terminatedCap)} Gbps · ${fmtPct(circuitSummary.terminatedPct)}`}
              />
              <SummaryCard
                label="Back-to-Back + Terminated"
                value={fmtNum(circuitSummary.backToBackPlusTerminated)}
                sublabel={`${fmtCap(circuitSummary.backToBackPlusTerminatedCap)} Gbps · ${fmtPct(circuitSummary.backToBackPlusTerminatedPct)}`}
              />
              <SummaryCard
                label="Affected circuits"
                value={fmtNum(circuitSummary.affectedCircuits)}
                sublabel={`${fmtCap(circuitSummary.affectedCircuitsCap)} Gbps · ${fmtPct(circuitSummary.affectedCircuitsPct)}`}
                accent
              />
              <SummaryCard
                label="Passing-Through Protected Circuits"
                value={fmtNum(circuitSummary.passThroughProtectedOnly)}
              />
              <SummaryCard
                label="Passing-Through ASON Protected Circuits"
                value={fmtNum(circuitSummary.passThroughAsonOnly)}
              />
              <SummaryCard label="Protected service (both, combined)" value={fmtNum(circuitSummary.protectedService)} />
            </div>
            <p className="text-xs text-slate-400 mt-3">
              Percentages show each metric&apos;s traffic as a share of total traffic across all circuits ({fmtCap(grandTotalCap)} Gbps) —
              not an average.
            </p>
          </div>
          <div className="grid grid-cols-4 gap-4 mt-4">
            <SummaryCard label="Total circuits" value={fmtNum(grandTotalCount)} />
            <SummaryCard label="Total capacity" value={`${fmtCap(grandTotalCap)} Gbps`} />
            <SummaryCard label="Customers found" value={fmtNum(customers.length)} />
            <SummaryCard label="Unassigned" value={fmtNum(unassignedNames.length)} accent={unassignedNames.length > 0} />
          </div>
        </div>
      )}
    </div>
  );
}

function UploadCard({
  title,
  code,
  hint,
  fileName,
  onPick,
  onClear,
}: {
  title: string;
  code: string;
  hint: string;
  fileName: string;
  onPick: () => void;
  onClear?: () => void;
}) {
  return (
    <div className="border border-sand rounded-xl bg-white p-4 shadow-card">
      <div className="flex items-center justify-between gap-2">
        <div className="flex items-center gap-2 min-w-0">
          <FileSpreadsheet className="h-4 w-4 text-burnt flex-shrink-0" />
          <div className="min-w-0">
            <p className="text-sm font-medium text-slate-800 truncate">{title}</p>
            <p className="text-xs text-slate-500">{code}</p>
          </div>
        </div>
        <div className="flex items-center gap-2 flex-shrink-0">
          {fileName && (
            <span className="text-xs text-slate-500 truncate max-w-48" title={fileName}>
              Saved: {fileName}
            </span>
          )}
          {onClear && (
            <button
              onClick={onClear}
              title="Delete saved file"
              className="p-1.5 text-slate-400 hover:text-red-600 border border-sand rounded"
            >
              <Trash2 className="h-3.5 w-3.5" />
            </button>
          )}
          <button
            onClick={onPick}
            className="px-3 py-1.5 text-sm text-white bg-burnt rounded hover:opacity-90 transition-opacity"
          >
            {fileName ? "Replace" : "Upload"}
          </button>
        </div>
      </div>
      <p className="text-xs text-slate-400 mt-2">{hint}</p>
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
    <div
      className={`bg-white border border-sand rounded-xl px-4 py-3 shadow-tile ${
        accent ? "border-l-4 border-l-burnt" : ""
      }`}
    >
      <p className="text-xs text-slate-500 mb-1">{label}</p>
      <p className={`text-lg font-mono font-semibold ${accent ? "text-burnt" : "text-slate-900"}`}>{value}</p>
      {sublabel && <p className="text-xs font-mono text-slate-400 mt-0.5">{sublabel}</p>}
    </div>
  );
}

function StatTile({
  label,
  value,
  accent,
}: {
  label: string;
  value: string;
  accent?: "burnt" | "sky";
}) {
  return (
    <div
      className={`bg-white border border-sand rounded-xl px-4 py-3 shadow-tile ${
        accent === "burnt" ? "border-l-4 border-l-burnt" : accent === "sky" ? "border-l-4 border-l-skyblue" : ""
      }`}
    >
      <p className="text-xs text-slate-500 mb-1">{label}</p>
      <p className={`text-2xl font-mono font-bold ${accent === "burnt" ? "text-burnt" : "text-slate-900"}`}>
        {value}
      </p>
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
      className="flex items-center gap-1.5 pl-2 pr-2.5 py-1 bg-cream border border-sand rounded cursor-grab active:cursor-grabbing hover:border-burnt hover:bg-skyblue/30 transition-colors"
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
      className={`border-b border-sand/60 last:border-b-0 transition-colors ${isDragOver ? "bg-skyblue/30" : ""}`}
    >
      <div className="grid grid-cols-12 gap-2 px-4 py-2.5 items-center">
        <div className="col-span-4 flex items-center gap-2 min-w-0">
          {cat.group && (
            <span className="text-xs font-medium text-burnt bg-cream border border-sand rounded px-1.5 py-0.5 flex-shrink-0">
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
          <span className={`text-xs italic px-2 ${isDragOver ? "text-burnt" : "text-slate-300"}`}>
            {isDragOver ? "Drop to assign" : "No customers assigned — drag one here"}
          </span>
        ) : (
          cat.names.map((name) => <CustomerChip key={name} name={name} stats={stats} />)
        )}
      </div>
    </div>
  );
}
