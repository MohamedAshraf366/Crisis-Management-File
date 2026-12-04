// ---------------------------------------------------------------------------
// Parsing: Impacted Services workbook (TETX100) + Shelves Report (TETX077).
// Pure logic — no React here, so the same code can be exercised from Node
// tests against the real workbooks.
// ---------------------------------------------------------------------------
import * as XLSX from "xlsx";
import type { PptxEquipmentItem } from "./pptx";

export type SheetKey = "term" | "b2b" | "notp";
export type StatBucket = { count: number; cap: number };
export type CustomerStat = Record<SheetKey, StatBucket>;
export type StatsMap = Record<string, CustomerStat>;
export type RawRow = { customer: string; service: string; type: SheetKey };

export interface SummaryMetrics {
  passThroughUnprotected: number | null;
  backToBackAffected: number | null;
  passThroughProtected: number | null;
  passThroughAson: number | null;
  found: boolean;
}

export interface ParsedWorkbook {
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

export interface ShelfRow {
  ne: string;
  vendor: string;
  neType: string;
  status: string;
  hall: string;
  exchange: string;
  governorate: string;
}

export interface ShelvesData {
  rows: ShelfRow[];
  fileName: string;
}

export interface CategoryDef {
  group: string | null;
  label: string;
}

export interface CategoryComputed extends CategoryDef {
  names: string[];
  byType: Record<SheetKey, StatBucket>;
  totalCount: number;
  totalCap: number;
}

export type Assignments = Record<string, string>;

export const DISPLAY_TYPES: { key: SheetKey; label: string }[] = [
  { key: "term", label: "Terminated" },
  { key: "b2b", label: "Back to Back" },
  { key: "notp", label: "Not_Protected" },
];

/** The 14 fixed customer categories (group header shown once per group). */
export const CATEGORIES: CategoryDef[] = [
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

export const UNASSIGNED = "__unassigned__";

// ---------------------------------------------------------------------------
// Service string -> circuit capacity in Gbps
// ---------------------------------------------------------------------------
export function toGbps(
  serviceRaw: string | null | undefined,
): { value: number; known: boolean } {
  if (serviceRaw === null || serviceRaw === undefined || String(serviceRaw).trim() === "")
    return { value: 0, known: true };
  const s = String(serviceRaw).trim();
  if (/^\d+(?:\.\d+)?$/.test(s)) return { value: parseFloat(s), known: true };
  let m: RegExpMatchArray | null;
  if ((m = s.match(/^(\d+(?:\.\d+)?)\s*Giga\s*Ether\s*\(GE\)$/i)))
    return { value: parseFloat(m[1]), known: true };
  if (/^Giga\s*Ether\s*\(GE\)$/i.test(s)) return { value: 1, known: true };
  if ((m = s.match(/^(\d+(?:\.\d+)?)\s*G\s*Ethernet$/i)))
    return { value: parseFloat(m[1]), known: true };
  if (/^1G$/i.test(s)) return { value: 1, known: true };
  if ((m = s.match(/^(\d+(?:\.\d+)?)\s*G$/i))) return { value: parseFloat(m[1]), known: true };
  if ((m = s.match(/^(\d+(?:\.\d+)?)\s*Mega/i))) return { value: parseFloat(m[1]) / 1000, known: true };
  if ((m = s.match(/^(\d+(?:\.\d+)?)\s*m-Optical$/i)))
    return { value: parseFloat(m[1]) / 1000, known: true };
  if ((m = s.match(/^(\d+(?:\.\d+)?)\s*STM-1/i)))
    return { value: (parseFloat(m[1]) * 155.52) / 1000, known: true };
  if ((m = s.match(/^(\d+(?:\.\d+)?)\s+of\s+(\d+(?:\.\d+)?)$/i)))
    return { value: (parseFloat(m[1]) * 2.048) / 1000, known: true };
  return { value: 0, known: false };
}

/** Auto-assign a customer name to one of the 14 categories (null = unassigned). */
export function defaultCategory(nameRaw: string): string | null {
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
  if (govKeywords.some((k) => nameRaw.includes(k) || name.includes(k)))
    return "ستالايت-جهات سيادية-سنترالات";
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

/** Summary tab: each label's value sits in the row BELOW the label, same column. */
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

/** Count data rows (below the Customer header) of one named sheet. */
function countSheetRows(wb: XLSX.WorkBook, sheetName: string | undefined): number {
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

export function parseWorkbook(wb: XLSX.WorkBook): ParsedWorkbook {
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

  // Fallbacks for the Summary counts, used only when the Summary tab has no
  // value. The Protected sheet is the one named Protected — NOT Not_Protected
  // and NOT ASON_Protected (a bare /protect/i match finds Not_Protected first).
  const protectedSheet = wb.SheetNames.find(
    (n) => /protect/i.test(n) && !/not/i.test(n) && !/ason/i.test(n),
  );
  const asonSheet = wb.SheetNames.find((n) => /ason/i.test(n));

  return {
    stats,
    rawRows,
    unknownServices: Array.from(unknownServices),
    matchedSheets,
    totalRows,
    summary: parseSummarySheet(wb),
    protectedRows: countSheetRows(wb, protectedSheet),
    asonRows: countSheetRows(wb, asonSheet),
    exchange,
    governorate,
  };
}

// ---------------------------------------------------------------------------
// Shelves Report parsing — one sheet "page": NE, Vendor, NE-Type,
// NE-Status, Hall, Floor, Exchange ID, Exchange, Governorate, Shelf.
// Station is matched by Exchange + Governorate (names repeat).
// ---------------------------------------------------------------------------
export function parseShelves(wb: XLSX.WorkBook, fileName: string): ShelvesData {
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
// Derived figures
// ---------------------------------------------------------------------------
export const round2 = (n: number) => Math.round(n * 100) / 100;

/** Restoration days: default 2, +1 per extra 40 affected services. */
export function restorationDays(affected: number): number {
  if (affected <= 40) return 2;
  return 2 + Math.ceil((affected - 40) / 40);
}

export function sumStat(names: string[], stats: StatsMap, key: SheetKey): StatBucket {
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

export function grandTotalsOf(parsed: ParsedWorkbook): Record<SheetKey, StatBucket> {
  const customers = Object.keys(parsed.stats);
  const byType = {} as Record<SheetKey, StatBucket>;
  DISPLAY_TYPES.forEach((t) => {
    byType[t.key] = sumStat(customers, parsed.stats, t.key);
  });
  return byType;
}

export interface CircuitSummary {
  passThroughUnprotected: number;
  backToBackAffected: number;
  terminated: number;
  affectedCircuits: number;
  protectedService: number;
  passThroughProtectedOnly: number;
  passThroughAsonOnly: number;
  passThroughUnprotectedCap: number;
  backToBackAffectedCap: number;
  terminatedCap: number;
  affectedCircuitsCap: number;
  backToBackPlusTerminated: number;
  backToBackPlusTerminatedCap: number;
  passThroughUnprotectedPct: number;
  backToBackAffectedPct: number;
  terminatedPct: number;
  backToBackPlusTerminatedPct: number;
  affectedCircuitsPct: number;
  summaryFound: boolean;
}

/** Headline circuit-impact figures. Pass-through / Back-to-Back counts come
 *  from the workbook's own Summary tab; Terminated is counted from its tab. */
export function computeCircuitSummary(
  parsed: ParsedWorkbook,
  grandTotals: Record<SheetKey, StatBucket>,
): CircuitSummary {
  const s = parsed.summary;
  const passThroughUnprotected = s.passThroughUnprotected ?? grandTotals.notp.count;
  const backToBackAffected = s.backToBackAffected ?? grandTotals.b2b.count;
  const terminated = grandTotals.term.count;
  const affectedCircuits = passThroughUnprotected + backToBackAffected + terminated;
  const protectedService =
    (s.passThroughProtected ?? parsed.protectedRows) + (s.passThroughAson ?? parsed.asonRows);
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
}

export interface ShelvesStats {
  halls: number;
  devices: number;
  equipment: PptxEquipmentItem[];
}

/** Shelves for one station (Exchange + Governorate). Hall names vary by
 *  ة/ه and ى/ي spelling in the report — normalise before de-duplicating,
 *  or one hall counts as two. */
export function computeShelvesStats(stationShelves: ShelfRow[]): ShelvesStats {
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
}

export function stationShelvesOf(shelves: ShelvesData | null, parsed: ParsedWorkbook): ShelfRow[] {
  if (!shelves || !parsed) return [];
  return shelves.rows.filter(
    (r) => r.exchange === parsed.exchange && r.governorate === parsed.governorate,
  );
}

export function computeCategoryRows(
  parsed: ParsedWorkbook,
  customers: string[],
  assignments: Assignments,
): CategoryComputed[] {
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
}

export function defaultAssignments(parsed: ParsedWorkbook): Assignments {
  const initial: Assignments = {};
  Object.keys(parsed.stats).forEach((name) => {
    initial[name] = defaultCategory(name) || UNASSIGNED;
  });
  return initial;
}
