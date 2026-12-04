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
  Pencil,
  Trash2,
  FileSpreadsheet,
  Presentation,
} from "lucide-react";
import { generatePresentation, type PptxCategoryRow } from "./lib/pptx";
import {
  parseWorkbook,
  parseShelves,
  restorationDays,
  grandTotalsOf,
  computeCircuitSummary,
  computeShelvesStats,
  stationShelvesOf,
  computeCategoryRows,
  defaultAssignments,
  round2,
  CATEGORIES,
  DISPLAY_TYPES,
  UNASSIGNED,
  type Assignments,
  type CategoryComputed,
  type ParsedWorkbook,
  type ShelvesData,
  type StatsMap,
} from "./lib/parse";

// ---------------------------------------------------------------------------
// Small helpers
// ---------------------------------------------------------------------------
const fmtNum = (n: number) =>
  Number.isFinite(n) ? n.toLocaleString(undefined, { maximumFractionDigits: 0 }) : "0";
const fmtCap = (n: number) =>
  Number.isFinite(n) ? n.toLocaleString(undefined, { maximumFractionDigits: 2 }) : "0";
const fmtPct = (n: number) => (Number.isFinite(n) ? (n * 100).toFixed(1) + "%" : "0%");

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

// Keys for numbers the user can override by clicking a tile/card. One
// override per displayed number; the slide-3 "affected" tile and the
// "Affected circuits" summary card share affectedCircuits, and the
// slide-3 "protected" tile shares protectedService with the combined card.
type OverrideKey =
  | "halls"
  | "devices"
  | "protectedService"
  | "affectedCircuits"
  | "passThroughUnprotected"
  | "backToBackAffected"
  | "terminated"
  | "backToBackPlusTerminated"
  | "passThroughProtectedOnly"
  | "passThroughAsonOnly";
type NumOverrides = Partial<Record<OverrideKey, number>>;

// Click-to-edit pattern shared by StatTile and SummaryCard: click the
// value to turn it into a number input in place; Enter/blur confirms,
// Escape cancels, digits only. The commit receives the raw digits
// ("" when the field was cleared) so the caller can decide the fallback.
function useInlineNumberEdit(value: string, onCommit: (digits: string) => void) {
  const [editing, setEditing] = useState(false);
  const [draft, setDraft] = useState(value);
  const inputRef = useRef<HTMLInputElement>(null);

  useEffect(() => {
    if (editing) {
      inputRef.current?.focus();
      inputRef.current?.select();
    }
  }, [editing]);

  const startEdit = () => {
    setDraft(value);
    setEditing(true);
  };
  const commit = () => {
    if (!editing) return;
    setEditing(false);
    onCommit(draft.replace(/[^0-9]/g, ""));
  };
  const cancel = () => {
    setEditing(false);
    setDraft(value);
  };
  return { editing, draft, setDraft, inputRef, startEdit, commit, cancel };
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
  // Manual rings count. Default 0: if the user writes nothing, slide 3
  // shows 0 (not blank).
  const [ringsInput, setRingsInput] = useState("0");
  // Fill the slide-11 equipment table in the export. Default OFF: slide 11
  // then stays exactly as it is in the original template file.
  const [fillSlide11, setFillSlide11] = useState(false);
  // Click-to-edit overrides for the numbers on the page. An edited value
  // replaces the computed one on screen and in the PowerPoint export;
  // clearing the field removes the override and restores the computed
  // value (rings is the exception: it is a manual field defaulting to 0).
  const [overrides, setOverrides] = useState<NumOverrides>({});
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
          setError(
            "No sheet names matched Terminated / Back to Back / Not_Protected. Check the workbook's sheet names.",
          );
          return;
        }
        setParsed(result);
        setAssignments(defaultAssignments(result));
        setOverrides({});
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
  const totalOf = (s: StatsMap[string]) =>
    DISPLAY_TYPES.reduce((acc, t) => acc + s[t.key].count, 0);

  const grandTotals = useMemo(
    () => (parsed ? grandTotalsOf(parsed) : null),
    [parsed],
  );

  const circuitSummary = useMemo(
    () => (parsed && grandTotals ? computeCircuitSummary(parsed, grandTotals) : null),
    [parsed, grandTotals],
  );

  // Shelves for this station only (Exchange + Governorate — names repeat).
  const stationShelves = useMemo(
    () => (parsed ? stationShelvesOf(shelves, parsed) : []),
    [shelves, parsed],
  );

  const shelvesStats = useMemo(() => computeShelvesStats(stationShelves), [stationShelves]);

  // Effective numbers: computed values with the user's click-to-edit
  // overrides applied. Sums auto-update from their components unless the
  // sum itself was directly edited (a direct edit wins).
  const eff = useMemo(() => {
    if (!circuitSummary) return null;
    const o = overrides;
    const passThroughUnprotected =
      o.passThroughUnprotected ?? circuitSummary.passThroughUnprotected;
    const backToBackAffected = o.backToBackAffected ?? circuitSummary.backToBackAffected;
    const terminated = o.terminated ?? circuitSummary.terminated;
    const affectedCircuits =
      o.affectedCircuits ?? (passThroughUnprotected + backToBackAffected + terminated);
    const passThroughProtectedOnly =
      o.passThroughProtectedOnly ?? circuitSummary.passThroughProtectedOnly;
    const passThroughAsonOnly = o.passThroughAsonOnly ?? circuitSummary.passThroughAsonOnly;
    const protectedService = o.protectedService ?? (passThroughProtectedOnly + passThroughAsonOnly);
    const backToBackPlusTerminated =
      o.backToBackPlusTerminated ?? (backToBackAffected + terminated);
    // Capacities follow edited counts: each group's capacity scales
    // proportionally to its file average (file capacity / file count ×
    // edited count). With no file circuits in a group there is no average,
    // so the file capacity stays as it is.
    const scaleCap = (fileCap: number, fileCount: number, editedCount: number) =>
      fileCount > 0 ? (fileCap * editedCount) / fileCount : fileCap;
    const passThroughUnprotectedCap = scaleCap(
      circuitSummary.passThroughUnprotectedCap,
      circuitSummary.passThroughUnprotected,
      passThroughUnprotected,
    );
    const backToBackAffectedCap = scaleCap(
      circuitSummary.backToBackAffectedCap,
      circuitSummary.backToBackAffected,
      backToBackAffected,
    );
    const terminatedCap = scaleCap(
      circuitSummary.terminatedCap,
      circuitSummary.terminated,
      terminated,
    );
    const affectedCircuitsCap =
      passThroughUnprotectedCap + backToBackAffectedCap + terminatedCap;
    const backToBackPlusTerminatedCap = backToBackAffectedCap + terminatedCap;
    // Percentages are shares of the (scaled) total affected traffic, so
    // they are recomputed from the scaled capacities.
    const pctOfEffTotal = (cap: number) => (affectedCircuitsCap ? cap / affectedCircuitsCap : 0);
    return {
      halls: o.halls ?? shelvesStats.halls,
      devices: o.devices ?? shelvesStats.devices,
      passThroughUnprotected,
      backToBackAffected,
      terminated,
      affectedCircuits,
      passThroughProtectedOnly,
      passThroughAsonOnly,
      protectedService,
      backToBackPlusTerminated,
      passThroughUnprotectedCap,
      backToBackAffectedCap,
      terminatedCap,
      affectedCircuitsCap,
      backToBackPlusTerminatedCap,
      passThroughUnprotectedPct: pctOfEffTotal(passThroughUnprotectedCap),
      backToBackAffectedPct: pctOfEffTotal(backToBackAffectedCap),
      terminatedPct: pctOfEffTotal(terminatedCap),
      backToBackPlusTerminatedPct: pctOfEffTotal(backToBackPlusTerminatedCap),
      affectedCircuitsPct: pctOfEffTotal(affectedCircuitsCap),
    };
  }, [circuitSummary, shelvesStats, overrides]);

  // Set an override from an inline edit; an empty field clears it and the
  // computed value from the file comes back.
  const setOverride = (key: OverrideKey, digits: string) => {
    if (digits === "") {
      setOverrides((prev) => {
        if (!(key in prev)) return prev;
        const next = { ...prev };
        delete next[key];
        return next;
      });
    } else {
      const n = parseInt(digits, 10);
      if (!Number.isFinite(n)) return;
      setOverrides((prev) => ({ ...prev, [key]: n }));
    }
  };

  const categoryRows: CategoryComputed[] = useMemo(
    () => (parsed ? computeCategoryRows(parsed, customers, assignments) : []),
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [parsed, customers, assignments],
  );

  const grandTotalCount = grandTotals
    ? DISPLAY_TYPES.reduce((acc, t) => acc + grandTotals[t.key].count, 0)
    : 0;
  const grandTotalCap = grandTotals
    ? DISPLAY_TYPES.reduce((acc, t) => acc + grandTotals[t.key].cap, 0)
    : 0;

  const unassignedNames = useMemo(() => {
    if (!parsed) return [];
    const list = customers.filter((n) => assignments[n] === UNASSIGNED);
    const filtered = search.trim()
      ? list.filter((n) => n.toLowerCase().includes(search.trim().toLowerCase()))
      : list;
    return filtered.sort((a, b) => totalOf(parsed.stats[b]) - totalOf(parsed.stats[a]));
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [customers, assignments, search, parsed]);

  const moveCustomer = (name: string, label: string) => {
    setAssignments((prev) => ({ ...prev, [name]: label }));
  };

  const resetAll = () => {
    // Clear the current run: the loaded Impacted Services file and its
    // whole preview, the drag-and-drop assignments, the rings input and
    // any export message — back to the empty state. The once-uploaded
    // Shelves Report and PowerPoint template stay saved in the browser
    // (they have their own replace/delete controls).
    setParsed(null);
    setAssignments({});
    setFileName("");
    setSearch("");
    setDragOverCat(null);
    setError("");
    setRingsInput("0");
    setFillSlide11(false);
    setOverrides({});
    setExportMsg("");
    setCopied(false);
    if (fileInputRef.current) fileInputRef.current.value = "";
  };

  // Restoration days follow the (possibly edited) affected-circuits count.
  const days = eff ? restorationDays(eff.affectedCircuits) : 2;
  const stationName = parsed?.exchange || "";
  const exportFileName = stationName ? `${stationName}.pptx` : "Crisis-Management.pptx";
  const canExportPptx = Boolean(parsed && templateBuf && circuitSummary);

  const exportPowerPoint = async () => {
    if (!parsed || !templateBuf || !circuitSummary || !grandTotals || !eff) return;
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
        halls: eff.halls,
        rings: ringsInput.trim() || "0",
        devices: eff.devices,
        protectedCount: eff.protectedService,
        affectedCount: eff.affectedCircuits,
        passThroughUnprotected: eff.passThroughUnprotected,
        backToBackAffected: eff.backToBackAffected,
        terminated: eff.terminated,
        terminatedCap: round2(eff.terminatedCap),
        backToBackCap: round2(eff.backToBackAffectedCap),
        affectedCircuits: eff.affectedCircuits,
        affectedCap: round2(eff.affectedCircuitsCap),
        asonProtected: eff.passThroughAsonOnly,
        protectedService: eff.protectedService,
        categories,
        equipment: shelvesStats.equipment,
        fillSlide11,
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
      setExportMsg(
        "Couldn't generate the PowerPoint. Check that the template is the crisis-management .pptx file.",
      );
    } finally {
      setExporting(false);
    }
  };

  const exportWorkbook = () => {
    if (!parsed || !grandTotals) return;
    const nTypes = DISPLAY_TYPES.length;
    const circuitsSpan = nTypes + 2;
    const capSpan = nTypes + 2;
    const rows: (string | number)[][] = [];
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
        [
          "Terminated",
          circuitSummary.terminated,
          round2(circuitSummary.terminatedCap),
          circuitSummary.terminatedPct,
        ],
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
      ["Group", "Customer", "Circuits", "Capacity (Gbps)", "Impact % - Count", "Impact % - Capacity"].join(
        "\t",
      ),
    ];
    categoryRows.forEach((cat) => {
      const pctCount = grandTotalCount ? cat.totalCount / grandTotalCount : 0;
      const pctCap = grandTotalCap ? cat.totalCap / grandTotalCap : 0;
      lines.push(
        [cat.group || "", cat.label, String(cat.totalCount), fmtCap(cat.totalCap), fmtPct(pctCount), fmtPct(pctCap)].join(
          "\t",
        ),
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
      <div className="min-h-screen flex flex-col">
        <div className="flex-1 flex items-center justify-center p-6">
          <div className="w-full max-w-3xl">
            <div className="flex items-center gap-4 mb-8">
              <div className="h-12 w-12 rounded-2xl bg-gradient-to-br from-burnt to-burntdeep shadow-lg shadow-burnt/30 ring-1 ring-white/40 flex items-center justify-center">
                <Cable className="h-6 w-6 text-cream" />
              </div>
              <div>
                <h1 className="text-3xl font-extrabold tracking-tight text-slate-900">Crisis Management File</h1>
                <p className="text-sm text-slate-500">
                  Turn Shelves + Impacted Services workbooks into the crisis PowerPoint
                </p>
              </div>
            </div>
            <div className="h-1.5 w-full rounded-full bg-gradient-to-r from-burnt via-sand to-skyblue mb-8" />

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
                className="border-2 border-dashed border-sand/80 rounded-2xl bg-chipcream p-8 text-center shadow-card hover:border-burnt/60 hover:bg-card transition-colors"
              >
                <span className="h-14 w-14 rounded-full bg-skywash border border-skyblue/40 flex items-center justify-center mx-auto mb-4"><Upload className="h-6 w-6 text-skdeep" /></span>
                <p className="text-slate-700 font-medium mb-1">Drop the Impacted Services workbook here</p>
                <p className="text-sm text-slate-500 mb-1">TETX100 - Impacted Services (with Details)</p>
                <p className="text-sm text-slate-500 mb-6">
                  Needs sheets named like Terminated, Back to Back, and Not_Protected
                </p>
                <button
                  onClick={() => fileInputRef.current?.click()}
                  className="px-5 py-2.5 bg-burnt text-white text-sm font-semibold rounded-lg shadow-md shadow-burnt/30 hover:bg-burntdeep transition-colors"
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
              <div className="mt-4 flex items-start gap-2 text-sm text-skdeep bg-skywash border border-skyblue/40 rounded-xl p-3">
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
    <div className="min-h-screen">
      <div className="h-1 bg-gradient-to-r from-burnt via-sand to-skyblue" />
      <div className="bg-card/90 backdrop-blur border-b border-sandline shadow-sm">
        <div className="max-w-7xl mx-auto px-6 py-5 flex flex-wrap items-center justify-between gap-3">
          <div className="flex items-center gap-3">
            <div className="h-11 w-11 rounded-xl bg-gradient-to-br from-burnt to-burntdeep shadow-md shadow-burnt/30 ring-1 ring-white/40 flex items-center justify-center flex-shrink-0">
              <Cable className="h-5 w-5 text-cream" />
            </div>
            <div>
              <h1 className="text-xl font-extrabold tracking-tight text-slate-900">Crisis Management File</h1>
              <p className="text-xs text-slate-500">{fileName}</p>
            </div>
          </div>
          <div className="flex items-center gap-2">
            <button
              onClick={resetAll}
              className="flex items-center gap-1.5 px-3 py-2 text-sm font-medium text-slate-600 hover:text-slate-900 bg-card border border-sandline rounded-lg shadow-sm hover:border-sand hover:bg-cream transition-colors"
            >
              <RotateCcw className="h-3.5 w-3.5" />
              Reset to default
            </button>
            <button
              onClick={() => fileInputRef.current?.click()}
              className="flex items-center gap-1.5 px-3 py-2 text-sm font-medium text-slate-600 hover:text-slate-900 bg-card border border-sandline rounded-lg shadow-sm hover:border-sand hover:bg-cream transition-colors"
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
              className="flex items-center gap-1.5 px-3.5 py-2 text-sm font-semibold text-white bg-burnt hover:bg-burntdeep rounded-lg shadow-md shadow-burnt/30 transition-colors"
            >
              <Download className="h-3.5 w-3.5" />
              Export summary
            </button>
          </div>
        </div>
      </div>

      {/* Station name + export — at the top */}
      <div className="max-w-7xl mx-auto px-6 pt-5">
        <div className="bg-card border border-sandline rounded-2xl p-5 sm:p-6 shadow-card overflow-hidden">
          <div className="h-1.5 bg-gradient-to-r from-burnt via-sand to-skyblue rounded-full mb-4" />
          <div className="flex flex-wrap items-center justify-between gap-2 mb-1">
            <p className="text-lg font-bold tracking-tight text-slate-900">
              اسم المحطة داخل القالب (يُستبدل بالاسم الجديد)
            </p>
            <span className="text-xs font-mono font-semibold text-burntdeep bg-[#F1EFEA] border border-sand/70 rounded-full px-3 py-1">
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
                className="px-2.5 py-1.5 text-sm bg-white border border-sandline rounded-lg focus:outline-none focus:border-burnt focus:ring-2 focus:ring-burnt/25"
              />
            </label>
            <button
              onClick={exportPowerPoint}
              disabled={!canExportPptx || exporting}
              className="flex items-center gap-1.5 px-5 py-2.5 text-sm font-semibold text-white bg-burnt hover:bg-burntdeep rounded-lg shadow-md shadow-burnt/30 transition-colors disabled:opacity-40 disabled:cursor-not-allowed disabled:shadow-none"
            >
              <Presentation className="h-3.5 w-3.5" />
              {exporting ? "Exporting…" : `تصدير ${exportFileName}`}
            </button>
            <div className="flex items-center gap-2.5 px-3 py-2 bg-white border border-sandline rounded-lg">
              <button
                type="button"
                role="switch"
                aria-checked={fillSlide11}
                aria-label="Fill slide 11 equipment table"
                onClick={() => setFillSlide11((v) => !v)}
                className={`relative w-11 h-6 shrink-0 rounded-full transition-colors ${
                  fillSlide11 ? "bg-burnt" : "bg-slate-300"
                }`}
              >
                <span
                  className={`absolute top-0.5 h-5 w-5 rounded-full bg-white shadow transition-all ${
                    fillSlide11 ? "right-0.5" : "right-[calc(100%-1.375rem)]"
                  }`}
                />
              </button>
              <span className="text-xs leading-tight text-slate-600">
                <span className="block font-semibold text-slate-800">
                  ملء جدول أجهزة سلايد 11
                </span>
                {fillSlide11
                  ? "ON — the equipment table will be filled in the export."
                  : "OFF — slide 11 stays exactly as in the template."}
              </span>
            </div>
            {!templateBuf && (
              <span className="text-xs text-amber-700">Upload the PowerPoint template first to enable export.</span>
            )}
          </div>
          {exportMsg && <p className="text-xs text-slate-500 mt-2">{exportMsg}</p>}
          <p className="text-xs text-slate-400 mt-2">
            Restoration time: {days} days (default 2 days, +1 day per extra 40 affected services).
            Shelves for this station: {eff?.devices ?? shelvesStats.devices} shelves, {eff?.halls ?? shelvesStats.halls} hall
            {shelves ? "" : " — upload the Shelves Report (TETX077) to fill halls and devices"}.
          </p>
        </div>
      </div>

      {/* Slide-3 statistics — halls, rings, devices, protected, affected */}
      <div className="max-w-7xl mx-auto px-6 pt-4 grid grid-cols-2 sm:grid-cols-5 gap-4">
        <StatTile
          label="صالات التراسل"
          value={fmtNum(eff?.halls ?? shelvesStats.halls)}
          editable
          onCommit={(v) => setOverride("halls", v)}
        />
        <StatTile
          label="عدد الحلقات"
          value={ringsInput.trim() || "0"}
          editable
          onCommit={(v) => setRingsInput(v || "0")}
        />
        <StatTile
          label="عدد الأجهزة"
          value={fmtNum(eff?.devices ?? shelvesStats.devices)}
          editable
          onCommit={(v) => setOverride("devices", v)}
        />
        <StatTile
          label="الخدمات المؤمنة"
          value={fmtNum(eff?.protectedService ?? circuitSummary?.protectedService ?? 0)}
          accent="sky"
          editable
          onCommit={(v) => setOverride("protectedService", v)}
        />
        <StatTile
          label="الخدمات المتأثرة"
          value={fmtNum(eff?.affectedCircuits ?? circuitSummary?.affectedCircuits ?? 0)}
          accent="burnt"
          editable
          onCommit={(v) => setOverride("affectedCircuits", v)}
        />
      </div>

      {parsed.unknownServices.length > 0 && (
        <div className="max-w-7xl mx-auto px-6 mt-4">
          <div className="flex items-start gap-2 text-sm text-skdeep bg-skywash border border-skyblue/40 rounded-xl p-3">
            <AlertTriangle className="h-4 w-4 mt-0.5 flex-shrink-0" />
            <span>
              Couldn&apos;t recognize the capacity of {parsed.unknownServices.length} service type
              {parsed.unknownServices.length > 1 ? "s" : ""}, counted as 0 Gbps:{" "}
              {parsed.unknownServices.join(", ")}
            </span>
          </div>
        </div>
      )}

      {unassignedNames.length > 0 && (
        <div className="max-w-7xl mx-auto px-6 mt-4">
          <div className="flex items-start gap-2 text-sm text-skdeep bg-skywash border border-skyblue/40 rounded-xl p-3 shadow-tile">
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
            <p className="text-lg font-bold tracking-tight text-slate-900">Impacted services by customer</p>
            <button
              onClick={copyTable}
              className="flex items-center gap-1.5 px-3 py-1.5 text-sm font-medium text-slate-600 hover:text-slate-900 border border-sandline rounded-lg bg-card shadow-sm hover:bg-skywash hover:border-skyblue/60 transition-colors"
            >
              {copied ? <Check className="h-3.5 w-3.5 text-burntdeep" /> : <Copy className="h-3.5 w-3.5" />}
              {copied ? "Copied!" : "Copy table"}
            </button>
          </div>
          <div className="bg-card border border-sandline rounded-2xl overflow-hidden shadow-card">
            <div className="grid grid-cols-12 gap-2 px-4 py-2.5 bg-skywash border-b border-skyblue/40 text-[11px] font-semibold uppercase tracking-wider text-slate-600">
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
            <div className="grid grid-cols-12 gap-2 px-4 py-3 bg-skywash border-t-2 border-skyblue/50 text-sm font-semibold text-slate-900">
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
          className="bg-card border border-sandline rounded-2xl overflow-hidden shadow-card sticky top-4 self-start"
          onDragOver={(e) => e.preventDefault()}
          onDrop={(e) => {
            e.preventDefault();
            const name = e.dataTransfer.getData("text/plain");
            if (name) moveCustomer(name, UNASSIGNED);
          }}
        >
          <div className="px-4 py-3 bg-skywash border-b border-skyblue/40">
            <p className="text-sm font-semibold text-slate-900 mb-2">Unassigned customers</p>
            <div className="relative">
              <Search className="h-3.5 w-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2" />
              <input
                value={search}
                onChange={(e) => setSearch(e.target.value)}
                placeholder="Filter"
                className="w-full pl-8 pr-2 py-1.5 text-sm bg-white border border-sandline rounded-lg focus:outline-none focus:border-burnt focus:ring-2 focus:ring-burnt/25"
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
          <div className="bg-card border border-sandline rounded-2xl p-5 sm:p-6 shadow-card">
            <div className="flex items-center justify-between mb-4">
              <p className="text-lg font-bold tracking-tight text-slate-900">Circuit impact summary</p>
              {!circuitSummary.summaryFound && (
                <span className="text-xs text-slate-400">
                  No Summary tab found — Pass-through/Back-to-Back totals unavailable
                </span>
              )}
            </div>
            <div className="grid grid-cols-4 gap-4">
              <SummaryCard
                label="Pass-through Unprotected"
                value={fmtNum(eff?.passThroughUnprotected ?? circuitSummary.passThroughUnprotected)}
                sublabel={`${fmtCap(eff?.passThroughUnprotectedCap ?? circuitSummary.passThroughUnprotectedCap)} Gbps · ${fmtPct(eff?.passThroughUnprotectedPct ?? circuitSummary.passThroughUnprotectedPct)}`}
                editable
                onCommit={(v) => setOverride("passThroughUnprotected", v)}
              />
              <SummaryCard
                label="Back-to-Back Affected"
                value={fmtNum(eff?.backToBackAffected ?? circuitSummary.backToBackAffected)}
                sublabel={`${fmtCap(eff?.backToBackAffectedCap ?? circuitSummary.backToBackAffectedCap)} Gbps · ${fmtPct(eff?.backToBackAffectedPct ?? circuitSummary.backToBackAffectedPct)}`}
                editable
                onCommit={(v) => setOverride("backToBackAffected", v)}
              />
              <SummaryCard
                label="Terminated"
                value={fmtNum(eff?.terminated ?? circuitSummary.terminated)}
                sublabel={`${fmtCap(eff?.terminatedCap ?? circuitSummary.terminatedCap)} Gbps · ${fmtPct(eff?.terminatedPct ?? circuitSummary.terminatedPct)}`}
                editable
                onCommit={(v) => setOverride("terminated", v)}
              />
              <SummaryCard
                label="Back-to-Back + Terminated"
                value={fmtNum(eff?.backToBackPlusTerminated ?? circuitSummary.backToBackPlusTerminated)}
                sublabel={`${fmtCap(eff?.backToBackPlusTerminatedCap ?? circuitSummary.backToBackPlusTerminatedCap)} Gbps · ${fmtPct(eff?.backToBackPlusTerminatedPct ?? circuitSummary.backToBackPlusTerminatedPct)}`}
                editable
                onCommit={(v) => setOverride("backToBackPlusTerminated", v)}
              />
              <SummaryCard
                label="Affected circuits"
                value={fmtNum(eff?.affectedCircuits ?? circuitSummary.affectedCircuits)}
                sublabel={`${fmtCap(eff?.affectedCircuitsCap ?? circuitSummary.affectedCircuitsCap)} Gbps · ${fmtPct(eff?.affectedCircuitsPct ?? circuitSummary.affectedCircuitsPct)}`}
                accent="burnt"
                editable
                onCommit={(v) => setOverride("affectedCircuits", v)}
              />
              <SummaryCard
                label="Passing-Through Protected Circuits"
                value={fmtNum(eff?.passThroughProtectedOnly ?? circuitSummary.passThroughProtectedOnly)}
                accent="sky"
                editable
                onCommit={(v) => setOverride("passThroughProtectedOnly", v)}
              />
              <SummaryCard
                label="Passing-Through ASON Protected Circuits"
                value={fmtNum(eff?.passThroughAsonOnly ?? circuitSummary.passThroughAsonOnly)}
                accent="sky"
                editable
                onCommit={(v) => setOverride("passThroughAsonOnly", v)}
              />
              <SummaryCard
                label="Protected service (both, combined)"
                value={fmtNum(eff?.protectedService ?? circuitSummary.protectedService)}
                accent="sky"
                editable
                onCommit={(v) => setOverride("protectedService", v)}
              />
            </div>
            <p className="text-xs text-slate-400 mt-3">
              Percentages show each metric&apos;s traffic as a share of total traffic across all circuits (
              {fmtCap(eff?.affectedCircuitsCap ?? grandTotalCap)} Gbps) — not an average.
            </p>
          </div>
          <div className="grid grid-cols-4 gap-4 mt-4">
            <SummaryCard label="Total circuits" value={fmtNum(grandTotalCount)} />
            <SummaryCard label="Total capacity" value={`${fmtCap(grandTotalCap)} Gbps`} />
            <SummaryCard label="Customers found" value={fmtNum(customers.length)} />
            <SummaryCard
              label="Unassigned"
              value={fmtNum(unassignedNames.length)}
              accent={unassignedNames.length > 0 ? "burnt" : undefined}
            />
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
    <div className="border border-sandline rounded-2xl bg-card p-5 shadow-card hover:shadow-lg hover:border-sand transition-shadow">
      <div className="flex items-center justify-between gap-2">
        <div className="flex items-center gap-2 min-w-0">
          <span className="h-8 w-8 rounded-lg bg-skywash border border-skyblue/40 flex items-center justify-center flex-shrink-0"><FileSpreadsheet className="h-4 w-4 text-skdeep" /></span>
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
              className="p-1.5 text-slate-400 hover:text-red-600 bg-white border border-sandline rounded-lg hover:border-red-200 transition-colors"
            >
              <Trash2 className="h-3.5 w-3.5" />
            </button>
          )}
          <button
            onClick={onPick}
            className="px-3.5 py-1.5 text-sm font-medium text-white bg-burnt rounded-lg shadow-sm shadow-burnt/30 hover:bg-burntdeep transition-colors"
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
  editable,
  onCommit,
}: {
  label: string;
  value: string;
  sublabel?: string;
  accent?: "burnt" | "sky";
  editable?: boolean;
  onCommit?: (v: string) => void;
}) {
  const { editing, draft, setDraft, inputRef, startEdit, commit, cancel } = useInlineNumberEdit(
    value,
    (digits) => onCommit?.(digits),
  );
  const handleStart = () => {
    if (editable) startEdit();
  };
  return (
    <div
      className={`rounded-2xl px-4 py-3.5 shadow-tile hover:shadow-card hover:-translate-y-0.5 transition-all ${
        accent === "burnt"
          ? "bg-[#FFF3E6] border border-burnt/30 border-l-4 border-l-burnt"
          : accent === "sky"
            ? "bg-[#F2F8FB] border border-skyblue/40 border-l-4 border-l-skyblue"
            : "bg-white border border-sandline"
      }${editable ? " cursor-pointer" : ""}`}
      onClick={!editing ? handleStart : undefined}
      title={editable ? "اضغط للتعديل" : undefined}
    >
      <p className="text-[11px] font-semibold uppercase tracking-wider text-slate-500 mb-1 flex items-center gap-1">
        {label}
        {editable && <Pencil className="h-3 w-3 text-slate-400" />}
      </p>
      {editing ? (
        <input
          ref={inputRef}
          value={draft}
          onChange={(e) => setDraft(e.target.value.replace(/[^0-9]/g, ""))}
          onBlur={commit}
          onKeyDown={(e) => {
            if (e.key === "Enter") commit();
            else if (e.key === "Escape") cancel();
          }}
          onClick={(e) => e.stopPropagation()}
          inputMode="numeric"
          aria-label={label}
          className="w-full text-xl font-mono font-bold text-slate-900 bg-white border border-burnt rounded-lg px-1 py-0.5 focus:outline-none focus:ring-2 focus:ring-burnt/25"
        />
      ) : (
        <p
          className={`text-xl font-mono font-bold ${
            accent === "burnt" ? "text-burntdeep" : accent === "sky" ? "text-skdeep" : "text-slate-900"
          }`}
        >
          {value}
        </p>
      )}
      {sublabel && <p className="text-xs font-mono text-slate-400 mt-0.5">{sublabel}</p>}
      {editable && !editing && <p className="text-[10px] text-slate-400 mt-0.5">اضغط للتعديل</p>}
    </div>
  );
}

function StatTile({
  label,
  value,
  accent,
  editable,
  onCommit,
}: {
  label: string;
  value: string;
  accent?: "burnt" | "sky";
  editable?: boolean;
  onCommit?: (v: string) => void;
}) {
  const { editing, draft, setDraft, inputRef, startEdit, commit, cancel } = useInlineNumberEdit(
    value,
    (digits) => onCommit?.(digits),
  );
  const handleStart = () => {
    if (editable) startEdit();
  };

  return (
    <div
      className={`bg-card border border-sandline rounded-2xl px-4 py-3.5 shadow-tile hover:shadow-card transition-shadow ${
        accent === "burnt"
          ? "border-l-4 border-l-burnt"
          : accent === "sky"
            ? "border-l-4 border-l-skyblue"
            : ""
      }${editable ? " cursor-pointer" : ""}`}
      onClick={!editing ? handleStart : undefined}
      title={editable ? "اضغط للتعديل" : undefined}
    >
      <p className="text-[11px] font-semibold uppercase tracking-wider text-slate-500 mb-1 flex items-center gap-1">
        {label}
        {editable && <Pencil className="h-3 w-3 text-slate-400" />}
      </p>
      {editing ? (
        <input
          ref={inputRef}
          value={draft}
          onChange={(e) => setDraft(e.target.value.replace(/[^0-9]/g, ""))}
          onBlur={commit}
          onKeyDown={(e) => {
            if (e.key === "Enter") commit();
            else if (e.key === "Escape") cancel();
          }}
          onClick={(e) => e.stopPropagation()}
          inputMode="numeric"
          aria-label={label}
          className="w-full text-3xl font-mono font-extrabold text-slate-900 bg-white border border-burnt rounded-lg px-1 py-0.5 focus:outline-none focus:ring-2 focus:ring-burnt/25"
        />
      ) : (
        <p
          className={`text-3xl font-mono font-extrabold ${
            accent === "burnt" ? "text-burntdeep" : accent === "sky" ? "text-skdeep" : "text-slate-900"
          }`}
        >
          {value}
        </p>
      )}
      {editable && !editing && <p className="text-[10px] text-slate-400 mt-0.5">اضغط للتعديل</p>}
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
      className="flex items-center gap-1.5 pl-2 pr-2.5 py-1 bg-chipcream border border-sand/70 rounded-lg cursor-grab active:cursor-grabbing hover:border-burnt/60 hover:bg-skywash transition-colors"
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
      className={`border-b border-sandline/70 last:border-b-0 transition-colors hover:bg-cream/50 ${isDragOver ? "bg-[#E3EFF6]" : ""}`}
    >
      <div className="grid grid-cols-12 gap-2 px-4 py-2.5 items-center">
        <div className="col-span-4 flex items-center gap-2 min-w-0">
          {cat.group && (
            <span className="text-xs font-medium text-burntdeep bg-[#F1EFEA] border border-sand/70 rounded px-1.5 py-0.5 flex-shrink-0">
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
          <span className={`text-xs italic px-2 ${isDragOver ? "text-burntdeep" : "text-slate-300"}`}>
            {isDragOver ? "Drop to assign" : "No customers assigned — drag one here"}
          </span>
        ) : (
          cat.names.map((name) => <CustomerChip key={name} name={name} stats={stats} />)
        )}
      </div>
    </div>
  );
}
