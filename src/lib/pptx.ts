import JSZip from "jszip";

// ---------------------------------------------------------------------------
// PowerPoint generation: fill the user's own template (upload.pptx) by
// editing its slide XML in the browser. Pure string surgery on the XML
// (no DOMParser) so the same code also runs in Node for testing.
// ---------------------------------------------------------------------------

export interface PptxCategoryRow {
  group: string;
  label: string;
  count: number;
  cap: number;
  pctCount: number;
  pctCap: number;
}

export interface PptxEquipmentItem {
  vendor: "Huawei" | "Nokia" | "ZTE";
  shelfType: string;
  count: number;
}

export interface PptxFillData {
  /** New station name, e.g. الغنيمية — also the export file name. */
  stationName: string;
  /** Station name as it appears inside the template, e.g. الغنيمية. */
  templateStationName: string;
  halls: number;
  /** Manual input; blank means leave the slide-3 rings cell empty. */
  rings: string;
  devices: number;
  protectedCount: number;
  affectedCount: number;
  passThroughUnprotected: number;
  backToBackAffected: number;
  terminated: number;
  terminatedCap: number;
  backToBackCap: number;
  affectedCircuits: number;
  affectedCap: number;
  asonProtected: number;
  protectedService: number;
  categories: PptxCategoryRow[];
  equipment: PptxEquipmentItem[];
  restorationDays: number;
}

const esc = (s: string) =>
  s
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;");

/** Replace the text of the first <a:t> run inside the shape named `name`. */
function setShapeText(xml: string, name: string, value: string): string {
  const marker = `name="${name}"`;
  const at = xml.indexOf(marker);
  if (at === -1) return xml;
  const open = xml.indexOf("<a:t>", at);
  if (open === -1) return xml;
  const close = xml.indexOf("</a:t>", open);
  if (close === -1) return xml;
  return xml.slice(0, open + 5) + esc(value) + xml.slice(close);
}

/** Split an <a:tbl>...</a:tbl> block into its <a:tr> row chunks. */
function splitRows(tblXml: string): string[] {
  const rows: string[] = [];
  const re = /<a:tr[\s>][\s\S]*?<\/a:tr>/g;
  let m: RegExpExecArray | null;
  while ((m = re.exec(tblXml)) !== null) rows.push(m[0]);
  return rows;
}

function splitCells(rowXml: string): string[] {
  const cells: string[] = [];
  const re = /<a:tc[\s>][\s\S]*?<\/a:tc>/g;
  let m: RegExpExecArray | null;
  while ((m = re.exec(rowXml)) !== null) cells.push(m[0]);
  return cells;
}

/** Set the text of a table cell (first <a:t> run, others emptied). */
function setCellText(cellXml: string, value: string): string {
  let first = true;
  return cellXml.replace(/<a:t>[\s\S]*?<\/a:t>/g, () => {
    if (first) {
      first = false;
      return `<a:t>${esc(value)}</a:t>`;
    }
    return "<a:t></a:t>";
  });
}

/** Replace the first purely-numeric <a:t> run inside a cell chunk. */
function setFirstNumeric(cellXml: string, value: string): string {
  return cellXml.replace(
    /<a:t>\s*\d+(?:\.\d+)?\s*<\/a:t>/,
    `<a:t>${esc(value)}</a:t>`,
  );
}

function rebuildTable(tblXml: string, rows: string[]): string {
  let i = 0;
  return tblXml.replace(/<a:tr[\s>][\s\S]*?<\/a:tr>/g, () => rows[i++] ?? "");
}

function getTable(xml: string): string | null {
  const m = xml.match(/<a:tbl[\s>][\s\S]*?<\/a:tbl>/);
  return m ? m[0] : null;
}

const pct = (n: number) => `${(n * 100).toFixed(2)}%`;
const fmtCap = (n: number) =>
  n.toLocaleString(undefined, { maximumFractionDigits: 2 });

/** PPT table labels differ slightly from the app's category labels. */
function pptLabel(label: string): string {
  if (label === "Etisalat Data (NOL+Egynet)") return "Etisalat Data";
  if (label === "Noor") return "NOOR";
  if (label === "TE_DCN") return "TE_ICN";
  return label;
}

function fillSlide3(xml: string, d: PptxFillData): string {
  xml = setShapeText(xml, "TextBox 20", String(d.halls));
  xml = setShapeText(xml, "TextBox 27", d.rings);
  xml = setShapeText(xml, "TextBox 31", String(d.devices));
  xml = setShapeText(xml, "TextBox 35", String(d.protectedCount));
  xml = setShapeText(xml, "TextBox 39", String(d.affectedCount));
  return xml;
}

function fillSlide4(xml: string, d: PptxFillData): string {
  xml = setShapeText(xml, "TextBox 58", String(d.passThroughUnprotected));
  xml = setShapeText(xml, "TextBox 61", String(d.backToBackAffected));
  xml = setShapeText(xml, "TextBox 64", String(d.terminated));
  xml = setShapeText(xml, "TextBox 35", String(d.affectedCircuits));
  const tbl = getTable(xml);
  if (!tbl) return xml;
  const rows = splitRows(tbl);
  const byLabel = new Map(d.categories.map((c) => [pptLabel(c.label), c]));
  const out = rows.map((row, ri) => {
    if (ri === 0) return row; // header
    const cells = splitCells(row);
    if (cells.length < 5) return row;
    const label = cells[1].replace(/<[^>]+>/g, "").trim();
    const cat = byLabel.get(label);
    if (!cat) return row;
    cells[2] = setCellText(cells[2], String(cat.count));
    cells[3] = setCellText(cells[3], pct(cat.pctCount));
    cells[4] = setCellText(cells[4], pct(cat.pctCap));
    return row.replace(/<a:tc[\s>][\s\S]*?<\/a:tc>/g, () => cells.shift() ?? "");
  });
  return xml.replace(tbl, rebuildTable(tbl, out));
}

function fillSlide6(xml: string, d: PptxFillData): string {
  const tbl = getTable(xml);
  if (!tbl) return xml;
  const rows = splitRows(tbl);
  // Row 1 Protected, 2 ASON, 3 Unprotected, 4 B/B + Terminated.
  const values = [
    String(d.protectedCount),
    String(d.asonProtected),
    String(d.passThroughUnprotected),
    fmtCap(d.backToBackCap + d.terminatedCap),
  ];
  const out = rows.map((row, ri) => {
    if (ri === 0 || ri > 4) return row;
    const cells = splitCells(row);
    if (cells.length < 2) return row;
    cells[0] = setFirstNumeric(cells[0], values[ri - 1]);
    if (ri === 4) cells[1] = setFirstNumeric(cells[1], `${d.restorationDays} `);
    let ci = 0;
    return row.replace(/<a:tc[\s>][\s\S]*?<\/a:tc>/g, () => cells[ci++] ?? "");
  });
  return xml.replace(tbl, rebuildTable(tbl, out));
}

function fillSlide11(xml: string, d: PptxFillData): string {
  const tbl = getTable(xml);
  if (!tbl) return xml;
  const rows = splitRows(tbl);
  if (rows.length < 2) return xml;
  const vendors: PptxEquipmentItem["vendor"][] = ["Huawei", "Nokia", "ZTE"];
  const byVendor = vendors.map((v) =>
    d.equipment
      .filter((e) => e.vendor === v)
      .sort((a, b) => b.count - a.count || a.shelfType.localeCompare(b.shelfType)),
  );
  const maxRows = Math.max(0, ...byVendor.map((l) => l.length));
  const templateRow = rows[rows.length - 1];
  const newRows: string[] = [];
  for (let r = 0; r < maxRows; r++) {
    const texts: string[] = [];
    for (const list of byVendor) {
      const item = list[r];
      texts.push(item ? item.shelfType : "", item ? String(item.count) : "");
    }
    let ci = 0;
    newRows.push(
      templateRow.replace(/<a:tc[\s>][\s\S]*?<\/a:tc>/g, (cell) =>
        setCellText(cell, texts[ci++] ?? ""),
      ),
    );
  }
  // Append the new rows before the closing </a:tbl> (replace() alone
  // cannot add rows — it only swaps existing matches).
  return xml.replace(tbl, tbl.replace(/<\/a:tbl>/, `${newRows.join("")}</a:tbl>`));
}

/** Fill the template and return the finished .pptx bytes. */
export async function generatePresentation(
  template: ArrayBuffer,
  d: PptxFillData,
): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(template);
  const bbTermCap = d.backToBackCap + d.terminatedCap;
  void bbTermCap;

  const edit = async (path: string, fn: (xml: string) => string) => {
    const file = zip.file(path);
    if (!file) return;
    const text = await file.async("string");
    zip.file(path, fn(text));
  };

  // 1. Replace the template station name everywhere (slides + SmartArt).
  if (d.templateStationName.trim() && d.stationName.trim()) {
    const oldName = d.templateStationName.trim();
    const variant = oldName.replace(/ة$/, "ه").replace(/ه$/, "ة");
    const names = [...new Set([oldName, variant])];
    for (const path of Object.keys(zip.files)) {
      if (!path.endsWith(".xml")) continue;
      const file = zip.file(path);
      if (!file) continue;
      let text = await file.async("string");
      let changed = false;
      for (const n of names) {
        if (text.includes(n)) {
          text = text.split(n).join(d.stationName.trim());
          changed = true;
        }
      }
      if (changed) zip.file(path, text);
    }
  }

  await edit("ppt/slides/slide3.xml", (x) => fillSlide3(x, d));
  await edit("ppt/slides/slide4.xml", (x) => fillSlide4(x, d));
  await edit("ppt/slides/slide6.xml", (x) => fillSlide6(x, d));
  await edit("ppt/slides/slide11.xml", (x) => fillSlide11(x, d));
  // Restoration days on slides 5 and 10 (single-run Arabic sentences).
  await edit("ppt/slides/slide5.xml", (x) =>
    x.replace(/خلال\s*\d+\s*يوم/, `خلال${d.restorationDays} يوم`),
  );
  await edit("ppt/slides/slide10.xml", (x) =>
    x.replace(/خلال\s*\(\d+\s*يوم\)/, `خلال (${d.restorationDays} يوم)`),
  );

  return zip.generateAsync({ type: "uint8array" });
}
