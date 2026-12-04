import JSZip from "jszip";

// ---------------------------------------------------------------------------
// PowerPoint generation: fill the user's own template (upload.pptx) by
// editing its slide XML in the browser. Pure string surgery on the XML
// (no DOMParser) so the same code also runs in Node for testing.
//
// Fixes vs the previous port (all proven against the user's exported 1.pptx):
//  1. Slide 6 numbers are replaced even when they sit INSIDE a combined run
//     like "(8 circuits.)" or "(5 Giga .)" — the old code only replaced a
//     purely-numeric <a:t> run and left those untouched.
//  2. Slide 11 equipment table is filled ONLY when the user turns the
//     "Fill slide 11 equipment table" toggle ON (default OFF). When OFF,
//     slide 11 is left exactly as it is in the original template file —
//     no rows filled, added or deleted, no text changed. When ON, all
//     existing data rows are deleted first, then fresh rows are appended
//     from the computed equipment, so a re-used template keeps no stale
//     equipment rows.
//  3. "Edfa" (and "ادفا") in the template text is replaced by the new
//     station name, like the template station name is.
//  4. Slide 5 writes "خلال {days} يوم" WITH a space after خلال.
//  5. Slide 3 replaces only the VALUE shape's run — never the label shape:
//     the old code searched for the first <a:t> after the shape name, which
//     clobbered the "عدد الحلقات" label when the value shape had no run.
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
  /** New station name, e.g. نزلة عماره — also the export file name. */
  stationName: string;
  /** Station name as it appears inside the template, e.g. الغنيمية. */
  templateStationName: string;
  halls: number;
  /** Manual input; the app defaults it to "0" (empty field exports as "0"). */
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
  /** Fill the slide-11 equipment table. Default false (toggle OFF): when
   *  false, slide 11 is left byte-identical to the template. */
  fillSlide11: boolean;
  restorationDays: number;
}

const esc = (s: string) =>
  s
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;");

const NUM_RUN = /^\s*\d+(?:\.\d+)?\s*$/;

/**
 * Set the value of the shape named `name` (e.g. "TextBox 27") on a slide.
 * The replacement is BOUNDED to that shape's own <p:sp> element: only a
 * run inside the shape that is purely numeric (or empty) is replaced, so a
 * neighbouring label shape (e.g. "عدد الحلقات" in TextBox 28) can never be
 * touched. If the shape has no numeric/empty run and the value is non-empty,
 * a run is inserted into its first paragraph instead of reaching into the
 * next shape.
 */
function setShapeText(xml: string, name: string, value: string): string {
  const marker = `name="${name}"`;
  const markerAt = xml.indexOf(marker);
  if (markerAt === -1) return xml;
  // Find the <p:sp> element that contains this marker.
  const spStart = xml.lastIndexOf("<p:sp>", markerAt);
  const spEnd = xml.indexOf("</p:sp>", markerAt);
  if (spStart === -1 || spEnd === -1) return xml;
  const block = xml.slice(spStart, spEnd + "</p:sp>".length);
  let replaced = false;
  const newBlock = block.replace(/<a:t>([\s\S]*?)<\/a:t>/g, (m, text: string) => {
    if (!replaced && (NUM_RUN.test(text) || text === "")) {
      replaced = true;
      return `<a:t>${esc(value)}</a:t>`;
    }
    return m;
  });
  if (replaced) return xml.slice(0, spStart) + newBlock + xml.slice(spEnd + "</p:sp>".length);
  if (value === "") return xml;
  // No numeric/empty run in the shape: insert a run into its first paragraph.
  const pAt = block.search(/<a:p>/);
  if (pAt === -1) return xml;
  const afterP = pAt + "<a:p>".length;
  const pPr = block.slice(afterP).match(/^<a:pPr[^>]*\/>/);
  const insertAt = afterP + (pPr ? pPr[0].length : 0);
  const run = `<a:r><a:rPr lang="en-US" dirty="0"/><a:t>${esc(value)}</a:t></a:r>`;
  const fixed = block.slice(0, insertAt) + run + block.slice(insertAt);
  return xml.slice(0, spStart) + fixed + xml.slice(spEnd + "</p:sp>".length);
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

/**
 * Replace the FIRST number occurring anywhere in a table cell's runs with
 * `value`, keeping the surrounding text. Handles both a standalone numeric
 * run ("8") and a combined run ("(8 circuits.)" -> "(13 circuits.)",
 * "(5 Giga .)" -> "(1 Giga .)").
 */
function setFirstNumber(cellXml: string, value: string): string {
  let done = false;
  return cellXml.replace(/<a:t>([\s\S]*?)<\/a:t>/g, (m, text: string) => {
    if (done || !/\d/.test(text)) return m;
    done = true;
    return `<a:t>${esc(text.replace(/\d+(?:\.\d+)?/, value))}</a:t>`;
  });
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
    cells[0] = setFirstNumber(cells[0], values[ri - 1]);
    if (ri === 4) cells[1] = setFirstNumber(cells[1], String(d.restorationDays));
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
  // Keep ONLY the two header rows — delete every existing data row first,
  // otherwise a re-used template keeps stale equipment rows.
  const headerRows = rows.slice(0, 2);
  const templateRow = rows[rows.length - 1];
  const vendors: PptxEquipmentItem["vendor"][] = ["Huawei", "Nokia", "ZTE"];
  const byVendor = vendors.map((v) =>
    d.equipment
      .filter((e) => e.vendor === v)
      .sort((a, b) => b.count - a.count || a.shelfType.localeCompare(b.shelfType)),
  );
  const maxRows = Math.max(0, ...byVendor.map((l) => l.length));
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
  // Rebuild the table: keep the <a:tblPr>/<a:tblGrid> head, then the header
  // rows and the fresh data rows — no old data rows survive.
  const gridEnd = tbl.indexOf("</a:tblGrid>");
  const head =
    gridEnd !== -1 ? tbl.slice(0, gridEnd + "</a:tblGrid>".length) : tbl.slice(0, tbl.indexOf("<a:tr"));
  return xml.replace(tbl, `${head}${headerRows.join("")}${newRows.join("")}</a:tbl>`);
}

/** Fill the template and return the finished .pptx bytes. */
export async function generatePresentation(
  template: ArrayBuffer,
  d: PptxFillData,
): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(template);

  const edit = async (path: string, fn: (xml: string) => string) => {
    const file = zip.file(path);
    if (!file) return;
    const text = await file.async("string");
    zip.file(path, fn(text));
  };

  // 1. Replace the template station name everywhere (slides + SmartArt).
  // "Edfa" / "ادفا" appear in the template's slide-6 text ("rings doesn't
  // contain Edfa", "away from Edfa Site") and are replaced by the new
  // station name as well.
  if (d.templateStationName.trim() && d.stationName.trim()) {
    const oldName = d.templateStationName.trim();
    const variant = oldName.replace(/ة$/, "ه").replace(/ه$/, "ة");
    const names = [...new Set([oldName, variant, "Edfa", "ادفا"])];
    for (const path of Object.keys(zip.files)) {
      // Slide 11 stays exactly as it is in the original template file
      // unless the user turned the slide-11 toggle ON.
      if (path === "ppt/slides/slide11.xml" && !d.fillSlide11) continue;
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
  // Slide 11 equipment table: only when the user turned the toggle ON
  // (default OFF — slide 11 then stays exactly as in the template).
  if (d.fillSlide11) {
    await edit("ppt/slides/slide11.xml", (x) => fillSlide11(x, d));
  }
  // Restoration days on slides 5 and 10 — with a space after خلال.
  await edit("ppt/slides/slide5.xml", (x) =>
    x.replace(/خلال\s*\d+\s*يوم/, `خلال ${d.restorationDays} يوم`),
  );
  await edit("ppt/slides/slide10.xml", (x) =>
    x.replace(/خلال\s*\(\d+\s*يوم\)/, `خلال (${d.restorationDays} يوم)`),
  );

  return zip.generateAsync({ type: "uint8array" });
}
