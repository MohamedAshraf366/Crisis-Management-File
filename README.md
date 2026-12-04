# Crisis Management File

A Vite + React + TypeScript app that turns a Shelves Report and an
"Impacted Services" workbook into a filled-in Crisis Management
PowerPoint, using the user's own `.pptx` template.

## Inputs

- **Shelves Report** — `TETX077 - Shelves Report`. Uploaded once and saved
  in the browser (localStorage); replace or delete it any time.
- **PowerPoint template** — the crisis-management `.pptx` (e.g. the
  الغنيمية example). Uploaded once and saved in the browser the same way.
- **Impacted Services** — `TETX100 - Impacted Services (with Details)`.
  Uploaded every time; sheets `Terminated`, `Back to Back`,
  `Not_Protected`, `Protected`, `ASON_Protected` and `Summary`.

The station is identified by **Exchange + Governorate** (names repeat
across governorates, e.g. الغنيمية in Sohag vs Aswan).

## What it fills in the template

- Slide 3 stats: halls and devices/shelves from the Shelves Report,
  protected and affected services from the Impacted workbook. Rings
  ("عدد الحلقات") is a manual browser input — blank if left empty.
- Slide 4: impact cards and the per-customer table (counts, capacity in
  Gbps, impact %). Customers are auto-assigned by name and can be
  dragged between categories; unmatched customers sit in the Unassigned
  list. A Copy button above the table copies the whole table (TSV) for Excel.
- Slide 6: restoration table, with B/B + Terminated capacity calculated
  in Giga.
- Slide 11: equipment table (Huawei / Nokia / ZTE shelf type + count)
  from the Shelves Report.
- Slides 5, 6 and 10: restoration time — default 2 days, +1 day per
  extra 40 affected services (≤40 = 2 days, 80 = 3, 120 = 4).
- The template station name is replaced everywhere (including SmartArt)
  with the new station name. The export is named after the station,
  e.g. `الغنيمية.pptx`.

The original Impacted Services Excel summary export is still available
("Export summary"). The circuit impact summary (8 cards + totals) sits
at the very end, after the customer table.

Light mode only, in the project palette `#FCF6D9`, `#9CC6DB`,
`#CF4B00`, `#DDBA7D`. No footer.

## Run locally

```bash
npm install
npm run dev
```

## Build for production

```bash
npm run build
```

Output goes to `dist/`.

## Deploy to Vercel

**Option A — Vercel CLI**

```bash
npm i -g vercel
vercel
```

Follow the prompts. Vercel auto-detects this as a Vite project
(Build Command: `npm run build`, Output Directory: `dist`).

**Option B — Git + Vercel dashboard**

1. Push this folder to a GitHub/GitLab/Bitbucket repo.
2. On vercel.com, click **Add New → Project**, import the repo.
3. Framework preset: **Vite** (auto-detected). Leave build settings as
   default (`npm run build`, output `dist`).
4. Click **Deploy**.

No environment variables or backend are required — everything runs
client-side in the browser.

## Rebuild (2026-12-04)

The app was rewritten from scratch (`src/lib/parse.ts` for workbook
parsing, `src/lib/pptx.ts` for the PowerPoint generator, `src/App.tsx`
for the UI) to fix the bugs found in the user's exported `1.pptx`:

- Slide 6 numbers are replaced even when they sit inside a combined run
  such as `(8 circuits.)` or `(5 Giga .)` — the old code only replaced a
  purely-numeric run and left those values untouched.
- Slide 11 deletes all existing data rows first, then appends fresh
  equipment rows — the old code appended to the template's rows, so a
  re-used template kept stale equipment.
- `Edfa` / `ادفا` in the template text is replaced by the new station
  name, like the template station name is.
- Slide 5 writes `خلال {days} يوم` with a space after خلال.
- Slide 3 replaces only the value shape's run — the `عدد الحلقات` label
  can no longer be overwritten when the rings value shape has no run.

Verified end-to-end in Node against both real stations (الغنيمية and
نزلة عماره) with the real template, plus a synthetic template variant
with combined slide-6 runs and an empty rings value shape.
