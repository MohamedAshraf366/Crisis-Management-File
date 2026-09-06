# Impacted Services Summary

A Vite + React + TypeScript app that turns a circuit-level "Impacted Services"
workbook (sheets named like `Terminated`, `Back to Back`, `Not_Protected`)
into a customer-impact summary, with drag-and-drop to move customers between
categories and an Excel export.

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
