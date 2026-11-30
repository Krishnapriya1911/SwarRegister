# SwarRegister

**Your voice. Your work. All organised.** A voice-first fieldwork companion demo for the Scaler × Wispr Flow Hackathon 2026.

## Run locally

Requirements: Node.js 20 or newer.

```sh
npm install
npm run dev
```

Visit the local URL printed by Vite and choose **Explore live demo**. The synthetic Priya Sharma profile is intentionally available without external credentials.

## What works

- Responsive landing, how-it-works, privacy, login and demo access pages.
- Workspace with persisted, fictional beneficiaries, visits, tasks, notes and history.
- Assistant request routing to assignments, follow-ups, visits, registers and Sakhi learning.
- Wispr Flow-compatible text fields. Focus a note and invoke the shortcut configured in Wispr Flow. This project does not claim an official Wispr Flow API.
- Optional Web Speech API microphone input where the browser supports it and after explicit user action.
- Narration splitting into editable, review-first register rows. Unmatched names must be resolved before saving.
- Visit capture, explicit photo selection/camera input, preview, and local image storage (images are size limited).
- Genuine XLSX (SheetJS), CSV and PDF exports generated from saved records.
- Sakhi offline educational responses, language selection, and browser speech synthesis when an appropriate voice is installed.
- Assignment progress, charts, analytics and activity timeline.

## Architecture

Vite + React + TypeScript. Local persistence uses browser `localStorage` and is designed for a fully usable demo without API keys. Charts use Recharts; spreadsheet exports use ExcelJS; PDF exports use jsPDF. No backend or external AI request is made in the demo. The deterministic extraction engine preserves each narration chunk as an observation, matches names against the fictional directory, proposes only identifiable values, and requires human review before saving.

### Privacy limits

This prototype is not government-approved, medically certified, or intended for production health information. Demo names and IDs are fictional. Browser local storage is not encrypted and is limited to the current device/browser profile; clearing site data erases the records. Wispr Flow audio handling depends on the settings selected in Wispr Flow. Optional browser speech recognition depends on device/browser support and provider practices. The demo does not upload household photos to an AI service.

### Environment / deployment

There are no required secrets. Email sign-in is intentionally not simulated; the prototype uses clearly labelled demo access until a real identity provider is configured. `npm run build` creates a static `dist/` directory suitable for Vercel static hosting. See `.env.example` for optional future integration placeholders; the current demo does not consume them.

## Docker

```sh
docker compose up --build
```

Then open `http://localhost:4173`.

## Verification

`npm run check` runs the TypeScript project check. `npm run build` creates the production bundle. The XLSX export was round-trip checked by reopening a generated workbook and verifying a sample visit row. SPA deep links return the application shell.
