# OVAL — Financial Dashboard for Filipino Sellers

OVAL is an AI-powered financial dashboard built for small online sellers in the Philippines who've outgrown spreadsheets but don't need full accounting software.

## Features

- **P&L Dashboard** — See your real profit after platform fees, refunds, ad spend, and expenses
- **Built-in Spreadsheets** — Track sales and expenses inside the app. Upload CSV/XLSX or enter manually
- **AI Business Coach** — Powered by Claude. Diagnoses problems, references your actual data, gives multiple action plans
- **Monthly Comparison** — Track month-over-month trends across all metrics
- **Customer Geography** — (Coming soon) See where your buyers actually ship to
- **7 Business Layouts** — Online sellers, retail, F&B, freelancers, services, appointments, subscriptions

## Tech Stack

- React + Vite
- Recharts (charts)
- Claude API (AI Coach)
- PapaParse + SheetJS (CSV/XLSX import)

## Getting Started

```bash
npm install
npm run dev
```

Open [http://localhost:5173](http://localhost:5173)

## AI Coach Setup

The AI Coach requires a Claude API key. Go to **Settings → AI Coach API Key** and paste your key from [console.anthropic.com](https://console.anthropic.com/).

## Deploy to Vercel

1. Push this repo to GitHub
2. Go to [vercel.com](https://vercel.com) → New Project → Import this repo
3. Click Deploy — done

## Prototype Status

This is a working prototype with real financial data from a test user (June 2026). It demonstrates the full product concept including dashboard, spreadsheets, AI coaching, tier gating, and landing page.

## License

Private — All rights reserved.
