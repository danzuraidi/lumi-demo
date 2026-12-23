# Lumi — Solar Sales Dashboard (Demo)

> **Live demo:** **https://danzuraidi.github.io/lumi-demo/**
>
> A browser-based sales & proposal tool for residential and commercial solar in the
> Malaysian market. This is a **fully sanitized demo** — all pricing, branding, and
> customer data are placeholders.

![Lumi proposal builder](docs/screenshot.png)

## Why I built this

I work in solar sales, not software. Quoting and proposals ate hours of manual work,
so I taught myself enough to build a tool that does it in minutes — bill in, costed
proposal out. Lumi is the result: a working application I designed, built, and use.
It's here as a demonstration of what I'll teach myself to build when a problem is
worth solving.

## What it does

Lumi runs the whole residential-and-commercial solar sales workflow in one screen —
**bill in → sized system → year-by-year projection → client-ready proposal and
quotation** — with every number computed in the browser.

- **TNB bill intake** — type the monthly bills or drop in the PDF bills; up to 12
  months for full seasonal coverage, charted so sizing is grounded in real usage.
- **Tariff-aware modelling** — Malaysian domestic (General / ToU) and non-domestic
  LV / MV / HV commercial tariffs, with the effective rate back-calculated from the
  full bill (energy, AFA, capacity, network, ST, KWTBB).
- **Financial projection** — year-by-year savings and payback with panel
  degradation, IBR tariff escalation, and NEM 3.0 / Solar ATAP export credit (1:1
  offset for residential, SMP for commercial), plus a CAPEX / outright-purchase view
  and cash vs. loan / hybrid financing scenarios.
- **Proposal builder** — residential and commercial modes assemble a client-ready
  deck (cover page, system sizing, roof layout, equipment, financials and audit
  tables) with an English / Bahasa Malaysia toggle, exportable as a slide deck.
- **Quotation generator** — a formatted A4 quotation with letterhead, scope-of-work
  and pricing tables, an auto-numbered reference ledger, and PDF / Word export.
- **Tax & carbon** — capital-allowance / incentive and CO₂-avoidance estimates.
- **Site intake & handover** — survey / technical intake and a work-completion
  handover form to carry a project from quote through to install.

> Links to external internal tools (e.g. the team CRM and handover sheet) are
> intentionally disabled in this public demo.

## Tech

- **Vanilla HTML / CSS / JavaScript — no framework, no build step.** The whole
  app is a single self-contained `index.html` — open it in any browser and it
  runs. Nothing is sent to a server; all calculations happen in the browser.
- **Charts, PDF and deck export** via Chart.js, html2canvas, jsPDF and
  PptxGenJS, loaded from their public CDNs.

## Project structure

```
index.html   the entire self-contained application (markup, styles, logic)
docs/         screenshots
```

## Running it

Open `index.html` in a browser — or just use the live demo linked above.

## Note

This is a demonstration build. Figures, tariffs shown, company names, and contact
details are illustrative placeholders and do not reflect any real pricing or client.
