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

Lumi turns a customer's electricity bill into a complete, costed solar proposal in
one screen:

- **TNB bill intake** — enter or drop in monthly bills to drive the model.
- **Tariff-aware calculations** — supports Malaysian commercial tariff structures
  (LV / MV / HV — General) alongside residential.
- **Proposal & quotation generation** — sizing, savings, and payback rendered into a
  client-ready proposal with cover page, roof layout, equipment, and audit tables.
- **Financing scenarios** — compare cash vs. loan / hybrid financing options.
- **Consumption analysis** — charts usage so system sizing is grounded in real data.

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
