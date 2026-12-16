# valuation

An equity valuation of Rightmove plc, presented as a website. Built with Astro.

`src/data/valuation.json` holds the figures the site shows, written from the valuation workbook by `tools/export.py`.

```
pnpm install
pnpm dev          # http://localhost:8017
pnpm build
pnpm preview      # http://localhost:8017, when the dev server is not running
pnpm export path/to/rightmove_valuation.xlsx
```
