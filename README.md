# valuation

An equity valuation of Rightmove plc, presented as a website at valuation.chemerysov.dev. Built with Astro.

`src/data/valuation.json` holds the figures the site shows, written from the valuation workbook by `tools/export.py`. `pnpm build` also prints the PDFs and the preview image with Playwright's Chromium.

## Local

```
pnpm install
pnpm exec playwright install chromium    # once, for pnpm build
pnpm dev          # http://localhost:8017
pnpm build
pnpm preview      # http://localhost:8017, when the dev server is not running
pnpm export       # the figures, from the workbook
pnpm workbook     # the abridged workbook offered for download
```

## Deploy

```
./deploy.sh
```

The workflow builds the site and the image on GitHub, and the image runs on `eu1`. The shared steps are in `infrastructure/deploy/`.
