# Training demo

`web/demo/` is a self-contained practice copy of the system, built from the real pages and scripts.
It runs the real Apps Script code in the browser against an in-memory practice workbook, so it
behaves exactly like the live system but touches nothing real. State lives in the visitor's browser
(`localStorage`, keys `ttwdemo.*`); the Reset button wipes it and the sample garage is rebuilt,
dated from today.

Rebuild after changing anything in `scripts/` or `web/`:

    node demo-src/build-demo.js

- `part1-runtime.js` fake Google runtime (sheets, properties, cache, lock, hashing, dates)
- `part2-seed.js`    sample garage: cars, a few weeks of daily syncs, finance history
- `part3-boot.js`    fetch routing to the in-browser scripts, banner, reset
- `seed-template.json` the garage template workbook (Config, Stages, Job Types…) used as the starting sheet
- `hub.html`         the start page with PINs and walkthroughs
