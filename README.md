# Cell Tidy

Excel task pane add-in: text cleanup, preview, duplicate warnings, formula/number preservation, guarded apply/undo and local JSON reports.

## Run and verify

`python3 -m http.server 8784` then open http://localhost:8784 and choose Try local demo.

`node core.test.mjs` runs engine checks. Load manifest.xml in Excel for real host testing. The hosted origin is https://tanphuccgl.github.io/cell-tidy/. Office.js comes from Microsoft’s official CDN. No workbook data is sent to the publisher.

## Release status

Development version. Local browser demo, core checks and Microsoft Office manifest validation passed. Actual Excel host testing and Office Store enrollment are still required. Not submitted or certified. This version has no paid features.
