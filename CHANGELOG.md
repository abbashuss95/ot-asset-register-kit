# Changelog

## Unreleased

- New `inventory/` workbook in one file: an Asset Inventory sheet built on CISA's OT asset inventory guidance
  (August 2025, Appendix A), then Zones, Conduits, Summary and Action list with 16 checks linked to OTCC-1:2022.
  Two copies: Field Guide in English or in Arabic.

## 0.1.0 (2026-12-25)

First release.

- Excel template `kit/ot-asset-register.xlsx`: Start, Assets (28 columns, 1000 rows), Zones, Conduits, Dashboard with
  charts, Action list, OTCC evidence (18 controls with indicators), Checks, Asset types (26), Purdue model, Change log,
  Import pcap2inventory, Glossary (21 terms), About. English and Arabic throughout.
- 20 automatic checks (16 per asset, 4 per conduit), each linked to OTCC-1:2022 controls; results in English or Arabic.
- Two fictional examples: a water treatment plant (34 assets) and a bottling factory (31 assets), as workbooks and CSV.
- Offline viewer page `kit/ot-asset-register.html`: opens the workbook, a register CSV or pcap2inventory files; overview,
  zone diagram on the Purdue model, fix list, assets search, OTCC evidence; print to PDF; English and Arabic.
- Printing: the report and every workbook sheet keep a white margin on each page (checked by tests/check_pdf_margins.py);
  sheets print only their filled rows.
- Tests: every formula recalculated in LibreOffice and compared with the Python checks; the page's checks compared with
  Python in jsdom; real-browser checks in headless Chromium.
