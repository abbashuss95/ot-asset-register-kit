# Changelog

## 0.2.0 (2027-01-01)

The OT Asset Inventory workbook replaces the old template as the kit's main file.

- New `kit/OT_Asset_Inventory_EN.xlsx` and `kit/OT_Asset_Inventory_AR.xlsx`: one workbook, filled in this order:
  Asset Inventory (26 columns built on the 14 high-priority attributes in CISA's *Foundations for OT Cybersecurity:
  Asset Inventory Guidance for Owners and Operators*, August 2025, Appendix A, with a completeness score and linked
  role → manufacturer → model drop-downs), Zones, Conduits, Summary, Action list and a Field Guide in English or
  Arabic. The sheets you fill in are in English in both files.
- 16 checks linked to OTCC-1:2022 (12 per asset, 4 per conduit). Dropped because the new layout has no column for
  them: P1 default passwords, R1 direct vendor remote access per device (K2 still covers conduits), B2 backup age,
  U1 open vulnerabilities.
- Removed sheets: Start, Dashboard, OTCC evidence, Checks, Asset types, Purdue model, Change log, Import
  pcap2inventory, Glossary. Settings (site, as-of date, review period) are now on Summary; the pcap2inventory import
  is done in the viewer page.
- Zones are referred to by name. Purdue levels now include L4 (Enterprise) and L5 (Internet / Cloud) separately.
- Both examples converted to the new columns; the factory example has its Field Guide in Arabic.
- The viewer page reads the new workbook and runs the same 16 checks.
- The removed `kit/ot-asset-register.xlsx` and the 0.1.0 files are kept in the `legacy-v0.1.0` branch.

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
