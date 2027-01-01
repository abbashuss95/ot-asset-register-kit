<h1 align="center">ot-asset-register-kit</h1>

<p align="center">
  <b>A ready-made OT/ICS asset register in Excel, with Purdue levels, zones, criticality and 20 automatic checks linked to the Saudi NCA OTCC controls.</b><br>
  Excel template · two filled examples (water plant, factory) · offline viewer page · Arabic and English
</p>

<p align="center">
  <a href="https://github.com/abbashuss95/ot-asset-register-kit/actions/workflows/ci.yml"><img alt="ci" src="https://github.com/abbashuss95/ot-asset-register-kit/actions/workflows/ci.yml/badge.svg"></a>
  <a href="LICENSE"><img alt="Code: MIT" src="https://img.shields.io/badge/code-MIT-green"></a>
  <a href="LICENSE-DATA"><img alt="Template and data: CC BY 4.0" src="https://img.shields.io/badge/template%20%26%20data-CC%20BY%204.0-lightgrey"></a>
  <img alt="OTCC-1:2022" src="https://img.shields.io/badge/NCA-OTCC--1%3A2022-006C35">
  <img alt="No install" src="https://img.shields.io/badge/install-none-brightgreen">
</p>

<p align="center"><a href="README.ar.md">اقرأ بالعربي ←</a></p>

---

## Try it in 2 minutes (no install)

**Option A: the Excel template** (also works in LibreOffice and Google Sheets)

1. Download **[`kit/ot-asset-register.xlsx`](kit/ot-asset-register.xlsx)** (on that page, click the download icon).
2. **Start** sheet: type your site name. Leave the date empty to use today.
3. **Zones** sheet: list your network zones (for example "Z1 Basic control, levels 0 to 1").
4. **Assets** sheet: one row per device. Pick type, Purdue level, zone and criticality from the yellow drop-downs.
5. **Conduits** sheet: list the connections between zones.
6. Open **Dashboard** and **Action list**. They fill themselves in and show what to fix first.

Want to see a finished one first? Open **[`examples/water-plant.xlsx`](examples/water-plant.xlsx)** or **[`examples/factory.xlsx`](examples/factory.xlsx)**.

**Option B: the viewer page** (for a quick look, a report or a pcap2inventory capture)

1. Download **[`kit/ot-asset-register.html`](kit/ot-asset-register.html)** and double-click it. It runs in Chrome, Edge, Safari or Firefox, offline.
2. Click **Example: water plant**, or **Open register** and pick your filled `.xlsx` file.
3. Look at **Zone diagram** and **Fix list**, then **Print or save as PDF**.

Nothing is uploaded anywhere. The page reads the file inside your browser.

**Option C: the inventory workbook** (one file: fill in the inventory first, the assessment reads from it)

| File | Field Guide in |
|---|---|
| [`inventory/OT_Asset_Inventory_EN.xlsx`](inventory/OT_Asset_Inventory_EN.xlsx) | English |
| [`inventory/OT_Asset_Inventory_AR.xlsx`](inventory/OT_Asset_Inventory_AR.xlsx) | Arabic |

- **Asset Inventory:** 26 columns built on the 14 high-priority attributes in CISA's *Foundations for OT Cybersecurity:
  Asset Inventory Guidance for Owners and Operators* (13 August 2025, Appendix A), with a completeness score and linked
  drop-downs for role, manufacturer and model.
- **Zones** and **Conduits:** security zones (IEC 62443) with their Purdue levels, and the connections between them.
- **Summary** and **Action list:** 16 checks linked to OTCC-1:2022 controls run by themselves on every row, High
  criticality first.
- **Field Guide:** what each column and check means. The sheets you fill in are in English; pick the file whose Field
  Guide is in your language.

> Once this repository is public and GitHub Pages is turned on, the same page also runs online:
> **https://abbashuss95.github.io/ot-asset-register-kit/** (your file still stays in your browser).

<p align="center">
  <img src="docs/images/excel-dashboard.png" width="49%" alt="The Dashboard sheet of the water plant example: KPI tiles, assets by Purdue level, check results">
  <img src="docs/images/web-diagram.png" width="49%" alt="The viewer page draws the water plant's zones on the Purdue model; red dashed lines are conduits with issues">
</p>

> [!IMPORTANT]
> **Unofficial.** Not affiliated with or endorsed by the NCA. OTCC control IDs follow the NCA documents, but the
> titles are short summaries written for this kit, not the official text. The official Arabic OTCC document is
> binding. The examples are fictional sites.

## What is this, in plain words?

You cannot protect what you don't know you have. Every OT security program, and the NCA's **OTCC** controls
(2-1-1-1 to 2-1-1-5), starts with an **asset register**: a list of every controller, HMI, server and network device,
where it sits, who owns it and how critical it is.

Most teams build that list in a spreadsheet from scratch, and it ends up with free-text columns nobody can filter,
no link to the network design, and no way to see what is missing. This kit is that spreadsheet, already designed:

- **28 columns** chosen for OT, each with a short explanation in English and Arabic (click the header).
- **Drop-down lists** for type (26 OT asset types), Purdue level, zone, criticality, support status, remote access, backup.
- **Zones and conduits** sheets, so the register also documents your network segmentation.
- **20 checks** that run by themselves on every row, each linked to the OTCC control it helps with.
- A **Dashboard**, an **Action list** sorted by criticality, and an **OTCC evidence** sheet with indicators.
- An **Import** sheet that turns a [pcap2inventory](https://github.com/abbashuss95/pcap2inventory) capture into register rows.

## How it works

```mermaid
flowchart LR
    subgraph IN["Where the data comes from"]
      W["Walkdown with drawings"]
      M["Passive monitoring<br/>(Dragos, Nozomi, ...)"]
      P["pcap2inventory<br/>(a network capture)"]
      V["Vendor documents<br/>config exports"]
    end
    subgraph X["ot-asset-register.xlsx"]
      Z["Zones + Conduits"]
      A["Assets<br/>one row per device"]
      C{{"20 automatic checks"}}
    end
    subgraph OUT["What you get"]
      D["Dashboard"]
      L["Action list<br/>High criticality first"]
      O["OTCC evidence<br/>with indicators"]
      H["Viewer page<br/>zone diagram · PDF report"]
    end
    W --> A
    M --> A
    V --> A
    P -->|"Import sheet or viewer page"| A
    Z --> C
    A --> C
    C --> D
    C --> L
    C --> O
    X -->|"open the .xlsx"| H
```

## The workbook, sheet by sheet

| Sheet | What you do there |
|---|---|
| **Start** | Site name, OTCC facility level, review period (365 days) and backup period (180 days), language of check results (English or Arabic). Criticality definitions. |
| **Assets** | One row per device. Yellow columns are yours. Grey columns are calculated: zone name, OTCC controls for the type, next review date, number of issues, check results. |
| **Zones** | Zone ID, name, the Purdue levels it covers, whether it is a safety (SIS) zone, optional target security level. Counts assets per zone. |
| **Conduits** | Each allowed connection between two zones: protocols, purpose, how it is controlled (firewall, DMZ, jump host, data diode), remote access. |
| **Dashboard** | Totals, assets by Purdue level and criticality, check results, assets by type, two charts, and the top 10 to fix. |
| **Action list** | Every asset with at least one issue, High criticality first. |
| **OTCC** | 18 OTCC controls the register supports, how it supports each one, and an indicator (for example "% of assets with an owner"). |
| **Checks** | What each check looks for, why, and how to fix it, in both languages. |
| **Asset types** | The 26 types in the drop-down, with their usual Purdue level and the OTCC controls that matter most for them. |
| **Purdue model** | The levels 0 to 5 (and 3.5, the DMZ) in plain words. |
| **Change log** | Who changed what in the register, and under which change request. |
| **Import pcap2inventory** | Paste pcap2inventory's `assets.csv`; copy the converted rows into Assets. |
| **Glossary** | 21 terms (PLC, SIS, conduit, DMZ, walkdown...) explained in English and Arabic. |

<p align="center">
  <img src="docs/images/excel-assets.png" width="80%" alt="Assets sheet of the water plant example, with check results in the grey columns on the right">
</p>
<p align="center"><i>Assets sheet (some columns hidden for the picture). Rows with issues are marked in red, with the check results on the right.</i></p>

## The 20 checks

Each check runs on every asset (or conduit) that is not marked *Decommissioned*. The code shows up in the
**Check results** column, in English or Arabic (choose on the Start sheet).

| Code | Finds | OTCC |
|---|---|---|
| D1 | Asset ID, name, type, Purdue level or zone is empty | 2-1-1-1 |
| D2 | The same asset ID on two rows | 2-1-1-1 |
| D3 | The same IP address on two rows | 2-1-1-1 |
| O1 | No owner | 2-1-1-4 |
| C1 | No criticality | 2-1-1-5 |
| V1 | Not verified within the review period | 2-1-1-1 |
| S1 | Vendor support has ended | 2-3-1-3, 1-3-1-6 |
| P1 | Default passwords not changed | 2-2-1-3 |
| R1 | Direct vendor remote access, not through a jump host with MFA | 2-2-1-7, 2-4-1-10 |
| B1 | Holds a program or configuration but has no offline backup | 2-8-1-1, 2-8-1-2 |
| B2 | Offline backup older than the backup period | 2-8-1-3 |
| L1 | Logs not collected | 2-11-1-1 |
| U1 | Open critical or high vulnerabilities | 2-9-1-2 |
| Z1 | Asset's Purdue level is outside its zone's levels | 2-4-1-2 |
| Z2 | Safety (SIS) controller outside a SIS zone | 2-4-1-3 |
| Z3 | Zone not defined on the Zones sheet | 2-4-1-1 |
| K1 | Conduit skips Purdue levels with no firewall, DMZ or jump host | 2-4-1-2 |
| K2 | Remote access over a conduit without a jump host | 2-2-1-7, 2-4-1-10 |
| K3 | Conduit with no documented purpose | 2-4-1-6 |
| K4 | An OT zone (level 3 or lower) connects to the internet (level 5) | 2-4-1-1, 2-4-1-7 |

```mermaid
flowchart LR
    subgraph AM["OTCC 2-1 Asset management"]
      a1["D1 D2 D3 V1 → 2-1-1-1 inventory"]
      a2["O1 → 2-1-1-4 owners"]
      a3["C1 → 2-1-1-5 criticality"]
    end
    subgraph NS["OTCC 2-4 Network security"]
      n1["Z1 K1 → 2-4-1-2 zones by level"]
      n2["Z2 → 2-4-1-3 SIS separated"]
      n3["Z3 K4 → 2-4-1-1 OT separated"]
      n4["K3 → 2-4-1-6 minimal connections"]
    end
    subgraph OT["Other OTCC areas"]
      o1["P1 R1 K2 → 2-2 access"]
      o2["S1 → 2-3-1-3 patching"]
      o3["B1 B2 → 2-8 backup"]
      o4["U1 → 2-9 vulnerabilities"]
      o5["L1 → 2-11 logging"]
    end
```

## Example results (no need to run anything)

Both examples are fictional sites made to show every check at least once. The numbers below are what the files
really produce; the tests check that they stay true.

<!-- water-plant: 34 assets, 16 with issues, 8 high with issues -->
<!-- factory: 31 assets, 14 with issues, 5 high with issues -->

| | Water treatment plant | Bottling factory |
|---|---:|---:|
| Assets in the register (plus decommissioned) | 34 (+1) | 31 |
| Zones / conduits | 8 / 8 | 9 / 9 |
| Assets with at least one issue | 16 | 14 |
| High criticality assets with issues | 8 of 20 | 5 of 15 |
| Basic data complete | 94% | 97% |
| Verified within the review period | 94% | 100% |
| Rows from automatic sources (OTCC 2-1-1-2) | 71% | 90% |
| Check results language | English | Arabic |

**Water plant: the first five rows of the Action list**

| Asset | Criticality | Check results |
|---|---|---|
| PLC-FLT-01 (filter PLC) | High | B2 Backup is old; U1 Open critical/high vulnerabilities |
| PLC-CHM-01 (chemical dosing PLC) | High | O1 No owner |
| VFD-HLP-02 (high-lift pump drive) | High | B1 No offline backup |
| SIS-SCR-01 (chlorine scrubber SIS) | High | L1 Logs not collected; Z2 Safety system outside a safety zone |
| SCADA-02 (standby SCADA server) | High | B1 No offline backup |

On the zone diagram the water plant shows two red conduits: **C7**, where the RTU vendor logs in to the well
routers straight from the internet (K1, K2, K4), and **C8**, an RDP path from an office laptop to the engineering
workstation that nobody has claimed (K1, K3).

<p align="center">
  <img src="docs/images/excel-action-list.png" width="80%" alt="Action list sheet of the water plant example">
</p>

<p align="center">
  <img src="docs/images/web-overview.png" width="49%" alt="Viewer page overview for the water plant">
  <img src="docs/images/web-fix-list.png" width="49%" alt="Viewer page fix list for the water plant">
</p>

The printed reports made by the viewer page: [`examples/water-plant-report.pdf`](examples/water-plant-report.pdf) (English) and [`examples/factory-report-ar.pdf`](examples/factory-report-ar.pdf) (Arabic).

### In Arabic

The factory example has its check results in Arabic, and the viewer page switches fully to Arabic (right to left),
also on a phone.

<p align="center">
  <img src="docs/images/excel-assets-ar.png" width="55%" alt="Assets sheet of the factory example with check results in Arabic">
  <img src="docs/images/web-mobile-ar.png" width="22%" alt="Viewer page in Arabic on a phone">
  <img src="docs/images/web-mobile-ar-fix.png" width="22%" alt="Fix list in Arabic on a phone">
</p>

## Fill it automatically from a network capture (pcap2inventory)

[pcap2inventory](https://github.com/abbashuss95/pcap2inventory) reads a capture of OT network traffic and lists the
devices it sees, with a suggested type, Purdue level and zone. Two ways to bring that into the register:

```mermaid
flowchart LR
    pcap["capture.pcap"] --> p2i["pcap2inventory"]
    p2i --> csv["assets.csv<br/>zones.csv · conduits.csv"]
    csv -->|"paste into"| imp["Import pcap2inventory sheet"]
    csv -->|"open in"| page["viewer page"]
    imp -->|"copy, paste values"| reg["Assets sheet"]
    page -->|"Download assets CSV"| reg
    reg --> you["You add owner, criticality,<br/>backup, support status"]
```

1. **In Excel:** open `assets.csv`, copy everything, paste it at cell **A6** of the **Import pcap2inventory** sheet.
   The block starting at **AC7** is now in register format; copy it and use *Paste special → Values* on the Assets sheet.
2. **In the viewer page:** click **Open register** and pick `assets.csv` (and `zones.csv` and `conduits.csv` if you
   have them). You see the zone diagram right away; **Download assets CSV** gives you rows to paste into the template.

A capture can't tell you the owner, criticality, backups or support status, so checks O1, C1 and B1 show up until
you fill those in. That is expected: the capture finds the devices, people add what only people know.

<p align="center">
  <img src="docs/images/excel-import.png" width="80%" alt="Import sheet: pcap2inventory rows converted to register columns">
</p>

## Who is it for?

| You are | Start with | You get |
|---|---|---|
| New to OT security | The water plant example and the viewer page | A guided look at what a good register contains and what the checks find |
| OT or control systems engineer | The template | A register your team can keep up to date, with drop-downs instead of free text |
| GRC, compliance, internal audit | The OTCC sheet and the Action list | Evidence for OTCC 2-1 and a prioritized list of gaps |
| Consultant | One template per site | A consistent, bilingual deliverable your client can keep using |

## Step by step: your first register in an afternoon

1. **Collect what exists:** network drawings, the SCADA tag server's device list, firewall rules, vendor manuals, a
   monitoring tool's asset list if you have one.
2. **Zones first:** on the Zones sheet, write one row per network segment (look at the firewall interfaces and VLANs).
   Give each its Purdue levels. Mark safety system networks as *SIS zone = Yes*.
3. **Big things next:** controllers (PLC, RTU, DCS, SIS), HMIs, SCADA servers, engineering workstations, historians,
   firewalls and switches. Leave field instruments for later.
4. **Ask operations** for owner and criticality. Use roles, not personal names, if the file will be shared.
5. **Walk the site** with the list. Mark what you checked with today's date in *Last verified*; add what you find
   (serial devices, cellular modems, forgotten laptops).
6. **Conduits:** for each firewall rule set between zones, write one conduit with its purpose.
7. **Read the Action list** with the owners and agree what to fix. Repeat the review each year (or as set on Start).

More detail, including how to rate criticality and what to do with an unknown device: **[docs/how-to-build-your-register.md](docs/how-to-build-your-register.md)**.

## FAQ

**Excel says "Protected View" or shows 0 everywhere.** Click *Enable Editing*. Excel recalculates when editing is on.

**Does it work in Google Sheets?** It should: *File → Import → Upload*, then *Replace spreadsheet*. It only uses common
functions (IF, COUNTIFS, INDEX, MATCH, SMALL), but it has not been tested in Google Sheets yet.

**Can I add columns?** Yes. Add them after *Check results* on the Assets sheet. If you insert them in the middle,
Excel keeps the formulas right, but the Import sheet's converted block will no longer line up with your columns.

**More than 1000 assets?** The sheets have room for 1000 assets, 100 zones and 200 conduits. For more, use one
workbook per site, or ask in an issue.

**Is a full register sensitive?** Yes. It is a map of your site for an attacker too. Keep it where access is
limited and backed up (OTCC 2-1-1-3), and don't upload a real one anywhere public.

## What's inside

| Path | What it is |
|---|---|
| [`kit/ot-asset-register.xlsx`](kit/ot-asset-register.xlsx) | The empty template |
| [`inventory/`](inventory) | The inventory workbook (CISA fields first, then zones, conduits and checks), with the Field Guide in English or Arabic |
| [`kit/ot-asset-register.html`](kit/ot-asset-register.html) | The offline viewer page (one file, no libraries) |
| [`kit/ot-asset-register-template.csv`](kit/ot-asset-register-template.csv) | Just the column headers, for other tools |
| [`examples/`](examples) | Water plant and factory: workbook, assets CSV, source YAML, and the water plant PDF report |
| [`data/`](data) | Columns, lists, checks, asset types, glossary (YAML). OTCC titles copied from [otcc-mapping](https://github.com/abbashuss95/otcc-mapping) |
| [`tools/`](tools) | The Python that builds every file above from `data/` and the checks in Python |
| [`tests/`](tests) | Tests: data, workbook, the viewer page in Node, and every formula recalculated in LibreOffice |
| [`docs/`](docs) | The guide and the pictures in this page |

## For developers

The template, the examples and the viewer page are all generated from `data/*.yaml` and `examples/*.yaml`, so a change
in one place reaches every file. The checks are written three times (Excel formulas, Python, JavaScript); the tests make
sure all three give the same answer on every example row.

```bash
pip install -r requirements-dev.txt
npm ci                                  # only for the viewer page tests
python tools/build_kit.py               # rebuild kit/ and examples/
pytest -q                               # data, workbook, CSV, page (jsdom)
python tests/check_with_libreoffice.py  # recalculates all 56,991 formulas per workbook in LibreOffice
python tests/check_pdf_margins.py       # no printed page has text cut at an edge (needs poppler)
```

How it was tested: LibreOffice recalculation of every formula in the template and both examples matches the values
calculated in Python; the pcap2inventory import formulas match the Python converter; the viewer page was run in a real
headless Chromium (desktop and a 390 px phone, English and Arabic, file upload, search, print to PDF) with no errors.
Not tested yet: Microsoft Excel itself, Google Sheets, Safari and Firefox, a real phone.

## Related projects

- [otcc-mapping](https://github.com/abbashuss95/otcc-mapping): OTCC controls mapped to IEC 62443, NIST and more (the source of the OTCC titles here).
- [otcc-assessment-kit](https://github.com/abbashuss95/otcc-assessment-kit): self-assess a facility against all 169 OTCC controls.
- [pcap2inventory](https://github.com/abbashuss95/pcap2inventory): build an asset inventory from a network capture.

## License

Code: [MIT](LICENSE). Template, data, texts and pictures: [CC BY 4.0](LICENSE-DATA), attribution
"ot-asset-register-kit by Abbas Alhamed". OTCC control IDs and structure belong to the NCA.
