<h1 align="center">ot-asset-register-kit</h1>

<p align="center">
  <b>An OT/ICS asset inventory workbook in Excel, built on CISA's 2025 asset inventory guidance, with zones, conduits and 20 automatic checks linked to the Saudi NCA OTCC controls.</b><br>
  One workbook (Field Guide in English or Arabic) · two filled examples (water plant, factory) · offline viewer page
</p>

<p align="center">
  <a href="https://github.com/abbashuss95/ot-asset-register-kit/actions/workflows/ci.yml"><img alt="ci" src="https://github.com/abbashuss95/ot-asset-register-kit/actions/workflows/ci.yml/badge.svg"></a>
  <a href="LICENSE"><img alt="Code: MIT" src="https://img.shields.io/badge/code-MIT-green"></a>
  <a href="LICENSE-DATA"><img alt="Workbook and data: CC BY 4.0" src="https://img.shields.io/badge/workbook%20%26%20data-CC%20BY%204.0-lightgrey"></a>
  <img alt="CISA OT asset inventory guidance 2025" src="https://img.shields.io/badge/CISA-OT%20asset%20inventory%202025-1f3864">
  <img alt="OTCC-1:2022" src="https://img.shields.io/badge/NCA-OTCC--1%3A2022-006C35">
</p>

<p align="center"><a href="README.ar.md">اقرأ بالعربي ←</a></p>

---

## Try it in 2 minutes

**Option A: the workbook** (Excel; also opens in LibreOffice)

1. Download the workbook with the Field Guide in your language (on the file's page, click the download icon):

   | File | Field Guide in |
   |---|---|
   | **[`kit/OT_Asset_Inventory_EN.xlsx`](kit/OT_Asset_Inventory_EN.xlsx)** | English |
   | **[`kit/OT_Asset_Inventory_AR.xlsx`](kit/OT_Asset_Inventory_AR.xlsx)** | Arabic |

   The sheets you fill in are the same in both files, in English. Only the Field Guide sheet changes language.
2. **Asset Inventory** (the first sheet): delete the example rows, then add one row per device from row 5. Pick
   Asset Role / Type first, then Manufacturer and Model: the lists narrow down to match. Red headers are CISA's
   high-priority fields, and a red-header cell left empty turns pink.
3. **Zones:** one row per security zone, with its lowest and highest Purdue level. These names fill the Security
   Zone drop-down on Asset Inventory.
4. **Conduits:** one row per connection between two zones, with its purpose and path (firewall, DMZ, jump host...).
5. **Summary:** type your site name. Leave the as-of date empty to use today; the review period is 180 days unless
   you change it.
6. Read **Summary** and **Action list**. They fill themselves in and show what to fix first, High criticality first.

Want to see a finished one first? Open **[`examples/water-plant.xlsx`](examples/water-plant.xlsx)** (Field Guide in
English) or **[`examples/factory.xlsx`](examples/factory.xlsx)** (Field Guide in Arabic).

**Option B: the viewer page** (a zone diagram, a fix list and a printable report)

1. Open **https://abbashuss95.github.io/ot-asset-register-kit/**, or download
   **[`kit/ot-asset-register.html`](kit/ot-asset-register.html)** and double-click it to use it offline.
2. Click **Example: water plant**, or **Open register** and pick your filled workbook.
3. Look at **Zone diagram** and **Fix list**, then **Print or save as PDF**.

Nothing is uploaded anywhere. The page reads the file inside your browser.

<p align="center">
  <img src="docs/images/excel-summary.png" width="49%" alt="The Summary sheet of the water plant example: settings, key metrics and the result of each check">
  <img src="docs/images/web-diagram.png" width="49%" alt="The viewer page draws the water plant's zones on the Purdue model; red dashed lines are conduits with issues">
</p>

> [!IMPORTANT]
> **Unofficial.** Not affiliated with or endorsed by CISA or the NCA. The columns follow CISA's published guidance.
> OTCC control IDs follow the NCA documents, but the titles are short summaries written for this kit, not the
> official text. The official Arabic OTCC document is binding. The examples are fictional sites.

## What is this, in plain words?

You cannot protect what you don't know you have. Every OT security program, and the NCA's **OTCC** controls
(2-1-1-1 to 2-1-1-5), starts with an **asset inventory**: a list of every controller, HMI, server and network device,
where it sits, who owns it and how critical it is.

In August 2025 CISA and its partners published *Foundations for OT Cybersecurity: Asset Inventory Guidance for
Owners and Operators*. Its Appendix A lists the attributes worth recording for each asset and marks 14 of them as
high priority. This workbook is built on that list:

- **30 columns**: the 14 high-priority attributes, the useful medium and low ones, Purdue Level and Security Zone as
  two separate columns, four security columns for the checks (last backup date, default password, remote access,
  open vulnerabilities), and tracking fields (status, discovery source, last verified, completeness).
- **Linked drop-downs**: 28 device roles, then only the manufacturers of that role, then only that manufacturer's
  models. The lists are on hidden sheets you can extend.
- **Zones and Conduits** sheets, so the inventory also documents your network segmentation (IEC 62443).
- **20 checks** that run by themselves on every row, each linked to the OTCC control it helps with.
- A **Summary** and an **Action list** sorted by criticality, both protected (without a password) so the formulas are
  not typed over by mistake.
- A **Field Guide** sheet that explains every column, every check and the order to work in, in English or Arabic.

## How it works

```mermaid
flowchart LR
    subgraph IN["Where the data comes from"]
      W["Walkdown with drawings"]
      M["Passive monitoring<br/>(Dragos, Nozomi, ...)"]
      P["pcap2inventory<br/>(a network capture)"]
      V["Vendor documents<br/>config exports"]
    end
    subgraph X["OT_Asset_Inventory_EN / _AR.xlsx"]
      A["Asset Inventory<br/>one row per device"]
      Z["Zones + Conduits"]
      C{{"20 automatic checks"}}
    end
    subgraph OUT["What you get"]
      S["Summary"]
      L["Action list<br/>High criticality first"]
      H["Viewer page<br/>zone diagram · PDF report"]
    end
    W --> A
    M --> A
    V --> A
    P -->|"viewer page: Download assets CSV"| A
    A --> C
    Z --> C
    C --> S
    C --> L
    X -->|"open the .xlsx"| H
```

## The workbook, sheet by sheet

Navy tabs are for you to fill in. Grey tabs fill themselves in.

| Sheet | What you do there |
|---|---|
| **Asset Inventory** | One row per device, from row 5 (room for 1000). On the right, calculated for you: Completeness %, the number of issues and the check results. |
| **Zones** | Zone name, lowest and highest Purdue level, SIS zone (Yes/No), purpose, optional target security level, owner. Counts the assets, the High criticality assets and the assets with issues in each zone. |
| **Conduits** | Each connection between two zones: protocols, purpose, path (firewall, DMZ, jump host, data diode...), remote access. Shows the issues of each conduit. |
| **Summary** | Settings (site, as-of date, review period, backup period) and the key numbers: assets in scope, average completeness, assets with issues, High criticality assets with no logging or no backup, and how many rows fail each check, with its OTCC controls. |
| **Action list** | Every in-scope asset with at least one issue, High criticality first. |
| **Field Guide** | What each column means and what to write, the zone and conduit fields, every check and how to fix it, and practical tips. English or Arabic, depending on the file. |
| *Lists, Cat_RM, Cat_MM* | Hidden. The drop-down values and the role → manufacturer → model catalogue. Right-click any tab and choose *Unhide* to extend them. |

<p align="center">
  <img src="docs/images/excel-assets.png" width="90%" alt="Asset Inventory sheet of the water plant example, with the number of issues and the check results on the right">
</p>
<p align="center"><i>Asset Inventory (some columns hidden for the picture). The number of issues and the check results are on the right.</i></p>

<p align="center">
  <img src="docs/images/excel-zones.png" width="90%" alt="Zones sheet of the water plant example">
</p>

## The 30 columns

The colour of each header shows its priority in CISA's Appendix A. The purple Security columns are not in CISA's
table; they feed checks B2, P1, R1 and U1, and an empty one raises no check (except Last Backup Date when a backup is
recorded).

| Priority | Columns |
|---|---|
| **High** (red, CISA's 14) | Asset ID, Hostname, Asset Role / Type, Manufacturer, Model, Operating System, IP Address, MAC Address, Protocols, Ports / Services, Criticality, Physical Location, User Accounts, Logging |
| **Medium** (amber) | Firmware / SW Version, VLAN, Owner / Department, Backup |
| **Taxonomy** (navy) | Purdue Level, Security Zone (IEC 62443) |
| **Security** (purple) | Last Backup Date, Default Password Changed, Remote Access, Open Vulns (Critical/High) |
| **Low** (green) | Serial Number, Notes |
| **Tracking** (green) | Status, Discovery Source, Last Verified |
| **Auto** (grey) | Completeness %: how many of the 14 high-priority fields are filled and not "Unknown" |

## The 20 checks

Each check runs on every asset (or conduit) that is not marked *Decommissioned*. The code shows up in the
**Check results** column of Asset Inventory and Conduits, and the Field Guide explains how to fix each one.

| Code | Finds | OTCC |
|---|---|---|
| D1 | Asset ID, hostname, role, Purdue level or zone is empty | 2-1-1-1 |
| D2 | The same Asset ID on two rows | 2-1-1-1 |
| D3 | The same IP address on two rows | 2-1-1-1 |
| O1 | No owner | 2-1-1-4 |
| C1 | No criticality | 2-1-1-5 |
| V1 | Last Verified is empty or older than the review period (180 days by default) | 2-1-1-1 |
| S1 | The operating system is marked EOL (no longer supported) | 2-3-1-3, 1-3-1-6 |
| P1 | Default Password Changed is No: the device still has its factory password | 2-2-1-3 |
| R1 | Remote Access is Direct vendor access, not through a jump host with MFA | 2-2-1-7, 2-4-1-10 |
| B1 | A device that holds a program or configuration has no backup | 2-8-1-1, 2-8-1-2 |
| B2 | A backup is recorded, but Last Backup Date is empty or older than the backup period (180 days by default) | 2-8-1-3 |
| L1 | Logging is None | 2-11-1-1 |
| U1 | Open Vulns (Critical/High) is more than 0 | 2-9-1-2 |
| Z1 | The device's Purdue level is outside its zone's levels (not checked for firewalls and routers) | 2-4-1-2 |
| Z2 | A safety controller (SIS) is outside a SIS zone | 2-4-1-3 |
| Z3 | The zone is not on the Zones sheet | 2-4-1-1 |
| K1 | A conduit skips Purdue levels with no firewall, DMZ or jump host | 2-4-1-2 |
| K2 | Direct vendor remote access over a conduit, not through a jump host | 2-2-1-7, 2-4-1-10 |
| K3 | A conduit with no documented purpose | 2-4-1-6 |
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

<!-- water-plant: 34 assets, 14 with issues, 7 high with issues -->
<!-- factory: 31 assets, 15 with issues, 6 high with issues -->

| | Water treatment plant | Bottling factory |
|---|---:|---:|
| Assets in scope (plus decommissioned) | 34 (+1) | 31 |
| Zones / conduits | 8 / 8 | 9 / 9 |
| Assets with at least one issue | 14 | 15 |
| High criticality assets with issues | 7 of 20 | 6 of 15 |
| Average completeness (14 high-priority fields) | 88% | 88% |
| Verified within the review period | 85% | 100% |
| Conduits with issues | 2 | 2 |
| Field Guide | English | Arabic |

**Water plant: the first five rows of the Action list**

| Asset | Criticality | Check results |
|---|---|---|
| PLC-FLT-01 (filter PLC) | High | B2 Backup is old; U1 Open critical/high vulnerabilities |
| PLC-CHM-01 (chemical dosing PLC) | High | O1 No owner |
| VFD-HLP-02 (high-lift pump drive) | High | B1 No backup |
| SIS-SCR-01 (chlorine scrubber SIS) | High | L1 Logs not collected; Z2 Safety system outside a safety zone |
| HMI-02 (operator HMI) | High | D3 Duplicate IP address; S1 End-of-life operating system; L1 Logs not collected; U1 Open critical/high vulnerabilities |

On the zone diagram the water plant shows two red conduits: **C7**, where the RTU vendor logs in to the well
routers straight from the internet (K1, K2, K4), and **C8**, a path from Enterprise IT to Supervisory control that
nobody has documented (K1, K3).

<p align="center">
  <img src="docs/images/excel-action-list.png" width="90%" alt="Action list sheet of the water plant example">
</p>

<p align="center">
  <img src="docs/images/web-overview.png" width="49%" alt="Viewer page overview for the water plant">
  <img src="docs/images/web-fix-list.png" width="49%" alt="Viewer page fix list for the water plant">
</p>

The printed reports made by the viewer page: [`examples/water-plant-report.pdf`](examples/water-plant-report.pdf) (English) and [`examples/factory-report-ar.pdf`](examples/factory-report-ar.pdf) (Arabic).

### The Field Guide, in English or Arabic

<p align="center">
  <img src="docs/images/excel-field-guide.png" width="49%" alt="Field Guide sheet in English">
  <img src="docs/images/excel-field-guide-ar.png" width="49%" alt="Field Guide sheet in Arabic">
</p>

The viewer page also switches fully to Arabic (right to left), also on a phone.

<p align="center">
  <img src="docs/images/web-mobile-ar.png" width="24%" alt="Viewer page in Arabic on a phone">
  <img src="docs/images/web-mobile-ar-fix.png" width="24%" alt="Fix list in Arabic on a phone">
</p>

## Fill it from a network capture (pcap2inventory)

[pcap2inventory](https://github.com/abbashuss95/pcap2inventory) reads a capture of OT network traffic and lists the
devices it sees, with a suggested role, Purdue level and zone.

```mermaid
flowchart LR
    pcap["capture.pcap"] --> p2i["pcap2inventory"]
    p2i --> csv["assets.csv<br/>zones.csv · conduits.csv"]
    csv -->|"open in"| page["viewer page"]
    page -->|"Download assets CSV"| reg["Asset Inventory sheet"]
    reg --> you["You add owner, criticality,<br/>location, backup, logging"]
```

1. In the viewer page, click **Open register** and pick `assets.csv` (and `zones.csv` and `conduits.csv` if you have
   them). You see the zone diagram right away.
2. Click **Download assets CSV**. Its columns are in the same order as Asset Inventory, without Completeness %.
3. Open it, copy the columns from *Asset ID* to *Last Verified* and paste them at cell **A5** of Asset Inventory
   (*Paste special → Values*). Paste the *Notes* column at **AD5**.

A capture can't tell you the owner, criticality, location or backups, so checks O1, C1 and B1 show up until you fill
those in. That is expected: the capture finds the devices, people add what only people know.

## Who is it for?

| You are | Start with | You get |
|---|---|---|
| New to OT security | The water plant example, its Field Guide and the viewer page | A guided look at what a good inventory contains and what the checks find |
| OT or control systems engineer | The workbook | An inventory your team can keep up to date, with linked drop-downs instead of free text |
| GRC, compliance, internal audit | Summary and the Action list | Evidence for OTCC 2-1 and a prioritized list of gaps |
| Consultant | One workbook per site | A consistent deliverable, with the Field Guide in your client's language |

## Step by step: your first inventory in an afternoon

1. **Collect what exists:** network drawings, the SCADA server's device list, firewall rules, vendor manuals, your
   monitoring tool's asset export if you have one.
2. **Big things first:** controllers (PLC, RTU, DCS, SIS), HMIs, SCADA servers, engineering workstations, historians,
   firewalls and switches. Leave field instruments for later. Start with High criticality devices and devices that
   talk outside the OT network.
3. **Paste what tools already know** (IP, MAC, manufacturer, model, protocols) from your monitoring tool or
   pcap2inventory, and set *Discovery Source*.
4. **Zones:** on the Zones sheet, write one row per network segment (look at the firewall interfaces and VLANs) with
   its Purdue levels. Mark safety system networks as *SIS zone = Yes*. Then pick the zone of each asset.
5. **Ask operations** for owner and criticality. Use roles, not personal names, if the file will be shared.
6. **Walk the site** with the list. Add the location, and write the date in *Last Verified* for every row you
   checked. Add what you find (serial devices, cellular modems, forgotten laptops).
7. **Conduits:** for each firewall rule set between zones, write one conduit with its purpose.
8. **Read the Action list** with the owners and agree what to fix. Verify again within the review period.

More detail, including how to rate criticality and what to do with an unknown device: **[docs/how-to-build-your-register.md](docs/how-to-build-your-register.md)**.

## FAQ

**Excel says "Protected View" or shows 0 everywhere.** Click *Enable Editing*. Excel recalculates when editing is on.

**Can I type a value that is not in a drop-down?** Yes, except Criticality and Status. To add an option for good,
type it at the bottom of the right column on the hidden Lists sheet. A new model goes on Cat_MM, directly under the
rows with the same role and manufacturer.

**We don't track passwords, remote access or vulnerabilities yet.** Leave those purple columns empty: an empty
cell raises no check. Only Last Backup Date is checked when it is empty, and only for rows with a backup recorded.

**Can I add columns?** Add them after *Check results* on Asset Inventory, so the formulas keep working. Every extra
column is extra upkeep, so add one only when you will use it.

**Why can't I type on Summary or Action list?** They are protected without a password so the formulas are not typed
over by mistake. The settings cells on Summary stay open. *Review → Unprotect Sheet* removes the protection.

**More than 1000 assets?** The sheets have room for 1000 assets, 100 zones and 100 conduits. For more, use one
workbook per site, or ask in an issue.

**Is a full inventory sensitive?** Yes. It is a map of your site for an attacker too. Keep it where access is
limited and backed up (OTCC 2-1-1-3), and don't upload a real one anywhere public.

## Coming from version 0.1.0

Version 0.2.0 replaces the old `kit/ot-asset-register.xlsx` with this workbook. The old one is still in the
[`legacy-v0.1.0`](https://github.com/abbashuss95/ot-asset-register-kit/tree/legacy-v0.1.0) branch.

- All 20 checks are still there. P1, R1, B2 and U1 read four Security columns after Backup; the backup period moved
  from Start to Summary.
- The Start, Dashboard, OTCC evidence, Checks, Asset types, Purdue model, Change log, Import pcap2inventory and
  Glossary sheets are gone. Settings moved to Summary, explanations to the Field Guide, and the pcap2inventory import
  to the viewer page. The viewer page keeps its OTCC evidence tab.
- Zones are referred to by name, so the old zone IDs (Z1, Z2...) are no longer needed.

## What's inside

| Path | What it is |
|---|---|
| [`kit/OT_Asset_Inventory_EN.xlsx`](kit/OT_Asset_Inventory_EN.xlsx) | The workbook with the Field Guide in English |
| [`kit/OT_Asset_Inventory_AR.xlsx`](kit/OT_Asset_Inventory_AR.xlsx) | The same workbook with the Field Guide in Arabic |
| [`kit/ot-asset-register.html`](kit/ot-asset-register.html) | The offline viewer page (one file, no libraries) |
| [`kit/ot-asset-register-template.csv`](kit/ot-asset-register-template.csv) | Just the column headers, for other tools |
| [`examples/`](examples) | Water plant and factory: workbook, assets CSV, source YAML and the viewer page's printed report |
| [`data/`](data) | Columns, lists, roles, the manufacturer and model catalogue, checks, Field Guide texts (YAML). OTCC titles copied from [otcc-mapping](https://github.com/abbashuss95/otcc-mapping) |
| [`tools/`](tools) | The Python that builds every file above from `data/`, and the checks in Python |
| [`tests/`](tests) | Tests: data, workbook, the viewer page in Node, and every formula recalculated in LibreOffice |
| [`docs/`](docs) | The guide and the pictures in this page |

## For developers

The workbooks, the examples and the viewer page are all generated from `data/*.yaml` and `examples/*.yaml`, so a change
in one place reaches every file. The checks are written three times (Excel formulas, Python, JavaScript); the tests make
sure all three give the same answer on every example row.

```bash
pip install -r requirements-dev.txt
npm ci                                  # only for the viewer page tests
python tools/build_kit.py               # rebuild kit/ and examples/
pytest -q                               # data, workbook, CSV, page (jsdom)
python tests/check_with_libreoffice.py  # recalculates all 39,735 formulas per workbook in LibreOffice
python tests/check_pdf_margins.py       # no printed page has text cut at an edge (needs poppler)
```

How it was tested: LibreOffice recalculation of every formula in both workbooks and both examples matches the values
calculated in Python; the viewer page's checks match Python on both examples in jsdom, and the page was run in a real
headless Chromium (desktop and a 390 px phone, English and Arabic, file upload, search, print to PDF) with no errors.
Not tested yet: Microsoft Excel itself, Google Sheets, a real phone.

## Related projects

- [otcc-mapping](https://github.com/abbashuss95/otcc-mapping): OTCC controls mapped to IEC 62443, NIST and more (the source of the OTCC titles here).
- [otcc-assessment-kit](https://github.com/abbashuss95/otcc-assessment-kit): self-assess a facility against all 169 OTCC controls.
- [pcap2inventory](https://github.com/abbashuss95/pcap2inventory): build an asset inventory from a network capture.

## Sources

- CISA and partners, *Foundations for OT Cybersecurity: Asset Inventory Guidance for Owners and Operators*,
  13 August 2025, Appendix A, Table 1:
  [cisa.gov](https://www.cisa.gov/sites/default/files/2025-08/joint-guide-foundations-for-OT-cybersecurity-asset-inventory-guidance_508c.pdf)
- NCA, *Operational Technology Cybersecurity Controls* (OTCC-1:2022).

## License

Code: [MIT](LICENSE). Workbook, data, texts and pictures: [CC BY 4.0](LICENSE-DATA), attribution
"ot-asset-register-kit by Abbas Alhamed". OTCC control IDs and structure belong to the NCA.
