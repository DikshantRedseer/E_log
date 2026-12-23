# E-Logistics Automation: folder guide

This folder produces the monthly e-logistics numbers: shipments by e-commerce player (demand), shipments by carrier (supply), and the master and client files built from them.
The work runs through a local web portal (**Cartway**). Each month you put in the input files, press one button, and collect the outputs.

## Monthly workflow

1. Start the portal: double-click **`Start Portal.cmd`**, then open http://127.0.0.1:5180/
2. **Delhivery:** upload the month's raw Expert CSV. Keep a copy in `01_Inputs/Delhivery/Raw Expert Data/<Mon'YY>/`.
3. **Xpressbees:** on the Player-wise › Xpressbees page, upload the month's raw Excel. Keep a copy in `01_Inputs/XpressBees/Monthly raw/<Mon'YY>/`.
4. **Main Output:** upload the month's **Elogistics data format** file. The portal also saves a copy in `01_Inputs/Monthly Input - Elogistics data format/`.
5. Press **Make all <Mon'YY> files** (box 1b). The four outputs are saved to `03_Outputs/Monthly Run/<Mon'YY>/`.
6. If you edit the master by hand, upload it again on Main Output; the client file is rebuilt from it.

The next month builds on the files in the previous month's `03_Outputs/Monthly Run` folder. **Don't rename or move those folders.**

## Folders

| Folder | What is in it |
|---|---|
| `01_Inputs/Monthly Input - Elogistics data format` | The one monthly input file (GMV, AOV, ASP, cancellations, RVP and RTO for every player), one file per month |
| `01_Inputs/Delhivery` | `Raw Expert Data/<month>/` raw CSVs, plus Delhivery Shipment Share and Delhivery_75 (Top 75 clients) |
| `01_Inputs/XpressBees` | `Monthly raw/<month>/` raw files, plus the May–Sep'26 Shipment Analysis (FW + RVP) |
| `01_Inputs/BlueDart` | Bluedart workfile |
| `01_Inputs/Demand & Masters` | Base files: `Logistics Demand_FY26.xlsx` (starting Demand file), the finalised Oct'26 master and the Oct'26 Main Output calculation |
| `02_Data Model` | `eLogistics Datamodel_Final.xlsx` (starting Data Model) and `…_SxD_v2.xlsx` (supply × demand template). **The portal reads both; keep the names.** |
| `03_Outputs/Monthly Run/<Mon'YY>` | Monthly results: Logistics Demand file, E-Logistics Data Model, All-players master, client file |
| `03_Outputs/Client Level Analysis` | Delhivery + Xpressbees client-level workbook |
| `03_Outputs/Top 75 Clients` | Delhivery Top 75 clients files |
| `03_Outputs/Dashboards` | D2C Shipment Dashboard (also shown in the portal's D2C Analysis tab) |
| `04_Archive` | Old versions, drafts, duplicates and backups, sorted by type. Nothing here is used by the portal. |
| `05_Scripts` | Code behind the portal and the one-off files (see below) |
| `06_Other work (not E-Logistics)` | Files that are not part of this project (Flipkart Nov'26 work) |

## Scripts (`05_Scripts`)

| Path | What it does |
|---|---|
| `python/main_output/` | **Used by the portal.** `build_month_workbooks.py` adds the new month to the Demand file, Data Model (incl. supply × demand) and master, with MoM/YoY. `build_client_file.py` and `roll_client_template.py` make the client file. `build_input_from_benchmarks.py` makes a draft input from Redseer Benchmarks (stand-in only). |
| `python/d2c_dashboard/` | Builds the D2C Shipment Dashboard from Delhivery/Xpressbees raw data |
| `python/sxd_*.py` | Supply × demand 2x2 analysis (first version, written into the Data Model) |
| `python/build_top75.py`, `add_xb_to_top75.py`, `top75_combine.py`, `sense_check_top75.py` | Top 75 clients file |
| `python/format_and_client_sheet.py`, `build_client_file_aug26.py`, `patch_business_model.py` | One-off formatting / client sheet scripts |
| `build-client-analysis-dec25-oct26.mjs` | Client Level Analysis workbook |
| `node/main_output/` | Helpers used to set up the portal's built-in data |
| `portal_tests/` | Automated portal test scripts and their screenshots |

## Portal code (leave in place)

`src`, `public`, `server`, `scripts`, `migrations`, `node_modules`, `screenshots`, `artifacts`, `.grok`, `.tanstack`, `.vercel` and the config files at the top level (`package.json`, `vite.config.ts`, `tsconfig.json`, …) belong to the portal. **Moving or renaming them stops the portal working.**

## Excel house format

GMV in INR crore (no ₹ sign), numbers centred, column width 22.8, no fills. New month columns copy the previous month's formatting and extend MoM and YoY.
