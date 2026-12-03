# Yard Location Map (Excel + VBA + Power Query)

A bird's-eye view of an entire workflow on a single Excel sheet. The map shows a vehicle yard with numbered stalls, lots, workshop bays and buildings. Every unit sits in its stall, color-coded by build month, so anyone can see at a glance what is where, what is arriving, what is waiting for inspection and what has left.

The data behind the map does not have to be typed in by hand. It can come straight from a business database, such as a **SharePoint list**, pulled into Excel with **Power Query**. Each time the data refreshes, a VBA sync turns the rows into the live map. The workbook also brings several tools together on one sheet:

- spotting schedule changes
- one-click links to the related web forms, pages and job sites
- a weight converter
- automatic window-label printing
- a direct link to each unit's job page

> **All data in this repository is fictional.** The customers, VINs, job numbers and yard layout are made up, and every link points to `example.com`. This is a portfolio version of a tool I designed, built and used daily in production.

![Yard map](yard-map-preview.png)

![Expected arrivals, departed and offsite panels](yard-map-panels.png)

---

## What this map is

The fenced area on the **Yard Map** sheet is a bird's-eye view of a physical yard drawn on a spreadsheet grid. Every numbered cell is a parking slot, and every zone is labeled with its name. In production, each zone matched the real yard's layout and number of slots exactly.

The demo has 190 stalls across workshop bays, three lots, a short-term row, and Arrivals and Pickup lists. Panels on the right show **Expected Arrivals** (by build month), **Departed Units** and **Offsite** units.

You navigate the map, click buttons and read the notes. You don't type into the cells or notes yourself.

## How to read a cell

Each occupied cell shows the VIN of the unit parked there (the last 6 characters, e.g. `265221`). Hover over an occupied cell to see its note:

| Line | Shows | Example (fictional) |
|---|---|---|
| 1 | Job name | NWR 15 |
| 2 | Job number | 312345 |
| 3 | Model | VX-12 |
| 4 | Build month-year \| Slot | March-2026 \| Slot-07 |

## Cell colors

Colors are the fastest way to read the map. Each color stands for a build month, and the month headers in the **Expected Arrivals** panel show which color belongs to which month. Each month has a fixed RGB color, so the schedule can be read without opening the data source.

- **Navy cell**: an empty slot.
- **Red text on a light red fill**: a unit with no job assigned yet.

## All 16 buttons

| Button | What it does |
|---|---|
| **LOCATE JOB** | Opens Excel's Find dialog searching the notes. Type a job number or job name (e.g. `312345` or `NWR 15`) to jump to that unit. |
| **LOCATE VIN** | Opens Excel's Find dialog searching the cells. Type the 6-character VIN to jump to the slot where that unit is parked. |
| **DEPARTED** | Select a slot first, then click. The slot is cleared and the VIN, with its color and note, is logged in the **Departed Units** panel. Don't delete cell contents by hand; always use this button. |
| **OFFSITE** | Select a slot and click. The unit moves out of its slot and is logged in the **OFFSITE** panel. |
| **OPEN SCHEDULE** | Opens the schedule page, filtered to the selected unit's VIN. |
| **OPEN JOB PAGE** | Opens the job page for the selected unit (in production, the job's Teams channel). |
| **YARD LOG** | Opens the yard-movement log, filtered to the selected VIN, so the map and the online records stay in line. |
| **COPY UNIT INFO** | Copies the unit details and parking location (`Job \| Job No \| VIN \| Location - Stall`) to the clipboard, ready to paste into an email, chat or document. |
| **CLEAR CELL** | Clears a slot without logging it as departed. Use it to remove wrong data or free a slot that was filled by mistake. Unlike DEPARTED, it keeps no history. |
| **ADD NEW ARRIVAL** | A manual fallback for when the data source or connection is down. Enter a unit's details by hand, including VINs not yet in the system, and the button applies all the formatting for you. |
| **PRINT LABEL** | Prints a large window label for the selected VIN with the job name, job number and VIN, so labels no longer have to be made by hand at arrival. |
| **CUSTOMER DOCS** | Opens the job's document site, with all job information and files for the selected unit. |
| **INSPECTION STATUS** | Shows the four arrival-checklist forms for the selected unit (delivery sign-off, arrival inspection, driveline check, weights), each marked PENDING or COMPLETED. Enter a number to open that form. The weights option includes a kg-to-lb axle-weight converter. In production these were Power Apps forms on a SharePoint site. |
| **CLEAR NO-JOB FLAG** | Units in red text have no job yet. Once a job is assigned, the next sync changes the fill color but leaves the text red, so new assignments stand out. After the paperwork is done, this button switches the text to white to mark the unit as reviewed. |
| **SEND TO ARRIVALS** | Select a unit in the Expected Arrivals panel that has physically arrived, then click. The unit moves into the **ARRIVALS** list on the map. |
| **SYNC MAP** | Re-syncs the whole map from the data, updating every slot's color, VIN and note to match the current records. Run it at the start of each shift or after a schedule change, and don't close the file while it runs. The header shows when it last ran (e.g. "Last synced: Dec-03 12:32 PM"). It helps you spot slot or month changes and shows when unassigned units get a job. |

---

## From database to bird's-eye view

```
 Business database            Power Query               Excel table             VBA "SYNC MAP"          Yard Map
 (e.g. SharePoint list)  -->  (connect, filter,   -->   (Unit Data,       -->   (match each unit   -->  (live bird's-eye
                              shape, refresh)            Inspections)            to its stall,           view of the
                                                                                 color, note)            workflow)
```

1. **Connect**: in Excel, use **Data → Get Data** and pick the source, for example **From Online Services → From SharePoint Online List**, then sign in with your work account.
2. **Shape**: in the Power Query editor, keep only the columns the map needs (job, VIN, build month, slot, status and links), rename them, and filter out finished jobs.
3. **Load**: load the query as an Excel table. In this workbook, that table is **Unit Data**, and **Inspections** works the same way.
4. **Refresh and sync**: **Refresh All** pulls the latest rows (it can also run on open or on a timer), then **SYNC MAP** redraws the map from them. The buttons can also link back to the source record, such as the SharePoint item, for updates.

In production, this workbook was connected to SharePoint lists in exactly this way. The demo ships with static tables so it works offline, with no sign-in.

### Other company software that works the same way

The map only needs a table of units, so any system that Power Query can read can drive it. Which connectors you see depends on your Excel version and license.

| Kind of system | Examples | How Excel connects |
|---|---|---|
| Microsoft 365 lists and sites | SharePoint lists, Microsoft Lists | SharePoint Online List connector |
| Databases | SQL Server, Azure SQL, Oracle, MySQL, PostgreSQL, Access | Database connectors |
| Business apps | Dynamics 365 and Dataverse, Salesforce | Dataverse or Salesforce connectors |
| ERP and inventory systems | SAP, NetSuite, other ERPs | Built-in connectors, or OData and web feeds |
| Web apps and APIs | Any system with an OData feed or a REST API returning JSON | From Web or OData Feed |
| Files and exports | CSV or Excel exports, a shared folder, OneDrive | From File or From Folder |

Wherever the data comes from, the VBA side stays the same: it reads the table, finds each unit's stall on the map, and colors it.

---

## Sheets

- **Yard Map**: the map, side panels and buttons.
- **Unit Data**: the master list of units (an Excel table). In production this was a Power Query connection to a SharePoint list.
- **Inspections**: checklist status per unit, with form links.
- **Stall Index**: maps each map cell address to its location and stall number.
- **About**: a short user guide inside the workbook.

## How to try it

1. Download `Yard-Location-Map-Demo.xlsm` and open it in Excel for Windows (desktop).
2. Click **Enable Content** when Excel asks about macros.
3. Click any VIN on the map, then try **COPY UNIT INFO**, **INSPECTION STATUS** or **DEPARTED**.
4. Change a unit's **Build Month** in `Unit Data`, then click **SYNC MAP** and watch the map update.

## Code

The VBA is inside the workbook (press **Alt + F11** to view it). The same modules are in the [`vba/`](vba) folder, so you can read them here on GitHub.

| Module | Contents |
|---|---|
| [`modConfig`](vba/modConfig.bas) | Settings (sheet names, map regions, colors, table columns) and shared helpers |
| [`modSync`](vba/modSync.bas) | The map sync engine |
| [`modMoves`](vba/modMoves.bas) | Moving, adding and clearing units |
| [`modLookup`](vba/modLookup.bas) | Find, copy to clipboard, web links, label printing |
| [`modInspection`](vba/modInspection.bas) | Inspection status menu and weight converter |

Techniques used: Excel tables (ListObjects), Power Query data connections, reading table data into arrays for speed, `Range.Find` lookups, sheet protection with `UserInterfaceOnly`, cell notes as lightweight records, clipboard access through MSForms DataObject, and Word automation for printing.

## Requirements

- Microsoft Excel desktop for **Windows**. The VBA macros don't run in Excel for the web or on other operating systems.
- Microsoft Word, for label printing only.
- In production: access to the SharePoint lists the Power Query connection reads from.

## Tech

Microsoft Excel (VBA and Power Query), SharePoint lists and Power Apps forms as the data source in production, and Microsoft Word for label printing.
