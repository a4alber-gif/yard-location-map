# Yard Location Map (Excel + VBA)

A bird's-eye view of an entire workflow on a single Excel sheet. The map shows a vehicle yard with numbered stalls, lots, workshop bays and buildings. Every unit sits in its stall, color-coded by build month, so anyone can see at a glance what is where, what is arriving, what is waiting for inspection and what has left.

The data behind the map does not have to be typed in by hand. It can come straight from a business database, such as a **SharePoint list**, pulled into Excel with **Power Query**. Each time the data refreshes, a VBA sync turns the rows into the live map. Buttons then let you move units between stalls and lists, copy move requests, check inspection status, and print window labels.

![Yard map](yard-map-preview.png)

![Expected arrivals, departed and offsite panels](yard-map-panels.png)

## What it does

| Feature | How it works |
|---|---|
| **Visual yard map** | 190 numbered stalls across workshop bays, three lots, a short-term row, and Arrivals and Pickup lists. The number cell labels the stall, and the cell beside it holds the VIN of the parked unit. |
| **SYNC MAP** | Reads the `Unit Data` table and recolors every unit on the map by build month. It also writes a note (job name, job number, model, month and slot) on each unit. Units not yet in the yard are listed under **Expected Arrivals** in their build-month column. |
| **Move tools** | **DEPARTED**, **OFFSITE** and **SEND TO ARRIVALS** move a unit, with its color and note, to the next free slot in that list and reset the stall it left. |
| **ADD NEW ARRIVAL** | Prompts for the VIN, job name, job number, build month and slot, then adds the unit to Arrivals. "No Job" units are flagged in red. |
| **COPY UNIT INFO** | Copies `Job | Job No | VIN | Location - Stall` to the clipboard, ready to paste into a chat or email. It finds the location and stall through the `Stall Index` table. |
| **INSPECTION STATUS** | Shows the checklist status for the selected unit (delivery sign-off, arrival inspection, driveline check, weights) and opens the matching form. Includes a kg-to-lb axle-weight converter. |
| **PRINT LABEL** | Uses Word automation to print a large window label with job name, job number and VIN. |
| **LOCATE VIN / LOCATE JOB** | Opens Excel's Find dialog on cell values or on notes. |
| **Web links** | OPEN SCHEDULE, OPEN JOB PAGE, CUSTOMER DOCS and YARD LOG each open a web page filtered to the selected VIN. In this demo they are placeholders. |

## Sheets

- **Yard Map**: the map, side panels and buttons.
- **Unit Data**: the master list of units (an Excel table). In production this was a live query to a web list.
- **Inspections**: checklist status per unit, with form links.
- **Stall Index**: maps each map cell address to its location and stall number.
- **About**: a short user guide.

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

Techniques used: Excel tables (ListObjects), reading table data into arrays for speed, `Range.Find` lookups, sheet protection with `UserInterfaceOnly`, cell notes as lightweight records, clipboard access through MSForms DataObject, and Word automation for printing.

## Tech

Microsoft Excel (VBA), with Microsoft Word for label printing.
