# Lenovo Batch Warranty Lookup Tool

Paste a batch of Lenovo serial numbers, get back the **main device warranty end
date** for each one — in the same order you entered them, ready to paste
straight into Excel.

A second section, **PARTS**, takes one serial number and returns the Lenovo
**part numbers** for that exact machine, narrowed to whichever of Lenovo's
own commodities (LCD ASSEMBLIES, SYSTEM BOARDS, ...) you pick.

Since late 2026 Lenovo's bot protection refuses scripted warranty lookups
after the first serial, so the tool now works **with** Lenovo's own
[batch warranty lookup](https://pcsupport.lenovo.com/us/en/warrantylookup/batchquery):
it builds the upload file for you, then reads Lenovo's export back in your
original order, device warranty only, ready for Excel.

## Quick start

Double-click **`Lenovo Warranty Lookup.cmd`**.

1. Paste the serial column from Excel into **SERIAL NUMBER**, and the
   material number column into **MATERIAL NUMBER** beside it. Line 1 of one
   goes with line 1 of the other, so one batch can mix any number of
   materials. The two boxes scroll together, so each serial stays beside its
   material number.

   Lenovo's batch page refuses a serial without its machine type, so each
   serial gets one from, in this order:
   - **a type on its own line** in the serial box: `PF0ABCDE  20VL`, the full
     model (`PF0ABCDE  20VLS1JC00`), or a scanned label code, model then
     serial run together (`20VLS1JC00PF0ABCDE`, with or without a leading
     `1S`).
   - **its material number**, looked up in
     [the material list](#material-numbers).
   - **remembered**: every serial Lenovo has matched before is filled in
     for you (see [Remembered machine types](#remembered-machine-types)).

   Under the boxes, the tool counts the serials and how many were
   **REMEMBERED**, and lists what needs fixing: serials with **NO MATERIAL**,
   material numbers it doesn't know (**UNKNOWN ...**), and **LINES DON'T
   MATCH** when the two columns are different lengths.
2. Click **MAKE FILE** (or press `Ctrl+Enter`). The upload file is saved to
   your Downloads folder, Explorer opens on it, and Lenovo's batch page opens
   in your browser. Over 1000 serials are split into several files.
3. On Lenovo's page, upload the file, click **Submit**, then **Export results
   to Excel**. Repeat for each file.
4. Back in the tool, click **LOAD RESULTS** and pick the `Query Result -....xlsx`
   file(s). You can pick the `BatchUpload error list-....xlsx` export too, for
   Lenovo's reason on each miss.
5. Click **COPY DATES** and paste into your spreadsheet.

Serials with no material number are flagged **NEEDS MATERIAL NO.**, and ones
whose material number isn't in the list **UNKNOWN MATERIAL NO.**. Both are left
out of the upload. Serials Lenovo could not match come back **NOT FOUND - CHECK
TYPE**. All of them leave a blank line in the copied dates, so the column never
shifts.

### Material numbers

Material numbers are looked up in `material-types.csv` beside the scripts:

| Material number | Machine type |
|---|---|
| `LX1CG11-32-512-RCG` | `21HN` |
| `LX1CG12-32-512-RCG` | `21KD` |
| `L13-G2-16G-512-RCG` | `20VL` |
| `LENP1G6-32-1TB-RCG` | `21FW` |
| `LENP1G7-64-1TB-RCG` | `21KW` |
| `L13-G3-16G-512-RCG` | `21B6` |
| `L13-G4-16G-512-RCG` | `21FK` |
| `L13-G5-32G-512-RCG` | `21LN` |
| `LM70QG5-32-512-RCG` | `12TE` |
| `LM70QG1-16-512-RCG` | `11DU` |
| `LM70QG2-16-512-RCG` | `11N0` |

- **To add one**, add a line `MATERIAL,TYPE` to `material-types.csv` and
  reopen the tool.
- A material number not in the list is flagged and its serials are left out
  until it's added. For a material not listed yet, a machine type or model
  (`20VL`) on that line of the MATERIAL NUMBER box works too.
- Capitals and stray spaces don't matter.

### Remembered machine types

When you **LOAD RESULTS**, the tool saves each serial's machine type as
Lenovo reported it. The next time you paste that serial, the type is filled
in. Only types Lenovo matched are saved, never ones you typed or filled in, so
a wrong guess is never remembered. A remembered type is used only for a serial
with no type on its line and no material number.

A wrong type is safe either way: Lenovo checks the serial and type together,
so it comes back **NOT FOUND - CHECK TYPE** rather than as another machine's
warranty.

The memory is a plain CSV (`Serial`, `MachineType`) at
`%LOCALAPPDATA%\LenovoWarrantyLookup\machine-types.csv`. It stays on your PC
and is never part of the repo (it holds real serial numbers). Delete it to
start over. Set the `LENOVO_WARRANTY_TYPE_MEMORY` environment variable to keep
it somewhere else.

For a part number, click **PARTS** in the masthead:

1. Type the serial number.
2. Pick the part from the dropdown.
3. Press `Enter` (or click **Find part**). The part number(s) land in the
   grid; **Copy part no.** puts them on the clipboard.

## What it returns

Only the **device** warranty. Lenovo lists battery and pen coverage beside
it, and the tool leaves those out:

| Entry | Example | Reported? |
|---|---|---|
| Device | `3Y On-site, 9X5`, `3Y Depot, 9X5 2BD Warranty` | **Yes** |
| Component | `1YR Battery (Carry-in/Depot Warranty)`, `3Y Extended Battery` | No |

Lenovo's batch export carries no category column, so components are spotted
by the entry's **name** (battery, pen, stylus). Not by its description: the
main warranty's own description says "Batteries have a one year warranty".

Where a device has a base warranty plus an upgrade or an extended contract, the
tool reports the **latest** device-level end date, which is when device
coverage actually runs out.

## Copy buttons

- **Copy dates** — one date per line, nothing else. Drops into a single Excel
  column lined up against the serials you pasted. A serial that could not be
  found leaves a **blank line**, so rows never shift out of alignment.
- **Copy table** — `Serial`, `Warranty End`, `Status`, `Product`, `Coverage`,
  tab separated with a header row.
- **Save CSV...** — the same columns plus machine type, written to a file.

Date format is selectable: `MM/dd/yyyy` (default), `yyyy-MM-dd`, `dd/MM/yyyy`,
`M/d/yyyy`. Changing it re-renders the results instantly — no need to look
anything up again.

## Part lookup

The **PARTS** section answers "what is the part number for the X on this
machine?". It pulls the full FRU parts list Lenovo keeps for that serial,
then the **COMMODITY** dropdown fills with the groups Lenovo files that
machine's parts under — LCD ASSEMBLIES, SYSTEM BOARDS, CABLES INTERNAL,
SCREWS and so on, in Lenovo's own wording — and picking one narrows the grid
to it. The grouping differs per machine, which is why the list is built from
the lookup rather than fixed. **All parts** shows the whole list.

| Field | What it is |
|---|---|
| **Part no.** | The Lenovo FRU part number — what you order or quote |
| **Description** | Lenovo's own wording for the part |
| **Commodity** | The Lenovo group the part is filed under — handy on **All parts** |

A commodity can hold more than one part when a machine was sold in several
configurations — three LCD assemblies for touch, non-touch and WWAN, say —
so **read the description before ordering**.

Under the product card, **WARRANTY** shows when that machine's device
warranty ends and whether it is still active, with the coverage it comes
from — the same answer the warranty side gives, in the date format picked
there.

The parts list is downloaded once per serial; changing the commodity in the
dropdown re-filters it instantly.

- **Copy part no.** — the part numbers in the grid, one per line. Select
  rows first to copy just those.
- **Copy table** — serial, product, warranty end, part number, description
  and commodity, tab separated with a header row.

## Look

Brutalist: hard edges, 3px rules, solid offset shadows on the action blocks,
monospace data, no gradients and no rounded corners. The palette is taken
straight from the project logo.

| Role | Colour | Used for |
|---|---|---|
| Crimson | `#E10B2E` | Primary action, warranty dates, active coverage block |
| Magenta | `#FF0F6B` | Accent, selection, problems |
| Navy | `#14142D` | Masthead, every rule and border, body text |
| Bone | `#F5F4F0` | Page, alternating rows |

Reading the grid: the **date** is crimson because it is the thing you came for,
a device still under coverage gets a solid `ACTIVE` block, and anything that
failed is magenta.

Created by **Aiden Ortega**.

## Command line

These are PowerShell scripts. From a PowerShell window run them as shown
below; from a plain Command Prompt, go through `powershell` instead:

```
powershell -NoProfile -ExecutionPolicy Bypass -File ".\Lookup-Part.ps1" PF0ABCDE
```

For scripted use or very large batches, the same two steps. `serials.txt`
holds one serial per line with its material number beside it (two columns
pasted out of Excel), or its machine type or model. A value with a dash is
read as the material number. The CLI shares the GUI's material list and
remembered machine types:

```powershell
# Step 1: write the upload file(s) for Lenovo's batch page
.\Lookup-Warranty.ps1 -Path .\serials.txt -BatchFile "$HOME\Downloads\Lenovo batch.xlsx"

# A list of serials only, all one material: its type (20VL) for every serial with none
.\Lookup-Warranty.ps1 -Path .\serials.txt -MaterialNumber L13-G2-16G-512-RCG -BatchFile "$HOME\Downloads\Lenovo batch.xlsx"

# A material not in material-types.csv yet: give the type itself
.\Lookup-Warranty.ps1 -Path .\serials.txt -DefaultType 20VL -BatchFile "$HOME\Downloads\Lenovo batch.xlsx"

# Step 2, after uploading and exporting: dates only, in serials.txt order, onto the clipboard
.\Lookup-Warranty.ps1 -Path .\serials.txt -ResultPath (Get-Item "$HOME\Downloads\Query Result -*.xlsx").FullName -DatesOnly | Set-Clipboard

# Full result set to CSV
.\Lookup-Warranty.ps1 -Path .\serials.txt -ResultPath "$HOME\Downloads\Query Result -2026-12-03-13-12-00.xlsx" -CsvPath .\warranty.csv
```

Without `-BatchFile` or `-ResultPath` it still calls Lenovo directly, which
now only works for a single serial.

Part lookup has its own front end:

```powershell
# Part numbers under one of Lenovo's commodities for one machine
.\Lookup-Part.ps1 PF0ABCDE 'System boards'

# Just the part numbers, onto the clipboard
.\Lookup-Part.ps1 PF0ABCDE -Commodity 'solid state drives' -PartNumbersOnly | Set-Clipboard

# The whole parts list for a serial, to CSV
.\Lookup-Part.ps1 PF0ABCDE -CsvPath .\parts.csv

# The commodities Lenovo groups this machine's parts under
.\Lookup-Part.ps1 PF0ABCDE -ListCommodities
```

The module can also be used directly:

```powershell
Import-Module .\LenovoWarranty.psm1
$e = ConvertTo-LenovoBatchEntry -Text (Get-Content -Raw .\serials.txt)
$e = Complete-LenovoBatchEntry -Entry $e -Remembered (Get-LenovoTypeMemory)   # material numbers on the lines resolve here
Resolve-LenovoMaterialType -Material L13-G2-16G-512-RCG                     # 20VL
New-LenovoBatchFile -SerialNumber $e.Serial -MachineType $e.MachineType -Path "$HOME\Downloads\Lenovo batch.xlsx"
Read-LenovoBatchResult "$HOME\Downloads\Query Result -2026-12-03-13-12-00.xlsx" -SerialNumber $e.Serial | Format-Table

(Find-LenovoPart PF0ABCDE 'LCD assemblies').Matches
Get-LenovoPartCommodity (Get-LenovoPartsList PF0ABCDE).Parts
(Get-LenovoPartsList PF0ABCDE).Parts | Format-Table
```

## Files

| File | Purpose |
|---|---|
| `Lenovo Warranty Lookup.cmd` | Double-click launcher for the GUI |
| `LenovoWarrantyLookup.ps1` | The GUI |
| `Lookup-Warranty.ps1` | Command line front end for warranty lookup |
| `Lookup-Part.ps1` | Command line front end for part lookup |
| `LenovoWarranty.psm1` | Lookup engine — all the API and parsing logic for both |
| `material-types.csv` | Material number → machine type list for the MATERIAL NUMBER field |

## How it works

### Warranty, through Lenovo's batch page

**The upload file** follows Lenovo's own template: a `Batch` sheet with
`Machine Type | SerialOrIMEI | Comments`. It is written straight as a zip of
XML, so no Excel is needed. Lenovo takes at most 1000 rows and 30 KB per
file; 1000 serials come to about 12.5 KB. Each serial goes in once.

**Machine type is required.** A row without one is refused ("Machine Type or
Serial/IMEI empty"), and a wrong one comes back "Product not Found". The
4 character type (`20VL`) and the full 10 character model (`20VLS1JC00`) both
work.

**The export** (`Query Result -<date-time>.xlsx`, sheet `Result`) has one row
per warranty entry: `Serial`, `Machine Type`, `Model`, `Subseries`, `Type`
(`Base` / `Upgrade`), `Code`, `Start`, `End`, `Name`, `Description`, then
contract columns (`Contract`, `SLA`, `Begin Date`, `End Date`, ...). Serials
Lenovo could not match are left out of it and listed in a separate error
export (`Machine Type | SerialOrIMEI | Comments | Error`).

**Reading it back** groups the rows by serial, drops component entries by
name, takes the latest end date among base, upgrade and contract entries, and
lines the results up with the serials you pasted, by serial, so the order
always matches and repeats are filled in.

### The old direct lookup

Until late 2026 the tool called the endpoint the support site's own warranty
page uses:

```
POST https://pcsupport.lenovo.com/us/en/api/v4/upsell/redport/getIbaseInfo
{"serialNumber":"PF0ABCDE"}
```

Lenovo's bot protection (Akamai) now answers every request after the first
with `HTTP 403`, so this only works for one serial at a time. `Get-LenovoWarranty`
is kept for that case and for the warranty card on the PARTS tab.

### Part lookup

Two more calls to the same support site, chained:

```
GET https://pcsupport.lenovo.com/us/en/api/v4/mse/getproducts?productId=PF0ABCDE
```

resolves the serial to its product path, which carries the machine type and
model (`.../21ah/21ah00bbus/pf0abcde`), and then

```
POST https://pcsupport.lenovo.com/us/en/api/v4/upsellAggregation/parts/asBuilt
     {"serialId":"pf0abcde","mtId":"21ah","model":"21ah00bbus"}
```

is the call the parts page itself makes when it shows "parts for your serial
number" — found by scanning the scripts the page loads. "As built" is the
parts list for that exact machine. The page also sends the CRU tiers it is
filtering on (self-service, optional-service, FRU), so the tool first asks
`parts/config` for the tier codes and sends those, falling back to the usual
codings. If as-built declines, the same body goes to `parts/model` (every part
for the model) and then `parts/compatible`, and the page's **Download parts
list** export is the last resort.

The JSON reader does not assume a layout: it walks whatever comes back and
keeps every object carrying a part number, so a bare list, a list under
`data`, or parts grouped under commodities all read the same, with the group's
commodity name carried onto each part. Lenovo's own as-built list is an
array of objects with the FRU number under `id`, the wording under `name`,
the family under `commodityVal` and the tier under `cruTier`; items with no
FRU (the "installed, but no further details" ones) have an empty `id` and
are left out. A spreadsheet export is read straight
out of the xlsx (it is only a zip of XML) — no Excel, no extra modules — and
CSV is handled too. Columns are matched by wording (`FRU`, `Part Number`,
`Description`, `Commodity`, ...) rather than position, and every column has
a list of names it answers to, so a row whose first-choice field is empty
falls back to the next one.

## Requirements

Windows PowerShell 5.1 (built into Windows), a web browser for Lenovo's batch
page, and internet access to `pcsupport.lenovo.com`. No install, no
dependencies.

## Notes and caveats

- **Part lookup is currently blocked.** Its calls get the same `HTTP 403`
  from Lenovo's bot protection. Lenovo's own
  [parts lookup page](https://pcsupport.lenovo.com/us/en/partslookup) still
  works in a browser.
- If Lenovo changes the batch page's template or export, the places to fix
  are `Write-LenovoBatchXlsx` (upload layout) and `Read-LenovoBatchResult`
  (export columns) in `LenovoWarranty.psm1`.
- The direct lookup rides an undocumented internal endpoint. If Lenovo
  changes it, `$script:ApiUrl` and `ConvertFrom-LenovoIbaseInfo` are the two
  places to fix.
- Part lookup rides two more of the same kind. The product resolver is widely
  used and well understood; the parts calls are what the site's own page
  scripts make, read out of those scripts rather than documented. If they
  change, `$script:PartsApiBase`, the attempt list in `Get-LenovoPartsList`,
  and the column patterns in `ConvertTo-LenovoPartRows` are the places to
  look.
- The commodity dropdown is only as good as Lenovo's grouping. A part filed
  under an unexpected commodity is still in the list — **All parts** is
  always there as the backstop.
- When a part lookup fails, the product card in the GUI shows what Lenovo
  answered the first attempt, and `.\Lookup-Part.ps1 <serial> -Verbose`
  prints what every attempt got back. A valid serial coming back "not
  found" with a reply of `[]` means Lenovo's product resolver has no record
  of it; "Lenovo refused the parts list" means the parts call wants
  something the tool is not sending.
- Serials are normalised to uppercase; blank lines, commas, tabs and stray
  quotes in pasted input are handled. A machine type is told apart from a
  serial by its shape: a digit, then 3 (type) or 9 (model) letters and
  digits.
- Duplicate serials are deliberately **kept**, so the output stays row-for-row
  with a column pasted out of a spreadsheet.
