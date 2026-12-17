![LotTrace](assets/LotTrace.svg)

**Plot survey lots from Excel in AutoCAD.** LotTrace checks coordinate pairs, submits valid lots through the GE-Survey `TRY` command, and verifies the new XY boundaries. It runs locally on Windows through COM, without an AI service, clipboard access, or simulated typing.

## Build and run

The target setup is 64-bit Windows with .NET Framework 4.8, desktop Excel, AutoCAD 2021 and GE-Survey 2.17. Open Windows PowerShell in the repository folder.

```powershell
.\build.ps1
.\LotTrace.exe
```

The build produces a single Windows executable. No workbook or drawing is bundled. To run the offline checks, use `.\test.ps1`. These use synthetic coordinates and simulated applications. Check one known lot in a test drawing before running a production batch.

## Prepare a worksheet

Each worksheet represents one lot. The scanner expects the following layout.

| Location | Content |
| --- | --- |
| C7 | Numeric lot identifier |
| C25 | Expected number of distinct corners, at least three |
| One cell anywhere | For Plotting |
| First nonblank cell below that header | Same lot identifier as C7 |
| Next consecutive rows in that column | One Easting,Northing pair per row, for example `100.25,200.75` |

Use decimal points. The scanner accepts calculated text values. Omit a repeated first point. An optional closing C is fine. LotTrace supplies the closing command. Blank coordinates, repeated points, unexpected trailing entries and duplicate lot IDs within a selection are reported under **Skipped**.

## Plot a batch

1. Use **Open workbook** for an XLS, XLSX or XLSM file, or **Refresh open workbooks** for a visible workbook in the connected Excel instance. New files open read-only with VBA and automatic link updates disabled. Recalculate before scanning.
2. Choose **All worksheets** or **Range**, then **Scan & validate**. Positions start at 1 and include hidden worksheets. Export the full list or switch to **Skipped** for a separate CSV.
3. Activate the target drawing in Model space with World UCS and GE-Survey loaded. Click **Check drawing**. Verify the drawing name.
4. Set **Start at sheet** and **Lots per run**. Double-click a valid row to select just that lot. Previously plotted lots can be submitted again. Remove unwanted geometry yourself before replotting.
5. Click **Start plotting**. Each verified lot triggers Zoom Extents. **Pause** keeps the queue. **Stop** finishes any submitted lot and ends the run. Review the result and save the drawing manually.

## Recovery

Before submitting a lot, LotTrace retries brief busy responses. If it pauses, return AutoCAD to the command prompt, finish any Excel edit and click **Resume**. If submission is uncertain, inspect the drawing and F2 command history before trying again.

**After #** selects the next valid worksheet after the highest verified position for the current workbook and drawing. This position lives in memory. Review the start position if sheets were reordered or you jumped ahead. Export results before rescanning or closing.

Verification compares newly added line and polyline edges to expected XY coordinates with a tolerance of 0.001 drawing units per axis. It does not verify ownership, survey accuracy, labels or the coordinate system.
