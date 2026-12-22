![LotTrace](assets/lottrace-banner.svg)

**Plot survey lots from Excel in AutoCAD.** LotTrace checks coordinate pairs, submits valid lots through the GE-Survey `TRY` command, and verifies the new XY boundaries. It runs locally on Windows through COM, without an AI service, clipboard access, or simulated typing.

![LotTrace showing nine sample worksheets, review tabs and the next step to connect to AutoCAD](assets/lottrace-review-chevrons.png)

The examples use fictional lots. The review above shows both error options turned on. They start off by default.

## Build and run

Use 64-bit Windows with .NET Framework 4.8, desktop Excel, and a running AutoCAD installation that exposes Windows COM automation. LotTrace discovers registered AutoCAD versions and displays the connected version. GE-Survey must accept the sequence `TRY`, numeric lot ID, Easting/Northing pairs, then `C`. A matching command name alone does not guarantee the same prompts or output.

Open Windows PowerShell in the repository folder.

```powershell
.\build.ps1
.\LotTrace.exe
```

The build produces a single Windows executable. No workbook or drawing is bundled. To run the offline checks, use `.\test.ps1`. These use synthetic coordinates and simulated applications. Check one known lot in a test drawing before running a production batch.

## Follow the next step

After 5 seconds on the same step, the suggested control alternates between its usual appearance and a teal highlight every second. The instruction stays visible. The pulse continues while you work in Excel or AutoCAD, without bringing LotTrace to the front. Moving the mouse, typing or reviewing rows does not restart the timer. Advancing to the next step starts a fresh 5-second wait.

The usual steps are **Open workbook**, **Scan & validate**, **Connect to AutoCAD** and **Start plotting**. You can connect earlier. Hints pause while LotTrace is working and leave error messages visible.

![The scan button highlighted in teal with a mint halo with the step 2 hint below the progress bar](assets/lottrace-scan-chevrons.png)

## Prepare a worksheet

Each worksheet represents one lot. The scanner expects the following layout.

| Location | Content |
| --- | --- |
| C7 | Numeric lot identifier |
| C8 | Owner, used only to identify timberland for optional highlighting |
| C25 | Expected number of distinct corners, at least three |
| One cell anywhere | For Plotting |
| First nonblank cell below that header | Same lot identifier as C7 |
| Next consecutive rows in that column | One Easting,Northing pair per row, for example `100.25,200.75` |

Use decimal points. The scanner accepts calculated text values. Omit a repeated first point. An optional closing C is fine. LotTrace supplies the closing command. LotTrace reads the column beneath the **Remarks** heading, wherever it appears.

## Review and exclude lots

- **All** shows every scanned worksheet, including excluded rows. Only eligible rows can be plotted.
- **Ready** lists valid, unplotted lots that are not excluded.
- **Error** shows lots with an error or errors marker in Remarks (case-insensitive), other validation failures such as duplicates or malformed values, and unverified submissions. A Remarks error takes priority over missing coordinates.
- **Incomplete** shows missing corner counts, missing or partial coordinate pairs, and missing required plotting data. Incomplete lots cannot be plotted. Export CSV saves the current view.
- **Exclude sheets** takes worksheet positions, e.g. `1, 3-5, 22`. You can also Ctrl-click or Shift-click rows in All and choose **Exclude**. Select excluded rows and click **Include** to restore them. Exclusions apply to all plot scopes and reset when you load a workbook. They do not change Excel or remove existing geometry.

**Include error remarks** is off by default. With it off, use **Selected** and explicitly highlight flagged rows to plot them. Check it to allow valid flagged lots in every plot scope within the current tab. **Selected** still plots only highlighted rows. Review flagged IDs before confirming. Exclusions, invalid geometry, duplicates and unverified submissions remain blocked.

## Plot a batch

1. Use **Open workbook** for an XLS, XLSX or XLSM file, or expand the workbook dropdown to refresh the visible workbooks in the connected Excel instance. New files open read-only with VBA and automatic link updates disabled. Recalculate before scanning.
2. Choose **All worksheets** or **Range**, then **Scan & validate**. Positions start at 1 and include hidden worksheets.
3. Activate the target drawing in Model space with World UCS and GE-Survey loaded. Click **Connect to AutoCAD**. LotTrace selects the active drawing tab in that session. Confirm its name. If you switch drawings, reconnect before plotting.
4. Set **Start at sheet** and **Plot scope**. Choose **Selected** to plot just the eligible rows highlighted in **All**, in worksheet order, ignoring the start position. Use Ctrl-click or Shift-click to select multiple rows. Double-click a valid row to select just that lot. Previously plotted lots can be submitted again. Remove unwanted geometry yourself before replotting.
5. Click **Start plotting**. LotTrace leaves the view at its current zoom. **Pause** keeps the queue. **Stop** finishes any submitted lot and ends the run. Review the result and save the drawing manually.

## Drawing options

- LotTrace checks the boundary edges against the worksheet and leaves the original GE-Survey entities and handles intact. It does not merge or replace objects.
- **Highlight errors** becomes available when you check **Include error remarks**. It colors flagged boundaries red, overriding the timberland color. Clearing the parent option also clears and disables the highlight. To highlight only specific flagged lots, enable both options and use **Selected**.
- **Highlight timberland** is off by default and works independently. The count covers all scanned worksheets marked timberland, including excluded and incomplete lots, across all tabs. Green is the default color. Only boundary objects change color. Labels, markers, layers and other lots keep their original appearance. The Owner value in C8 must read Timberland or Timber Land, ignoring case and extra spaces. This is an Excel label, not an official land classification check.
- Test with one lot first. Keep the drawing idle until the run finishes. An interrupted command may leave geometry in the drawing. Inspect it before retrying.

## Recovery

Before submitting a lot, LotTrace retries brief busy responses. If it pauses, return AutoCAD to the command prompt, finish any Excel edit and click **Resume**. If submission is uncertain, inspect the drawing and F2 command history before trying again.

**After #** selects the next valid worksheet after the highest verified position for the current workbook and drawing. This position lives in memory. Review the start position if sheets were reordered or you jumped ahead. Export results before rescanning or closing.

Verification compares newly added line and polyline edges to expected XY coordinates with a tolerance of 0.001 drawing units per axis. It does not verify ownership, survey accuracy, labels or the coordinate system.
