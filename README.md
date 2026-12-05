# calude-

## Cell Kart

An original kart racer that runs inside a spreadsheet, in two versions:

- **`cell-kart/CellKart.xlsm`**: a real Excel workbook. The track animates in real cells, `SPEED` is a real cell, and Freeze Panes is Excel's own command. Needs desktop Excel (Windows works best; Mac with simpler controls).
- **`cell-kart/index.html`**: the web version, for phones and anywhere without desktop Excel.

### Web version (`cell-kart/index.html`)

An original kart racer that runs inside a spreadsheet. The track is painted into cells and the race data lives in the cells beside it. Every cheat code is a spreadsheet move:

- **Speed is a cell.** Select `SPEED`, type `999` (or a formula like `=500+499`), press Enter.
- **Freeze Panes** (View tab) freezes every other racer until you unfreeze.
- **Seekers are rows.** Change a seeker's `Target` cell and it turns around and hits someone else.
- **Ctrl+Z / ⌘Z** rewinds you 2 seconds, handy when you fall off the night-sky Causeway.
- **Insert → Seeker row** spawns a free seeker.

It's one self-contained HTML file with no dependencies, so you can open it offline in any browser. On phones it shows touch controls; turn the phone sideways for a bigger track.

### Excel version (`cell-kart/CellKart.xlsm`)

![The Race sheet and four frames from the macro](cell-kart/excel/preview.png)

Every pixel of the 80 x 45 track is a cell holding a palette number; 112 conditional-formatting rules paint them. A VBA loop renders each frame and writes it to the sheet in one go.

**To play:** download the file. On Windows, right-click it, choose Properties, tick **Unblock** and click OK; Excel blocks macros in files from the internet until you do. Open it, click **Enable Content**, then double-click **START** on the Race sheet.

| Do this | Keys |
| --- | --- |
| Steer, gas, brake | Arrow keys (on a Mac the gas is automatic) |
| Use your item | Space, or double-click ITEM |
| Undo (rewind 2 s) | Ctrl+Z, or double-click UNDO |
| Stop the race | Esc |

Cheat codes, all real spreadsheet moves:

- Type `999` (or `=500+499`) into the **SPEED** cell.
- **View > Freeze Panes** freezes every other racer until you unfreeze.
- Pick a new name in a seeker's **Target** cell to redirect it, or type a name into an empty Target cell to insert a free seeker.
- **Ctrl+Z** when you fall off the Causeway.

Results, a cheat log with a real `=SUM`, and your best times land on the Results sheet. Excel on the web, iPhone and iPad can't run macros; use the web version there.

**Rebuilding.** `cell-kart/excel/build_xlsm.py` writes the workbook with openpyxl, and `vba_project.py` writes the VBA project (`vbaProject.bin`) from the source in `CellKart.bas` and `CKWin.bas`. `lo_check.py` runs the same VBA in headless LibreOffice to self-test it, fit `palette.json` and render `title_frame.json`.
