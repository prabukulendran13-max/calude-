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

![The Race sheet and frames drawn by the macro](cell-kart/excel/preview.png)

The track view is 160 x 90 cells, about 5 px each. Every cell holds a palette number, and 200 conditional-formatting rules paint them. A VBA loop renders each frame and writes the changed rows to the sheet. It draws a pseudo-3D road of glowing heat-map cells across deep space, with rails (and gaps in them), neon arches, floating rocks, and pre-rendered 3D karts. The HUD sits in the corners: item box, minimap and clock, coins and lap, and a big place badge.

Under the view sits the race table: **pos | racer | lap | speed | item**, plus a total row with a real `=AVERAGE` of the speed column. It is live. The macro writes it about seven times a second and reads back anything you type.

**To play:** download the file. On Windows, right-click it, choose Properties, tick **Unblock** and click OK; Excel blocks macros in files from the internet until you do. Open it, click **Enable Content**, then double-click **START** (or the track).

| Do this | Keys |
| --- | --- |
| Steer, gas, brake | Arrow keys (on a Mac the gas is automatic) |
| Use your item | Space, or double-click ITEM |
| Undo (rewind 2 s) | Ctrl+Z, or double-click UNDO |
| Stop the race | Esc |

Cheat codes, all real spreadsheet moves:

- **Speed is a cell.** Type `999` (or `=500+499`) into your speed cell in the table. Type `0` into a rival's to park them. Delete it to go back to normal.
- **View > Freeze Panes** freezes every other racer (their rows go grey) until you unfreeze.
- **Seekers are rows.** Fire one and a red row appears: `seeker | 999 | target: X`. Pick another name from its dropdown and it turns around; the target's row turns orange.
- **Ctrl+Z** when you fall off a stretch without rails.

Results, a cheat log with a real `=SUM`, and your best times land on the Results sheet. Excel on the web, iPhone and iPad can't run macros; use the web version there.

**Rebuilding.** Everything is in `cell-kart/excel/`:

- `render_karts.js` renders the karts, item cells and rocks with three.js in headless Chromium.
- `make_art.py` turns those renders into pixel sprites, draws the HUD lettering and scenery, and paints the space panorama. Its output, `art/`, is committed.
- `build_xlsm.py` builds the track and the workbook with openpyxl.
- `vba_project.py` writes the VBA project from `CellKart.bas` and `CKWin.bas`.
- `lo_check.py` runs the same VBA in headless LibreOffice to self-test it, fit `palette.json` to frames it really drew, and render `title_frame.json`.
