# calude-

## Cell Kart (`cell-kart/index.html`)

An original kart racer that runs inside a spreadsheet. The track is painted into cells and the race data lives in the cells beside it. Every cheat code is a spreadsheet move:

- **Speed is a cell.** Select `SPEED`, type `999` (or a formula like `=500+499`), press Enter.
- **Freeze Panes** (View tab) freezes every other racer until you unfreeze.
- **Seekers are rows.** Change a seeker's `Target` cell and it turns around and hits someone else.
- **Ctrl+Z / ⌘Z** rewinds you 2 seconds, handy when you fall off the night-sky Causeway.
- **Insert → Seeker row** spawns a free seeker.

It's one self-contained HTML file with no dependencies, so you can open it offline in any browser. On phones it shows touch controls; turn the phone sideways for a bigger track.
