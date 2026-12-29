# Pocket Club

Carrom and 8-Ball pool against computer opponents, in the browser or installed as an app. It needs no account and plays with no connection once it has loaded.

## What's in it

Carrom has three rule sets. In Race you pot your nine pucks before the bot does. In every mode, a potted queen has to be covered by potting one of yours on the next shot, or it goes back to the centre. In Carrom you also have to cover the queen before your last puck goes in. Points scores white 20, black 10 and the queen 50, first to 120. 8-Ball is played on a long table with the phone sideways: solids and stripes, ball in hand after a foul, and a called pocket for the 8.

There are four bots. Chill Bot is easy, Pro Bot medium, Beast Bot hard, and Rival Bot changes its level to match your recent pot rate. Each one plans its shot by simulating candidates with the same physics as the board, then adds aiming error for its level.

The app opens on the Play screen, with a tab bar for Play, Locker, Ledger and Settings. The Locker holds strikers, carrom boards, cues and pool tables, unlocked by playing; none of them change how a piece plays. The Ledger keeps your record against each bot, recent games and shot statistics, all on the device.

## Look

The brand is Pocket Club in a members' club style: club green, cream and brass, Rozha One for headings and Hind for text. Both fonts are bundled. The brand book is a separate design-system artifact on claude.ai.

Pieces stand out from the board by brightness and by a mark or outline, never by colour alone. White pucks are at least 3:1 against every board, dark pieces and the queen carry light rims, and every pool ball has its number, with a white band on the stripes.

## Install on your phone

The app is served from GitHub Pages at `https://prabukulendran13-max.github.io/calude-/`, built from the `claude/blissful-cray-r0hfuo` branch.

1. Open that address on the phone.
2. iPhone: in Safari, tap Share, then Add to Home Screen. Android: in Chrome, open the menu and tap Install app.

It then opens from its icon, full screen, with or without a connection. When you're online it loads the newest version, and an update that lands mid-match waits behind a button until you tap it. The version number is at the bottom of Settings.

If you added the app to an iPhone home screen before the rename, its icon keeps the old name until you remove it and add it again.

## Files

- `carrom-duel/game.html`: the game source. Edit this one.
- `carrom-duel/build.py`: builds the app. Run `python3 carrom-duel/build.py` after editing `game.html`.
- `carrom-duel/index.html`, `carrom-duel/sw.js`: the built page and offline worker. Don't edit them by hand.
- `carrom-duel/manifest.webmanifest`, `carrom-duel/app/`: app name, icons and the bundled Rozha One and Hind fonts (SIL Open Font License, see `app/OFL-*.txt`).
- `carrom-duel/AI-TELLS.md`, `carrom-duel/tools/check_tells.py`: the list of AI writing and design tells checked on every change, and a script that flags the mechanical ones.
- `index.html`, `.nojekyll`: send the site's root address to the game.

The folder keeps its old name, `carrom-duel`, so the address and saved records on installed phones don't change.
