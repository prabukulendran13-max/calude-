# Carrom Duel

A carrom board game you play against the computer, in the browser, with no internet needed.

- **Install it as an app:** it's an installable web app (PWA) with its own icon. It opens full screen and works with no connection once installed (see below).
- **Modes:** Disc Pool (race to pot your 9 pucks), Carrom (the Queen must be potted and covered before your last puck), Freestyle (points: white 20, black 10, Queen 50, first to 120).
- **The bot:** Chill Bot (easy), Pro Bot (medium) or Beast Bot (hard). It plans each shot by simulating candidate shots with the same physics the board uses, then adds aiming error to match its level.
- **Look and feel:** a warm, realistic carrom table: a wooden room, a real-wood board (Classic Teak) in a wooden frame with brass studs, wood and leather menus with gold for you and red for the bot, plus combo callouts, pocket bursts, screen shake, confetti and vibration on Android. Other boards (Night Walnut, Deep Sea, Ember, Midnight) are in the Locker.
- **Rival Bot and unlockables:** Rival Bot matches your recent pot rate and keeps games close. Striker skins, trails and boards unlock from wins and trick shots and are equipped in the Locker. Your stats (kept on the device) are on the menu.
- **Easy to see, including with colour blindness:** pieces stand out from the board by brightness, not colour. White pucks are 8–11:1 against the board, black pucks carry a bright rim, the Queen has a gold rim and a crown, strikers a white rim and a symbol, and pockets a bright ring. Checked under protanopia, deuteranopia, tritanopia and greyscale simulations.
- **Controls:** slide the striker with the bar under the board (or drag it on the board), then pull back from the striker, or from anywhere on the board, and let go to shoot. The power arrow grows and turns red as you pull harder; a straight dotted line shows the direction.
- **Turn timer:** 15 seconds a shot, shown as a ring around your picture (can be switched off in the game menu).
- **Feel:** board proportions, striker weight, glide and the aiming display were matched to a screen recording of Carrom Pool's practice mode, with the board's own look kept original.
- **Physics:** sliding friction and cushion bounce are fitted to frame-by-frame tracking of pucks in that recording: mostly constant friction (a powdered board), with cushions returning about 70% of the speed driven into them. Glancing hits and cushions grip a little, so pieces spin and cut shots throw slightly.
- **Matched shot by shot:** every piece was tracked through all 3,492 frames of that 60 fps recording, and each of its shots is replayed from the exact layout seen on screen. Collisions resolve disc by disc, hardest impact first, so a break runs through the pack like a Newton's cradle: the far puck flies off and the middle barely moves, as in the recording. A puck drops only when it is almost entirely over the hole (one in the recording passed 24 mm from a pocket centre and rolled out), then sits shaded in the hole until the shot ends and fades. Full power is about 1.6 m/s with speed rising in a straight line as you pull, and the rack uses the same pattern (black outer corners, white outer edges). Replayed, pucks finish within about 15 mm on average of where they really stopped, and the same pucks drop.
- **Polish:** spinning pieces, a striker trail and speed blur, puffs of board powder on hard hits, a split-second freeze on a big break, a slow-motion zoom when a game-winning puck heads for a pocket, pucks that settle in the hole and fly up to the scorer's count, trick-shot callouts (Bank shot, Double pot) and a bot that reacts with faces and one-liners.
- **Sound:** synthesised, with no audio files: layered clacks and cushion thumps that vary in pitch and are panned to where they happen, a sliding hiss while pieces move, a flick whoosh and a pocket rattle.

## Install on your phone

The app needs to be served from a web address once, so your phone can install it.

1. **Turn on GitHub Pages:** in this repository's settings, under **Pages**, choose **Deploy from a branch**, pick `claude/blissful-cray-r0hfuo` and the `/ (root)` folder, then save. GitHub Pages on a private repository needs a paid GitHub plan; on the free plan, make the repository public first (**Settings → General → Change visibility**).
2. **Open the address on your phone:** after a minute or two it is live at `https://prabukulendran13-max.github.io/calude-/`.
3. **Add it to your home screen:**
   - iPhone: in **Safari**, tap **Share → Add to Home Screen**.
   - Android: in **Chrome**, tap **⋮ → Install app**.

After that it opens from its icon, full screen, with or without a connection. When you're online it always opens the newest version, and if an update lands while it's open it refreshes itself (between games) or offers a button (mid-match, which then carries on). The menu shows the version number.

## Files

- `carrom-duel/game.html`: the game source (the page body, as published on claude.ai).
- `carrom-duel/build.py`: builds the app. Run `python3 carrom-duel/build.py` after editing `game.html`.
- `carrom-duel/index.html`, `carrom-duel/sw.js`: generated app page and offline worker. Don't edit these by hand.
- `carrom-duel/manifest.webmanifest`, `carrom-duel/app/`: app name, icons and the bundled Lilita One and Baloo 2 fonts (SIL Open Font License, see `app/OFL-*.txt`).
- `index.html`, `.nojekyll`: send the site's root address to the game, for GitHub Pages.
