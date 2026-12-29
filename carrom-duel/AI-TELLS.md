# AI tells to keep out of Pocket Club

These are habits that make an app look or read like generic AI output. Check every new screen, piece of copy and document against this list before it ships, and add to the list whenever a new tell turns up.

## How to check (three passes, every time)

1. Run the checker on what changed: `python3 carrom-duel/tools/check_tells.py carrom-duel/game.html --between 'id="menu"' '</details>'` (or any files). It catches the mechanical tells: phrases, punctuation, fonts, CSS patterns.
2. Read the screen's visible text as a player would (dump it with Playwright's `innerText` and run the checker on that file too), against the Copy section below.
3. Look at screenshots on a phone and on desktop against the Layout and Visual sections. Ask of each element: does it come from the game, or is it decoration any app could have?

If a pass finds something, fix it and run all three passes again.

## Copy

- Puffery: testament, pivotal, vibrant, nestled, boasts, seamless, elevate, unleash, delve, crafted, curated.
- Slogans and rhythm tricks: lists of three for effect, punchy pairs ("Earned by playing. Never sold."), "not just X, it's Y", "more than just".
- Faux heritage: "Est. 2026", crests that claim history.
- Generic buttons: "Get started", "Continue", "Learn more". Name the action instead ("Play Pro Bot").
- Vague errors: "Something went wrong", "Oops". Say what failed and what happens next.
- Middle dots between bits of meta, arrows stuck on links, em dashes in interface text.
- Title Case Headings, exclamation marks outside a bot's speech bubble, emoji in text.
- Closers like "In summary", "Overall", chatbot phrases ("Great question", "Let's dive in").
- Invented numbers or stats that are not real.

## Layout

- A centred hero with a badge and a slogan. The board or table is the hero.
- Rows of identical feature cards; cards inside cards.
- Stat tiles: a big number over a tiny label. Use a sentence or a real object (score beads).
- 01 / 02 / 03 numbering for no reason.
- Onboarding carousels with dots, "Tip 1 of 3".

## Visual

- Fonts every generated app reaches for: Inter, Fraunces, Space Grotesk, Geist, Syne, Sora, Instrument Serif, Cal Sans, Poppins.
- Small tracked all-caps eyebrow labels; mono labels for decoration; one word in a different style inside a headline.
- Purple, indigo or blue gradients, gradient text, glows, orbs, grid backdrops, glass blur.
- Rounded-2xl with a big shadow on everything; coloured left-border stripes on cards; pill badges and status chips.
- Grey text that fails contrast (keep text at 4.5:1 or better).
- Laurels, trophies and confetti for a win; sparkle icons; emoji as icons.
- Fade-up on everything; bouncing entrances.

## Found in our own work

Add a line here each time a pass catches something, so the list keeps learning.

- 2026-12-27, Members' Club mockups: tracked all-caps labels, stat tiles, a left-border quote card, "Earned by playing. Never sold.", "Est." heritage line, laurel medal. All removed.
- 2026-12-27, brand book: "calm, grown-up and well made" and "warm, brief and specific" (tricolons), "not from decoration" (negative parallelism). Rewritten.
- 2026-12-27, old Home screen: middle dot in the version line, W/L/D pill chips, flying confetti pucks, "Pot 'em all" slogan. Replaced in the Pocket Club Home.
- 2026-12-27, full app build: arcade callouts with exclamation marks on every pot ("Nice!", "Sweet!", "Oops!", "Combo x3"), now plain words only for doubles, cushion shots, runs and fouls. One reassurance sentence repeated under every Locker tab ("changes the look only, and all of it comes from playing"), cut to one short line. "You've fouled 1 time" from a blind plural. A shot-history date shown on an empty Ledger. "Level at 3–3" beside the bot whose level changes, now "All square at 3–3".
- 2026-12-28, cup and honours mockups: the shipped win screen still throws confetti, which this list rules out; the cup screens leave it out and the honours board is lettering only, with no trophy or laurels. A three-beat closer on the honours note ("go up here, dated, and stay") was rewritten.
- 2026-12-28, flick darts, faster Rival and backup: "Your record, unlocks and honours live inside this copy" (a list of three for one idea), now "Everything you've played and unlocked". The darts screen had a gap above the board and the dart in your hand ran into the Rules button on a small phone; the board now sits under the scores and the dart has its own space. Rival's "Your move" after it had potted and kept the turn, now "Still my shot".
- 2026-12-29, list fixes from the recordings: the new darts throw rule read "a gentle flick drops low, a medium one reaches the middle, a quick one the top" (a list of three), now "softer drops lower, harder flies higher". The carrom goal tip sat under the board on every Rival shot of every game, a standing line nobody reads twice; it now shows only in your first few games. The 8-Ball screen kept "Your shot" and a two-line hint up the whole turn, now a short line that fades.
- 2026-12-29, 15 recorded test games: on a phone held sideways the opponent list's Play button sat over Beast Bot and Rival Bot, so a tap on Beast started a Pro game; the list now goes into two columns there. In Cricket the dart slid down over the marks table as you pulled it back; it now stops above the table.
