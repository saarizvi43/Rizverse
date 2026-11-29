# Wortschatz Trainer: development notes

German vocabulary flashcards for two players (Saad and Bushra), with a Google Sheet as the back end.
Live at **https://saarizvi43.github.io/Rizverse/wortschatz/**

## Status (29 Nov 2026, security update)
Live and connected to the Sheet. Sign-in, practice, progress, words and settings all work.
Tested end-to-end against a simulated Sheet; live check confirmed the page loads all 2,140 words from the real Sheet.

## How it fits together

```
GitHub Pages (this folder)          Google Apps Script web app           Google Sheet "Wortschatz Trainer – Daten"
index.html + app.js  ── POST JSON ─▶  Code.gs (doPost, runs as owner) ──▶  Words | Attempts | Daily | Players | State
   │  offline queue in the browser,
   │  synced every few seconds
   └─ sw.js + manifest: installable, works offline
```

| File | Purpose |
|---|---|
| `index.html` | Page layout and styles |
| `app.js` | All app logic: sign-in, sessions, spaced repetition, answer checking, progress charts, word editing, settings, sync |
| `config.js` | Apps Script web app URL (`apiUrl`) |
| `Code.gs` | Reference copy of the Apps Script. The live copy lives in the Sheet (Extensions → Apps Script) |
| `sw.js`, `manifest.webmanifest`, `icon-*.png` | Installable app (PWA) and offline cache |

## Back end
- Sheet: https://docs.google.com/spreadsheets/d/1xIbr5cqC8iCGDaKc6--A5UlQVhCLs3dIMavut3JtLh4/edit
- Web app: deployed as *Execute as: Me*, *Who has access: Anyone*. Players never sign in to Google.
- After editing the script: **Deploy → Manage deployments → Edit → New version** (keeps the same URL). A *New deployment* creates a new URL, which must then go into `config.js`.

### Sheet tabs
| Tab | Contents |
|---|---|
| Words | Master list: id, domain (Everyday / Fach Elektrotechnik), category, type, article, german, plural, english, order, active. Edit freely; set `active` to FALSE to hide a word. New rows need a unique id. |
| Attempts | One row per answer: timestamp, date, player, word, mode, correct, seconds |
| Daily | One row per player per day: answers, correct, accuracy, mastered |
| Players | name, salted PIN hash, settings (JSON), summary (JSON) |
| State | Per-player word progress as JSON, split over part1–part5 (45,000 characters each). Don't edit by hand. |

### API actions (`Code.gs`)
`ping`, `words`, `login` (name + PIN, `create` for new player), `load`, `sync` (attempts + state + settings + summary), `players`, `history` (daily rows + recent answers), `addWords`, `editWord` (edit or hide).
Auth: the server returns a token `playerId.HMAC(playerId)`; the signing secret is in Script Properties (`WST_SECRET`).

## Security
- Registration: only names in `ALLOWED_NAMES` (top of Code.gs, set in the live script only), at most `MAX_PLAYERS` (2), and an invite code from Script Properties (`INVITE_CODE`; `setup()` creates it and prints it to the log, `newInviteCode()` replaces it).
- Admin: only the player named `ADMIN_NAME` can add, edit, hide or import words (checked on the server; buttons hidden for others).
- PINs: salted SHA-256 hash; 5 wrong PINs lock a name for 15 minutes.
- Sign-ins: signed tokens that expire after 180 days; "Sign out on all devices" in Settings revokes all of a player's tokens.
- All user text is written to the Sheet as plain text (a leading `= + - @` is escaped), so it can never become a formula.
- Points are calculated on the server from the Daily tab, not taken from the app.
- The script is limited to this one spreadsheet (`@OnlyCurrentDoc`). Settings and summary payloads are size-capped.
- Not protected: the owner of the Sheet can read every player's answers.

## Learning logic (app.js)
- Word state per player: `[shown, correct, wrong, streak, box, due, lastSeen, streakDays, lastStreakDay, correctDays, lastCorrectDay]`.
- Spaced repetition: boxes with intervals 0, 1, 2, 4, 8, 16, 32, 64 days; a wrong answer goes back to box 1, due today, and is retried in the same session.
- Mastered = N correct (default 5), in a row or in total, spread over at least M days (default 2). Set in Settings; re-scored live.
- New words come in list order. `otherPct` (Settings → 'Words from the other area', 0–50 %) sets how many come from the other domain; default 0 % for Everyday focus, 20 % for Fach focus. At 0 % other-domain words are also left out of reviews.
- Modes: German → English (typed or self-marked), English → German with article, der/die/das drill.
- Points = correct answers + 10 × mastered words.

## Word list
2,140 entries: 1,354 everyday words (roughly by frequency; ordering is a judgement, not corpus-derived) and 786 Fach Elektrotechnik terms.
Articles and plurals were written by hand and may contain errors: fix them in the Words tab or via Edit in the app.

## Ideas / to do
- Link from the Rizverse home page
- Example sentences per word
- Two-device conflict: word state is last-writer-wins if the same player practises on two devices at the same moment
