# Padel Purgatory

Rob & Steve v Shane & Jack. The running league table.

- `index.html` is the league table.
- `dates.html` is where everyone marks dates and sees the best slots.
- `config.js` holds the one link both pages use to reach the shared sheet.
- `Code.gs` goes in Google Apps Script, behind a Google Sheet, so everyone can add results and dates.

## Put it live
1. Settings > Pages > Deploy from a branch > `main` > `/ (root)` > Save.
2. The site appears at https://robbieblade.github.io/padel-purgatory/

## Switch on shared results
1. Make a new Google Sheet, then Extensions > Apps Script. Paste in `Code.gs`.
2. Deploy > New deployment > Web app. Execute as **Me**, access **Anyone**.
3. Paste the `/exec` URL into `SHEET_ENDPOINT` in `config.js`.
4. In the sheet, open the Settings tab and type a group PIN in B1. Never put it in this public repo.

## Scoring
Three points for a win, one for a draw. Most sets wins; equal sets is a draw.
Best comeback needs a pair to go behind on sets, then win or draw. A win always outranks a draw.

## How slots are ranked
1. All four green.
2. No reds, fewest ambers first.
3. No reds, still waiting on someone.
4. One red, so it needs a stand-in.

Two or more reds and the slot isn't suggested. Ties go to the soonest. Morning is before 12, afternoon 12 to 5, evening after 5.
