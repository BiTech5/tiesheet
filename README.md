<img src="logo.svg" alt="Tie Sheet Maker logo" width="80">

# Tie Sheet Maker

Turn an Excel list of players into random knockout tie sheets (tournament brackets) or league fixtures, right in the browser.

**Live site: https://bitech5.github.io/tiesheet/**

![A knockout tie sheet for 13 players](docs/screenshot.png)

![A league with standings and fixtures](docs/league.png)

## Features

**Adding players**

- Upload an `.xlsx`, `.xls`, `.xlsm`, `.ods` or `.csv` file, or paste a list.
- The heading row and the name, club, seed and category columns are detected. You can change any of them.
- Each category, such as gender and weight, gets its own tie sheet. A preview shows who is in each one before you draw.

**Drawing**

- Knockout, with optional seeding, evenly spread byes and clubmates kept apart in early rounds.
- League (round robin), once or twice, with your own points for a win and a draw.
- Players are shuffled with the browser's cryptographic random number generator.

**Running the event**

- Click winners in the bracket or the match list, or type league scores and watch the standings update.
- See progress for every category, find any player, and undo mistakes.
- Fix a name or club without changing the draw.
- See first, second and third place for every category on the Results page.

**Sharing and saving**

- Export everything to one Excel workbook, or print one or all tie sheets to paper or PDF.
- Work is saved in your browser as you go. Save a backup file to keep a copy or move to another device.

Your player list is never uploaded. The file is read on your own device, and your tournament is saved only in that browser's local storage.

## How to use

1. **Players:** open the [live site](https://bitech5.github.io/tiesheet/) and upload a file, paste a list, or try the sample players.
2. **Settings:** enter the tournament name, check the columns, choose **Knockout** or **League**, then click **Make tie sheets**.
3. **Tie sheets:** record results as matches finish, then use **Download Excel** or **Print / PDF**.

**Draw again** makes a new random draw for the category shown, or for all of them. The **Tournament** menu saves and opens backup files.

### Example file

| Player Name | Club          | Gender | Weight Category | Seed |
| ----------- | ------------- | ------ | --------------- | ---- |
| Player 1    | Valley Club   | Male   | -54 kg          | 1    |
| Player 2    | Lakeside Club | Male   | -54 kg          | 2    |
| Player 14   | Lakeside Club | Female | -46 kg          | 1    |

Only a player name is required. For team events, a list of team names also works.

## Run locally

There is nothing to install or build.

```sh
git clone https://github.com/BiTech5/tiesheet.git
cd tiesheet
```

Then open `index.html` in a browser.

## Tests

The draw logic has no browser dependencies, so it can be tested with [Node.js](https://nodejs.org):

```sh
node test.js
```

The tests cover draws of 2 to 130 players, seeding, club separation, bye fairness, league fixtures and standings, changing results and reading player lists.

## How the knockout draw works

1. The bracket size is the smallest power of two that fits all the players. Empty places become byes.
2. Players are shuffled. If clubs are kept apart, they are then grouped by club, with the clubs in random order.
3. Players are dealt alternately into the two halves of the bracket, then into quarters, and so on. This places clubmates as far apart as the numbers allow and spreads the byes evenly.

If any player has a seed, standard seeding is used instead: seeds 1 and 2 can only meet in the final, the top four only from the semi-finals, and byes go to the top seeds first. Everyone else is drawn at random into the remaining places.

Clubmates can still meet in the first round if one club has more players than there are first-round matches.

## How the league works

Players are shuffled, then paired with the circle method, so each player has at most one match per round. With an odd number of players, one rests each round. If each pair plays twice, the second half repeats the first with the sides swapped.

Standings are ordered by points, then score difference, then total scored. Players still level are listed by name. A win is worth 3 points and a draw 1 unless you change them. The standings in the Excel export are a snapshot and do not recalculate when you edit scores there.

## Project structure

| Path         | Purpose                                                   |
| ------------ | --------------------------------------------------------- |
| `index.html` | Page layout                                               |
| `style.css`  | Screen and print styles                                   |
| `app.js`     | File upload, bracket display, printing and Excel export   |
| `draw.js`    | Draw logic, league standings and column detection         |
| `test.js`    | Tests for `draw.js`                                       |
| `logo.svg`   | Logo and browser tab icon                                 |
| `lib/`       | Bundled third-party libraries                             |

## Third-party libraries

- [SheetJS](https://sheetjs.com) 0.20.3 (Apache-2.0) reads spreadsheets.
- [ExcelJS](https://github.com/exceljs/exceljs) (MIT) writes the styled Excel export.
