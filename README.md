<img src="logo.svg" alt="Tie Sheet Maker logo" width="80">

# Tie Sheet Maker

Turn an Excel list of players into random knockout tie sheets (tournament brackets) or league fixtures, right in the browser.

**Live site: https://bitech5.github.io/tiesheet/**

![A knockout tie sheet for 13 players](docs/screenshot.png)

![A league with standings and fixtures](docs/league.png)

## Features

- Reads `.xlsx`, `.xls`, `.xlsm`, `.ods` and `.csv` files.
- Finds the heading row and guesses the name, club and category columns. You can change any of them.
- Makes a separate tie sheet for each category, such as gender and weight.
- Offers two formats: knockout, or league (round robin) where everyone in a category plays everyone else.
- Shuffles players with the browser's cryptographic random number generator.
- Knockout: can keep players from the same club apart in early rounds, spreads byes evenly, and moves a player on when you click them as the winner.
- League: plays each pair once or twice, with your own points for a win and a draw, and updates the standings as you type scores.
- Exports every tie sheet to one Excel workbook, or prints to paper or PDF.
- Remembers the last draw in your browser.

Your player list is never uploaded. The file is read on your own device, and the last draw is saved only in that browser's local storage.

## How to use

1. Open the [live site](https://bitech5.github.io/tiesheet/) and enter the tournament name.
2. Choose your Excel file, or drop it on the page. Use **Download a sample Excel file** to see an example.
3. Check the columns that were detected, and tick the ones that need separate tie sheets.
4. Choose **Knockout** or **League**, then click **Make random tie sheets**.
5. As matches finish, click the winners (knockout) or type the scores (league).
6. Click **Download Excel** or **Print / save PDF**.

**Draw again** makes a new random draw for the category shown, or for all of them.

### Example file

| Player Name | Club          | Gender | Weight Category |
| ----------- | ------------- | ------ | --------------- |
| Player 1    | Valley Club   | Male   | -54 kg          |
| Player 2    | Lakeside Club | Male   | -54 kg          |
| Player 14   | Lakeside Club | Female | -46 kg          |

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

The tests cover draws of 2 to 130 players, club separation, bye fairness, league fixtures and standings, changing results and reading player lists.

## How the knockout draw works

1. The bracket size is the smallest power of two that fits all the players. Empty places become byes.
2. Players are shuffled. If clubs are kept apart, they are then grouped by club, with the clubs in random order.
3. Players are dealt alternately into the two halves of the bracket, then into quarters, and so on. This places clubmates as far apart as the numbers allow and spreads the byes evenly.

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
