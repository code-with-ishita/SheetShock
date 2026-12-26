# SheetShock

**A crash test for spreadsheets.** SheetShock changes every number in an Excel file, one at a time, recalculates, and shows you which numbers your totals ignore.

![SheetShock finding nine ignored numbers in a budget](results.png)

## The problem

A spreadsheet can look perfect and still be wrong. A new row gets added below the range of a `SUM`. Someone types a number over a formula. An amount is saved as text. There is often no error message, just a wrong total that people then act on.

It happens to experts too. In a well-known 2010 economics paper, an average in the spreadsheet [accidentally left out five countries](https://spectrum.ieee.org/it-hiccups-of-the-week-excel-spreadsheet-error-heard-around-the-world).

## What it does

1. **Shocks every number.** Each typed number is changed four ways, and SheetShock records which formulas move.
2. **Finds the ignored ones.** If the numbers around it move a total and this one does not, it is flagged.
3. **Explains the cause.** Range too short, number typed over a formula, number stored as text, or a category label that matches nothing.
4. **Proves the fix.** A fix is only offered if, after applying it, the ignored number really moves the total.
5. **Re-tests the repaired copy.** You can then download it. Only the faulty cells and the results that depend on them change, and your formatting stays.

You can also click any number and shock it yourself.

## Run it

There is nothing to install and no internet connection is needed.

1. Click the green **Code** button on this page, then **Download ZIP**.
2. Unzip it.
3. Open `index.html` in Chrome or Edge.
4. Choose your own `.xlsx` file, or click one of the three sample workbooks.

To run the automated tests, use Node.js 18 or newer: `npm test`

## Sample workbooks

| File | What is in it |
|---|---|
| `tech-fest-budget.xlsx` | Four planted mistakes that turn a ₹7,250 shortfall into a ₹24,250 surplus |
| `research-average.xlsx` | An average that stops five rows early (invented figures) |
| `store-sales-healthy.xlsx` | No mistakes, to check that there are no false alarms |

## How it works

```
.xlsx file -> read cells and formulas -> recalculate -> shock each number
           -> compare with its neighbours -> find the cause -> prove a fix -> repaired .xlsx
```

- `engine.js` holds the crash test, the diagnosis and the repair. It has no page code, so it can be tested alone.
- `app.js` draws the page.
- `engine.test.js` has 24 tests, including healthy layouts that must not raise an alarm.

**Private by design.** There is no server, and nothing in the code uploads your file. As an extra safeguard, the page tells the browser to block background requests (`connect-src 'none'`).

## What it does not do

- It finds ignored numbers, not every kind of spreadsheet mistake. A clean result does not mean the sheet is perfect.
- An ignored number can be on purpose, so every fix can be switched off.
- Formulas it cannot recalculate are listed as not tested, and never cause a finding.
- It reads `.xlsx` and `.xlsm` files with up to 4,000 typed numbers.

Excel's own error checking looks at how formulas are *written*, and it can catch some of these mistakes too. SheetShock tests how the sheet *behaves*.

## Built with

[HyperFormula 3.5](https://github.com/handsontable/hyperformula) (GPLv3) for recalculation, [SheetJS](https://sheetjs.com) (Apache 2.0) for reading files, [fflate](https://github.com/101arrowz/fflate) (MIT) for zip files, and the [Barlow](https://github.com/jpt/barlow) font (OFL). All are included in this repo.

## Licence

GPL-3.0. See `LICENSE.txt`. Licences of the included libraries are in `THIRD-PARTY-LICENSES.txt`.
