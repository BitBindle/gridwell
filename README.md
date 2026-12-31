# Gridwell

Gridwell is a JavaScript data grid with spreadsheet controls. It runs in the browser, has no dependencies, and works with
the keyboard and screen readers.

Gridwell started as a fork of [Jspreadsheet CE](https://github.com/jspreadsheet/ce) v5. It has its own code, releases
and issues now, and does not merge changes from upstream.

## Features

- Column types: text, numbers with masks, dropdowns, calendars, checkboxes, colors, images and rich text.
- Copy and paste with Excel and Google Sheets, undo and redo, and filling cells by dragging the selection corner.
- Sorting, search, column filters, pagination and lazy loading.
- Merged cells, comments, frozen rows and columns, nested headers, a toolbar and a context menu.
- Several worksheets in tabs.
- An ARIA grid. The keyboard reaches every control, and the selected cell is the focus. The application can add a note to
  the name of a cell (`cellNote`) and read a text through a live region (`announce`).
- Formulas through the optional `@jspreadsheet/formula` engine.
- Translations for nine languages.
- TypeScript typings.

## Changes from Jspreadsheet CE

Gridwell keeps the API names of Jspreadsheet CE v5, so most applications only change the package name. Below is what it
does differently. [UPGRADING.md](UPGRADING.md) has the details of each change that can break an application.

### No dependencies

- jSuites is gone. The context menu, toolbar, color picker, dropdown, calendar, rich text and image editors, and the
  number and date masks are part of Gridwell, so a page loads one script and one stylesheet.
- The formula engine `@jspreadsheet/formula` is an optional peer dependency. The application registers it with
  `gridwell.setFormulaEngine(formula)`, and a grid without formulas does not load its 140 KB.
- The number masks follow Excel, and a column with a `locale` formats with `Intl.NumberFormat`.
- Requests use `fetch`. The new `onbeforerequest` event can add headers, such as a token, or cancel a request. A worksheet
  whose `url` or `csv` request fails is still built from its other options.

### Accessibility

- The grid follows the ARIA grid pattern: roles, accessible names, `aria-selected`, and a roving `tabindex` on the
  selected cell, which has the focus.
- The controls (context menu, toolbar, pickers, dropdown, calendar, editors) have the ARIA roles and the keys of their
  widget patterns, and the keyboard reaches each of them.
- Keys go to the grid that has the focus, not to inputs next to it. Tab leaves the grid at the end of a row.
- `cellNote` adds a note to the accessible name of a cell, and `announce` reads a text through a live region, for example
  "B4 changed by another user".
  An application with its own live regions can leave out the region of the spreadsheet with `liveRegion: false`.

### New features

- Large worksheets: the row source mode (`rowSource`) lets the application give the rows of a worksheet, and a column
  window (`columnWindow`) renders only the columns near the view. Lazy loading keeps the rows in view in place, loads in
  the direction of the scroll, keeps frozen rows, and reports new rows with `onrowsattached`.
- `defaultAlignByClass` gives the cells their default alignment with a class on the table in place of an inline style on
  each cell, which saves memory in a large worksheet.
- Number formats of the application: `formatValue` gives the text of a cell, and `editValue` the text of its editor.
- Zoom with the `zoom` option and `setZoom`.
- Frozen rows stay below the header rows, and `setFreeze` changes the frozen rows and columns.
- The row numbers stay at the left edge when the worksheet scrolls to the right, as in Excel.
- Worksheets: `createWorksheet` at a position, with or without opening its tab, `moveWorksheet`, `renameWorksheet`, and
  `loadWorksheet` to build a worksheet again from new options.
- Merged cells: `replaceMerges` sets all merged ranges in one call, without dialogs or history.
- Collaboration: `shiftRows` and `shiftColumns` apply an insert or a delete made elsewhere, and `updateReferences: false`
  keeps the formula texts when cells move, for a server that changes the references itself.
- The `confirm` and `alert` options replace the dialogs of the browser.
- Translations by English text for nine languages, with `gridwell.setDictionary`.

### Fixes

Gridwell fixes many bugs of Jspreadsheet CE 5. Among them:

- Insert, delete and move keep the selection and an open editor on their cells, where Jspreadsheet kept the row and
  column numbers, so a value typed into a deleted row went into the row that moved up.
- Formula references follow inserts, deletes, moves and sorts, also with `$` signs, in footers and after an undo. A
  reference to a deleted cell becomes `#REF!`, as in Excel.
- A formula reads `$ 1,234.50` or `50%` as a number, but no longer reads `Room 12b` as `12`.
- Inserts, deletes, moves and their undo keep the merged ranges they do not cross.
- Row changes and undo work with pagination, lazy loading and filters, and a filter keeps its rows after an insert or a
  delete.
- Inserts, moves and deletes of rows and columns are faster.
- The text editor keeps the line breaks of a cell, and a column width of 0 stays 0.

### Code

- TypeScript in strict mode, with public typings that have no `any`.
- The worksheet and the spreadsheet are classes, and each feature (selection, editor, history, formulas, …) is a
  component that owns its state. [ARCHITECTURE.md](ARCHITECTURE.md) describes them.
- About 1,200 tests run in jsdom.

### Size and speed

Compared with Jspreadsheet CE 5.0.4 and the jSuites 5.13.5 it installs, measured in November 2026 with Gridwell 6.0.3:

|                                  | Jspreadsheet CE 5.0.4                  | Gridwell 6.0.3                     |
| -------------------------------- | -------------------------------------- | ---------------------------------- |
| Runtime dependencies             | 2 (`jsuites`, `@jspreadsheet/formula`) | 0 (the formula engine is optional) |
| Packages installed               | 3                                      | 1                                  |
| Installed size                   | 1.15 MB                                | 0.55 MB                            |
| JavaScript a page loads, gzipped | 85.8 kB                                | 83.1 kB (-3%)                      |
| CSS a page loads, gzipped        | 15.0 kB                                | 8.3 kB (-45%)                      |

The page sizes are for the library without the formula engine. Both versions use the same engine, which adds 44.1 kB
gzipped. All the files were minified the same way with esbuild before gzip. Gridwell's JavaScript holds the controls
that Jspreadsheet loads from jSuites, and the features of [New features](#new-features).

For the usual tasks the speed is about the same. These are the median times in milliseconds in Chromium 158, over 9
runs, with 10 columns and 10,000 rows, all of them in the table:

| Task                                    | Jspreadsheet CE 5.0.4 | Gridwell 6.0.3 |
| --------------------------------------- | --------------------: | -------------: |
| Create the grid                         |                  1451 |           1464 |
| Create a grid of 2,000 rows of formulas |                   568 |            499 |
| Sort a column                           |                  1402 |           1487 |
| Search                                  |                   277 |            188 |
| Set 500 values                          |                    87 |            100 |
| Insert 100 rows at the top              |                   441 |            430 |
| Delete 100 rows at the top              |                   466 |            374 |
| Move a row                              |                   428 |            391 |
| Undo the delete of 100 rows             |                   471 |            436 |

### Large worksheets

The difference shows with large worksheets. With lazy loading, both libraries keep a record for each cell but put only
some rows in the table. Gridwell inserts, deletes and sorts 1.5 to 2 times as fast, but creates the grid a little slower. These are the medians over 5 runs, with
10 columns and 100,000 rows:

| Task, with lazy loading       | Jspreadsheet CE 5.0.4 | Gridwell 6.0.3 |
| ----------------------------- | --------------------: | -------------: |
| Create the grid               |                  2939 |           3410 |
| Insert 100 rows at the top    |                  2612 |           1358 |
| Delete 100 rows in the middle |                  1639 |            753 |
| Sort a column                 |                  2708 |           1777 |

Beyond that, Jspreadsheet still builds a record for every cell. Gridwell's row source mode (`rowSource`) asks the
application for the rows near the view only, and its column window (`columnWindow`) also renders only the columns near
the view:

| Scenario                    | Jspreadsheet CE 5.0.4, lazy loading    | Gridwell 6.0.3, row source            |
| --------------------------- | -------------------------------------- | ------------------------------------- |
| 1,000,000 rows × 10 columns | 40.7 s, 563 MB of memory over the data | 0.05 s, 14 MB of memory over the data |
| 1,000 rows × 1,000 columns  | 3.9 s, 102,237 elements on the page    | 0.08 s, 5,886 elements on the page    |

The memory is the JavaScript heap after garbage collection, minus the 259 MB of the data array of the application.

### What Jspreadsheet CE gets wrong

Some calls give wrong results in Jspreadsheet CE 5.0.4:

| Action                                    | Jspreadsheet CE 5.0.4                               | Gridwell 6.0.3                   |
| ----------------------------------------- | --------------------------------------------------- | -------------------------------- |
| Delete row 2, which `=A2*10` refers to    | The formula keeps `A2`, now another cell            | `=#REF!*10`                      |
| Insert a row above `=$A$1*2`              | The formula keeps `$A$1`, now the new empty row     | `=$A$2*2`                        |
| Delete row 1, then undo                   | The formula `=A1+1` of row 1 comes back as `=A2+1`  | `=A1+1`                          |
| `=B1+1` where B1 is the text `01/02/2024` | 1022025: the digits of the text count as a number   | The text is not read as a number |
| A column with `width: 0`                  | 100 pixels wide                                     | Hidden, 0 pixels wide            |
| Edit a cell with a line break             | The editor is an `<input>` and drops the line break | A `<textarea>` keeps it          |

Gridwell has fixed many more bugs, listed in [UPGRADING.md](UPGRADING.md). Lazy loading still has a bug that both
libraries share: deleting rows that are in the table leaves it without rows to replace them
([#271](https://github.com/BitBindle/gridwell/issues/271)).

### How it was measured

Chromium 158 through Playwright, on a Linux machine with 4 CPUs. Each run creates a new page. The time covers the call
and the layout after it, not the creation of the data. The data has text and numeric columns: 5 columns of words with
numbers, and 5 columns of numbers.

## Installation

```bash
npm install @bitbindle/gridwell
```

```javascript
import gridwell from '@bitbindle/gridwell';
import '@bitbindle/gridwell/dist/jspreadsheet.css';
```

Or load the files from a CDN. The script sets the global `gridwell`:

```html
<script src="https://cdn.jsdelivr.net/npm/@bitbindle/gridwell/dist/index.js"></script>
<link rel="stylesheet" href="https://cdn.jsdelivr.net/npm/@bitbindle/gridwell/dist/jspreadsheet.css" />
```

The toolbar and some controls show [Material Icons](https://fonts.google.com/icons):

```html
<link rel="stylesheet" href="https://fonts.googleapis.com/css?family=Material+Icons" />
```

## Usage

```html
<div id="spreadsheet"></div>
```

```javascript
gridwell(document.getElementById('spreadsheet'), {
    worksheets: [
        {
            data: [
                ['Jazz', 'Honda', '2019-02-12', true, 2000],
                ['Civic', 'Honda', '2018-07-11', true, 4000.01],
            ],
            columns: [
                { type: 'text', title: 'Car', width: 120 },
                { type: 'dropdown', title: 'Make', width: 160, source: ['Alfa Romeo', 'Audi', 'BMW', 'Honda'] },
                { type: 'calendar', title: 'Available', width: 140 },
                { type: 'checkbox', title: 'Stock', width: 80 },
                { type: 'numeric', title: 'Price', width: 120, mask: '$ #,##0.00' },
            ],
        },
    ],
});
```

`gridwell()` returns the worksheets. Each worksheet has the methods that read and change it, such as `getData()`,
`setValue('A1', 'Text')` and `insertRow()`.

## Formulas

The formula engine is a separate package. Install it and register it once, before you create a grid. Without an engine,
a formula shows `#ENGINE`.

```javascript
import gridwell from '@bitbindle/gridwell';
import formula from '@jspreadsheet/formula';

gridwell.setFormulaEngine(formula);
```

## Number formats of the application

The options `formatValue` and `editValue` let the application show a value in its own format. `formatValue` gives the
text of a cell, and `editValue` gives the text of the editor. The cell keeps its value. A hook that returns `undefined`
leaves the value to the mask of the column.

```javascript
gridwell(element, {
    worksheets: [{ data: [[45658]] }],
    formatValue: (worksheet, x, y, value) => (typeof value === 'number' ? toDateText(value) : undefined),
    editValue: (worksheet, x, y, value) => (typeof value === 'number' ? toDateText(value) : undefined),
});
```

## Translations

`gridwell.setDictionary` translates the texts of the grid: the context menu, the toolbar, the editors, the search, the
pagination, and the names of the months and the days. It takes the translations by English text. The package has
translations in `resources/lang`: German, Danish, French, Italian, Polish, Portuguese, Vietnamese and Chinese.
`en_GB.json` lists all the texts.

```javascript
import de from '@bitbindle/gridwell/resources/lang/de_DE.json';

gridwell.setDictionary(de);
```

The short name of May is `May (short)`, because it is the same as the full name in English.

## Upgrading from Jspreadsheet CE

The API keeps the names of Jspreadsheet CE v5, but some of it has changed (see
[Changes from Jspreadsheet CE](#changes-from-jspreadsheet-ce)). [UPGRADING.md](UPGRADING.md) lists each
breaking change and what to do instead.

## Development

You need Node 22.22 or later.

```bash
npm install
npm start          # dev server on port 8000
npm test           # build, then run the tests
npm run lint       # ESLint and the import cycle check
npm run typecheck
```

The repository also has a dev container (`.devcontainer/`) with Node 24, pnpm, the GitHub CLI and Claude Code. It
installs the packages with `pnpm install`, so run the scripts with `pnpm` there (`pnpm start`, `pnpm test`, …). The
logins of `gh` and `claude` are kept in volumes when the container is rebuilt.

The tests run in jsdom and cover 96% of the lines. CI fails when a file has less than 85% of its lines or 75% of its
branches covered.

[AGENTS.md](AGENTS.md) describes the code and the conventions, and [ARCHITECTURE.md](ARCHITECTURE.md) describes the
classes.

## License

MIT. See [LICENSE](LICENSE). Gridwell includes code from Jspreadsheet CE, © Jspreadsheet Ltd.
