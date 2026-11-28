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

### New features

- Large worksheets: the row source mode (`rowSource`) lets the application give the rows of a worksheet, and a column
  window (`columnWindow`) renders only the columns near the view. Lazy loading keeps the rows in view in place, loads in
  the direction of the scroll, keeps frozen rows, and reports new rows with `onrowsattached`.
- Number formats of the application: `formatValue` gives the text of a cell, and `editValue` the text of its editor.
- Zoom with the `zoom` option and `setZoom`.
- Frozen rows stay below the header rows, and `setFreeze` changes the frozen rows and columns.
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

Compared with Jspreadsheet CE 5.0.4:

|                                  | Jspreadsheet CE 5.0.4                  | Gridwell                           |
| -------------------------------- | -------------------------------------- | ---------------------------------- |
| Runtime dependencies             | 2 (`jsuites`, `@jspreadsheet/formula`) | 0 (the formula engine is optional) |
| Packages installed               | 3                                      | 1                                  |
| Installed size                   | 1.15 MB                                | 0.44 MB                            |
| JavaScript a page loads, gzipped | 86.3 kB                                | 59.5 kB (-31%)                     |
| CSS a page loads, gzipped        | 15.2 kB                                | 8.1 kB (-47%)                      |

The page sizes are for the library without the formula engine. Both versions use the same engine, which adds 44.7 kB
gzipped. All the files were minified the same way with esbuild before gzip.

The speed is about the same. These are the median times in milliseconds in Chromium, over 9 runs, with 10 columns and
10,000 rows:

| Task                                    | Jspreadsheet CE 5.0.4 | Gridwell |
| --------------------------------------- | --------------------: | -------: |
| Create the grid                         |                  1568 |     1580 |
| Create a grid of 2,000 rows of formulas |                   350 |      309 |
| Sort a column                           |                  1846 |     1776 |
| Search                                  |                   227 |      245 |
| Set 500 values                          |                    89 |       93 |
| Insert 100 rows                         |                   530 |      576 |

The numbers were measured in November 2026, against `jspreadsheet-ce` 5.0.4 with `jsuites` 5.13.5.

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
