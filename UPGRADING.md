# Upgrading to version 6

Version 6 reorganises the code into classes that own their state (see [ARCHITECTURE.md](ARCHITECTURE.md)). This file
lists the changes that can break an application, and what to do instead. Each step of the reorganisation adds to it.

## The package is @bitbindle/gridwell

The fork is called Gridwell, and its package is `@bitbindle/gridwell`, not `jspreadsheet-ce`. Install it and change the
imports; the API keeps its names:

```js
// Version 5
import jspreadsheet from 'jspreadsheet-ce';
import 'jspreadsheet-ce/dist/jspreadsheet.css';

// Version 6
import jspreadsheet from '@bitbindle/gridwell';
import '@bitbindle/gridwell/dist/jspreadsheet.css';
```

- The script of the bundle sets the global `gridwell` as well as `jspreadsheet`.
- There is no Vue wrapper. `@jspreadsheet-ce/vue` was a component that called `jspreadsheet()` in `mounted`: call
  `gridwell()` on an element of your component instead. The repository no longer has the `<jspreadsheet>` web
  component example (`src/webcomponent.js`) or the documentation of version 4 (`docs/`).
- "About" in the context menu shows `Gridwell`, and the link below the table (`worksheet.ads`) goes to the repository of
  the fork.
- The package has only `dist/` and `resources/lang/`, with the README and the license.

## Worksheets and spreadsheets are class instances

`jspreadsheet()` still returns the array of worksheets, and each worksheet still has `parent`, its spreadsheet. Both
are now instances of the `Worksheet` and `Spreadsheet` classes, and their methods are on the prototype instead of on
each instance.

- **A method needs its worksheet as `this`.** The methods used to be bound to their worksheet, so a method taken off
  the worksheet still worked. Now it does not:

    ```js
    // Version 5
    const getData = worksheet.getData;
    getData();

    button.onclick = worksheet.undo;

    // Version 6
    const getData = () => worksheet.getData();

    button.onclick = () => worksheet.undo();
    ```

    The same holds for the methods of a spreadsheet, such as `getConfig` and `setConfig`.

- **The methods are not own properties.** `Object.keys(worksheet)`, `{ ...worksheet }` and `Object.assign({}, worksheet)`
  no longer include the methods. `worksheet.getData` still finds them, and assigning a method to one worksheet still
  replaces it for that worksheet only.

- **A worksheet has its methods from the start.** Version 5 added them while it built the worksheet. Calling a method
  before the `onload` event is still not supported: the worksheet has no table yet.

## The undo history is an object

`worksheet.history` used to be the array of records, with the position in `worksheet.historyIndex` and the flag that
stops new records in `worksheet.ignoreHistory`. It is now an object that holds all three:

| Version 5                                               | Version 6                     |
| ------------------------------------------------------- | ----------------------------- |
| `worksheet.history`                                     | `worksheet.history.records`   |
| `worksheet.historyIndex`                                | `worksheet.history.index`     |
| `worksheet.ignoreHistory`                               | `worksheet.history.ignore`    |
| `worksheet.historyIndex >= 0`                           | `worksheet.history.canUndo()` |
| `worksheet.historyIndex < worksheet.history.length - 1` | `worksheet.history.canRedo()` |
| `worksheet.history = []; worksheet.historyIndex = -1;`  | `worksheet.history.clear()`   |

`worksheet.history.add(record)` keeps a record, as the library does for each change. `worksheet.undo()` and
`worksheet.redo()` work as before, and the `onundo` and `onredo` events still get the record.

## What a worksheet copied is in its clipboard

The text that a worksheet copied last, the styles of the copied cells and the hidden textarea were fields of the
worksheet. They are now in `worksheet.clipboard`:

| Version 5              | Version 6                      |
| ---------------------- | ------------------------------ |
| `worksheet.data`       | `worksheet.clipboard.data`     |
| `worksheet.style`      | `worksheet.clipboard.style`    |
| `worksheet.hashString` | `worksheet.clipboard.hash`     |
| `worksheet.textarea`   | `worksheet.clipboard.textarea` |

`worksheet.clipboard.data` is an empty string before the first copy, where `worksheet.data` was undefined. A cancelled
copy and `download()` no longer change it. `worksheet.copy()` and `worksheet.paste()` work as before.

## The cell editor is an object

`worksheet.edition` was `null`, or an array with the cell that is being edited, its HTML before the editor opened, and
its column and row as text. It is now `worksheet.editor`:

| Version 5                        | Version 6                   |
| -------------------------------- | --------------------------- |
| `worksheet.edition` (to test it) | `worksheet.editor.isOpen()` |
| `worksheet.edition[0]`           | `worksheet.editor.cell`     |
| `worksheet.edition[1]`           | `worksheet.editor.html`     |
| `parseInt(worksheet.edition[2])` | `worksheet.editor.x`        |
| `parseInt(worksheet.edition[3])` | `worksheet.editor.y`        |

`x` and `y` are numbers. `worksheet.editor.cell` is `null` when no editor is open, where `worksheet.edition` was `null`
or, before the first editor, undefined. `openEditor()`, `closeEditor()`, the editor events and the custom editors work as
before.

## The selection is an object

The fields of the selection are now in `worksheet.selection`, a `Selection` object. The array that `worksheet.selection`
held, the cells of the area that the corner fills, is `worksheet.selection.fill`.

| Version 5                     | Version 6                         |
| ----------------------------- | --------------------------------- |
| `worksheet.selectedCell`      | `worksheet.selection.range`       |
| `worksheet.selectedContainer` | `worksheet.selection.bounds`      |
| `worksheet.highlighted`       | `worksheet.selection.highlighted` |
| `worksheet.selection`         | `worksheet.selection.fill`        |
| `worksheet.activeCell`        | `worksheet.selection.activeCell`  |
| `worksheet.focusInGrid`       | `worksheet.selection.focusInGrid` |

`worksheet.selection.range` is `null` before a cell is selected, where `worksheet.selectedCell` was undefined, and
`worksheet.selection.highlighted` is an empty array before the first selection. `getSelection()`, `getSelected()`,
`updateSelectionFromCoords()`, `resetSelection()` and the selection events work as before.

## Insert, delete and move keep the selection and the editor on their cells

After `insertRow`, `insertColumn`, `deleteRow`, `deleteColumn`, `moveRow`, `moveColumn`, and their undo and redo, the
selection and an open editor stay on their cells. After a move, each end of a larger selection stays on its cell, and a
move inside the selection keeps its rows and columns, so a selection of whole rows or columns stays whole. The active
cell can then be another cell. An insert after the last column or row adds the new columns or rows to a selection of
whole rows or columns. Version 5 kept the row and
column numbers, so the selection and the editor moved to other cells, and a value typed into a deleted row went into the
row that moved up.

- `getSelection()` gives the new position of the selected cells.
- After an insert at the end, a selection of whole rows or columns includes the new columns or rows.
- A delete removes the selection if a selected cell is deleted, also when the selection is inside the deleted rows or
  columns. Version 5 kept such a selection.
- An editor in a deleted row or column closes without a save: `oneditionend` gets `false` for the save, and no
  `onchange` fires. Version 5 left it open.

No option keeps the old behavior, because it put values into the wrong cells.

## Shift, Ctrl and Delete use only a current selection of whole rows or columns

This changes the result for users who press Shift or Ctrl on row numbers or headers, or press Delete, and for
applications that read `worksheet.selection.row` or `worksheet.selection.column`.

A press on a row number or a header starts a selection of whole rows or columns. Version 5 remembered that row or
column after a selection of other cells with the keyboard, `updateSelectionFromCoords` or `selectAll`.

- Delete deletes rows or columns only while the selection is of whole rows or columns that a press started. Version 5
  deleted the row of a single cell after a press on its row number and an arrow key.
- A Shift or Ctrl press on a row number or a header, after a selection that does not start at a pressed row number or
  header, extends that selection from its first row or column. Version 5 extended from the row or column of an earlier
  press, or selected only the pressed row or column. On macOS, a Ctrl press is the usual secondary press.
- A drag over the row numbers or headers extends whole rows or columns only from a current selection of whole rows or
  columns.
- `worksheet.selection.row` and `worksheet.selection.column` can still keep an earlier press. The new methods
  `rowAnchor()` and `columnAnchor()` give them only while they count.

No option keeps the old behavior, because it deleted rows that the user did not select.

## The formula chain is an object

`worksheet.formula`, the list of the cells whose formulas refer to each cell, is now `worksheet.formulas.chain`. It is
an object, where `worksheet.formula` was an array used as an object, so it has no `length` and no array methods. An
entry that a reference loop ended is an empty array, where it was an empty text. `worksheet.formulas.add(cell,
dependent)` adds to the chain, and `worksheet.formulas.rename(references)` renames its cells. `executeFormula()` and the
calculation of formulas work as before.

## The rows that a worksheet shows are in its view

The state of the search, the filters and the pagination is now in `worksheet.view`, a `View` object:

| Version 5              | Version 6                   |
| ---------------------- | --------------------------- |
| `worksheet.results`    | `worksheet.view.results`    |
| `worksheet.filters`    | `worksheet.view.filters`    |
| `worksheet.pageNumber` | `worksheet.view.pageNumber` |

`worksheet.view.pageNumber` is `0` from the start, also without pagination, where `worksheet.pageNumber` was undefined
until the worksheet had pagination. `worksheet.view.results` is `null` from the start. `search()`, `resetSearch()`,
`openFilter()`, `resetFilters()`, `page()` and the `onupdateresult` and `onchangepage` events work as before.
The search input, the filter row and the pagination controls stay on the worksheet (`searchInput`, `filter`,
`pagination`).

## The state of a mouse gesture is in its pointer

The state of a press on a header, a row number or the selection corner is now in `worksheet.pointer`, a `Pointer`
object, and in `worksheet.selection`:

| Version 5                  | Version 6                    |
| -------------------------- | ---------------------------- |
| `worksheet.resizing`       | `worksheet.pointer.resizing` |
| `worksheet.dragging`       | `worksheet.pointer.dragging` |
| `worksheet.cursor`         | `worksheet.pointer.cursor`   |
| `worksheet.selectedCorner` | `worksheet.pointer.corner`   |
| `worksheet.selectedHeader` | `worksheet.selection.column` |
| `worksheet.selectedRow`    | `worksheet.selection.row`    |

Each is `null`, or `false` for `corner`, before the first press, where the fields of version 5 were undefined. The
resize, the move of columns and rows, the fill with the selection corner and their events work as before.

## The keys go to the grid that has the focus

The keys go to the active worksheet, `jspreadsheet.current`. A press on a worksheet made it the active worksheet, and
now the focus does too: when the focus moves into another worksheet, for example with Tab, that worksheet becomes the
active worksheet. The worksheet that was active closes its editor and loses its selection, as after a press on the
other worksheet, and a focused cell becomes the selection of a worksheet without one. The focus on the tabs or the
toolbar of a spreadsheet changes nothing.

The keys on an element outside the spreadsheet, such as an input or a button next to the grid, no longer go to the
grid when no editor is open. Before, only the keys on a `jss_object` control stayed out of the grid, and typing in an
input after Tab out of the grid opened the editor of the selected cell. The keys with the focus on the body still go
to the grid. The keys on a `jss_object` control inside the grid go to the grid too, unless the spreadsheet option
`ignoreObjectKeys` is `true`.

## The typings declare only the public fields

The TypeScript typings no longer declare the fields that only the library uses. The fields are still on the worksheet,
so JavaScript code works as before, but TypeScript code that reads them no longer compiles:

| Field                             | Instead                                   |
| --------------------------------- | ----------------------------------------- |
| `worksheet.cols`                  | `getWidth()` and `setWidth()`             |
| `worksheet.colgroupContainer`     | `getWidth()` and `setWidth()`             |
| `worksheet.corner`                | none: the corner is part of the selection |
| `worksheet.headerContainer`       | `worksheet.headers`, the header cells     |
| `worksheet.ads`                   | none                                      |
| `jspreadsheet.timeControl`        | none                                      |
| `jspreadsheet.timeControlLoading` | none                                      |
| `jspreadsheet.isMouseAction`      | none                                      |

Code that still needs one of these fields can cast the worksheet, for example `(worksheet as any).corner`, but the
fields can change in any version. `WorksheetInstance` and `SpreadsheetInstance` are the types of the `Worksheet` and
`Spreadsheet` instances.

## The methods of the tabs are on the prototype

`spreadsheet.element.tabs`, the tabs of the worksheets, is now an instance of a class, and its methods (`open`,
`create`, `remove`, `getActive` and the others) are on the prototype, as for the worksheets. A method taken off the
object needs the object as `this`: use `() => tabs.open(1)` instead of `const open = tabs.open`. `Object.keys(tabs)` no
longer includes the methods. Assigning a method to the object still replaces it, also for the calls that the tabs make.

## The typings have no any

The TypeScript typings no longer use `any`. JavaScript code works as before, but TypeScript code can need a check or a
cast where it relied on `any`:

| Typing                                          | Version 5                         | Version 6                                               |
| ----------------------------------------------- | --------------------------------- | ------------------------------------------------------- |
| `MetaInformation`                               | `Record<string, any>`             | `Record<string, unknown>`                               |
| The other properties of `HistoryRecord`         | `any`                             | `unknown`                                               |
| The data of `onsave`                            | `any`                             | `unknown`: the rows, or what `onbeforesave` returned    |
| `executeFormula()`                              | `any`                             | `unknown`                                               |
| `dispatch()`                                    | any event name, returns any       | the events of `SpreadsheetOptions` with their arguments |
| `onevent` of the options and of plugins         | `(event: string, ...rest: any[])` | `EventListener`: one signature for each event           |
| The first argument of a context menu `onclick`  | `any`                             | `HTMLDivElement`, the element of the item               |
| The toolbar and picker instances of the toolbar | `Record<string, any>`             | `ToolbarInstance` and `PickerInstance`                  |
| The other properties of a toolbar item          | `any`                             | `unknown`                                               |
| Other properties of `jspreadsheet`              | `any`                             | not declared                                            |

- **onevent.** `EventListener` has one signature for each event: the name of the event, then the arguments of its
  handler. A handler can name fewer parameters than an event gives (#133). The parameters have the types of all the
  events together: `event` is an `EventName`, and the second parameter is a `WorksheetInstance` or, for events such as
  `onbeforesave`, the `SpreadsheetInstance`:

    ```ts
    onevent: function (event, instance) {
        console.log(event, instance);
    },
    ```

    A parameter that the shortest events do not give, such as the third, must be optional:
    `(event, instance, cell?) => …`. To narrow the arguments with a test of the name, take them as `EventArguments`:

    ```ts
    onevent: function (...args: jspreadsheet.EventArguments) {
        if (args[0] === 'onchange') {
            const [, worksheet, cell, x, y, value] = args; // WorksheetInstance, HTMLTableCellElement, number, …
        }
    },
    ```

    Without the type, `(...args) => …` gets no narrowing. A handler declared as `(event: string, ...rest: unknown[])`
    still fits. A handler that declares a worksheet as its second parameter does not fit, because some events give the
    spreadsheet there.

- **dispatch.** It takes the name of an event of `SpreadsheetOptions` and the arguments of its handler. To dispatch an
  event of your own, cast the name, for example `worksheet.dispatch('oncustom' as jspreadsheet.EventName, worksheet)`.

## setConfig takes the options to change

The typings of `setConfig` take only the options to change. On a worksheet they are the options of a worksheet, or with
`spreadsheetLevel` set to `true` the options of the spreadsheet. A TypeScript call that gives a worksheet an option of
the spreadsheet without `spreadsheetLevel` no longer compiles, because the worksheet would keep the option without using
it.

## The boolean options must be booleans

The library compares the boolean options with `true` and `false` strictly (`===`). Version 5 compared them loosely, so `1`
and `'1'` counted as `true`, and `0`, `''` and `'0'` as `false`. Give these options `true` or `false`, as the typings
declare. This applies to the options of a spreadsheet, a worksheet and a column, such as `editable`, `search`,
`filters`, `lazyLoading`, `tableOverflow`, `wordWrap`, `readOnly`, `fullscreen`, `allowInsertRow`, `allowInsertColumn`,
`allowDeleteRow`, `allowDeleteColumn`, `selectionCopy`, `columnSorting`, `columnDrag`, `columnResize`, `rowDrag`,
`rowResize`, `secureFormulas`, `parseFormulas`, `autoCasting`, `autoIncrement`, `allowExport`, `allowComments`,
`csvHeaders`, `persistence` and `about`.

```js
// Version 5: 0 disabled editing
jspreadsheet(element, { worksheets: [{ editable: 0 }] });
// Version 6
jspreadsheet(element, { worksheets: [{ editable: false }] });
```

The values of the cells are still compared loosely where the library reads them: `1`, `'1'`, `true` and `'true'` check a
checkbox, and a text that is a number equals the number.

## getValue returns null for a cell that is missing

`getValue` and `getValueFromCoords` return `null` for a cell outside the data, also when the row exists and the column
does not. Version 5 returned `undefined` for a column that the row did not have, and `null` for a cell that held the
text `undefined` (#36, #49). An application that checked the result with `=== undefined` checks it with `== null`.

## Any handler can cancel an action

An event calls the `onevent` option, then the handler of the event in the options, then the `onevent` of each plugin.
Version 5 returned the result of the last one, so a plugin whose `onevent` returned nothing made an `onbefore…` handler
that returned `false` cancel nothing (#37). The result of an event is now `false` when any of them returns `false`, and
otherwise the last result that is not `undefined`. A plugin's `onevent` that returns `false` cancels the action too.

## A read-only cell gives no change

`setValue`, `setValueFromCoords`, a paste and a fill leave a read-only cell as it is. Version 5 still put a record for
the cell in the history and in `onafterchanges`, with the coordinates and without a value (#58). Now a cell that did
not change has no record: `onafterchanges` has only the cells that changed, and when no cell changed it does not occur
and the history gets no entry.

## onbeforechange can cancel a change

Returning `false` from `onbeforechange` cancels the change of the cell, as `false` cancels the other `onbefore…` events.
Version 5 wrote `false` into the cell instead (#38). Another value that the handler returns is still written instead of
the new value. A handler that wants the cell to hold `false` returns nothing when the new value is `false`; it cannot
replace another value with `false`.

## The change events get the column and row as numbers

`onbeforechange`, `onchange`, the records of `onafterchanges` and the records of the history get the column and row of
the cell as numbers. Version 5 gave them as text after a typed edit, a click on a checkbox, the Delete key, Ctrl+X and
`setValue` with a cell element, and as numbers after the other changes (#52). An application that compared them with
text, such as `x === '2'`, compares them with numbers. In the typings, `CellChange.x` and `CellChange.y` are numbers,
and `CellChange.value` can be `undefined`, as the new value of `onchange` can.

## The persistence events occur for an undo and a redo

With `persistence`, an undo or a redo posts the cells it changed. Version 5 posted them without `onbeforesave` and
`onsave`, because undo and redo set `ignoreEvents` (#57). `onbeforesave` and `onsave` now occur while `ignoreEvents` is
set, so `onbeforesave` can change or cancel every post.

## Loading the comments option is not a change

The `comments` option of a worksheet is loaded without an entry in the undo history and without `oncomments`, as the
`style` option is. Version 5 added a `setComments` entry while it built the worksheet, so an undo right after loading
removed the comments, and it called `oncomments` for them (#87).

## A footer formula runs without coordinates

A formula in a footer runs as `executeFormula` without coordinates: `onbeforeformula` and `formulaEngine` get `undefined`
as `x` and `y`. Version 5 gave them the position of a data cell, the number of rows plus the column, so a footer formula
that referred to that cell showed `#ERROR`, and the footer was in the formula chain under the name of that cell (#18).
A footer shows the result of its formula, or its text, without the mask of a column.

## setStyle trims the values

`setStyle` with an object and the `style` option trim the value of each declaration, as they trim the property, so
`color: red` sets `red`. Version 5 set `' red'`: setting the same style again did not toggle it off (#67). The history
and `onchangestyle` get the trimmed value, for example `color:red` for `color: red`.

## Tab moves the focus out of the grid at the end of a row

Tab on the last column and Shift+Tab on the first column keep their default action, so the focus moves to the control
after or before the grid, as the WAI-ARIA grid pattern asks (#28). Version 5 kept the focus in the grid, and Tab on the
last column inserted a column. The option `allowManualInsertColumn` has no effect any more. To add a column with the
keyboard, an application handles a key itself and calls `insertColumn`.

## The clipboard textarea has no id

The hidden textarea that a worksheet uses for the clipboard has no `id` any more. Version 5 gave the textarea of every
worksheet the id `jss_textarea`, so a page with two worksheets had duplicate ids (#68). Select it by its class,
`.jss_textarea`, or through `worksheet.clipboard.textarea`.

## jspreadsheet throws for a table without a parent

`jspreadsheet(table, options)` replaces the table with a div in its parent. When the table has no parent, for example
before it is added to the document, it now throws an `Error` (#55). Version 5 failed in a promise: it returned an empty
array, created no spreadsheet and gave an unhandled rejection. Add the table to an element before you call
`jspreadsheet`.

## A formula reads only formatted numbers as numbers

A formula reads the text of a referenced cell as a number when the text is a number with symbols around it, such as
`$ 1,234.50`, `1 234,5 €` (with `decimal: ','` on the column) or `50%` (#129). Version 5 kept every digit of any text,
so `Room 12b` was `12` and the date `01/02/2024` was `1022024`. Such texts are now texts, as in Excel. A formatted zero,
such as `$ 0`, is now the number `0` instead of its text. Set `autoCasting: false` to read every text as text.

## The application registers the formula engine

`@jspreadsheet/formula` is no longer a dependency of `jspreadsheet-ce`, and the bundle no longer looks for it in the
global `formula` or with `require`. It is an optional peer dependency. An application that uses formulas installs it and
registers it once, before it creates the spreadsheets:

```javascript
import formula from '@jspreadsheet/formula';

jspreadsheet.setFormulaEngine(formula);
```

With the scripts of a CDN, call `jspreadsheet.setFormulaEngine(formula)` after the script of the engine. Without an
engine, a formula shows `#ENGINE`, which Excel never shows, and the console says once why. `executeFormula` also returns
`'#ENGINE'`. The `formulaEngine` option of a spreadsheet still replaces the engine, and needs none to be registered. A
spreadsheet without formulas no longer needs the 140 KB of the engine.

## Translate with jspreadsheet.setDictionary

Jspreadsheet keeps its own dictionary and no longer reads the dictionary of jSuites. An application that called
`jSuites.setDictionary`, or set `document.dictionary`, to translate the texts of the spreadsheet calls
`jspreadsheet.setDictionary` instead. It takes the same object. An empty translation shows the English text again.

## The requests are sent with fetch

The worksheet loads the `csv` and `url` options and the `url` of a dropdown column, and posts the changes of the
`persistence` option, with `fetch` in place of `jSuites.ajax`. The requests have the same method, body and
`X-Requested-With` header, but a GET request no longer has the header `Content-Type: text/json`. The `beforeSend`
handlers of `jSuites.ajax` and `document.ajax` no longer see these requests: to add a header, such as a token, use the
new `onbeforerequest` event, which gets the worksheet, the url and the options of `fetch`. It can change the options,
return others, or return `false` to cancel the request.

```javascript
jspreadsheet(element, {
    worksheets: [{ url: '/data' }],
    onbeforerequest(worksheet, url, options) {
        options.headers.Authorization = `Bearer ${token}`;
    },
});
```

A request that fails, or that the server answers with a status that is not 2xx, is logged with `console.error`. A
worksheet whose `csv` or `url` request fails is now built with its other options, such as `data` and `minDimensions`;
before, it was never built. A dropdown column whose `url` fails is now created without its source, where a network error
left the worksheet without its table before.

## The masks show numbers and dates without jSuites

The masks of the columns (`mask`, `format`, and `locale` with `options`) and the formats of the calendar columns are read
by Jspreadsheet, not by `jSuites.mask` and `jSuites.calendar`. The number formats follow Excel, and some cells show
other texts than before:

- A column with a `locale` shows what `Intl.NumberFormat` gives with its `options`: `$3.00` for 3 in US dollars, where
  jSuites showed `$3` (issue #136). Its `decimal` option no longer replaces the `options` of the locale.
- The second section of a mask, for the negative numbers, shows the number without its minus, as in Excel: `0;[Red]0`
  shows 5 in red for -5, and `0;[Red](0)` shows `(5)`. The parentheses are those of the section; Jspreadsheet no longer
  adds them when the section has one. A color, such as `[Red]`, now applies to the section it is in, also the first.
- Without a section for the negative numbers, the minus goes before the symbols: `-$ 5.00` for -5 with `$ #,##0.00`.
- A text that is not a number shows as it is, where jSuites showed an empty text or only its digits (`12` for `a1b2`).
- A number in scientific notation shows as in Excel, such as `1.23E+03` for `0.00E+00`, where jSuites showed `1.23e+3`.

The editor of a cell with a mask shows the number without the symbols of the mask, such as `1234.5` for `$ 1,234.50`,
with the decimal separator of the mask, and a percentage with its percent sign, such as `12.5%`. The editor no longer
masks the text as it is typed, and the column option `disabledMaskOnEdition` has no effect. A number that is typed with
or without the symbols of the mask is saved as a number, and a text that is not a number is saved as it is typed, where
jSuites saved an empty value or the digits of the text.

The dates of the calendar columns, and of the date masks, are written and read with the same tokens. These change:

- `HH12` shows midnight as `12:00 AM`, where jSuites showed `00:00 AM`.
- `YY` reads 00 to 29 as 2000 to 2029 and 30 to 99 as 1930 to 1999, as Excel does, where jSuites read all of them in
  this century.
- A text that is not a date in the format of the column shows as it is, and a pasted text that is not a date in the
  format empties the cell, as before. A pasted date in the ISO format, such as `2024-03-05`, is now kept, where jSuites
  read a wrong date from it in a column with another format.
- `jSuites.calendar.extractDateFromString` and `jSuites.calendar.getDateString` are no longer called, so a change to them
  does not change the cells.

## The context menu works without jSuites

The context menu is shown by Jspreadsheet, not by `jSuites.contextmenu`. It keeps the class names of jSuites
(`jcontextmenu`, `jcontextmenu-focus`, `jcontextmenu-disabled`, `jcontexthassubmenu`), its place and its look, and the
element still keeps the menu as `contextmenu`, with `open(e, items)`, `create(items)`, `close()` and `isOpened()`. These change:

- The title of an item is shown as text. jSuites wrote it with `innerHTML`, so a title with HTML now shows the tags.
- The menu has the roles of an ARIA menu (`menu`, `menuitem`, `separator`), and a disabled item has `aria-disabled`. When
  the menu opens, the focus moves to its first item; when it closes after an item is chosen, or with Escape, the focus
  goes back to the element that had it.
- The keys move in the menu: the arrows, Home and End move between the items, Enter and Space choose an item, the right
  arrow opens a submenu and the left arrow closes it, Escape closes the menu and Tab closes it and moves the focus on.
  These keys no longer go to the grid while the menu has the focus.
- A menu opened with the keyboard (the menu key or Shift+F10) opens under the selected cell, not in the corner of the
  window.
- The release of the right button no longer chooses the item under the pointer.
- The `onclick` of an item gets the release of the mouse, or the `KeyboardEvent` of the key that chose it. Its type is
  `(element: HTMLDivElement, e: MouseEvent | KeyboardEvent) => void`. The menu closes before `onclick` runs.
- The menu has no `options.onclick`, which jSuites called after each chosen item.

## The toolbar and the color picker work without jSuites

The toolbar, the pickers of its select items and the color picker are shown by Jspreadsheet, not by `jSuites.toolbar`,
`jSuites.picker` and `jSuites.color`. They keep the class names of jSuites (`jtoolbar`, `jtoolbar-item`, `jpicker`,
`jpicker-focus`, `jcolor`, `jcolor-focus`, …) and their look, and the elements still keep them as `toolbar`, `picker`
and `color`. These change:

- The toolbar has the methods `create`, `update`, `selectItem`, `setReadonly`, `get`, `show`, `hide` and `destroy`. It
  no longer moves the items that do not fit into a menu, so `refresh`, `open` and `close` are gone, and so are
  `setBadge` and the options `responsive`, `badge`, `title`, `app` and `container`. `hide` and `show` no longer slide
  the toolbar.
- The content of a `label` item, and the icon name of an item, are shown as text. jSuites wrote them with `innerHTML`.
- An option of a select item without `render` is shown as text. `render` still gives HTML, or an element.
- The typings of `render` of a select item are corrected: its second argument is the element of the option in the list, or `null` for the option that the picker shows, not the picker, and it can give an element. A `render` that declares the picker as its second argument fails the type check.
- The options of a picker have `aria-selected`, and the picker has `isOpened()`. The pickers no longer have the
  options `header`, `grid`, `height`, `onmouseover` and `onselect`, nor `setOptions`, `getLabel` and `setLabel`, nor
  the `val` and `change` properties on their element.
- The color picker has a grid of colors with the ARIA grid pattern (the arrows, Home and End move between the colors,
  and Enter and Space choose one), an input for any other color, and Reset and Done buttons. The Spectrum and Sliders
  tabs are replaced by that input, which opens the color dialog of the browser. The picker no longer fills the bottom
  of the screen on a small screen, and has no `fullscreen` option, no `setOptions` and `toHex` methods, and no `val`
  and `change` properties on its element.
- When the color picker opens, the focus moves to the chosen color, or to the first; when it closes, the focus goes
  back to its element. The focus leaving the picker closes it.
- The color items of the toolbar open their picker with Enter and Space each time; jSuites opened it from the keyboard
  only the first time.
- In the editor of a color column, Escape on the picker closes the editor without saving, as on the input. The options
  of the column (`palette`, `placeholder`, `closeOnChange`, `doneLabel`, `resetLabel`, `onopen`, `onchange`) are still
  given to the picker. The texts of the buttons are translated with `jspreadsheet.setDictionary` (`Reset`, `Done`).

## The dropdown works without jSuites

The editor of a dropdown column and the filters of the columns are shown by Jspreadsheet, not by `jSuites.dropdown`.
They keep the class names of jSuites (`jdropdown`, `jdropdown-header`, `jdropdown-item`, `jdropdown-selected`,
`jdropdown-cursor`, …) and the look of its default mode, and the element still keeps the dropdown as `dropdown`, with
`getValue(asArray)`, `getText()`, `setValue(value)`, `open()`, `close(ignoreEvents)`, `isOpened()`, `reset()` and
`find(text)`. These change:

- The dropdown has the roles of an ARIA combobox: the header is a `combobox` with `aria-expanded` and
  `aria-activedescendant`, the list is a `listbox` (with `aria-multiselectable` for a column with `multiple`), the
  items are `option`s with `aria-selected`, and a group is a `group` named by its title. The header of a filter is named
  "Filter column" and the title of the column, with the new label `labels.filterColumn`.
- The keys: the arrows move between the items, Page Up and Page Down by seven, Home and End to the first and the last
  (not with `autocomplete`, where they move in the text), and a letter to the next item that starts with it (not with
  `autocomplete`, where it types). Enter chooses the item, or with `multiple` adds it or removes it; Space does the same
  with `multiple`. In the editor, Enter on a single dropdown saves the value and keeps the cell selected, and Tab saves it
  and selects the next cell. Escape closes the editor without saving, and closes a filter without changing it; jSuites
  applied the filter.
- Enter on the chosen item keeps it chosen; jSuites cleared it. A press on the chosen item still clears it.
- A value that is not the id of an item is shown as itself in the header, and kept.
- The items have `id`, `name`, `title`, `image` and `group`. `icon`, `color`, `tooltip` and `disabled` are ignored, a
  press on the title of a group no longer chooses its items, and the groups can no longer be collapsed.
- With `autocomplete`, the items are filtered as you type, without a delay, by the text that their name, title or group
  contains; jSuites read the text as a regular expression.
- The `options.type` of a dropdown column (`picker`, `searchbar`, `list`) is ignored: the list opens under the cell, or
  over it when there is no room under it in the window or in the element that scrolls (a list that fits on neither side
  opens on the side with more room, and scrolls), also in a window narrower than 800 pixels, where jSuites showed a picker at the bottom of the screen or a search
  bar over the whole screen.
- The dropdown has none of the other methods of jSuites (`setData`, `setUrl`, `add`, `getPosition`, `setId`, …), no
  sorting, no lazy loading and no `newOptions`.
- A key whose element it removed, such as Tab on the editor of a dropdown, goes to the grid.

## The calendar works without jSuites

The editor of a calendar column is shown by Jspreadsheet, not by `jSuites.calendar`. It keeps the class names of jSuites
(`jcalendar`, `jcalendar-container`, `jcalendar-input`, `jcalendar-selected`, `jcalendar-disabled`, …) and its look,
and the input still keeps the calendar as `calendar`, with `open()`, `close(ignoreEvents)`, `isOpened()`, `getValue()`,
`setValue(value)` and `reset()`. These change:

- The input is an ARIA combobox and the days are an ARIA grid: the input has `aria-expanded`, `aria-controls` and
  `aria-activedescendant`, the days have an accessible name with the weekday and the month, the chosen day has
  `aria-selected`, and a day out of the `validRange` has `aria-disabled`. The focus stays in the input.
- The keys: the arrows move the active day by a day or a week, Page Up and Page Down by a month (with Shift by a year),
  and Home and End to the start and the end of the week. With `readonly: false`, the left and the right arrows, Home and
  End move in the text. The arrows open the calendar again after it closes.
- Enter and Tab choose the active day and close the calendar; Enter keeps the cell selected and moves down, and Tab
  selects the next cell. With `time`, Tab goes through the hour and the minute first. Escape closes the editor without
  saving. A press outside saves the date without the active day, and no longer changes a date that was not changed.
- With `readonly: false`, an empty input saves an empty cell.
- The `fullscreen` option is gone, and so is the full-screen calendar in a window narrower than 800 pixels: the calendar
  always opens under the cell, or over it when there is no room under it.
- The calendar no longer has the type `year-month-picker`, the options `months`, `monthsFull`, `weekdays`,
  `textDone`, `textReset`, `textUpdate`, `controls`, `dataType`, `autoSelect` and `onupdate`, nor the warning class on
  an input with a date out of the `validRange`. The years view shows 25 years. The swipe between the months is gone.
- The texts are translated with `jspreadsheet.setDictionary` (`Reset`, `Done`, `Update`, and the new `Previous`, `Next`,
  `Hour` and `Minute`). The names of the months and the weekdays are translated with it too, as in the cells.

## The rich text and image editors work without jSuites

The editors of the `html` and `image` columns are shown by Jspreadsheet, not by `jSuites.editor` and `jSuites.image`.
The columns keep their types and their values, and the cells show them as before. These change:

- The rich text editor is an element with `contenteditable`, the class `jss_richtext`, and the role `textbox`. It has no
  `editor` property and no `getData()`. The formatting keys of the browser work in it, such as Ctrl+B. Enter adds a
  line, Tab saves the value and selects the next cell, and Escape closes it without saving.
- The rich text editor saves its HTML without scripts, event handlers, forms, images and frames. It keeps the tags of
  formatting (`b`, `i`, `u`, `p`, `div`, `span`, the headings, the lists, `a`, …), the `href` of a link to a web
  address, an email address or a phone number, and these properties of the style: `color`, `background-color`,
  `font-weight`, `font-style`, `font-size`, `text-decoration` and `text-align`. It pastes HTML the same way, and a text
  as lines. jSuites kept more tags and attributes, such as images, tables and `width`.
- The image editor is a dialog with the image and the buttons "Choose an image", "Remove" and "Done". Tab moves between
  the buttons, Enter and Space press them, Done saves the image and keeps the cell selected, and Escape closes the
  dialog without saving. An image file can be dropped on it. It no longer opens the file dialog on a press on the image,
  has no close icon and no `upload` options: the options of the column, such as `maxWidth`, `maxHeight` and
  `maxJpegSizeBytes`, are not read. The element of the dialog keeps it as `upload`, with `getValue()` and `setValue(value)`.
- The new texts are translated with `jspreadsheet.setDictionary`: `Choose an image`, `Remove` and `Done`.

## Jspreadsheet does not need jSuites

Jspreadsheet no longer depends on jSuites. The package is not installed with it, and the bundle no longer reads the
global `jSuites` or calls `require('jsuites')`. A page needs only the script and the stylesheet of Jspreadsheet:

- Remove the script and the stylesheet of jSuites, unless the application uses jSuites itself. The stylesheet of
  Jspreadsheet has the styles of the tabs, the context menu, the toolbar, the pickers, the color picker, the dropdown, the
  calendar and the image editor. The stylesheet of jSuites still works next to it, but it is not needed.
- `jspreadsheet.setDictionary` no longer passes the translations to `jSuites.setDictionary`. An application that shows
  jSuites controls of its own translates them with `jSuites.setDictionary`.
- A press near the top right corner of an element with the class `jclose`, the close icon of the jSuites image editor, no
  longer closes the editor of the cell.

## The pagination puts a space before "entries"

The text after the number of rows on a page starts with a space: "Show 10 entries", where it showed "Show 10entries".
A translation of `entries` with `jspreadsheet.setDictionary` needs no space at its start any more.

## The language files translate by English text

The files in `resources/lang` have the English texts as their keys, as `jspreadsheet.setDictionary` reads them, such as
`"Insert a new column before": "Eine neue Spalte davor einfügen"`. Their keys were the names of version 4, such as
`insertANewColumnBefore`, so they translated nothing (issue #153). They also translate the texts that were added since,
such as those of the toolbar, the calendar, the filters and the image editor. An application that read the old keys
reads the English texts instead. The `Copy`, `Paste` and `Save as` items add the dots after the translation, so their
translations have none.

## The borders of the toolbar open a dialog

The Borders item of the toolbar is a button that opens a dialog, where it was a select item with a picker (issue #146).
The dialog has the types of borders, then the border color, the border thickness and the border style, and the keyboard
reaches each of them: the arrows move between the types, Tab moves between the types, the color, the thickness and the
style, and Escape closes the dialog. The types are buttons with names, such as "Outer borders", which are new texts for
`jspreadsheet.setDictionary`.

- In the items that the `toolbar` option gets, the borders are an icon item (`content: 'border_all'`), not an item of
  type `select` with `options`, `columns` and `onchange`.
- The element of the item has no `picker` property. The dialog is the element after it, with the class `jss_borders`,
  and it is added the first time the dialog opens.
- Choosing a type of borders still closes the dialog, and the button shows the icon of the type chosen last.

## The short names of the months and the days have their own translations

The short names of the months and the days, which the tokens `MMM`, `MON`, `DDD` and `DY` show and the calendar shows,
are texts of their own: `Jan` to `Dec` and `Sun` to `Sat`. Jspreadsheet cut the first three letters of the full names,
so a language whose short names are not those letters showed wrong names, such as `Thá` for `Thg 6` in Vietnamese,
and could not read its own short names in a pasted date (issue #155). A dictionary that translated only the full names
shows the English short names now: add the translations of the short names. The short name of May is the same text as
its full name in English, so the dictionary has it as `May (short)`. A date is read with the full and the short names,
in English and as the dictionary translates them.

The header of the days in the calendar shows their short names, such as `Mon`, where it showed their first letters. The
full names are still their accessible names. The language files in `resources/lang` translate the names of the months
and the days, full and short.

## The merged ranges of the options select no cell

The build of a worksheet with `mergeCells`, and `setData` on such a worksheet, select no cell and dispatch no
`onbeforeselection`, `onselection` or `onfocus`. Version 5 selected the first cell of each range in turn, so the last
range stayed selected and was the tab stop. The worksheet now acts as a worksheet without merged ranges: the selection
does not change, and the first visible cell is the tab stop. To select a cell after the build, call
`updateSelectionFromCoords`. `setMerge` still selects the first cell of its range.

## Lazy loading loads rows in the direction of the scroll

With `lazyLoading`, a load keeps the rows in the view in place, and rows load only in the direction of the scroll. The
direction comes from `deltaY` of the last wheel event, else from the change of `scrollTop`. A wheel event without
`deltaY`, for example a horizontal scroll, and a scroll event that does not change `scrollTop`, load no rows. Version 5
loaded rows for such an event when the view was near the bottom. To load rows from code, use the keyboard methods, such
as `down`.

## The createCell of a custom type can set the alignment

The column `align` applies before the content of a cell, so that the `formatValue` option can change it. A custom
column type that sets `textAlign` in `createCell` now keeps it. Version 5 set the column alignment after `createCell`,
so the alignment of the column replaced it. To keep the column alignment, do not set `textAlign` in `createCell`, or set
it from `column.align`.

## deleteWorksheet removes the options of the worksheet

`deleteWorksheet` removes the options of the worksheet from `getConfig().worksheets`. Version 5 left them there, so the
list named a worksheet that did not exist. `getConfig()` gives the options object that the application passed, so the
worksheet also leaves the `worksheets` array of the application. An `ondeleteworksheet` handler sees the list without the
deleted worksheet, and gets its options as `worksheet.options`. An application that removed the options itself must stop,
or it removes the options of another worksheet.

## oncreateworksheet gives the index of the new worksheet

`oncreateworksheet` occurs when the new worksheet is built, and gives its index in the worksheets at that time. Version 5
gave the number of worksheets minus one. When the application called `createWorksheet` again before the first worksheet
was built, both events got the index of the last worksheet.

## The text editor of a cell is a textarea

The editor of a text or numeric cell is a `textarea` in each cell, so it keeps the line breaks of the value. Version 5
used an `input`, except with `wordWrap`, and the input removed the line breaks when it saved the value. No option keeps
the input, because an input cannot keep the value as it is. Without word wrap, the textarea has `rows="1"` and
`wrap="off"`, and the font of the cell, and it shows the line of the caret, as the input showed its line.

- Code, CSS or tests that find the open editor with `input`, for example `td > input`, must look for `td > textarea`.
  The calendar and color editors are still inputs.
- Alt+Enter adds a line break at the caret in each text cell, and in a custom editor whose first element is a
  textarea. In version 5, it did this only with `wordWrap` or a value of more than 200 characters, and in other cells
  it saved the value and moved the selection down. Alt+Enter is the key for a line break, so no option keeps the old
  behavior. An application can stop the key with a `keydown` listener in the capture phase.
- Text with line breaks that the user pastes into an open editor keeps them. The input changed them to spaces.

## The table is in a wrapper in the content

The content of a worksheet (`worksheet.content`, `div.jss_content`) holds one element, the new wrapper
`worksheet.zoomed` (`div.jss_zoom`), which holds the table, the selection corner and the clipboard helper. Version 5 put
these three elements directly in the content. The wrapper has the zoom of the spreadsheet option `zoom`. CSS or code
that selects `.jss_content > table` must select `.jss_content > .jss_zoom > table`, or `.jss_content table`.

## A column width of 0 stays 0

A column with `width: 0`, and each column without a width when `defaultColWidth` is 0, has no width. `getWidth` gives
0, and `setWidth` sets a width of 0, also for a 0 in an array of widths. Version 5 gave such a column `defaultColWidth`, or 100 pixels, and
`setWidth` with 0 did nothing. No option keeps the old behavior, because `defaultColWidth` is the width of the columns
with no width, and the frozen columns already counted such a column as 0. To keep a visible column, remove `width: 0`, or
set the width that you want.

## Insert and delete keep the merged ranges that they do not cross

`insertRow`, `insertColumn`, `deleteRow` and `deleteColumn` remove only the merged ranges that they cross, after the
dialog. An insert crosses a range when the new rows or columns split it. A delete crosses a range when the range has a
cell in the deleted rows or columns. The other ranges stay and move with their cells. Version 5 removed all merged ranges
of the worksheet.

`deleteRow` also asks before it deletes a row of a range that version 5 did not count, and removes that range: a range
of one row, or the last row of a taller range. Version 5 did not ask. It kept the range of one row on the next row in
`getMerge`, and kept the rowspan of the taller range, which then covered the next row.

No option keeps the old behavior, because the removal of ranges that the action does not touch lost data. The dialog
text stays the same, so that the translations of applications still apply.

## The undo of a delete keeps the formula texts of the cells that it adds

The undo of a row or column delete gives the cells that it adds the formula texts that they had before the delete.
Version 5 moved their references again, so the restored formulas named other cells. A formula in the values of
`insertRow` or `insertColumn` still moves its references with the cells, but it now shows the value of its new text.

A formula cell that a delete removes leaves the formula chain. Version 5 kept its name, so a later change of a cell that
the formula named threw a TypeError, or calculated the cell that then had the name. No option keeps the old behavior,
because the old behavior changed the formulas that the history gave back.

## A delete gives the references to the deleted cells #REF!

`deleteRow` and `deleteColumn` change a reference of a formula to a deleted cell to `#REF!`, also a reference with `$`
signs. The formula shows `#REF!`, and so does a formula that names it. Without a formula engine, any formula whose text
has `#REF!` shows `#REF!`, and the error functions, such as `IFERROR`, do not catch it. Version 5 gave `#ERROR` for such
a formula. A range ends at the first and the last cell that stay, and a range whose cells all go becomes `#REF!`. The
undo gives the changed formulas their texts again, and the redo gives them `#REF!` again. Version 5 kept the text of the
reference, so the formula named the cell that took the place of the deleted cell, and the undo of the delete moved that
reference to another cell.

This affects code that reads the formula texts or the results after a delete. With `updateReferences: false`, the texts
stay as before. A formula engine of the application (`formulaEngine`) gets the text with `#REF!` and gives the result. No
other option keeps the old behavior, because the old texts named other cells than before the delete.

## The build leaves out the merged ranges of the options that do not fit

The build of a worksheet, `setData` and `loadWorksheet` leave out a range of `mergeCells` that goes past the last row or
column, or that crosses an earlier range of the option. The console shows the first cells of these ranges, and
`getMerge` does not give them. Version 5 merged them, and the worksheet then threw on a later delete, or kept merged
cells after `destroyMerge`. A range whose first cell was in an earlier range showed the alert "Cell already merged". It
now goes to the console.

The build also leaves out, with the same message, a range that is not valid: a range of one cell, a span that is not a
whole number, or a cell name that is not in capitals. Version 5 kept a range of one cell in `getMerge`. A missing span,
a span of `null`, or a span below 1, is 1, as in `setMerge` and in version 5. The row source mode left out all these
ranges without a message, and it now reads such a span as 1 too.

No option keeps the old behavior, because the ranges that go past the sheet or cross another range broke the worksheet,
and the other ranges merged no cells. To keep a range, give it spans that fit in the sheet and do not cross another
range.

## The editor closes when its cell leaves the table

The open editor saves and closes when its cell leaves the table or no longer shows: a page change, a search, a filter,
an insert, a delete, a move or an undo that takes the row off the page, `hideRow`, `hideColumn` and `setWidth` with 0.
`oneditordetach` occurs first, as for lazy loading, and its handler can take the edit. `setData` closes the editor
without a save. Version 5 kept the editor open on a cell that was not in the table, and a later close saved the text into
the cell that then had the same position. A load of the lazy loading keeps the editor of a row that stays in the table.

The tab stop and the active cell do not go to a cell that does not show: a cell of a hidden row, or of a column with
the width 0. `setWidth` with 0 moves the tab stop, as `hideColumn` does. A selection that starts in such a cell, for
example `selectAll` with a first column of width 0, makes the cell that `down` moves from the active cell: the next
column with a width, in the same row or in the next row that shows. `up` and `down` move in that column. No option
keeps the old behavior, because the user could not see or reach the cell.

## Moves keep the merged ranges that they do not cross, and undo merges the removed ranges again

`moveRow` and `moveColumn` remove only the merged ranges that they cross: a range that has the moved row or column, or a
range that the row or column goes into. The other ranges stay and move with their cells, and `onunmerge` fires only for
the removed ranges. Version 5 removed all merged ranges of the worksheet, and sent `onunmerge` for each. A `moveColumn`
next to a range that it does not cross no longer throws.

An undo of `insertRow`, `deleteRow`, `insertColumn`, `deleteColumn`, `moveRow` or `moveColumn` merges again the ranges
that the action removed, and a redo removes them again, with no question. An editor in a cell that a range hides again
closes without a save, and a selection that starts in such a cell goes to the first cell of the range. The history
records of these actions have a `merges` property with the removed ranges. Version 5 did not give the ranges back.

The actions remove the ranges only after the question about the search results. A cancel of that question keeps the
ranges, also for an undo or a redo of a move. A cancelled undo or redo keeps its place in the history, so the next undo
or redo applies it again. Version 5 removed the ranges before the question, and went past the record of a cancelled
move.

No option keeps the old behavior, because the old behavior lost merged ranges that the user did not change.

## An action that removes a merged range keeps the selection

`insertRow`, `deleteRow`, `moveRow`, `insertColumn`, `deleteColumn`, `moveColumn` and `orderBy` keep the selection of
the user when they remove a merged range. As without merged ranges, an insert, a delete or a move moves the selection
with its cells, and a sort keeps the selected position. Version 5 selected each removed range, so the action then moved
or removed that range as the selection. `onunmerge` still occurs for each removed range, but `onselection` no longer
receives the removed ranges during the action. An application with an `onselection` handler sees only the selection
after the action. `removeMerge` and `destroyMerge` still select the removed ranges.

No option keeps the old behavior, because the old selection did not relate to what the user selected.

## The header rows stick below each other, and the fill handle hides under them

The nested header rows and the filter row stick below each other when the content scrolls. Each header row gets the
height of the rows above it in the custom property `--jss-header-top`, and its cells use it as their `top`. Version 5
gave each header cell `top: 0`, so the last header row covered the rows above it. A stylesheet that sets `top` on the
cells of the header replaces the new value. The frozen rows stick below all header rows, and the scroll to the active
cell keeps the cell below all header rows, not only below the highest one.

The fill handle hides while its cell is under the header or under the frozen rows, and shows again when the cell scrolls
out from under them. This applies to a scroll of the content, of the page and of an element around the worksheet. For
the scroll of the page, the library listens to `scroll` on the document in the capture phase. A scroll does not leave a
shadow root, so the library also listens on each shadow root around the `root` option. Version 5 showed the fill
handle over the header.

No option keeps the old behavior, because the header rows covered the titles of the groups, and the fill handle covered
the header.

## deleteWorksheet clears the active worksheet

When `deleteWorksheet` removes the active worksheet, `jspreadsheet.current` is `null` after the call. Version 5 kept the
removed worksheet as the active worksheet, so the keys and the clipboard changed a worksheet that did not show. The user
clicks or focuses a worksheet to make it active, as after a page load. An application that sets `jspreadsheet.current`
itself after `deleteWorksheet` keeps working. No option keeps the old behavior, because the keys went to a worksheet
that the user could not see.

## Row changes with pagination, lazy loading or a filter

`deleteRow` and `moveRow` with `pagination` show the rows of the current page again, also when the rows change on
another page. Undo and redo of `insertRow`, `deleteRow` and `moveRow` work for rows that are not on the page, or that
lazy loading did not attach. Version 5 showed the old rows, or threw.

With `filters`, `moveRow` keeps the rows that the filter shows: the moved row shows at its new place, and the other rows
keep their place. A row that the filter hides stays hidden. Version 5 kept the old row numbers in the results of the
filter, so the filter then showed other rows.

With `pagination`, `onchangepage` occurs after each `deleteRow` and `moveRow`, and after their undo and redo, also when
the page number does not change. `insertRow` already did this in version 5. When a delete removes the current page, the
last page shows. Version 5 showed a page after the last page, with no rows.

No option keeps the old behavior, because it showed rows that the page or the filter did not have. An application that
uses `onchangepage` to load data can compare the new and the old page number. After a sort, which shows the first page,
`onchangepage` now gets the page that showed before as its old page. Before, the old page was always 0.

## Insert and delete keep the rows of a filter

With `filters`, `insertRow` and `deleteRow` keep the rows that the filter shows. The other rows keep their place in the
results, and a deleted row leaves the results. A new row joins the results and shows at its place, also when the filter
would hide it. An undo of `deleteRow` shows the rows that come back, also after a reset of the filter, and an undo of
`insertRow` removes the rows from the results. When a delete removes all rows of the filter, `view.results` is `[]`: the
table shows no rows, and with `pagination` it shows "No records found". Version 5 kept the old row numbers in the
results, so the filter then showed other rows.

`onupdateresult` does not occur when these actions change the results, as for `moveRow`.

No option keeps the old behavior, because it showed rows that the filter did not have. To hide a new row again, apply
the filter again.

## A right press on a row number or a header selects as a left press

A right press on a row number selects the whole row, and a right press on a header selects the whole column, as a left
press does. A selection that has all columns and the pressed row stays, also a selection of cells, for example of
`selectAll`, of `updateSelectionFromCoords` or in a worksheet with one column. The same applies to a selection that has
all rows and a header. After the press, `selection.row` (or `selection.column`) is the first row (or column) of the
selection, and the anchor of the other axis is null.

So Delete then deletes the selected rows or columns, as the menu item "Delete selected rows" does: `onbeforedeleterow`
and `ondeleterow` (or the column events) fire instead of `onchange`, and with the `confirm` option false Delete asks no
question. When the right press changes the selection, a press with Shift on a row number extends the selection from the
pressed row. Version 5 kept each selection that had the pressed row or column, also a selection of cells, and Delete
cleared the cells.

No option keeps the old behavior, because Delete did not act on the rows or columns that the menu names.

## A cell that shows the text of a merged range in the column window has the style of the first column

In the row source mode with `columnWindow`, a merged range that starts left of the window shows its text in its first
cell in the window. That cell now takes the alignment of the first column when the two columns have different
alignments, and the color of the text when one of them is a color column. It already took the wrap.

While the cell shows the text, `getStyle` of the cell gives these values, and a `setStyle` of the same value turns it
off, as for any cell. When the merged range is removed or leaves the window, the cell gets its own values back. A value
that `setStyle` gave while the cell showed the text stays. When the merged ranges apply again, for example after
`setMerge` of another range or a change of the value of the cell, the cell shows the style of the first column again
until it shows its own value.

No option keeps the old style, because the cell showed the text with a style that the first column did not have. Code
that saves `getStyle()` can save the style while no merged range starts left of the window.

When the first column of the range has the type `hidden`, the first cell takes the options of the next column of the
range that shows. In the row source mode, the range now comes from the merged ranges of the sheet, as in the other
modes, and not from the part of the range in the table. So:

- The cell in the window that shows the text takes these options too, as the first cell does.
- A cell at the left edge of the window, in a column with the type `hidden`, inside a range that starts further left,
  uses its own column. It is not the first cell of the range.
- A range whose first columns are frozen columns with the type `hidden`, and that continues after the frozen columns,
  gives its first cell the options of the first column after them that shows.
- A formula that names the first cell reads its number with the options of that column also when the row is outside the
  window.

## An insert next to the rows in the table body shows the new rows

With `lazyLoading` or `filters`, `insertRow` puts the new rows in the table body when the row after them or the row
before them is in the body. Version 5 did not attach them when the row after them was outside the body, but its redo
attached them. So an insert after the last attached row, or after a row that a filter shows, now shows its rows. With
lazy loading, the table body can then hold more than 100 rows until the next scroll.

No option keeps the old behavior, because the insert and its redo must give the same rows, and the undo of a delete
must give back the rows that were in the body.

## Insert and delete rename the references with $ signs, and the footers

`insertRow`, `deleteRow`, `insertColumn`, `deleteColumn`, and their undo and redo, now rename these references in the
formulas:

- A reference with `$` signs, such as `$A$2`, `A$2` or `$A2`. It keeps its `$` signs. Version 5 did not rename it, so
  after the change it named another cell. A `$` sign fixes a reference for a copy, not for an insert or a delete.
- The references in the formulas of `footers`. A reference of a footer to a deleted cell becomes `#REF!`, and the undo
  gives back the text.

They no longer rename a cell name in a string literal, such as `"A1"`, or a cell or a range of another worksheet, such
as `Sheet2!A1:A3` or `'Q1 2024'!A1`.

`moveRow`, `moveColumn` and the sort do not change: they rename the formulas of the cells as version 5 did.

No option keeps the old texts, because these formulas named other cells after the change. With `updateReferences:
false`, no formula text changes, as before.

## insertRow, deleteRow, insertColumn and deleteColumn read their numbers as numbers

A text that is a number, such as the value of `data-y`, works as that number. Version 5 joined the texts, so the calls
threw or changed other rows. Two calls that did something in version 5 now behave differently:

- `insertRow` and `insertColumn` with a boolean row or column number inserted next to row or column 1 (`true`) or 0
  (`false`). Now they return false and change nothing. Pass a number.
- `deleteRow` and `deleteColumn` with a count that is a text that is not a number, such as `'x'`, or an array or an
  object, removed nothing but fired the events with an empty list. Now they remove 1 row or column, as version 5 already
  did for `NaN`, `''`, `0` and `false`.

No option keeps the old behavior, because a boolean is not an index, and the default count of 1 is the documented one.

## Insert and delete move the references to cells after the last row or column

`insertRow`, `deleteRow`, `insertColumn`, `deleteColumn`, and their undo and redo, now move a reference to a cell after
the last row or column as they move the cells of the table. On a sheet with 2 rows, `insertRow(1, 0, true)` changes
`=SUM(A1:A100)` to `=SUM(A2:A101)`, and `Z2` to `Z3`. Version 5 renamed only the cells of the table, so a range lost its
last row, and a reference named another cell when rows were added later. A delete gives `#REF!` to a reference to a cell
in a deleted row or column, as it does for the cells of the table.

An insert or a delete that moves no row or column of the table, such as rows that `minSpareRows` adds after the last
row, keeps these references. So a range such as `A1:A100` keeps its end when the table grows.

No option keeps the old texts, because those formulas named other cells after the change. With `updateReferences:
false`, no formula text changes, as before.

## getStyle returns an empty text for a cell without a style attribute

`getStyle` of one cell returns `""` when the cell has no `style` attribute, for example after a `formatValue` hook
removed it. It returned `null` before, which its typing does not allow. An application that checked the result with
`=== null` checks it with `=== ''` or `!result`. No option keeps `null`, because the typing of `getStyle` gives only a
text or an object.

## A paste of a cell without a style removes the style of the cell

A paste of the text that the worksheet copied gives each cell the style of its copied cell. A copied cell without a
style, for example after `resetStyle`, now removes the style of the cell that it is pasted on, as a cell with a style
already replaced it. Before, the cell kept its style, and the cells after it in the paste got no style. No option keeps
this, because the styles of the other cells were lost.

## A merged range shows in its first row that is in the table

With lazy loading, pagination or a filter, the first row of a merged range can be outside the table while other rows of
the range are in it. The first cell of the range is then in the first row of the range that is in the table, and its
`rowspan` attribute counts only the rows of the range that are in the table. Before, the first cell stayed in its own
row, so the rows in the table had too few cells and their later cells showed under other headers.

- Read the size of a range with `getMerge`, not from the `rowspan` attribute.
- `getCell` and `records` give the first cell of the range as before. Its `data-x` and `data-y` keep the coordinates of
  the range, but its parent can be another row. Read the row of a cell from `data-y` of the cell.
- When a scroll, a page or a filter puts the first cell into another row, an editor that is open in it closes, as an
  editor closes when its row leaves the table.

No option keeps the old behavior, because it showed values under the headers of other columns.

## The row source mode shows a merged range whose first row is far above the window

In the row source mode, the window reaches at most 1,000 rows up to the first row of a merged range. When the first row
was further up, the rows in the window showed as if they were not merged. Now the first row of the range in the window
shows the range, with the text of its first cell. It takes the alignment and the text color of the first cell, but not
its other styles, for example the background color. The part of a range that starts in a frozen row shows no text in the
window. So:

- A press on this part, and `updateSelectionFromCoords` with one of its cells, select the first cell of the range.
  `openEditor` scrolls to the first cell and opens its editor. Before, they used the covered cell.
- The grid calls `row` for the first row of the range, also when this row is outside the window. When the application
  loads the values of this row later, `refreshRows` of the row shows them.
- Delete and a cut do not clear a cell that a merged range covers in the windows of rows or columns. When the selection is
  a merged range whose first cell is outside the windows, they scroll to the first cell and clear it.

No option keeps the old behavior, because the rows showed the values of cells that the range covers.

## The row numbers stay at the left edge

When the worksheet scrolls to the right, the row numbers now stay at the left edge of the content, and the cells scroll
under them, as in Excel. The first cells of the header rows and of the footers stay too. Version 5 scrolled the row
numbers out of the view. Without `tableOverflow`, they stay at the left edge of the window or of the element that
scrolls. So:

- The frozen columns (`freezeColumns`) stay to the right of the row numbers. They were at the left edge of the content
  before, so they are now 50 pixels further right. They get the class `jss_freezed` from the first pixel of a scroll,
  and not only after the row numbers are out of the view. With `hideIndex`, they are at the left edge, as before.
- The view of the cells is 50 pixels narrower after a scroll to the right.
- When the keys select a cell that the row numbers or the frozen columns cover, in part or in full, the content scrolls
  so that the cell starts to the right of them. The fill handle hides under the row numbers.
- With `columnWindow`, the scroll position that shows a column at the left edge is 50 pixels lower.
- The first cell of each row has `position: sticky` and a `z-index`. A style of the application that gives these cells
  another position, or gives other cells of the table a `z-index` of 1 or more, needs a check.

No option keeps the old behavior, because without the row numbers the user cannot see the number of a row. `hideIndex`
still hides them.

## A merged range shows in its rows that are not hidden

When `hideRow` hides rows of a merged range, or the runs of the row source mode do, the range now shows in its other
rows. Its first cell is in the first row of the range that shows, and its `rowspan` attribute counts only the rows that
show. Before, the attribute also counted the hidden rows, so the range covered cells of the rows after it, and those
cells showed under other headers. A range whose first row was hidden did not show at all.

- `getMerge` gives the size of the range with its hidden rows. The parent of the first cell can be another row, so read
  the row of a cell from its `data-y`.
- When `hideRow` or `showRow` puts the first cell into another row, an editor that is open in it saves and closes. In
  the row source mode, this also occurs when the window changes while the first row of the range is hidden.
- In the row source mode, a range whose frozen rows are all hidden shows in the window below them, but the keys, a double
  click and Delete do not change its value there. Show one of the frozen rows to edit it, or use `setValue`.

No option keeps the old behavior, because it showed values under the headers of other columns.

## showRow draws the selection again

When `showRow` shows a row inside the selected range, its cells and its row number now get the classes of the selection
and `aria-selected`, and `selection.highlighted` holds its cells. Before, the row looked as if it was not selected. The
selected range stays, and no selection event occurs. When the selected cell is in the row, it is the tab stop of the grid
again, and gets the focus when the focus is in the grid. `hideRow` and `showRow` move the top and the bottom border of the
selection and the fill handle at the end of the current task.

## Delete clears a merged range once

Delete and a cut on a merged range now give one change for its first cell. Before, `onbeforechange` and `onchange`
occurred again for each covered cell, with the coordinates of the first cell. The value of the range is the same.

Space on a checkbox or a radio in a merged range now changes it once too. Before, it changed once for each covered cell, so
a range of two cells kept its value.

## The filters, the footers and the nested headers of frozen columns stay

With `freezeColumns`, the filter cells, the footer cells and the nested headers of the frozen columns now stay at the
left with their columns. They get the classes `jss_freezed` and `jss_freezed_last`, as the headers do. Before, they
scrolled away, so a frozen column showed the filter and the footer of another column.

- A nested header over frozen and other columns shows over its frozen columns and over its other columns that are in the
  view. It has a `clip-path` and a `padding-left` while a part of it is under the frozen columns.
- `hideColumn` and `showColumn` change the `colspan` attribute of a nested header, so that it stays over its own columns.
  A nested header hides when all its columns are hidden. Before, it kept its width and covered the columns after it. The
  `colspan` in the options does not change.
- `getFreezeWidth` does not count hidden columns.

No option keeps the old behavior, because it showed filters, footers and titles over the wrong columns.

## Each filter stays with its column

With `filters: true`, `insertColumn`, `moveColumn`, `deleteColumn` and their undo now change the row of the filters and
`view.filters` too, so each filter stays with its column. Before, the cells kept their places, so a filter showed over
another column, and a new column had no filter. `deleteColumn` of the column of a filter also removes the filter, so all
rows show, and the undo gives the filter back, unless another column has a filter or a search is active then. The
delete dispatches `onupdateresult` before `ondeletecolumn`. The undo dispatches only `onundo`, as for all actions.

An open list of a filter closes without a change when its column is moved or deleted.

With `pagination`, a filter now shows the first page of its rows. Before, the page number stayed, so the text under the table
could be "Showing page 3 of 2 entries".

## A change of a covered cell does not change the text of the merged range

`setValue` and `setValueFromCoords` on a cell that a merged range covers still change the data, but the range keeps showing
the value of its first cell. The covered cell shows its value after the range splits. Before, the range showed the value
of the last covered cell that changed.

## An undo splits a range of replaceMerges in its way

`replaceMerges` adds no history entry. When an undo or a redo of an insert or a delete goes through a range that it made,
the range is now split, as the action itself does. An undo or a redo of a sort splits all ranges, as the sort does.
Before, the undo put cells into the table twice or into other rows, or threw an error.

As for all changes of an undo, no `onunmerge` occurs. An application that keeps its own list of ranges can read
`getMerge()` in `onundo` and `onredo`.

## shiftRows and shiftColumns change the undo history

`shiftRows` and `shiftColumns` still add no history entry, but they now move the positions in the entries of the history, so
an undo or a redo changes the same cells as before the call. Before, it changed the cells at the old positions.

An entry leaves the history when all its cells are deleted. When an insert goes between two rows or columns that an entry
inserted, or deletes with a redo, this entry and the entries behind it leave the history, because they cannot apply any
more. The same happens to an entry that would remove the last row or column, unless `allowDeletingAllRows` is true for rows.

As the methods keep the texts of the formulas, a formula that an undo or a redo gives back has its text from before the call.

An open editor can save during the call, and an event handler of this save can move or sort rows or columns. This move or sort
now has its own history entry, so that the undo of the entries before it changes the right cells. The same applies to a save
during an undo or a redo. When such a handler inserts or deletes rows or columns, this still gets no entry, and the entries
change as after `shiftRows`: an insert between two rows that an entry inserted removes this entry and those behind it, and a
formula that an undo or a redo gives back has its text from before the insert or the delete.

The entries of such a save are now in the order of their changes. When a handler of the save changes cells, the first undo takes
back the change of the handler, and the next one the save. Before, it was the other way around.

A change of the rows or columns by such a handler during `shiftRows` or `shiftColumns` is now a normal change: it moves the
references in the formulas, asks its questions and respects options such as `allowInsertRow`.

An undo gives the merged ranges back that the action removed before such a handler runs. So they move with the rows of the
handler, and a move that splits one asks its question. A range that has the edited cell comes back after the handler. When the
handler moves or sorts rows so that this range splits, there is no question, and the undo of this step gives the range back.
When it inserts or deletes a row or a column in the range, the range does not come back. `setMerge` and `removeMerge` in such a
handler get no history entry.

When `deleteRow` or `deleteColumn` closes an editor, a handler of `oneditionend` or the `closeEditor` of a custom editor can
move, insert or delete rows or columns. The same is true for a handler of the save when `deleteRow` clears a search. The delete
now removes the rows or columns of the call at their new place, and `ondeleterow` and `ondeletecolumn` get the new positions.
When they are not next to each other any more, it removes the first one and the ones next to it. When none is left, or only one
row or column of the table, it deletes nothing and returns `false`. Before, it removed other rows or columns, or threw an error.
After a `setData` in the handler, `deleteRow` deletes nothing, because all rows are new, and `deleteColumn` deletes the columns of
the call.

When the `closeEditor` of a custom editor, or a handler of the blur of its input, deletes the row or column of its own cell, the
editor now closes without a save: `oneditionend` gets `undefined` as the value and `false` for the save. Before, the save threw
an error. The same is true after a `setData` or a merge that replaces the cell, where the save went to the new cell at this place
before. When the cell moves, `oneditionend` gets the new position. In the row source mode, the editor also closes without a save
when `closeEditor` scrolls its cell out of the window.

The input of a custom editor now loses the focus after `closeEditor` and before the save. So a change that a handler of its blur
makes is complete before `onbeforechange` of the save. Before, the blur came between `onbeforechange` and `onchange`, when
`updateCell` replaced the input. When `onbeforechange` cancels the save of a custom editor, the cell shows its old value again.
Before, it kept the input. Content that the handler writes in the cell stays.

`deleteColumn` of all columns now keeps the last one and logs a message, as `deleteRow` does without `allowDeletingAllRows`.
Before, it deleted all columns. The last column stays also when it is hidden. `onbeforedeletecolumn` and `ondeletecolumn` get only
the columns that the call deletes. `shiftColumns` keeps the last column too.

`insertRow`, `insertColumn`, `deleteRow` and `deleteColumn` now leave out the fraction of a number. So `deleteColumn(0, 2.5)`
deletes two columns, a number of 0.5 is the same as 0, and a position of -0.5 is 0. Before, most inserts with a fraction threw an
error, some added one row too many, and the events of the deletes got one position too many. `search('')` now also empties the
search box, as `resetSearch` does.

When a handler of the save starts a search while `insertRow`, `deleteRow`, `moveRow` or `resetSearch` clears one, the new
search now stays. Before, the table showed no rows.

`deleteRow` and `deleteColumn` now close an editor in the deleted rows or columns before they split merged ranges. So
`oneditionend` comes before `onunmerge`. Before, it was the other way around. The editor always closes without a save. Before,
it saved when its cell was the first one of a merged range and stood in another row than its own, because its row was hidden or
on another page.

An undo or a redo that clears a search first saves the open editor. When a handler of this save moves or sorts rows, the undo
takes back both the change of the handler and the last entry. When the save or its handler changes a cell, or moves or sorts rows,
the redo does nothing. A new history entry removes the steps to redo. When there is no new entry, the next `redo()` runs them.

`redo()` in a handler of a save during an undo, a redo, `shiftRows` or `shiftColumns` also does nothing after a change of a cell,
a move or a sort, and `history.canRedo()` is `false`. A `setMerge` that empties cells counts as such a change. The steps that the
handler itself undoes after the change can be redone. A redo that does nothing gives `onredo` with `undefined`, as before.

## A merged range over frozen and other columns scrolls with its columns

A merged range that starts in the frozen columns and ends in the others now stays over its columns: its frozen columns stay
in place, and the part over its other columns scrolls away under them. Before, the whole range stayed at the left, over
columns that are not in the range, and at the end of the scroll it moved out of its place or made the content wider.

After a scroll, the first cell of such a range has the class `jss_clipped`, and `--jss-clipped` in its `style` has the
width of the part that does not show. The class sets `clip-path` and `text-indent`, also over a `text-indent` in the style of
the cell. An element in the cell with a fixed position that is larger than the cell is clipped too, except while the cell has
an open editor. Such a cell has the class `jss_editing`, as each cell with an open editor.

A text on one line stays in the part that shows. Other content keeps its place in the range, so that the height of the row
does not change with the scroll: a text that wraps, has several lines or goes from the right to the left, a layout such as a
flex box, a floated or absolutely positioned element, and a block without text. Its left part scrolls away with the columns, and narrow content does not show when the scroll is wider than it.

## The styles of a frozen cell do not contain its place

After a scroll to the right, `getStyle` and `getConfig` gave the `left` of the cells of the frozen columns, and a copy took
it to other cells. The `left` of these cells is now left out, and `getStyle('A1', 'left')` gives an empty text for them.
`resetStyle` and a paste keep the place of such a cell.

## The undo of a sort merges the ranges again

A sort splits all merged ranges. Its undo now merges them again, as the undo of an insert, a move or a delete does.
Before, they stayed split. As for all changes of an undo, no `onmerge` occurs.

## A formula calculates once after a change

When a cell changes, each formula that names it, directly or through other formulas, now calculates once, after the
formulas that it names. Before, a formula that depends on the cell in several ways calculated once for each way. So its
`onbeforechange` and `onchange` occur once, and the records of `onafterchanges` contain it once.

- A formula that names itself through other cells shows `#ERROR`, and so does each formula that names such a cell.
  Before, they showed a text such as `#ERROR11`, or the sum of the other cells. When the circle ends, all of them show
  their results again.
- When an `onchange` handler of a formula changes the cell that the formula names, the formulas show their results for the
  new value, without more events for them. Before, the cell showed `#ERROR`.
- A formula with a range calculates again after a sort or a move changes the cells of the range. So does a footer.
  After an insert of a row or a column in the range, the formula also follows the new cells.

## A formula calculates once after a change of many cells

A `setValue` of many cells, a paste, a fill, an undo and a redo now change all their cells first. Then each formula that
names one of these cells, directly or through other formulas, calculates once. Before, the formulas calculated after each
changed cell, so a formula with a sum of 100 changed cells calculated 100 times.

- The `onbeforechange` and `onchange` of the formulas occur after those of all changed cells, and once for each formula.
  A formula shows its old result in the `onchange` of the changed cells. Use `onafterchanges` to read the results.
- The records of `onafterchanges` and of the history have the changed cells first, then each formula once.
- A changed cell whose new value is a formula occurs a second time only when a cell that it names changes after it.
- An undo does not write the formulas that only calculated again. So when a handler of the change replaced such a formula,
  which is a change with its own history record, a second undo gives the formula back.
- The undo and the redo of a paste also give the read-only cells their styles. Before, they removed these styles, or kept
  them when the paste changed no value.

## A formula follows the cells that a merged range covers

`setMerge`, `replaceMerges` and their undo change the values of covered cells. The formulas that read these cells now
show their new results at once. Before, they showed the old results until another change. No event occurs for these
formulas. So a `setMerge` over cells with values costs as much as a change of these cells. `replaceMerges` calculates the
formulas once for all its ranges, so it is faster than many calls of `setMerge`.

## An open editor of the grid stays when its cell changes

`setValue`, a paste, an undo or a new result of a formula can change the cell of an open editor. An editor of the grid now keeps its
input and its text. Before, the change removed the input: a text editor saved its old text over the new value, and the
other editors stayed open without an input.

- When the user changed the text, a save writes it over the new value. When the user changed nothing, or the editor closes
  without a save, the cell keeps the new value. This also applies to a formula whose references an insert, a delete or a
  move changed. In the calendar of an empty cell, Enter and Tab choose the marked day, which is a change of the user.
- The cell shows the new value when the editor closes, and `render` and `formatValue` of the cell run then. Until then, all
  that reads the cell has the content of the editor: the cell in `onchange`, `getLabel`, the processed values of `getData`
  and the search. The data has the new value at once.
- The cell of a custom editor shows each change at once, as before. This can remove an input that the custom editor put in
  the cell. Its save always writes the value that `closeEditor` returns. When the editor closes without a save, the cell now
  shows the last value and not the one from before the edit. `updateCell` runs again for it.

`setMerge` over the cell of an open editor now closes the editor without a save, as `replaceMerges` does. When a merged
range shows with another column, for example after `hideColumn`, the editor of its cell detaches: `oneditordetach` occurs,
and the editor saves and closes.

## A checked radio gives the change of the other cell

When a radio cell gets checked, the cell of its column that was checked before gets the value `false`, as before. This
change is now also in the history, in `onafterchanges` and in the formulas that name the cell. So an undo checks the old
cell again. No `onbeforechange` and no `onchange` occur for it. A `setValue` that gives a radio the value `false` no longer
unchecks the other cells.

The space key on a checkbox or a radio now works as `setValue`: the formulas that name the cell calculate again, and
`updateTable` runs. With several selected radios, the last one that was not checked gets checked. The text `TRUE` in the first
data now checks a checkbox or a radio, as `setValue` does.

The radios of each column have a `name` that no other column and no other worksheet of the document has. It starts with
`jss_radio_`. Before, the name was the number of the column, such as `c0`, and the radios of two worksheets unchecked each
other. After a click on a checkbox or a radio, the inputs show the values of their cells again when the cell did not get the
new value, for example because `onbeforechange` cancelled or replaced it, or because the cell is read-only.

## An undo changes read-only cells back

The undo and the redo of `setValue` with `force` now also change the read-only cells. Before, these cells kept the forced
value, and the history had no step for it any more. The undo of a change without `force` still keeps a cell that became
read-only after the change. In a radio column, the undo can still uncheck such a cell, when it checks another one.

## A copy of empty cells replaces the clipboard

A copy of an empty cell puts a line break on the clipboard, as spreadsheet applications do. Before, the clipboard kept the
text of the last copy, and the paste gave this text.

- In the text of the clipboard, a line break ends a row. So the text of a copy whose last row is empty has one more line break,
  and `oncopy` gets this text. A text that `oncopy` returns also needs it.
- A paste changes the cells of all rows of the text, also of the empty rows at its end, which were left out before. This also
  applies to a text of another application.
- A cell that shows only text gives this text to the clipboard and to a download with the shown values, for example `a & b`.
  Before, it gave HTML: `a &amp; b`. A cell of an html column still gives HTML, and so do all cells with `parseHTML: true`.
- A color cell with `render: 'square'` and an image cell give their value to the clipboard and to a download with the shown
  values. Before, they gave their HTML, and a paste wrote this HTML in the cells.
- Each cell of a merged range gives the value that the range shows, as for text, also when the range shows a color, an image, a
  checkbox or a radio. Before, it gave HTML. A covered cell in a checkbox or radio column still gives its own value.
- An image cell that `setValue` clears with `null` or without a value has an empty text. Before, it had the text `null` or
  `undefined`.
- A paste of an empty text, for example when the clipboard has an image, changes nothing. Before, it threw an error.
- A copy of two or more rows also pastes its styles when the browser changes the line breaks of the text.

## setData removes the filters and the search

`setData` shows all the new rows, as before. It now also removes the texts of the filters, the values in `view.filters` and
the text of the search, and closes an open filter list. Before, a filter or a search that hid no row stayed.

## openEditor closes the editor of another cell

`openEditor` on a cell while the editor of another cell is open now saves and closes that editor first, as a press on the
cell does. Before, the other cell kept its input and lost its value on the screen. A second `openEditor` on the same cell
changes nothing.

## An editor without a change keeps the value of its cell

When the user opens an editor and closes it without a change, the cell keeps its value, and no `onchange` occurs. Before, the
save wrote the value as the editor gives it, for example `a &amp; b` for the HTML `a & b`, an ISO date for a date in another
format, and `"true"` for `true`. `oneditionend` now gets the value of the cell then, for example `5` and not `"5"`, and an empty
text and not `0` for an empty numeric cell. A calendar with the option `today` still gives an empty cell the day of today. A
calendar without the option `time` keeps the time of a date when its day does not change. Enter and Tab in a calendar, and Enter in
a color picker, choose the marked day or color, as before, also when the cell is empty or has another value. With the option
`readonly: false`, a calendar whose input is empty or has another text keeps the value of the cell.

`oneditionend` now occurs after the end of the edit: `editor.isOpen()` is `false` and the cell has no class `editor`. So a
handler can open another editor. This editor does not get the key that closed the one before, such as Enter or Tab, and it stays
open after the press on a cell that closed the one before. This press then selects no cell. An editor that the handler opens in
another worksheet or spreadsheet closes at the press.

A handler of the save, for example `onchange`, can now delete the row of the editor, call `setData` or open another editor.
Before, this threw an error. So can a handler of `oneditionstart`, which has then no editor for a deleted cell. When a handler of
the save or of `oneditionstart` opens another editor during an `openEditor`, the editor of the handler stays open, and
`openEditor` opens none. After a long press, the release of the finger can close the editor of the handler.

When a handler of the save throws, the edit now ends too, without `oneditionend`. When `closeEditor` of a custom editor throws,
the editor stays open, as before. `oneditordetach` no longer occurs when a handler of the save moves or hides the cell. Escape no
longer saves a custom editor that closes at the blur of its input.

`openEditor` opens no editor in a cell that does not show, for example in a hidden row, or on another page. Before, the editor was
outside the table. When an `oncreateeditor` handler closes the editor or opens another one, the cell keeps its value, which the
editor does not have yet. Before, an empty value was saved, or the open threw an error. When such a handler throws, the editor
closes without a save, with `oneditionend`. Before, it stayed open and empty.

When the editor of a cell that is not selected closes, for example with Escape, the keyboard focus goes to the tab stop of the grid:
the selected cell, or without a selection the last active or the first cell. Before, the focus fell to the `body`.

`orderBy` now sorts the row of an open editor by the text that its cell shows without the editor. Before, a text editor sorted
it as an empty cell.

## The text of an open editor that an undo closes has its own undo step

An `undo()` or a `redo()` of the application can take the row of an open editor out of the table, for example to another
page. The editor then saves its text, as before. This save now has its own history record, which comes after the undo. So the
next `undo()` removes the text, and a `redo()` of an action that was undone before is not possible any more, as after each new
change. Before, no undo could remove the text. The same applies to `shiftRows` and `shiftColumns`. An editor whose text did
not change adds no record.

## parseHTML applies to hidden and custom columns as to others

With `parseHTML: true`, the cells of a column with the type `hidden` have their HTML from the build. Before, they had it as text
until their value changed. So `getLabel`, the processed values of `getData` and `getValue`, a download with these values, a search
and a column that `showColumn` shows now have the HTML. As in the other columns, images in it load at the build.

The HTML that a custom column gets before `createCell` has no scripts now, as in the other columns. A cell with the value
`undefined` is empty. Before, it showed the word `undefined` with `parseHTML: true`.

## An open editor stays when its row or column moves

`moveRow` and `moveColumn` keep an editor in the moved row or column open, with its text and the focus. Before, the move took
the focus from the editor in a browser. A text editor then saved and closed, and `moveRow` wrote the text in another row. The
other editors stayed open without the focus.

## onpaste gets the cells that the paste wrote

`onpaste` gave each value of the text the place that it has in a paste without hidden cells and merged ranges. With a hidden
column B, a paste of two values at A1 gave A1 and B1, but the values went to A1 and C1. Now each item has the column and the row
of the cell that got the value, also when a handler of the paste moved this cell. Rows that a search or a filter hides count as
hidden too. These values have no item now:

- A value that the paste leaves out, for example the one of a covered cell, or one that has no column or row because the
  worksheet cannot add one.
- A `null` in the rows that `onbeforepaste` returns, and the values after it in its row, which the paste does not write.
- A value whose cell a handler deleted.

In all other pastes, the items are the same as before.

## setValue leaves out a cell that the worksheet does not have

`setValue`, `setValueFromCoords`, `setRowData` and `setColumnData` threw an error for a cell, a row or a column that the
worksheet does not have. Now they change nothing there, and the other cells of a list still get their values. `setRowData(-1, …)`
no longer writes in the first row, and `setValue` leaves out a text that is not a cell name in upper case, such as `A0`, `12`
or `A1:B2`. Before, it could change another cell. It also leaves out `A01` and `A$1`, which changed A1 before. Use `A1`.

## An undo is right after an event handler changed the worksheet

An `onchange` handler can change the worksheet during a `setValue`, a paste or a fill: for example insert, delete, move or sort
rows, or change the same cell again. An undo then wrote to another cell, or gave a wrong value.

- When the handler changes the same cell again, for example to upper case, the record of the `setValue`, paste or fill has the
  last value, and the change of the handler has no record of its own.
- When the handler moves the cells of the changes before it, or the cells that their formulas name, for example with an insert or
  a delete, or when it changes the same radio column again, these changes now have their own history record before the record of
  the handler, and the changes after it have another one. So such a `setValue` can need more than one undo, and its first records
  have `selection: null`.
- In all other cases, for example when the handler changes another cell or adds a last row, one record has the whole change, after
  the records of the handler, as before.
- When an `onchange` handler throws, the changes until then can be undone. Before, they had no record. An error of a `render` function does not stop the changes any more.
- When the handler deletes cells that the rest of the change needs, their values are left out. Before, this threw an error in
  most cases.
- An `undo` in an `onchange` handler takes back the last action of the handler, as before. Without one, it takes back the change
  that runs. Before, it then took back the change before this one. A new value of the handler for a cell of the change that runs
  is a part of this change, so it counts as no action of the handler, and an `undo` takes back both.
- A paste that writes a cell of a merged range more than once keeps the style that the cell had before the paste for the undo.
- A paste that writes to no cell adds no record. Before, a paste on read-only cells added an empty one, and a paste outside a
  worksheet that adds no rows and columns threw an error.
- When the handler gives the cell its old value again, the change has no record.
- An `onbeforechange` handler can also move or delete the cell. The value then goes to the moved cell, and a deleted cell gets
  none. Before, the value went to the cell at the old place, or the change threw an error. The other values of a list or a paste
  go to the places that the action gave them.

## A radio column has one checked radio

The data could have more than one `true` in a radio column, for example in the first data or after `setData`. The browser checked
only the last one. Now the data has one `true` too, for the radio that is checked:

- Of the first data, of `setData` and of a new column, the last `true` stays, and the others get `false`.
- `insertRow` with a `true` unchecks the other radio of the column, without an `onchange`. The undo checks it again.
- The `render` function of the column also runs for a radio that another one unchecks.
- A cell that a merged range covers stays checked only when no other cell of the column is.
- In the row source mode, this applies to the rows of the window. The application keeps the values of the other rows.

The checkbox and radio columns now have their booleans before the first formula calculates. A formula that names a later checkbox
with the text `"true"` calculates with the boolean.

## The checkboxes and radios in cells have a name

The input of a checkbox or radio cell has the name of its cell as its `aria-label`, for example `A1`. The name follows the cell.
A name that the `render` function of the column or an `oncreatecell` handler gives the input stays: an `aria-label`, an
`aria-labelledby`, a `title`, or a `<label>` in the cell that names it with a text, an image or an attribute. The HTML that
`getLabel` and the processed values of `getData` give, and that a search reads, has no `aria-label` of the grid. These names do not
count now: a `<label for>` outside the cell, a `title` that the input gets later, and a label whose text comes only from CSS
(`content`) or that only a CSS class hides. Then give the input an `aria-label` or an `aria-labelledby`.

A cell can show the input in another element, such as a `<label>`. A change of the value, an undo and `openEditor` now change this
input too. A cell that shows a text in place of the input can change its value. Before, this threw an error.

In the row source mode, a merged range whose first cell is outside the window shows the checkbox or the radio with its state. It
is disabled, and the space key does nothing, because the cell to change is outside the window. F2, a double click and Delete
scroll to this cell and change it, as before. Before, it was always unchecked, and a click changed only the picture.

## The formulas of the row source mode have the right results after a load and a scroll

The rows that come in the window together, and the columns of the column window, now get all their values before their cells are
created. Before, a formula did not find the values of the rows that were added after it, for example in the first load.

- `rowSource.row` gives the values of all new rows before the first `oncreatecell` and `rowSource.height` of these
  rows. Before, each row had its calls after its values. The new rows are now created from the first one to the last one. A chain of formulas that name the row below goes as deep as the window, so with a
  `buffer` of about 2,000 rows or more it can end in a stack overflow. The default is 200.
- When a cell comes in the window, or `refreshRows` gives it a new value, the formulas of the other rows that name it calculate
  again, and their cells render again. When such a formula would now miss more values than in its last calculation, directly or
  through other formulas, because cells left the window, it keeps its result. With a `formulaEngine` of the application, only the
  cells that the formula names itself count.
- A checkbox or radio column has its booleans before the first formula calculates, also for values such as the text `"true"`.
  `oncreatecell` and `render` get this boolean too. Before, `oncreatecell` got the value of the row source, such as `"true"` or `0`.
- A formula uses the results that the other cells show. So a running balance stays right when its first rows leave the window
  and when a scroll up brings back rows before it, and each of its formulas calculates once, with one `onbeforeformula`.
- When a handler calls a method that changes the window while the cells are created, for example `setHeight`, `hideRow`,
  `hideColumn`, `scrollToRow`, `refreshRows`, `resetRows`, `setFreeze` or `setMerge` in `oncreatecell`, `onbeforeformula` or a `render`
  function, the change now comes after all new cells. Before, the table could get rows twice or lose rows. The handler runs for
  each cell, so all calls of a method give one change, with the last arguments, or with all rows and merged ranges that the calls
  name. When this change creates cells and their handlers make the same call again, for example a refresh of the same row, the
  call has no effect. With other arguments each time, or with two methods that cause each other, it stops after a few times. `setData` builds
  the worksheet again, so a handler must check whether it still has to call it.
- When such a handler throws an error during a scroll, the new rows that are not in the table have no values. The next window
  creates them.

## A paste over merged ranges keeps the cells next to them

A copy has a value for each cell of a merged range, also for the covered ones. A paste over a merged range gave the value of a
covered cell to the next cell that is not covered, so a range that was pasted on itself overwrote the cells next to it, or its
own value. Now:

- The value of a covered cell of the copy, and an empty value of another text, have no effect where the paste meets a covered cell.
  A covered cell has this empty value in the text of other spreadsheet applications. The other values still go to the cells
  after the range. When they need more rows or columns than the worksheet has, one insert adds all of them.
- The same applies to the covered cells of a range that starts above the cells of the paste, or to the left of them. Each
  other value is written in the data of its covered cell. Before, only the first one was, and the next values went to the cells
  after the range.
- The values that a paste repeats to fill the selection stay in the selection. Before, each merged range or hidden row or column
  in the selection moved the last values to the cells after it, or added rows and columns. The values of the text itself still
  go to the cells after the range.
- When the text has another value for a merged range of rows in its next row, the range keeps the first one.
- When there is no next column or row, and the worksheet cannot add one, the paste leaves out the values. Before, they could
  overwrite the last cell.
- A copy leaves out the hidden columns and rows of a merged range, as it does for other cells. When the first cell of the range
  is hidden, the first one that shows gives the value of the range.
- Ctrl+V and the context menu fill the selected area, which grows over the merged ranges that it touches. They start at its first
  column and row that are not hidden. Before, they started at the cell where the user started the selection, for example at the
  last one after a selection from right to left, and they ended at the last selected cell without the merged ranges. When the
  area is one merged range, the text is pasted once.
- The selected area now also grows over a merged range that only another range of the area touches.
- `oncopy` gets this area as `selectedRange`, so that a text that the handler makes from it fits the paste. One merged range
  gives its first cell. Before, it got the cells where the selection starts and ends, without the merged ranges between them.

The paste knows the covered cells of a copy from a worksheet of the same page, also when an `oncopy` handler gives a text with as
many rows and columns. Of another text, for example of an `onbeforepaste` handler, only the empty values have no effect on a
covered cell.

## setMerge has its history record before the events of its cells

`setMerge`, `replaceMerges` and the `mergeCells` of new data empty the other cells of a range. The `onbeforechange` and
`onchange` events of these cells now occur when all ranges are merged, and for `setMerge` after its history record. So a handler
can change the worksheet, for example insert or delete rows, and an undo of `setMerge` gives the values back. `replaceMerges` has
no history record, as before. Before, such a handler made the merge throw an error or lose values.

- The `cell` of these events is the first cell of the range, which shows. `x` and `y` are still the place of the emptied cell.
- A cell of the range that the handler gives another value keeps it. A formula whose references the handler only moves does not.
- When the handler undoes the merge, the cells keep their values. When it removes the range, for example with `removeMerge`, the
  cells that are not empty yet keep them. But when it splits the range with an insert, a delete or a sort, the cells are emptied.
- `onmerge` has the place of the range after the changes of the handlers. It does not occur when they removed the range.
- The undo of `setMerge` gives the values back also when `removeMerge` or `replaceMerges` removed the range since. A cell that
  another range covers now, or that has another value, keeps its value.
- When a handler moves a cell of `setRowData` or `setColumnData`, for example with an insert, the cell gets its value at the new
  place. The value of a deleted cell is left out. Before, the next values went to the old place, or an error occurred. Cells that
  the call adds after the last one, for example with `minSpareRows`, get the next values, as before.
- The record of `setMerge` that `onundo` and `onredo` get has the new field `emptied`: the values of the cells after the merge.
- A merged cell on the left of a new range still hides the text that is too long for it.

## setData removes a selection that the new data does not have

After `setData` with fewer rows, a selection with a deleted cell is removed, as after `deleteRow`. Before, the next key threw an
error, or the selection moved to the last row of `minSpareRows`. A selection in the rows or columns of `minSpareRows` or
`minSpareCols` stays at its place. A worksheet with pagination shows the last page when the new data does not have the page.
Before, it showed an empty page.

## Nested headers stay over their columns

`insertColumn` and `deleteColumn`, and their undo and redo, changed the `colspan` of the last nested header of each row only.
Now the nested headers stay over their columns:

- New columns belong to the nested header of the column next to which they go. So `insertColumn(1, 2, true)` widens the nested
  header of the column C, and `insertColumn(1, 1)` that of the column B.
- New columns next to a column without a nested header have none either.
- When the nested headers of a row cover more columns than the table has, new columns at the end fill these places first. So
  `colspan` does not grow when `setData` or `minSpareCols` adds the columns that the nested headers already cover.
- A delete narrows the nested headers of the deleted columns. A nested header without columns is removed from
  `options.nestedHeaders` and from the table, and comes back with an undo. A row without nested headers stays in the table.

When the first row of `nestedHeaders` is empty, the worksheet now shows the other rows. Before, it showed none.

The worksheet now copies the nested headers of the options, so a change of its columns does not change the objects of the
application. Read the current ones from `worksheet.options.nestedHeaders`.

## Calls for places outside the table change nothing

- `moveRow` and `moveColumn` return `false` and change nothing when the table does not have one of the two places. Before, they
  threw an error, and `moveRow` left the rows in a wrong state.
- `setMerge` shows the message "Invalid merged properties" and merges nothing when the range goes past the last row or column, as
  in the row source mode. Before, it threw an error.
- These methods also change nothing for a row, a column or a cell that the table does not have: `hideRow`, `showRow`, `hideColumn`,
  `showColumn`, `setHeight`, `setWidth`, `setComments` and `orderBy`, which returns `false`. They add no history entry and dispatch
  no event. In a list of rows, columns or comments, the others change. Before, most of these calls threw an error. An empty list
  or object changes nothing either: before, `setWidth([], 50)` and `setComments({})` added a history entry and dispatched their
  event. In the row source mode, so did `setComments` for a cell outside the window and `setHeight` for a row after the last one.
- The `comments` option leaves out the cells that the table does not have. Before, the worksheet was not created.
- `getLabel`, `getStyle`, `getComments`, `getHeader` and `getHeight` return an empty text for such a place, `getWidth` returns 0,
  and `isReadOnly` returns `false`. Before, they threw an error, or `getHeight` gave the default height in the row source mode. There, this also applies to a cell outside the
  window, so `isReadOnly` returns `false` there for a cell of a read-only column too.
- `getCell` and `getCellFromCoords` still throw an error when the table does not have the cell, so that they always return an
  element. The error now names the cell.
- `page` shows the last page for a number after it, and the first page for a number below -1. Before, it showed an empty page.
  Without `pagination`, it does nothing. Before, it removed all rows from the page.
- `updateSelectionFromCoords` selects the first row or column for a number below 0. Before, it threw an error. Without rows or
  columns, it and `selectAll` select nothing.
- `deleteColumn`, `shiftColumns`, `copy` and `download` work without rows, and `insertColumn` with `insertBefore` works without
  columns.

## Formulas of hidden columns, and of cells that an insert adds

- A formula in a column with the type `hidden` shows its result from the build, and calculates when a cell that it names changes.
  Before, its cell had the text of the formula until another formula named it or its value changed. `getValue`, `getData` and the
  other methods with `processed: true` give the result now, and the mask of the column applies. So `onbeforeformula` and a
  `formulaEngine` of the application get the formulas of hidden columns too.
- A formula that names a cell after the last row or column calculates when `insertRow` or `insertColumn` adds this cell with a
  value, and when an undo removes it.
- The undo of an insert in the middle of a range, such as `A1:A3`, gives its formula the result of the old range again. Before, the
  formula kept the result with the new cell.

## The undo of deleteColumn keeps the state of the cells

The cells of the column have their class names again: they are read-only when they were before, and a dropdown cell has its arrow,
a cell with a comment its marker, and a sorted column the arrow of its header. The classes of `options.classes` come back too.

## The spare rows and columns belong to the change that adds them

An undo of a change also removes the rows of `minSpareRows` and the columns of `minSpareCols` that the change added, and its redo adds
them again. Before, they had their own step. So the first Ctrl+Z after an edit in the last row took back only the new spare row,
which the worksheet added again at once, and a redo added one row more. `onundo` and `onredo` do not occur for these rows and
columns any more, and the spare rows and columns of new data have no step.

After Ctrl+Z, Ctrl+Y or a button of the toolbar removes the selected row or column, the nearest cell that shows is selected. Before, no cell was selected, so
the next Ctrl+Z did nothing. `undo()` and `redo()` still remove this selection.

`paste` returns `false` and changes nothing for a place before the first row or column. Before, it threw an error.

## The cell names of a formula are in upper case

A formula with a cell name in lower case, such as `=a1+1`, showed `#ERROR`. Now the worksheet writes the cell names of each new
formula in upper case, so this one becomes `=A1+1` and calculates. This applies to what the user types or pastes, and to the
formulas that the application gives: the data, `setValue`, new rows and columns, footers, the value that `onbeforechange` returns,
and `executeFormula`.

- `getValue`, `getData`, `onbeforechange` and `onchange` give the formula with the new names. The worksheet changes it in the data
  array of the application too.
- Texts in quotes, the names of functions, and the names of other worksheets with their cells stay as they are. `secureFormulas`
  still shows the whole formula in upper case, and now `getValue` gives the cell names in upper case with it too.
- A name of one to three letters and a number, such as `tax1`, is a cell. A longer name, such as `rate1`, stays.
- `onbeforeformula` and the `formulaEngine` of the application get the formula with the new names too.
- With `parseFormulas: false`, the cells and the footers keep their texts.
- This applies to each column type, so the `source` of a dropdown column needs the names of a formula in upper case too.

## A search compares with the texts of the cells

`search` and the filters compare with the values and with the texts that the cells show. Before, they compared with the HTML of
the cells, so a search for `c` found each row with a checkbox. An application that wrote a word for the search in an attribute
or a tag must put it in the value or in the text of the cell.

When a search or a filter saves the open editor, because its row leaves the table, it now finds the saved value too. It does not
when the save changes the rows, for example with a new row of `minSpareRows`, or when a handler starts another search.

The choice "(Blanks)" of a filter still finds only cells that show nothing. A cell with only an image or an icon is not blank.

## An error of a render function does not stop a change

When the `render` function of a column throws an error, the methods that change cells, rows, columns or
merged ranges, such as `setValue`, `paste`, `insertRow`, `setData`, `undo`, `closeEditor` and `resetRows`, now complete first, with
their events and the history record. Then they throw the first error, or the error of an event handler when one throws too. Before, `insertRow` lost
the rows after the new ones, and a paste stopped at the cell. An error of an event handler still stops them where it did before.

## A sort keeps the open editor open

`orderBy` from the application, and its undo and redo, now keep the open editor and its focus, as `moveRow` and `moveColumn` do. Before, the browser
took the focus from the editor without `pagination`, and a text editor saved and closed in the middle of the sort. A move and a
sort also send no `blur` and `focus` events to the input of the editor any more. A click on a header still saves the editor
first. An application that needs the saved value in the sort can call `closeEditor` before it.

With `pagination` or `lazyLoading`, a move or a sort can take the row of the editor off the page. When the editor then does not
close, because its `closeEditor` throws an error, the page with the editor shows. Before, the editor stayed open outside the
table, or the old page stayed with the new row numbers.

## The search box is empty when the search is over

A filter, `resetFilters`, and `insertRow`, `deleteRow` or `moveRow` after a search that finds all rows now empty the search box.
Before, the box kept the text of a search that was over. An application that reads `searchInput.value` after these calls gets an
empty text.

`oneditionend` now gets the new position of the cell when a handler of `onbeforechange`, `onchange` or `onafterchanges` moved it.
When the input of the open editor is not in its cell any more, `closeEditor` restores the cell without a save. Before, it threw
an error.
