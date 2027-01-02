import { Errors } from '../utils/errors.js';
import { askConfirm } from '../utils/dialogs.js';
import { translate } from '../utils/dictionary.js';
import { freeRadios, shiftRecords, type Shift } from '../utils/historyShift.js';
import { getColumnNameFromId, getIdFromColumnName, injectArray } from '../utils/internalHelpers.js';
import { isChecked, isFormula } from '../utils/values.js';
import type { CellRecord, HistoryCellChange, WorksheetHistoryRecord, Worksheet } from '../types/internal';

/** 1 removes the rows or columns of the record, 0 inserts them again. */
type HistoryProcess = 0 | 1;

/** A merged range by its first and its last cell, which can still move. */
type CrossedRange = { colspan: number; rowspan: number; first: CellRecord; last: CellRecord };

/** A changed cell, which can still move, and the time of its change: later changes have a higher number. */
type Place = { cell: CellRecord; time: number };

/** The formulas of a change whose references moved before the end of its step. */
type MovedTexts = Partial<Pick<HistoryCellChange, 'value' | 'oldValue'>>;

/** The changes of a save during an undo, a redo, shiftRows or shiftColumns. */
type KeptSave = (Place & { change: HistoryCellChange })[];

type SetValueRecord = Extract<WorksheetHistoryRecord, { action: 'setValue' }>;

/** A record that changes only the order of the rows or columns. */
type OrderRecord = Extract<WorksheetHistoryRecord, { action: 'moveRow' | 'moveColumn' | 'orderBy' }>;

/** A change of the rows or columns during shiftRows, shiftColumns or the save of the open editor in an undo or a redo. */
type TableChange = { shift: Shift; /** The blank ones at the end of the deleted ones. */ blank: number } | { order: OrderRecord };

/** The changes of cells that one action makes: a setValue, a paste or a fill. */
type Step = Omit<SetValueRecord, 'action' | 'selection'>;

/** A step that runs, or that waits for addStep. */
type OpenStep = {
    step: Step;
    /** The number of its changes that are in the history already. */
    added: number;
    /** The last one of the other changes up to `read` by the coordinates of its cell, for a quick search. */
    cells: Map<string, HistoryCellChange>;
    read: number;
    /** The new values of these changes that a handler gave their cells afterwards. */
    values: Map<HistoryCellChange, HistoryCellChange['value']>;
    /** The last column and the last row of these cells and of the cells that their formulas name, or -1. */
    last: [number, number];
    /**
     * The index of the first record that a handler added after the last one of the changes, and the number of the changes then.
     * These records do not depend on the changes.
     */
    handled: { index: number; changes: number } | null;
};

/** The last column and the last row that a formula names. */
function getLastReference(value: HistoryCellChange['value']): [number, number] {
    const last: [number, number] = [-1, -1];
    if (isFormula(value)) {
        for (const [, column, row] of `${value}`.matchAll(/\$?([A-Z]+)\$?([0-9]+)/g)) {
            const cell = getIdFromColumnName(column + row);
            last[0] = Math.max(last[0], Number(cell[0]));
            last[1] = Math.max(last[1], Number(cell[1]));
        }
    }
    return last;
}

/** The place and the number of the rows or columns that a record inserts or deletes, or null for another record. */
function getShift(record: WorksheetHistoryRecord): Shift | null {
    switch (record.action) {
        case 'insertRow':
        case 'deleteRow': {
            const insert = record.action === 'insertRow';
            return { axis: 1, at: Number(record.rowNumber) + (insert && !record.insertBefore ? 1 : 0), count: Number(record.numOfRows), insert };
        }
        case 'insertColumn':
        case 'deleteColumn': {
            const insert = record.action === 'insertColumn';
            return { axis: 0, at: Number(record.columnNumber) + (insert && !record.insertBefore ? 1 : 0), count: Number(record.numOfColumns), insert };
        }
        default:
            return null;
    }
}

/** The number of blank rows or columns at the end of the deleted ones. They can be spare ones. */
function countBlank(count: number, isBlank: (index: number) => boolean) {
    let blank = 0;
    while (blank < count && isBlank(count - 1 - blank)) {
        blank++;
    }
    return blank;
}

/**
 * Add an insert, a delete, a move or a sort to the changes of a call.
 * @param changes - The changes.
 * @param record - The record of the change.
 * @param orders - Whether a move or a sort counts. It does not while the application or the handler set ignore, because it would get a record.
 */
function addChange(changes: TableChange[], record: WorksheetHistoryRecord, orders: boolean) {
    if (record.action === 'moveRow' || record.action === 'moveColumn' || record.action === 'orderBy') {
        if (orders) {
            changes.push({ order: record });
        }
        return;
    }
    const shift = getShift(record);
    if (!shift) {
        return;
    }
    if (isSpare(record)) {
        shift.spare = true;
        // New spare rows in the place of deleted ones are the same rows for the history. Deleted rows with data are not.
        const last = changes.filter((change) => 'order' in change || change.shift.axis === shift.axis).at(-1);
        if (last && 'shift' in last && last.blank && last.shift.at === shift.at) {
            const kept = Math.min(last.blank, shift.count);
            last.shift.count -= kept;
            last.blank -= kept;
            shift.at += kept;
            shift.count -= kept;
        }
    }
    let blank = 0;
    if (record.action === 'deleteRow') {
        const data = record.rowData;
        blank = countBlank(shift.count, (i) => !data[i]?.some(Boolean));
    } else if (record.action === 'deleteColumn') {
        const { data } = record;
        blank = countBlank(shift.count, (i) => !data.some((row) => row?.[i]));
    }
    if (shift.count) {
        changes.push({ shift, blank });
    }
}

/** Whether a record is an insert for minSpareRows or minSpareCols, which belongs to the record before it. */
function isSpare(record: WorksheetHistoryRecord | undefined) {
    return !!record && 'spare' in record && record.spare === true;
}

/**
 * Whether a record of setValue changed its cell. A formula that only calculated again kept its text, and it calculates
 * again after the cells that it names have their values.
 */
function isChange(record: HistoryCellChange) {
    return record.value !== record.oldValue || !isFormula(record.value);
}

/**
 * The undo history of a worksheet: the records of the changes, the position of undo and redo in them, and the flag that
 * stops new records while a change must not be recorded. It undoes and redoes the records.
 *
 * Each worksheet has one, as worksheet.history.
 */
export class History {
    readonly worksheet: Worksheet;

    /** The records, oldest first. */
    records: WorksheetHistoryRecord[] = [];

    /** The index of the record that undo reverts next, or -1 when there is nothing to undo. */
    index = -1;

    /** While true, add keeps no records. Undo and redo set it while they apply a record. */
    ignore = false;

    /** The cells of undone inserts that show another value than the redo gives them. */
    private readonly stale = new WeakSet<CellRecord>();

    /** The saves of the open editor during run, which get their records after it. Null while run keeps none. */
    private kept: KeptSave[] | null = null;

    /** During run, the cells that an undo or a redo changed, with the time of the last one. */
    private restored = new Map<CellRecord, number>();

    /** True during the save of the open editor in run: add keeps the record in kept. */
    private saving = false;

    /** Whether an undo or a redo runs. */
    private applying = false;

    /** The merged ranges that the running undo of an action puts back, from when the rows and the columns have their places. */
    private crossed: CrossedRange[] = [];

    /** The crossed ranges of the undos and redos around the running one, which a handler called. */
    private outer: CrossedRange[][] = [];

    /** The ranges for crossed by their positions, until then. */
    private waiting: Record<string, [number, number]> | null = null;

    /** During note, the changes of the rows and columns that carry has still to apply, in their order. Else null. */
    private changes: TableChange[] | null = null;

    /** The cells of the changes of a save until its step ends. A handler of the change can move or remove the cell. */
    private places = new Map<HistoryCellChange, Place & { texts: MovedTexts }>();

    /** The number of the last change in places or restored. */
    private time = 0;

    /**
     * During run, the number of the last records that redo leaves out, because a save changed a cell after their undo. The save
     * removes them when it gets its record, at the end of run.
     */
    private blocked = 0;

    /** The steps that run, the outer one first: a handler of a change can change other cells. */
    private open: OpenStep[] = [];

    /** The steps that ran, for addStep. */
    private readonly ran = new WeakMap<Step, OpenStep>();

    constructor(worksheet: Worksheet) {
        this.worksheet = worksheet;
    }

    /**
     * Keep a record of a change, unless the history ignores changes. The records that were undone are dropped, so they
     * can no longer be redone.
     */
    add(record: WorksheetHistoryRecord) {
        if (record.action === 'moveRow' || record.action === 'moveColumn' || record.action === 'orderBy') {
            this.splitWaiting(record);
        }
        // The move of an undo puts the row or the column in its place before it adds its record. It splits none of its ranges.
        if (record.action === 'moveRow' || record.action === 'moveColumn') {
            this.readyMerges();
        }
        if (this.changes) {
            addChange(this.changes, record, this.kept !== null && !this.ignore);
        }
        if (this.ignore !== true) {
            if (this.saving) {
                this.keep(record);
                return;
            }
            // A handler of an open step made this change. Not some(), because dependsOn also reads the changes of each step.
            if (this.open.filter((open) => this.dependsOn(record, open)).length) {
                this.addOpen();
            }
            const rest = record.action === 'setValue' ? this.fold(record) : record;
            if (rest) {
                for (const open of this.open) {
                    const changes = open.step.records.length;
                    if (open.handled?.changes !== changes) {
                        open.handled = { index: this.index + 1, changes };
                    }
                }
                this.push(rest);
            }
        }
    }

    /** Add a record after the last one that was not undone, and drop the undone ones. */
    private push(record: WorksheetHistoryRecord) {
        // The spare rows and columns of new data belong to no change, so they stay
        if (isSpare(record) && !this.canUndo()) {
            return;
        }
        const index = ++this.index;
        this.records = this.records.slice(0, index + 1);
        this.records[index] = record;
        this.blocked = 0;
    }

    /**
     * Run the changes of a step, which addStep then adds to the history as one record. An event handler can add records in the
     * meantime. Undo goes back in the order of the records, so a record that depends on the changes of the step until then, such
     * as a deleted row, gets them as a record before it. When the handler changes a cell of the step again, its value goes in the
     * record of the step.
     * @param step - The step. The changes go to its records, before their onchange handlers run.
     * @param change - Makes the changes. When it throws, the changes until then get their record.
     * @returns The result of change.
     */
    collect<T>(step: Step, change: () => T): T {
        // An undo has no records
        if (this.ignore) {
            return change();
        }
        // The save of an editor during an undo finds its cells by itself
        if (this.saving) {
            try {
                return change();
            } catch (error) {
                this.addStep(step);
                throw error;
            }
        }
        const open: OpenStep = { step, added: 0, cells: new Map(), read: 0, values: new Map(), last: [-1, -1], handled: null };
        this.ran.set(step, open);
        this.open.push(open);
        try {
            return change();
        } catch (error) {
            this.addOpen();
            throw error;
        } finally {
            this.open.splice(this.open.indexOf(open), 1);
        }
    }

    /** Add the changes of a step to the history, without those that it has already. A step without changes gets no record. */
    addStep(step: Step) {
        const range = this.worksheet.selection.range;
        const open = this.ran.get(step);
        const records = open ? this.getChanges(open) : step.records;
        // After a part of the step, and when a handler gave the cells their old values again, only formulas that calculated again
        // can remain, which an undo does not change
        if ((records.length && !open?.added && !open?.values.size) || records.some(isChange) || Object.keys(step.newStyle ?? {}).length) {
            this.add({ action: 'setValue', ...step, records, selection: range && [...range] });
        }
    }

    /** The changes of a step that are not in the history, with the last values of their cells. */
    private getChanges({ step, added, values }: OpenStep) {
        return step.records.slice(added).flatMap((change) => {
            if (!values.has(change)) {
                return [change];
            }
            const value = values.get(change);
            return value === change.oldValue ? [] : [{ ...change, value }];
        });
    }

    /**
     * Put the changes of a handler to cells of the open steps in these steps.
     * @returns The record without them, or null when nothing is left.
     */
    private fold(record: SetValueRecord): SetValueRecord | null {
        const rest = record.records.filter((change) => {
            const name = `${change.x},${change.y}`;
            const open = isChange(change) && [...this.open].reverse().find(({ cells }) => cells.has(name));
            if (open) {
                open.values.set(open.cells.get(name)!, change.value);
                this.extendLast(open, getLastReference(change.value));
            }
            return !open;
        });
        if (rest.length === record.records.length) {
            return record;
        }
        return rest.some(isChange) || Object.keys(record.newStyle ?? {}).length ? { ...record, records: rest } : null;
    }

    /**
     * Put the changes of the open steps until now in the history. The changes after them get another record. The records that
     * a handler added after the last one of the changes stay after them, so that an undo of the handler takes back these first.
     */
    private addOpen() {
        const end = this.index + 1;
        // A step that runs in a handler of another one comes after it
        for (const open of [...this.open].reverse()) {
            const { step, handled } = open;
            const { newStyle, oldStyle, force } = step;
            const changes = this.getChanges(open);
            if (changes.some(isChange) || Object.keys(newStyle ?? {}).length) {
                this.records = this.records.slice(0, ++this.index);
                this.records.splice(handled?.changes === step.records.length ? handled.index : end, 0, {
                    action: 'setValue',
                    records: changes,
                    ...(force && { force }),
                    selection: null,
                    ...(newStyle && { newStyle: { ...newStyle }, oldStyle: { ...oldStyle } }),
                });
            }
            this.dropOpen(open);
        }
    }

    /** The changes of an open step until now get no record any more. */
    private dropOpen(open: OpenStep) {
        const { records, newStyle = {}, oldStyle = {} } = open.step;
        for (const name of Object.keys(newStyle)) {
            delete newStyle[name];
            delete oldStyle[name];
        }
        open.added = records.length;
        open.read = records.length;
        open.cells.clear();
        open.values.clear();
        open.last = [-1, -1];
        open.handled = null;
    }

    /**
     * Whether an undo of an open step before the undo of the record would give a wrong result: the record moves the cells of the
     * step, or changes the same styles. See fold for a record that changes the same values.
     */
    private dependsOn(record: WorksheetHistoryRecord, open: OpenStep) {
        const { step, cells } = open;
        for (; open.read < step.records.length; open.read++) {
            const change = step.records[open.read];
            if (isChange(change)) {
                cells.set(`${change.x},${change.y}`, change);
                this.extendLast(open, [Number(change.x), Number(change.y)]);
                this.extendLast(open, getLastReference(change.value));
                this.extendLast(open, getLastReference(change.oldValue));
            }
        }
        const styles = step.newStyle ?? {};
        switch (record.action) {
            case 'setWidth':
            case 'setHeight':
            case 'setHeader':
            case 'setComments':
                return false;
            case 'setStyle':
                return Object.keys(record.newValue).some((name) => name in styles);
            case 'setValue':
                return Object.keys(record.newStyle ?? {}).some((name) => name in styles) || this.changesRadios(record, open);
            // New rows or columns after the cells and after the references of their formulas do not move them
            case 'insertRow':
                return this.getLast(open, 1) >= Number(record.rowNumber) + (record.insertBefore ? 0 : 1);
            case 'insertColumn':
                return this.getLast(open, 0) >= Number(record.columnNumber) + (record.insertBefore ? 0 : 1);
            default:
                return this.getLast(open, 1) >= 0;
        }
    }

    /** Whether a record changes a radio column that an open step changed too. A radio also changes the other cells of its column. */
    private changesRadios(record: SetValueRecord, { cells }: OpenStep) {
        const { columns } = this.worksheet.options;
        const radios = new Set(record.records.map(({ x }) => Number(x)).filter((x) => columns?.[x]?.type === 'radio'));
        return radios.size > 0 && [...cells.values()].some(({ x }) => radios.has(Number(x)));
    }

    private extendLast({ last }: OpenStep, cell: [number, number]) {
        last[0] = Math.max(last[0], cell[0]);
        last[1] = Math.max(last[1], cell[1]);
    }

    /** The last row (axis 1) or column (axis 0) that an open step changed until now, or -1. */
    private getLast({ step, last }: OpenStep, axis: 0 | 1) {
        let max = last[axis];
        // A paste also gives its styles to read-only cells, which keep their values
        for (const name of Object.keys(step.newStyle ?? {})) {
            max = Math.max(max, Number(getIdFromColumnName(name)[axis]));
        }
        return max;
    }

    /**
     * Run a change that gets no record of its own: an undo, a redo, shiftRows or shiftColumns. It can take the cell of the
     * open editor out of the table, and the editor then saves. This save is a change of the user, so it gets a record after
     * the change, at the place that its cell has then.
     */
    run<T>(change: () => T): T {
        const { ignore, kept, saving } = this;
        // A handler of the save can call undo, so a run can be in another one
        this.kept ??= ignore ? null : [];
        this.saving = false;
        this.ignore = true;
        try {
            return change();
        } finally {
            const saves = this.kept;
            this.ignore = !!ignore;
            this.kept = kept;
            this.saving = saving;
            if (!kept) {
                this.addSaves(saves ?? []);
                this.restored.clear();
                this.places.clear();
                this.blocked = 0;
            }
        }
    }

    /** Run a save of the open editor. During run, its records wait for the end of run. */
    save(change: () => void) {
        if (!this.kept || this.saving) {
            change();
            return;
        }
        this.saving = true;
        this.ignore = false;
        try {
            this.note(change);
        } finally {
            this.saving = false;
            this.ignore = true;
        }
    }

    /** Note the cell of a change during a save, before the handlers of the change. */
    place(change: HistoryCellChange, cell: CellRecord | undefined) {
        if (this.saving && cell) {
            // A change that the handler hides from the history removes no steps
            if (change.value !== change.oldValue && !this.ignore) {
                this.blocked = this.records.length - 1 - this.index;
            }
            this.places.set(change, { cell, time: ++this.time, texts: {} });
        }
    }

    /**
     * Note the cells that an undo or a redo changed. Saves before it can have changed them too.
     * @param changes - The changes of the record.
     */
    private noteRestored(changes: HistoryCellChange[]) {
        const { cells, options, records } = this.worksheet;
        this.time++;
        for (const { x, y } of changes.filter(isChange)) {
            const cell = records[y]?.[x];
            if (!cell) {
                continue;
            }
            this.restored.set(cell, this.time);
            // A radio that it checked unchecked the radio that a save checked. It does not change a read-only radio.
            if (options.columns[cells.getColumnIndex(x, y)]?.type === 'radio' && isChecked(options.data[y][x])) {
                for (const save of this.kept?.flat() ?? []) {
                    if (save.cell.x === cell.x) {
                        this.restored.set(save.cell, this.time);
                    }
                }
            }
        }
    }

    /** Keep the changed cells of a save. Of the other changes of an event handler during run, only a move and a sort get a record. */
    private keep(record: WorksheetHistoryRecord) {
        if (record.action === 'setValue') {
            this.kept!.push(
                record.records.flatMap((change) => {
                    const place = this.places.get(change);
                    this.places.delete(change);
                    return place ? [{ cell: place.cell, time: place.time, change: { ...change, ...place.texts } }] : [];
                })
            );
        }
    }

    /**
     * The saves in the order of their changes, so that a change by a handler of a save comes after this save. A handler of a
     * cell can run before the save changes its next cells. Then both are one step, because each can change cells of the other.
     */
    private orderSaves(saves: KeptSave[]) {
        const ordered: KeptSave[] = [];
        for (const save of saves.filter(({ length }) => length).sort((a, b) => a[0].time - b[0].time)) {
            const last = ordered.at(-1);
            if (last && save[0].time < last.at(-1)!.time) {
                last.push(...save);
                last.sort((a, b) => a.time - b.time);
            } else {
                ordered.push([...save]);
            }
        }
        return ordered;
    }

    /** Add the records of the saves, at the places of their cells. */
    private addSaves(saves: KeptSave[]) {
        const { records, rowSource, selection } = this.worksheet;
        for (const save of this.orderSaves(saves)) {
            const changes: HistoryCellChange[] = [];
            for (const { cell, change, time } of save) {
                // An undo or a redo after the change gave the cell another value, so nothing of the change is left
                if (time < (this.restored.get(cell) ?? 0)) {
                    continue;
                }
                // In the row source mode, a cell keeps its place, and its record goes when it leaves the window
                if (rowSource || records[cell.y]?.[cell.x] === cell) {
                    changes.push({ ...change, x: cell.x, y: cell.y, col: cell.x, row: cell.y });
                }
            }
            freeRadios(changes);
            // Without the changed cells, only formulas that calculated again can remain, which an undo does not change
            if (changes.some(({ value, oldValue }) => value !== oldValue)) {
                this.add({ action: 'setValue', records: changes, selection: selection.range && [...selection.range] });
            }
        }
    }

    /** Update the references in the formulas of the saves, when rows or columns move after them. */
    updateSaves(update: (formula: string) => string) {
        /** The values of a change that are formulas, with their new references. */
        function move({ value, oldValue }: HistoryCellChange): MovedTexts {
            return {
                ...(isFormula(value) && { value: update(value as string) }),
                ...(isFormula(oldValue) && { oldValue: update(oldValue as string) }),
            };
        }
        for (const { change } of this.kept?.flat() ?? []) {
            Object.assign(change, move(change));
        }
        // A handler can move the rows before the step of the change ends. The step keeps its records for onafterchanges.
        for (const [change, place] of this.places) {
            place.texts = move({ ...change, ...place.texts });
        }
    }

    /**
     * Before the undo of a delete gives a formula its text again. When a save changed the cell, the undo of the save gives
     * the text, and the cell keeps the saved value.
     * @returns Whether the cell keeps its value.
     */
    takeText(x: number, y: number, text: string) {
        const cell = this.worksheet.records[y]?.[x];
        const saves = (this.kept?.flat() ?? []).filter((save) => save.cell === cell).sort((a, b) => a.time - b.time);
        const changes = saves.map(({ change }) => change);
        // A formula that only calculated again kept its text. The first save has the value before all of them.
        const saved = changes.find(({ value, oldValue }) => value !== oldValue);
        if (saved) {
            saved.oldValue = text;
            return true;
        }
        for (const change of changes) {
            change.value = text;
            change.oldValue = text;
        }
        return false;
    }

    /** Drop all the records. */
    clear() {
        this.kept &&= [];
        this.changes &&= [];
        for (const open of this.open) {
            this.dropOpen(open);
        }
        this.records = [];
        this.index = -1;
        this.blocked = 0;
    }

    /**
     * Run a change that gets no record, and move the positions in the records with the rows and columns that it inserts or
     * deletes: the change of shiftRows or shiftColumns with its spare rows and columns, or the save of the open editor during
     * this or during an undo or a redo, with the changes of its handlers. When a handler moves or sorts rows or columns, this
     * gets its record, so that an undo finds the cells of the older records at their places.
     */
    note<T>(change: () => T): T {
        if (this.changes) {
            return change();
        }
        this.changes = [];
        try {
            return change();
        } finally {
            this.carryNoted();
            this.changes = null;
        }
    }

    /** Apply the changes until now to the records. An undo in a handler needs the records at their places. */
    private carryNoted() {
        const changes = this.changes ?? [];
        this.changes &&= [];
        for (const change of changes) {
            this.carry(change);
        }
    }

    /** Note the merged ranges of the undone action by their cells, when the rows and the columns have their places again. */
    readyMerges() {
        const { records } = this.worksheet;
        const ranges = Object.entries(this.waiting ?? {});
        this.waiting = null;
        this.crossed.push(
            ...ranges.map(([name, [colspan, rowspan]]) => {
                const [x, y] = getIdFromColumnName(name);
                return { colspan, rowspan, first: records[y]?.[x], last: records[y + rowspan - 1]?.[x + colspan - 1] };
            })
        );
    }

    /**
     * Put the merged ranges of the running undo back. The open editor does it before it saves, because a handler of the save
     * can move the rows, and the step of the handler then has the ranges that the move splits.
     * @param saves - True while the editor can be open. A range that has its cell waits until the end of the undo, because the
     * merge of a covered cell closes its editor without a save, and the first cell of a range can go to another row, which
     * saves the editor.
     */
    restoreMerges(saves = false) {
        const { editor, merges, records } = this.worksheet;
        const ranges: Record<string, [number, number]> = {};
        const waiting: CrossedRange[] = [];
        const edited = saves && editor.isOpen() ? editor.cell : null;
        for (const range of this.crossed) {
            const { colspan, rowspan, first, last } = range;
            // A handler of the save can have moved or removed the cells of ranges that waited
            const isWhole = last?.x - first?.x === colspan - 1 && last.y - first.y === rowspan - 1;
            if (!isWhole || records[first.y]?.[first.x] !== first || records[last.y]?.[last.x] !== last) {
                continue;
            }
            const rows = edited ? records.slice(first.y, last.y + 1) : [];
            if (rows.some((row) => row.slice(first.x, last.x + 1).some(({ element }) => element === edited))) {
                waiting.push(range);
                continue;
            }
            ranges[getColumnNameFromId([first.x, first.y])] = [colspan, rowspan];
        }
        this.crossed = waiting;
        if (Object.keys(ranges).length) {
            merges.restoreCrossed(ranges);
        }
    }

    /**
     * Before a handler undoes or redoes an action without some merged ranges: when such a range waits for the end of an undo
     * around it, it does not come back.
     */
    private dropWaiting(ranges: Record<string, unknown>) {
        this.outer = this.outer.map((crossed) => crossed.filter(({ first }) => !(getColumnNameFromId([first?.x, first?.y]) in ranges)));
    }

    /**
     * Give the step of a handler the ranges that still wait and that its move or sort splits, so that its undo gives them back.
     * @param record - The step. A move has its row or column in the new place already, and a sort not yet.
     */
    private splitWaiting(record: Extract<WorksheetHistoryRecord, { action: 'moveRow' | 'moveColumn' | 'orderBy' }>) {
        const axis = record.action === 'moveColumn' ? 'x' : 'y';
        const [from, to] = record.action === 'orderBy' ? [-1, -1] : [Number(record.oldValue), Number(record.newValue)];
        /** The place of a cell before the move. */
        function before(cell: CellRecord) {
            const place = { x: cell.x, y: cell.y };
            if (place[axis] === to) {
                place[axis] = from;
            } else if (place[axis] >= from && place[axis] < to) {
                place[axis]++;
            } else if (place[axis] <= from && place[axis] > to) {
                place[axis]--;
            }
            return place;
        }
        this.crossed = this.crossed.filter(({ colspan, rowspan, first, last }) => {
            const [start, end] = [before(first), before(last)];
            // A handler can have put a row or a column between the cells
            if (end.x - start.x !== colspan - 1 || end.y - start.y !== rowspan - 1) {
                return true;
            }
            // As a move does: the ranges that have the row or the column, or that it goes into
            const [low, high] = [start[axis], end[axis]];
            const splits = (from >= low && from <= high) || (from > to ? to > low && to <= high : to >= low && to < high);
            if (record.action !== 'orderBy' && !splits) {
                return true;
            }
            const name = getColumnNameFromId([start.x, start.y]);
            // A handler can have merged a range with the same first cell
            record.merges = { ...record.merges, [name]: record.merges?.[name] ?? [colspan, rowspan] };
            return false;
        });
    }

    /** Run the move of an undo or a redo, which note does not see as a change of a handler. */
    private moveBack(move: () => false | undefined) {
        const { changes } = this;
        this.changes = null;
        try {
            return move();
        } finally {
            this.changes = changes;
        }
    }

    /**
     * Clear the search for an undo or a redo of rows before it takes its records. The open editor can save then, and a handler
     * of this save can change the rows, so the next record can be another one.
     * @param records - The records to undo or redo: a change and its spare rows and columns.
     * @param undo - True for an undo.
     * @returns False when the user keeps the search, and after the questions of a move, the merged ranges that the user lets
     * it split, for removeMoveCrossed.
     */
    private leaveSearch(records: WorksheetHistoryRecord[], undo: boolean): boolean | string[] {
        const { editor, options, parent, rowManager, rows, view } = this.worksheet;
        if (!editor.isOpen() || options.search !== true || !view.results || view.results.length === rows.length) {
            return true;
        }
        const shifts = records.map(getShift).filter((shift) => shift?.axis === 1);
        const [record] = records;
        // The undo of spare rows after the move clears the search without a question
        let crossed: string[] | null = null;
        if (record?.action === 'moveRow' && !(undo && shifts.length)) {
            const [o, d] = undo ? [record.newValue, record.oldValue] : [record.oldValue, record.newValue];
            // The questions of moveRow, in its order, before it changes anything
            crossed = rows[o] && rows[d] ? rowManager.getMoveCrossed(o, d) : [];
            if (crossed.length && !askConfirm(parent.config, translate('This action will destroy any existing merged cells. Are you sure?'))) {
                return false;
            }
            if (!askConfirm(parent.config, translate('This action will clear your search results. Are you sure?'))) {
                return false;
            }
        } else if (!shifts.length) {
            return true;
        }
        for (const shift of shifts) {
            // An editor in a removed row closes without a save
            if (shift!.insert === undo) {
                editor.closeIn(1, shift!.at, shift!.at + shift!.count - 1);
            }
        }
        this.worksheet.resetSearch();
        return crossed ?? true;
    }

    /**
     * Remove the merged ranges that an undo or a redo of a move splits, after leaveSearch asked for them. The save of the editor
     * until then can have cancelled the redo or changed the ranges. When there are others, the move asks itself.
     */
    private removeMoveCrossed(record: WorksheetHistoryRecord | undefined, undo: boolean, asked: string[]) {
        const { merges, rowManager, rows } = this.worksheet;
        if (record?.action === 'moveRow') {
            const [o, d] = undo ? [record.newValue, record.oldValue] : [record.oldValue, record.newValue];
            const crossed = rows[o] && rows[d] ? rowManager.getMoveCrossed(o, d) : [];
            if (crossed.every((name) => asked.includes(name))) {
                merges.removeCrossed(crossed);
            }
        }
    }

    /** Move the positions in the records with an insert or a delete that gets no record, or add the record of a move or a sort. */
    private carry(change: TableChange) {
        if ('order' in change) {
            this.addOpen();
            this.push(change.order);
        } else if (change.shift.count) {
            this.shift(change.shift);
        }
    }

    /**
     * Move the positions in the records after an insert or a delete without a record, so that undo and redo change the same
     * cells as before. The records that cannot apply any more are dropped.
     */
    private shift(shift: Shift) {
        // A handler of an open step can call shiftRows
        this.addOpen();
        const { headers, options, rows } = this.worksheet;
        // After all shifts of a call, because spare rows and columns can come after a delete
        const lines = shift.axis === 1 ? rows.length : headers.length;
        const size = shift.axis === 1 && options.allowDeletingAllRows === true ? Infinity : lines;
        const undoable = shiftRecords(this.records.slice(0, this.index + 1).reverse(), shift, true, size).reverse();
        const redoable = shiftRecords(this.records.slice(this.index + 1), shift, false, size);
        if (this.blocked) {
            // The records that redo does not leave out come first
            const left = shiftRecords(this.records.slice(this.index + 1, this.records.length - this.blocked), shift, false, size);
            this.blocked = isSpare(redoable[0]) ? 0 : redoable.length - left.length;
        }
        // Without the change that the spare rows belong to, the next records do not fit the table
        this.records = isSpare(redoable[0]) ? undoable : [...undoable, ...redoable];
        this.index = undoable.length - 1;
    }

    /** Whether there is a record to undo. */
    canUndo() {
        // shiftRows can drop the change that the spare rows belong to
        let { index } = this;
        while (index >= 0 && isSpare(this.records[index])) {
            index--;
        }
        return index >= 0;
    }

    /** Whether there is a record to redo. */
    canRedo() {
        // A move or a sort of a handler gets its record later
        return this.index < this.records.length - 1 - this.blocked && !this.changes?.some((change) => 'order' in change);
    }

    /** The record to undo, or undefined when there is none. The next record to undo is the one before it. */
    back(): WorksheetHistoryRecord | undefined {
        if (this.canUndo()) {
            return this.records[this.index--];
        }
        return undefined;
    }

    /** The record to redo, or undefined when there is none. The next record to redo is the one after it. */
    forward(): WorksheetHistoryRecord | undefined {
        // Not canRedo, because a redo that runs goes on after a move of a handler
        if (this.index < this.records.length - 1 - this.blocked) {
            return this.records[++this.index];
        }
        return undefined;
    }

    /**
     * Note the cells of an undone insert whose values changed since the insert, maybe without a record. The redo gives them
     * the values of the insert, and showStale shows these. So nothing is left of the saves before the undo.
     * @param cells - The cells.
     * @param data - Their values.
     * @param inserted - Their values at the insert.
     */
    private noteStale(cells: CellRecord[][], data: HistoryCellChange['oldValue'][][], inserted: HistoryCellChange['oldValue'][][]) {
        this.time++;
        for (const [y, row] of cells.entries()) {
            for (const [x, cell] of row.entries()) {
                // A column that shiftColumns inserted since has no cell yet
                if (cell && data[y]?.[x] !== inserted[y]?.[x]) {
                    this.stale.add(cell);
                    this.restored.set(cell, this.time);
                }
            }
        }
    }

    /**
     * Keep the checked radios of the rows that the undo of a delete gives back, and uncheck the ones that a handler of a save or
     * the application checked since the delete. So nothing is left of the saves in these columns. The redo checks them again.
     * @returns The cells that show their new value later.
     */
    private keepRestoredRadios(historyRecord: Extract<WorksheetHistoryRecord, { action: 'insertRow' | 'deleteRow' }>, first: number) {
        const { cells, options } = this.worksheet;
        const rows = Array.from({ length: historyRecord.numOfRows }, (_, j) => first + j);
        const columns = new Set<number>();
        for (const [x, column] of options.columns.entries()) {
            if (column?.type === 'radio' && rows.some((y) => isChecked(options.data[y]?.[x]))) {
                columns.add(x);
            }
        }
        const unchecked: CellRecord[] = [];
        cells.keepOneRadio(rows, columns, unchecked, false);
        historyRecord.unchecked = unchecked;
        this.time++;
        for (const { cell } of this.kept?.flat() ?? []) {
            if (columns.has(cell.x)) {
                this.restored.set(cell, this.time);
            }
        }
        for (const cell of unchecked) {
            this.restored.set(cell, this.time);
        }
        return unchecked;
    }

    /** The radios that the undo of a delete unchecked, without the ones of a column that has a checked radio again. */
    private getFreeRadios(radios: CellRecord[]) {
        const { data } = this.worksheet.options;
        const columns = new Set<number>();
        return radios.filter(({ x }) => {
            const isFree = !columns.has(x) && !data.some((row) => isChecked(row[x]));
            columns.add(x);
            return isFree;
        });
    }

    /** Note a deleted cell that does not show its value. The undo of the delete shows it. */
    noteChanged(cell: CellRecord) {
        this.stale.add(cell);
    }

    /** Show the values of the cells that a redo of an insert gave back, and the ones of noteChanged. The cells keep their elements, with all that is set on them. */
    private showStale(cells: CellRecord[][]) {
        const { formulas, records } = this.worksheet;
        // A handler of a save can have removed a cell again
        const shown = cells.flat().filter((cell) => cell && this.stale.has(cell) && records[cell.y]?.[cell.x] === cell);
        for (const { x, y } of shown) {
            formulas.forget(x, y);
        }
        for (const { x, y } of shown) {
            this.worksheet.cells.refreshValue(x, y);
        }
        for (const cell of shown) {
            this.stale.delete(cell);
        }
    }

    /**
     * Process row
     */
    private processRow(type: HistoryProcess, historyRecord: Extract<WorksheetHistoryRecord, { action: 'insertRow' | 'deleteRow' }>) {
        const worksheet = this.worksheet;

        const rowIndex = !historyRecord.insertBefore ? historyRecord.rowNumber + 1 : +historyRecord.rowNumber;

        // An editor in a removed row closes without a save, before the reset of the search can detach it
        if (type === 1) {
            worksheet.editor.closeIn(1, rowIndex, rowIndex + historyRecord.numOfRows - 1);
        }

        // replaceMerges has no history entry, so a range that it made can be in the way. As the action itself does, split it.
        const merges = worksheet.merges;
        merges.removeCrossed(type === 1 ? merges.inRows(rowIndex, rowIndex + historyRecord.numOfRows - 1) : merges.isRowMerged(rowIndex, true));

        if (worksheet.options.search === true) {
            if (worksheet.view.results && worksheet.view.results.length !== worksheet.rows.length) {
                worksheet.resetSearch();
            }
        }

        // Remove row
        let removedAttached = false;
        if (type === 1) {
            const numOfRows = historyRecord.numOfRows;
            // A row that the filter hides shows when a redo or an undo gives it back
            worksheet.view.releaseRows(rowIndex, numOfRows);
            // Remove nodes. With pagination or lazy loading, a row can be outside the table body.
            for (let j = rowIndex; j < numOfRows + rowIndex; j++) {
                if (worksheet.rows[j].element.parentNode === worksheet.tbody) {
                    removedAttached = true;
                    worksheet.tbody.removeChild(worksheet.rows[j].element);
                }
            }
            // Remove references. The record keeps the elements as they are now, because shiftColumns can have changed them.
            // So does the data of a delete, because a shift can have removed the record of an earlier change of its cells. The
            // data of an insert stays, because its redo moves the references of its formulas again.
            historyRecord.rowRecords = worksheet.records.splice(rowIndex, numOfRows);
            const rowData = worksheet.options.data.splice(rowIndex, numOfRows);
            if (historyRecord.action === 'deleteRow') {
                historyRecord.rowData = rowData;
            } else {
                this.noteStale(historyRecord.rowRecords, rowData, historyRecord.rowData);
            }
            historyRecord.rowNode = worksheet.rows.splice(rowIndex, numOfRows);
            // The rows that a filter shows keep their place in the results
            worksheet.view.shiftResults(rowIndex, -numOfRows);
        } else {
            // Insert data
            const records = historyRecord.rowRecords.map((row) => {
                return [...row];
            });
            // A column can be hidden or shown since the rows left, and other columns can be frozen. updateFreeze places the
            // frozen columns again. The merged ranges of the rows are split here.
            for (const row of records) {
                for (const [x, record] of row.entries()) {
                    // A column that shiftColumns inserted since has no cell yet
                    if (!record) {
                        continue;
                    }
                    record.x = x;
                    record.element.style.display = worksheet.headers[x]?.style.display ?? '';
                    record.element.classList.remove('jss_freezed', 'jss_freezed_last');
                    record.element.style.left = '';
                    worksheet.columns.clip(record.element, 0);
                }
            }
            worksheet.records = injectArray(worksheet.records, rowIndex, records);

            const data = historyRecord.rowData.map((row) => {
                return [...row];
            });
            worksheet.options.data = injectArray(worksheet.options.data, rowIndex, data);

            worksheet.rows = injectArray(worksheet.rows, rowIndex, historyRecord.rowNode);
            for (let j = rowIndex; j < rowIndex + historyRecord.numOfRows; j++) {
                for (let i = 0; i < worksheet.headers.length; i++) {
                    if (!worksheet.records[j][i]) {
                        const { element } = worksheet.rows[j];
                        element.insertBefore(worksheet.rowManager.createRecord(j, i, worksheet.options.data[j][i]), element.children[i + 1]);
                    }
                }
            }
            if (worksheet.view.results) {
                // The rows that a filter shows keep their place in the results, and the rows that come back show
                worksheet.view.shiftResults(rowIndex, historyRecord.numOfRows);
                worksheet.view.placeResultRows(rowIndex, historyRecord.numOfRows);
            } else {
                // The same rule as insertRow
                worksheet.rowManager.placeNew(historyRecord.rowNode, worksheet.rows[rowIndex + historyRecord.numOfRows], worksheet.rows[rowIndex - 1]);
            }
        }

        for (let j = rowIndex; j < worksheet.rows.length; j++) {
            worksheet.rows[j].y = j;
        }

        for (let j = rowIndex; j < worksheet.records.length; j++) {
            for (const cell of worksheet.records[j]) {
                cell.y = j;
            }
        }

        // The selection and the editor stay on their cells. A selection with a removed cell is removed.
        const count = type === 1 ? -historyRecord.numOfRows : historyRecord.numOfRows;
        worksheet.editor.shift(1, rowIndex, count);
        worksheet.selection.shift(1, rowIndex, count);

        // The rows that the undo of a delete adds keep their formula texts, which name the cells at their positions after
        // the undo. The redo of an insert moves the references of its formulas, as the insert did. The redo of a delete
        // gives the references to the deleted cells #REF! again, and its undo gives the formulas their texts again.
        const deletes = historyRecord.action === 'deleteRow';
        const errors = new Errors();
        worksheet.formulas.updateTableReferences(
            type === 1
                ? { removed: { axis: 1, index: rowIndex, count: historyRecord.numOfRows, refErrors: deletes } }
                : { inserted: { axis: 1, index: rowIndex, count: historyRecord.numOfRows, keepTexts: deletes } },
            errors
        );
        let radios: CellRecord[] = [];
        if (historyRecord.unchecked) {
            if (!deletes) {
                radios = worksheet.cells.setRadios(historyRecord.unchecked, type === 1);
            } else if (type === 1) {
                radios = worksheet.cells.setRadios(this.getFreeRadios(historyRecord.unchecked), true);
            }
        }
        if (type === 0 && historyRecord.formulas) {
            worksheet.formulas.restoreTexts(historyRecord.formulas);
        }
        if (type === 0 && deletes) {
            radios = this.keepRestoredRadios(historyRecord, rowIndex);
        }

        this.readyMerges();

        // Respect pagination. An undo of an insert can remove the current page. The positions of the cells are up to date,
        // for the editor of a row that leaves the page.
        if (worksheet.options.pagination! > 0) {
            errors.run(() => worksheet.view.refreshPage());
        } else if (removedAttached && worksheet.options.lazyLoading === true) {
            // Lazy loading keeps a page of rows in the table body, so a redo or an undo that removes rows in it fills it again
            errors.run(() => worksheet.view.fillAfterDelete(rowIndex));
        }

        // At the end, because a render function can throw an error
        errors.run(() => worksheet.cells.showCells(radios));
        if (type === 0) {
            errors.run(() => this.showStale(historyRecord.rowRecords));
        }
        errors.throwFirst();
    }

    /**
     * Process column
     */
    private processColumn(type: HistoryProcess, historyRecord: Extract<WorksheetHistoryRecord, { action: 'insertColumn' | 'deleteColumn' }>) {
        const worksheet = this.worksheet;

        const columnIndex = !historyRecord.insertBefore ? historyRecord.columnNumber + 1 : historyRecord.columnNumber;

        // A range of replaceMerges can be in the way, as in processRow
        const merges = worksheet.merges;
        merges.removeCrossed(type === 1 ? merges.inColumns(columnIndex, columnIndex + historyRecord.numOfColumns - 1) : merges.isColMerged(columnIndex, true));

        // Remove column
        if (type === 1) {
            const numOfColumns = historyRecord.numOfColumns;
            // An editor in a removed column closes without a save
            worksheet.editor.closeIn(0, columnIndex, columnIndex + numOfColumns - 1);

            // The record keeps the elements as they are now, because shiftRows can have changed them. Its data is as for rows.
            const deletes = historyRecord.action === 'deleteColumn';
            const data: typeof historyRecord.data = [];
            historyRecord.nested = worksheet.columns.removeNested(columnIndex, numOfColumns, historyRecord.filled);
            historyRecord.columns = worksheet.options.columns.splice(columnIndex, numOfColumns);
            for (let i = columnIndex; i < numOfColumns + columnIndex; i++) {
                worksheet.headers[i].parentNode!.removeChild(worksheet.headers[i]);
                worksheet.cols[i].colElement.parentNode!.removeChild(worksheet.cols[i].colElement);
            }
            historyRecord.headers = worksheet.headers.splice(columnIndex, numOfColumns);
            historyRecord.cols = worksheet.cols.splice(columnIndex, numOfColumns);
            historyRecord.records = [];
            for (let j = 0; j < worksheet.records.length; j++) {
                for (let i = columnIndex; i < numOfColumns + columnIndex; i++) {
                    worksheet.records[j][i].element.parentNode!.removeChild(worksheet.records[j][i].element);
                }
                historyRecord.records[j] = worksheet.records[j].splice(columnIndex, numOfColumns);
                data[j] = worksheet.options.data[j].splice(columnIndex, numOfColumns);
            }
            if (deletes) {
                historyRecord.data = data;
            } else {
                this.noteStale(historyRecord.records, data, historyRecord.data);
            }
            // Process footers
            if (worksheet.options.footers) {
                const footers = worksheet.options.footers.map((footer) => footer.splice(columnIndex, numOfColumns));
                if (deletes) {
                    historyRecord.footers = footers;
                }
            }
        } else {
            // Insert data
            worksheet.columns.addNested(historyRecord.nested ?? []);
            // The worksheet always has column options, so deleteColumn stored them
            worksheet.options.columns = injectArray(worksheet.options.columns, columnIndex, historyRecord.columns!);
            worksheet.headers = injectArray(worksheet.headers, columnIndex, historyRecord.headers);
            worksheet.cols = injectArray(worksheet.cols, columnIndex, historyRecord.cols);

            let index = 0;
            for (let i = columnIndex; i < historyRecord.numOfColumns + columnIndex; i++) {
                worksheet.headerContainer.insertBefore(historyRecord.headers[index], worksheet.headerContainer.children[i + 1]);
                worksheet.colgroupContainer.insertBefore(historyRecord.cols[index].colElement, worksheet.colgroupContainer.children[i + 1]);
                index++;
            }

            for (let j = 0; j < historyRecord.data.length; j++) {
                worksheet.options.data[j] = injectArray(worksheet.options.data[j], columnIndex, historyRecord.data[j]);
                worksheet.records[j] = injectArray(worksheet.records[j], columnIndex, historyRecord.records[j]);
                let index = 0;
                for (let i = columnIndex; i < historyRecord.numOfColumns + columnIndex; i++) {
                    // A row that shiftRows inserted since has no cell yet
                    const cell = historyRecord.records[j][index]?.element ?? worksheet.rowManager.createRecord(j, i, historyRecord.data[j][index]);
                    worksheet.rows[j].element.insertBefore(cell, worksheet.rows[j].element.children[i + 1]);
                    index++;
                }
            }
            // Process footers
            if (worksheet.options.footers) {
                for (let j = 0; j < worksheet.options.footers.length; j++) {
                    worksheet.options.footers[j] = injectArray(worksheet.options.footers[j], columnIndex, historyRecord.footers[j]);
                }
            }
        }

        for (let i = columnIndex; i < worksheet.cols.length; i++) {
            worksheet.cols[i].x = i;
        }

        for (const [y, record] of worksheet.records.entries()) {
            for (let i = columnIndex; i < record.length; i++) {
                record[i].x = i;
                record[i].y = y;
            }
        }

        worksheet.columns.updateNestedSpans();

        const numOfColumns = historyRecord.numOfColumns;
        const restored = type === 0 ? historyRecord.filters : undefined;
        const removed = worksheet.columns.spliceFilters(columnIndex, type === 1 ? numOfColumns : 0, type === 1 ? 0 : numOfColumns);
        if (type === 1) {
            historyRecord.filters = removed;
        }

        // The selection and the editor stay on their cells. A selection with a removed cell is removed.
        const count = type === 1 ? -historyRecord.numOfColumns : historyRecord.numOfColumns;
        worksheet.editor.shift(0, columnIndex, count);
        worksheet.selection.shift(0, columnIndex, count);

        // The columns that the undo of a delete adds keep their formula texts. The redo of an insert moves the references
        // of its formulas, as the insert did. The redo of a delete gives the references to the deleted cells #REF! again,
        // and its undo gives the formulas their texts again.
        const deletes = historyRecord.action === 'deleteColumn';
        worksheet.formulas.updateTableReferences(
            type === 1
                ? { removed: { axis: 0, index: columnIndex, count: historyRecord.numOfColumns, refErrors: deletes } }
                : { inserted: { axis: 0, index: columnIndex, count: historyRecord.numOfColumns, keepTexts: deletes } }
        );
        if (type === 0 && historyRecord.formulas) {
            worksheet.formulas.restoreTexts(historyRecord.formulas);
        }

        this.readyMerges();

        // The frozen columns can be other columns now
        worksheet.columns.updateFrozenColumns();
        worksheet.columns.refreshFiltered(columnIndex, removed, restored);

        if (type === 0) {
            this.showStale(historyRecord.records);
        }
    }

    /**
     * Whether updateTable adds no spare rows and columns. An undo and a redo apply their records, and an open step adds them at
     * its end, so that they belong to it. A save of the open editor in the meantime is a change of the user, which adds them.
     */
    holdsSpare() {
        return (this.applying || this.open.length > 0) && !this.saving;
    }

    /** Apply a record, without events and without a new record for it. */
    private apply<T>(change: () => T): T {
        const spreadsheet = this.worksheet.parent;
        const { ignoreEvents } = spreadsheet;
        const { applying, waiting } = this;
        this.outer.push(this.crossed);
        this.crossed = [];
        this.waiting = null;
        spreadsheet.ignoreEvents = true;
        this.applying = true;
        try {
            return this.run(change);
        } finally {
            try {
                // A handler that throws can stop the undo after the rows and the columns have their places. When it stops the
                // save too, the editor stays open, and a range that has its cell does not come back.
                this.restoreMerges(true);
            } finally {
                spreadsheet.ignoreEvents = !!ignoreEvents;
                this.applying = applying;
                // A handler can call an undo in another one
                this.crossed = this.outer.pop()!;
                this.waiting = waiting;
            }
        }
    }

    /** Redo the spare rows and columns that belong to the last record. */
    private redoSpare() {
        while (isSpare(this.records[this.index + 1])) {
            if (!this.redoRecord()) {
                return;
            }
        }
    }

    /**
     * Undo last action
     */
    undo() {
        this.worksheet.rowManager.complete(() => this.undoStep());
    }

    /** undo, without the errors of the render functions of new cells. */
    private undoStep() {
        // An undo in a handler of an open step takes back the last action of the handler, or else the changes of this step
        this.addOpen();
        this.carryNoted();
        const historyRecord = this.apply(() => {
            let first = this.index;
            while (isSpare(this.records[first])) {
                first--;
            }
            const next = this.records.slice(Math.max(first, 0), this.index + 1);
            const { index: top } = this;
            const left = !this.canUndo() || this.leaveSearch(next, true);
            if (!left) {
                return next[0];
            }
            // The steps that a handler added go first
            for (let count = this.index - top; count > 0; count--) {
                this.undoRecord();
            }
            while (this.canUndo() && isSpare(this.records[this.index])) {
                this.undoRecord();
            }
            const { index } = this;
            if (Array.isArray(left)) {
                this.removeMoveCrossed(this.records[index], true, left);
            }
            const record = this.undoRecord();
            // A move that was cancelled keeps its spare rows
            if (record && this.index === index) {
                this.redoSpare();
            }
            return record;
        });

        // Events
        this.worksheet.dispatch('onundo', this.worksheet, historyRecord);
    }

    /** Apply the record to undo, and return it. */
    private undoRecord() {
        const worksheet = this.worksheet;

        // Records
        const records = [];

        // Update cells
        const historyRecord = worksheet.history.back();
        // A move can be cancelled at the search question
        let refused = false;
        this.waiting = (historyRecord && 'merges' in historyRecord && historyRecord.merges) || null;

        if (historyRecord) {
            if (historyRecord.action === 'insertRow') {
                this.processRow(1, historyRecord);
            } else if (historyRecord.action === 'deleteRow') {
                this.processRow(0, historyRecord);
            } else if (historyRecord.action === 'insertColumn') {
                this.processColumn(1, historyRecord);
            } else if (historyRecord.action === 'deleteColumn') {
                this.processColumn(0, historyRecord);
            } else if (historyRecord.action === 'moveRow') {
                refused = this.moveBack(() => worksheet.moveRow(historyRecord.newValue, historyRecord.oldValue)) === false;
            } else if (historyRecord.action === 'moveColumn') {
                refused = this.moveBack(() => worksheet.moveColumn(historyRecord.newValue, historyRecord.oldValue)) === false;
            } else if (historyRecord.action === 'setMerge') {
                this.dropWaiting({ [historyRecord.column]: true });
                worksheet.merges.undoMerge(historyRecord);
            } else if (historyRecord.action === 'setStyle') {
                worksheet.setStyle(historyRecord.oldValue, null, null, true); // true means force
            } else if (historyRecord.action === 'setWidth') {
                // The public overloads take one column or a list, not either
                (worksheet.setWidth as (column: number | number[], width: number | number[]) => void)(historyRecord.column, historyRecord.oldValue);
            } else if (historyRecord.action === 'setHeight') {
                worksheet.setHeight(historyRecord.row, historyRecord.oldValue);
            } else if (historyRecord.action === 'setHeader') {
                worksheet.setHeader(historyRecord.column, historyRecord.oldValue);
            } else if (historyRecord.action === 'setComments') {
                worksheet.setComments(historyRecord.oldValue);
            } else if (historyRecord.action === 'orderBy') {
                const rows = [];
                for (let j = 0; j < historyRecord.rows.length; j++) {
                    rows[historyRecord.rows[j]] = j;
                }
                // The sort split all merged ranges, and replaceMerges can have made new ones
                worksheet.merges.removeCrossed(Object.keys(worksheet.options.mergeCells || {}));
                worksheet.view.updateOrderArrow(historyRecord.column, historyRecord.order ? 0 : 1);
                worksheet.view.updateOrder(rows);
            } else if (historyRecord.action === 'setValue') {
                // The last change first, because a call of setValue can change a cell twice
                const { force } = historyRecord;
                let keeps = false;
                for (const { x, y, oldValue, unchecked } of historyRecord.records.filter(isChange).reverse()) {
                    // A checked radio comes before the one that it unchecked. When the application made it read-only after the
                    // change, both keep their values.
                    if (!unchecked) {
                        keeps = !force && !!worksheet.records[y]?.[x] && worksheet.cells.isReadOnly(x, y);
                    }
                    if (!keeps) {
                        records.push({ x, y, value: oldValue ?? undefined, force: force || unchecked });
                    }
                }
                if (historyRecord.oldStyle) {
                    worksheet.styles.reset(historyRecord.oldStyle, true, true);
                }
                // Update records
                worksheet.data.change(records);
                this.noteRestored(historyRecord.records);

                // Update selection
                if (historyRecord.selection) {
                    worksheet.updateSelectionFromCoords(
                        historyRecord.selection[0],
                        historyRecord.selection[1],
                        historyRecord.selection[2],
                        historyRecord.selection[3]
                    );
                }
            }
        }
        // The merged ranges that the action removed come back after its rows or columns. A cancelled move keeps the ranges,
        // and the record stays the next one to undo.
        if (refused) {
            this.index++;
            this.waiting = null;
        }
        this.readyMerges();
        this.restoreMerges();
        return historyRecord;
    }

    /**
     * Redo previously undone action
     */
    redo() {
        this.worksheet.rowManager.complete(() => this.redoStep());
    }

    /** redo, without the errors of the render functions of new cells. */
    private redoStep() {
        this.addOpen();
        this.carryNoted();
        const historyRecord = this.apply(() => {
            let last = this.index + 2;
            while (isSpare(this.records[last])) {
                last++;
            }
            // After a change of a save, a handler has nothing to redo
            const next = this.canRedo() ? this.records.slice(this.index + 1, last) : [];
            if (!next.length) {
                return undefined;
            }
            const left = this.leaveSearch(next, false);
            if (!left) {
                return next[0];
            }
            // The editor saved another value before the redo
            if (!this.canRedo()) {
                return undefined;
            }
            if (Array.isArray(left)) {
                this.removeMoveCrossed(this.records[this.index + 1], false, left);
            }
            const record = this.redoRecord();
            this.redoSpare();
            return record;
        });

        // Events
        this.worksheet.dispatch('onredo', this.worksheet, historyRecord);
    }

    /** Apply the record to redo, and return it. */
    private redoRecord() {
        const worksheet = this.worksheet;

        // A save during this redo does not stop it or the redo of its spare rows
        this.blocked = Math.max(Math.min(this.blocked, this.records.length - 2 - this.index), 0);
        const historyRecord = worksheet.history.forward();
        // A move can be cancelled at the search question
        let refused = false;

        // The merged ranges that the action removed go again before the action
        if (historyRecord && 'merges' in historyRecord && historyRecord.merges) {
            this.dropWaiting(historyRecord.merges);
            worksheet.merges.dropCrossed(historyRecord.merges);
        }

        if (historyRecord) {
            if (historyRecord.action === 'insertRow') {
                this.processRow(0, historyRecord);
            } else if (historyRecord.action === 'deleteRow') {
                this.processRow(1, historyRecord);
            } else if (historyRecord.action === 'insertColumn') {
                this.processColumn(0, historyRecord);
            } else if (historyRecord.action === 'deleteColumn') {
                this.processColumn(1, historyRecord);
            } else if (historyRecord.action === 'moveRow') {
                refused = this.moveBack(() => worksheet.moveRow(historyRecord.oldValue, historyRecord.newValue)) === false;
            } else if (historyRecord.action === 'moveColumn') {
                refused = this.moveBack(() => worksheet.moveColumn(historyRecord.oldValue, historyRecord.newValue)) === false;
            } else if (historyRecord.action === 'setMerge') {
                worksheet.merges.set(historyRecord.column, historyRecord.colspan, historyRecord.rowspan, 1, historyRecord.emptied);
            } else if (historyRecord.action === 'setStyle') {
                worksheet.setStyle(historyRecord.newValue, null, null, true); // true means force
            } else if (historyRecord.action === 'setWidth') {
                (worksheet.setWidth as (column: number | number[], width: number | number[]) => void)(historyRecord.column, historyRecord.newValue);
            } else if (historyRecord.action === 'setHeight') {
                worksheet.setHeight(historyRecord.row, historyRecord.newValue);
            } else if (historyRecord.action === 'setHeader') {
                worksheet.setHeader(historyRecord.column, historyRecord.newValue);
            } else if (historyRecord.action === 'setComments') {
                worksheet.setComments(historyRecord.newValue);
            } else if (historyRecord.action === 'orderBy') {
                worksheet.merges.removeCrossed(Object.keys(worksheet.options.mergeCells || {}));
                worksheet.view.updateOrderArrow(historyRecord.column, historyRecord.order);
                worksheet.view.updateOrder(historyRecord.rows);
            } else if (historyRecord.action === 'setValue') {
                const { force } = historyRecord;
                // A radio unchecks the other one itself
                const changes = historyRecord.records.filter((record) => isChange(record) && !record.unchecked);
                worksheet.data.change(changes.map(({ x, y, value }) => ({ x, y, value: value ?? undefined, force })));
                this.noteRestored(historyRecord.records);
                // Redo for changes in cells
                if (historyRecord.newStyle) {
                    worksheet.styles.reset(historyRecord.newStyle, true, true);
                }
                // Update selection
                if (historyRecord.selection) {
                    worksheet.updateSelectionFromCoords(
                        historyRecord.selection[0],
                        historyRecord.selection[1],
                        historyRecord.selection[2],
                        historyRecord.selection[3]
                    );
                }
            }
        }
        // A cancelled move keeps the ranges, so they are merged again, and the record stays the next one to redo
        if (refused) {
            this.index--;
            if (historyRecord && 'merges' in historyRecord && historyRecord.merges) {
                worksheet.merges.restoreCrossed(historyRecord.merges);
            }
        }
        return historyRecord;
    }
}
