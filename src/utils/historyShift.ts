import { getColumnNameFromId, getIdFromColumnName } from './internalHelpers.js';
import { isChecked } from './values.js';
import type { HistoryCellChange, Worksheet, WorksheetHistoryRecord } from '../types/internal';

/** An insert or a delete of rows (axis 1) or columns (axis 0) that another source made, as shiftRows and shiftColumns do. */
export type Shift = {
    axis: 0 | 1;
    at: number;
    count: number;
    insert: boolean;
    /** An insert for minSpareRows or minSpareCols, at the end of the table. */
    spare?: boolean;
};

type StructureRecord = Extract<WorksheetHistoryRecord, { action: 'insertRow' | 'deleteRow' | 'insertColumn' | 'deleteColumn' }>;
type MoveRecord = Extract<WorksheetHistoryRecord, { action: 'moveRow' | 'moveColumn' }>;
type SortRecord = Extract<WorksheetHistoryRecord, { action: 'orderBy' }>;

/**
 * A record after the shifts, or null when nothing is left to undo, and the shifts as they are on the other side of the
 * record. Null when the record cannot take the shifts.
 */
type Carried = { record: WorksheetHistoryRecord | null; shifts: Shift[] } | null;

/** The position of a row or column after a shift, or null when the shift deletes it. */
function moveIndex(index: number, shift: Shift): number | null {
    if (index < shift.at) {
        return index;
    }
    if (shift.insert) {
        return index + shift.count;
    }
    return index < shift.at + shift.count ? null : index - shift.count;
}

/**
 * A function that gives the position of a row or column after the shifts, or null when one of them deletes it. The shifts are
 * one insert, or deletes from the last position to the first one, as `deletes` gives them. A sort can turn one delete into
 * thousands, so each position needs a search and not a loop.
 */
function mover(shifts: Shift[]): (index: number) => number | null {
    if (shifts.length === 1) {
        return (index) => moveIndex(index, shifts[0]);
    }
    const ranges: { at: number; end: number; before: number }[] = [];
    let before = 0;
    for (const { at, count } of [...shifts].reverse()) {
        ranges.push({ at, end: at + count, before });
        before += count;
    }
    return (index) => {
        // The number of deletes that start at or before the position
        let low = 0;
        let high = ranges.length;
        while (low < high) {
            const middle = (low + high) >> 1;
            if (ranges[middle].at <= index) {
                low = middle + 1;
            } else {
                high = middle;
            }
        }
        const last = ranges[low - 1];
        if (!last) {
            return index;
        }
        return index < last.end ? null : index - last.before - (last.end - last.at);
    };
}

/** A function that gives the position of a cell after the shifts, or null when one of them deletes it. */
function cellMover(shifts: Shift[]): (x: number, y: number) => [number, number] | null {
    if (!shifts.length) {
        return (x, y) => [Number(x), Number(y)];
    }
    const move = mover(shifts);
    const { axis } = shifts[0];
    return (x, y) => {
        const cell: [number, number] = [Number(x), Number(y)];
        const index = move(cell[axis]);
        if (index === null) {
            return null;
        }
        cell[axis] = index;
        return cell;
    };
}

/** The values by cell name after the shifts. */
function moveNames<T>(values: Record<string, T>, shifts: Shift[]): Record<string, T> {
    const moved: Record<string, T> = {};
    const moveCell = cellMover(shifts);
    for (const [name, value] of Object.entries(values)) {
        const [x, y] = getIdFromColumnName(name);
        const cell = moveCell(x, y);
        if (cell) {
            moved[getColumnNameFromId(cell)] = value;
        }
    }
    return moved;
}

/** The first cell of a merged range after the shifts, or null when one of them splits it, as shiftRows and shiftColumns do. */
function moveRange(name: string, spans: [number, number], shifts: Shift[]): string | null {
    const cell = getIdFromColumnName(name) as [number, number];
    for (const { axis, at, count, insert } of shifts) {
        const first = cell[axis];
        const end = first + spans[axis];
        if (insert ? at > first && at < end : at < end && at + count > first) {
            return null;
        }
        if (at <= first) {
            cell[axis] += insert ? count : -count;
        }
    }
    return getColumnNameFromId(cell);
}

/** A selected range after the shifts, or null when they delete all of it. */
function moveSelection(range: (number | string)[], shifts: Shift[]): number[] | null {
    const moved = range.map(Number);
    for (const { axis, at, count, insert } of shifts) {
        const [low, high] = moved[axis] <= moved[axis + 2] ? [axis, axis + 2] : [axis + 2, axis];
        if (insert) {
            moved[low] += at <= moved[low] ? count : 0;
            moved[high] += at <= moved[high] ? count : 0;
        } else {
            const end = at + count;
            moved[low] = moved[low] < at ? moved[low] : Math.max(at, moved[low] - count);
            moved[high] = moved[high] < at ? moved[high] : moved[high] < end ? at - 1 : moved[high] - count;
            if (moved[high] < moved[low]) {
                return null;
            }
        }
    }
    return moved;
}

/** The deletes of a list of positions, as shifts that apply one after the other. The last positions go first. */
function deletes(axis: 0 | 1, positions: number[]): Shift[] {
    const shifts: Shift[] = [];
    for (const position of [...positions].sort((a, b) => b - a)) {
        const last = shifts.at(-1);
        if (last?.at === position + 1) {
            last.at = position;
            last.count++;
        } else {
            shifts.push({ axis, at: position, count: 1, insert: false });
        }
    }
    return shifts;
}

/**
 * Deletes that apply one after the other, as the same deletes from the last position to the first one, so that no delete moves
 * the positions of the next ones.
 */
function ordered(shifts: Shift[]): Shift[] {
    if (shifts.every((shift, k) => k === 0 || shift.at + shift.count <= shifts[k - 1].at)) {
        return shifts;
    }
    // The list needs room for the last positions of all deletes, as they are before the first delete
    let size = 0;
    for (const { at, count } of [...shifts].reverse()) {
        size = Math.max(size, at) + count;
    }
    // The positions before the first delete, by their positions now
    const positions = Array.from({ length: size }, (_, index) => index);
    return deletes(
        shifts[0].axis,
        shifts.flatMap(({ at, count }) => positions.splice(at, count))
    );
}

/** Change the columns in a record of setWidth, setHeight or setHeader. The values of a list of columns are in a list too. */
function carryLines(
    record: Extract<WorksheetHistoryRecord, { action: 'setWidth' | 'setHeight' | 'setHeader' }>,
    shifts: Shift[]
): WorksheetHistoryRecord | null {
    const { axis } = shifts[0];
    const move = mover(shifts);
    if (record.action === 'setHeight') {
        const row = axis === 1 ? move(Number(record.row)) : record.row;
        return row === null ? null : { ...record, row };
    }
    if (axis === 1) {
        return record;
    }
    if (Array.isArray(record.column)) {
        const columns = record.column.map((column) => move(Number(column)));
        function keep<T>(value: T) {
            return (Array.isArray(value) ? value.filter((_, k) => columns[k] !== null) : value) as T;
        }
        const column = columns.filter((x) => x !== null);
        return column.length ? ({ ...record, column, oldValue: keep(record.oldValue), newValue: keep(record.newValue) } as WorksheetHistoryRecord) : null;
    }
    const column = move(Number(record.column));
    return column === null ? null : { ...record, column };
}

/**
 * Without the radio that unchecked it, a radio is a change of its own, which a redo has to make.
 * @param changes - The changes of a record, after some of them went.
 */
export function freeRadios(changes: HistoryCellChange[]) {
    // From the last change to the first one, because a radio can have unchecked several others, which come before it
    for (let i = changes.length - 1; i >= 0; i--) {
        const next = changes[i + 1];
        if (changes[i].unchecked && !(next?.x === changes[i].x && (next.unchecked || isChecked(next.value)))) {
            delete changes[i].unchecked;
        }
    }
}

/** Change a record of cells, which keeps the rows and the columns in their places. */
function carryCells(
    record: Exclude<WorksheetHistoryRecord, StructureRecord | MoveRecord | SortRecord>,
    shifts: Shift[],
    undo: boolean
): WorksheetHistoryRecord | null {
    const moveCell = cellMover(shifts);
    switch (record.action) {
        case 'setValue': {
            const records: HistoryCellChange[] = [];
            for (const change of record.records) {
                const cell = moveCell(change.x, change.y);
                if (cell) {
                    records.push({ ...change, x: cell[0], y: cell[1], col: cell[0], row: cell[1] });
                }
            }
            freeRadios(records);
            return records.length
                ? {
                      ...record,
                      records,
                      selection: record.selection && (moveSelection(record.selection, shifts) as typeof record.selection),
                      ...(record.newStyle && { newStyle: moveNames(record.newStyle, shifts) }),
                      ...(record.oldStyle && { oldStyle: moveNames(record.oldStyle, shifts) }),
                  }
                : null;
        }
        case 'setStyle':
        case 'setComments': {
            const oldValue = moveNames<string | null>(record.oldValue, shifts);
            const newValue = moveNames<string | null | undefined>(record.newValue, shifts);
            const left = Object.keys(oldValue).length + Object.keys(newValue).length;
            return left ? ({ ...record, oldValue, newValue } as WorksheetHistoryRecord) : null;
        }
        case 'setMerge': {
            const column = moveRange(record.column, [record.colspan, record.rowspan], shifts);
            if (column !== null) {
                return { ...record, column };
            }
            // The shift split the range, so the undo only gives the covered cells their values back
            const [x1, y1] = getIdFromColumnName(record.column);
            const records: HistoryCellChange[] = [];
            for (const [k, oldValue] of undo ? record.data.entries() : []) {
                const cell = moveCell(x1 + ((k + 1) % record.colspan), y1 + Math.floor((k + 1) / record.colspan));
                if (cell && oldValue != null && oldValue !== '') {
                    records.push({ x: cell[0], y: cell[1], col: cell[0], row: cell[1], value: '', oldValue });
                }
            }
            return records.length ? { action: 'setValue', records, selection: null } : null;
        }
        case 'setWidth':
        case 'setHeight':
        case 'setHeader':
            return carryLines(record, shifts);
        default:
            // An application can add its own records to the history
            return record;
    }
}

/** Insert or delete items of a list at the positions of the shifts. */
function splice<T>(list: T[], shifts: Shift[], added: () => T) {
    const [{ at, count, insert }] = shifts;
    if (insert) {
        return [...list.slice(0, at), ...Array.from({ length: count }, added), ...list.slice(at)];
    }
    const move = mover(shifts);
    return list.filter((_, index) => move(index) !== null);
}

/**
 * Change the cells of the rows that a record keeps, or the rows of its columns, for shifts on the other axis. While the
 * table has these rows or columns, the undo or the redo that removes them gives the record their elements.
 */
function carryKept(record: StructureRecord, shifts: Shift[], present: boolean): StructureRecord {
    // The undo creates the element of a cell without a record
    const missing = undefined as unknown as Worksheet['records'][number][number];
    if ('rowNode' in record) {
        const rowData = record.rowData.map((row) => splice(row, shifts, () => ''));
        if (present) {
            return { ...record, rowData };
        }
        if (!shifts[0].insert) {
            const move = mover(shifts);
            for (const row of record.rowRecords) {
                for (const [x, cell] of row.entries()) {
                    if (move(x) === null) {
                        cell?.element.remove();
                    }
                }
            }
        }
        return { ...record, rowData, rowRecords: record.rowRecords.map((row) => splice(row, shifts, () => missing)) };
    }
    const data = splice(record.data, shifts, () => new Array(record.numOfColumns).fill(''));
    return present ? { ...record, data } : { ...record, data, records: splice(record.records, shifts, () => new Array(record.numOfColumns).fill(undefined)) };
}

/** Remove the data of rows or columns that the table has, and that a shift deletes, from their record. */
function dropData(record: StructureRecord, from: number, count: number): StructureRecord {
    function drop<T>(list: T[]) {
        return [...list.slice(0, from), ...list.slice(from + count)];
    }
    return 'rowNode' in record ? { ...record, rowData: drop(record.rowData) } : { ...record, data: record.data.map(drop), footers: record.footers.map(drop) };
}

/** The table has the rows or columns of the record on this side, and the undo or the redo removes them. */
function isPresent(record: StructureRecord, undo: boolean) {
    return undo === (record.action === 'insertRow' || record.action === 'insertColumn');
}

/** The axis of the rows or columns of a record. */
function axisOf(record: StructureRecord | MoveRecord) {
    return record.action === 'insertRow' || record.action === 'deleteRow' || record.action === 'moveRow' ? 1 : 0;
}

/** Change a record of an insert or a delete: for one shift on its axis, or for all shifts on the other axis. */
function carryStructure(record: StructureRecord, given: Shift[], undo: boolean): Carried {
    const present = isPresent(record, undo);
    let shifts = given;
    let changed: StructureRecord | null;

    if (given[0].axis !== axisOf(record)) {
        changed = carryKept(record, given, present);
    } else {
        const [shift] = given;
        const { at, count, insert } = shift;
        const position = Number('rowNode' in record ? record.rowNumber : record.columnNumber);
        const size = Number('rowNode' in record ? record.numOfRows : record.numOfColumns);
        const first = record.insertBefore ? position : position + 1;
        const end = first + size;
        let moved = 0;
        let left = size;
        let kept = record;
        if (insert) {
            // Spare rows also stay after the rows that the record gives back at the end of the table
            if (at < first || (at === first && (present || !shift.spare))) {
                moved = count;
            } else if (present && at < end) {
                // The undo would have to remove two separate parts
                return null;
            } else {
                shifts = [{ ...shift, at: present ? at - size : at + size }];
            }
        } else if (present) {
            const before = Math.max(0, Math.min(first, at + count) - at);
            const inside = Math.max(0, Math.min(end, at + count) - Math.max(first, at));
            moved = -before;
            left = size - inside;
            kept = dropData(record, Math.max(first, at) - first, inside);
            shifts = count > inside ? [{ ...shift, at: at <= first ? at : Math.max(first, at - size), count: count - inside }] : [];
        } else if (at >= first) {
            shifts = [{ ...shift, at: at + size }];
        } else if (at + count > first) {
            // The rows or columns of the record were between the deleted ones
            moved = at - first;
            shifts = [
                { ...shift, at: end, count: at + count - first },
                { ...shift, count: first - at },
            ];
        } else {
            moved = -count;
        }
        if (!left) {
            changed = null;
        } else if ('rowNode' in kept) {
            changed = { ...kept, rowNumber: position + moved, numOfRows: left };
        } else {
            changed = { ...kept, columnNumber: position + moved, numOfColumns: left };
        }
    }

    if (changed) {
        // These positions are the ones before the action
        const before = undo ? shifts : given;
        changed = moveBefore(changed, before);
        if (changed.formulas) {
            const moveCell = cellMover(before);
            const moveFooter = cellMover(before.filter((step) => step.axis === 0));
            changed.formulas = changed.formulas.flatMap((formula) => {
                // A footer has no row
                const cell = (formula.footer ? moveFooter : moveCell)(formula.x, formula.y);
                return cell ? [{ ...formula, x: cell[0], y: cell[1] }] : [];
            });
        }
    }
    return { record: changed, shifts };
}

/** Move the merged ranges that a record removed. They are at their positions before the action. */
function moveBefore<T extends StructureRecord | MoveRecord | SortRecord>(record: T, shifts: Shift[]): T {
    if (!record.merges) {
        return { ...record };
    }
    const merges: Record<string, [number, number]> = {};
    for (const [name, spans] of Object.entries(record.merges)) {
        const moved = moveRange(name, spans, shifts);
        if (moved !== null) {
            merges[moved] = spans;
        }
    }
    return { ...record, merges };
}

/** Change a record of a move: for one shift on its axis, or for all shifts on the other axis. */
function carryMove(record: MoveRecord, given: Shift[], undo: boolean): Carried {
    const [shift] = given;
    const { axis, at, count, insert } = shift;
    if (axis !== axisOf(record)) {
        return { record: moveBefore(record, given), shifts: given };
    }
    // The place of the moved row or column on this side of the record, and on the other side
    const [here, there] = (undo ? [record.newValue, record.oldValue] : [record.oldValue, record.newValue]).map(Number);
    /** The position on the other side of a row or column that did not move. */
    function across(position: number) {
        const others = position > here ? position - 1 : position;
        return others >= there ? others + 1 : others;
    }

    let shifts: Shift[];
    let newHere: number;
    let newThere: number;
    if (insert) {
        // The new ones go before the same neighbour, or before the moved one. Spare ones go after the last one.
        const others = at > here ? at - 1 : at;
        const target = others > there || (shift.spare && others === there) ? others + 1 : others;
        shifts = [{ ...shift, at: target }];
        newHere = here + (at <= here ? count : 0);
        newThere = there + (target <= there ? count : 0);
    } else {
        const positions = Array.from({ length: count }, (_, k) => at + k);
        shifts = deletes(
            axis,
            positions.map((position) => (position === here ? there : across(position)))
        );
        if (here >= at && here < at + count) {
            return { record: null, shifts };
        }
        newHere = moveIndex(here, shift)!;
        newThere = there - positions.filter((position) => across(position) < there).length;
    }
    if (newHere === newThere) {
        return { record: null, shifts };
    }
    const changed = undo ? { ...record, newValue: newHere, oldValue: newThere } : { ...record, oldValue: newHere, newValue: newThere };
    return { record: moveBefore(changed, undo ? shifts : [shift]), shifts };
}

/** Change a record of a sort. Its rows have the old position of each row, by the new position. */
function carrySort(record: SortRecord, given: Shift[], undo: boolean): Carried {
    const [{ axis, at, count, insert }] = given;
    const move = mover(given);
    if (axis === 0) {
        // Without the sorted column, no header gets the arrow
        const column = record.column < 0 ? -1 : (move(Number(record.column)) ?? -1);
        return { record: moveBefore({ ...record, column }, given), shifts: given };
    }
    const size = record.rows.length;
    // By the position on this side, the position on the other side
    let across = record.rows;
    if (!undo) {
        across = new Array(size);
        for (const [position, old] of record.rows.entries()) {
            across[old] = position;
        }
    }
    let shifts: Shift[];
    let changed: number[];
    if (insert) {
        const target = at < size ? across[at] : size;
        shifts = [{ axis, at: target, count, insert }];
        changed = across.map((position) => (position >= target ? position + count : position));
        changed = [...changed.slice(0, at), ...Array.from({ length: count }, (_, k) => target + k), ...changed.slice(at)];
    } else {
        const removed = across.filter((_, position) => move(position) === null);
        shifts = deletes(axis, removed);
        // The other rows stay, so they have a position
        const moveAcross = removed.length ? mover(shifts) : (position: number) => position;
        changed = across.filter((_, position) => move(position) !== null).map((position) => moveAcross(position)!);
    }
    let rows = changed;
    if (!undo) {
        rows = new Array(changed.length);
        for (const [old, position] of changed.entries()) {
            rows[position] = old;
        }
    }
    return { record: moveBefore({ ...record, rows }, undo ? shifts : given), shifts };
}

/** Check if a record inserts or deletes rows or columns. */
function isStructure(record: WorksheetHistoryRecord): record is StructureRecord {
    return ['insertRow', 'deleteRow', 'insertColumn', 'deleteColumn'].includes(record.action);
}

/** Change one record for the shifts, which are one insert or some deletes. */
function carry(record: WorksheetHistoryRecord, shifts: Shift[], undo: boolean): Carried {
    switch (record.action) {
        case 'insertRow':
        case 'deleteRow':
        case 'insertColumn':
        case 'deleteColumn':
        case 'moveRow':
        case 'moveColumn': {
            if (shifts[0].axis !== axisOf(record)) {
                return carryLine(record, shifts, undo);
            }
            // On the same axis, one shift after the other
            let changed: StructureRecord | MoveRecord | null = record;
            const across: Shift[] = [];
            for (const [k, shift] of shifts.entries()) {
                if (!changed) {
                    // Nothing of the record is left, so the table is the same on its other side
                    across.push(...shifts.slice(k));
                    break;
                }
                const carried = carryLine(changed, [shift], undo);
                if (!carried) {
                    return null;
                }
                // The record keeps its action
                changed = carried.record as StructureRecord | MoveRecord | null;
                across.push(...carried.shifts);
            }
            return { record: changed, shifts: across };
        }
        case 'orderBy':
            return carrySort(record, shifts, undo);
        default:
            return { record: carryCells(record, shifts, undo), shifts };
    }
}

/** Change a record that inserts, deletes or moves rows or columns. */
function carryLine(record: StructureRecord | MoveRecord, shifts: Shift[], undo: boolean): Carried {
    return isStructure(record) ? carryStructure(record, shifts, undo) : carryMove(record, shifts, undo);
}

/** The number of rows or columns that the undo or the redo of a record adds on the axis of a shift. */
function growth(record: WorksheetHistoryRecord | null, axis: 0 | 1, undo: boolean) {
    if (!record || !isStructure(record) || axisOf(record) !== axis) {
        return 0;
    }
    const size = Number('rowNode' in record ? record.numOfRows : record.numOfColumns);
    return isPresent(record, undo) ? -size : size;
}

/**
 * Change the records of the undo history for a shift of the table that has no record, so that undo and redo change the same
 * cells as without the shift. The first record is the next one to undo or redo. A record of which nothing is left goes. When a
 * record cannot take the shift, it and the records after it go, because they would change other cells.
 * @param records - The records, in the order of the undo or the redo.
 * @param shift - The shift of the table.
 * @param undo - True for the records to undo, false for the records to redo.
 * @param size - The number of rows or columns after the shift. A record that would remove the last one goes too, with the
 * records after it. Infinity when the worksheet can be empty.
 * @returns The changed records.
 */
export function shiftRecords(records: WorksheetHistoryRecord[], shift: Shift, undo: boolean, size = Infinity): WorksheetHistoryRecord[] {
    const result: WorksheetHistoryRecord[] = [];
    let shifts = [shift];
    let left = size;
    let leftBefore = size + (shift.insert ? -shift.count : shift.count);
    for (const [k, original] of records.entries()) {
        const carried = carry(original, shifts, undo);
        if (!carried) {
            return result;
        }
        left += growth(carried.record, shift.axis, undo);
        leftBefore += growth(original, shift.axis, undo);
        // A worksheet that started without rows gets empty again
        if (left < 1 && leftBefore > 0) {
            return result;
        }
        if (carried.record) {
            result.push(carried.record);
        }
        shifts = ordered(carried.shifts);
        if (!shifts.length) {
            result.push(...records.slice(k + 1));
            break;
        }
    }
    return result;
}
