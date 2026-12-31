import { getColumnNameFromId, getIdFromColumnName } from './internalHelpers.js';
import type { HistoryCellChange, Worksheet, WorksheetHistoryRecord } from '../types/internal';

/** An insert or a delete of rows (axis 1) or columns (axis 0) that another source made, as shiftRows and shiftColumns do. */
export type Shift = { axis: 0 | 1; at: number; count: number; insert: boolean };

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

/** The position of a cell after the shifts, or null when one of them deletes it. */
function moveCell(x: number, y: number, shifts: Shift[]): [number, number] | null {
    const cell: [number, number] = [Number(x), Number(y)];
    for (const shift of shifts) {
        const index = moveIndex(cell[shift.axis], shift);
        if (index === null) {
            return null;
        }
        cell[shift.axis] = index;
    }
    return cell;
}

/** The values by cell name after the shifts. */
function moveNames<T>(values: Record<string, T>, shifts: Shift[]): Record<string, T> {
    const moved: Record<string, T> = {};
    for (const [name, value] of Object.entries(values)) {
        const [x, y] = getIdFromColumnName(name);
        const cell = moveCell(x, y, shifts);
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

/** Change the columns in a record of setWidth, setHeight or setHeader. The values of a list of columns are in a list too. */
function carryLines(record: Extract<WorksheetHistoryRecord, { action: 'setWidth' | 'setHeight' | 'setHeader' }>, shift: Shift): WorksheetHistoryRecord | null {
    if (record.action === 'setHeight') {
        const row = shift.axis === 1 ? moveIndex(Number(record.row), shift) : record.row;
        return row === null ? null : { ...record, row };
    }
    if (shift.axis === 1) {
        return record;
    }
    if (Array.isArray(record.column)) {
        const columns = record.column.map((column) => moveIndex(Number(column), shift));
        function keep<T>(value: T) {
            return (Array.isArray(value) ? value.filter((_, k) => columns[k] !== null) : value) as T;
        }
        const column = columns.filter((x) => x !== null);
        return column.length ? ({ ...record, column, oldValue: keep(record.oldValue), newValue: keep(record.newValue) } as WorksheetHistoryRecord) : null;
    }
    const column = moveIndex(Number(record.column), shift);
    return column === null ? null : { ...record, column };
}

/** Change a record of cells, which keeps the rows and the columns in their places. */
function carryCells(
    record: Exclude<WorksheetHistoryRecord, StructureRecord | MoveRecord | SortRecord>,
    shift: Shift,
    undo: boolean
): WorksheetHistoryRecord | null {
    const shifts = [shift];
    switch (record.action) {
        case 'setValue': {
            const records: HistoryCellChange[] = [];
            for (const change of record.records) {
                const cell = moveCell(change.x, change.y, shifts);
                if (cell) {
                    records.push({ ...change, x: cell[0], y: cell[1], col: cell[0], row: cell[1] });
                }
            }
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
            return { ...record, oldValue: moveNames(record.oldValue, shifts), newValue: moveNames(record.newValue, shifts) };
        case 'setComments':
            return { ...record, oldValue: moveNames(record.oldValue, shifts), newValue: moveNames(record.newValue, shifts) };
        case 'setMerge': {
            const column = moveRange(record.column, [record.colspan, record.rowspan], shifts);
            if (column !== null) {
                return { ...record, column };
            }
            // The shift split the range, so the undo only gives the covered cells their values back
            const [x1, y1] = getIdFromColumnName(record.column);
            const records: HistoryCellChange[] = [];
            for (const [k, oldValue] of undo ? record.data.entries() : []) {
                const cell = moveCell(x1 + ((k + 1) % record.colspan), y1 + Math.floor((k + 1) / record.colspan), shifts);
                if (cell && oldValue != null && oldValue !== '') {
                    records.push({ x: cell[0], y: cell[1], col: cell[0], row: cell[1], value: '', oldValue });
                }
            }
            return records.length ? { action: 'setValue', records, selection: null } : null;
        }
        default:
            return carryLines(record, shift);
    }
}

/** Insert or delete items of a list at the position of a shift. */
function splice<T>(list: T[], { at, count, insert }: Shift, added: () => T) {
    return insert ? [...list.slice(0, at), ...Array.from({ length: count }, added), ...list.slice(at)] : [...list.slice(0, at), ...list.slice(at + count)];
}

/**
 * Change the cells of the rows that a record keeps, or the rows of its columns, for a shift on the other axis. While the
 * table has these rows or columns, the undo or the redo that removes them gives the record their elements.
 */
function carryKept(record: StructureRecord, shift: Shift, present: boolean): StructureRecord {
    // The undo creates the element of a cell without a record
    const missing = undefined as unknown as Worksheet['records'][number][number];
    if ('rowNode' in record) {
        const rowData = record.rowData.map((row) => splice(row, shift, () => ''));
        if (present) {
            return { ...record, rowData };
        }
        if (!shift.insert) {
            for (const row of record.rowRecords) {
                for (const cell of row.slice(shift.at, shift.at + shift.count)) {
                    cell?.element.remove();
                }
            }
        }
        return { ...record, rowData, rowRecords: record.rowRecords.map((row) => splice(row, shift, () => missing)) };
    }
    const data = splice(record.data, shift, () => new Array(record.numOfColumns).fill(''));
    return present ? { ...record, data } : { ...record, data, records: splice(record.records, shift, () => new Array(record.numOfColumns).fill(undefined)) };
}

/** Remove the data of rows or columns that the table has, and that a shift deletes, from their record. */
function dropData(record: StructureRecord, from: number, count: number): StructureRecord {
    function drop<T>(list: T[]) {
        return [...list.slice(0, from), ...list.slice(from + count)];
    }
    return 'rowNode' in record ? { ...record, rowData: drop(record.rowData) } : { ...record, data: record.data.map(drop), footers: record.footers.map(drop) };
}

/** Change a record of an insert or a delete. */
function carryStructure(record: StructureRecord, shift: Shift, undo: boolean): Carried {
    const { axis, at, count, insert } = shift;
    const rows = 'rowNode' in record;
    // The table has the rows or columns of the record now, and the undo or the redo removes them
    const present = undo === (record.action === 'insertRow' || record.action === 'insertColumn');
    let shifts: Shift[] = [shift];
    let changed: StructureRecord | null;

    if (axis !== (rows ? 1 : 0)) {
        changed = carryKept(record, shift, present);
    } else {
        const position = Number('rowNode' in record ? record.rowNumber : record.columnNumber);
        const size = Number('rowNode' in record ? record.numOfRows : record.numOfColumns);
        const first = record.insertBefore ? position : position + 1;
        const end = first + size;
        let moved = 0;
        let left = size;
        let kept = record;
        if (insert) {
            if (at <= first) {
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
        const before = undo ? shifts : [shift];
        changed = moveBefore(changed, before);
        if (changed.formulas) {
            changed.formulas = changed.formulas.flatMap((formula) => {
                // A footer has no row
                const cell = moveCell(formula.x, formula.y, formula.footer ? before.filter((step) => step.axis === 0) : before);
                return cell ? [{ ...formula, x: cell[0], y: cell[1] }] : [];
            });
        }
    }
    return { record: changed, shifts };
}

/** Move the merged ranges that a record removed. They are at their positions before the action. */
function moveBefore<T extends StructureRecord | MoveRecord>(record: T, shifts: Shift[]): T {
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

/** Change a record of a move. */
function carryMove(record: MoveRecord, shift: Shift, undo: boolean): Carried {
    const { axis, at, count, insert } = shift;
    if (axis !== (record.action === 'moveRow' ? 1 : 0)) {
        return { record: moveBefore(record, [shift]), shifts: [shift] };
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
        // The new ones go before the same neighbour, or before the moved one
        const others = at > here ? at - 1 : at;
        const target = others > there ? others + 1 : others;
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
function carrySort(record: SortRecord, shift: Shift, undo: boolean): Carried {
    const { axis, at, count, insert } = shift;
    if (axis === 0) {
        // Without the sorted column, no header gets the arrow
        return { record: { ...record, column: record.column < 0 ? -1 : (moveIndex(Number(record.column), shift) ?? -1) }, shifts: [shift] };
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
        shifts = [{ ...shift, at: target }];
        changed = across.map((position) => (position >= target ? position + count : position));
        changed = [...changed.slice(0, at), ...Array.from({ length: count }, (_, k) => target + k), ...changed.slice(at)];
    } else {
        const removed = across.slice(at, at + count);
        shifts = deletes(axis, removed);
        // By position, the number of deleted positions before it
        const gone = new Set(removed);
        const before: number[] = [];
        let total = 0;
        for (let position = 0; position < size; position++) {
            before.push(total);
            total += gone.has(position) ? 1 : 0;
        }
        changed = [...across.slice(0, at), ...across.slice(at + count)].map((position) => position - before[position]);
    }
    let rows = changed;
    if (!undo) {
        rows = new Array(changed.length);
        for (const [old, position] of changed.entries()) {
            rows[position] = old;
        }
    }
    return { record: { ...record, rows }, shifts };
}

/** Change one record for one shift. */
function carryOne(record: WorksheetHistoryRecord, shift: Shift, undo: boolean): Carried {
    switch (record.action) {
        case 'insertRow':
        case 'deleteRow':
        case 'insertColumn':
        case 'deleteColumn':
            return carryStructure(record, shift, undo);
        case 'moveRow':
        case 'moveColumn':
            return carryMove(record, shift, undo);
        case 'orderBy':
            return carrySort(record, shift, undo);
        default:
            return { record: carryCells(record, shift, undo), shifts: [shift] };
    }
}

/**
 * Change the records of the undo history for a shift of the table that has no record, so that undo and redo change the same
 * cells as without the shift. The first record is the next one to undo or redo. A record of which nothing is left goes. When a
 * record cannot take the shift, it and the records after it go, because they would change other cells.
 * @param records - The records, in the order of the undo or the redo.
 * @param shift - The shift of the table.
 * @param undo - True for the records to undo, false for the records to redo.
 * @returns The changed records.
 */
export function shiftRecords(records: WorksheetHistoryRecord[], shift: Shift, undo: boolean): WorksheetHistoryRecord[] {
    const result: WorksheetHistoryRecord[] = [];
    let shifts = [shift];
    for (const original of records) {
        let record: WorksheetHistoryRecord | null = original;
        const next: Shift[] = [];
        for (const [k, step] of shifts.entries()) {
            if (!record) {
                // Nothing of the record is left, so the table is the same on its other side
                next.push(...shifts.slice(k));
                break;
            }
            const carried = carryOne(record, step, undo);
            if (!carried) {
                return result;
            }
            record = carried.record;
            next.push(...carried.shifts);
        }
        shifts = next;
        if (record) {
            result.push(record);
        }
        if (!shifts.length) {
            result.push(...records.slice(records.indexOf(original) + 1));
            break;
        }
    }
    return result;
}
