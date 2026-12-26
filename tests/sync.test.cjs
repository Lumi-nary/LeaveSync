const assert = require('node:assert/strict');
const { readFileSync } = require('node:fs');
const { join } = require('node:path');
const test = require('node:test');
const { createContext, runInContext } = require('node:vm');

const source = readFileSync(join(__dirname, '..', 'Code.gs'), 'utf8');

class Sheet {
    constructor(name, id) {
        this.name = name;
        this.id = id;
        this.rows = [];
        this.maxRows = 100;
        this.maxColumns = 26;
        this.hidden = false;
        this.validations = new Map();
    }

    getName() { return this.name; }
    getSheetId() { return this.id; }
    getMaxRows() { return this.maxRows; }
    getMaxColumns() { return this.maxColumns; }
    insertColumnsAfter(_col, count) { this.maxColumns += count; }
    insertRowsAfter(_row, count) { this.maxRows += count; }
    deleteRows(row, count) { this.rows.splice(row - 1, count); }
    isSheetHidden() { return this.hidden; }
    hideSheet() { this.hidden = true; }
    setFrozenRows() {}
    setColumnWidth() {}
    setColumnWidths() {}
    hideColumns() {}
    setHiddenGridlines() {}
    setActiveRange() {}

    getLastColumn() {
        return Math.max(0, ...this.rows.filter(Boolean).map(row => row.findLastIndex(value => value !== '' && value !== undefined) + 1));
    }

    getLastRow() {
        return this.rows.findLastIndex(row => row?.some(value => value !== '' && value !== undefined)) + 1;
    }

    getRange(row, col, height = 1, width = 1) {
        if (typeof row === 'string') {
            const [first, last = first] = row.split(':').map(address => {
                const [, letters, number] = /^([A-Z]+)(\d*)$/.exec(address);
                return [number ? Number(number) : this.maxRows, [...letters].reduce((column, letter) => column * 26 + letter.charCodeAt(0) - 64, 0)];
            });
            return this.getRange(...first, last[0] - first[0] + 1, last[1] - first[1] + 1);
        }
        const read = (y, x) => this.rows[row + y - 1]?.[col + x - 1] ?? '';
        const write = (y, x, value) => {
            const cells = this.rows[row + y - 1] ??= [];
            cells[col + x - 1] = value;
        };
        const range = {
            getValue: () => read(0, 0),
            setValue: value => { write(0, 0, value); return range; },
            getValues: () => Array.from({ length: height }, (_, y) => Array.from({ length: width }, (_, x) => read(y, x))),
            setValues: values => {
                assert.equal(values.length, height);
                values.forEach((cells, y) => {
                    assert.equal(cells.length, width);
                    cells.forEach((value, x) => write(y, x, value));
                });
                return range;
            },
            setFormulas: values => range.setValues(values),
            setDataValidation: rule => { this.validations.set(`${row}:${col}`, rule); return range; },
            insertCheckboxes: () => {
                for (let y = 0; y < height; y++) {
                    for (let x = 0; x < width; x++) write(y, x, false);
                }
                return range;
            },
            clearContent: () => {
                for (let y = 0; y < height; y++) {
                    for (let x = 0; x < width; x++) write(y, x, '');
                }
            },
        };
        for (const method of ['setBackground', 'setFontColor', 'setFontWeight', 'setFontSize', 'setWrap', 'setNote', 'setNumberFormat']) {
            range[method] = () => range;
        }
        return range;
    }
}

class Calendar {
    events = new Map();
    creations = 0;

    getTimeZone() { return 'UTC'; }
    getEventById(id) { return this.events.get(id) ?? null; }
    getEvents(start, end) {
        return [...this.events.values()].filter(event => event.start < end && event.end > start);
    }

    createEvent(title, start, end, options) { return this.create(title, start, end, options, false); }
    createAllDayEvent(title, start, end, options) { return this.create(title, start, end, options, true); }

    create(title, start, end, { description }, allDay) {
        const id = `event-${++this.creations}`;
        const event = {
            title, start, end, description, allDay, color: '',
            getId: () => id,
            getDescription() { return this.description; },
            getTitle() { return this.title; },
            setTitle(value) { this.title = value; },
            getColor() { return this.color; },
            setColor(value) { this.color = value; },
            isAllDayEvent() { return this.allDay; },
            getStartTime() { return this.start; },
            getEndTime() { return this.end; },
            getAllDayStartDate() { assert.equal(this.allDay, true); return this.start; },
            getAllDayEndDate() { assert.equal(this.allDay, true); return this.end; },
            setTime(from, to) { Object.assign(this, { start: from, end: to, allDay: false }); },
            setAllDayDates(from, to) { Object.assign(this, { start: from, end: to, allDay: true }); },
            deleteEvent: () => this.events.delete(id),
        };
        this.events.set(id, event);
        return event;
    }
}

function fixture({ blank = false } = {}) {
    const props = new Map([['LS_BOOK', 'book'], ['LS_CALENDAR', 'leave'], ['LS_INSTANCE', 'instance']]);
    const names = ['_SETTINGS', '_SYNC_STATE', '_AUDIT_LOG', 'MASTERLIST', '_DIAGNOSTICS', 'EMP - Alex'];
    const sheets = new Map(names.map((name, i) => [name, new Sheet(name, i + 1)]));
    const [settings, state, audit, master, diagnostics, employee] = sheets.values();
    for (const sheet of [state, audit, diagnostics]) sheet.getRange('A1').setValue('Header');
    settings.getRange('B2:B5').setValues([[2024], [false], ['09:00'], ['13:00']]);
    master.getRange('C3').setValue('Newest');
    employee.getRange('AE1').setValue('RECORD ID');
    employee.getRange('B1').setValue('Alex');
    if (blank) {
        props.clear();
        sheets.clear();
        sheets.set('Sheet1', new Sheet('Sheet1', 1));
    }
    const book = {
        getId: () => 'book',
        getName: () => 'Test Workbook',
        getSheetByName: name => sheets.get(name),
        getSpreadsheetTimeZone: () => 'UTC',
        getSheets: () => [...sheets.values()],
        insertSheet(name) {
            assert.equal(sheets.has(name), false);
            const sheet = new Sheet(name, sheets.size + 1);
            sheets.set(name, sheet);
            return sheet;
        },
        setActiveSheet() {},
        toast() {},
    };
    const calendar = new Calendar();
    calendar.getId = () => 'leave';
    const calendars = new Map(blank ? [] : [['leave', calendar]]);
    const triggers = new Set();
    let currentUser = new Map();
    const propertyService = entries => ({
        getProperty: key => entries.get(key) ?? null,
        setProperty: (key, value) => entries.set(key, value),
    });
    const menu = { addItem: () => menu, addSeparator: () => menu, addToUi() {} };
    const ui = { alert: () => 'yes', createMenu: () => menu, Button: { YES: 'yes' }, ButtonSet: {} };
    let nextUuid = 0;
    let locked = false;
    const app = createContext({
        Date,
        LockService: { getScriptLock: () => ({
            waitLock() { assert.equal(locked, false); locked = true; },
            releaseLock() { assert.equal(locked, true); locked = false; },
        }) },
        PropertiesService: { getScriptProperties: () => propertyService(props), getUserProperties: () => propertyService(currentUser) },
        SpreadsheetApp: {
            openById: id => id === 'book' ? book : null,
            getActive: () => book,
            getActiveSpreadsheet: () => book,
            getUi: () => ui,
            newDataValidation() {
                const builder = {
                    requireCheckbox: () => { builder.rule = 'checkbox'; return builder; },
                    requireValueInList: values => { builder.rule = [...values]; return builder; },
                    setAllowInvalid: () => builder,
                    build: () => builder.rule,
                };
                return builder;
            },
            flush() {},
        },
        CalendarApp: {
            getCalendarById: id => calendars.get(id) ?? null,
            createCalendar(_title, options) {
                assert.equal(calendars.size, 0);
                assert.equal(options.timeZone, 'UTC');
                calendars.set(calendar.getId(), calendar);
                return calendar;
            },
        },
        ScriptApp: {
            getProjectTriggers: () => [...triggers],
            deleteTrigger: trigger => triggers.delete(trigger),
            newTrigger(handler) {
                const builder = {
                    timeBased: () => builder,
                    everyMinutes: minutes => { assert.equal(minutes, 5); return builder; },
                    create: () => triggers.add({ getHandlerFunction: () => handler }),
                };
                return builder;
            },
        },
        Session: { getScriptTimeZone: () => 'UTC' },
        Utilities: {
            getUuid: () => `00000000-0000-0000-0000-${String(++nextUuid).padStart(12, '0')}`,
            formatDate(date, zone, pattern) {
                if (pattern === 'yyyy') return new Intl.DateTimeFormat('en', { timeZone: zone, year: 'numeric' }).format(date);
                assert.equal(pattern, 'yyyy-MM-dd');
                const parts = new Intl.DateTimeFormat('en', { timeZone: zone, year: 'numeric', month: '2-digit', day: '2-digit' }).formatToParts(date);
                const values = Object.fromEntries(parts.map(({ type, value }) => [type, value]));
                return `${values.year}-${values.month}-${values.day}`;
            },
            parseDate(date, zone, pattern) {
                assert.equal(zone, 'UTC');
                return new Date(pattern === 'yyyy-MM-dd' ? `${date}T00:00:00Z` : `${date.replace(' ', 'T')}:00Z`);
            },
        },
    });
    runInContext(source, app, { filename: 'Code.gs' });
    return { app, props, book, calendar, settings, state, audit, master, diagnostics, employee, triggers,
        switchUser: () => { currentUser = new Map(); } };
}

function writeRecord(sheet, row, start, end, options = {}) {
    const { half = false, type = 'VL', reason = '', id = '', action = '' } = options;
    sheet.getRange(row, 20, 1, 13).setValues([[start, end, half, '', '', '', reason, type, '', '', '', id, action]]);
}

test('setup repairs the existing installation and the fictional sample syncs through the normal entry point', () => {
    const { app, props, book, calendar, triggers, switchUser } = fixture({ blank: true });
    app.setupLeaveSync();
    const installer = props.get('LS_INSTALLER');
    assert.ok(installer);
    assert.equal(props.get('LS_CALENDAR'), calendar.getId());
    assert.equal(book.getSheetByName('_SYNC_STATE').isSheetHidden(), true);
    assert.equal(book.getSheetByName('MASTERLIST').getRange('L4').getValue(), 'Record ID');

    const [originalTrigger] = triggers;
    assert.equal(originalTrigger.getHandlerFunction(), 'scheduledSync');
    app.setupLeaveSync();
    assert.equal(props.get('LS_INSTALLER'), installer);
    assert.equal(triggers.size, 1);
    assert.equal(triggers.has(originalTrigger), false);

    const settings = book.getSheetByName('_SETTINGS');
    settings.getRange('B2').setValue(2024);
    app.trySampleEmployee();
    assert.throws(() => app.trySampleEmployee(), /employee already exists/i);
    const sample = book.getSheetByName('EMP - Riley Example');
    assert.equal(sample.validations.get('2:22'), 'checkbox');
    assert.equal(sample.getRange('V5').getValue(), '');
    assert.equal(sample.getLastRow(), 7);
    assert.equal(calendar.events.size, 0);

    assert.equal(app.scheduledSync().records, 3);
    assert.equal(calendar.events.size, 3);
    assert.deepEqual(sample.getRange('H2:H5').getValues(), [[3], [0.5], [0], [1]]);
    sample.getRange('AF2:AF4').setValues([['Cancelled'], ['Cancelled'], ['Cancelled']]);
    assert.equal(app.scheduledSync().records, 0);
    assert.equal(calendar.events.size, 0);

    switchUser();
    assert.throws(() => app.setupLeaveSync(), /original installer account/i);
    assert.equal(triggers.size, 1);
});

test('scheduled sync creates once, updates the same event, repairs drift, and cancels explicitly', () => {
    const { app, props, calendar, state, audit, diagnostics, employee } = fixture();
    writeRecord(employee, 2, '2024-02-28', '2024-02-29');
    assert.equal(app.scheduledSync().issues, 0);
    const id = employee.getRange('AE2').getValue();
    const eventId = employee.getRange('AD2').getValue();
    const event = calendar.getEventById(eventId);
    assert.equal(event.description, `LeaveSync:instance:${id}`);
    assert.match(event.title, /^Alex [-—] Unavailable$/);
    assert.equal(event.allDay, true);
    assert.equal(event.start.toISOString(), '2024-02-28T00:00:00.000Z');
    assert.equal(event.end.toISOString(), '2024-03-01T00:00:00.000Z');
    assert.equal(event.color, '7');
    assert.ok(props.get('LS_LAST_SYNC'));

    assert.equal(app.scheduledSync().issues, 0);
    assert.equal(audit.getLastRow(), 2);
    assert.equal(calendar.creations, 1);

    writeRecord(employee, 2, '2024-03-01', '2024-03-01', { half: true, type: 'WFH', id });
    assert.equal(app.scheduledSync().issues, 0);
    assert.equal(employee.getRange('AD2').getValue(), eventId);
    assert.equal(event.allDay, false);
    assert.equal(event.start.toISOString(), '2024-03-01T09:00:00.000Z');
    assert.equal(event.end.toISOString(), '2024-03-01T13:00:00.000Z');
    assert.match(event.title, /^Alex [-—] Remote$/);

    event.setTitle('Manually changed');
    app.checkIntegrity();
    assert.match(event.title, /^Alex [-—] Remote$/);
    assert.equal(calendar.creations, 1);

    employee.getRange(2, 20, 1, 13).clearContent();
    assert.equal(app.scheduledSync().issues, 1);
    assert.match(diagnostics.getRange('B2').getValue(), /source row missing/i);
    assert.equal(calendar.getEventById(eventId), event);

    writeRecord(employee, 2, '', '', { id, action: 'Cancelled' });
    assert.equal(app.scheduledSync().issues, 0);
    assert.equal(calendar.events.size, 0);
    assert.equal(state.getRange('F2').getValue(), 'Cancelled');
    assert.equal(employee.getRange('AC2').getValue(), 'Cancelled');
    assert.equal(diagnostics.getLastRow(), 1);
});

test('scheduled sync adopts a marked event after a create call commits and then fails', () => {
    const { app, calendar, state, employee } = fixture();
    const create = calendar.createAllDayEvent.bind(calendar);
    calendar.createAllDayEvent = (...args) => {
        create(...args);
        throw Error('Network response lost');
    };
    writeRecord(employee, 2, '2024-04-01', '2024-04-01');
    assert.equal(app.scheduledSync().issues, 1);
    assert.equal(state.getRange('F2').getValue(), 'Creating');
    assert.equal(app.scheduledSync().issues, 0);
    assert.equal(calendar.creations, 1);
    assert.equal(employee.getRange('AD2').getValue(), 'event-1');
    assert.equal(state.getRange('F2').getValue(), 'Synced');
});

test('integrity check refuses to change a calendar event whose marker does not match', () => {
    const { app, calendar, diagnostics, employee } = fixture();
    writeRecord(employee, 2, '2024-04-01', '2024-04-01');
    app.scheduledSync();
    const event = calendar.getEventById('event-1');
    event.description = 'Unrelated calendar appointment';
    event.title = 'Personal appointment';
    employee.getRange('AF2').setValue('Cancelled');
    app.checkIntegrity();
    assert.equal(event.title, 'Personal appointment');
    assert.equal(calendar.getEventById('event-1'), event);
    assert.match(diagnostics.getRange('B2').getValue(), /ownership mismatch/i);
});

test('changing the privacy setting refreshes the existing title and color without copying private notes', () => {
    const { app, calendar, employee, settings } = fixture();
    writeRecord(employee, 2, '2024-04-01', '2024-04-01', { type: 'SL', reason: 'Private medical details' });
    app.scheduledSync();
    const event = calendar.getEventById('event-1');
    assert.match(event.title, /^Alex [-—] Unavailable$/);
    assert.equal(event.color, '7');
    assert.match(event.description, /^LeaveSync:instance:[\da-f-]+$/);

    settings.getRange('B3').setValue(true);
    app.scheduledSync();
    assert.equal(event.title, '[SL] Alex');
    assert.equal(event.color, '11');
    assert.match(event.description, /^LeaveSync:instance:[\da-f-]+$/);
    assert.equal(calendar.creations, 1);
});

test('records validate calendar dates and reports sort, clip to the report year, and clear stale rows', () => {
    const { app, calendar, diagnostics, employee, master } = fixture();
    assert.equal(app.lsDay_(new Date('2024-03-01T00:30:00Z'), 'America/New_York'), '2024-02-29');
    assert.equal(app.lsDay_('2023-02-29', 'UTC'), '');
    assert.equal(app.lsPlus_('2024-02-28', 2), '2024-03-01');
    writeRecord(employee, 2, '2023-12-31', '2024-02-01', { reason: '=FORMULA()' });
    writeRecord(employee, 3, '2024-02-29', '2024-02-29', { half: true, type: 'SL' });
    writeRecord(employee, 4, '2024-02-30', '2024-03-01');
    writeRecord(employee, 5, '2024-03-01', '2024-03-02', { half: true });
    writeRecord(employee, 6, '2024-03-01', '2024-03-01', { type: 'Other' });
    const result = app.scheduledSync();
    assert.equal(result.records, 2);
    assert.equal(result.issues, 3);
    assert.equal(calendar.creations, 2);
    assert.deepEqual(employee.getRange('F2:H3').getValues(), [[31, 1, 0], [0, 0.5, 0]]);
    assert.deepEqual(master.getRange('F5:F6').getValues(), [[0.5], [33]]);
    assert.equal(master.getRange('H6').getValue(), "'=FORMULA()");
    assert.deepEqual(diagnostics.getRange('B2:B4').getValues(), [
        ['Error: Invalid dates'], ['Error: Half-day must be one date'], ['Error: Select a leave type'],
    ]);

    employee.getRange('AF3').setValue('Cancelled');
    app.scheduledSync();
    assert.equal(master.getRange('F5').getValue(), 33);
    assert.equal(master.getRange('F6').getValue(), '');
    assert.equal(employee.getRange('G3').getValue(), 0);
});
