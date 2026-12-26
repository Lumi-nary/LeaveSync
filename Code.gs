/** LeaveSync v0.2.0 — standalone Google Sheets leave tracker. */
const LS = Object.freeze({ version: '0.2.0', prefix: 'EMP - ', master: 'MASTERLIST', settings: '_SETTINGS', registry: '_SYNC_STATE', audit: '_AUDIT_LOG', report: '_DIAGNOSTICS', types: ['VL', 'SL', 'LWOP', 'WFH'], months: ['JAN', 'FEB', 'MAR', 'APR', 'MAY', 'JUN', 'JUL', 'AUG', 'SEP', 'OCT', 'NOV', 'DEC'], colors: { VL: '5', SL: '11', LWOP: '8', WFH: '9' }, maxAudit: 1000 });

function onOpen() {
    SpreadsheetApp.getUi().createMenu('LeaveSync').addItem('1. Set up / repair installation', 'setupLeaveSync').addItem('2. Add employee', 'addEmployee').addItem('Try a sample employee', 'trySampleEmployee').addItem('How to enter records', 'showEntryGuide').addSeparator().addItem('Sync now', 'syncNow').addItem('Check calendar integrity', 'checkIntegrity').addItem('Show calendar / setup status', 'showSetupStatus').addItem('Pause automatic sync', 'pauseSync').addToUi();
}

function lsLock_(fn) {
    const l = LockService.getScriptLock();
    l.waitLock(20000);
    try {
        return fn();
    }
    finally {
        l.releaseLock();
    }
}

function lsProps_() {
    return PropertiesService.getScriptProperties();
}

function lsBook_() {
    const id = lsProps_().getProperty('LS_BOOK');
    if (!id)
        throw Error('Run setupLeaveSync first.');
    return SpreadsheetApp.openById(id);
}

function lsText_(v) {
    return String(v ?? '').trim();
}

function lsSafe_(v) {
    return typeof v === 'string' && /^[=+@-]/.test(v) ? "'" + v : v;
}

function lsHeader_(s, row, col, values) {
    s.getRange(row, col, 1, values.length).setValues([values]).setBackground('#17465b').setFontColor('#ffffff').setFontWeight('bold').setWrap(true);
}

function lsSheet_(ss, name, headers) {
    let s = ss.getSheetByName(name);
    if (!s || !s.getLastRow()) {
        s = s || ss.insertSheet(name);
        lsHeader_(s, 1, 1, headers);
        s.setFrozenRows(1);
    }
    else if (headers.some((v, i) => s.getRange(1, i + 1).getValue() !== v))
        throw Error('Unexpected sheet layout: ' + name);
    return s;
}

function lsInstallTrigger_() {
    ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'scheduledSync').forEach(t => ScriptApp.deleteTrigger(t));
    ScriptApp.newTrigger('scheduledSync').timeBased().everyMinutes(5).create();
}

function setupLeaveSync() {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    if (!ss)
        throw Error('Open a blank spreadsheet and use its bound Apps Script editor.');
    const ui = SpreadsheetApp.getUi();
    const p = lsProps_();
    const existing = p.getProperty('LS_BOOK');
    if (existing && existing !== ss.getId())
        throw Error('Configuration belongs to another workbook. Use a fresh bound script.');
    if (!existing && ss.getSheets().some(s => s.getLastRow() > 0 || s.getLastColumn() > 0))
        throw Error('First installation requires a blank spreadsheet.');
    if (ui.alert('Set up LeaveSync', 'Create or repair a dedicated leave calendar, tracker tabs and a five-minute sync trigger? Use an HR-controlled account.', ui.ButtonSet.YES_NO) !== ui.Button.YES)
        return;
    lsLock_(() => {
        // Only the original setup account may replace the recurring trigger.
        const owner = PropertiesService.getUserProperties();
        const token = p.getProperty('LS_INSTALLER');
        if (token && token !== owner.getProperty('LS_OWNER_KEY'))
            throw Error('Run setup from the original installer account.');
        if (!p.getProperty('LS_BOOK') && ss.getSheets().some(s => s.getLastRow() || s.getLastColumn()))
            throw Error('Start with a blank spreadsheet.');
        if (p.getProperty('LS_BOOK') && p.getProperty('LS_BOOK') !== ss.getId())
            throw Error('Use a fresh bound script.');
        if (!token) {
            const key = Utilities.getUuid();
            owner.setProperty('LS_OWNER_KEY', key);
            p.setProperty('LS_INSTALLER', key);
        }
        p.setProperty('LS_BOOK', ss.getId());
        if (!p.getProperty('LS_INSTANCE'))
            p.setProperty('LS_INSTANCE', Utilities.getUuid());
        const tz = ss.getSpreadsheetTimeZone();
        if (!p.getProperty('LS_CALENDAR')) {
            const cal = CalendarApp.createCalendar('LeaveSync • ' + ss.getName(), { timeZone: tz, description: 'Dedicated staff availability calendar; access is managed by its owner.' });
            p.setProperty('LS_CALENDAR', cal.getId());
        }
        else
            lsCalendar_();
        const settings = lsSheet_(ss, LS.settings, ['Setting', 'Value', 'Explanation']);
        if (settings.getLastRow() === 1) {
            settings.getRange('B4:B5').setNumberFormat('@');
            settings.getRange(2, 1, 4, 3).setValues([['REPORT_YEAR', Number(Utilities.formatDate(new Date(), tz, 'yyyy')), 'Year used for employee monthly totals'], ['SHOW_LEAVE_TYPES', false, 'Enable only for a restricted HR calendar; reveals leave category'], ['HALF_DAY_START', '08:00', 'Local morning half-day start (HH:mm)'], ['HALF_DAY_END', '12:00', 'Local morning half-day end (HH:mm)']]);
            settings.getRange('B3').insertCheckboxes().setValue(false);
            settings.getRange('B4:B5').setNumberFormat('@');
            settings.setColumnWidth(1, 180);
            settings.setColumnWidth(2, 130);
            settings.setColumnWidth(3, 520);
        }
        let m = ss.getSheetByName(LS.master);
        if (m && m.getLastRow() && (m.getRange('A1').getValue() !== 'LEAVESYNC | MASTERLIST' || m.getRange('L4').getValue() !== 'Record ID'))
            throw Error('Unexpected MASTERLIST layout. Restore the generated headers before repair.');
        if (!m || !m.getLastRow()) {
            m = m || ss.insertSheet(LS.master);
            m.getRange('A1').setValue('LEAVESYNC | MASTERLIST').setFontSize(18).setFontWeight('bold');
            m.getRange('A2').setValue('Generated view. Edit employee tabs, not this sheet.');
            m.getRange('A3').setValue('Sort by:');
            m.getRange('C3').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['Oldest', 'Newest', 'Name', 'Type', 'Most days', 'Fewest days'], true).setAllowInvalid(false).build()).setValue('Oldest');
            lsHeader_(m, 4, 1, ['Name', 'Type', 'From', 'To', 'Halfday', 'Days', 'Filed On', 'Reason', 'Remarks', 'Sync Status', 'Event ID', 'Record ID']);
            m.setFrozenRows(4);
            m.getRange('C5:D').setNumberFormat('dd-mmm-yyyy');
            m.getRange('G5:G').setNumberFormat('dd-mmm-yyyy');
            m.setColumnWidth(1, 180);
            m.setColumnWidths(8, 2, 220);
            m.hideColumns(11, 2);
        }
        const state = lsSheet_(ss, LS.registry, ['Record ID', 'Event ID', 'From', 'To', 'Fingerprint', 'State', 'Sheet ID']);
        if (!state.isSheetHidden())
            state.hideSheet();
        lsSheet_(ss, LS.audit, ['Timestamp', 'Record ID', 'Action', 'Result']);
        lsSheet_(ss, LS.report, ['Record ID', 'Issue']);
        ss.setActiveSheet(m);
        lsInstallTrigger_();
    });
    onOpen();
    ui.alert('Ready!', 'Use LeaveSync → Add employee. Check workbook and calendar access before entering real names.', ui.ButtonSet.OK);
}

function lsCalendar_() {
    const cal = CalendarApp.getCalendarById(lsProps_().getProperty('LS_CALENDAR'));
    if (!cal)
        throw Error('Dedicated calendar unavailable. Ask its owner to restore access; do not substitute a calendar ID.');
    return cal;
}

function lsConfig_(ss) {
    const s = ss.getSheetByName(LS.settings);
    const [[year], [show], [start], [end]] = s.getRange('B2:B5').getValues();
    if (!Number.isInteger(Number(year)) || Number(year) < 1900 || Number(year) > 2200)
        throw Error('Invalid report year.');
    const clock = /^(?:[01]\d|2[0-3]):[0-5]\d$/;
    if (!clock.test(start) || !clock.test(end) || start >= end)
        throw Error('Set valid half-day start and end times.');
    return { year: Number(year), show: show === true, start, end, tz: ss.getSpreadsheetTimeZone() };
}

function addEmployee() {
    const ui = SpreadsheetApp.getUi();
    const r = ui.prompt('Add employee', 'Enter a display name or employee identifier (avoid duplicate names).', ui.ButtonSet.OK_CANCEL);
    if (r.getSelectedButton() !== ui.Button.OK)
        return;
    const name = lsText_(r.getResponseText());
    if (!name || name.length > 75 || /[\[\]:*?/\\]/.test(name))
        throw Error('Enter a valid, unique name (1–75 characters).');
    lsAddEmployee_(name, false);
}

function showEntryGuide() {
    SpreadsheetApp.getUi().alert('Employee records', 'On an EMP tab, enter From and To in T and U. Pick a type in AA. Check V only for a single half-day. To remove an event, choose Cancelled in AF and sync before deleting anything. Use Sync now to refresh the master list and balances.', SpreadsheetApp.getUi().ButtonSet.OK);
}

function trySampleEmployee() {
    const ui = SpreadsheetApp.getUi();
    if (ui.alert('Try LeaveSync', 'Add three fictional records for Riley Example? They will appear on the dedicated calendar at the next sync. Use a test workbook.', ui.ButtonSet.YES_NO) !== ui.Button.YES)
        return;
    lsAddEmployee_('Riley Example', true);
    ui.alert('Sample added. Choose Sync now. Expect 3 VL, 0.5 SL and 1 WFH day. Set AF2:AF4 to Cancelled and sync before removing this sample tab.');
}

function lsAddEmployee_(name, sample) {
    lsLock_(() => {
        const ss = lsBook_();
        const cfg = lsConfig_(ss);
        const title = LS.prefix + name;
        if (ss.getSheetByName(title))
            throw Error('Employee already exists.');
        const s = ss.insertSheet(title);
        if (s.getMaxColumns() < 32)
            s.insertColumnsAfter(s.getMaxColumns(), 32 - s.getMaxColumns());
        s.getRange('A1').setValue('EMPLOYEE');
        s.getRange('B1').setValue(lsSafe_(name));
        lsHeader_(s, 1, 4, ['TYPE', 'CREDITS', ...LS.months, 'BALANCE']);
        s.getRange('D2:D5').setValues(LS.types.map(x => [x]));
        s.getRange('R2:R5').setFormulas(LS.types.map((_, i) => [`=IF(E${i + 2}="","",E${i + 2}-SUM(F${i + 2}:Q${i + 2}))`]));
        s.getRange('D7').setValue('Enter annual credits in E2:E5. Totals refresh on sync. Calendar days, not working days.');
        lsHeader_(s, 1, 20, ['FROM', 'TO', 'HALFDAY', 'DAYS', 'MONTH', 'FILED ON', 'REASON(S)', 'TYPE', 'REMARKS', 'SYNC STATUS', 'EVENT ID', 'RECORD ID', 'ACTION']);
        s.getRange('T2:U').setNumberFormat('dd-mmm-yyyy');
        s.getRange('Y2:Y').setNumberFormat('dd-mmm-yyyy');
        s.getRange('V2:V').setDataValidation(SpreadsheetApp.newDataValidation().requireCheckbox().setAllowInvalid(false).build());
        s.getRange('AA2:AA').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(LS.types, true).setAllowInvalid(false).build());
        s.getRange('AF2:AF').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['Active', 'Cancelled'], true).setAllowInvalid(false).build());
        s.hideColumns(30, 2);
        s.setFrozenRows(1);
        s.setColumnWidths(20, 2, 110);
        s.setColumnWidth(26, 220);
        s.setColumnWidth(28, 220);
        s.setColumnWidth(29, 160);
        s.setHiddenGridlines(true);
        s.setColumnWidth(2, 165);
        s.setColumnWidth(32, 120);
        s.getRange('E2:E5').setBackground('#e5f5f1');
        s.getRange('T2:V').setBackground('#e5f5f1');
        s.getRange('Y2:AB').setBackground('#e5f5f1');
        s.getRange('AF2:AF').setBackground('#e5f5f1');
        s.getRange('T1').setNote('Enter both dates, then pick a type in AA. Pale green cells are editable.');
        s.getRange('AF1').setNote('Select Cancelled and sync to remove a calendar event. Deleting the row leaves its event in place.');
        if (sample) {
            const day = d => Utilities.parseDate(cfg.year + '-03-' + d, cfg.tz, 'yyyy-MM-dd');
            s.getRange('E2:E3').setValues([[12], [8]]);
            s.getRange('T2:V4').setValues([[day(10), day(12), false], [day(14), day(14), true], [day(16), day(16), false]]);
            s.getRange('AA2:AA4').setValues([['VL'], ['SL'], ['WFH']]);
        }
        ss.setActiveSheet(s);
        s.setActiveRange(s.getRange('T2'));
    });
}

function lsDay_(v, tz) {
    if (v instanceof Date && !isNaN(v.getTime()))
        return Utilities.formatDate(v, tz, 'yyyy-MM-dd');
    if (typeof v === 'string' && /^\d{4}-\d{2}-\d{2}$/.test(v) && lsValidDay_(v))
        return v;
    return '';
}

function lsValidDay_(s) {
    const d = new Date(s + 'T00:00:00Z');
    return !isNaN(d.getTime()) && d.toISOString().slice(0, 10) === s;
}

function lsPlus_(s, n) {
    const d = new Date(s + 'T00:00:00Z');
    d.setUTCDate(d.getUTCDate() + n);
    return d.toISOString().slice(0, 10);
}

function lsDays_(a, b, half) {
    return (Date.parse(b) - Date.parse(a)) / 86400000 + 1 - (half ? 0.5 : 0);
}

function lsMonthly_(a, b, half, year) {
    const out = Array(12).fill(0);
    for (let m = 0; m < 12; m++) {
        const start = `${year}-${String(m + 1).padStart(2, '0')}-01`;
        const end = m === 11 ? `${year + 1}-01-01` : `${year}-${String(m + 2).padStart(2, '0')}-01`;
        const lo = a > start ? a : start, hi = b < lsPlus_(end, -1) ? b : lsPlus_(end, -1);
        if (lo <= hi)
            out[m] = lsDays_(lo, hi, half);
    }
    return out;
}

function lsRecord_(row, tz) {
    const a = lsDay_(row[0], tz), b = lsDay_(row[1], tz), half = row[2] === true, type = lsText_(row[7]).toUpperCase(), action = lsText_(row[12]).toUpperCase();
    const empty = !row[0] && !row[1] && !type && !row[11] && !action && !row[5] && !row[6] && !row[8] && !half;
    let error = '';
    if (!empty && action !== 'CANCELLED') {
        if (row[2] !== '' && row[2] != null && typeof row[2] !== 'boolean')
            error = 'Use the half-day checkbox';
        else if (!a || !b || a > b)
            error = 'Invalid dates';
        else if (half && a !== b)
            error = 'Half-day must be one date';
        else if (!LS.types.includes(type))
            error = 'Select a leave type';
        else if (action && action !== 'ACTIVE')
            error = 'Invalid action';
    }
    return { a, b, half, type, cancel: action === 'CANCELLED', empty, error, id: lsText_(row[11]), filed: row[5], reason: row[6], remarks: row[8] };
}

function lsFingerprint_(r, name, cfg) {
    return JSON.stringify([r.a, r.b, r.half, r.type, r.cancel, name, cfg.show, cfg.start, cfg.end, cfg.tz]);
}

function lsMarker_(id) {
    return 'LeaveSync:' + lsProps_().getProperty('LS_INSTANCE') + ':' + id;
}

function lsOwned_(event, marker) {
    return event && event.getDescription() === marker;
}

function lsFind_(cal, rec, marker) {
    if (!rec)
        return null;
    const found = rec.event ? cal.getEventById(rec.event) : null;
    if (found) {
        if (!lsOwned_(found, marker))
            throw Error('Event ownership mismatch; no changes made');
        return found;
    }
    if (!rec.a || !rec.b)
        return null;
    const start = new Date(rec.a + 'T00:00:00Z'), end = new Date(lsPlus_(rec.b, 2) + 'T00:00:00Z');
    start.setUTCDate(start.getUTCDate() - 1);
    const matches = cal.getEvents(start, end).filter(e => lsOwned_(e, marker));
    if (matches.length > 1)
        throw Error('Duplicate calendar markers; review manually');
    return matches[0] || null;
}

function lsWriteState_(s, map, id, data) {
    let row = map.get(id)?.row;
    if (!row)
        row = s.getLastRow() + 1;
    if (row > s.getMaxRows())
        s.insertRowsAfter(s.getMaxRows(), 100);
    s.getRange(row, 1, 1, 7).setValues([[id, data.event || '', data.a || '', data.b || '', data.fp || '', data.state || '', data.sheetId || '']]);
    SpreadsheetApp.flush();
    map.set(id, { ...data, row });
}

function lsAudit_(s, rows) {
    if (!rows.length)
        return;
    const start = s.getLastRow() + 1;
    if (start + rows.length - 1 > s.getMaxRows())
        s.insertRowsAfter(s.getMaxRows(), start + rows.length - 1 - s.getMaxRows());
    s.getRange(start, 1, rows.length, 4).setValues(rows);
    const excess = s.getLastRow() - 1 - LS.maxAudit;
    if (excess > 0)
        s.deleteRows(2, excess);
}

function lsSyncEvent_(cal, s, map, r, name, cfg, sheetId, force) {
    const old = map.get(r.id), marker = lsMarker_(r.id), fp = lsFingerprint_(r, name, cfg);
    if (old && String(old.sheetId) !== String(sheetId))
        throw Error('Record ID belongs to a different employee tab');
    if (old && !force && old.fp === fp && ['Synced', 'Cancelled'].includes(old.state))
        return { status: old.state, event: old.event || '', changed: false };
    let event = lsFind_(cal, old, marker);
    if (r.cancel) {
        if (event)
            event.deleteEvent();
        lsWriteState_(s, map, r.id, { event: '', a: old?.a, b: old?.b, fp, state: 'Cancelled', sheetId });
        return { status: 'Cancelled', event: '', changed: true };
    }
    const title = cfg.show ? '[' + r.type + '] ' + name : name + ' — ' + (r.type === 'WFH' ? 'Remote' : 'Unavailable');
    const scriptTZ = Session.getScriptTimeZone();
    const start = r.half ? Utilities.parseDate(r.a + ' ' + cfg.start, cfg.tz, 'yyyy-MM-dd HH:mm') : Utilities.parseDate(r.a, scriptTZ, 'yyyy-MM-dd');
    const end = r.half ? Utilities.parseDate(r.a + ' ' + cfg.end, cfg.tz, 'yyyy-MM-dd HH:mm') : Utilities.parseDate(lsPlus_(r.b, 1), scriptTZ, 'yyyy-MM-dd');
    if (!event) {
        lsWriteState_(s, map, r.id, { event: '', a: r.a, b: r.b, fp: '', state: 'Creating', sheetId });
        event = r.half ? cal.createEvent(title, start, end, { description: marker }) : cal.createAllDayEvent(title, start, end, { description: marker });
        lsWriteState_(s, map, r.id, { event: event.getId(), a: r.a, b: r.b, fp: '', state: 'Updating', sheetId });
    }
    else {
        if (r.half) {
            if (event.isAllDayEvent() || event.getStartTime().getTime() !== start.getTime() || event.getEndTime().getTime() !== end.getTime())
                event.setTime(start, end);
        }
        else if (!event.isAllDayEvent() || lsDay_(event.getAllDayStartDate(), scriptTZ) !== r.a || lsDay_(event.getAllDayEndDate(), scriptTZ) !== lsPlus_(r.b, 1))
            event.setAllDayDates(start, end);
        if (event.getTitle() !== title)
            event.setTitle(title);
    }
    const color = cfg.show ? LS.colors[r.type] : '7';
    if (event.getColor() !== color)
        event.setColor(color);
    const id = event.getId();
    lsWriteState_(s, map, r.id, { event: id, a: r.a, b: r.b, fp, state: 'Synced', sheetId });
    return { status: 'Synced', event: id, changed: true };
}

function lsReplace_(sheet, row, col, width, rows) {
    const previous = Math.max(0, sheet.getLastRow() - row + 1);
    if (rows.length) {
        const last = row + rows.length - 1;
        if (last > sheet.getMaxRows())
            sheet.insertRowsAfter(sheet.getMaxRows(), last - sheet.getMaxRows());
        sheet.getRange(row, col, rows.length, width).setValues(rows.map(r => r.map(lsSafe_)));
    }
    if (previous > rows.length)
        sheet.getRange(row + rows.length, col, previous - rows.length, width).clearContent();
}

function lsSameInput_(a, b) {
    return [0, 1, 2, 5, 6, 7, 8, 11, 12].every(i => a[i] === b[i] || (a[i] instanceof Date && b[i] instanceof Date && a[i].getTime() === b[i].getTime()));
}

function lsRun_(force) {
    return lsLock_(() => {
        const deadline = Date.now() + 210000;
        const ss = lsBook_(), cfg = lsConfig_(ss), cal = lsCalendar_();
        if (cal.getTimeZone() !== cfg.tz)
            throw Error('Calendar and spreadsheet time zones differ; align them before syncing.');
        const state = ss.getSheetByName(LS.registry), audit = ss.getSheetByName(LS.audit), master = ss.getSheetByName(LS.master), report = ss.getSheetByName(LS.report);
        const map = new Map(), count = state.getLastRow() - 1;
        if (count > 0)
            state.getRange(2, 1, count, 7).getValues().forEach((v, i) => {
                if (v[0])
                    map.set(String(v[0]), { row: i + 2, event: lsText_(v[1]), a: lsDay_(v[2], cfg.tz), b: lsDay_(v[3], cfg.tz), fp: lsText_(v[4]), state: lsText_(v[5]), sheetId: v[6] });
            });
        const sources = [], counts = new Map(), issues = [], logs = [], masterRows = [], seen = new Set();
        for (const s of ss.getSheets().filter(x => x.getName().startsWith(LS.prefix))) {
            if (s.getRange('AE1').getValue() !== 'RECORD ID') {
                issues.push([s.getName(), 'Unexpected employee layout. Restore the headers.']);
                continue;
            }
            const name = lsText_(s.getRange('B1').getValue());
            if (!name) {
                issues.push([s.getName(), 'Missing employee display name in B1.']);
                continue;
            }
            const n = Math.max(0, s.getLastRow() - 1);
            const rows = n ? s.getRange(2, 20, n, 13).getValues() : [];
            const records = [];
            rows.forEach((raw, i) => {
                const r = lsRecord_(raw, cfg.tz);
                if (r.empty)
                    return;
                if (r.id && !/^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i.test(r.id))
                    r.error = 'Invalid record ID';
                if (!r.id && !r.error && !r.cancel) {
                    const current = s.getRange(i + 2, 20, 1, 13).getValues()[0];
                    if (!lsSameInput_(raw, current))
                        return;
                    r.id = Utilities.getUuid();
                    s.getRange(i + 2, 31).setValue(r.id);
                    raw[11] = r.id;
                }
                if (r.id) {
                    seen.add(r.id);
                    counts.set(r.id, (counts.get(r.id) || 0) + 1);
                }
                records.push({ raw, r, row: i + 2 });
            });
            sources.push({ s, name, records });
        }
        SpreadsheetApp.flush();
        for (const { s, name, records } of sources) {
            const totals = LS.types.map(() => Array(12).fill(0));
            for (const { raw, r, row } of records) {
                let status = '', event = '';
                if (r.id && counts.get(r.id) > 1)
                    status = 'Error: duplicate record ID';
                else if (r.error)
                    status = 'Error: ' + r.error;
                else if (!r.id && r.cancel)
                    status = 'Cancelled';
                else if (Date.now() > deadline) {
                    status = 'Pending';
                    event = map.get(r.id)?.event || '';
                }
                else
                    try {
                        // A script lock does not block people editing the spreadsheet.
                        const saved = map.get(r.id);
                        if (force || !saved || saved.fp !== lsFingerprint_(r, name, cfg) || !['Synced', 'Cancelled'].includes(saved.state)) {
                            const fresh = s.getRange(row, 20, 1, 13).getValues()[0];
                            if (!lsSameInput_(raw, fresh) || lsText_(s.getRange('B1').getValue()) !== name) {
                                issues.push([r.id, 'Row changed before sync. Retry on next run.']);
                                continue;
                            }
                        }
                        const result = lsSyncEvent_(cal, state, map, r, name, cfg, s.getSheetId(), force);
                        status = result.status;
                        event = result.event;
                        if (result.changed)
                            logs.push([new Date(), r.id, 'Calendar sync', status]);
                    }
                    catch (e) {
                        status = 'Error: ' + String(e.message).slice(0, 160);
                        event = map.get(r.id)?.event || '';
                    }
                if (status.startsWith('Error') || status === 'Pending')
                    issues.push([r.id || 'Unassigned', status]);
                const valid = !r.error && r.a && r.b && r.a <= r.b && (!r.half || r.a === r.b) && LS.types.includes(r.type) && (!r.id || counts.get(r.id) === 1);
                if (valid && !r.cancel) {
                    const monthly = lsMonthly_(r.a, r.b, r.half, cfg.year), target = totals[LS.types.indexOf(r.type)];
                    monthly.forEach((v, i) => target[i] += v);
                    masterRows.push([name, r.type, Utilities.parseDate(r.a, cfg.tz, 'yyyy-MM-dd'), Utilities.parseDate(r.b, cfg.tz, 'yyyy-MM-dd'), r.half, lsDays_(r.a, r.b, r.half), r.filed, r.reason, r.remarks, status, event, r.id]);
                }
                const days = valid ? lsDays_(r.a, r.b, r.half) : '', month = valid ? LS.months[Number(r.a.slice(5, 7)) - 1] : '';
                if (raw[3] !== days || raw[4] !== month || raw[9] !== status || raw[10] !== event) {
                    const current = s.getRange(row, 20, 1, 13).getValues()[0];
                    if (lsSameInput_(raw, current)) {
                        s.getRange(row, 23, 1, 2).setValues([[days, month]]);
                        s.getRange(row, 29, 1, 2).setValues([[lsSafe_(status), event]]);
                    }
                    else
                        issues.push([r.id || 'Unassigned', 'Row changed during sync; next run will reconcile']);
                }
            }
            s.getRange('F2:Q5').setValues(totals);
        }
        for (const [id, old] of map)
            if (!seen.has(id) && old.state !== 'Cancelled')
                issues.push([id, 'Source row missing; calendar event retained. Restore row or cancel explicitly.']);
        lsSort_(masterRows, master.getRange('C3').getValue());
        lsReplace_(master, 5, 1, 12, masterRows);
        lsReplace_(report, 2, 1, 2, issues);
        lsAudit_(audit, logs);
        lsProps_().setProperty('LS_LAST_SYNC', new Date().toISOString());
        return { records: masterRows.length, issues: issues.length };
    });
}

function scheduledSync() {
    return lsRun_(false);
}

function syncNow() {
    const x = lsRun_(false);
    SpreadsheetApp.getActive().toast(`${x.records} records; ${x.issues} issues. See _DIAGNOSTICS.`, 'LeaveSync', 8);
}

function checkIntegrity() {
    const x = lsRun_(true);
    SpreadsheetApp.getActive().toast(`${x.issues} issues; see _DIAGNOSTICS.`, 'LeaveSync', 8);
}

function showSetupStatus() {
    const p = lsProps_();
    SpreadsheetApp.getUi().alert('LeaveSync ' + LS.version, 'Calendar: ' + (p.getProperty('LS_CALENDAR') || 'Not configured') + '\nLast completed sync: ' + (p.getProperty('LS_LAST_SYNC') || 'Never') + '\nAutomatic trigger (current account): ' + ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'scheduledSync').length, SpreadsheetApp.getUi().ButtonSet.OK);
}

function pauseSync() {
    ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'scheduledSync').forEach(t => ScriptApp.deleteTrigger(t));
    SpreadsheetApp.getUi().alert('Automatic sync paused for your account. Run setup to resume.');
}

function lsSort_(rows, mode) {
    const oldest = (a, b) => a[2] - b[2] || String(a[0]).localeCompare(String(b[0]));
    const compare = { Newest: (a, b) => b[2] - a[2], Name: (a, b) => String(a[0]).localeCompare(String(b[0])), Type: (a, b) => String(a[1]).localeCompare(String(b[1])), 'Most days': (a, b) => b[5] - a[5], 'Fewest days': (a, b) => a[5] - b[5] };
    rows.sort((a, b) => (compare[mode]?.(a, b) || 0) || oldest(a, b));
    return rows;
}
