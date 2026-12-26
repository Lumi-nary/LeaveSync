# Contributing to LeaveSync

Use a blank test spreadsheet, a dedicated test calendar and fictional records. Never post employee names, calendar or project IDs, reasons, logs, screenshots of real workbooks or credentials. Describe bugs using fictional dates and the expected and actual result. Report sensitive issues privately to the maintainer.

## Local checks

With Node.js 22 or later, run `node --test` in the repository root. No package installation is needed. These tests use local substitutes for Google services. After changes to Code.gs, run `node tools/build-guide.cjs` to refresh START-HERE.html. Review the diff and run the tests again.

## Live smoke test before tagging a release

1. Follow the README on a fresh spreadsheet. Confirm the time zone, one dedicated calendar and one scheduled trigger. Run setup twice and check again. Confirm a nonempty, unconfigured workbook is rejected.
2. Add the sample and sync twice. Expect three events, three master rows, and March totals of 3 VL, 0.5 SL and 1 WFH. Check the half-day in local time. Verify event titles and descriptions omit the reason and remarks.
3. Move a sample date and sync. The same event should move without creating a second event. Test a cross-month range and a single-day LWOP. Check that a multi-day half-day is rejected.
4. Edit a sample event title directly in Calendar. Run the integrity check and verify the original title returns. Do not change the description marker.
5. Set each sample action to Cancelled. Sync and verify that the events disappear, balances reset and the master list is clear. Pause sync and verify zero triggers for the installer. Follow the README removal steps.

Record your environment, time zone and any failures without sharing account details.
