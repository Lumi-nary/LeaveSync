# LeaveSync

LeaveSync tracks employee leave and work-from-home days in Google Sheets and syncs availability to a dedicated Google Calendar. Each employee has a tab with leave records, monthly totals, and balances. The spreadsheet also has a sortable `MASTERLIST` for active records.

**Quick start** · Download and extract the ZIP, then open **START-HERE.html** locally in a desktop browser. Use the copy button for the complete script. If the browser blocks clipboard access, the guide selects the text for manual copying. You can also follow the steps below using Code.gs directly.

**Release candidate · v0.2.0** · Tested locally with simulated services. Try a blank test workbook first. Requires a Google account allowed to run Apps Script, create calendars and schedule triggers. No API key, command line, add-on or paid third-party service is required.

## Install

1. Sign in with the HR-controlled Google account that will own the calendar and run automatic sync. Create a new, blank Google spreadsheet, then set its time zone under **File → Settings**.
2. From the spreadsheet, open **Extensions → Apps Script**. Replace the contents of the default `Code.gs` with the contents of [Code.gs](Code.gs) and save. This binds LeaveSync to the spreadsheet. Keep the project in that spreadsheet’s Apps Script editor.
3. Reload the spreadsheet, then select **LeaveSync → 1. Set up / repair installation**. Follow the Google authorization prompts and confirm setup. If authorization interrupts setup, select the menu item again after granting access.
4. Choose **LeaveSync → Show calendar / setup status** to see the calendar ID, last completed sync, and automatic trigger count for your account. The setup account should run repairs and resume automatic sync.

Setup creates the tracker tabs, a dedicated calendar, and a trigger scheduled to run every five minutes. The script runs in Google Apps Script and needs no separate deployment.

## Try it with fictional records

Choose **LeaveSync → Try a sample employee**, then **LeaveSync → Sync now**. Look in March of the report year for Riley Example (3 VL days, 0.5 SL day and 1 WFH day). Open the fictional employee tab and compare its monthly totals with `MASTERLIST` and the events on the LeaveSync calendar.

For a manual example, create a fictional employee named **Avery Example**. In a month of your report year, enter vacation leave from the 10th through the 12th, then add a sick-leave half-day on the 14th with the same date in both date fields. After syncing, the employee tab shows **3 VL days** and **0.5 SL days** for that month. To remove sample events, set each sample row to **Cancelled** and sync before deleting the sample tab.

## Record and manage leave

1. Choose **LeaveSync → 2. Add employee** and enter a unique display name or identifier. In the new `EMP - Name` tab, enter optional annual credits in **E2:E5**. The balance subtracts the report year's total from the credit entered for that category.
2. Starting in column **T**, enter **FROM**, **TO**, and **TYPE**. The types are `VL` (vacation leave), `SL` (sick leave), `LWOP` (leave without pay), and `WFH` (work from home). For a half-day, use the same start and end date and check **HALFDAY**. **FILED ON**, **REASON(S)**, and **REMARKS** are optional. An empty **ACTION** is treated as **Active**.
3. Choose **LeaveSync → Sync now** for an immediate run or wait for automatic sync. Check **SYNC STATUS** and the calendar. To sort `MASTERLIST`, use its dropdown and sync again.
4. To correct a record, edit its input cells in place. To remove its calendar event and exclude the record from totals, set **ACTION** to **Cancelled**, sync, and verify the **Cancelled** status.

Dates are inclusive and count calendar days, including weekends and holidays. Half-days count as 0.5 and use the local time window in `_SETTINGS` (08:00–12:00 by default). Monthly totals use `REPORT_YEAR`. A date range that crosses months is split across the corresponding monthly totals. LeaveSync is a one-way spreadsheet-to-calendar sync.

## How sync works

- Pale green cells mark inputs. Use T and U for dates, V for a half-day, AA for the category and AF to cancel. Choose **LeaveSync → How to enter records** for a reminder. Avoid pasting over checkboxes or generated columns.
- Set the reporting year in **_SETTINGS → B2** and half-day times in B4 and B5. Annual credits are manual. This version does not enforce accruals, detect overlapping bookings or manage approvals. WFH has its own totals. It does not reduce SL or VL balances.
- Normal sync skips unchanged calendar records. **Check calendar integrity** can recreate events and overwrite manual calendar edits. Do not edit description markers, hidden IDs, tab names or the hidden _SYNC_STATE sheet. The _AUDIT_LOG holds up to 1,000 recent sync entries and is not a full edit history.
- Avoid simultaneous changes to the same row. A sync can take more than one run. Google account quotas and execution limits apply. This version is intended for small, trusted teams.

## Privacy and access

- The bound script uses Sheets, Calendar and trigger permissions. Anyone with spreadsheet edit rights can also change the bound code. Only trusted administrators should have edit access. Hidden tabs are not an access boundary. Keep the spreadsheet restricted to people authorized to see employee leave records. `MASTERLIST` includes reasons and remarks from the employee tabs. Check permissions in Google Sheets and Calendar before adding real data or sharing either resource.
- By default, calendar events show the display name and either **Unavailable** or **Remote**. Reasons and remarks stay in the spreadsheet. Leave **SHOW_LEAVE_TYPES** off unless every calendar viewer is authorized to see individual leave categories.
- The trigger runs under the account that installed it. Have one designated account manage setup and automatic sync.

## Troubleshoot

| Symptom | What to check |
| --- | --- |
| The LeaveSync menu is missing | Save the script, confirm it is bound to this spreadsheet, and reload the sheet. |
| A row shows **Error** or **Pending** | Check `_DIAGNOSTICS`. Correct dates or category on the employee tab, then sync again. Leave the generated columns and the hidden sync registry intact. |
| An event is missing or was manually changed | Run **Check calendar integrity**. It rechecks calendar events and reconciles them with valid tracker rows. |
| An event remains after a row or tab was deleted | Restore the original row and its record ID, then cancel it and sync. LeaveSync retains the event when its source disappears. |
| Automatic sync stopped | Check **Show calendar / setup status** using the setup account. If the trigger is missing, run **Set up / repair installation**. For execution failures, use **Executions** in Apps Script. |
| Calendar access or time zone error | Ask the calendar owner to restore access. The spreadsheet and dedicated calendar must use the same time zone. |

## Pause or remove LeaveSync

Use **LeaveSync → Pause automatic sync** under the account that installed the trigger. Manual sync remains available. To resume, use **Set up / repair installation**.

To remove LeaveSync, pause automatic sync and keep a restricted copy of any records you need to retain. If you want to clear the events while keeping the calendar, cancel the source records and run one final manual sync. Then remove the script from the bound project. If you no longer need the dedicated calendar, verify its ID under **Show calendar / setup status** before removing the script, then have the calendar owner delete that calendar separately. Deleting the spreadsheet or script does not clean up calendar events.

## Development and license

See [CONTRIBUTING.md](CONTRIBUTING.md) for automated tests and a live setup checklist. Distributed under the [MIT License](LICENSE).
