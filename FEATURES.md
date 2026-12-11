
## Schedule alerts (requested 2026-12-03)
- [x] PortalPull writes `schedule_alerts.json` next to its daily workbook in the shared DEA App folder (open calcs with EST date, new/moved tracking, 7-day memory) - `Project - PortalPull\src\portalpull\alerts.py`
- [x] DEA window "Schedule Alerts..." (`client/schedule_alerts_dialog.py`): handler = name(s) in the portal EPM column; their EPM found via DEA_Config Employees > Team
- [x] Alerts: calc past EST not submitted, EST due within 7 days, new or moved EST date
- [x] Both teams on every job (no struc/misc split)
- [x] Opens once a day at startup if you have alerts; button on main window
- [ ] Verify live after the next PortalPull daily run writes the JSON

## Schedule Alerts follow-ups (2026-12-07)
- [x] gate / stair / railing / rail / handrail / ladder in area, description or calc => misc scope (keywords override a 01 sequence; 01M is misc anyway) - client/schedule_alerts_dialog.py item_kind
- [x] cells no longer cut off: line breaks collapsed to one line, columns auto-fit to content (max 520px)
- [ ] Rebuild + verify in the window (not built yet)
- [x] 2.6.72: area decides scope (Main Steel / Main Structure / Structural Steel = struc, Miscellaneous = misc), 01M always misc, digits struc even when the job has no split
- [x] 2.6.72: click any column heading to sort (click again to reverse; days and % numeric)
- [x] 2.6.73: plain digit sequence is struc only on jobs that also have 01M; elevator steel / bridge / high roof framing etc. stay Both unless you name a rule
- [x] 2.6.74: Overdue only for calcs with no % Complete; no-calc ABM / embeds / anchor bolts / lintels / paint coded model never alerted; duplicate portal rows collapsed (also in PortalPull alerts.py, not redeployed); 'N/A' no longer becomes handlers N and A
- [x] unmatched scope (portal handler scope does not cover struc/misc item) also alerts Mikael Oliver Umali, labelled 'No <kind> handler in portal' (ESCALATE_TO) - not built yet
- [x] 2.6.76: calc text 'NO CALC' / 'No Calcs' / 'No special connections' treated as no calc (hidden); overdue lists every calc again; new Remarks column: 100% = enter Actual Date of Submittal, under 100% = send calcs to detailing and US
- [ ] Installed copy must be updated with dist\install.bat - build.bat only updates dist\ (2.6.74/2.6.75 never ran on the user's PC)

## UI follow-ups (2026-12-09)
- [x] Schedule Alerts: horizontal scrollbar (columns no longer squeezed) - client/schedule_alerts_dialog.py
- [x] Schedule Alerts: rows sharing a sequence on the same job (e.g. 4M and 4M & 5M) inherit est / calc / % complete from the filled-out row - share_repeated_sequences
- [x] Left collapsible sidebar (Discord-style, drawn icons) holding Schedule Alerts + Outlook Settings - client/sidebar.py
- [x] Cutoff Summary stays a button (under Clear Holiday/Leave mark in Log Today tab), opens the pop-up
- [x] History calendar: Sat/Sun columns narrower - client/calendar_widget.py
- [ ] Rebuild + verify in the real window (not built yet)
- [x] Repeated sequence rows: an empty (no-calc) row is hidden when the same job + Seq has a calc filled out, in the JSON or in the latest PortalPull_*.xlsx Calc Submittals sheet (read-only, cached locally) - client/schedule_alerts_dialog.py filled_sequences / drop_repeated_empty_areas. PortalPull untouched.
- [x] Jobs with 0 Eng Bid Est M and 0 Eng CD M (Budgets sheet of the latest PortalPull xlsx) never alert misc work or misc-scope handlers, e.g. 262720-ALA - client/schedule_alerts_dialog.py workbook_facts / select_items
- [x] 2.6.77: sidebar (Schedule Alerts / Outlook Settings), Cutoff Summary button under Clear Holiday, calendar weekends narrower, alerts: scrollbar + repeated-sequence + no-misc-hours filtering
- [x] 2.6.77: calcs marked NO CALC / No Calcs in the portal are never shown, even with 'Include areas with no calc listed' ticked (e.g. SOM Seq 08/10/12)
- [x] 2.6.77: an explicit NO CALC / No special connection calc entry also covers its repeated empty sequence row (e.g. JOH Seq 02)
- [x] 2.6.77: '(no calc listed)' (blank portal Description, PortalPull) kept separate from explicit NO CALC answers (NO CALC, No Calculations, NO STRUCT CALC, N/A, NA ...): blanks show with the checkbox, explicit answers never show and cover their repeated sequence - marked_no_calc / is_listed_blank
- [x] 2.6.78: release with the NO CALC / (no calc listed) fixes (SOM 08/10/12, JOH 02)
- [x] 2.6.79: Schedule Alerts - Description column removed
- [x] 2.6.79: Schedule Alerts - sort by up to 3 columns: click a heading = sort by it alone (again = reverse); Shift+click = add as 2nd/3rd key (again = reverse that key; a 4th replaces the 3rd); headings show ▲1 ▲2 ▼3

- [x] 2.6.80: Dashboard moved from the tab strip into the left sidebar (bar-chart icon); tab is hidden until opened from the sidebar.
- [x] 2.6.81: Dashboard opens in its own window from the last sidebar item (no longer a tab); Cutoff/other sidebar order: Schedule Alerts, Outlook Settings, Dashboard.
- [x] 2.6.82: sidebar "Filler Tool" entry (stacked-pages icon) for Mikael Umali only (name contains mikael + umali); launches the installed IDS_IES_Filler_Tool.exe, else the sibling Project - Filler Generator\Run Filler Generator.bat - client/main_app.py _open_filler_tool, client/sidebar.py "filler" icon
- [x] 2.6.83: Filler Tool embedded in DEA (filler_tool\ package + filler_assets\, generated from Project - Filler Generator by migrate.py); sidebar entry opens it as a DEA window (Mikael Umali only); falls back to the standalone exe if the embedded copy fails; requirements + build.bat updated (reportlab, pypdf)

## Filler tool - 2026-12-11 (v2.6.84)
- [x] Check-text warnings grouped by file (one block per file) - filler_tool/package_workflow.py `_diagnose`
- [x] Term checks only look at `RESULT =` lines and failing rows of the Summary/Other-Verification boxes (no more legend/CJP/PJP false positives) - package_engine.py `TERM_CHECKS`
- [x] "Files to write" re-plans live when Save to folders/names change (replace vs new is correct)
- [x] Cover/Transmittal: "Fill from PortalPull" (reads newest PortalPull workbook, Budgets sheet), "Reset to detected", "Clear", date "Today" button; cover date always current month - filler_tool/portal_lookup.py, app.py

## RefQuery in DEA - 2026-12-11 (v2.6.85)
- [x] Sidebar "RefQuery" item opens the reference search inside DEA - Mikael Umali only (`client/refquery_bridge.py`, `client/main_app.py`)
- [x] RefQuery admin (Sources / Index / Vocabulary) as a "Knowledge Base (RefQuery)" tab in the Admin Dashboard, behind DEA's admin login; Mikael only (`client/admin_dashboard.py`)
- [x] Admin Dashboard split into tabs: Calendar + Knowledge Base
- [x] RefQuery code bundled in `refquery/`, refreshed from the RefQuery project on every build (`refquery/sync_from_source.py`); shares RefQuery's own config + index
- [x] Rebuilt DEA 2.6.85 with RefQuery bundled (libraries installed in .venv; modules confirmed inside the exe)
- [x] Click-tested by Mikael: sidebar RefQuery + Knowledge Base tab both work (2026-12-11)
- [ ] Roll out dist\ to the shared drive

## Filler tool - v2.6.85
- [x] Home screen removed; tool opens on Find package
- [x] 4 steps: Find package > Check contents (fix/ignore) > Cover & transmittal > Outputs & build; Back bottom-left, Next/Build bottom-right
- [x] Highlight boxes: orange = PortalPull differs, blue edge = detected differs (hover shows value)
- [x] Unticked TOC is not written; TOC lines name missing entries
- [x] Saving outside the package writes filler pages to <save>\FILLER, source package untouched
- [x] (shipped with whatever build follows 2.6.81; version bumped by parallel work to 2.6.85) Admin Dashboard opens instantly; team data loads in the background ("Loading team data...") and per-employee workbook reads are shared between grid and rankings.
