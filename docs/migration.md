# Laptop tracker: move to FormSG and Plumber

Written 17 Dec 2026. The web version of this plan was a working draft; this file is the copy to keep up to date.

## What today’s pages do, and what the plan drops

The plan covers logging a take or a return. It drops everything a borrower sees before logging: who has the item, its kit, its problems and its history. It also opens admin actions (Mark missing, Retire) to anyone holding a sticker link, and lets an older entry overwrite a newer status.

### Borrower page (what a sticker scan opens)

| Feature | How it works today | New plan |
|---|---|---|
| Open the item from its sticker | QR opens the sticker site, which forwards to the borrower page with the serial | Partly |
| See who has it | Holder, a person or locker icon, and “Since 7 Dec, 10 days ago” | Not covered |
| Kit warning | Latest unresolved problem note, e.g. “charger missing (16 Dec)” | Not covered |
| Kit contents | Expandable list split from the Kit column | Not covered |
| Recent moves | Last 10 moves, with “From the old Confluence table” on imported ones | Not covered |
| Taking it / Returning | Take picks a person; Return picks a locker from Holders | Covered |
| Passing on (handover) | Give to another named person without a locker in between | Not covered |
| Out for repair | Borrowers can mark an item out for repair | Not covered |
| Remembers the phone’s owner | “You’re <name>. Not you?” and defaults to Returning when you already hold it | Not covered |
| Blocks no-op moves | Button disabled when the target already holds it | Not covered |
| Moved on a different day | Optional date, no future dates; same-day dates keep the real time order | Not covered |
| Problem note and “Kit complete” | A note sets the kit warning; “Kit complete” clears it | Partly |
| Logging for someone else | “Name on phone” records who pressed the button, separate from the new holder | Not covered |
| Retired and SSD items | No actions shown; the server refuses them too | Not covered |
| Locker sign and search | A sign’s QR (no serial) opens a search of all active items with their holders | Not covered |
| Unknown serial | Opens search with “There’s no item called X” | Covered |
| Only real names | Server refuses holders not on the Holders tab | Partly |
| Errors | Visible error, retry, 30 s timeout | Covered |

### Admin page and sheet

| Feature | How it works today | New plan |
|---|---|---|
| Who is an admin | Google sign-in plus the Settings tab; others get a view-only page | Partly |
| Find items | Search serial, model, holder, notes; filter by type and holder; show retired | Partly |
| Item history | Every move with source and who logged it, plus the Confluence history | Partly |
| Log any move | Any holder, including Missing, Retired, In a laptop, Out for repair, with date and note | Partly |
| Mark verified | One item, or many at once; stamps Last verified | Partly |
| Add an item | Serial, type, model, kit, notes, first holder; refuses duplicates, including case-only clashes | Not covered |
| Edit an item | Type, model, kit, notes | Covered |
| Retired handling | Logging Retired ticks Retired on Items; the row is greyed out and drops off labels | Partly |
| Kit problem highlight | Kit text with missing, lost, broken, damaged or faulty shows orange | Not covered |
| Labels for the Niimbot | Labels tab with Serial ID, Model, Link, plus a locker sign row | Covered |
| Backups | Daily .xlsx copy, last 30 kept, plus one before every Set up | Partly |
| History can’t be rewritten | Logs are append-only and protected; Status is computed from them | Not covered |
| Order by effective date | Status takes the latest move by when it happened, so a late backdated entry can’t overwrite a newer one | Not covered |

The three gaps that matter most:

- **Admin actions on a public form.** Anyone with a sticker link can submit Mark missing or Retire. Put admin actions on a second form, or have the pipe check the submitter against an admin list before acting.
- **Last write wins.** Plumber updates the status row with whatever arrives last. A move logged late, or out of order, overwrites a newer holder. Either drop the backdating option or have the pipe skip the update when the entry is older than the row’s Since.
- **Borrowers lose the picture.** A form can’t show the current holder, kit or history. Borrowers will need view access to the status Tile, or will log blind.

## How the current data is stored

The log is the source of truth and Status is computed from it. Who has an item is just the latest log row’s holder; whether that holder is a person, a locker or a state comes from the Holders tab, not from the row. Every date is a Sheets date-time in Asia/Singapore (the sheet was moved off Los Angeles time on 16 Dec 2026, with no times shifted).

### Tabs

| Tab | Columns | What it holds |
|---|---|---|
| Items | Serial ID, Type, Model, Kit, Notes, Legacy history, Retired | 158 items, one row each. Serial is stored as text. Type is Laptop, SSD or Accessory. Retired is a checkbox. Legacy history is the old Confluence text. |
| Holders | Name, Kind | Every allowed holder. Kind is Person, Locker or State. |
| Seed | Timestamp, Item, Who has it now?, When did it move?, Anything missing or damaged? | The Confluence import: one move per item, all stamped 7 Dec 2026 16:47. Owner only. |
| Admin log | Timestamp, Item, Who has it now?, When did it move?, Note, By | Moves logged on the admin page. By is the admin’s Google email. |
| Page log | Timestamp, Item, Who has it now?, When did it move?, Note, Name on phone | Moves logged from a sticker scan. The one old Google Form entry is here with Name on phone “(Google Form)”. |
| Log (hidden) | Item, Holder, Effective, Kit note, Source, By | One formula stacking Seed, Admin log and Page log. Source is Import, Admin or Page. |
| Status | Serial ID, Model, Kit, Notes, Current holder, Since, Kit note, Verified, Last verified | One row per Items row. First four copied from Items; the next three are formulas. |
| Settings | Admin emails | Who may use the admin page. |
| Labels | Serial ID, Model, Link | Rebuilt on demand for the Niimbot. |

### Status values

- **Person or locker:** any name on Holders. The row doesn’t say which; Holders.Kind does. There are six lockers today, named by level and cabinet.
- **Missing, Out for repair, Retired, In a laptop:** holder values with Kind = State. Logging Retired also ticks Items.Retired. In a laptop is for SSDs; the laptop’s serial sits in the SSD’s Notes.
- **No record:** an item with no log rows.
- Holders include people outside the team, written as an organisation plus a name in brackets.

### Computed columns

- **Effective** (Log) = the “When did it move?” date if it’s on another day, otherwise the submission time. Same-day dates keep their real order.
- **Current holder, Since** (Status) = holder and Effective of the latest Log row for that serial, matched case-sensitively.
- **Kit note** (Status) = the latest non-empty note plus its date, e.g. “charger missing (16 Dec)”. A note starting “Kit complete” clears it.
- **Verified** is a momentary checkbox: ticking it stamps Last verified and unticks itself. Only Last verified holds data.

### Mapping onto the Tiles

Export from Status’s displayed values, not from Items, so Current holder, Since and Kit note come across as values. Write every date as text in the new format before importing.

| Status Tile column | Source | Conversion |
|---|---|---|
| Serial ID | Status.Serial ID | Keep as text. Several serials are all digits (6008852738, 121500016120) and some hold spaces or several serials in one cell; a spreadsheet will turn the digit ones into numbers if you open the CSV in Excel. |
| Model, Kit, Notes | Status | As is. |
| Current holder | Status.Current holder | As is. “No record” becomes blank. |
| Since | Status.Since | yyyy-MM-dd HH:mm in SGT, e.g. 2026-12-16 22:37. |
| Kit note | Status.Kit note | Drop the trailing “ (16 Dec)”; the new pipe writes its own date. |
| Verified | none | Blank. |
| Last verified | Status.Last verified | yyyy-MM-dd. |

The status Tile has no Type or Retired column. Without Type the SSDs look like any other item; without Retired, retired items look active. Add both, plus Holder kind (Person, Locker or State) so admins can filter people from lockers.

The history Tile should take Seed, Admin log and Page log stacked, newest first: Timestamp, Serial ID, Holder, Moved on, Note, Logged by (an email for admin rows, the phone name for page rows, “Confluence import” for Seed). Use the raw Timestamp, not Effective, so the import matches what the new pipe writes. Items.Legacy history doesn’t fit either Tile cleanly; keep it as a column on the status Tile or in the archived export.

The Tiles guide lists no CSV import. Check the Tiles screen for one before planning a manual load of 158 rows.

## Where the QR codes point

No label needs reprinting. Every sticker holds `https://dd-laptop.github.io/laptop-tracker/?i=<serial>`, a forwarding page in the repo, not the Apps Script address. Change where that page forwards and every printed sticker opens the FormSG form with its serial prefilled. The locker sign holds the same address with an empty `?i=`, so it will open the form with no serial.

The FormSG version of the forwarder is already in `site/index.html`, commented out, so nothing changes until someone switches it on. To switch on cutover day:

1. In `site/index.html`, replace the three `TARGET` / `id` / `dest` lines with the commented block under them, and fill in the form address and the Serial ID field's ID.
2. Commit and push to main. The Publish sticker page workflow redeploys the page.
3. Scan a real sticker and the locker sign to check.

To switch back, revert that commit. `tests/ui/test_forwarder.py` switches the block on in a test and checks the serials come through, so the commented code is known to work.

The catch is that the redirect runs on GitHub Pages under a personal GitHub organisation. Only the serial passes through it, no names or holders, but IT may still want every hop on approved platforms. If they do, reprint with direct FormSG links (next section), and set the forwarding page to tell anyone scanning an old sticker to use the new one.

## Label and export scripts

Two scripts in `tools/` replace the sheet’s label menu and do the data export. Neither needs the Google Sheet or Apps Script once you have a backup file. Both have tests, and the export has been run against a backup of the live sheet: 158 items and 162 moves, with every holder mapped to a person or locker.

**Labels.** `tools/labels.py` takes any CSV with a Serial ID column (Model, Type and Retired are used if present), skips retired items and SSDs, and writes Serial ID, Model, Link for the Niimbot, plus the locker sign row.

```
# links via the sticker site (no reprint needed later)
python3 tools/labels.py status_tile.csv -o labels.csv

# links straight to FormSG, serial prefilled
python3 tools/labels.py status_tile.csv -o labels.csv \
    --form https://form.gov.sg/<form id> --field <Serial ID field id>
```

A direct link looks like `https://form.gov.sg/<form id>?<field id>=PF69N3H1`. Serials with spaces or semicolons are URL-encoded and come back unchanged in the form; the tests check this with the real awkward ones (`225 954 6010 952`, `Set 1; NJF381R007828P2202`).

**Export.** `tools/export_for_tiles.py` reads a backup .xlsx and writes `status_tile.csv` and `history_tile.csv` with the columns in the mapping above, dates already as `2026-12-14 09:52`. It stops if Status is behind Items, so run Refresh Status before taking the backup.

```
pip install openpyxl
python3 tools/export_for_tiles.py "Laptop tracker backup.xlsx" -o out/
```

FormSG only prefills Short answer fields, so Serial ID must be one. The FormSG guide doesn’t mention any way to lock a prefilled value, so plan for people being able to edit it. The pipe’s no-match alert is what catches a mistyped serial. [FormSG prefill guide](https://guide.form.gov.sg/user-guides/advanced-guide/pre-fill)

## Edge cases to design for

Most of these need a form field or a pipe branch. They’re cheap to add now and awkward to retrofit once people have the habit.

| Case | How today’s system handles it | What the plan needs |
|---|---|---|
| Logging for someone else | Holder and “Name on phone” are separate, so a return logged by a colleague still shows who pressed the button | An optional “Your name” field, saved to the history Tile as Logged by. Without it, Storage mode responses are anonymous. |
| Handover between people | Passing on: “Give to” another person in one step | A Handing over action that shows the Name dropdown. Taking out by the new holder also works if they’re the one logging. |
| Taking an item someone else holds | Allowed; the history shows both moves | Same: Taking out overwrites the holder. Fine as is. |
| New items | Admin page adds them and refuses duplicates, including case-only clashes | The pipe only alerts on an unknown serial. An admin adds the Tile row by hand, typed exactly: Plumber’s Equals match is case-sensitive. |
| Items with no serial | One item is stored with serial “-” (a DVD drive) | Give it a made-up tag (e.g. TAG-0001) and print that. A “-” in a URL works, but a second no-serial item would clash. |
| Several serials in one cell | Sets and phones use one cell, e.g. “Set 1; NJF381R007828P2202; Set 2; …” or a serial plus two IMEIs | Pick one serial per sticker and move the rest to Notes before import, or the prefill carries the whole string. |
| Serials with spaces or punctuation | Matched after tidying spaces | Exact match only. A trailing space in the Tile won’t match the prefill. Clean the Serial ID column before import. |
| Moved on another day | Optional date; Status orders by when it happened | Leave the date field out, or have the pipe skip the status update when the date is older than Since. |
| Kit problems | A note sets the warning; “Kit complete” clears it | Full kit = Yes should clear Kit note, or warnings never go away. |
| Out for repair, Missing | Holder values; borrowers can pick Out for repair | Add Out for repair to Action, and keep Missing admin-only. |
| SSDs inside laptops | Holder “In a laptop”, laptop serial in Notes, admin-only, no label | All 158 items are currently typed Laptop, including SSDs, routers and switches, so the admin-only rule never applied. Fix Type before import, then decide whether SSDs get stickers at all. |
| Retired items | No actions; the server refuses moves | Tiles can’t delete rows. Keep a Retired column and have the pipe refuse or alert on moves to retired items. |
| Holders outside the team | Listed on Holders like anyone else | They’re in the Name dropdown. The plan’s “Other” free-text option can’t be checked, so the pipe should alert an admin whenever it’s used. |
| Two people log the same item at once | A script lock makes them queue | Tiles has no collision protection: the last write wins. Rare at this scale, but the history Tile keeps both entries. |
| Locker sign | Opens a search of every active item | Opens the form with an empty serial. Make Serial ID required so people type it. |
| Verified in locker | Stamps Last verified only | Should stamp Last verified and leave the holder alone, and alert if the Tile says the item is with a person. |
| Text that looks like a formula | Stored as text, never run | A note starting with = becomes a formula if someone opens the CSV export in Excel. Open exports with Data, From Text, not a double click. |

## Cutover plan

Build and test the new setup while the sheet keeps running. Then switch in one sitting of about an hour, at a quiet time. Because the stickers go through the forwarding page, the switch itself is a settings change, and nobody needs to stop scanning old labels.

### Before the freeze

1. Get IT’s answer on handling this data on an internet laptop, and on the GitHub Pages hop. Nothing else is worth building until then.
2. Clean the data in the sheet: set Type properly (SSD, Accessory and so on), give the “-” item a tag, split the multi-serial cells, trim stray spaces.
3. Build the form and both pipes. Add a second owner or editor to each so they don’t depend on you.
4. Test with a fake serial (e.g. ZZTEST-1): take, return, hand over, kit problem, kit complete, unknown serial, admin action. Check the history Tile, the status Tile and the alerts after each.
5. Confirm everyone who should see the Tiles has a .gov.sg login and has been added as a Viewer.
6. Find out how to load 158 rows into a Tile. If there’s no import, plan a one-off pipe or a manual paste.

### Switch day

1. Tell the team: no scans for the next hour.
2. In the sheet: Refresh Status, then Back up now.
3. Download the newest backup and run `export_for_tiles.py`. Expect 158 items and every move since the import.
4. Load `status_tile.csv` and `history_tile.csv` into the Tiles. Spot-check 10 items against the sheet’s Status tab, including PF69N3H1 and one item in each locker.
5. Point the stickers at the form: switch on the FormSG block in `site/index.html` and push (see "Where the QR codes point").
6. Scan a real sticker and the locker sign on a phone. Submit one real move and watch it reach both Tiles.
7. Archive both Apps Script deployments (borrow and Admin page) in Manage deployments. Old bookmarks then show a Google error instead of a working page.
8. Tell the team the new flow, with the form link and the status Tile link.

### After

- Check the pipe’s alerts daily for the first week; no-match alerts point at serials that need cleaning.
- If the new setup fails, roll back: revert the `site/index.html` commit, re-deploy the archived deployment, and re-enter the moves logged in FormSG meanwhile. Keep this option open for two weeks.
- After that, remove the personal data from Google: delete the sheet, the “Laptop tracker backups” folder (30 dated .xlsx copies) and the Apps Script project, then empty the Drive trash. This is the step that actually answers the objection. Do it only once IT confirms the Tiles and FormSG hold the history you need to keep.
- In the repo, delete `apps-script/` or leave it with a note that it’s retired. The repo holds no names or holders, only code.

## Open questions

- [x] IT: may this data be handled from an internet laptop, and at what classification?
    - [x] The data may be handled from an internet laptop or phone.

- [ ] IT: is the GitHub Pages redirect acceptable, given only serials pass through it? If not, budget a full reprint.
- [ ] Records: how long must the move history be kept, and who may see it? This decides the history Tile’s retention and whether the old Google copy can go.
- [ ] Admin actions: a second form, or one form with a submitter check? Plumber connects one form to one pipe, so a second form means a second pipe.
- [ ] Borrowers: do they all have .gov.sg logins to view the status Tile? Tiles also offers a public link with an optional password, but anyone with the link sees every row, so it’s a poor fit for names.
- [ ] Tiles: is there a CSV import in the Tiles screen? The guide doesn’t list one.
- [ ] Pipe: after Check step, confirm the prefilled Serial ID and the dropdown values reach Plumber as expected, and find the submission time variable to format.
- [ ] Backdating: keep a “moved on” date or drop it?

Tiles facts used above, from the Plumber guide: Equals matching is case-sensitive; Find single row returns the oldest match unless set otherwise; there’s no delete-row action; roles are Editors and Viewers; there’s no version history (point-in-time recovery covers 35 days, for catastrophic failures only); the last write wins; and Tiles are rated up to Confidential (Cloud-Eligible) and Sensitive (High).

## Sources

- [Plumber guide: Tiles](https://guide.plumber.gov.sg/user-guides/actions/tiles.md)
- [Plumber guide: FormSG trigger](https://guide.plumber.gov.sg/user-guides/start-the-workflow/formsg.md)
- [FormSG guide: pre-fill](https://guide.form.gov.sg/user-guides/advanced-guide/pre-fill)
- [FormSG guide: collaborators](https://guide.form.gov.sg/user-guides/basic-guide/add-or-remove-collaborators)
