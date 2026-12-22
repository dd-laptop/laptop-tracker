# Laptop tracker

Tracks who has each of the team's shared laptops, SSDs and accessories. The data lives in a Google Sheet; this repo holds the code around it. The repo is the source of truth for the code, not the data: never delete the sheet, it holds every record and hosts the Apps Script project.

A move to FormSG and Plumber is planned: [docs/migration.md](docs/migration.md). Until cutover day, everything below is what's live.

```
apps-script/   The Apps Script project bound to the sheet
  Code.js        menu, setup, Status refresh, labels, backups, admin + borrower backends (Code.gs in the editor)
  Admin.html     admin page: search, log moves, verify lockers, add/edit/retire items
  Borrow.html    borrower page: what people see when they scan a sticker
site/          Sticker forwarding page, published to GitHub Pages
tools/         Label scripts (Niimbot, Brother PT-D600) and the export to Plumber Tiles
docs/          The migration plan
tests/         Server tests (Node, fake Apps Script), page tests (Playwright), script tests
.github/       Workflows: tests; publish the sticker page
```

Every move is logged through a web page: borrowers use the sticker link, admins use the admin page. The Google Form used before is retired.

## What's live

| Part | Version |
|---|---|
| Apps Script code | `main` at commit `c8fa638`. It was pasted into the editor by hand; nothing syncs it automatically |
| Admin page deployment | Version 10 |
| Borrower page deployment | Version 9 |
| Sticker page | Whatever `site/` holds on `main`, redeployed on every push that changes it |

If you change the live code, update this table.

## Sheet tabs

| Tab | What it holds | Who edits |
|---|---|---|
| Status | One row per item: who has it, since when, kit note, Verified, Last verified | Built by the script; admins tick Verified |
| Items | Master list: serial, type, model, kit, notes, legacy history, retired | Owner and admins |
| Holders | People, lockers and states that can hold an item | Owner and admins |
| Page log | Moves logged from the borrower page (and the old Google Form's one entry) | Written by the script |
| Admin log | Moves logged from the admin page, with the admin's email | Written by the script |
| Seed | Starting positions from the one-off Confluence import | Owner only |
| Log (hidden) | Seed, Admin log and Page log combined; Status reads from it | Formula only |
| Labels | Rows for the Niimbot printer, rebuilt by "Make labels" | Built by the script |
| Settings | Admin emails | Owner only |

## How the pieces connect

A sticker's QR code holds `https://dd-laptop.github.io/laptop-tracker/?i=<serial>`. That page forwards to the borrower deployment of the Apps Script (`.../exec?i=<serial>`). The forwarding address is the only thing printed, so the borrower page can move without reprinting stickers: change the `BORROWER_URL` secret and rerun **Publish sticker page**. `site/index.html` also holds a commented-out FormSG version for cutover day; leave it commented until then.

The script has two web app deployments:

| Deployment | Execute as | Who has access | Used by |
|---|---|---|---|
| borrow | Me (the sheet owner) | Anyone | Everyone who scans a sticker |
| Admin page | User accessing the web app | Anyone with a Google account | Admins listed on the sheet's Settings tab |

Laptop tracker > **Show links** in the sheet gives the sticker site, admin page and sheet addresses.

## Secrets (Settings > Secrets and variables > Actions)

| Secret | Used by | Value |
|---|---|---|
| `BORROWER_URL` | Publish sticker page | The borrow deployment's `/exec` address |

The borrower address is kept out of the repo, but it isn't truly secret: the published page has to contain it to forward people, and anyone who scans a sticker sees it in their browser. What protects the data is what the script allows (borrowers can only move active items to listed people and lockers), not the address.

This repo is public. Keep names, email addresses and sheet contents out of it, including commit messages and issues.

## Runbooks

**Add a person or locker.** Holders tab: a new row with the name and Kind (Person or Locker). It shows on the borrower page the next time someone opens it.

**Someone leaves.** Move their items first (admin page, log each one to a locker), then delete their Holders row. Deleting the row only stops the name being offered; old log rows keep it.

**Add an item.** Admin page > Add item, with the serial exactly as printed on the device. Then in the sheet, Laptop tracker > **Make labels for the Niimbot** and print that item's row from the Labels tab. `tools/labels.py` does the same from a CSV.

**Retire an item.** Admin page: log it to Retired. It greys out on Status and drops off labels.

**Change who the admins are.** Settings tab (owner only), one email per row.

**Verify a locker.** Admin page: select the items, Mark verified. Or tick Verified on Status, which stamps today's date.

**Restore from a backup.** Drive folder "Laptop tracker backups" holds a daily .xlsx at 03:38, last 30 kept. Open the one you need and copy the rows back into the sheet. Page log, Admin log and Seed are protected, so this needs the owner.

**Change the code.** Copy and paste is the only route; there's no automatic sync.

1. In the sheet: File > Version history > **Name current version**.
2. Edit here, run the tests, commit and push.
3. Apps Script editor (Extensions > Apps Script from the sheet): paste the new `Code.js` into Code.gs, and `Admin.html` / `Borrow.html` into their files. Save.
4. If the change affects setup, run Laptop tracker > **Set up** from the sheet (it's safe to rerun).
5. Deploy > **Manage deployments**: edit each deployment, pick **New version**, and check its *Execute as* matches the table above before saving. The `/exec` addresses don't change.
6. Update **What's live** above, and tag the commit: `git tag live-YYYY-MM-DD && git push --tags`.

**Stickers stop forwarding.** Actions > **Publish sticker page** > Run workflow. If it fails, check the `BORROWER_URL` secret. Settings > Pages > Source must be **GitHub Actions**, and on a free organisation plan Pages only works while the repo is public.

**Something errors.** Apps Script editor > Executions lists every run with its error.

## Handing over

Everything on the Google side belongs to the previous owner's personal Google account: the sheet, the Apps Script project, both deployments, the daily backup trigger and the Drive folder. The borrower page runs as that account. If it's closed or loses access, everything stops. The account's address is deliberately not in this public repo; ask the previous owner.

Once:

- **GitHub:** make the new maintainers owners of the dd-laptop organisation (Settings > People). Remove the old `SCRIPT_ID` and `CLASPRC_JSON` secrets if they're still there; nothing uses them now, and `CLASPRC_JSON` was a sign-in token for the old owner's Google account. Remove any GitHub Apps the organisation no longer wants.
- **Google:** share the sheet with the new maintainers as Editors (this also opens the Apps Script project to them), and add their emails to the Settings tab.
- **Plumber and FormSG:** add at least two people as collaborators, so the new setup never depends on one person.

If the sheet must move to another account before cutover: transfer ownership, then the new owner runs **Set up** (it creates their own triggers and backups), makes new deployments with the settings above, updates `BORROWER_URL` and runs **Publish sticker page**, and uses Laptop tracker > **Set admin page URL**. The old owner then deletes their trigger in the Apps Script editor (Triggers). Stickers keep working throughout.

## Tests

```
node --test tests/*.test.js                     # server code against a fake Apps Script
pip install pytest playwright openpyxl && playwright install chromium
python -m pytest tests/ui tests/tools -q        # both pages and the sticker page in a real browser; the scripts
```

The **Tests** workflow runs them on every push to `main`. The fake models cell values but doesn't evaluate formulas, so after a change to the Log or Status formulas, also check the live sheet.

## Printing labels on the Brother PT-D600

Uses 24mm TZe tape (TZe-251, or TZe-S251 for stronger adhesive) and a Windows PC with Brother's PT-D600 driver.

1. In the sheet, run Laptop tracker > **Make labels for the Niimbot**. Open the Labels tab and use File > Download > CSV. For a sign per locker, download the Holders tab as well.
2. Make the images:

   ```
   pip install segno pillow
   python3 tools/pt_d600_labels.py labels.csv --lockers holders.csv -o out/pt-d600
   ```

3. Copy `out/pt-d600` to the PC, right-click `Print labels.ps1` > **Run with PowerShell**. Enter prints one test label. A serial, a range such as `#2-20`, or `all` prints more.

The script reports how much tape the set needs; a TZe cassette holds 8 m. The images and `index.csv` hold serials: keep them out of the repo. The current set is in the tracker's Drive folder.

## Scripts for the move off the sheet

```
python3 tools/export_for_tiles.py "<backup>.xlsx" -o out/     # status_tile.csv + history_tile.csv, dates as yyyy-MM-dd HH:mm SGT
python3 tools/labels.py out/status_tile.csv -o labels.csv     # Niimbot sheet, links via the sticker site
python3 tools/labels.py items.csv -o labels.csv --form https://form.gov.sg/<id> --field <field id>   # links straight to FormSG
```

The output CSVs hold names: keep them out of the repo.
