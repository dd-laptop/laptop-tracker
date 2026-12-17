# Laptop tracker

Tracks who has each of the team's shared laptops, SSDs and accessories. The data lives in a Google Sheet; this repo holds the code around it.

```
apps-script/   The Apps Script project bound to the sheet
  Code.js        menu, setup, Status refresh, labels, backups, admin + borrower backends (Code.gs in the editor)
  Admin.html     admin page: search, log moves, verify lockers, add/edit/retire items
  Borrow.html    borrower page: what people see when they scan a sticker
site/          Sticker forwarding page, published to GitHub Pages
tests/         Server tests (Node, fake Apps Script) and page tests (Playwright, mocked backend)
.github/       Workflows: tests; publish the sticker page; push code to Apps Script (manual)
```

Every move is logged through a web page: borrowers use the sticker link, admins use the admin page. The Google Form used before is retired: Set up copied its responses into the Page log, closed it and unlinked it.

## Sheet tabs

| Tab | What it holds | Who edits |
|---|---|---|
| Status | One row per item: who has it, since when, kit note, Verified, Last verified | Built by the script; admins tick Verified |
| Items | Master list: serial, type, model, kit, notes, legacy history, retired | Owner and admins |
| Holders | People, lockers and states that can hold an item | Owner and admins |
| Page log | Moves logged from the borrower page (and the old Google Form's entries) | Written by the script |
| Admin log | Moves logged from the admin page, with the admin's email | Written by the script |
| Seed | Starting positions from the one-off Confluence import | Owner only |
| Log (hidden) | Seed, Admin log and Page log combined; Status reads from it | Formula only |
| Labels | Rows for the Niimbot printer, rebuilt by "Make labels" | Built by the script |
| Settings | Admin emails | Owner only |

## How the pieces connect

A sticker's QR code holds `https://dd-laptop.github.io/laptop-tracker/?i=<serial>`. That page forwards to `TARGET_URL` with the serial in the query parameter `SERIAL_PARAM`: today the borrower deployment of the Apps Script (`.../exec?i=<serial>`). The forwarding address is the only thing printed, so the target can move without reprinting stickers. To send every sticker to a FormSG form instead, set `TARGET_URL` to `https://form.gov.sg/<form id>` and `SERIAL_PARAM` to the Serial ID field's ID, then rerun **Publish sticker page**.

The script has two web app deployments:

| Deployment | Execute as | Who has access | Used by |
|---|---|---|---|
| Borrower page | Me | Anyone | Everyone who scans a sticker |
| Admin page | User accessing the web app | Anyone with a Google account | Admins listed on the sheet's Settings tab |

## Secrets (Settings > Secrets and variables > Actions)

| Secret | Used by | Value |
|---|---|---|
| `TARGET_URL` | Publish sticker page | Where stickers forward to: the borrower deployment's `/exec` address, or `https://form.gov.sg/<form id>`. Falls back to `BORROWER_URL` if unset |
| `BORROWER_URL` | Publish sticker page | Older name for `TARGET_URL`, still read |

Variable (same page, Variables tab): `SERIAL_PARAM`, the query parameter that carries the serial. Leave unset (`i`) for the Apps Script page; for FormSG, the Serial ID field's ID.
| `SCRIPT_ID` | Push Apps Script | Apps Script editor > Project Settings > Script ID |
| `CLASPRC_JSON` | Push Apps Script | Contents of `~/.clasprc.json` after `clasp login`. It's a Google sign-in token: treat it like a password |

The borrower address is kept out of the repo, but it isn't truly secret: the published page has to contain it to forward people, and anyone who scans a sticker sees it in their browser. What protects the data is what the script allows (borrowers can only move active items to listed people and lockers), not the address.

## One-time setup

1. **Pages:** Settings > Pages > Source: **GitHub Actions**. On a free organisation plan, Pages only works if the repo is public. Nothing in it is sensitive: the addresses and IDs are in secrets.
2. Add the `BORROWER_URL` secret, then Actions > **Publish sticker page** > Run workflow. Open `https://dd-laptop.github.io/laptop-tracker/?i=<a real serial>` to check it lands on the item.
3. In the sheet: Laptop tracker > **Set sticker address** > `https://dd-laptop.github.io/laptop-tracker/`
4. For code pushes from your computer:
   ```
   npm install -g @google/clasp
   clasp login                      # the Google account that owns the sheet
   cp .clasp.json.example .clasp.json   # then paste the Script ID into it
   clasp pull                       # fetches appsscript.json; commit it
   ```
   Also turn on the Apps Script API for that account: https://script.google.com/home/usersettings

## Scripts for moving off the sheet

```
python3 tools/export_for_tiles.py "<backup>.xlsx" -o out/     # status_tile.csv + history_tile.csv, dates as yyyy-MM-dd HH:mm SGT
python3 tools/labels.py out/status_tile.csv -o labels.csv     # Niimbot sheet, links via the sticker site
python3 tools/labels.py items.csv -o labels.csv --form https://form.gov.sg/<id> --field <field id>   # links straight to FormSG
```

## Tests

```
node --test tests/*.test.js                     # server code against a fake Apps Script
pip install pytest playwright && playwright install chromium
python -m pytest tests/ui -q                    # both pages and the sticker forwarder in a real browser
pip install openpyxl && python -m pytest tests/tools -q   # export and label scripts
```

The **Tests** workflow runs both on every push. The fake models cell values but doesn't evaluate formulas, so after a change to the Log or Status formulas, also check the live sheet.

## Making a change

1. In the sheet: File > Version history > **Name current version**.
2. Edit here, commit, and push to GitHub.
3. `clasp push`, or run the **Push Apps Script** workflow (type `push` to confirm).
4. Try it: Apps Script editor > Deploy > **Test deployments**.
5. Deploy > **Manage deployments**: edit each deployment, pick **New version**, and check its *Execute as* matches the table above before saving.
6. Tag what's live: `git tag v4.0 && git push --tags`.

If anyone edits code in the Apps Script editor directly, run `clasp pull` and commit before your next push, or their change is overwritten.

## Handing over

The repo lives in the dd-laptop organisation so it outlives any one person. A new owner also needs: owner access to the Google Sheet, the Drive folder and the Apps Script project, and new `CLASPRC_JSON`/`SCRIPT_ID` secrets if the sheet moves to their account. The borrower deployment's `/exec` address changes if the script moves; update `BORROWER_URL` and stickers keep working.
