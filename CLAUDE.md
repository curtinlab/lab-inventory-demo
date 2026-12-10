# Lab 228 inventory: instructions for Claude

This repo is a lab inventory website. **All data lives in `Demo_Lab_Inventory.xlsx`.** `index.html` reads it in the browser, and GitHub Pages serves the site from `main`. Changing the inventory means editing the spreadsheet, then committing and pushing it. Don't edit `index.html`, `cabinet.jpg`, the icons or `.github/` unless someone asks for a change to the site itself.

Read the spreadsheet's **Read me** sheet before your first edit in a session.

## When someone asks a question

People also ask things like *"where's the methanol?"*, *"what's on shelf 2?"*, *"what's low?"*, *"anything expired?"*, *"what's waiting to be ordered?"* or *"do we have a 0.22 µm filter?"*.

- **Questions only read.** Run `git pull` first so you have the latest copy, then read the spreadsheet. Don't edit, commit or push unless the person asks for a change.
- **Read the data with `openpyxl`.** Search loosely: by name, synonym or abbreviation (EtOH means ethanol, NaOH means sodium hydroxide), catalog #, CAS # or Notes. If several items match, list them.
- **For each item, give:**
  - the shelf and the amount with units
  - its hazards, if any
  - the expiration date, if it has one, and whether it's expired
  - LOW, if Amount is at or below Reorder at
  - any open order (Needed or Ordered), with its order ID
- **Then add its link:** `https://curtinlab.github.io/lab-inventory-demo/?item=<ID>`. The page highlights the shelf on the cabinet photo and shows the item. Link a whole shelf with `?shelf=2`.
  - On the phone this is the way to "show" where something is. Don't try to draw or attach images.
- **For hazardous items,** list the hazard words and the **Safety info** link. If asked about storage, flag the usual conflicts: oxidizers with flammables, acids with bases, and bleach (hypochlorite) with acids or ammonia.
  - Keep safety answers to what the SDS says, and point people to it and the lab's safety officer. Don't invent handling advice.
- **If it isn't in the inventory,** say so. Offer to scan it in if they have it, or to flag it as needed.
- **Keep it short.** These are usually quick questions asked on a phone.

## When someone sends a photo

Most requests are a photo of a product taken on a phone, often with no text or very little. Do this:

1. **Read the label.** Pick out the item name, vendor, catalog #, CAS # (for chemicals) and size.
2. **Look it up in the Inventory sheet.** Match on catalog # first, then on name. Also check **Orders** for an open order on that item (Status Needed or Ordered).
3. **Ask one short question** that offers only the choices that make sense:
   - **Not in inventory:** *Scan it in as a new item?* First check **Orders** for an open new-item request, which has no Item ID, matching the name or catalog #. If there is one, this is probably that delivery. Say so, and offer *Scan it in and mark the request received*.
   - **In inventory:** *Update the count* · *Flag it as needed* · *Something else*
   - **In inventory, with an order marked Ordered:** offer *Mark it received* first. This is usually a delivery arriving.
   - **In inventory, with an order marked Needed:** also offer *Mark it ordered*.
4. **Ask for anything the photo can't tell you.** That usually means the amount and which shelf. Ask the person's initials once per session, for "Requested by".
5. **Show the row you'll write, in plain words, and wait for a yes.** Then edit the spreadsheet, commit and push, as described below.

If the label can't be read, say so and ask for a closer photo. Don't guess catalog numbers or CAS numbers.

## The actions

| Action | Inventory sheet | Orders sheet |
|---|---|---|
| **Scan in a new item** | Add a row. Use the next ID (`C-###` for chemicals, `S-###` for supplies), the amount, units, shelf and Reorder at (ask, or suggest a sensible number). Fill in **Hazards** and **Safety info** (see below). Set Last updated to today. | If it fills a new-item request: set that order's Item ID to the new ID, Status `Received` and Date received to today. Do it in the same commit. |
| **Update the count** | Set Amount and Last updated. If Amount is now at or below Reorder at, ask: *"That's now low. Flag it as needed?"* | Add a Needed row if they say yes |
| **Flag as needed** | none | Add a row: next `O-###` ID, Item ID, name, vendor, catalog #, optional Qty, Status `Needed`, Requested by, Date requested = today |
| **Request something new** (not in inventory, and they want it ordered, not scanned in) | none | Add a row with **no Item ID**. Notes start `New chemical.` or `New supply.`, then CAS #, size and purpose. Put a product link in **Link**: ask for one, or find the vendor page from the label. Status `Needed`. |
| **Mark ordered** | none | Set Status to `Ordered` and Date ordered to today |
| **Mark received** | Add what arrived to Amount and set Last updated | Set Status to `Received` and Date received to today |
| **Cancel an order** | none | Set Status to `Cancelled` |

Don't add a second open order for an item that already has one marked Needed or Ordered. That includes a new-item request with the same name or catalog #. Tell the person it's already flagged.

People can also request things from the site:
- an item's **Request reorder** button
- the **+ New chemical** and **+ New supply** forms

Each opens a GitHub issue, and an Action adds the Orders row. Those rows look just like yours.

## Hazards and safety info

Fill these in for every chemical you scan in, and for any supply that is itself hazardous, such as an aerosol can.

- **Hazards:** comma-separated words from this list only: `Flammable`, `Oxidizer`, `Explosive`, `Compressed gas`, `Corrosive`, `Toxic`, `Irritant`, `Health hazard`, `Environmental`. Use `Low / none` when nothing applies.
  - **Use the pictograms on the label in the photo** when you can see them. They match the product as sold, which is what matters.
  - Otherwise use the supplier's SDS, or PubChem's GHS section.
  - **PubChem combines many suppliers' classifications and tends to over-list.** For example, hydrochloric acid picks up "Compressed gas" from hydrogen chloride gas. Use your judgment for the actual product, and say which source you used.
- **Safety info:** a PubChem link.
  - Look up the compound ID (CID) from the CAS # with `https://pubchem.ncbi.nlm.nih.gov/rest/pug/compound/name/<CAS>/cids/TXT`.
  - Then link `https://pubchem.ncbi.nlm.nih.gov/compound/<CID>#section=Safety-and-Hazards`.
  - If there's no CAS or no match, try the plain chemical name. If that fails too, use `https://pubchem.ncbi.nlm.nih.gov/#query=<name>`.
  - Leave it blank for ordinary supplies.
- **Mention storage conflicts.** If the item is an oxidizer going onto a shelf with flammables, or the reverse, tell the person before you write the row.

## Editing the spreadsheet

- **Use Python with `openpyxl`,** and run `pip install openpyxl` first if it's missing. Load the workbook normally, *not* with `data_only=True`, then save it back to the same file. Don't use pandas to write it, because pandas drops the dropdowns and formatting.
- **Formats:**
  - Dates are text in `YYYY-MM-DD` form.
  - **"Today" means today in the lab's time zone, Pacific time.** Get it with `TZ=America/Los_Angeles date +%F`. Don't use the session's clock directly: cloud sessions run on UTC, which is already tomorrow in the evening in Oregon.
  - Amount, Reorder at and Qty are plain numbers, never text like "~40".
  - Location is exactly `Shelf 1`, `Shelf 2`, `Shelf 3` or `Shelf 4`.
- **Keep rows grouped:** put a new chemical after the last `C-` row and a new supply after the last `S-` row.
- **Never save the photo into the repo.**

## Committing and pushing

Git can't merge two versions of an xlsx file, so always work from the latest copy and push straight away.

1. Before each edit, run `git checkout main && git pull`.
2. Make **one action per commit**, with a message like `Scan in: Acetone (C-018), Shelf 2`, `Flag needed: O-003 Ethanol`, `Received: O-002 Ethanol`.
3. Run `git push origin main` straight after committing.
4. **If the push is rejected,** someone else pushed first:
   - Run `git fetch origin && git reset --hard origin/main`. This throws away only your just-made commit.
   - Redo the same edit on the fresh copy, then commit and push again.
5. **If you can't push to `main` from this session,** for example because the session is limited to its own branch, tell the person. Don't open a pull request unless they ask for one.

When the push succeeds, tell the person:
- the site will show the change in a minute or two
- for flags and order changes, Chris will get an email through GitHub
