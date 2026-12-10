# Lab Inventory (demo)

Live site: https://curtinlab.github.io/lab-inventory-demo/

A one-page lab inventory for a single four-shelf cabinet, built from an Excel file.

- **`Demo_Lab_Inventory.xlsx`** holds the data, on the **Inventory**, **Locations**, **Orders** and **Read me** sheets.
- **`index.html`** loads the spreadsheet in the browser (using [SheetJS](https://sheetjs.com)) and shows it with a clickable shelf photo, search, filters and a reorder button.
- **`cabinet.jpg`** is the photo of the cabinet.

## Updating the inventory

Edit `Demo_Lab_Inventory.xlsx`, then commit and push. The site picks up the change on the next page load, with no build step. GitHub Pages can take a minute or two to update.

Rules for editing the spreadsheet are on its **Read me** sheet:
- IDs are `C-###` for chemicals and `S-###` for supplies.
- Dates are written as `YYYY-MM-DD`.
- An item is **low** when Amount is at or below Reorder at.

## Hazards and safety info

The Inventory sheet's **Hazards** column lists GHS hazard words, such as Flammable, Corrosive or Toxic. The **Safety info** column links to the chemical's Safety & Hazards page on PubChem, which links on to supplier SDSs.

On the site, hazards show as colored chips. The list can be filtered by hazard, and each item's detail panel has a **Safety info & SDS** button. When Claude scans in a chemical, it fills in both columns.

## Scanning items in with Claude

`CLAUDE.md` tells Claude Code how to handle a photo of a product. Send the photo from a Claude Code session that's connected to this repo, for example on your phone. Claude reads the label, finds the item, and asks what you want to do:
- scan it in
- update the count
- flag it as needed
- mark it ordered
- mark it received

It then edits the spreadsheet, commits and pushes. Product photos are never saved in the repo.

## Order notifications

The **Orders** sheet tracks each order through **Needed → Ordered → Received** (or **Cancelled**). On every push that changes the spreadsheet, the GitHub Action in `.github/workflows/order-issues.yml` keeps one GitHub issue per order up to date:

- **A new Needed order** opens an issue assigned to the orderer. It @mentions them, so GitHub emails them the full details: item, vendor, catalog #, quantity, current stock and shelf.
- **Marking it Ordered** relabels the issue and adds a comment.
- **Received or Cancelled** closes the issue.

### Replying to the order email

The orderer can update an order by replying to its email. The reply must start with one of these words:
- **`ordered`** marks the order as Ordered with today's date. Anything after the word is saved in the order's Notes, for example `ordered PO 4471, arriving Friday`.
- **`cancel`** marks the order as Cancelled and closes the issue.

GitHub posts the reply as a comment on the issue. The Action in `.github/workflows/order-replies.yml` then:
- updates the Orders sheet
- commits and pushes the change, trying again if someone else pushed at the same moment
- updates the issue

It only acts on replies from the repo owner, organization members and collaborators, because anyone can comment on a public repo's issues. Any other reply is treated as ordinary discussion.

Deliveries still go through Claude: scan the item in, so the stock count goes up and the issue closes.

The orderer is set by the repository variable `ORDER_ASSIGNEE`, currently `cdcurtin`. Change it under Settings → Secrets and variables → Actions → Variables. If it's empty, issues go to the repo owner, which only works when the owner is a person rather than an organization. GitHub sends these emails to the address on the orderer's GitHub account, under that account's notification settings.

## Running it locally

The page has to be served over HTTP, because opening the file directly blocks it from loading the spreadsheet. From this folder, run:

```bash
python3 -m http.server 8765
```

Then open http://localhost:8765.

## Settings

At the top of the `<script>` in `index.html`:
- **`ORDER_EMAIL`** is where the "Email reorder request" button sends its email.
- **`SHELVES`** gives each shelf's outline on the photo as four corners (top-left, top-right, bottom-right, bottom-left), measured in pixels of `cabinet.jpg`. If you change the photo, update `PHOTO_SIZE` and retrace the corners.
