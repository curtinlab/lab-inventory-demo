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

## Links to an item or shelf

- `?item=C-016` opens the site with that item's shelf glowing on the photo, the list narrowed to that shelf, and a banner saying where the item is, how much there is, and its hazards. Claude uses these links when someone asks where something is. They also work as QR codes on shelves.
- `?shelf=2` shows just that shelf.

Opening an item's details also puts its link in the address bar, so you can copy and share it.

## On a phone

Open the site in Safari, then tap Share → **Add to Home Screen**. On Android, use Chrome's menu → **Add to Home screen**. It opens full-screen with its own icon.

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

### Requesting a reorder from the site

Each item's detail panel has a **Request reorder** button. It opens a new GitHub issue that's already filled in, with a title like `Reorder: C-001 Tween 80…`. You can add a quantity and a note, then click **Create**.

The Action in `.github/workflows/order-requests.yml` then:
- adds a Needed row to the Orders sheet and pushes it
- renames the issue to `[O-###] …` and labels it
- rewrites its text to @mention the orderer, so they get one email with the same details as any other order. It isn't assigned, because that would send a second email.

From there, it works like any other order.

**Who can use it:** you need to be signed in to GitHub as a member of the organization or a collaborator on the repo. Requests from anyone else get a reply and are closed. A request for an item that already has an open order is closed with a link to that order. For people without GitHub, the panel also has an **email a request** link.

### Requesting something new

For things the lab doesn't stock yet, the list has **+ New chemical** and **+ New supply** buttons. Each opens a GitHub form, from `.github/ISSUE_TEMPLATE/`, that asks for:
- the name
- a link to the product, or a close example (required)
- vendor, catalog #, CAS # for chemicals, and size and quantity
- what it's for

The same Action adds it to the Orders sheet with no Item ID. Its Notes start with "New chemical." or "New supply.", and the **Link** column holds the product page. The orderer gets the usual email, and **N open requests** on the site lists them.

When it arrives, scan it in with Claude. Claude creates the inventory item and marks the request Received.

The Action also handles two cases:
- **A duplicate of an open request** is closed with a link to the earlier request.
- **A catalog # that's already in the inventory** is closed with a link to that item, to use its Request reorder button.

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
- **`ORDER_EMAIL`** is where the "email a request" link sends its email.
- **`GITHUB_REPO`** is the repo where **Request reorder** opens its issue.
- **`SHELVES`** gives each shelf's outline on the photo as four corners (top-left, top-right, bottom-right, bottom-left), measured in pixels of `cabinet.jpg`. If you change the photo, update `PHOTO_SIZE` and retrace the corners.
