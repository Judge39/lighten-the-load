# Moving Inventory

A phone-friendly app for recording everything you own, room by room: what it is, what it's worth, and whether to keep, sell, donate or bin it. Data goes into a Google Sheet you own; photos go into a Drive folder.

It runs as a Google Apps Script web app bound to the Sheet, so there's no server to host and only your Google account can open it.

## Set up (about 5 minutes)

1. Create a blank Google Sheet (go to `sheets.new`) and name it, e.g. "Moving inventory".
2. In the Sheet: **Extensions > Apps Script**.
3. Replace the contents of `Code.gs` with this repo's `Code.gs`.
4. Click **+ > HTML**, name it `Index` (exactly), and paste in this repo's `Index.html`.
5. Save. In the function dropdown pick `setup` and click **Run**. Approve the permissions (Sheets + Drive). This creates the `Items` tab and the "Moving Inventory Photos" Drive folder.
6. **Deploy > New deployment**, type **Web app**, Execute as **Me**, Who has access **Only myself**. Deploy and copy the web app URL.
7. Open that URL on your phone and add it to your home screen (Safari: Share > Add to Home Screen; Chrome: menu > Add to Home screen).

After changing code later: **Deploy > Manage deployments > edit (pencil) > Version: New version > Deploy**. The URL stays the same.

## Using it

- **Add tab:** tap a room once (it stays selected), type the item name, tap Keep/Sell/Donate/Bin, enter a value, hit **Save & add next** (or Enter). The form clears and keeps the room, so you can rattle through a room fast.
- **Price check** links open eBay sold listings and Facebook Marketplace for the item name, to help estimate value.
- **Photo** uses the phone camera; images are shrunk before upload and saved to Drive.
- **More details:** owner (Mine / Shared / Partner), category, status (To do, Packed, Listed, Sold, Donated, Binned, Gone to partner) and notes.
- **List tab:** search and filter by room, decision or owner; tap an item to edit or delete it.
- **Totals tab:** totals by decision, room, owner and status, including how much is earmarked to sell versus sold.

Saves are queued on the phone and synced in the background, so a patchy connection in the shed won't lose entries. A yellow line under the tabs shows anything not yet in the sheet.

## Sheet columns

`ID, Item, Room, Category, Qty, Value each, Total value, Decision, Owner, Status, Notes, Photo, Created, Updated`

You can edit the sheet directly; the app reads it on load. Keep the header row and column order as is.

To change the default rooms or categories, edit `DEFAULT_ROOMS` in `Code.gs` and `CATEGORIES` / `STATUSES` at the top of the script in `Index.html`.
