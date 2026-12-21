# Lighten the Load

A phone-friendly app for recording everything you own, room by room: what it is, what it's worth, and whether to keep, sell, donate or bin it. Data goes into a Google Sheet you own; photos go into a Drive folder.

The page is hosted on GitHub Pages. The data lives in a Google Sheet you own, and photos go into a Drive folder. A small Google Apps Script attached to the Sheet acts as the backend. Every request must carry a secret key that only you have, so the page and script URL are safe to share.

## Set up (about 10 minutes)

**Backend (Google)**

1. Create a blank Google Sheet (`sheets.new`) and name it, e.g. "Lighten the Load".
2. In the Sheet: **Extensions > Apps Script**. Replace the contents of `Code.gs` with this repo's `Code.gs` and save.
3. In the function dropdown pick `setup` and click **Run**. Approve the permissions (Sheets + Drive). Open **Execution log** and copy the line `Your app key: ...`. That key is your password: don't commit it or post it.
4. **Deploy > New deployment**, type **Web app**, Execute as **Me**, Who has access **Anyone**. Deploy and copy the URL ending in `/exec`.

"Anyone" is required so the GitHub page can reach the script. The script refuses any request without the key.

**Front end (GitHub Pages)**

5. In this repo: **Settings > Pages > Build and deployment**, Source **Deploy from a branch**, Branch **main**, folder **/ (root)**, then Save. After a minute the site is at `https://<your-username>.github.io/lighten-the-load/`.
6. Open the site on your phone. Tap the gear, paste the `/exec` URL and the key, then tap **Save & connect**. They're stored only in that browser.
   Shortcut: open `https://<your-username>.github.io/lighten-the-load/#url=<exec URL>&key=<key>` once. The app saves both and wipes them from the address bar. Only send that link to yourself.
7. Install it: in Chrome on Android tap the menu (⋮) > **Install app** (or **Add to Home screen > Install**). On iPhone use Safari: Share > Add to Home Screen. It then opens full screen like a normal app.

**Optional: photo auto-fill**

1. Get an API key: sign in at `console.anthropic.com`, go to **Settings > API keys > Create key**, and add some credit under **Billing** (it's pay as you go; each photo costs roughly 1 US cent).
2. In Apps Script: **Project Settings** (gear icon) > **Script properties** > **Add script property**. Name `ANTHROPIC_API_KEY`, value: your key. Save. The key stays in your Google account, never in this public repo or on your phone.
3. Run `setup` once more and approve the new permission (it now needs to connect to an external service), then **Deploy > Manage deployments > edit > New version > Deploy**.
4. Reopen the app; the photo button reads **Photo + auto-fill**.

If the app key (from `setup`) ever leaks, run `resetKey` in Apps Script and enter the new key in the app.

After changing `Code.gs`: **Deploy > Manage deployments > edit (pencil) > Version: New version > Deploy**. The URL stays the same. Changes to `index.html` go live when pushed to `main`.

## Using it

- **Add tab:** tap a room once (it stays selected), type the item name, tap Keep/Sell/Donate/Bin (or Undecided if you are not sure yet; new items start as Undecided), enter a value, hit **Save & add next** (or Enter). The form clears and keeps the room, so you can rattle through a room fast.
- **Price check** links open eBay sold listings and Facebook Marketplace for the item name, to help estimate value.
- **Photo** uses the phone camera; images are shrunk before upload and saved to your Drive (not public). Thumbnails show when your browser is signed in to that Google account.
- **More details:** owner (Mine / Shared / Partner), category, status (To do, Packed, Listed, Sold, Donated, Binned, Gone to partner) and notes.
- **List tab:** search and filter by room, decision or owner; tap an item to edit or delete it. Filter on Undecided to work through the ones you put off.
- **To buy tab:** a shopping list for the new place. Add what you need with an estimated cost, the room it's for and a priority (Need now / Soon / Later). Tick it off when bought and enter what you paid; tap an item to add a link or notes, or delete it.
- **List views:** *All* (with **Select** for bulk changes: tick several items, then set decision, status, room or owner in one go), *Packing* (Keep items by room with a box number and a Pack button, so it doubles as your moving checklist), *Selling* (Sell items by stage: to list, listed, sold, with asking and sold prices, Mark listed / Mark sold, and **Copy listing** for Marketplace), and *Shared split* (items marked Shared, their total, half each, and how much of it you're keeping).
- **Photo + auto-fill (optional):** with a Claude API key set up (below), taking a photo fills in the name, category, estimated resale value and a condition note. It only fills empty fields, so check and adjust before saving.
- **Totals tab:** totals by decision, room, owner and status, including how much is earmarked to sell versus sold.

Saves are queued on the phone and synced in the background, so a patchy connection in the shed won't lose entries. A yellow line under the tabs shows anything not yet in the sheet.

## Sheet columns

`ID, Item, Room, Category, Qty, Value each, Total value, Decision, Owner, Status, Notes, Photo, Created, Updated`

You can edit the sheet directly; the app reads it on load. The shopping list is on the `To buy` tab: `ID, Item, For room, Priority, Est cost, Paid, Bought, Link, Notes, Created, Updated`. Keep the header rows and column order as is.

Already set up before the To buy tab existed? Paste the new `Code.gs`, run `setup` once more (it keeps your key), then redeploy a new version.

To change the default rooms or categories, edit `DEFAULT_ROOMS` in `Code.gs` and `CATEGORIES` / `STATUSES` at the top of the script in `index.html`.
