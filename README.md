# Bulk Mail Inbox

Bulk mail reception made really easy.

Bulk Mail Inbox replaces clicking through your mailbox one mail at a time. It lists everything in your inbox, items and gold, in one window next to the mail frame. Take all of it, only the gold, only what you search for, or only the things you pick.

It works on Retail and the Classic flavors, and pairs with [Bulk Mail](https://github.com/Addons-By-Neotron/BulkMail) for sending.

## Key features

* **Everything in one list.** All items and gold in your mailbox, however many mails they came in.
* **Take single items.** Pull one item out of a mail and leave the rest of it in the mailbox.
* **Take All, Take Gold, Take Selected.** Tick the rows you want, or take the lot. With a search active, Take All and Take Gold only take what matches.
* **Take Expired.** One button collects everything from expired and cancelled auctions.
* **Take a specific amount.** Need 40 of something spread over many mails? Enter the amount and whole stacks are taken to get as close as possible (at least, at most or nearest).
* **Search and filter.** Search by item name, mail subject or sender, and filter by kind: gear, consumables, trade goods, gold.
* **Cash on delivery handled safely.** COD mail is never paid for by Take All. Take it yourself and you are asked to confirm the price first.
* **Return and delete** mail straight from the list.
* **Keeps bag space free.** Set how many bag slots to keep open; taking stops there, while items that fit on a stack you already carry are still taken.
* **Reliable with a full mailbox.** Each take waits for the mail server before the next one, so large mailboxes open without "internal mail database error" spam. Items the server refuses are skipped instead of stalling the run.
* **Item comparison.** Hold Shift over an item to compare it with what you have equipped.

## Two windows

**Modern** (default for new installs): a scrolling, resizable window that groups and combines items.

* Group by item, mail or sender, or show a flat list. Sort by name, quantity, expiry or sender.
* Identical items from many mails are combined into one row; expand it to see each stack.
* Take, Return and Delete buttons on every row, and Take... for a specific amount.
* Rows disappear as items are taken, so you can watch the progress.

**Classic** (stays the default if you used the addon before): the original list with pages.

* Click a column header to sort by it, click again to reverse.
* Click a row to select it, Alt-click to select all of the same item.

Switch between them with the Modern / Classic button in the window, or in the options.

## Click shortcuts

These work on rows in both windows and can be turned off one by one in the options.

| Click | Action |
|---|---|
| Shift-click | Take the item |
| Ctrl-click | Return the mail to its sender |
| Alt-click | Delete the mail (returned mail only) |

## Options

Open with `/bmi` or `/bulkmailinbox`.

* Window style (Modern or Classic), scale, font and font size.
* Window height: fixed page size, or match the mail frame.
* Free position: drag the window anywhere instead of docking it to the mail frame.
* Number of bag slots to keep free.
* Take amount mode: at least, at most or nearest.

## Credits

Originally written by hyperactiveChipmunk. Maintained by NeoTron.
