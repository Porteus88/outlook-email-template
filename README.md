# Outlook Email Template Tool

Tampermonkey userscript that adds a floating template builder to Outlook on the web
(outlook.office.com, outlook.office365.com, outlook.live.com, outlook.cloud.microsoft).

## Install
1. Install Tampermonkey in Chrome/Edge.
2. Open `outlook-email-template.user.js` (raw view on GitHub) — Tampermonkey offers to install it.
   Or: Tampermonkey Dashboard → **+** → paste the file contents → Save.
3. Reload Outlook. Existing v2.0 templates, profiles and settings carry over automatically.

## Two modes
| Mode | What you see |
|---|---|
| **Use mode** (default) | Profile picker, one dropdown per part (Content Type, Message Body, Conditional Add-on, Signature), preview, Insert buttons. |
| **Editor mode** (✎ in header or **Ctrl+Shift+M**) | Everything above, plus the full list for each part with ▲▼ / drag reorder, ☆ favourite, ⧉ duplicate, ✎ edit, × delete, **+ Add**, profile add/rename/delete, Import/Export and Backups. Header turns purple. |

**Output order always follows the list order set in Editor mode**, no matter what order parts were ticked.

## Shortcuts
- **Ctrl+Shift+E** – show/focus the panel
- **Ctrl+Shift+M** – toggle Editor mode
- While the panel has focus: **Ctrl+Enter** insert · **Esc** collapse · **Ctrl+Z** undo
- `{{variable}}` placeholders prompt for values on insert.
- In an email, type a **;shortcut** (e.g. `;late`) then **Space**, **Tab** or **Enter** to expand it.

## Automatic variables
These are filled in for you in the fill-in box (marked **AUTO**). You can still change them before inserting.

| Variable | Fills with |
|---|---|
| `{{first_name}}` | First name(s) of the people in the **To** field: "John", or "John and Jane" |
| `{{last_name}}` | Last name of the first person in **To** |
| `{{full_name}}` | "John Smith" (works with both "John Smith" and "Smith, John") |
| `{{today}}` | Today, e.g. "Monday, November 30" |
| `{{date+7}}` / `{{date-2}}` | That many calendar days from today |
| `{{schoolday+3}}` | That many weekdays from today (skips Saturday and Sunday) |

If no one is in the To field yet, the name boxes stay empty for you to type.

## Type-to-expand shortcuts
In any email, type a shortcut such as `;late` and press Space/Tab/Enter: it is replaced with that text
(the fill-in box appears first if it has `{{variables}}`). Shortcuts start with `;`, must be unique,
and only trigger at the start of a word. Press Esc in the fill-in box to cancel and keep what you typed.

**Shortcut for one part** (a body, add-on or signature) — in Editor mode, type it in the small box on
that item's row and press Enter. Clear the box to remove it. (The item's ✎ Edit window has the same field.)

**Shortcut set** (a whole template) — pick a content type, bodies, add-ons and signature as usual, then
in **Save these choices as a shortcut** (under the Insert button) type e.g. `;latechem` and click Save.
Typing `;latechem` in an email then inserts every part in list order and fills the subject, CC and BCC,
just like the Insert button (a subject you typed or a reply's "RE:" is never overwritten).
Each saved set is listed under the box:

| Button | Does |
|---|---|
| shortcut box | Rename the set's shortcut (Enter to save) |
| ↥ | Load the set's choices into the panel to check or change them |
| ⟳ | Replace the set with the panel's current choices |
| × | Delete the set (the parts themselves are kept) |

Sets follow their items when you reorder or duplicate; a deleted item is dropped from any set that used it.

**All shortcuts in one place** — Editor mode has a **⌨ Shortcuts** section listing every body, add-on,
signature and set with its shortcut box, plus a filter. **🖨 Print shortcuts** there prints a
one-page list of every shortcut in the current profile (shortcut, type, name, and what it inserts).

**Backups and exports include shortcuts.** Part shortcuts and shortcut sets are saved in backups, in the
Export file, and brought back by Restore and Import. The Export window shows how many shortcuts are included.

## Changelog
### 2.4.0
- **🖨 Print shortcuts** button in Editor mode's Shortcuts section: a sorted, printable list of every shortcut in the profile, with what each one inserts (sets list their parts).
- Export window shows how many shortcuts and sets are included; backups, export, restore and import all carry shortcuts and sets (verified).
- Blank example template now shows a part shortcut, a shortcut set and the automatic variables.

### 2.3.0
- **Shortcut sets:** save the panel's choices (content type + bodies + add-ons + signature) under one `;shortcut`; typing it in an email does a full insert including subject/CC/BCC. Load, replace, rename or delete sets from the list under the Insert button.
- **Shortcut box on every row** in Editor mode for bodies, add-ons and signatures (Enter saves, Esc reverts, empty removes).
- **⌨ Shortcuts section** in Editor mode lists every part and set with its shortcut, with a filter.
- Sets are saved per profile, included in export/import/backups and undo, and stay linked to the right items after reorder/delete; deleting an item warns which sets use it.

### 2.2.0
- **Automatic variables:** `{{first_name}}`, `{{last_name}}`, `{{full_name}}` from the To field; `{{today}}`, `{{date+N}}`, `{{date-N}}`, `{{schoolday+N}}`. Shown as AUTO in the fill-in box and editable.
- **Type-to-expand shortcuts:** give any body, add-on or signature a `;shortcut`; typing it + Space/Tab/Enter in the message body inserts the text in place.
- Shortcuts appear as tags in Editor mode and the snippet picker (which can also filter by shortcut).
- Fill-in box focuses the first empty value.
- Panel and toasts fit narrow screens (360 px) instead of running off the left edge.

### 2.1.1
- Insert now works in Outlook's message body again (its "…press Alt+F10 to exit" label was mistaken for the To field).
- With no remembered cursor, text goes at the top of the body — above the signature and the quoted thread in replies.
- No open email? The template is copied to the clipboard instead.
- `{{variables}}` in the subject line are filled in too, using the same prompt as the body.
- Subject is never overwritten if you typed one or it's a reply ("RE: …").
- CC/BCC filling handles both input and contenteditable recipient fields, fills one after the other, and says so if a field can't be found.
- Dark mode detection no longer treats a transparent page background as black; falls back to the system setting.
- Usage counts only go up when a template is actually inserted (not on Skip/Cancel).
- Changing content type keeps the signature and any parts that still apply.
- New bodies/add-ons default to the current content type.
- Import rejects files with no templates (an empty or wrong file in "Replace All" mode used to wipe everything).
- Deleting a profile saves a backup first and clears its stored data.
- Out-of-range content-type links are cleaned up on load.
- Resizing grows the panel to the right as expected.
- Sample templates use distinct variable names (`{{recipient}}`, `{{my_name}}`, `{{topic}}`).

### 2.1.0
- Editor-mode toggle; use mode shows only dropdowns (multi-select dropdowns for bodies and add-ons, with filter, ⚡ Auto and Clear).
- Inserted text, preview and dropdown summary follow list order, not click order.
- Reordering/duplicating/deleting keeps selections and content-type links attached to the right items (fixes v2.0 drag-reorder bug and broken links after deleting a content type).
- Fix: edits in non-default profiles were saved to the Default profile.
- Fix: dark mode now applies to pop-up dialogs.
- Insert remembers the cursor position in the message body even after clicking the panel.
- Subject/CC/BCC filling works with Outlook's React inputs.
- Ctrl+Enter and Esc only act when the panel has focus (Ctrl+Enter is Outlook's Send).
- Snippet picker gains a filter box; Enter submits dialogs; Esc closes them.
- Auto-update from GitHub via `@updateURL`.

### 2.0.0
Profiles, variables, drag reorder, dark mode, undo, favourites, search, shortcuts, usage tracking, snippets, backups, CC/BCC, resize, toasts.
