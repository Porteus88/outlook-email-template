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

## Changelog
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
