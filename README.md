# Excel Paste

A CardMirror plugin that does one thing: put the cursor in a tagline, press one key, and the text
lands in the Excel cell you last clicked — in that spreadsheet's own formatting, with none of
CardMirror's.

macOS only. Excel stays in the background the whole time; you never switch apps.

```
cursor in a tagline  ->  Ctrl+Option+X  ->  it is in the cell, and the cursor drops one row
```

No clipboard, no keystroke injection, no window focus stealing. The text is written straight into
the cell, the way Verbatim writes into a Flow sheet.

## Where this came from

[Shreeram Modi's EBB plugin](https://github.com/shreerammodi/cardmirror-ebb-plugin) got there
first, and the idea is his: one keystroke drops the extracted blocks, tags, analytics and cites
into the active EBB sheet at the active cell. It is a genuinely better way to build an analytics
file than retyping taglines, and after using it the obvious question is why it only works with EBB.

The answer is architectural. CardMirror can talk to any local app that registers itself as a
"flow" app on its `cardmirror-bridge` handshake — drop two small files in a shared directory, serve
loopback HTTP, and a plugin can reach you through `api.flowPost(...)` without ever touching a
socket or a token. EBB does that for itself, because EBB was built knowing CardMirror exists.

Excel was not, and never will be. So this plugin ships the missing half: a small helper that
registers as a flow app *on Excel's behalf* and translates the same kind of request into an
AppleScript write. Same keystroke, same idea, pointed at a plain `.xlsx` instead.

Nothing here is a fork of the EBB plugin — it talks to a different app by a different mechanism —
but it would not have occurred to me without it.

## What actually gets sent

CardMirror's plugin API hands over the selection already parsed and already plain: taglines,
analytics, undertags and cites, in document order, whitespace collapsed, no marks. That is where
the "no formatting" comes from — there is no rich text to strip, because the API never hands any
over.

- **Cursor in a tagline, nothing highlighted** — sends that tagline.
- **A highlighted span** — sends every tagline, analytic, undertag and cite inside it, one per cell
  down the column.
- **A highlighted sentence inside card body text** — CardMirror reports nothing for that, so the
  plugin falls back to the raw highlighted text. One cell, plain.

## Formatting

Nothing from CardMirror comes across. What the text looks like in Excel is Excel's business, and the
plugin's job is to stay out of the way of it.

**A cell that already has formatting keeps it.** Writing into a bold, 16pt, yellow-filled cell
leaves it bold, 16pt and yellow — only the contents change. That is what writing a cell's *value*
gets you, and what pasting into it would not.

**An empty cell has no formatting to keep**, which is the awkward half. A brand-new cell is whatever
your Excel's blank default is, so a tagline landing in one arrives looking nothing like the column it
just joined. So before writing, the plugin copies the formatting of the cells already in that
column — font, size, wrapping, number format, alignment, fill — using Excel's own fill-formats
operation. The clipboard is not involved at any point.

It only does that once the column has established what it looks like: **the two cells before the
target have to agree with each other.** That rule is there for the commonest shape of a tracker — a
bold, filled header in row 1, and your first entry going into row 2. Copying the neighbour blindly
would dress every tagline up as a header. Two cells agreeing means there is a run to join, and a run
is safe to join; until then the cell is left at Excel's default, which is also what typing would
give you.

Filling across a row instead of down a column reads the cells to the left, on the same rule.

Both halves are adjustable — see *Formatting of an empty cell* below.

## Install

Two pieces. You need both.

### 1. The helper

Download `excel_bridge.py` from this repository and run it once:

```bash
python3 ~/Downloads/excel_bridge.py --install-agent
```

That copies itself into `~/Library/Application Support/excel-bridge/` and installs a LaunchAgent so
it starts at login. No admin password, nothing outside your home directory, no dependencies beyond
the Python that ships with macOS.

**The first send will raise a macOS dialog** asking whether the helper may control Microsoft Excel.
Click OK. macOS asks once, ever. If you dismiss it, sends fail with a permission error until you
switch it on in System Settings → Privacy & Security → Automation.

Useful flags:

| Flag | Effect |
| --- | --- |
| `--install-agent` | Install and start the background helper |
| `--uninstall-agent` | Stop and remove it |
| `--status` | Print what Excel currently has open, and where the next send would land |
| `--version` | Print the version |

Run it with no flags to keep it in the foreground, which is the easiest way to watch it work.

Logs: `~/.config/excel-bridge/logs/bridge.log`

### 2. The plugin

Make sure **Settings → Plugins → Enable plugins** is on.

CardMirror ships a short allowlist of approved plugin repositories and this one is not on it. Open
the developer console (command palette, `Cmd/Ctrl+Shift+Space`, then type `devtools`) and run:

```js
window.__plugins('community-on')
```

One time per machine. It exists so nobody can be talked into installing an arbitrary plugin by
accident.

**Settings → Plugins → Install a plugin**, paste this, press Install, restart CardMirror:

```
SahithMangu/CardMirror-2-Excel-Paste
```

Installing this way gives the plugin's row a **Check for updates** button.

<details>
<summary>Installing by hand instead</summary>

Put `cardmirror-plugin.json` and `plugin.js` in a folder named exactly `excel-paste`:

```
~/Library/Application Support/@cardmirror/desktop/plugins/excel-paste/
    cardmirror-plugin.json
    plugin.js
```

The folder name has to match the `id` in the manifest exactly, or the plugin is skipped with no
error at all. Manual installs get no update checks.

For development, **Settings → Plugins → Load plugin from file…** runs `plugin.js` for the current
session only.

</details>

### 3. The key

The plugin asks for **Ctrl+Option+X**, and CardMirror honours that unless something else already
owns it. Nothing built into CardMirror uses a Control-based shortcut, so it binds cleanly on
install. Change it in **Settings → Keybindings** — search for "Excel".

One quirk to know if you do rebind it: CardMirror's key recorder treats Control and Command as the
same modifier, so pressing Ctrl+Option+X into the recorder saves it as ⌘⌥X. Whatever you record
works — you just can't record a Control-based combination through the UI, which is why the default
ships as one.

Everything is also on the command palette (`Cmd/Ctrl+Shift+Space`):

| Command | What it does |
| --- | --- |
| **Excel: Paste Selection** | The main one. Bound to Ctrl+Option+X by default |
| **Excel: Paste Selection, Replacing The Cell** | Same, but skips the "that cell is not empty" prompt |
| **Excel: Where Am I Sending?** | Reports the workbook and cell the next send would hit |
| **Excel: Helper Setup** | Checks whether the helper is running, and how to install or remove it |

## Settings

**Settings → Plugins → Excel Paste**.

| Setting | Default | What it does |
| --- | --- | --- |
| What to send | Everything selected | Filter by kind: taglines and analytics, analytics only, undertags only, cites only |
| After writing, move the Excel cursor | Down one row | Or right one column, or stay put. This is what makes repeated presses fill a column |
| Formatting of an empty cell | Match the cells around it | Or always copy the previous cell, or leave the cell at Excel's default. See [Formatting](#formatting) |
| Ask before replacing a cell that has something in it | On | Checked against the first target cell only, the way Verbatim does it |
| Refuse to send when more than one workbook is open | Off | See below |
| Send text starting with `= + - @` as text | On | See below |
| Fall back to the raw highlighted text | On | Sends arbitrary highlighted text that isn't a tagline |
| No confirmation message on a successful send | Off | Errors are still reported |

### About multiple workbooks

The plugin does not need to know which file you mean, because Excel already does. It remembers the
cell you last clicked in the workbook you last used, whether or not Excel is the front app, so a
send lands exactly where you left off even with five files open. That is why the strict setting is
off by default — but it is there, and with it on, a second open workbook gets you a clear refusal
instead of a guess.

### About the formula guard

An analytic that starts with a dash — `- turns the case, their ev is from 2009` — is ordinary
prose, but Excel reads a leading `=`, `+`, `-` or `@` as the start of a formula and rejects the
write. With the guard on, such text is marked as text on the way in; the cell shows exactly what you
sent, with no stray apostrophe. Turn it off if you actually want to send formulas, in which case
`=1+1` arrives as a live formula.

## Your data stays on your computer

**This plugin collects nothing, and the helper makes no network connections at all** — not to me,
not to GitHub, not to anywhere. There is no analytics, no telemetry, no update check, no account.
I have no server, and I cannot see that you are using this.

You can confirm it in one line, because there is nothing to find:

```bash
grep -nE "https?://|urllib|requests|socket\.|fetch" excel_bridge.py
```

The only matches are the loopback server itself. Specifics:

- The helper binds `127.0.0.1` on a random port. Nothing outside your machine can reach it — not
  other computers on your Wi-Fi, not the tournament network.
- Every request must carry a token that is regenerated each time the helper starts. The token lives
  in a `0600` file inside a `0700` directory, and CardMirror's main process is the only thing that
  reads it. The plugin never sees it.
- The only child process the helper ever spawns is `/usr/bin/osascript`, and the only application
  its scripts name is Microsoft Excel.
- Your text goes from CardMirror to the helper to Excel, and stops there.

## When it doesn't work

| Message | What happened |
| --- | --- |
| The Excel helper is not running | The helper isn't installed or isn't up. **Excel: Helper Setup** has the command |
| macOS blocked the write | The automation permission was never granted, or was dismissed. System Settings → Privacy & Security → Automation |
| Excel is not open | Nothing to write to. The plugin will not launch Excel for you — a keystroke should not open an app |
| Excel is open but has no workbook | The start screen is showing. Open or create a file |
| Excel did not answer | A cell is open for editing (press Return or Escape in Excel), or Excel launched seconds ago and isn't listening yet. Excel ignores Apple Events entirely while a cell is being edited |
| The front Excel window is not a worksheet | A chart sheet has no active cell |
| Excel refused the write | A protected sheet, or a merged cell |
| N workbooks are open | The strict setting is on. Close the others or turn it off |
| Nothing selected | No tagline at the cursor and nothing highlighted |

## Known limitations

- **macOS only.** The write is AppleScript. Windows would need the same helper rewritten against
  Excel's COM interface — CardMirror already bundles a PowerShell host that does exactly this for
  Verbatim Flow, so the path is short, but none of it is written here. Linux has no Excel at all;
  the equivalent would target LibreOffice Calc over UNO.
- **Desktop only.** The web edition has no Electron host and no bridge.
- Numeric-looking text becomes a number, because that is what Excel does with a value you type.
  `2009` arrives as the number 2009 — unless the column it joins is formatted as text, in which case
  inheriting that format keeps it text.
- Formatting is copied from the cells immediately before the target, so a column whose formatting
  changes halfway down is read as "mixed" and left alone rather than guessed at.
- One cell holds one line. Newlines inside a sent item are collapsed to spaces rather than becoming
  in-cell breaks, which keeps a column sortable.
- Text longer than Excel's own 32,767-character cell limit is truncated, and the plugin says so.
- 200 cells per keystroke. A selection larger than that is refused rather than half-written.
- The overwrite check looks at the first target cell only. Sending five items into a column with
  something in the middle of it will overwrite the middle.
- Requires `extractSelection` and `flowPost` in the plugin API — CardMirror 1.3.0 or newer.

## Removing it

Two pieces, removed separately.

**The helper** — either

```bash
./uninstall.sh
```

or, equivalently:

```bash
python3 ~/Library/Application\ Support/excel-bridge/excel_bridge.py --uninstall-agent
```

Neither asks for an admin password, because nothing was installed outside your home directory.
macOS keeps its own record of the automation permission you granted; clear that in System
Settings → Privacy & Security → Automation if you want to.

**The plugin** — **Settings → Plugins → Excel Paste → Uninstall** inside CardMirror.

## Thanks

- **[Shreeram Modi](https://github.com/shreerammodi)** — for the [EBB
  plugin](https://github.com/shreerammodi/cardmirror-ebb-plugin), which is the idea this is chasing.
  Sending taglines somewhere useful with one key is his; the only thing added here is a different
  destination.
- **[Anthony Trufanov](https://github.com/ant981228)** — for [CardMirror](https://github.com/ant981228/cardmirror),
  and specifically for `extractSelection` and the documented `cardmirror-bridge` handshake. This
  plugin is about two hundred lines of glue between two things he chose to expose rather than keep
  private. Without `extractSelection` the "no formatting" half would be a pile of DOM scraping.
- **[Aaron Hardy](https://paperlessdebate.com/)** — for [Verbatim](https://paperlessdebate.com/verbatim/),
  whose Flow integration is the original of this pattern: write the active cell's value, advance one
  row, prompt before overwriting. All three behaviours here are copied from it deliberately.

Any bugs here are mine, not theirs. Please report issues to this repository rather than to them.

## License

MIT
