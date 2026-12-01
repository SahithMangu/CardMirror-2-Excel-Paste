# Excel Paste

[![release](https://img.shields.io/github/v/release/SahithMangu/CardMirror-2-Excel-Paste?label=release&color=0a7bbb)](https://github.com/SahithMangu/CardMirror-2-Excel-Paste/releases/latest)
[![license MIT](https://img.shields.io/badge/license-MIT-4c1)](#license)
[![unofficial](https://img.shields.io/badge/project-unofficial-e05d44)](#unofficial-unaffiliated-and-a-hobby-project)

[![platform macOS](https://img.shields.io/badge/platform-macOS-lightgrey)](#what-you-need)
[![CardMirror 1.3.0+](https://img.shields.io/badge/CardMirror-1.3.0%2B-7d4cdb)](#what-you-need)
[![Microsoft Excel 16+](https://img.shields.io/badge/Microsoft%20Excel-16%2B-217346)](#what-you-need)
[![dependencies none](https://img.shields.io/badge/dependencies-none-4c1)](#what-you-need)
[![network access none](https://img.shields.io/badge/network%20access-none-4c1)](#does-it-need-the-internet)

A CardMirror plugin that does one thing: put the cursor in a tagline, press one key, and the text
lands in the Excel cell you last clicked — looking like the rest of that spreadsheet, not like
CardMirror.

```
cursor in a tagline  ->  Cmd+Option+X  ->  it is in the cell, and the cursor drops one row
```

Excel never comes to the front. You do not switch apps, you do not click anything, and the
clipboard is never touched — so whatever you had copied is still there.

macOS only. See [What you need](#what-you-need).

---

> ### Unofficial, unaffiliated, and a hobby project
>
> **I am not affiliated with, endorsed by, sponsored by, or connected to CardMirror or its
> developer, Microsoft, EBB, Verbatim, the NSDA, Tabroom, or anyone else.** Nobody asked me to
> build this and nobody has reviewed or approved it. It is a personal side project I made for
> myself because I wanted the feature, and I am sharing it in case it is useful to somebody else.
>
> It is not an official CardMirror plugin and it is not part of CardMirror. It is a third-party
> add-on that talks to CardMirror through the plugin interface CardMirror happens to expose, and it
> could stop working at any time if that changes. CardMirror is in alpha and I do not control it.
>
> "CardMirror", "Microsoft Excel", "Verbatim", "EBB", "Tabroom" and every other name here belongs
> to whoever owns it. I use them only to say what this thing works with.
>
> **Please do not report problems with this plugin to any of them.** If something here breaks, it is
> my fault, not theirs — [open an issue on this repository](../../issues) instead. Sending them bug
> reports for my code wastes the time of people who are giving their work away for free.
>
> No warranty of any kind. It writes into your spreadsheets, so keep backups of anything you would
> be upset to lose, the same as you would with any tool that edits your files. See the
> [licence](#license).

---

**Contents**

- [Where this came from](#where-this-came-from)
  - [Verbatim's Send to Flow came first](#verbatims-send-to-flow-came-first)
  - [EBB got there on CardMirror](#ebb-got-there-on-cardmirror)
- [What you need](#what-you-need)
- [How the pieces fit together](#how-the-pieces-fit-together)
- [Installing](#installing)
- [Using it](#using-it)
- [Formatting](#formatting)
- [Settings](#settings)
- [Turning it on and off](#turning-it-on-and-off)
- [What it does with your information](#what-it-does-with-your-information)
- [Uninstalling all of it](#uninstalling-all-of-it)
- [When something goes wrong](#when-something-goes-wrong)
- [Known limitations](#known-limitations)

---

## Where this came from

Two things, in order.

### Verbatim's Send to Flow came first

[Verbatim](https://paperlessdebate.com/verbatim/) has done this for years. Highlight in Word, press a
key, and the text lands in the active cell of Verbatim Flow — the Excel template — with the cursor
dropping a row afterwards and a prompt before it overwrites anything. **All three of those behaviours
are copied here deliberately.** It is the original of this pattern and the reason anyone expects a
feature like this to exist at all.

What holds it back is Word, not Verbatim. Verbatim is a VBA macro suite living inside Word, and that
sets a ceiling no amount of good work inside it can raise:

- **A Word document has no structure to read.** It has paragraphs with style names on them. "The
  tagline" is not something Word knows about — it is a paragraph that happens to carry a style called
  Tag, and the macro infers the meaning from the style name. The structure is a convention layered on
  top of formatting, so it is only as reliable as the formatting underneath it. CardMirror's documents
  have actual typed nodes: a tag *is* a tag, an analytic *is* an analytic. That is why
  `extractSelection` can hand a plugin "here are the taglines, analytics, undertags and cites in the
  selection" as data instead of a guess — and it is the entire reason the no-formatting half of this
  plugin is three lines rather than a pile of style-sniffing.
- **It sends to its own template, not to your spreadsheet.** Send to Flow targets Verbatim Flow
  specifically. CardMirror's own reimplementation of that handshake shows the shape of it: look for an
  open workbook whose name contains "flow", and create new ones from `Debate.xltm`. Entirely correct
  for the tool it is part of, and it means an ordinary `.xlsx` you built yourself is not a
  destination. This plugin writes to whatever workbook you last clicked in.
- **It rides on macros.** A template in Word's startup folder, macros enabled, and Word's COM
  plumbing underneath — all fine until it isn't, and none of it under your control.

None of that is a criticism of Verbatim, which is free, open source, and set the standard for what
this software should do. It is a description of what Word gives you to work with.

### EBB got there on CardMirror

[Shreeram Modi's EBB plugin](https://github.com/shreerammodi/cardmirror-ebb-plugin) did it first on
CardMirror, and did it well: one keystroke drops the extracted blocks, tags, analytics and cites into
the active EBB sheet at the active cell. After using it the obvious question is why it only works with
EBB.

The answer is architectural. CardMirror can talk to any local app that registers itself as a "flow"
app on its `cardmirror-bridge` handshake — drop two small files in a shared directory, listen on a
loopback port, and a plugin can reach you through `api.flowPost(...)` without ever touching a socket
or a token. EBB does that for itself, because EBB was built knowing CardMirror exists.

Excel was not, and never will be. So this plugin ships the missing half: a small helper that registers
as a flow app *on Excel's behalf* and translates the same kind of request into an AppleScript write.
Same keystroke, same idea, pointed at a plain `.xlsx` instead.

Nothing here is a fork of either one. It is the same idea a third time, aimed at the spreadsheet you
already have.

## What you need

| | | |
| --- | --- | --- |
| **macOS** | Required | Built and tested on macOS 26.2. The write is AppleScript, so this is Mac-only by construction — see [Known limitations](#known-limitations) for what Windows and Linux would take |
| **Microsoft Excel for Mac** | Required | The real desktop app. Tested on 16.112. Excel Online, Excel in a browser tab, Numbers, and Google Sheets will not work — there is no "cell you last clicked" for another program to see |
| **CardMirror** | 1.3.0 or newer | Older builds have no `extractSelection` and no plugin bridge, and the manifest declares this, so an older CardMirror refuses the install rather than half-working. 1.4.0 adds the Browse picker, which makes installing a click. Desktop only; the web edition has no helper to talk to |
| **Python 3** | Already on your Mac | Used only to run the helper. macOS provides one at `/usr/bin/python3` (3.9.6 here) and that is what gets used |

**There is nothing to `pip install`.** The helper imports eleven modules and every one of them is in
Python's standard library — `atexit`, `json`, `os`, `plistlib`, `secrets`, `signal`, `subprocess`,
`sys`, `time`, `http.server`, `pathlib`. No virtualenv, no requirements file, no package manager.

You can check for yourself:

```bash
grep -E "^(import|from) " excel_bridge.py
```

If you have never installed Apple's Command Line Tools, the very first `python3` command may offer
to install them. That is a one-time download from Apple and is the only prerequisite that might not
already be on your machine.

## How the pieces fit together

Three parts. Two of them you install; the third is Excel.

```
CardMirror  --(1)-->  the plugin  --(2)-->  the helper  --(3)-->  Excel
 your doc              plugin.js            excel_bridge.py        your .xlsx
```

1. **The plugin** (`plugin.js`) runs inside CardMirror. It reads the selection and nothing else.
   CardMirror hands it the selection already parsed and already plain — taglines, analytics,
   undertags and cites as strings, whitespace collapsed, no bold, no underlines, no highlighting.
   *That is where "no formatting" comes from: there is no rich text to strip, because the API never
   hands any over.*
2. **The helper** (`excel_bridge.py`) runs as a small background program. It exists for one reason:
   the plugin lives inside CardMirror's browser engine, which cannot speak AppleScript to another
   application. A normal process can. The plugin asks the helper, through CardMirror itself, to put
   some text in a cell.
3. **Excel** receives an Apple Event — the same mechanism any Mac automation uses — setting the
   value of the cell you last clicked. Setting a cell's *value* is not the same as pasting into it:
   the cell keeps its own formatting, and Excel never needs to be the front app.

### Why a helper at all, in one paragraph

Because there is no way around it. A plugin inside CardMirror is JavaScript in a sandboxed renderer:
it cannot run AppleScript, cannot open a socket to Excel, and cannot send keystrokes to another app.
Excel, for its part, has no idea CardMirror exists and offers no way in except Apple Events. The
helper is the smallest possible thing that can stand between them — and CardMirror's own bridge
protocol was designed for precisely this, which is why the plugin never sees a socket or a token.

## Installing

Two things to install: the helper, then the plugin. Then pick a key.

### Step 1 — the helper

Download `excel_bridge.py` from this repository. Then, in Terminal:

```bash
python3 ~/Downloads/excel_bridge.py --install-agent
```

That is the whole install. It prints where it put itself and where the log lives.

Concretely, it does three things:

- **Copies itself** to `~/Library/Application Support/excel-bridge/excel_bridge.py`.
- **Writes a LaunchAgent** at `~/Library/LaunchAgents/com.excelbridge.helper.plist`, so it starts
  when you log in and restarts if it ever crashes. The agent names `/usr/bin/python3` deliberately:
  a Homebrew or pyenv path has a version number in it and breaks the first time that version moves
  on, which would leave you with a helper that silently never starts.
- **Registers with CardMirror** by writing `excel-bridge.json` into
  `~/Library/Application Support/cardmirror-bridge/`, which is how CardMirror knows the helper
  exists at all.

No admin password. Nothing is installed outside your home folder. Nothing is written to
`/usr/local`, `/Library`, or anywhere else system-wide.

#### Do you need to keep the file you downloaded?

**No. Delete it.** `--install-agent` copies the script to
`~/Library/Application Support/excel-bridge/excel_bridge.py` and the LaunchAgent points at *that*
copy, not at your download. Moving, renaming, or deleting `~/Downloads/excel_bridge.py` afterwards
changes nothing.

The one thing worth knowing: later on, commands like `--stop` and `--uninstall-agent` have to be run
against *some* copy of the script. If you deleted your download, use the installed one:

```bash
python3 ~/Library/Application\ Support/excel-bridge/excel_bridge.py --status
```

Every command in this README works against either copy. If you would rather not type that path,
keeping the download around is a convenience and nothing more.

### Step 2 — the plugin

First, make sure **Settings → Plugins → Enable plugins** is on.

**On CardMirror 1.4.0 or newer** there is a picker: **Settings → Plugins → Browse**, search for
Excel Paste, and install it in one click.

**On 1.3.0**, or if you would rather type it, go to **Settings → Plugins → Install a plugin**, paste
this, press Install, and restart CardMirror:

```
SahithMangu/CardMirror-2-Excel-Paste
```

Either way the plugin's row gets a **Check for updates** button.

This repository is on CardMirror's approved plugin list, so that should be all it takes. Thanks to
Anthony Trufanov for adding it.

**If the install is refused anyway**, CardMirror could not reach the approved list and fell back to
an older copy of it. Either try again with a working internet connection, or open the developer
console (command palette with `Cmd+Shift+Space`, then type `devtools`), run this once, and install
again:

```js
window.__plugins('community-on')
```

That switch turns off the approved-list check entirely, which is worth understanding before you use
it. It exists so that nobody can be talked into installing an arbitrary plugin by accident. A plugin
runs with full access to CardMirror and your documents, so you should read any plugin you install,
including this one.

<details>
<summary>Installing by hand instead</summary>

Put `cardmirror-plugin.json` and `plugin.js` in a folder named exactly `excel-paste`:

```
~/Library/Application Support/@cardmirror/desktop/plugins/excel-paste/
    cardmirror-plugin.json
    plugin.js
```

The folder name has to match the `id` in the manifest exactly, or the plugin is skipped with no
error message at all. Manual installs get no update checks.

For development, **Settings → Plugins → Load plugin from file…** runs `plugin.js` for the current
session only, and it is gone on restart. This is the quickest way to try it before committing.

</details>

### Step 3 — the key

The plugin asks for **Cmd+Option+X**, and CardMirror binds that on install. Nothing built into
CardMirror uses it (it uses Cmd+Option+C, M, N, P, R and S, but not X), so it should be yours.

To change it: **Settings → Keybindings**, search for "Excel". That is the proper home for it.

There is also an **Extra keyboard shortcut** box in the plugin's own settings. You only need it for
one case: CardMirror's key recorder treats Control and Command as the same modifier, so a
Control-based combination cannot be captured through that UI at all. Anything you type in that box
is handled by the plugin itself. Write it with dashes — `Mod-Alt-x` (Mod is Command), `Ctrl-Alt-x`,
`Cmd-Shift-e`, `F13`. Leave it empty and nothing extra is listened for.

### Step 4 — the permission prompt

**The first paste will raise a macOS dialog** asking whether the helper may control Microsoft Excel.
Click OK. macOS asks once and remembers.

Two things about it that will otherwise confuse you:

- **While that dialog is open, Excel answers nothing** — not the helper, not anything. If you paste
  and get "Excel did not answer", look for the dialog before assuming something is broken.
- If you dismiss it, pastes keep failing until you switch it on yourself in **System Settings →
  Privacy & Security → Automation**. Find the Python entry and enable Microsoft Excel under it.

macOS ties this permission to the exact program that asked, so if the helper is ever reinstalled
under a different Python, you will be asked once more. That is macOS being careful, not a bug.

## Using it

Put the cursor in a tagline and press the key. That is the whole thing.

| What you have selected | What gets pasted |
| --- | --- |
| Cursor in a tagline, nothing highlighted | That tagline, and only that tagline |
| Cursor in an analytic, undertag or cite | That line, and only that line |
| Cursor in card body text, nothing highlighted | Nothing. It says so rather than guessing |
| A highlighted span | Every tagline, analytic, undertag and cite inside it — one per cell, down the column, in document order |
| A highlighted sentence inside card body text | That sentence, as plain text. CardMirror reports nothing structural for body text, so the plugin falls back to the raw highlighted text |

### What "nothing highlighted" means, exactly

This is worth spelling out, because CardMirror's own answer is broader than you would guess and it
is easy to be surprised by it.

When you press the key with nothing highlighted, CardMirror is asked what the selection is. With a
collapsed cursor it walks up to the nearest heading and returns **everything underneath it**. If the
cursor is anywhere in a card, that is the tagline *and* the cite *and* the undertag. If the cursor is
under a bare block heading, it can be every card in the block. That is the right answer for a bulk
export, and the wrong one for a plugin whose whole promise is one keystroke, one tagline, one cell.

So by default this plugin narrows it: **the single line the cursor is actually sitting in.** Cursor
in the tagline, you get the tagline. Cursor in the cite, you get the cite. Cursor in the body text of
a card, you get nothing and a message saying so — because there is no one line you meant.

If you preferred the broad behaviour, *When nothing is highlighted* in the settings has it, and a
third option refuses to paste at all unless you have highlighted something.

Everything is on the command palette (`Cmd+Shift+Space`) as well:

| Command | What it does |
| --- | --- |
| **Excel: Paste Selection** | The main one. Cmd+Option+X |
| **Excel: Paste Selection, Replacing The Cell** | Same, but skips the "that cell is not empty" prompt. Unbound by default |
| **Excel: Where Am I Sending?** | Reports the workbook and cell the next paste would hit, without pasting |
| **Excel: Helper Setup** | Says whether the helper is running, and gives you the install and removal commands |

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

## Spacing between pastes

Everything sent by a single press goes on consecutive rows with nothing between it. If a selection
holds a tagline, an analytic and a cite, those land in three rows that belong together.

The gap goes in front of the *next* press. So a column built up over a round reads as blocks: the
things you sent together sit together, and each new press starts after a blank row. Set it to 0 if
you would rather everything ran continuously, or higher if you want more air.

Three cases where no gap is added:

- **The first paste into empty space.** Nothing is above it, so there is nothing to separate it
  from. Row 1 stays row 1.
- **A cursor you parked somewhere untouched.** If the cell above where you are pointing is empty,
  the text goes exactly where you put the cursor. The gap only appears when there is something
  directly behind the cursor to step away from, which after a paste is the thing you just wrote.
- **A cell that already holds something.** Clicking a filled cell means you want that cell, so the
  gap stays out of the way and you get the usual "that cell is not empty" prompt for the cell you
  actually clicked.

Blank rows left by the gap keep whatever formatting they already had. They are skipped rather than
written to, so a column formatted in advance stays as you set it up, and an untouched sheet keeps
its blank rows blank.

Format inheritance still works across a gap. A new entry matches the run above it even with blank
rows in between, and the blank rows themselves are left alone, so a run with a fill colour does not
bleed into the spacing.

When the cursor advances right instead of down, all of this is columns rather than rows.

## Settings

**Settings → Plugins → Excel Paste**.

| Setting | Default | What it does |
| --- | --- | --- |
| Extra keyboard shortcut | empty | A second shortcut, handled by the plugin itself. Only needed for combinations CardMirror's key recorder cannot capture — see [Step 3](#step-3--the-key) |
| What to send | Everything selected | Filter by kind: taglines and analytics, analytics only, undertags only, cites only |
| When nothing is highlighted | Just the line the cursor is in | Or the whole card or section, or nothing at all. See [What "nothing highlighted" means](#what-nothing-highlighted-means-exactly) |
| After writing, move the Excel cursor | Down one row | Or right one column, or stay put. This is what makes repeated presses fill a column |
| Blank rows left between pastes | 1 | Separates one paste from the next. See [Spacing between pastes](#spacing-between-pastes) |
| Formatting of an empty cell | Match the cells around it | Or always copy the previous cell, or leave the cell at Excel's default. See [Formatting](#formatting) |
| Ask before replacing a cell that has something in it | On | Checked against the first target cell only, the way Verbatim does it |
| Refuse to send when more than one workbook is open | Off | See below |
| Send text starting with `= + - @` as text | On | See below |
| Fall back to the raw highlighted text | On | Lets you paste arbitrary highlighted text, not just taglines |
| No confirmation message on a successful paste | Off | Errors are still reported |

### About multiple workbooks

The plugin does not need to know which file you mean, because Excel already does. Excel remembers
the cell you last clicked in the workbook you last used, whether or not it is the front app, so a
paste lands exactly where you left off even with five files open. That is why the strict setting is
off by default — but it is there, and with it on, a second open workbook gets you a clear refusal
instead of a guess.

### About the formula guard

An analytic that starts with a dash — `- turns the case, their ev is from 2009` — is ordinary prose,
but Excel reads a leading `=`, `+`, `-` or `@` as the start of a formula and rejects the write. With
the guard on, such text is marked as text on the way in; the cell shows exactly what you sent, with
no stray apostrophe. Turn it off if you actually want to send formulas, in which case `=1+1` arrives
as a live formula.

## Keeping the helper up to date

**The plugin and the helper update separately, and this will catch you out once.** CardMirror's
Check for updates button updates the plugin only. It knows nothing about the helper, which lives
outside CardMirror entirely.

An old helper does not break. It answers every request it understands and quietly ignores the parts
it does not, so a setting added in a later version appears to do nothing at all, with no error. That
is a miserable thing to debug, which is why the plugin now checks: if it finds a helper older than
it needs, it says so once and gives you the command.

To update the helper, download the current one and install it over the top:

```bash
curl -fsSL https://github.com/SahithMangu/CardMirror-2-Excel-Paste/releases/latest/download/excel_bridge.py -o /tmp/excel_bridge.py && python3 /tmp/excel_bridge.py --install-agent
```

That replaces the installed copy and restarts it. Your settings and the macOS permission are
untouched. The helper itself never reaches the network, so it cannot fetch this for you; the
download is `curl` in your own shell, which is the only thing here that talks to the internet.

To see what you have:

```bash
python3 ~/Library/Application\ Support/excel-bridge/excel_bridge.py --version
```

## Turning it on and off

The helper is a background program, and you should be able to tell it to go away. Every command
below is a flag on the script — you never need `launchctl`.

| I want to… | Command |
| --- | --- |
| Know whether it is running at all | `python3 excel_bridge.py --status` |
| Stop it right now | `python3 excel_bridge.py --stop` |
| Start it again right now | `python3 excel_bridge.py --start` |
| Stop it starting at login, permanently | `python3 excel_bridge.py --uninstall-agent` |
| Run it for one session only, nothing installed | `python3 excel_bridge.py` (Ctrl-C to stop) |
| Ask Excel what it has open | `python3 excel_bridge.py --check-excel` |
| See every flag | `python3 excel_bridge.py --help` |

Worth being precise about two of them:

- **`--stop` is temporary.** It stops the helper now, but the LaunchAgent is still installed, so it
  comes back at your next login. That is usually what you want between tournaments. `--status` will
  tell you it is not running but still starts at login.
- **Killing the process by hand does not stop it.** The LaunchAgent is set to restart the helper if
  it ever dies, so `pkill -f excel_bridge.py` is undone by macOS within a second or two. That is on
  purpose — a crash mid-tournament should not silently take the feature away — but it means `--stop`
  is the only thing that actually keeps it down.
- **`--uninstall-agent` is permanent.** It stops the helper, removes the LaunchAgent, deletes the
  installed copy, and removes the registration so CardMirror stops listing it. Nothing starts at
  login again until you run `--install-agent`.

If you would rather nothing ever ran in the background, skip `--install-agent` entirely and run the
script with no flags when you want it. It stays in that terminal window, does its job, and dies when
you close it or press Ctrl-C. Pastes fail with a "helper is not running" dialog the rest of the time,
which is honest behaviour rather than a broken one.

`--status` tells you where you stand at a glance:

```
Helper:      running (pid 22405, port 56440)
Starts at login:  yes
Installed copy:   /Users/you/Library/Application Support/excel-bridge/excel_bridge.py
Known to CardMirror:  yes, /Users/you/Library/Application Support/cardmirror-bridge/excel-bridge.json
```

### What it costs to leave running

About **20 MB of memory and 0.0% CPU**. It does no polling, runs no timers, and does no background
work of any kind — it sits blocked on a loopback socket and wakes only when CardMirror asks it for
something. Check yours:

```bash
ps -o pid,rss,%cpu,etime,command -p $(pgrep -f excel_bridge.py)
```

Logs, if you ever want them: `~/.config/excel-bridge/logs/bridge.log`. They record when the helper
started and any paste that failed, and nothing else — no text, no filenames.

## What it does with your information

**Nothing. It collects nothing, sends nothing, and stores nothing about you.** No analytics, no
telemetry, no crash reporting, no update check, no account, no login. I have no server. I cannot see
that you are using this, and there is no mechanism by which I could.

### Does it need the internet?

**No. It works completely offline**, which is the point — a tournament's wifi is not something to
depend on. Once the plugin and the helper are installed, nothing here ever touches a network again.
Downloading the two files in the first place needs the internet, and so does CardMirror's own
"Check for updates" button, and that is the entire list. Pull the ethernet cable and every paste
still lands.

**The helper makes no network connections at all.** Not to me, not to GitHub, not to anywhere. This
is not a promise about intent, it is a property of the code you can check in one line:

```bash
grep -nE "https?://|urllib|requests|socket\.|fetch" excel_bridge.py
```

The only match is the loopback server binding its own port. There is no HTTP client in the file,
because there is nothing for it to talk to.

Specifically:

- **The loopback server binds `127.0.0.1` only.** Nothing outside your computer can reach it — not
  other machines on your Wi-Fi, not the tournament network, not a web page you have open.
- **Every request must carry a token** that is regenerated each time the helper starts. It lives in
  a `0600` file inside a `0700` directory, and CardMirror's main process is the only thing that reads
  it. The plugin never sees it, and neither does any web page.
- **The only other program it ever runs** is `/usr/bin/osascript`, and the only application its
  scripts ever name is Microsoft Excel. It cannot read your other files, and it does not try.
- **Your text goes from CardMirror to the helper to Excel, and stops.** It is never written to disk
  by anything here, never cached, and never logged.
- **The plugin cannot phone home either.** It talks to exactly one thing: the local helper, through
  CardMirror's own bridge.

Both files are short and readable end to end — one Python file and one JavaScript file, no build
step, no minification, no bundled dependencies. That is deliberate. You should not have to trust me;
you should be able to check.

## Uninstalling all of it

Four separate things, because they live in four separate places. The first two are the ones that
matter.

### 1. The helper

Either the script itself:

```bash
python3 ~/Library/Application\ Support/excel-bridge/excel_bridge.py --uninstall-agent
```

Or the shell script in this repository, which is the belt-and-braces version and also clears the
logs:

```bash
./uninstall.sh
```

Either way: no admin password, because nothing was installed outside your home folder. It prints
what it removed.

### 2. The plugin

**CardMirror → Settings → Plugins → Excel Paste → Uninstall.**

If you installed it by hand, delete the folder instead:

```bash
rm -rf ~/Library/Application\ Support/@cardmirror/desktop/plugins/excel-paste
```

Its settings live in CardMirror's own local storage under `plugin:excel-paste` and go when the
plugin does.

### 3. The macOS automation permission

macOS keeps its own record of the permission you granted, and no uninstaller can touch it. If you
want it gone: **System Settings → Privacy & Security → Automation**, find the Python entry, and
switch Microsoft Excel off.

Harmless to leave. It grants nothing while the helper does not exist.

### 4. The logs

```bash
rm -rf ~/.config/excel-bridge
```

`uninstall.sh` does this for you.

### Checking it is really gone

```bash
pgrep -fl excel_bridge.py                                          # nothing running
ls ~/Library/LaunchAgents | grep excelbridge                       # nothing at login
ls ~/Library/Application\ Support | grep excel-bridge              # no installed copy
ls ~/Library/Application\ Support/cardmirror-bridge | grep excel   # not registered
```

All four silent means all four gone.

## When something goes wrong

| What you see | What it means |
| --- | --- |
| **The Excel helper is not running** | Not installed, or stopped. `--status` says which; **Excel: Helper Setup** has the commands |
| **macOS blocked the write** | The automation permission was never granted, or was dismissed. System Settings → Privacy & Security → Automation |
| **Excel did not answer** | Three causes: a permission dialog is open waiting for a click; a cell is open for editing in Excel (press Return or Escape there); or Excel launched seconds ago and is not listening yet. Excel ignores Apple Events entirely while a cell is being edited |
| **Excel is not open** | Nothing to write to. The plugin will not launch Excel for you — a keystroke should not open an application |
| **Excel is open but has no workbook** | The start screen is showing. Open or create a file |
| **The front Excel window is not a worksheet** | A chart sheet has no active cell |
| **Excel refused the write** | A protected sheet, or a merged cell |
| **N workbooks are open** | The strict setting is on. Close the others, or turn it off |
| **Nothing selected** | No tagline at the cursor and nothing highlighted |
| **The key does nothing** | Check **Settings → Keybindings** for a conflict, and that **Enable plugins** is on and the plugin is listed. `--status` confirms the helper side independently |
| **The text is in the wrong cell** | It went where Excel's cursor was. **Excel: Where Am I Sending?** tells you where that is before you paste |

## Known limitations

- **macOS only.** The write is AppleScript. Windows would need the same helper rewritten against
  Excel's COM interface — CardMirror already bundles a PowerShell host that does exactly this for
  Verbatim Flow, so the path is short, but none of it is written here. Linux has no Excel at all;
  the equivalent would target LibreOffice Calc over UNO.
- **Desktop Excel only.** Excel Online, Google Sheets and Numbers have no active cell another
  program can see. A version for Sheets would be a different plugin with a different shape — you
  would pick a target range in settings and append, rather than aiming with your cursor.
- **CardMirror desktop only.** The web edition has no Electron host and no bridge.
- Numeric-looking text becomes a number, because that is what Excel does with a value you type.
  `2009` arrives as the number 2009 — unless the column it joins is formatted as text, in which case
  inheriting that format keeps it text.
- Formatting is copied from the cells immediately before the target, so a column whose formatting
  changes halfway down is read as "mixed" and left alone rather than guessed at.
- One cell holds one line. Newlines inside a pasted item are collapsed to spaces rather than becoming
  in-cell breaks, which keeps a column sortable.
- Text longer than Excel's own 32,767-character cell limit is truncated, and the plugin says so.
- 200 cells per keystroke. A larger selection is refused rather than half-written.
- The overwrite check looks at the first target cell only. Pasting five items into a column with
  something in the middle of it will overwrite the middle.

## Thanks

- **[Shreeram Modi](https://github.com/shreerammodi)** — for the [EBB
  plugin](https://github.com/shreerammodi/cardmirror-ebb-plugin), which is the idea this is chasing.
  Sending taglines somewhere useful with one key is his; the only thing added here is a different
  destination.
- **[Anthony Trufanov](https://github.com/ant981228)** — for [CardMirror](https://github.com/ant981228/cardmirror),
  and specifically for `extractSelection` and the documented `cardmirror-bridge` handshake. This
  plugin is a couple of hundred lines of glue between two things he chose to expose rather than keep
  private. Without `extractSelection` the "no formatting" half would be a pile of DOM scraping.
- **[Aaron Hardy](https://paperlessdebate.com/)** — for [Verbatim](https://paperlessdebate.com/verbatim/)
  and its Send to Flow, which is the original of this whole pattern, and for openCaselist besides.
  Verbatim is free and open source and has carried this activity for years.

Any bugs here are mine, not theirs. Please report issues to this repository rather than to them.

## License

MIT
