#!/usr/bin/env python3

"""
Excel Bridge — the local half of the CardMirror "Excel Paste" plugin.

CardMirror can talk to any local app that registers itself as a "flow" app
on the cardmirror-bridge handshake: drop two small files in a shared
directory, serve loopback HTTP, and the renderer can reach you through
`api.flowPost(...)` without ever seeing a socket or a token. EBB does that
for itself. Excel never will, so this helper is the adapter — it registers
as a flow app on Excel's behalf and turns POST /insert into an AppleScript
write to whatever cell you last clicked.

Two design notes worth knowing before reading further:

  * Nothing here touches the network. The socket binds 127.0.0.1, and the
    only child process ever spawned is /usr/bin/osascript.

  * CardMirror gives flowPost a hard 3-second deadline. Excel refuses Apple
    Events while a cell is open for editing, and an osascript that waits on
    that would blow the deadline and surface as a bare "timeout". So every
    script runs under a shorter timeout of our own and a wedged Excel comes
    back as `cell-busy`, which the plugin can explain.
"""

import atexit
import json
import os
import plistlib
import secrets
import signal
import subprocess
import sys
import time
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

APP_ID = "excel-bridge"
APP_NAME = "Excel Bridge"
APP_VERSION = "1.0.0"
BRIDGE_SCHEMA = 1
TOKEN_HEADER = "X-Bridge-Token"
AGENT_LABEL = "com.excelbridge.helper"

# Excel is the only app this helper is allowed to drive.
EXCEL_APP = "Microsoft Excel"
EXCEL_BINARY = "Microsoft Excel.app/Contents/MacOS/Microsoft Excel"

# CardMirror gives flowPost 3 seconds end to end. Loopback HTTP costs
# microseconds and spawning osascript a few tens of milliseconds, so 2.4s of
# that belongs to Excel. It needs most of it: a cold-launched Excel can take
# several seconds before it answers its first Apple Event, and a warm one
# answers in about 0.2.
OSA_TIMEOUT_WRITE = 2.4
OSA_TIMEOUT_READ = 2.4

# A send is one selection, not a bulk import. The ceiling only exists so a
# runaway selection cannot hand osascript a five-thousand-item argv.
MAX_CELLS = 200
# Excel's own hard limit on the characters in one cell.
MAX_CELL_CHARS = 32767

# Leading characters Excel reads as the start of a formula. A tagline that
# opens with "-" is ordinary prose; Excel would try to evaluate it and fail.
FORMULA_LEADS = ("=", "+", "-", "@")

SESSION_TOKEN = secrets.token_hex(32)


def bridge_dir() -> Path:
    override = os.environ.get("CARDMIRROR_BRIDGE_DIR")
    if override:
        return Path(override)
    return Path.home() / "Library" / "Application Support" / "cardmirror-bridge"


def state_dir() -> Path:
    return Path.home() / ".config" / "excel-bridge"


def support_dir() -> Path:
    return Path.home() / "Library" / "Application Support" / "excel-bridge"


def log(msg: str) -> None:
    print(f"[{time.strftime('%Y-%m-%d %H:%M:%S')}] {msg}", flush=True)


# ---------------------------------------------------------------- AppleScript

# Written down the column (or across the row) from the active cell, exactly
# the way Verbatim Flow's own Excel bridge does it. `value2` is the only
# settable text property on a range — `string value` is read-only — and
# setting it leaves every bit of the cell's formatting alone, which is the
# whole point: the text arrives in the file's own font, not the document's.
INSERT_SCRIPT = r"""
-- Every cell's formatting is read as one list and compared element-wise.
-- Coercing Excel's enum constants (underline style, fill pattern, alignment)
-- to text can fail outright, so nothing here is coerced.
on fmtKey(r)
	tell application "Microsoft Excel"
		set f to font object of r
		set i to interior object of r
		return {name of f, font size of f, bold of f, italic of f, underline of f, ¬
			font color index of f, color index of i, pattern of i, number format of r, ¬
			horizontal alignment of r, wrap text of r, indent level of r}
	end tell
end fmtKey

-- Make an empty cell look like the ones it is being added to, so a new row
-- picks up the column's font and number format instead of Excel's blank
-- default. `autofill ... fill formats` copies formatting only and never
-- touches the clipboard.
--
-- "smart" copies only when the two cells before it agree with each other.
-- That is the guard against the common shape of a tracker: with a bold,
-- filled header in row 1 and the first entry going into row 2, copying the
-- neighbour blindly would dress every tagline up as a header. Two cells
-- agreeing means a run has been established, and a run is safe to join.
on inheritFormat(c, fillAxis, fillMode)
	-- `fillAxis`, not `axis`: `axis` is Excel's chart-axis class, and inside a
	-- tell block the dictionary term shadows the parameter, so `axis is "right"`
	-- was silently always false and every sideways fill took the vertical
	-- branch. Every identifier in this file was audited against the dictionary
	-- after that; this was the only collision.
	tell application "Microsoft Excel"
		try
			if ((string value of c) as text) is not "" then return "skip-occupied"
			if fillAxis is "right" then
				set dr to 0
				set dc to -1
				set edge to first column index of c
			else
				set dr to -1
				set dc to 0
				set edge to first row index of c
			end if
			-- Bounds first. Offsetting off the top or left edge of the sheet
			-- raises, and an entry in row 1 or 2 with nothing to learn from is
			-- an ordinary outcome, not a failure worth reporting as one.
			if fillMode is "always" then
				if edge < 2 then return "skip-edge"
			else
				if edge < 3 then return "skip-edge"
			end if
			set prev1 to (get offset c row offset dr column offset dc)
			if ((string value of prev1) as text) is "" then return "skip-blank"
			if fillMode is not "always" then
				set prev2 to (get offset c row offset (dr * 2) column offset (dc * 2))
				if ((string value of prev2) as text) is "" then return "skip-blank"
				if my fmtKey(prev1) is not my fmtKey(prev2) then return "skip-mixed"
			end if
			-- The destination must contain the source and be contiguous. Built
			-- with `get resize` rather than by pasting addresses into a range
			-- string: an Excel set to R1C1 reference style hands back "R3C6",
			-- and a range built from that text is not portable. Nesting the
			-- address lookups inside the parameter also made autofill fail
			-- silently, which is how this was found.
			if fillAxis is "right" then
				set dest to (get resize prev1 column size 2)
			else
				set dest to (get resize prev1 row size 2)
			end if
			autofill prev1 destination dest type fill formats
			return "copied"
		on error number n
			return "failed:" & (n as text)
		end try
	end tell
end inheritFormat

on run argv
	set advanceDir to item 1 of argv
	set forceFlag to (item 2 of argv is "1")
	set singleFlag to (item 3 of argv is "1")
	set inheritMode to item 4 of argv
	set vals to rest of (rest of (rest of (rest of argv)))
	set valCount to count of vals
	if valCount is 0 then return "ERR" & linefeed & "no-cells"
	tell application "Microsoft Excel"
		set wbCount to count of workbooks
		if wbCount is 0 then return "ERR" & linefeed & "no-workbook"
		if singleFlag and wbCount > 1 then
			return "ERR" & linefeed & "multiple-workbooks" & linefeed & (wbCount as text)
		end if
		try
			set wbName to name of active workbook
		on error
			return "ERR" & linefeed & "no-workbook"
		end try
		try
			set firstCell to active cell
		on error
			return "ERR" & linefeed & "not-a-sheet" & linefeed & "" & linefeed & wbName
		end try
		set firstAddr to get address firstCell row absolute false column absolute false
		if not forceFlag then
			set existing to ""
			try
				set existing to (string value of firstCell) as text
			end try
			if existing is not "" then
				return "ERR" & linefeed & "needs-confirm" & linefeed & firstAddr & linefeed & wbName
			end if
		end if
		set written to 0
		set fmtStatus to "off"
		repeat with i from 1 to valCount
			set c to active cell
			-- Formats first, then the value: a column formatted as text should
			-- receive the text as text, which is only true in that order.
			if inheritMode is not "off" then
				set thisStatus to my inheritFormat(c, advanceDir, inheritMode)
				if i is 1 then set fmtStatus to thisStatus
			end if
			set value2 of c to (item i of vals)
			set written to written + 1
			set moveDir to advanceDir
			-- Several values with advancing switched off would otherwise pile
			-- into one cell, so step between them regardless and only honour
			-- "stay put" for where the cursor is left at the end.
			if moveDir is "none" and i < valCount then set moveDir to "down"
			if moveDir is "down" then
				activate object (get offset c row offset 1 column offset 0)
			else if moveDir is "right" then
				activate object (get offset c row offset 0 column offset 1)
			end if
		end repeat
		-- Workbook name goes last: it is the only field that can contain a
		-- colon or a newline, so everything before it must be single-token.
		return "OK" & linefeed & (written as text) & linefeed & firstAddr & ¬
			linefeed & fmtStatus & linefeed & wbName
	end tell
end run
"""

STATUS_SCRIPT = r"""
on run argv
	tell application "Microsoft Excel"
		set wbCount to count of workbooks
		if wbCount is 0 then return "OK" & linefeed & "0" & linefeed & "" & linefeed & ""
		try
			set wbName to name of active workbook
		on error
			set wbName to ""
		end try
		set addr to ""
		try
			set addr to get address (active cell) row absolute false column absolute false
		end try
		return "OK" & linefeed & (wbCount as text) & linefeed & addr & linefeed & wbName
	end tell
end run
"""


def excel_running() -> bool:
    """True if Excel is up. Deliberately does not ask Excel — a `tell`
    block would LAUNCH it, and a plugin keystroke must never open Excel."""
    for cmd in (["pgrep", "-x", EXCEL_APP], ["pgrep", "-f", EXCEL_BINARY]):
        try:
            if subprocess.run(cmd, capture_output=True).returncode == 0:
                return True
        except Exception:
            continue
    return False


def classify_osa_error(stderr: str) -> tuple:
    """Map osascript's failure onto something the plugin can say out loud."""
    text = stderr.strip()
    low = text.lower()
    if "-1743" in text or "not authorized" in low or "not allowed assistive" in low:
        return "not-permitted", text
    if "-1728" in text:
        # "Can't get active cell" — a chart sheet, or no sheet at all.
        return "not-a-sheet", text
    if "-600" in text or "isn't running" in low or "is not running" in low:
        return "excel-not-open", text
    if "-1712" in text or "timed out" in low:
        return "cell-busy", text
    if "-2700" in text or "1004" in text:
        return "excel-refused", text
    return "applescript", text


def run_script(script: str, args: list, timeout: float):
    """Run one AppleScript. Returns (lines, error_code, detail)."""
    try:
        proc = subprocess.run(
            ["/usr/bin/osascript", "-", *args],
            input=script,
            capture_output=True,
            text=True,
            timeout=timeout,
        )
    except subprocess.TimeoutExpired:
        # Two causes, indistinguishable from here: Excel is sitting in
        # cell-edit mode (it answers nothing until the cell is committed or
        # escaped), or it launched moments ago and is not listening yet.
        return None, "cell-busy", "Excel did not answer in time."
    except FileNotFoundError:
        return None, "no-osascript", "/usr/bin/osascript is missing."
    if proc.returncode != 0:
        code, detail = classify_osa_error(proc.stderr or "")
        return None, code, detail
    return (proc.stdout or "").strip("\n").split("\n"), None, None


def field(lines: list, i: int) -> str:
    return lines[i] if len(lines) > i else ""


# --------------------------------------------------------------------- verbs


def do_status() -> dict:
    if not excel_running():
        return {"ok": True, "excelRunning": False}
    lines, err, detail = run_script(STATUS_SCRIPT, [], OSA_TIMEOUT_READ)
    if err:
        return {"ok": False, "excelRunning": True, "error": err, "detail": detail}
    if field(lines, 0) != "OK":
        return {"ok": False, "excelRunning": True, "error": "applescript"}
    try:
        count = int(field(lines, 1) or "0")
    except ValueError:
        count = 0
    return {
        "ok": True,
        "excelRunning": True,
        "workbooks": count,
        "activeCell": field(lines, 2),
        "activeWorkbook": "\n".join(lines[3:]),
    }


def prepare_cells(raw, guard_formulas: bool) -> tuple:
    """Normalise what the plugin sent into argv-safe cell values."""
    cells = []
    truncated = 0
    for item in raw:
        if not isinstance(item, str):
            item = str(item)
        # A cell holds one line. Anything else would arrive as an in-cell
        # break and wreck a column meant for sorting and filtering.
        text = " ".join(item.split())
        if not text:
            continue
        if len(text) > MAX_CELL_CHARS:
            text = text[:MAX_CELL_CHARS]
            truncated += 1
        if guard_formulas and text[:1] in FORMULA_LEADS:
            # Excel reads a leading apostrophe as "this is text" and does not
            # store or show it. Without this, "- turns the case" is parsed as
            # a formula and the write fails outright.
            text = "'" + text
        cells.append(text)
    return cells, truncated


def do_insert(body: dict) -> dict:
    raw = body.get("cells")
    if not isinstance(raw, list):
        return {"ok": False, "error": "bad-request"}
    cells, truncated = prepare_cells(raw, bool(body.get("guardFormulas", True)))
    if not cells:
        return {"ok": False, "error": "no-cells"}
    if len(cells) > MAX_CELLS:
        return {"ok": False, "error": "too-many-cells", "limit": MAX_CELLS}

    if not excel_running():
        return {"ok": False, "error": "excel-not-open"}

    advance = body.get("advance")
    if advance not in ("down", "right", "none"):
        advance = "down"
    inherit = body.get("inheritFormat")
    if inherit not in ("smart", "always", "off"):
        inherit = "smart"
    args = [
        advance,
        "1" if body.get("force") else "0",
        "1" if body.get("singleWorkbookOnly") else "0",
        inherit,
        *cells,
    ]

    lines, err, detail = run_script(INSERT_SCRIPT, args, OSA_TIMEOUT_WRITE)
    if err:
        out = {"ok": False, "error": err}
        if detail:
            out["detail"] = detail
        return out

    head = field(lines, 0)
    if head == "OK":
        try:
            written = int(field(lines, 1) or "0")
        except ValueError:
            written = len(cells)
        out = {
            "ok": True,
            "written": written,
            "cell": field(lines, 2),
            "format": field(lines, 3),
            "workbook": "\n".join(lines[4:]),
        }
        if out["format"].startswith("failed"):
            log(f"format copy failed ({out['format']}); the text was still written")
        if truncated:
            out["truncated"] = truncated
        return out

    code = field(lines, 1) or "applescript"
    out = {"ok": False, "error": code}
    if code == "multiple-workbooks":
        try:
            out["count"] = int(field(lines, 2) or "0")
        except ValueError:
            pass
    elif code in ("needs-confirm", "not-a-sheet"):
        out["cell"] = field(lines, 2)
        out["workbook"] = "\n".join(lines[3:])
    return out


# ---------------------------------------------------------------------- HTTP


class Handler(BaseHTTPRequestHandler):
    protocol_version = "HTTP/1.1"

    def log_message(self, fmt, *args):
        pass

    def authorized(self) -> bool:
        return self.headers.get(TOKEN_HEADER) == SESSION_TOKEN

    def send_json(self, status: int, payload: dict) -> None:
        data = json.dumps(payload).encode()
        self.send_response(status)
        self.send_header("Content-Type", "application/json")
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def do_GET(self):
        if not self.authorized():
            self.send_json(401, {"error": "bad-token"})
            return
        if self.path.split("?")[0] == "/ping":
            self.send_json(200, {"ok": True, "app": APP_ID, "version": APP_VERSION})
            return
        self.send_json(404, {"error": "no-such-route"})

    def do_POST(self):
        if not self.authorized():
            self.send_json(401, {"error": "bad-token"})
            return
        length = int(self.headers.get("Content-Length") or 0)
        try:
            body = json.loads(self.rfile.read(length).decode() or "{}")
        except Exception:
            body = {}
        if not isinstance(body, dict):
            body = {}
        route = self.path.split("?")[0]

        if route == "/ping":
            self.send_json(200, {"ok": True, "app": APP_ID, "version": APP_VERSION})
        elif route == "/status":
            payload = do_status()
            payload["version"] = APP_VERSION
            self.send_json(200, payload)
        elif route == "/insert":
            result = do_insert(body)
            if not result.get("ok"):
                log(f"insert failed: {result.get('error')}")
            self.send_json(200, result)
        else:
            self.send_json(404, {"error": "no-such-route"})


# ----------------------------------------------------------------- handshake


def write_handshake(port: int) -> None:
    """Identity file is permanent so CardMirror can still list this app when
    it is not running; the session file is per-launch and its absence is how
    the desktop app knows the helper is down."""
    d = bridge_dir()
    d.mkdir(parents=True, exist_ok=True)
    try:
        os.chmod(d, 0o700)
    except Exception:
        pass

    identity = d / f"{APP_ID}.json"
    identity.write_text(
        json.dumps(
            {
                "schema": BRIDGE_SCHEMA,
                "app": APP_NAME,
                "appVersion": APP_VERSION,
                "kind": "flow",
            }
        )
    )
    session = d / f"{APP_ID}.session.json"
    session.write_text(
        json.dumps({"port": port, "token": SESSION_TOKEN, "pid": os.getpid()})
    )
    for f in (identity, session):
        try:
            os.chmod(f, 0o600)
        except Exception:
            pass


def clear_session() -> None:
    try:
        (bridge_dir() / f"{APP_ID}.session.json").unlink()
    except Exception:
        pass


# --------------------------------------------------------------- LaunchAgent


def agent_plist_path() -> Path:
    return Path.home() / "Library" / "LaunchAgents" / f"{AGENT_LABEL}.plist"


def resolve_python() -> str:
    """A pyenv/venv/Homebrew-Cellar interpreter can vanish under the agent on
    the next upgrade. Prefer a stable path when the current one looks
    disposable."""
    exe = sys.executable or ""
    if "/Cellar/" in exe or "/.pyenv/" in exe or "/venv/" in exe:
        for candidate in (
            "/opt/homebrew/bin/python3",
            "/usr/local/bin/python3",
            "/usr/bin/python3",
        ):
            if Path(candidate).exists():
                return candidate
    return exe or "/usr/bin/python3"


def install_agent() -> None:
    if sys.platform != "darwin":
        print("Excel Bridge is macOS only.")
        sys.exit(1)

    home = support_dir()
    home.mkdir(parents=True, exist_ok=True)
    installed = home / "excel_bridge.py"
    source = Path(__file__).resolve()
    if source != installed:
        installed.write_text(source.read_text())
        os.chmod(installed, 0o700)

    logs = state_dir() / "logs"
    logs.mkdir(parents=True, exist_ok=True)
    plist = {
        "Label": AGENT_LABEL,
        "ProgramArguments": [resolve_python(), str(installed)],
        "RunAtLoad": True,
        "KeepAlive": True,
        "ThrottleInterval": 30,
        "StandardOutPath": str(logs / "bridge.log"),
        "StandardErrorPath": str(logs / "bridge.err.log"),
    }
    path = agent_plist_path()
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("wb") as f:
        plistlib.dump(plist, f)
    subprocess.run(["launchctl", "unload", str(path)], capture_output=True)
    result = subprocess.run(
        ["launchctl", "load", str(path)], capture_output=True, text=True
    )
    if result.returncode != 0:
        print(f"launchctl load failed: {result.stderr.strip()}")
        sys.exit(1)
    print(f"Installed to {installed}")
    print(f"Running in the background. Logs: {logs / 'bridge.log'}")
    print()
    print("The first send will ask for permission to control Microsoft Excel.")
    print("Click OK. macOS only asks once.")


def uninstall_agent() -> None:
    path = agent_plist_path()
    subprocess.run(
        ["launchctl", "bootout", f"gui/{os.getuid()}/{AGENT_LABEL}"],
        capture_output=True,
    )
    subprocess.run(["launchctl", "unload", str(path)], capture_output=True)
    try:
        path.unlink()
    except Exception:
        pass
    try:
        (support_dir() / "excel_bridge.py").unlink()
    except Exception:
        pass
    clear_session()
    print("Background helper removed.")


def print_status() -> None:
    s = do_status()
    if not s.get("excelRunning"):
        print("Excel: not running")
        return
    if not s.get("ok"):
        print(f"Excel: running, but the bridge could not read it ({s.get('error')})")
        if s.get("detail"):
            print(f"  {s['detail']}")
        return
    print(f"Excel: running, {s.get('workbooks')} workbook(s) open")
    print(f"Active workbook: {s.get('activeWorkbook') or '(none)'}")
    print(f"Active cell: {s.get('activeCell') or '(none)'}")


def serve() -> None:
    server = ThreadingHTTPServer(("127.0.0.1", 0), Handler)
    port = server.socket.getsockname()[1]
    write_handshake(port)
    atexit.register(clear_session)
    for sig in (signal.SIGINT, signal.SIGTERM):
        signal.signal(sig, lambda *_: sys.exit(0))
    log(f"{APP_NAME} {APP_VERSION} listening on 127.0.0.1:{port}")
    try:
        server.serve_forever()
    finally:
        clear_session()


def main() -> None:
    args = sys.argv[1:]
    if "--install-agent" in args:
        install_agent()
        return
    if "--uninstall-agent" in args:
        uninstall_agent()
        return
    if "--status" in args:
        print_status()
        return
    if "--version" in args:
        print(f"{APP_NAME} {APP_VERSION}")
        return
    if "--help" in args or "-h" in args:
        print(__doc__.strip())
        print()
        print("  --install-agent     install and start the background helper")
        print("  --uninstall-agent   stop and remove it")
        print("  --status            report what Excel currently has open")
        print("  (no flags)          run in the foreground")
        return
    serve()


if __name__ == "__main__":
    main()
