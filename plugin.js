(() => {
  'use strict';

  const PLUGIN_ID = 'excel-paste';
  const BRIDGE_APP = 'excel-bridge';
  // The plugin updates through CardMirror; the helper does not. A helper left
  // behind by an earlier install silently ignores anything it predates, so a
  // new setting appears to do nothing at all. Check, and say so once.
  const MIN_HELPER = '1.1.2';
  let staleHelperReported = false;

  // The kinds CardMirror's extractSelection hands back, in document order:
  // heading containers, then the two things that hang off a card.
  const ALL_KINDS = ['pocket', 'hat', 'block', 'tag', 'analytic', 'undertag', 'cite'];
  const KIND_FILTERS = {
    'Everything selected': null,
    'Taglines and analytics': ['tag', 'analytic'],
    'Analytics only': ['analytic'],
    'Undertags only': ['undertag'],
    'Cites only': ['cite']
  };
  const ADVANCE = {
    'Down one row': 'down',
    'Right one column': 'right',
    'Stay put': 'none'
  };
  // What to do when nothing is highlighted. CardMirror's own answer is broad:
  // with a collapsed cursor, extractSelection walks up to the enclosing
  // heading and returns everything under it — for a cursor in a card that is
  // the whole card (tagline AND cite AND undertag), and under a bare block
  // heading it is every card in the block. Right for a bulk export, wrong for
  // a plugin whose promise is one keystroke, one tagline, one cell.
  const CURSOR_MODES = {
    'Just the line the cursor is in': 'line',
    'The whole card or section': 'section',
    'Nothing, unless I highlight it': 'none'
  };
  const INHERIT = {
    'Match the cells around it': 'smart',
    'Always copy the previous cell': 'always',
    'Leave it as Excel has it': 'off'
  };

  let api = null;
  // Holding the key down would otherwise queue a write per repeat and march
  // the active cell down the sheet. This also stops the extra-shortcut
  // listener and CardMirror's own keymap from both acting on one press: the
  // flag is set synchronously, before either can await anything.
  let inFlight = false;

  // ------------------------------------------------------------- settings

  // CardMirror keeps plugin settings in localStorage under `plugin:<id>`,
  // nested in that object under `__settings`. Reading them directly is the
  // only way to know the configured shortcut before a command has run and
  // handed over an api.
  const STORE_KEY = 'plugin:' + PLUGIN_ID;

  function storedSettings() {
    try {
      const all = JSON.parse(localStorage.getItem(STORE_KEY) || '{}');
      const bag = all && all.__settings;
      return bag && typeof bag === 'object' && !Array.isArray(bag) ? bag : {};
    } catch (_) {
      return {};
    }
  }

  function setting(key, fallback) {
    try {
      const v = api && api.settings ? api.settings.get(key) : undefined;
      if (v !== undefined) return v;
    } catch (_) {}
    const stored = storedSettings()[key];
    return stored === undefined ? fallback : stored;
  }

  const bool = (key, fallback) => setting(key, fallback) !== false;
  const settingNumber = (key, fallback) => {
    const raw = setting(key, fallback);
    const n = typeof raw === 'number' ? raw : Number(raw);
    return Number.isFinite(n) && n >= 0 ? Math.floor(n) : fallback;
  };
  const choice = (key, map, fallback) => {
    const v = setting(key, null);
    return v != null && Object.prototype.hasOwnProperty.call(map, v) ? map[v] : map[fallback];
  };

  function domToast(msg) {
    let host = document.getElementById('excel-paste-toast');
    if (!host) {
      host = document.createElement('div');
      host.id = 'excel-paste-toast';
      host.style.cssText =
        'position:fixed;bottom:18px;left:50%;transform:translateX(-50%);z-index:99999;' +
        'background:#232323;color:#fff;padding:8px 14px;border-radius:6px;font-size:13px;' +
        'max-width:70vw;box-shadow:0 2px 10px rgba(0,0,0,.35);pointer-events:none;' +
        'transition:opacity .25s';
      document.body.appendChild(host);
    }
    host.textContent = String(msg);
    host.style.opacity = '1';
    clearTimeout(host._hide);
    host._hide = setTimeout(() => {
      host.style.opacity = '0';
    }, 4000);
  }

  function toast(msg) {
    try {
      if (api && api.showToast) {
        api.showToast(String(msg));
        return;
      }
    } catch (_) {}
    console.log('[Excel Paste]', msg);
  }

  // ------------------------------------------------------------- dialogs

  const OVERLAY_ID = 'excel-paste-overlay';

  function closeOverlay() {
    const old = document.getElementById(OVERLAY_ID);
    if (old) old.remove();
  }

  function buildOverlay() {
    closeOverlay();
    const overlay = document.createElement('div');
    overlay.id = OVERLAY_ID;
    overlay.style.cssText =
      'position:fixed;inset:0;z-index:99998;background:rgba(0,0,0,.32);display:flex;' +
      'align-items:center;justify-content:center';
    const dialog = document.createElement('div');
    dialog.style.cssText =
      'width:min(460px,calc(100vw - 32px));background:var(--pmd-c-bg,#fff);color:var(--pmd-c-text,#111);' +
      'border:1px solid var(--pmd-c-border,#bbb);border-radius:10px;box-shadow:0 16px 50px rgba(0,0,0,.28);' +
      'padding:18px;font:14px system-ui,sans-serif';
    overlay.appendChild(dialog);
    return { overlay, dialog };
  }

  function heading(text) {
    const h = document.createElement('div');
    h.style.cssText = 'font-size:17px;font-weight:600;margin-bottom:8px';
    h.textContent = text;
    return h;
  }

  function paragraph(text) {
    const p = document.createElement('div');
    p.style.cssText = 'font-size:13px;line-height:1.5;opacity:.85;margin-bottom:12px;white-space:pre-wrap';
    p.textContent = text;
    return p;
  }

  function button(label, primary) {
    const b = document.createElement('button');
    b.type = 'button';
    b.textContent = label;
    b.style.cssText =
      'padding:8px 14px;border-radius:6px;border:1px solid var(--pmd-c-border,#aaa);cursor:pointer;' +
      'background:transparent;color:inherit' + (primary ? ';font-weight:600' : '');
    return b;
  }

  function confirmDialog(title, message, confirmLabel) {
    const { overlay, dialog } = buildOverlay();
    return new Promise((resolve) => {
      dialog.appendChild(heading(title));
      dialog.appendChild(paragraph(message));
      const actions = document.createElement('div');
      actions.style.cssText = 'display:flex;justify-content:flex-end;gap:8px';
      const no = button('Cancel', false);
      const yes = button(confirmLabel, true);
      const finish = (v) => {
        overlay.remove();
        resolve(v);
      };
      no.addEventListener('click', () => finish(false));
      yes.addEventListener('click', () => finish(true));
      actions.append(no, yes);
      dialog.appendChild(actions);
      overlay.addEventListener('mousedown', (e) => {
        if (e.target === overlay) finish(false);
      });
      document.body.appendChild(overlay);
      yes.focus();
    });
  }

  function noticeDialog(title, message, command) {
    const { overlay, dialog } = buildOverlay();
    dialog.appendChild(heading(title));
    dialog.appendChild(paragraph(message));

    if (command) {
      const code = document.createElement('div');
      code.textContent = command;
      code.style.cssText =
        'font:12px ui-monospace,SFMono-Regular,Menlo,monospace;padding:9px 10px;margin-bottom:12px;' +
        'border:1px solid var(--pmd-c-border,#ccc);border-radius:6px;user-select:all;overflow-x:auto;' +
        'white-space:nowrap';
      dialog.appendChild(code);
    }

    const actions = document.createElement('div');
    actions.style.cssText = 'display:flex;justify-content:flex-end;gap:8px';
    if (command) {
      const copy = button('Copy command', false);
      copy.addEventListener('click', () => {
        try {
          navigator.clipboard.writeText(command);
          copy.textContent = 'Copied';
        } catch (_) {
          copy.textContent = 'Select it by hand';
        }
      });
      actions.appendChild(copy);
    }
    const done = button('Close', true);
    done.addEventListener('click', () => overlay.remove());
    actions.appendChild(done);
    dialog.appendChild(actions);
    overlay.addEventListener('mousedown', (e) => {
      if (e.target === overlay) overlay.remove();
    });
    document.body.appendChild(overlay);
    done.focus();
  }

  function showSetup() {
    noticeDialog(
      'The Excel helper is not running',
      'Excel has no way to accept text from another app on its own, so this plugin ships a ' +
        'small background helper that does the AppleScript write for it.\n\n' +
        'Download excel_bridge.py from the plugin repository, then run this once in Terminal:',
      'python3 ~/Downloads/excel_bridge.py --install-agent'
    );
  }

  function showPermission() {
    noticeDialog(
      'macOS blocked the write',
      'The helper is running, but macOS has not given it permission to control Microsoft Excel.\n\n' +
        'Open System Settings → Privacy & Security → Automation, find the entry for Python (or ' +
        'Excel Bridge), and switch on Microsoft Excel. If no entry is there yet, send once more — ' +
        'the prompt appears the first time a write is attempted, and dismissing it counts as a no.'
    );
  }

  // --------------------------------------------------------- cold start

  // A command run is the only thing CardMirror hands an api to. The extra
  // shortcut below can fire before that has ever happened, so stand in a
  // shim over the preload bridge the real api is itself a thin wrapper on.
  function fallbackApi() {
    const host = window.electronAPI || null;
    return {
      async flowPost(appId, route, body) {
        return host && host.flowPost
          ? await host.flowPost(appId, route, body)
          : { ok: false, error: 'unsupported' };
      },
      showToast: domToast,
      settings: { get: (k) => storedSettings()[k] }
    };
  }

  function ensureApi() {
    if (!api) api = fallbackApi();
    return api;
  }

  // The shim has no extractSelection — that needs the editor view, which is
  // private. These are the classes CardMirror's schema renders those nodes
  // with, so the cursor-in-a-tagline case still works on a cold start.
  // Climbing out of one of these means the cursor was NOT sitting in a
  // container line — body text is inside a card, and a card follows a block
  // heading rather than living inside it. Without this the climb escapes the
  // card and reports the heading above it, so a cursor parked in card text
  // would paste "Contention 1".
  const STOP_CLASSES = ['pmd-card-body', 'pmd-card', 'pmd-analytic-unit', 'pmd-table'];

  const NODE_CLASSES = {
    'pmd-tag': 'tag',
    'pmd-analytic': 'analytic',
    'pmd-undertag': 'undertag',
    'pmd-cite-para': 'cite',
    'pmd-pocket': 'pocket',
    'pmd-hat': 'hat',
    'pmd-block': 'block'
  };

  function domExtract() {
    let sel;
    try {
      sel = window.getSelection && window.getSelection();
    } catch (_) {
      return null;
    }
    if (!sel || !sel.anchorNode) return null;
    if (!sel.isCollapsed) return null; // a highlight is handled as plain text
    let node = sel.anchorNode;
    if (node.nodeType === 3) node = node.parentElement;
    for (let hops = 0; node && hops < 12; hops++, node = node.parentElement) {
      const list = node.classList;
      if (!list) continue;
      for (const cls in NODE_CLASSES) {
        if (list.contains(cls)) {
          const text = normalise(node.textContent);
          if (!text) return null;
          return { ok: true, items: [{ kind: NODE_CLASSES[cls], text: text, source: {} }] };
        }
      }
      for (let i = 0; i < STOP_CLASSES.length; i++) {
        if (list.contains(STOP_CLASSES[i])) return null;
      }
    }
    return null;
  }

  // ------------------------------------------------------- what to send

  function olderThan(have, want) {
    const a = String(have || '0').split('.').map((n) => parseInt(n, 10) || 0);
    const b = String(want).split('.').map((n) => parseInt(n, 10) || 0);
    for (let i = 0; i < Math.max(a.length, b.length); i++) {
      const x = a[i] || 0;
      const y = b[i] || 0;
      if (x !== y) return x < y;
    }
    return false;
  }

  function checkHelperVersion(version) {
    if (staleHelperReported || !olderThan(version, MIN_HELPER)) return;
    staleHelperReported = true;
    noticeDialog(
      'The Excel helper is out of date',
      'The plugin updated but the helper did not, so anything newer than it is quietly ignored. ' +
        'Yours reports ' +
        (version || 'no version at all') +
        ', and this needs ' +
        MIN_HELPER +
        ' or later.\n\nRun this once in Terminal, then try again:',
      'curl -fsSL https://github.com/SahithMangu/CardMirror-2-Excel-Paste/releases/latest/download/excel_bridge.py -o /tmp/excel_bridge.py && python3 /tmp/excel_bridge.py --install-agent'
    );
  }

  function normalise(text) {
    return String(text == null ? '' : text)
      .replace(/\s+/g, ' ')
      .trim();
  }

  function plainSelection() {
    try {
      const sel = window.getSelection && window.getSelection();
      return sel ? normalise(sel.toString()) : '';
    } catch (_) {
      return '';
    }
  }

  function isCollapsed() {
    try {
      const sel = window.getSelection && window.getSelection();
      if (!sel) return true;
      if (typeof sel.isCollapsed === 'boolean') return sel.isCollapsed;
      return !normalise(sel.toString());
    } catch (_) {
      return true;
    }
  }

  function filterItems(items) {
    const wanted = choice('include', KIND_FILTERS, 'Everything selected');
    const kept = wanted ? items.filter((i) => wanted.indexOf(i.kind) !== -1) : items;
    if (!kept.length) {
      const kinds = [];
      items.forEach((i) => {
        if (kinds.indexOf(i.kind) === -1 && ALL_KINDS.indexOf(i.kind) !== -1) kinds.push(i.kind);
      });
      return {
        error: 'filtered-out',
        detail:
          'The selection holds ' +
          (kinds.join(', ') || 'nothing') +
          ', and this plugin is set to send ' +
          String(setting('include', 'Everything selected')).toLowerCase() +
          '.'
      };
    }
    const cells = kept.map((i) => normalise(i.text)).filter(Boolean);
    return cells.length ? { cells: cells } : { error: 'empty-selection' };
  }

  // extractSelection only reports containers — taglines, analytics, undertags,
  // cites. Highlight a sentence inside card body text and it comes back empty,
  // which is exactly when the raw-text fallback earns its keep.
  function collect() {
    const collapsed = isCollapsed();

    // Decide the no-highlight case here rather than inheriting CardMirror's
    // section-wide answer by default.
    if (collapsed) {
      const mode = choice('cursorMode', CURSOR_MODES, 'Just the line the cursor is in');
      if (mode === 'none') return { error: 'cursor-off' };
      if (mode === 'line') {
        const one = domExtract();
        if (!one) return { error: 'cursor-not-on-a-line' };
        return filterItems(one.items);
      }
      // 'section' falls through to CardMirror's own behaviour.
    }

    let extracted = null;
    try {
      if (api && typeof api.extractSelection === 'function') extracted = api.extractSelection();
    } catch (_) {}
    // No api yet (the extra shortcut fired before any command ran): read the DOM.
    if ((!extracted || !extracted.ok) && collapsed) {
      const viaDom = domExtract();
      if (viaDom) extracted = viaDom;
    }

    if (extracted && extracted.ok && Array.isArray(extracted.items) && extracted.items.length) {
      return filterItems(extracted.items);
    }

    if (bool('plainTextFallback', true)) {
      const raw = plainSelection();
      if (raw) return { cells: [raw], plain: true };
    }

    return { error: (extracted && extracted.error) || 'empty-selection' };
  }

  // -------------------------------------------------------------- sending

  function describe(result) {
    const where = result.cell
      ? result.cell + (result.workbook ? ' — ' + result.workbook : '')
      : result.workbook || 'Excel';
    const n = result.written || 0;
    return (n > 1 ? 'Sent ' + n + ' cells to ' : 'Sent to ') + where;
  }

  function nothingToSend(error) {
    switch (error) {
      case 'cursor-off':
        return 'Nothing highlighted, and this plugin is set to paste only what you highlight.';
      case 'cursor-not-on-a-line':
        return 'The cursor is not in a tagline, analytic, undertag or cite. Put it in one, or highlight the text you want.';
      case 'no-heading-at-cursor':
        return 'Put the cursor in a tagline, or highlight the text you want.';
      default:
        return 'Nothing selected.';
    }
  }

  function explain(error, result) {
    switch (error) {
      case 'excel-not-open':
        return 'Excel is not open.';
      case 'no-workbook':
        return 'Excel is open but has no workbook.';
      case 'multiple-workbooks':
        return (
          (result.count || 'Several') +
          ' workbooks are open, and this plugin is set to refuse when there is more than one.'
        );
      case 'cell-busy':
        return (
          'Excel did not answer. Three things cause that: a macOS permission dialog waiting ' +
          'for a click, a cell open for editing in Excel (press Return or Escape there), or an ' +
          'Excel that launched a moment ago and is not listening yet.'
        );
      case 'not-a-sheet':
        return 'The front Excel window is not a worksheet, so it has no active cell.';
      case 'excel-refused':
        return 'Excel refused the write. A protected sheet or a merged cell will do that.';
      case 'no-cells':
        return 'Nothing to send.';
      case 'too-many-cells':
        return 'That selection is too large to send in one keystroke (limit ' + result.limit + ').';
      case 'no-osascript':
        return 'The helper cannot find osascript, so it cannot reach Excel.';
      case 'applescript':
        return 'AppleScript error: ' + (result.detail || 'unknown');
      default:
        return 'Excel Paste failed: ' + error;
    }
  }

  async function post(cells, force) {
    return api.flowPost(BRIDGE_APP, '/insert', {
      cells: cells,
      advance: choice('advance', ADVANCE, 'Down one row'),
      gap: settingNumber('gapRows', 1),
      inheritFormat: choice('inheritFormat', INHERIT, 'Match the cells around it'),
      force: !!force,
      singleWorkbookOnly: setting('singleWorkbookOnly', false) === true,
      guardFormulas: bool('guardFormulas', true)
    });
  }

  async function send(force) {
    if (inFlight) return;
    inFlight = true;
    try {
      const picked = collect();
      if (picked.error) {
        toast(picked.detail || nothingToSend(picked.error));
        return;
      }

      let res = await post(picked.cells, force || !bool('confirmOverwrite', true));
      if (!res || !res.ok) {
        const err = (res && res.error) || 'unknown';
        if (err === 'app-not-running' || err === 'no-such-app') showSetup();
        else if (err === 'timeout') toast('The Excel helper did not answer in time.');
        else if (err === 'unsupported') toast('This build of CardMirror has no plugin bridge.');
        else toast('Bridge error: ' + err);
        return;
      }

      let body = res.body || {};
      if (!body.ok && body.error === 'needs-confirm') {
        const go = await confirmDialog(
          'That cell is not empty',
          (body.cell || 'The active cell') +
            (body.workbook ? ' in ' + body.workbook : '') +
            ' already has something in it. Replace it?',
          'Replace'
        );
        if (!go) return;
        res = await post(picked.cells, true);
        if (!res || !res.ok) {
          toast('Bridge error: ' + ((res && res.error) || 'unknown'));
          return;
        }
        body = res.body || {};
      }

      if (!body.ok) {
        if (body.error === 'not-permitted') showPermission();
        else toast(explain(body.error, body));
        checkHelperVersion(body.version);
        return;
      }

      checkHelperVersion(body.version);

      // The format copy is best-effort by design — a failure still wrote the
      // text, so it must not interrupt. It should not vanish either.
      if (body.format && String(body.format).indexOf('failed') === 0) {
        console.warn('[Excel Paste] could not copy the column formatting (' + body.format + ')');
      }

      if (!bool('quiet', false)) {
        let msg = describe(body);
        if (picked.plain) msg += ' (as plain text)';
        if (body.truncated) msg += ' — ' + body.truncated + ' trimmed to fit a cell';
        toast(msg);
      }
    } finally {
      inFlight = false;
    }
  }

  async function status() {
    const res = await api.flowPost(BRIDGE_APP, '/status', {});
    if (!res || !res.ok) {
      const err = (res && res.error) || 'unknown';
      if (err === 'app-not-running' || err === 'no-such-app') showSetup();
      else toast('Bridge error: ' + err);
      return;
    }
    const body = res.body || {};
    if (!body.excelRunning) {
      toast('Helper is running. Excel is not open.');
      return;
    }
    if (!body.ok) {
      if (body.error === 'not-permitted') showPermission();
      else toast(explain(body.error, body));
      return;
    }
    if (!body.workbooks) {
      toast('Excel is open with no workbook.');
      return;
    }
    toast(
      'Next send lands in ' +
        (body.activeCell || 'the active cell') +
        ' — ' +
        (body.activeWorkbook || 'the active workbook') +
        (body.workbooks > 1 ? ' (' + body.workbooks + ' open)' : '')
    );
  }

  // ------------------------------------------------------- extra shortcut

  // CardMirror's own Settings > Keybindings is the proper home for this, and
  // the command ships a default it binds there. But its key recorder folds
  // Control and Command into one "Mod" modifier, so some combinations cannot
  // be expressed through that UI at all. This listener is the escape hatch:
  // whatever is typed into the plugin's own shortcut setting, handled here.
  const IS_MAC = typeof navigator !== 'undefined' && /mac/i.test(navigator.platform || '');

  function parseCombo(text) {
    const raw = String(text == null ? '' : text).trim();
    if (!raw) return null;
    const parts = raw.split(/[-+]/).map((x) => x.trim()).filter(Boolean);
    if (parts.length < 1) return null;
    const combo = { key: parts.pop().toLowerCase(), mod: false, ctrl: false, alt: false, shift: false };
    for (const part of parts) {
      const p = part.toLowerCase();
      if (p === 'mod' || p === 'cmd' || p === 'command' || p === 'meta' || p === 'super') combo.mod = true;
      else if (p === 'ctrl' || p === 'control') combo.ctrl = true;
      else if (p === 'alt' || p === 'option' || p === 'opt') combo.alt = true;
      else if (p === 'shift') combo.shift = true;
      else return null; // an unrecognised modifier is a typo, not a shortcut
    }
    return combo.key ? combo : null;
  }

  function comboMatches(e, combo) {
    const needMeta = IS_MAC ? combo.mod : false;
    const needCtrl = combo.ctrl || (!IS_MAC && combo.mod);
    if (!!e.metaKey !== needMeta) return false;
    if (!!e.ctrlKey !== needCtrl) return false;
    if (!!e.altKey !== combo.alt) return false;
    if (!!e.shiftKey !== combo.shift) return false;
    if (String(e.key || '').toLowerCase() === combo.key) return true;
    // Option plus a letter produces a symbol on macOS — Option+X arrives as
    // "≈" — so compare the physical key as well.
    const code = String(e.code || '');
    let base = '';
    if (/^Key[A-Z]$/.test(code)) base = code.slice(3).toLowerCase();
    else if (/^Digit[0-9]$/.test(code)) base = code.slice(5);
    else if (/^F[0-9]{1,2}$/.test(code)) base = code.toLowerCase();
    return base !== '' && base === combo.key;
  }

  function onKeyDown(e) {
    // This runs on every keystroke in the app, so get out cheaply: any
    // shortcut worth binding carries a modifier or is a function key.
    if (!e.metaKey && !e.ctrlKey && !e.altKey && !/^F[0-9]{1,2}$/.test(String(e.key || ''))) return;
    const combo = parseCombo(setting('hotkey', ''));
    if (!combo || !comboMatches(e, combo)) return;
    e.preventDefault();
    e.stopPropagation();
    ensureApi();
    // send() guards itself against a double fire, so this landing alongside
    // CardMirror's own binding for the same keys writes one cell, not two.
    send(false);
  }

  // --------------------------------------------------------- registration

  const def = {
    id: PLUGIN_ID,
    name: 'Excel Paste',
    apiVersion: 1,
    settings: [
      {
        key: 'hotkey',
        label: 'Extra keyboard shortcut',
        type: 'text',
        default: '',
        description:
          'The shortcut normally lives in Settings \u2192 Keybindings, where this command ships ' +
          'as Cmd+Option+X. Use this box only if you want a second one, or one that the key ' +
          'recorder cannot capture \u2014 it treats Control and Command as the same modifier, so ' +
          'Control-based combinations can only be set here. Write it with dashes: Mod-Alt-x ' +
          '(Mod is Command), Ctrl-Alt-x, Cmd-Shift-e, F13. Leave it empty for none.'
      },
      {
        key: 'include',
        label: 'What to send',
        type: 'select',
        options: Object.keys(KIND_FILTERS),
        default: 'Everything selected',
        description:
          'Filters the selection by kind before it goes over. "Everything selected" sends ' +
          'taglines, analytics, undertags and cites in document order.'
      },
      {
        key: 'cursorMode',
        label: 'When nothing is highlighted',
        type: 'select',
        options: Object.keys(CURSOR_MODES),
        default: 'Just the line the cursor is in',
        description:
          'With nothing highlighted, CardMirror reports everything under the nearest heading \u2014 ' +
          'for a cursor anywhere in a card that is the tagline and the cite and the undertag, and ' +
          'under a block heading it is every card in the block. The default here narrows that to ' +
          'the one line the cursor is actually sitting in. Choose the whole card or section if you ' +
          'want the broad behaviour, or nothing at all if a paste should always follow a highlight.'
      },
      {
        key: 'advance',
        label: 'After writing, move the Excel cursor',
        type: 'select',
        options: Object.keys(ADVANCE),
        default: 'Down one row',
        description:
          'Where the active cell ends up, so the next keystroke lands in the next cell instead ' +
          'of over the last one.'
      },
      {
        key: 'gapRows',
        label: 'Blank rows left between pastes',
        type: 'number',
        default: 1,
        description:
          'Everything sent by one press goes on consecutive rows with nothing between it. This is ' +
          'the gap left in front of the next press, so separate pastes stay visually separate. ' +
          'Nothing is added in front of the first paste into an empty area, and a cursor you have ' +
          'parked somewhere untouched is written to where it stands. Set it to 0 for no gap. When ' +
          'the cursor advances right instead of down, this is blank columns.'
      },
      {
        key: 'inheritFormat',
        label: 'Formatting of an empty cell',
        type: 'select',
        options: Object.keys(INHERIT),
        default: 'Match the cells around it',
        description:
          'An empty cell has no formatting of its own, so text written into one arrives in ' +
          'Excel\u2019s blank default rather than the column\u2019s font. This copies the ' +
          'formatting of the cells already there. "Match the cells around it" only does so once ' +
          'the two cells before it agree, which keeps a bold header row from being copied onto ' +
          'the first entry underneath it. Cells that already have content keep their own ' +
          'formatting either way.'
      },
      {
        key: 'confirmOverwrite',
        label: 'Ask before replacing a cell that has something in it',
        type: 'boolean',
        default: true,
        description: 'Checked against the first target cell only, the way Verbatim does it.'
      },
      {
        key: 'singleWorkbookOnly',
        label: 'Refuse to send when more than one workbook is open',
        type: 'boolean',
        default: false,
        description:
          'Off by default: Excel remembers the cell you last clicked in the workbook you last ' +
          'used, so the send lands where you left it even with several open. Turn this on if ' +
          'you would rather be stopped than guess.'
      },
      {
        key: 'guardFormulas',
        label: 'Send text starting with = + - @ as text',
        type: 'boolean',
        default: true,
        description:
          'A tagline that opens with a dash is prose, but Excel reads it as a formula and ' +
          'rejects the write. Turn this off if you want to send real formulas.'
      },
      {
        key: 'plainTextFallback',
        label: 'Fall back to the raw highlighted text',
        type: 'boolean',
        default: true,
        description:
          'CardMirror only reports whole taglines, analytics, undertags and cites. With this ' +
          'on, highlighting a sentence inside card body text sends that sentence instead of ' +
          'reporting an empty selection.'
      },
      {
        key: 'quiet',
        label: 'No confirmation message on a successful send',
        type: 'boolean',
        default: false,
        description: 'Errors are still reported.'
      }
    ],
    commands: [
      {
        id: PLUGIN_ID + '.send',
        label: 'Excel: Paste Selection',
        keywords: ['excel', 'send', 'cell', 'spreadsheet', 'tagline', 'analytic', 'undertag', 'xlsx'],
        defaultKey: 'Mod-Alt-x',
        run: async (given) => {
          api = given;
          await send(false);
        }
      },
      {
        id: PLUGIN_ID + '.replace',
        label: 'Excel: Paste Selection, Replacing The Cell',
        keywords: ['excel', 'send', 'replace', 'overwrite', 'cell'],
        defaultKey: '',
        run: async (given) => {
          api = given;
          await send(true);
        }
      },
      {
        id: PLUGIN_ID + '.status',
        label: 'Excel: Where Am I Sending?',
        keywords: ['excel', 'status', 'active cell', 'workbook', 'where'],
        defaultKey: '',
        run: async (given) => {
          api = given;
          await status();
        }
      },
      {
        id: PLUGIN_ID + '.setup',
        label: 'Excel: Helper Setup',
        keywords: ['excel', 'setup', 'install', 'helper', 'bridge', 'permission'],
        defaultKey: '',
        run: async (given) => {
          api = given;
          const res = await api.flowPost(BRIDGE_APP, '/ping', {});
          if (res && res.ok) {
            noticeDialog(
              'The Excel helper is running',
              'Version ' +
                ((res.body && res.body.version) || 'unknown') +
                '.\n\nPut the cursor in a tagline (or highlight any text), then press the key ' +
                'bound to "Excel: Paste Selection" — Ctrl+Option+X unless you have changed it in ' +
                'Settings → Keybindings. The text lands in whatever cell you last clicked in ' +
                'Excel, in that file’s own formatting.\n\nTo remove the helper:',
              'python3 ~/Library/Application\\ Support/excel-bridge/excel_bridge.py --uninstall-agent'
            );
          } else {
            showSetup();
          }
        }
      }
    ]
  };

  try {
    window.__registerCardMirrorPlugin?.(def);
  } catch (e) {
    console.error('[Excel Paste] registration failed', e);
  }

  try {
    document.addEventListener('keydown', onKeyDown, true);
  } catch (e) {
    console.error('[Excel Paste] could not install the extra shortcut', e);
  }
})();
