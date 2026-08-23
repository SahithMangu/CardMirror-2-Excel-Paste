#!/bin/bash
# Removes the Excel Paste helper completely.
#
#   ./uninstall.sh
#
# Nothing here needs an admin password: the helper only ever installs into
# your own home directory. The plugin itself is removed separately, in
# CardMirror: Settings > Plugins > Excel Paste > Uninstall.
set -uo pipefail

LABEL="com.excelbridge.helper"
PLIST="$HOME/Library/LaunchAgents/$LABEL.plist"
SUPPORT_DIR="$HOME/Library/Application Support/excel-bridge"
CONFIG_DIR="$HOME/.config/excel-bridge"
BRIDGE_DIR="$HOME/Library/Application Support/cardmirror-bridge"

step() { printf '\n\033[1m==> %s\033[0m\n' "$1"; }
gone() { printf '    removed %s\n' "$1"; }
skip() { printf '    not present: %s\n' "$1"; }

step "Stopping the helper"
launchctl bootout "gui/$(id -u)/$LABEL" 2>/dev/null \
  && printf '    stopped %s\n' "$LABEL" \
  || printf '    was not running\n'
launchctl unload "$PLIST" 2>/dev/null

step "Removing the LaunchAgent"
if [ -f "$PLIST" ]; then rm -f "$PLIST" && gone "$PLIST"; else skip "$PLIST"; fi

step "Removing the installed helper"
if [ -d "$SUPPORT_DIR" ]; then rm -rf "$SUPPORT_DIR" && gone "$SUPPORT_DIR"; else skip "$SUPPORT_DIR"; fi

step "Removing logs"
if [ -d "$CONFIG_DIR" ]; then rm -rf "$CONFIG_DIR" && gone "$CONFIG_DIR"; else skip "$CONFIG_DIR"; fi

step "Removing the bridge registration"
for f in "$BRIDGE_DIR/excel-bridge.json" "$BRIDGE_DIR/excel-bridge.session.json"; do
  if [ -f "$f" ]; then rm -f "$f" && gone "$f"; else skip "$f"; fi
done

printf '\n\033[1mDone.\033[0m Excel Paste'"'"'s helper is gone.\n'
printf 'macOS keeps its own record of the automation permission you granted.\n'
printf 'Clear it in System Settings > Privacy & Security > Automation if you want to.\n'
printf 'The plugin itself: CardMirror > Settings > Plugins > Excel Paste > Uninstall.\n\n'
