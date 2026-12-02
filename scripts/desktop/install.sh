#!/bin/bash
# DATUM Desktop installer for macOS: per user, no admin rights.
#
# Run it from the unzipped folder (double-click install.command, or
# "bash install.sh" in Terminal), or online in Terminal:
#   curl -fsSL {BASE}install.sh | bash
#
# It copies DATUM to ~/Library/Application Support/DATUM, adds a private copy
# of Node.js (downloaded from nodejs.org and checked against its published
# SHA-256), then runs "datum install": trust the localhost certificate,
# register the add-in with PowerPoint and Excel, and start DATUM Desktop at
# login. Options are passed on, e.g.: bash install.sh --theme company-theme.json
set -euo pipefail

# Everything runs in main, so "curl | bash" reads the whole script before any
# step starts (a program reading stdin cannot swallow the rest of it).
main() {
  local BASE='{BASE}' DIR OS HERE TMP NODE
  case "$(uname -s)" in
    Darwin) DIR="$HOME/Library/Application Support/DATUM"; OS=darwin ;;
    Linux) DIR="${XDG_DATA_HOME:-$HOME/.local/share}/datum"; OS=linux ;;
    *) echo "DATUM Desktop supports macOS and Windows (use install.cmd there)."; exit 1 ;;
  esac
  echo "Installing DATUM Desktop {VERSION} for $USER"
  mkdir -p "$DIR"

  # 1. Program files: from this folder, or downloaded.
  HERE="$(cd "$(dirname "${BASH_SOURCE[0]:-$0}")" 2>/dev/null && pwd || true)"
  if [ ! -f "$HERE/datum.mjs" ]; then
    echo "Downloading DATUM..."
    TMP="$(mktemp -d)"
    curl -fsSL "${BASE}datum-desktop.zip" -o "$TMP/datum.zip"
    unzip -q "$TMP/datum.zip" -d "$TMP/pkg"
    HERE="$TMP/pkg"
  fi
  if [ "$HERE" != "$DIR" ]; then
    rm -rf "$DIR/addin"
    cp -R "$HERE/addin" "$HERE/datum.mjs" "$HERE/uninstall.sh" "$DIR/"
  fi

  # 2. Node.js runs DATUM Desktop: a private copy, so it keeps working whatever else is installed.
  NODE="$DIR/node/bin/node"
  if ! "$NODE" -e 'process.exit(Number(process.versions.node.split(".")[0]) < 20 ? 1 : 0)' 2>/dev/null; then
    local ARCH DIST LINE SUM FILE TMPN ACTUAL
    case "$(uname -m)" in arm64 | aarch64) ARCH=arm64 ;; *) ARCH=x64 ;; esac
    DIST=https://nodejs.org/dist/latest-v24.x
    echo "Downloading Node.js from nodejs.org..."
    LINE="$(curl -fsSL "$DIST/SHASUMS256.txt" | grep -E "  node-v[0-9.]+-$OS-$ARCH\.tar\.gz$" | head -1)"
    SUM="${LINE%% *}"
    FILE="${LINE##* }"
    TMPN="$(mktemp -d)"
    curl -fsSL "$DIST/$FILE" -o "$TMPN/$FILE"
    if command -v shasum >/dev/null; then ACTUAL="$(shasum -a 256 "$TMPN/$FILE")"; else ACTUAL="$(sha256sum "$TMPN/$FILE")"; fi
    if [ "${ACTUAL%% *}" != "$SUM" ]; then echo "The Node.js download is damaged (checksum mismatch). Please try again."; exit 1; fi
    mkdir -p "$DIR/node/bin"
    tar -xzf "$TMPN/$FILE" -C "$DIR/node/bin" --strip-components 2 "${FILE%.tar.gz}/bin/node"
    rm -rf "$TMPN"
  fi

  # 3. Certificate, PowerPoint and Excel add-in, start at login. Progress goes
  #    to the terminal; the JSON summary (for scripts) is dropped.
  if [ "$OS" = darwin ]; then
    echo "macOS may ask two things: your password (to trust the DATUM certificate),"
    echo "and whether Terminal may access data from other apps (to add DATUM to"
    echo "PowerPoint and Excel). Please allow both."
  fi
  "$NODE" "$DIR/datum.mjs" install "$@" >/dev/null
  echo
  echo "Done. Restart PowerPoint and Excel. The first time, open DATUM from Home > Add-ins"
  echo "(Developer Add-ins); after that it is on the Home tab."
  echo "To remove DATUM later: bash \"$DIR/uninstall.sh\""
}

main "$@"
