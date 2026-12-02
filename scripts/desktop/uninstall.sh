#!/bin/bash
# Removes DATUM Desktop for this macOS user: stops it, removes the add-in from
# PowerPoint and Excel, the certificate and the login item, then deletes
# ~/Library/Application Support/DATUM.
case "$(uname -s)" in
  Darwin) DIR="$HOME/Library/Application Support/DATUM" ;;
  *) DIR="${XDG_DATA_HOME:-$HOME/.local/share}/datum" ;;
esac
if [ -x "$DIR/node/bin/node" ]; then "$DIR/node/bin/node" "$DIR/datum.mjs" uninstall >/dev/null; fi
rm -rf "$DIR"
echo "DATUM Desktop removed. Restart PowerPoint and Excel."
