#!/bin/zsh
set -eu
cd "${0:A:h}/.."
export PATH="$PATH:/opt/homebrew/bin:/usr/local/bin"
# A Finder launch opens Terminal. Keep the window alive if that terminal closes.
trap '' HUP
exec /usr/bin/osascript -l JavaScript macOS/main.js
