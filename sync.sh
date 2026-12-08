#!/usr/bin/env bash
# Push / pull helper for the Nagwa Session Builder repo (macOS / Linux).
#   ./sync.sh init                   first time only: set the update links + first push
#   ./sync.sh status                 what is in the repo and what GitHub has
#   ./sync.sh pull                   bring the latest version from GitHub
#   ./sync.sh push [folder]          publish the scripts: by default the ones in THIS folder (edited in place); or take the newest from [folder]
#   ./sync.sh push --force           publish even if the version number did not go up
# Run it from inside the cloned repo folder. Colleagues get the update automatically (Tampermonkey checks @updateURL).
set -euo pipefail
cd "$(dirname "$0")"
MAIN="nagwa-session-builder.user.js"; BRIDGE="nagwa-session-builder-bridge.user.js"
say() { printf '%s\n' "$*"; }
die() { printf 'ERROR: %s\n' "$*" >&2; exit 1; }
git rev-parse --is-inside-work-tree >/dev/null 2>&1 || die "this folder is not a git repo - run 'git clone <repo-url>' first and put sync.sh inside it"
BRANCH="$(git symbolic-ref --short HEAD 2>/dev/null || echo main)"
ORIGIN="$(git remote get-url origin 2>/dev/null || true)"
[ -n "$ORIGIN" ] || die "no 'origin' remote - run: git remote add origin <repo-url>"
# https://github.com/OWNER/REPO(.git)  or  git@github.com:OWNER/REPO(.git)
SLUG="$(printf '%s' "$ORIGIN" | sed -E 's#^(git@github\.com:|https?://([^@/]+@)?github\.com/)##; s#\.git$##')"
RAW="https://raw.githubusercontent.com/$SLUG/$BRANCH"
ver() { [ -f "$1" ] && sed -n 's#^// @version[[:space:]]*##p' "$1" | head -1 | tr -d '[:space:]' || true; }
# is version $1 greater than $2 ? (dotted numbers)
gt() { [ "$1" != "$2" ] && [ "$(printf '%s\n%s\n' "$1" "$2" | sort -V | tail -1)" = "$1" ]; }
newest() { # newest file in $1 matching the glob(s) after it, excluding names containing "bridge" when $EXCL=1
  local dir="$1"; shift; local best="" f
  for f in "$@"; do [ -f "$f" ] || continue; case "$f" in *bridge*) [ "${EXCL:-0}" = 1 ] && continue;; esac
    if [ -z "$best" ] || [ "$f" -nt "$best" ]; then best="$f"; fi; done
  printf '%s' "$best"
}
patch_hdr() { # $1 = file in the repo: set @updateURL / @downloadURL to this repo
  sed -i.bak -E '/^\/\/ @(updateURL|downloadURL)/d' "$1"
  sed -i.bak -E "s#^(// @version[[:space:]].*)#\1\n// @updateURL    $RAW/$1\n// @downloadURL  $RAW/$1#" "$1"; rm -f "$1.bak"
}
cmd="${1:-status}"; shift || true
case "$cmd" in
  status)
    git fetch origin "$BRANCH" -q 2>/dev/null || say "(could not reach GitHub - check the internet / login)"
    say "repo:    $SLUG  (branch $BRANCH)"
    say "main:    v$(ver "$MAIN")   bridge: v$(ver "$BRIDGE")"
    git status -sb | head -5
    say "colleagues install from:"; say "  $RAW/$MAIN"; say "  $RAW/$BRIDGE" ;;
  init)  # first time only: set the update links in the two scripts, commit everything and push
    for f in "$MAIN" "$BRIDGE"; do [ -f "$f" ] || die "$f is missing in this folder"; patch_hdr "$f"; done
    git add -A; git diff --cached --quiet || git commit -q -m "First version: main v$(ver "$MAIN"), bridge v$(ver "$BRIDGE")"
    git push -u origin "$BRANCH"
    say ""; say "PUBLISHED. Install links for everyone (open in Chrome):"; say "  $RAW/$MAIN"; say "  $RAW/$BRIDGE" ;;
  pull)
    git pull --rebase --autostash origin "$BRANCH"
    say "OK - now: main v$(ver "$MAIN"), bridge v$(ver "$BRIDGE")" ;;
  push)
    FORCE=0; SRC="."
    for a in "$@"; do case "$a" in --force) FORCE=1;; *) SRC="$a";; esac; done
    [ -d "$SRC" ] || die "folder not found: $SRC"
    git pull --rebase --autostash origin "$BRANCH" >/dev/null 2>&1 || say "(note: could not pull first - continuing)"
    m="$(EXCL=1 newest "$SRC" "$SRC"/nagwa-session-builder*.user.js)"; b="$(newest "$SRC" "$SRC"/*bridge*.user.js)"
    [ -n "$m" ] || [ -n "$b" ] || die "no nagwa-session-builder*.user.js found in $SRC"
    changed=0
    publish() { # src dest
      local s="$1" d="$2"; [ -n "$s" ] || return 0
      head -c 300 "$s" | grep -q '==UserScript==' || die "$s is not a userscript"
      local nv ov same=0; [ "$s" -ef "$d" ] && same=1
      nv="$(ver "$s")"
      if [ "$same" = 1 ]; then ov="$(git show "HEAD:$d" 2>/dev/null | sed -n 's#^// @version[[:space:]]*##p' | head -1 | tr -d '[:space:]' || true)"; else ov="$(ver "$d")"; fi
      [ -n "$nv" ] || die "no // @version line in $s"
      if [ -n "$ov" ] && ! gt "$nv" "$ov" && [ "$FORCE" != 1 ]; then say "skip $d: file has v$nv, repo already has v$ov (raise // @version, or use --force)"; return 0; fi
      if command -v node >/dev/null 2>&1; then node --check "$s" 2>/dev/null || die "syntax error in $s - not published"; fi
      [ "$same" = 1 ] || cp "$s" "$d"
      patch_hdr "$d" # point the auto-update at this repo
      say "ready: $d v$nv  (from $s)"; changed=1
    }
    publish "$m" "$MAIN"; publish "$b" "$BRIDGE"
    [ "$changed" = 1 ] || { say "nothing to publish."; exit 0; }
    git add -A
    git diff --cached --quiet && { say "no changes compared with GitHub."; exit 0; }
    git commit -q -m "Release: main v$(ver "$MAIN"), bridge v$(ver "$BRIDGE")"
    git push origin "$BRANCH"
    say ""; say "PUBLISHED. Tampermonkey updates itself for everyone (it checks about once a day; they can also press 'Check for userscript updates')."
    say "First install for a new colleague - open these links in Chrome:"; say "  $RAW/$MAIN"; say "  $RAW/$BRIDGE" ;;
  *) die "unknown command '$cmd' (status | pull | push)" ;;
esac
