#!/usr/bin/env bash
# Tests this branch the way it will be after merging: the newest main merged in, in a throwaway
# worktree, then type checking, every test and the production build. Run it before opening or
# merging a pull request, so two branches that pass on their own cannot break main together.
#
#   npm run test:combined            # against origin/main
#   npm run test:combined -- release # against origin/release
set -euo pipefail
base="${1:-main}"
root="$(git rev-parse --show-toplevel)"
git -C "$root" fetch --no-tags --quiet origin "$base"
dir="$(mktemp -d "${TMPDIR:-/tmp}/meebi-combined.XXXXXX")"
git -C "$root" worktree add --quiet --detach "$dir" HEAD
cleanup() { git -C "$root" worktree remove --force "$dir" >/dev/null 2>&1 || rm -rf "$dir"; }
trap cleanup EXIT
cd "$dir"
if ! git -c user.name=combined -c user.email=combined@localhost merge --quiet --no-edit "origin/$base"; then
  echo "This branch does not merge cleanly with origin/$base. Merge it and resolve the conflicts first." >&2
  exit 1
fi
echo "Testing $(git -C "$root" rev-parse --short HEAD) merged with origin/$base ($(git rev-parse --short "origin/$base"))"
# the installed packages are reused when the merge did not change them
if [ -d "$root/node_modules" ] && cmp -s package-lock.json "$root/package-lock.json"; then ln -s "$root/node_modules" node_modules; else npm ci --no-audit --no-fund; fi
npm run typecheck
npm test -- --maxWorkers="${MAX_WORKERS:-4}"
npm run build
echo "The combined result passes: type checking, every test and the build."
