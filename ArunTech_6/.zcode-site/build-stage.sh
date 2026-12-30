#!/usr/bin/env bash
# Builds the ZCode Sites deploy stage for ArunTech (Next.js standalone).
# Run from anywhere:  bash .zcode-site/build-stage.sh
set -euo pipefail
ROOT="$(cd "$(dirname "${BASH_SOURCE[0]}")/.." && pwd)"
SRC="$ROOT/.next/standalone"
STAGE="$ROOT/.zcode-site/stage"

[ -f "$SRC/server.js" ] || { echo "ERROR: run 'npm run build' first ($SRC missing)"; exit 1; }

rm -rf "$STAGE"
mkdir -p "$STAGE"

# ── 1. Standalone server (already traced, linux-x64 native binaries) ──
cp "$SRC/server.js" "$STAGE/"
cp "$SRC/package.json" "$STAGE/"
cp -r "$SRC/.next" "$STAGE/.next"
cp -r "$SRC/node_modules" "$STAGE/node_modules"

# ── 2. Runtime data: database, uploads/generated files, fonts, static ──
mkdir -p "$STAGE/db"
cp "$ROOT/db/custom.db" "$STAGE/db/"
cp -r "$ROOT/db/approved-pdfs" "$STAGE/db/approved-pdfs"
cp -r "$ROOT/storage" "$STAGE/storage"
cp -r "$ROOT/assets" "$STAGE/assets"
cp -r "$ROOT/public" "$STAGE/public"
cp -r "$ROOT/prisma" "$STAGE/prisma"
mkdir -p "$STAGE/src"
cp -r "$ROOT/src/assets" "$STAGE/src/assets"
# NOTE: upload/ (52 MB reference material) and db/backups are intentionally
# excluded — not served by the app and keeps the package under the limits.

# ── 3. Replace symlinks with real files ──
# Next.js standalone creates symlinks like
#   .next/node_modules/@prisma/client-<hash> -> ../../../node_modules/@prisma/client
# The deploy packer deduplicates by realpath: it packs the symlinked tree
# under the stub path and then SKIPS the real node_modules tree, so the
# deployed app loses node_modules/@prisma/client and every Prisma query
# dies with "Cannot find module '@prisma/client/runtime/library.js'".
# Dereferencing makes both paths real files in the package.
find "$STAGE" -type l -print0 | while IFS= read -r -d '' link; do
  target="$(readlink -f "$link")" || { rm -f "$link"; continue; }
  if [ -e "$target" ]; then
    rm -f "$link"
    cp -rL "$target" "$link"
  else
    rm -f "$link"
  fi
done

# ── 4. start.sh ──
cp "$ROOT/.zcode-site/start.sh" "$STAGE/start.sh"

echo "Stage built:"
du -sh "$STAGE"
echo "files: $(find "$STAGE" -type f | wc -l)"
echo "files >25MB: $(find "$STAGE" -type f -size +25M | wc -l)"
