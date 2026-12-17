#!/usr/bin/env bash
# Pack all of data/raw into one archive to download: ___zip___/raw.xz
#
# The file is an xz-compressed tar holding a single raw/ folder. Unpack it with:
#     tar -xJf raw.xz
#
# Re-running replaces the archive, but only once the new one is complete and verified.
#
# Usage: scripts/compress_raw.sh [LEVEL]    xz level 0-9, default 6
#        XZ_THREADS=8 scripts/compress_raw.sh    use fewer than all CPU cores
set -euo pipefail

root="$(cd "$(dirname "${BASH_SOURCE[0]}")/.." && pwd)"
level="${1:-6}"
out="$root/___zip___/raw.xz"
partial="$out.part"

[[ "$level" =~ ^[0-9]$ ]] || { echo "LEVEL must be 0-9, got: $level" >&2; exit 2; }
[[ -d "$root/data/raw" ]] || { echo "Nothing to compress: $root/data/raw does not exist" >&2; exit 1; }

mkdir -p "$(dirname "$out")"
trap 'rm -f "$partial"' EXIT

files=$(find "$root/data/raw" ! -type d -printf . | wc -c)
echo "Compressing $files files, $(du -sh "$root/data/raw" | cut -f1), from data/raw ..."

# Fixed order and owner: the archive does not depend on, or reveal, the local user account.
tar -C "$root/data" --sort=name --owner=0 --group=0 --numeric-owner -cf - raw |
    xz -T "${XZ_THREADS:-0}" "-$level" > "$partial"

# Reading the whole archive back also checks xz's checksums.
echo "Verifying ..."
packed=$(tar -tJf "$partial" | grep -vc '/$')
[[ "$packed" == "$files" ]] || { echo "Archive has $packed files, expected $files" >&2; exit 1; }

mv -f "$partial" "$out"
echo "Done: ${out#"$root"/}, $(du -h "$out" | cut -f1), $packed files"
