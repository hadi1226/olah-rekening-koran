#!/usr/bin/env bash
# Pasang/perbarui skill "rekening-koran" ke OpenClaw (jalankan di Ubuntu/WSL).
#   bash /mnt/c/Users/User/Documents/PDFXtractor/olah-rekening-koran/openclaw-skill/install.sh
# Menyalin SKILL.md, scripts/ dan src/core.js + src/rk-node.js (sebagai lib/), lalu npm install.
set -euo pipefail

REPO="$(cd "$(dirname "$0")/.." && pwd)"
DEST="${OPENCLAW_SKILLS_DIR:-$HOME/.openclaw/workspace-rk/skills}/rekening-koran"
export PATH="$HOME/.npm-global/bin:$HOME/.local/bin:$PATH"

mkdir -p "$DEST/scripts" "$DEST/lib"
cp "$REPO/openclaw-skill/rekening-koran/SKILL.md" "$DEST/SKILL.md"
cp "$REPO/openclaw-skill/rekening-koran/package.json" "$DEST/package.json"
cp "$REPO/openclaw-skill/rekening-koran/scripts/rk.cjs" "$DEST/scripts/rk.cjs"
cp "$REPO/src/core.js" "$REPO/src/rk-node.js" "$DEST/lib/"
# Akhir baris Windows (CRLF) dibuang supaya skrip jalan di Linux.
sed -i 's/\r$//' "$DEST/SKILL.md" "$DEST/scripts/rk.cjs" "$DEST/lib/"*.js "$DEST/package.json"
chmod +x "$DEST/scripts/rk.cjs"
# Workspace OpenClaw adalah repo git: pustaka skill tidak perlu ikut ter-commit.
printf 'node_modules/\npackage-lock.json\n' > "$DEST/.gitignore"
# Data rekening nasabah hasil skill juga tidak boleh ter-commit.
DATA="${RK_DATA_DIR:-$(dirname "$(dirname "$DEST")")/data/rekening-koran}"
mkdir -p "$DATA"
[ -f "$DATA/.gitignore" ] || printf '# Data rekening nasabah: jangan di-commit\n*\n' > "$DATA/.gitignore"

(cd "$DEST" && npm install --omit=dev --no-audit --no-fund --loglevel=error)
echo "Skill terpasang di $DEST"
