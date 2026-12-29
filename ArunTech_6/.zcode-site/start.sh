#!/usr/bin/env bash
# ZCode Sites start.sh — ArunTech (Next.js standalone production build)
set -euo pipefail
export ARUNTECH_ROOT="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
cd "$ARUNTECH_ROOT"

export NODE_ENV=production
export PORT="${PORT:-3000}"
# Bind on all interfaces; different frameworks read different variables.
export HOST=0.0.0.0 HOSTNAME=0.0.0.0
# 1 GB instance; leave headroom for non-heap memory.
export NODE_OPTIONS="${NODE_OPTIONS:---max-old-space-size=768}"
export DATA_DIR="${DATA_DIR:-$PWD/data}"
mkdir -p "$DATA_DIR"

# The Prisma SQLite engine dlopens system libssl.so.3 / libcrypto.so.3.
# The runtime image may not ship them (Node bundles its own OpenSSL), so
# the stage carries copies and LD_LIBRARY_PATH points the loader at them.
export LD_LIBRARY_PATH="$ARUNTECH_ROOT/lib${LD_LIBRARY_PATH:+:$LD_LIBRARY_PATH}"

# The standalone server does process.chdir(__dirname), so relative paths
# resolve inside .next/standalone. The database and uploaded/generated
# files must live on the guaranteed-writable $DATA_DIR: copy them there on
# boot (fresh db every boot so credential/report state matches the package;
# storage restored when missing so prior uploads survive warm restarts).
mkdir -p "$DATA_DIR/db"
cp -f "$ARUNTECH_ROOT/db/custom.db" "$DATA_DIR/db/custom.db"
[ -d "$ARUNTECH_ROOT/db/approved-pdfs" ] && cp -rn "$ARUNTECH_ROOT/db/approved-pdfs" "$DATA_DIR/db/" 2>/dev/null || true
[ -d "$DATA_DIR/storage" ] || cp -r "$ARUNTECH_ROOT/storage" "$DATA_DIR/storage"
[ -d "$DATA_DIR/assets" ] || cp -r "$ARUNTECH_ROOT/assets" "$DATA_DIR/assets"
mkdir -p "$DATA_DIR/node_modules"
[ -d "$DATA_DIR/node_modules/geist" ] || cp -r "$ARUNTECH_ROOT/node_modules/geist" "$DATA_DIR/node_modules/geist"

# Pin all app path resolution to the writable data root.
export WORKSPACE_ROOT="$DATA_DIR"
export DATABASE_URL="file:$DATA_DIR/db/custom.db"
export NEXT_TELEMETRY_DISABLED=1

exec node .next/standalone/server.js
