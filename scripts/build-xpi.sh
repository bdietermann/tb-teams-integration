#!/usr/bin/env bash
# Wrapper kept for compatibility. See scripts/build.js for options:
#   ./scripts/build-xpi.sh [--config <file> | --no-config]
set -euo pipefail
exec node "$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)/build.js" "$@"
