#!/bin/sh
set -eu
cd "$(dirname "$0")/.."
export PATH="$HOME/.local/blood:$PATH"
mkdir -p build dist
blood check
blood lint
blood test
if [ "${1:-all}" = macos ] || [ "${1:-all}" = all ]; then sh scripts/mac.sh; fi
if [ "${1:-all}" = windows ] || [ "${1:-all}" = all ]; then
    if ! test -x .tools/ziglang/zig; then
        uv pip install --target .tools ziglang==0.15.2
    fi
    sh scripts/windows.sh
fi
if [ "${1:-all}" = linux ] || [ "${1:-all}" = all ]; then sh scripts/linux.sh; fi
# Full release builds check both target runtimes. Single-target builds
# remain available for local development without a Windows lab.
if [ "${1:-all}" = all ]; then python3 benchmarks/vba/gate.py all; fi
