#!/bin/sh
set -eu
cd "$(dirname "$0")"
mkdir -p build dist
export PATH="$HOME/.local/blood:$PATH"
if ! test -x .tools/ziglang/zig; then
    uv pip install --target .tools ziglang==0.15.2
fi
if ! test -f node_modules/exceljs/dist/exceljs.min.js; then
    npm ci --ignore-scripts --no-audit
fi
printf '#!/bin/sh\nexec "%s/.tools/ziglang/zig" wasm-ld "$@"\n' "$PWD" > build/wasm-ld
chmod +x build/wasm-ld
export BLOOD_WASM_LD="$PWD/build/wasm-ld"
(
    cd engine
    blood check
    blood lint
    blood test
    blood build --target wasm32-unknown --emit cdylib -o ../build/core.wasm
)
python3 bundle.py
blood check
blood lint
blood test
blood build -o dist/BloodyOffice-macos-arm64 --target macos-arm64
python3 cross.py linux
python3 cross.py windows
if test -f dist/BloodyOffice-windows-x64.pdb; then
    mv dist/BloodyOffice-windows-x64.pdb build/
fi
cat node_modules/exceljs/LICENSE node_modules/lucide-static/LICENSE > dist/ThirdPartyNotices.txt
