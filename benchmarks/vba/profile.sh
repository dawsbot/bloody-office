#!/bin/sh
# Run from the repo root on macOS. Outputs live under build/<label>.
set -eu
label=${1:?pass a label}
root=$PWD
out="$root/build/$label"
mkdir -p "$out"
tmp=$(mktemp -d "$root/build/profile.XXXXXX")
cp -R src package.blood package.lock "$tmp/"
sed '/^pub fn main()/,/^}/d' src/main.blood > "$tmp/src/main.blood"
sed -e '/for name in /a\
            if std.sys.Env.arg(0) is .Some(filter) \&\& name!=filter { continue }
' -e 's/0\.\.11/0..(if std.sys.Env.arg(0).is_some() { 15000u64 } else { 11u64 })/' -e 's/^                    break/                    return 1/' benchmarks/vba/run.blood.in > "$tmp/src/bench_entry.blood"
(cd "$tmp" && blood build --release --symbols -o "$out/bench")
cd benchmarks/vba
python3 prepare.py
"$out/bench" 2>"$out/times.txt"
for name in dictionary strings arrays hot_loop calls; do
    "$out/bench" "$name" 2>/dev/null &
    pid=$!
    sample "$pid" 1 1 -file "$out/$name.txt" >/dev/null
    kill "$pid" 2>/dev/null || true
    wait "$pid" 2>/dev/null || true
done
