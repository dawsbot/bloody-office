import concurrent.futures as futures, subprocess, shlex, sys
from pathlib import Path

platform = sys.argv[1]
win = platform == "windows"
root = Path("build") / platform
run = subprocess.check_call
run(["blood", "build", "--target", platform + "-x64", "--emit", "ir", "-o", root])
manifest = (root / "MANIFEST.txt").read_text().splitlines()
flags = shlex.split(next(x[8:] for x in manifest if x.startswith("cflags: ")))


def compile_ir(line):
    src = root / line.split()[0]
    obj = src.with_suffix(".o")
    run(["clang", *flags, "-c", src, "-o", obj])
    return obj


with futures.ThreadPoolExecutor(8) as pool:
    objs = list(pool.map(compile_ir, [x for x in manifest if ".ll " in x]))
if win:
    run(
        [
            ".tools/ziglang/zig",
            "dlltool",
            "-m",
            "i386:x86-64",
            "-d",
            ".tools/ziglang/lib/libc/mingw/lib-common/api-ms-win-core-synch-l1-2-0.def",
            "-l",
            root / "sync.lib",
        ]
    )
libs = (
    ["windows.c", root / "sync.lib", root / "blood0.res", "-lbcrypt", "-lws2_32"]
    if win
    else ["-lm", "-lpthread"]
)
run(
    [
        ".tools/ziglang/zig",
        "cc",
        "-target",
        "x86_64-windows-gnu" if win else "x86_64-linux-gnu.2.28",
        "-o",
        "dist/BloodyOffice-" + platform + "-x64" + (".exe" if win else ""),
        *objs,
        *libs,
    ]
)
