#!/bin/sh
# Keep only the AppKit callback alive through dead stripping for dlsym.
for option in "$@"; do
    case "$option" in
        -c|-E|-S|--version|-v|-dumpmachine) exec clang "$@" ;;
    esac
done
exec clang "$@" -Wl,-u,_sheets_open_file -Wl,-exported_symbol,_sheets_open_file
