This is a Blood package (`package.blood` at the root, `.blood` sources in `src/`).
Run `blood guide` for syntax/laws, `blood guide std` for typed stdlib signatures, and `blood guide list` for all topics.
Run `blood check` and `blood test` after edits (both auto-sync disk).

For direct Microsoft Excel checks, run `./scripts/verify-excel.sh` from the
repository root. It tests both fixtures locally and on the Windows lab over SSH.
Use the existing `sheets.excelHost` Git setting or `EXCEL_SSH_HOST` override.
See `tests/README.md` for setup. Keep host details and credentials out of Git.
