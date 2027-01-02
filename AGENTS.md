This is a Blood package (`package.blood` at the root, `.blood` sources in `src/`).
Run `blood guide` for syntax/laws, `blood guide std` for typed stdlib signatures, and `blood guide list` for all topics.
Run `blood check` and `blood test` after edits (both auto-sync disk).

For direct Microsoft Excel checks, run `./scripts/verify-excel.sh` from the
repository root. It tests all three fixtures locally and on the Windows lab over SSH.
Use the existing `sheets.excelHost` Git setting or `EXCEL_SSH_HOST` override.
See `tests/README.md` for setup. Keep host details and credentials out of Git.

Verify both release binaries with `--verify-ribbon` and inspect the grid on
macOS and Windows before publishing. For Windows deployments run
`scripts/deploy-lab.ps1 -Candidate <staged-exe-path> -Digest <sha256>` on the
interactive lab desktop. Check older builds for unsaved work visually before
deploying since versions before 0.2.4 lack the title marker. Never force quit.

A release bumps the version in three places: `package.blood`, the bundle
versions in `scripts/mac.sh`, and `APP_VERSION`/`APP_BUILD` in
`src/cloud_pages.blood` (File > Account and `INFO("release")`). A test fails
if they disagree.
