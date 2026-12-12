# Release checklist

Use this checklist for each release candidate, starting with 2.0.1. The
tracking issue is [#44](https://github.com/bizbrf/tangle/issues/44).

## Status at 2026-12-12
- Published: v2.0.0 (2026-04-25, EXE and MSI).
- Candidate: 2.0.1 on main; not published at the time of this review.
- Latest main CI failed; archived logs are unavailable. Reproduce with a
  fresh PR run before inferring a cause.
- The v2.0.0 tag and the successful installer workflow have different commit
  SHAs. Verify artifact provenance; do not move the existing published tag.

## 1. Candidate verification
- [ ] Review scope and confirm candidate commit SHA.
- [ ] Fresh dependency install (`npm ci`), lint, typecheck, unit tests and production build.
- [ ] Chromium, Firefox and WebKit E2E pass; inspect retries rather than treating flaky passes as clean.
- [ ] Validate uploads, quoted references, tables, named ranges, cycles, grouping, selection, search, path tracing and export.
- [ ] Validate persistence, restoration, removal, clear-all, failed storage operations and malformed-file handling.
- [ ] Exercise all three themes and keyboard navigation; test at narrow and normal viewport widths.
- [ ] Check dependency advisories and document residual security risks.

## 2. Packaging (without publishing)
- [ ] Produce Pages build with `VITE_PAGES=true` and a normal desktop build without that flag.
- [ ] Open a same-repository `release/` PR to run the Windows installer preflight, or run **CI** manually with `publish_release` unchecked once the updated workflow is on main. Download `tangle-windows-installers` from that run.
- [ ] Verify `SHA256SUMS.txt`, EXE and MSI from the same candidate SHA; install/launch and open a synthetic workbook offline. For a local Windows build, sync the Tauri config version from package.json and run `npm run tauri:build`.
- [ ] Verify package.json, root package-lock metadata, Tauri config, release notes and installer version.
- [ ] Confirm the README screenshots and supported features match the release.
- [ ] Record commands, results, installer hashes and any limitations in the tracking issue.

## 3. Maintainer sign-off and publication
- [ ] Review and merge only when ready for the web deployment: pushes to main still deploy GitHub Pages after CI passes. The updated CI workflow must be present on main before using the manual Windows release gate.
- [ ] Finalize the changelog date and verify the intended commit SHA, tag and release notes.
- [ ] After maintainer approval, run **CI** from main with `publish_release` checked. CI reruns tests and packages installers, verifies their checksums, and publishes only that tested commit if it remains the head of main.
- [ ] If publication fails, rerun the failed release job or rerun the workflow on the same commit. Only a verified matching draft can be resumed. Never replace a published tag or assets.
- [ ] Smoke-test the public Pages deployment and both stable download URLs.
- [ ] Record the published tag SHA, artifact hashes, CI run and any follow-up issues.

## Rollback
Do not force-move or delete a published tag. If a defect escapes, document it
on the release and ship a new version with a focused fix. Restore the web
deployment from a known-good commit through the repository's normal review
and deployment process.
