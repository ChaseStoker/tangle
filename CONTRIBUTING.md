# Contributing to Tangle

Thanks for helping. Bug reports, sample files that break the parser and small fixes are all welcome.

## Reporting a bug

[Open an issue](https://github.com/bizbrf/tangle/issues/new/choose) and say what you did, what you expected and what happened. If a particular workbook causes it, the most useful thing you can attach is a small file that shows the problem with made-up numbers. Please don't attach real client or company data.

For a security problem, don't open a public issue; see [SECURITY.md](SECURITY.md).

## Setting up

You need Node.js 20.19 or later (CI uses 24).

```bash
git clone https://github.com/bizbrf/tangle.git
cd tangle
npm ci
npm run dev        # http://localhost:5173
```

To build the Windows app you also need [Rust](https://rustup.rs/), then `npm run tauri:build`.

[docs/how-it-works.md](docs/how-it-works.md) explains the code layout. [AGENTS.md](AGENTS.md) lists the rules the code follows and the tests that enforce them.

## Making a change

1. Create a branch from `main`: `git switch -c fix/short-name`.
2. Make the change. If it fixes a bug, add a test that fails without the fix first.
3. Run the checks:
   ```bash
   npm run lint
   npm run typecheck
   npm test
   npm run test:e2e -- --project=chromium   # optional locally; CI runs all three browsers
   ```
4. Commit with a [Conventional Commits](https://www.conventionalcommits.org/) message, such as `fix: read sheet names with apostrophes`.
5. Push the branch and open a pull request against `main`. Fill in the template.

CI runs one check, called `build`, on every pull request. It must pass before the pull request can merge. Pull requests are squash-merged, so the branch's commits become one commit on `main`, and the branch is deleted after merging.

If your change alters the graph on purpose, re-record the golden files with `npx vitest run tests/unit/graph.golden.test.ts -u`, read the diff, and say why it changed in the pull request.

## How releases work

Only the maintainer releases. Merging to `main` updates the web app at [bizbrf.github.io/tangle](https://bizbrf.github.io/tangle/) within a few minutes, but does not make a new desktop release.

A release is:

1. A pull request that bumps the version (`npm version X.Y.Z --no-git-tag-version`, the same number in `src-tauri/tauri.conf.json`) and dates the CHANGELOG section.
2. After it merges, a tag on that commit: `git tag vX.Y.Z && git push origin vX.Y.Z`.
3. CI sees the tag, runs every check, builds `Tangle-Setup.exe` and `Tangle-Setup.msi`, and publishes the GitHub release.

A published tag never moves. If a release is broken, fix it and release the next version.

## License

By contributing you agree that your work is released under the [MIT License](LICENSE).
