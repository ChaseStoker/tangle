# Tangle data security and privacy

Tangle is a client-side Excel dependency visualizer. Its workbook parsing and
graph generation run in the browser or the Tauri desktop WebView rather than
on a backend server. **Local processing is not the same as ephemeral
processing:** imported workbook bytes are saved in local IndexedDB so that
files can be restored when the app is reopened.

## Data lifecycle

| Data | Where it lives | Lifetime |
| --- | --- | --- |
| Imported workbook bytes, original filename and generated ID | IndexedDB (`tangle-files`, `files` store) | Across refreshes and restarts, until removal, clearing storage or browser eviction |
| Parsed sheets, formulas, named ranges, tables and graph state | JavaScript memory | Current session; reconstructed from saved bytes on restore |
| Theme preference | localStorage (`tangle.theme`) | Across sessions until cleared or changed |
| Exported graph PNG | User-selected download location | Until the user deletes the downloaded file |

```mermaid
flowchart TD
  A[Import Excel file] --> B[Read bytes locally]
  B --> C[Parse workbook in JavaScript]
  B --> D[(IndexedDB on this device)]
  C --> E[Build and display graph]
  D -->|Reopen or refresh| C
  E -->|Export PNG| F[Local download]
  G[Remove file or clear all] -->|Request deletion| D
```

There is no workbook upload endpoint in the current architecture. Web hosting
still involves ordinary requests to GitHub Pages for the application assets;
those requests are distinct from workbook processing.

## Removing local data

- Remove an individual workbook or use **Clear all** in the file panel to
  request deletion of saved workbook records.
- The current storage layer can log IndexedDB errors without surfacing every
  failure in the UI. An empty graph is not proof of durable deletion. For
  confidential workbooks, verify removal after refresh or clear the site's
  storage through browser settings.
- Closing a tab or the desktop app is **not** a deletion operation.
- Browser storage is scoped to an origin/profile, not encrypted by Tangle.
  Users on shared devices, managed profiles or systems with sensitive data
  should consider their organization's endpoint and retention policy.
- For the desktop app, use the app's removal controls and the applicable
  WebView/app-data clearing procedure. Uninstalling alone should not be
  assumed to erase all profile data.

## Desktop permissions

The Tauri application currently declares `core:default` in its default
capability and has no custom workbook IPC commands. Workbook reads use the
browser File API. Review the capability file and Rust code when changing
desktop permissions.

The current Tauri configuration disables Content Security Policy (`csp:
null`). This is a defense-in-depth gap, not evidence that the application
is safe from malicious input. Evaluate a restrictive policy with the desktop
build and graph/export behavior before enabling it.

## Untrusted files and dependencies

Excel files are untrusted input. SheetJS parses binary workbook formats;
React Flow and Dagre render and lay out the derived graph. Maintain a current
dependency/advisory review, validate malformed and large files, and test that
file contents are never interpolated into executable HTML or commands.

Do not rely on the absence of a server as a complete security assessment.
Browser extensions, other same-origin scripts, local access to a browser
profile, operating system features and third-party dependencies can affect
confidentiality. See issue #44 for the pending release security checks.
Avoid importing sensitive or untrusted workbooks when these risks cannot be
accepted.

## Reporting security issues

Use the repository's private vulnerability reporting option if available.
Avoid posting sensitive workbook contents or exploit details in a public
issue. Include the affected version, a minimal synthetic reproduction and
relevant environment information.

*Updated to reflect the v2 source's local persistence behavior. This is
a code-based description, not an independent security audit.*
