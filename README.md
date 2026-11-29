# RuangDosen

Personal lecturer workspace built with Google Apps Script and Google Sheets. Version 2.8.1.

## Features

- Targets and AI-assisted roadmaps, linked activities and to-dos.
- List, table, card and Kanban task views.
- Pendidikan: classes, student rosters, class PIC, assessments, grading queue, weighted final marks and CSV export.
- Penelitian: ideas, manuscript writing/editing, journal submission history, review decisions and revisions.
- Google Calendar and filtered Gmail integration.
- PIN access, responsive navigation and light/dark appearance.

## Hosting

The complete application runs as a Google Apps Script web app. This repository contains its source code and a standalone sample-data UI preview in `docs/index.html`. Uploading these files to GitHub or enabling GitHub Pages does not deploy the Apps Script backend. GitHub Pages cannot execute the `.gs` files or `google.script.run` calls.

## Update an existing installation

Read [the v2.8.1 upgrade guide](docs/UPGRADE-v2.8.1.txt). Keep the existing spreadsheet and Script Properties. Replace the specified source files in the Apps Script editor, save, and deploy a new version of the existing web-app deployment. Do not reset the PIN or delete revision sheets.

## Configuration and private data

Store the PIN configuration, Gemini API key, spreadsheet ID and owner configuration in Apps Script Script Properties, never in this repository. No live spreadsheet contents, credentials or deployment identifiers are included. Test names, scores and credentials are synthetic examples.

This workspace is for one owner. The server authorizes new module endpoints through the existing PIN session API. Existing Apps Script deployment/account settings remain part of the application's access boundary.

## Source layout

- `Index.html`, `Client.html`, `Styles.html`: application UI.
- `Code.gs`, `Auth.gs`, `Domain.gs`: storage, PIN sessions and validation.
- `Activities.gs`, `Targets.gs`, `Planner.gs`: work planning.
- `Academic.gs`: classes, assessments and research articles.
- `Integrations.gs`, `AI.gs`: Google service and Gemini integrations.
- `SpreadsheetViews.gs`: human-readable spreadsheet projections.

## Tests

Run `node tests/run-tests.cjs` for server behavior checks with mocked Google services. Browser tests use Playwright; provide its module via `PLAYWRIGHT_MODULE` and a Chrome executable via `CHROME_PATH` where needed. `tests/academic-ui.cjs` exercises the new modules against actual server functions with mocked storage. Live deployment is not covered by local tests.

## GitHub Pages preview

The `docs/` directory contains the standalone academic UI preview shown in the conversation. It uses sample data only and does not call Apps Script, Gmail, Calendar or Gemini. Preview record edits are temporary; presentation preferences may be stored locally by the preview wrapper.

After uploading the repository, select the desired branch and `/docs` as the GitHub Pages publishing source in repository Settings > Pages. Hosting is not enabled by this source package itself. Keep production Apps Script HTML at the repository root; only publish the `docs/` preview folder.
