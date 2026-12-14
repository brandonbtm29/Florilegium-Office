# Florilegium-Office (code)

Public repo: the Office add-ins for Florilegium (a citation manager; its own repo is private). The pages are served
by GitHub Pages from `main` at https://brandonbtm29.github.io/Florilegium-Office/, so **every push to `main` is live
for everyone who has the add-in**.

## Rules
- Public: no computer names, network addresses other than 127.0.0.1/localhost, user names, personal paths, emails,
  library data or lab data in tracked files.
- No build step: plain HTML, CSS and ES modules. Office.js from `https://appsforoffice.microsoft.com/lib/1/hosted/office.js`.
- The add-in talks only to Florilegium on 127.0.0.1 (HTTPS 23121, then http 23120). Library data stays on the computer.
- Documents must keep working without Florilegium or the add-in: the presentation carries the cited references'
  CSL-JSON and the style.
- Tests: `node --test 'tests/*.test.mjs'` (pure logic only; no Office in tests). Node 22 doesn't take a bare folder.
- Commits are SSH-signed (configured globally). Never force-push `main` or move a pushed tag.

## Versions and releases
- Version in three places, kept equal: `shared/version.js`, `<Version>` in `manifest/powerpoint.xml` (X.Y.Z.0) and
  CHANGELOG.md (dated entry, written for Brandon).
- Bump the `?v=` query strings in the HTML files on each release, so Office doesn't keep old files from its cache.
- Tag `vX.Y.Z` on `main` and push the tag.
