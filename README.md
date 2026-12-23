# Florilegium for Office

Office add-ins for Florilegium, a free citation manager:
citations in PowerPoint now, Word later.

**Status: early.** Version 0.2.1 cites in PowerPoint: search your library from the pane, insert numbered citations
at the cursor, get a short reference line at the bottom of each slide and a References slide in the style you
pick. Word comes later.

## Using it

1. Start Florilegium, open a presentation and click **Citations** on the Home tab.
2. Click in a slide's text where the citation goes. In the pane, search (or click *Use what's selected in
   Florilegium*), tick one or more references and click **Insert citation**.
3. After moving or deleting slides, click **Refresh**. **Add References slide** adds a full list at the end.

The presentation keeps the references it cites and the style, so anyone it is shared with can Refresh it with
the add-in, even without Florilegium.

## How it works

The add-in's pane is a web page served from this repository (GitHub Pages), so it opens in PowerPoint on Windows,
on Mac and on the web, for anyone the presentation is shared with. It talks only to Florilegium on **your own
computer**, at `127.0.0.1` (HTTPS on port 23121, or http on port 23120). Nothing from your library is sent anywhere
else, and nothing outside your computer can reach Florilegium.

Presentations carry the data of the references they cite (CSL-JSON in hidden tags) and the style, so citations
stay readable, and can be refreshed, for people who don't have Florilegium. Formatting runs in the pane with
citeproc-js, the same engine as Florilegium and Zotero.

## Install (sideload)

The manifest is [`manifest/powerpoint.xml`](manifest/powerpoint.xml) (download it first).

- **PowerPoint for the web:** Home > Add-ins > Advanced (or *More add-ins*) > My add-ins > **Upload My Add-in**,
  then choose the manifest.
- **PowerPoint for Mac:** copy the manifest into
  `~/Library/Containers/com.microsoft.Powerpoint/Data/Documents/wef` (create the `wef` folder if needed), restart
  PowerPoint, then Home > Add-ins and pick Florilegium.
- **PowerPoint for Windows:** put the manifest in a shared folder, add that folder under File > Options > Trust
  Center > Trust Center Settings > Trusted Add-in Catalogs (tick *Show in Menu*), restart PowerPoint, then
  Home > Add-ins > Advanced > Shared Folder.

Florilegium itself will set this up on its first run later on.

## Development

Plain HTML, CSS and JavaScript modules: no build step. Office.js loads from Microsoft's CDN. Tests run with Node:

```
node --test 'tests/*.test.mjs'
```

## Third-party files

- `vendor/citeproc.js`: citeproc-js by Frank Bennett (https://github.com/Juris-M/citeproc-js), dual-licensed
  CPAL 1.0 or AGPL 3.0 (`vendor/LICENSE-citeproc-js.txt`); used here under the AGPL. The same version Florilegium
  bundles, with its last line changed from `module.exports = CSL` to `export default CSL;`.
- `vendor/locales-en-US.xml`: the CSL US English locale (https://github.com/citation-style-language/locales),
  CC BY-SA 3.0.
- `tests/fixtures/*.csl`: CSL styles from https://github.com/citation-style-language/styles (CC BY-SA 3.0; authors
  listed in each file), for the tests only.
- `styles/slide-short.csl` is this project's own.

## License

GNU Affero General Public License v3.0 or later (AGPL-3.0-or-later), the same as Florilegium. See [LICENSE](LICENSE).
