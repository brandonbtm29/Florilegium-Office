# Florilegium for Office

Office add-ins for Florilegium, a free citation manager:
citations in PowerPoint now, Word later.

**Status: early.** Version 0.1.0 only checks that PowerPoint can reach Florilegium on your computer. Inserting
citations, reference footers on each slide, a References slide and switching styles come next.

## How it works

The add-in's pane is a web page served from this repository (GitHub Pages), so it opens in PowerPoint on Windows,
on Mac and on the web, for anyone the presentation is shared with. It talks only to Florilegium on **your own
computer**, at `127.0.0.1` (HTTPS on port 23121, or http on port 23120). Nothing from your library is sent anywhere
else, and nothing outside your computer can reach Florilegium.

Presentations will carry the data of the references they cite, so citations stay readable, and can be refreshed,
for people who don't have Florilegium or the add-in.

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
node --test tests/
```

## License

GNU Affero General Public License v3.0 or later (AGPL-3.0-or-later), the same as Florilegium. See [LICENSE](LICENSE).
