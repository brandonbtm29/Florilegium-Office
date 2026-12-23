# Changelog

All notable changes to the Florilegium add-ins are listed here, newest first. Versions follow
[Semantic Versioning](https://semver.org/).

## [Unreleased]

## 0.2.1 - 2026-12-22

Fixes from the first test in real PowerPoint for the web.

### Fixed

- **PowerPoint for the web: citing no longer puts another slide's text on the slide you're on.** PowerPoint for the web
  draws a change to another slide on the open one, and could save it there. Refresh now opens each slide it has to
  change, then goes back to yours. You may see slides flash by.
- **Refresh writes only what changed:** citations, links, footers and the References list that are already right are left
  alone, so most citations touch only the slide you're on.
- With several citations in one text box, links landed a few letters off when an earlier number got longer.
- A slide that changes while Refresh runs is left alone, and the pane says so.

## 0.2.0 - 2026-12-11

Citing in PowerPoint: the pane searches your Florilegium library and puts citations in your slides.

### Added

- **Search your library** from the pane (author, title, year, words from the abstract or notes; a DOI finds its
  paper), or **use what's selected in Florilegium's window**. Tick one or more references.
- **Insert citation** puts a marker such as [1] or [1, 3] where the cursor is in a slide's text. Several ticked
  references make one citation.
- **Refresh** numbers the citations in order of first use, slide by slide, and puts a short reference line at
  the bottom of each slide that cites something (for example "[1] Kim et al., Water Res. 2020, 175, 115678").
  Moving, adding or deleting slides is handled by the next Refresh. Inserting a citation refreshes by itself.
- **Add References slide** adds a slide at the end listing every reference in full, in the style you pick
  (your Florilegium styles; the first one is Florilegium's Copy as reference style).
- **Links:** each citation links to its paper's DOI (a click opens the paper for anyone), with the reference IDs
  kept in the link. You can turn this off in the pane.
- **The file carries its own references and style,** so a presentation still refreshes for someone who doesn't
  have Florilegium (a labmate opening it from OneDrive): references are formatted in the add-in by citeproc-js,
  the same engine Florilegium uses.
- If a citation marker was deleted or typed by hand, Refresh says on which slide.

### Changed

- On the Mac, the hint for a missing connection now points to Florilegium's Settings › PowerPoint for Mac ›
  Trust… instead of saying HTTPS comes in Florilegium 0.6.

## 0.1.1 - 2026-12-09

The add-in has a new web address, because its repository was renamed to Florilegium-Office.

### Changed

- The pages are now served from https://brandonbtm29.github.io/Florilegium-Office/. The old address
  (.../florilegium-office/) no longer works, so PowerPoint needs the new manifest: remove the add-in and add it
  again from `manifest/powerpoint.xml`.

## 0.1.0 - 2026-12-03

The first PowerPoint add-in: it opens and finds Florilegium.

### Added

- A **Citations** button in a Florilegium group on PowerPoint's Home tab opens the Florilegium pane.
- The pane looks for Florilegium on this computer (HTTPS on port 23121 first, then http on port 23120) and says
  whether it is connected, with the version and the number of references. If PowerPoint or the browser asks
  whether the add-in may reach apps on this computer, the pane says to choose Allow.
- Details at the bottom of the pane show the add-in and Office versions and what each address answered.
