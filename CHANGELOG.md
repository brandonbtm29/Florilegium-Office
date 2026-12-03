# Changelog

All notable changes to the Florilegium add-ins are listed here, newest first. Versions follow
[Semantic Versioning](https://semver.org/).

## [Unreleased]

## 0.1.0 - 2026-12-03

The first PowerPoint add-in: it opens and finds Florilegium.

### Added

- A **Citations** button in a Florilegium group on PowerPoint's Home tab opens the Florilegium pane.
- The pane looks for Florilegium on this computer (HTTPS on port 23121 first, then http on port 23120) and says
  whether it is connected, with the version and the number of references. If PowerPoint or the browser asks
  whether the add-in may reach apps on this computer, the pane says to choose Allow.
- Details at the bottom of the pane show the add-in and Office versions and what each address answered.
