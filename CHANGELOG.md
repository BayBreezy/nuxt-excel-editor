# Changelog

## v0.0.2

[compare changes](https://github.com/BayBreezy/nuxt-excel-editor/compare/v0.0.1...v0.0.2)

### 📖 Documentation

- Point the package homepage and site URL at the docs site ([239633d](https://github.com/BayBreezy/nuxt-excel-editor/commit/239633d))
- Add AGENTS.md and import it from CLAUDE.md [skip ci] ([58d98ef](https://github.com/BayBreezy/nuxt-excel-editor/commit/58d98ef))

### ❤️ Contributors

- Behon Baker ([@BayBreezy](https://github.com/BayBreezy))

## v0.0.1

First release of **Nuxt Excel Editor**, a local-first spreadsheet editor for Nuxt 3.13+ and Nuxt 4 (Node.js 20.19+). Drop `<NuxtExcelEditor>` into a page and get an Excel-style workbook that looks like the rest of your app.

Built on [Univer](https://univer.ai) for the canvas grid and formula engine, and [Hucre](https://www.npmjs.com/package/hucre) for XLSX and CSV. Everything runs in the browser, and your app decides where the data lives.

### Highlights

- **Workbook mode**: `v-model` a versioned JSON snapshot of a multi-sheet workbook, with live formulas across sheets.
- **Records mode**: `v-model:rows` plus `columns` to edit an array of objects. Columns can be typed, use dropdowns and checkboxes, be read-only, and validate. You get `{ added, updated, removed }` change events.
- **XLSX and CSV**: open, drop and download files. Styles, merges, frozen panes, hyperlinks, notes, data validation, autofilters and conditional formatting survive the round trip. Anything that can't is reported as a compatibility notice.
- **Theming that follows your design system**: `theme="auto"` reads UI Thing / shadcn-vue, Nuxt UI or Tailwind v4 tokens. Dark mode and theme switches repaint live. Everything is a `--nee-*` CSS variable, and the styles sit in the `components` cascade layer so your utilities win.
- **Read-only mode** that blocks typing and clearing cells, for reports and viewers.
- **Opt-in features**: hyperlinks, notes, images, tables, comments and crosshair highlighting. Only the features you enable are bundled.
- **API**: selection, cell, click and sheet events; `importFile`, `exportFile`, `download`, `undo` and `redo`; Univer's facade API through a typed ref; and `useExcelWorkbook()` for persistence.

### Install

```sh
npx nuxt module add @baybreezy/nuxt-excel-editor
```

See the [README](https://github.com/BayBreezy/nuxt-excel-editor#readme) for usage.

### Not included yet

Charts, pivot tables, `QUERY` and `ARRAYFORMULA`, print layout and real-time collaboration.
