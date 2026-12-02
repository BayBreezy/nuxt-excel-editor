# Agent notes

Context for AI coding sessions in this repo. Keep it short and current: when something here stops being true, fix it in the same change.

## What this repo is

`@baybreezy/nuxt-excel-editor` is a Nuxt module that puts an Excel-style spreadsheet in one component, `<NuxtExcelEditor>`. It wraps [Univer](https://univer.ai) 1.6.2 (canvas grid and formula engine) and [Hucre](https://www.npmjs.com/package/hucre) (XLSX and CSV). Everything runs in the browser; the host app owns persistence.

- Two ways to bind data: **workbook mode** (`v-model` a versioned JSON snapshot) and **records mode** (`v-model:rows` plus `columns` for an array of objects).
- It must look native in any host stack. Theming reads UI Thing / shadcn-vue, Nuxt UI or Tailwind v4 tokens (`theme="auto"`) and exposes everything as `--nee-*` CSS variables.
- MIT, Behon Baker. GitHub `BayBreezy/nuxt-excel-editor`. Supports Nuxt 3.13+ and Nuxt 4 on Node 20.19+.
- **0.0.1 is released on npm** (tag `v0.0.1`). Docs: https://nuxt-excel-editor.behonbaker.com/ (Netlify).

## Layout

| Path                      | What lives there                                                                                     |
| ------------------------- | ---------------------------------------------------------------------------------------------------- |
| `src/module.ts`           | Module options, generated engine template, CSS injection, component and composable registration.     |
| `src/features.ts`         | The opt-in Univer features (hyperlink, note, drawing, table, comment, crosshair).                    |
| `src/runtime/`            | `ExcelEditor.vue`, `engine.ts`, `records.ts`, `files.ts`, `theme.ts`, `types.ts`, the CSS, etc.      |
| `src/runtime/composables` | `useExcelWorkbook()` and `useExcelEditor()`.                                                         |
| `test/*.test.ts`          | Vitest unit tests for pure functions (records, files, XLSX styles, formulas, composables).           |
| `test/browser/`           | Playwright tests against the docs app. This is where component behavior is tested.                   |
| `test/consumer/`          | Fixture app used by `scripts/test-consumer.mjs`, which installs the packed tarball into a real app.  |
| `docs/`                   | The docs site: a Nuxt app on the Docd layer (`@baybreezy/docd`).                                     |
| `docs/content/`           | Markdown pages (`docs/getting-started`, `guide`, `theming`, `api`, `examples`) and the landing page. |
| `docs/app/components/`    | Live demos (`content/Demo*.vue`) embedded in the pages.                                              |

## Commands

```sh
npm run dev            # docs app on :3000
npm run lint           # eslint
npm run format:check   # prettier (npm run format fixes)
npm run typecheck      # vue-tsc for the module, then nuxt typecheck for docs
npm test               # vitest
npm run test:browser   # playwright, starts its own server on :3473
npm run prepack        # build dist/ with nuxt-module-build
npm run test:consumer -- --nuxt 4 --variant plain   # pack and install into a scratch Nuxt app
```

## Making a feature or a fix

1. **Find the right layer.** Pure data logic (row/cell mapping, file conversion, theme math) goes in a plain `src/runtime/*.ts` module that can be unit-tested without a browser. Wiring to Univer and the DOM goes in `ExcelEditor.vue` or `engine.ts`.
2. **Public API changes touch several places.** A new prop, event, slot or exposed method needs: the type in `src/runtime/types.ts`, the component, the API reference page (`docs/content/docs/4.api/`), and usually a guide page and a demo. A new module option also needs `src/module.ts` and `docs/content/docs/1.getting-started/3.configuration.md`.
3. **New Univer features** (presets) are opt-in: add them in `src/features.ts` and the generated engine template so they are only bundled when enabled, and add the `@univerjs/*` dependency at the same version as the rest (1.6.2).
4. **Theming changes** go through the `--nee-*` token tiers (public token, preset token, built-in default). Styles stay in the `components` cascade layer with `:where()` selectors, so host utilities win. Add the token to `docs/content/docs/3.theming/6.css-variables.md`.
5. **XLSX/CSV fidelity:** if a feature is newly mapped on import or export, remove its compatibility notice and add a round-trip test in `test/files.test.ts`.
6. **Be a good guest in the host app.** Don't leak global CSS or listeners, don't steal focus on mount, don't mutate the host's scrollbar styling, and clean up on unmount. Several browser tests guard these.
7. Keep Nuxt 3.13+ and Nuxt 4 both working. Don't use APIs that exist in only one.

## Testing

- **Write the test with the change.** Pure logic gets a Vitest test. Anything involving the component, Univer, theming or the docs pages gets a Playwright test in `test/browser/` (`features.spec.ts` or `workbook.spec.ts`).
- **Make sure a new test can fail.** For a bug fix, confirm the test fails without the fix (stash the source change and rerun) before trusting it.
- Read cells through the editor's exposed API (`getUniverAPI()`) rather than guessing from pixels. Exported values and formulas settle asynchronously, so use `expect.poll`.
- Canvas coordinates: row headers are about 46px wide, the column header is 20px, and rows are 24px. Click positions are relative to the canvas.
- **Verify UI changes in a browser** (a Playwright script with a screenshot is fine), not just through the tests. Check light and dark.
- Before calling something done, run `npm run lint`, `npm run format:check`, `npm run typecheck`, `npm test` and `npm run test:browser`. For packaging or compatibility changes also run `npm run test:consumer`.
- CI runs the same checks across Node 20, 22 and 24, and installs the packed module into Nuxt 3.13.0, latest 3 and latest 4 apps (plus Nuxt UI variants).

## Updating the documentation

Docs are part of the feature, not a follow-up. Anything user-facing changes in the same commit as the code.

- Pages live in `docs/content/docs/<section>/<n>.<slug>.md`. The numeric prefix is the sidebar order. Examples are in `5.examples/` and embed a `Demo*.vue` from `docs/app/components/content/`.
- The API pages (`4.api/`) list every prop, event, slot and exposed member. If you add one, add it there.
- Demos should use `theme="auto"` so they follow the docs theme and dark mode, and are embedded with a code tab so readers can copy them.
- Docd MDC conventions:
  - `::prose-field-group` with `::prose-field{name type default-value required}` for props, events, slots and exposed members. Real tables only for lookup matrices (feature support, token mappings, CSS variables).
  - `::::prose-steps` needs one `:::prose-step` per step. Install snippets use `::prose-pm-install{name=...}` and `::prose-pm-x{command=...}`, each closed with `::`.
  - `::prose-icon-list`: every direct child is one item, so use separate paragraphs, not a markdown list.
  - Cards are `::prose-card{title icon to}` in a `::div{class="not-prose grid ..."}`. Keep inline code out of cards and out of field attributes (backticks leak into the rendered text).
  - MDC nesting needs more colons on the parent than on the child.
- After editing a page, load it in the dev server and check for leaked markup (`:::`, `prose-`) and console errors.
- The README's feature list and quick start should match the docs. Never mention the old `vue3-excel-editor` project anywhere.

## Commits and CI

- **Add `[skip ci]` to every commit message.** It stops both the GitHub Actions run and the Netlify build.
- Commit messages are conventional (`feat:`, `fix:`, `docs:`, `chore:`, optional scope). Husky runs commitlint and lint-staged, so a bad message or a lint error fails the commit.
- Because `[skip ci]` skips CI, run it yourself when a change needs checking: `gh workflow run ci.yml --ref main`, then `gh run list` and `gh run watch <id>`. To rebuild the docs on Netlify, use the dashboard (Deploys, Trigger deploy) or push a commit without `[skip ci]`.
- **Never put `[skip ci]` on a release commit.** GitHub also skips workflows for a tag that points at a skip-ci commit, and `release.yml` is triggered by tags.
- Only commit or push when the user asks.

## Releasing

From a clean, up-to-date `main`, `npm run release` bumps the version from the commits (or `-r x.y.z`, which must differ from `package.json`), writes `CHANGELOG.md`, commits `chore(release): vX.Y.Z`, tags, pushes and creates the GitHub release. The tag starts `.github/workflows/release.yml`: it checks the tag against `package.json`, runs lint, typecheck and tests, then publishes with provenance using the `NPM_TOKEN` repo secret. Hyphenated versions publish under `next`.

- changelogen's generated release notes are rough. Edit them by hand with `gh release edit vX.Y.Z --notes-file ...`.
- Publishing is irreversible (npm never reuses a version). Don't release without an explicit go-ahead.
- Pending: switch to npm trusted publishing, since npm is restricting 2FA-bypass tokens.

## Things that have bitten us

- **Univer read-only:** `workbook.setEditable(false)` alone doesn't stop Delete or typing. The component also sets viewer mode with `getWorkbookPermission().setMode('viewer')` and re-applies it on `LifeCycleChanged`, because Univer resets permission points while starting.
- **Number formats on records:** a column's format isn't applied to cells that hold a value, so records mode also styles each cell. Otherwise dates show as serial numbers.
- **Formula results** calculate asynchronously after load. Exports wait for `onCalculationResultApplied`.
- **Redo shortcut:** Cmd+Shift+Z on macOS, Ctrl+Y elsewhere.
- **Nuxt DevTools is off by default** in `docs/nuxt.config.ts` (Vue DevTools 8 and 9 collide in Vite's pre-bundle and the page goes blank). `NUXT_DEVTOOLS=1` turns it on.
- **Browser tests use their own build** (`NEE_DOCS_TEST_BUILD=1`: `.nuxt-test` and a separate Vite cache), so `npm run dev` can run alongside them.
- **Lockfile:** keep `package-lock.json` installable by npm 10 (Node 20 and 22). If npm 11 rewrites it, regenerate with `npx -y npm@10 install --package-lock-only --ignore-scripts`, then check `npm ci --dry-run` on both.
- **Consumer CI** installs its scratch app with npm 11 because npm 10 can crash on a fresh Nuxt 3 install. It occasionally fails with a missing `rolldown` native binding. That is an npm optional-dependency bug, and a re-run fixes it.
- **Docd** has no default-theme option. It keeps the color theme in `localStorage["docs-color-theme"]`.
- **Univer's global CSS:** the module rewrites Univer's `* { scrollbar-* }` reset so it doesn't leak into host apps. Don't undo that.
