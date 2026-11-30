# @byronbroughten/sheets-framework

A TypeScript framework for typed apps on Google Sheets + Apps Script. A live spreadsheet is both the database and the UI: an operator ticks a checkbox in a sheet's action row, and the framework runs the **endpoint** wired to that column, then writes its status back into the rows it was about. The words for what the operator sees are in [`GLOSSARY.md`](./GLOSSARY.md).

## Install

The package isn't on npm yet. Depend on it from a sibling npm workspace:

```json
"dependencies": { "@byronbroughten/sheets-framework": "*" }
```

It ships TypeScript source, not a build, and your app bundles it. Add the optional peers for what you use: `rollup` and `@rollup/plugin-typescript` to build, `vitest` to test, `eslint` and `@byronbroughten/code-style` to lint. Pushing to Apps Script also needs [`clasp`](https://github.com/google/clasp).

Your package needs:

- **`tsconfig.json`** extending `@byronbroughten/sheets-framework/tsconfig.base.json`.
- **`rollup.config.mjs`** built from the preset: `export default rollupPreset({ input: "src/index.ts", rootDir: ".." })`, with `rollupPreset` from `@byronbroughten/sheets-framework/rollup`, the TypeScript file `scripts/rollupPreset.ts`. `rootDir` must cover the framework's source. With tree-shaking on, only the entry file's functions are callable from Apps Script; `treeshake: false` opts out ([the rollup preset](./docs/how-it-runs/apps-script-host.md#the-rollup-preset)).
- **`eslint.config.mjs`** spreading `@byronbroughten/code-style`'s `eslintPreset` and then `appEslintPreset({ testSetupFiles: ["src/installAppConfigs.ts"] })` from `@byronbroughten/sheets-framework/eslint`, the TypeScript file `scripts/eslintPreset.ts`, which adds the platform, public-entry and generated-files import rules for your `src/`; `testSetupFiles` are the files besides tests that may import `./testing` ([the ESLint preset](./docs/how-it-runs/apps-script-host.md#the-eslint-preset)).
- **`sheets.config.json`** at the package root, naming your spreadsheet ([the bin](#the-bin)). Copy `sheets.config.example.json`; the real file is gitignored.
- **`.clasp.json`** and `appsscript.json` for an Apps Script project bound to your spreadsheet (created from its Extensions menu), with the Sheets advanced service enabled. Copy `.clasp.example.json`; the real file is gitignored. The script reads its spreadsheet from that binding; `sheets.config.json` names it for the Node commands.

## The public entry

App code imports only from `@byronbroughten/sheets-framework`; test files may also import `@byronbroughten/sheets-framework/testing`. Every other path is internal.

**Register your configs once.** `sheets-framework sync` writes into your `generatedDir` the config files; `appConfigs.ts`, which gathers them into one `appConfigs` const and augments `Register` with its type, so every Named and endpoint type is typed to your spreadsheet; and `idNameMap.ts`, a type-only map of every Table's ID and name, every tab and each API-access Table's column IDs. Every file there is machine-written; never hand-edit one. Your code imports only `appConfigs`, which goes to `Api` and to `installConfigs` in your test setup; `appEslintPreset` flags an import of any other generated file from outside `generated/`.

An unaugmented `Register` is a type error, not a silent widening.

**Declare the trigger in your entry file** as a one-line global, and install it as an on-edit Apps Script trigger:

```ts
import { Api } from "@byronbroughten/sheets-framework";
import { appConfigs } from "./generated/appConfigs.ts";

const app = { configs: appConfigs, endpoints: myEndpoints };

function triggerOnEdit(e: GoogleAppsScript.Events.SheetsOnEdit) {
  Api.handleSheetEdit(app, e);
}
```

`myEndpoints` is an `Endpoints` map keyed by the column whose action-row checkbox triggers each one. An endpoint can't claim an ID column, whose Fill Row IDs endpoint the framework provides. How a run works: [endpoint dispatch](./docs/architecture/endpoint-dispatch.md).

The entry also exports the Named-tier classes (`SpreadsheetNamed`, `TableNamed`, `RowNamed` and their bases), the endpoint and run-report types, `Chore`, and the `SerialDate` type and its companion date types; the `SerialDate` functions (`fromYmd`, `addDays`, `addMonths` and the rest) come from `@byronbroughten/utils/serial-date`. `./testing` exports `stubSheetsService`, `fakeSheetsHttpTransport`, `stubLogger`, `EndpointRun`, `installConfigs` and the fake-grid helpers ([testing](./docs/testing.md)).

## The bin

`sheets-framework` runs from any package with a `sheets.config.json` above cwd, and takes the spreadsheet ID from it and nowhere else:

```json
{
  "spreadsheetId": "<your spreadsheet's ID>"
}
```

Generated configs go in `src/generated` and chores are found in `src/chores` and `src/chores/oneOff`; `generatedDir` and `choreHomes` override those folders ([the bin](./docs/how-it-runs/bin.md)).

| Command | Does |
| --- | --- |
| `sheets-framework sync [--send [--confirm <token>]]` | Plans `alterations.ts` against the live sheet and regenerates the config files, `appConfigs.ts` and `idNameMap.ts`. **With `--send`, it writes the plan to the live spreadsheet**; a plan that would lose entered data `restore` can't put back needs the `--confirm` token its dry run printed. |
| `sheets-framework chore [name] [--send] [--json]` | Lists the chores, dry-runs one (reads live, writes nothing, prints the requests), or applies it with `--send`. |
| `sheets-framework probe --fields\|--filter\|--path …` | One read-only Sheets request; the full JSON goes to `.probe/last.json`. |
| `sheets-framework setup-auth` | Mints the credential the Node host uses, from clasp's login. |

Details: [how it runs](./docs/how-it-runs.md).

## Docs

- [`GLOSSARY.md`](./GLOSSARY.md): the operator-facing words.
- [`docs/vocabulary.md`](./docs/vocabulary.md): the architecture words.
- [`docs/architecture.md`](./docs/architecture.md): the mechanics.
- [`docs/design.md`](./docs/design.md): why it is shaped this way.
- [`docs/generated-data.md`](./docs/generated-data.md): the generated configs.
- [`docs/how-it-runs.md`](./docs/how-it-runs.md): the hosts and the bin.
- [`docs/testing.md`](./docs/testing.md): the fakes and seams.
- [`docs/code-style.md`](./docs/code-style.md): the code-shape rules, layered on the general style doc in `@byronbroughten/code-style`.

## History

The history from before this package had its own repo is in [byronbroughten/byro-repo](https://github.com/byronbroughten/byro-repo).
