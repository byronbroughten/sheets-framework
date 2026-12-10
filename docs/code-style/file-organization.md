# Imports and file organization: examples

Disclosed from [`docs/code-style.md`](../code-style.md). The file rules, the barrel rule included, are in `@byronbroughten/code-style`'s `docs/code-style.md`, "Files", with their reasoning in its `docs/code-style/file-organization.md`.

## The framework's public entries

These are the framework's declared public entries, so its only barrels; `src/index.ts` is the Apps Script entry point, not a barrel. `src/framework.ts` is published as `@byronbroughten/sheets-framework` and `src/frameworkTesting.ts` as `@byronbroughten/sheets-framework/testing`. An export joins them only when app code uses it; every other file is imported directly by its path.
