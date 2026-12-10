# Framework style

The framework's own code-shape rules, layered on the general style doc that ships with `@byronbroughten/code-style` ([`docs/code-style.md`](https://github.com/byronbroughten/code-style/blob/master/docs/code-style.md) in that package). Read that first: everything there applies here too, and this file holds only the rules that name Sheets, a tier or a framework path. Where things live is [`src/AGENTS.md`](../src/AGENTS.md) and [`vocabulary.md`](./vocabulary.md).

One line per rule. The reasoning and worked examples are one file away. Open a reasoning file only when you're changing the rule, or the rule's line doesn't decide your case.

## Rule tiers

Each rule is one top-level list item that opens with its tier in backticks, then `` `[integrity]` `` where it has the tag, then the bolded rule: `` - `Normative` `[integrity]` **Rule.** ``. The reasoning files hold no rule lines.

| Mark | Meaning |
| --- | --- |
| `Lint-backed` | Lint fails code that breaks the rule. |
| `Normative` | A reviewer fixes any code that breaks it; no lint checks it yet, or none can. |
| `Guidance` | The default the author follows; a break is raised only where it costs a reader. |
| `[integrity]` | The one tag, on a rule whose break can leave a wrong value or wrong data, not only harder code. |

## Reasoning files

| When | File |
| --- | --- |
| Writing a coordinator or a collaborator, placing a member | [`docs/code-style/class-shape.md`](./code-style/class-shape.md) |
| Naming a sheet, row or Google API name, a multi-row delete, or a method verb | [`docs/code-style/naming.md`](./code-style/naming.md) |
| A type-level assertion, a cast, a registry literal, a generic abbreviation | [`docs/code-style/type-modeling.md`](./code-style/type-modeling.md) |
| A blank-tolerant read | [`docs/code-style/error-handling.md`](./code-style/error-handling.md) |
| Writing or changing a test | [`docs/code-style/tests.md`](./code-style/tests.md) |
| The files allowed a navigation block | [`docs/code-style/comments.md`](./code-style/comments.md) |
| The framework's public entries | [`docs/code-style/file-organization.md`](./code-style/file-organization.md) |

## Class shape

- `Normative` **Code that coordinates other stateful objects is a coordinator class, built by callers with `init` and extending nothing**; an endpoint is exempt until its body turns unwieldy ([why](./code-style/class-shape.md#coordinator-classes)).
- `Lint-backed` **Collaborators get no tests of their own.**
- `Normative` **A collaborator reads `state` directly; no getter is only a path into the data.**
- `Guidance` **A tier keeps the state and shape types its classes consume in `Types/`.**

## Getters

- `Normative` **A coordinator builds its collaborators with `new` from `{ state }`, as lazy getters.**

## Casing

- `Guidance` **A sheet takes the unmarked name and a row is marked with a spelled-out `Row` suffix.**
- `Normative` **Google's API names stay at the wire; framework names follow the glossary.**
- `Normative` `[integrity]` **A method that deletes more than one row takes a `SHOUTING_SNAKE_CASE` name**, and keeps it once a guard makes the operation safe.
- `Normative` **A verb on the controlled verb list in the reasoning file means only its listed meaning, and a listed meaning takes only its listed verb**; any other plain verb is free in its everyday sense.

## Errors

- `Normative` `[integrity]` **Read and validate in one step; reach for a marked read (`valueOrEmpty`, `valueNotEmpty`) only where the call site's requirement differs from its column's** `emptyValueAllowed` declaration.

## Types

- `Normative` **Verify a type-level claim with `IsExactly` / `assertType` / `assertNotType` from `src/testSupport/typeAssertions.ts`, never an assignment.**
- `Guidance` **Measure a mapped type over the config unions before adopting it.**
- `Normative` `[integrity]` **`as` casts narrow data that's already runtime-safe; they never substitute for validation.** The two accepted cast idioms are in the reasoning file.
- `Lint-backed` **A registry keyed by a finite name union takes a plain `: Type` annotation, not `makeStructuredConfig`**, which stays for the generated config files.

## Tests

- `Lint-backed` **A test imports only from its own tier and below.**
- `Lint-backed` **Test an endpoint through `EndpointRun`, never by calling its action.**
- `Normative` **An endpoint test reaches for no private helper.**
- `Normative` **A type-level test names an exemplar column whose value name can't churn under `sync`.**
- `Guidance` **A test whose subject resolves identifiers through the schema uses committed schema data over invented literals** ([why](./code-style/tests.md#real-schema-data-over-invented-literals)).
