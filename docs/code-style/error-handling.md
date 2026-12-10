# Error handling: reasoning and examples

Disclosed from [`docs/code-style.md`](../code-style.md), "Errors". The rules are there, one line each; this file holds the why. The codebase-wide error rules, `Val.assert` over `!` and `catch` only at a boundary included, are in `@byronbroughten/code-style`'s `docs/code-style.md`, "Errors".

## Marked reads

The unmarked accessors carry the column's own **`emptyValueAllowed`** declaration to the read line. On a column where it is false, `value`/`valueArr` exclude `""` and throw naming the blank cell. Where it is true they hand the blank back for the caller to interpret (#13). Choosing `valueOrEmpty`/`valueArrOrEmpty` on a column that disallows blanks claims this call site has decided what a blank means, as in a check where the blank _is_ the finding. Choosing `valueNotEmpty`/`valueArrNotEmpty` on one that allows them claims this call site is stricter than its column.

Don't read through a blank-tolerant form and defer the check to a manual guard closer to where the value is used. Reading and validating in one step means a value can never be used unvalidated in between, and it validates every field in an object literal the same way.

What a read does on a row never fetched is in the doc comments of `value` and `valueOrEmpty`.

## The one `catch`

`EndpointRun.run` is the framework's boundary `catch`: an endpoint's failure has to reach the sheet as a run status rather than kill the trigger.
