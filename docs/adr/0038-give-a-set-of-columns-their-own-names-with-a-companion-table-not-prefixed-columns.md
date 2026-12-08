# Give a set of columns their own names with a companion Table, not prefixed columns

When an anchor Table needs a second set of columns named like ones it already has, such as the values an input field is compared with, they go in a companion Table beside it, and the pairing is recorded in the configs rather than read from where the Tables sit. A companion is formulas only, each row computed from the anchor's ID on the same sheet row, so a row insert, delete or sort on the anchor can leave the two Tables different lengths but can never pair a companion row with the wrong anchor row; a length mismatch shows at once and costs one added row. So the framework reports a mismatch and never repairs it, and its same-row brace form compiles to a `SINGLE` Table reference in a cell formula and to an A1 address in a conditional-format rule.

## Considered options

- **Prefixed columns in the anchor Table** ("Latest base rent monthly" beside "Base rent monthly"): rejected for doubling every name, so a field's three homes can't share one name.
- **Growing and shrinking the companion with its anchor**: rejected as framework work for a drift that is visible and cheap to fix by hand.

Source: pending, the Project spec that `/project-spec` files for this grill
