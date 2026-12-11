#!/usr/bin/env node
import { registerHooks } from "node:module";

// Node ignores tsconfig's customConditions, so this hook adds the source condition.
registerHooks({
  // eslint-disable-next-line style/parameter-shape -- node:module's ResolveHookSync fixes this signature.
  resolve(specifier, context, nextResolve) {
    return nextResolve(specifier, {
      ...context,
      conditions: [...context.conditions, "source"],
    });
  },
});
await import("./cli.ts");
