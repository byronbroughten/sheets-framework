import { unreplayed } from "./unreplayed.ts";

export const fieldMasks = {
  replay({
    fieldMask,
    requestKind,
    fieldReplays,
  }: {
    fieldMask: string | undefined;
    requestKind: string;
    fieldReplays: Record<string, () => void>;
  }): void {
    for (const rawField of (fieldMask ?? "").split(",")) {
      const field = rawField.trim();
      const fieldReplay = fieldReplays[field];
      if (fieldReplay === undefined) {
        throw unreplayed(`${requestKind} field "${field}"`);
      }
      fieldReplay();
    }
  },
};
