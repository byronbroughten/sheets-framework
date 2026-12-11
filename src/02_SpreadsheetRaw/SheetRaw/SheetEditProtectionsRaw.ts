import {
  type EditProtection,
  type EditProtectionContent,
  editProtectionContentSatisfies,
  editProtectionsEqual,
  isWholeColumnGridRange,
  type ProtectionGridRange,
  protectionRangeEqual,
  protectionRangeHasRowCoordinates,
  type WholeSheetEditLockDeclaration,
  type WholeSheetEditWarningDeclaration,
} from "../../00_Source/RawSource/EditProtection.ts";
import { SheetBaseRaw } from "../ClassBases/SheetBaseRaw.ts";
import { SheetRaw } from "../SheetRaw.ts";

export class SheetEditProtectionsRaw extends SheetBaseRaw {
  get sheet(): SheetRaw {
    return new SheetRaw(this.sheetRawProps);
  }

  gatherFetchEditProtections(): void {
    this.sheetState.fetchQueue.shouldGatherEditProtections = true;
  }
  editProtections(): EditProtection[] {
    this.assertEditProtectionsNotStale();
    const protections = this.sheetState.working.editProtections.protections;
    if (protections === undefined) {
      throw new Error(
        `Edit protections have not been fetched for sheetGid ${this.sheetGid}.`,
      );
    }
    return protections;
  }
  addEditWarningWholeSheet(
    declaration: WholeSheetEditWarningDeclaration = {},
  ): void {
    this._queueProtection({
      kind: "warning",
      range: this.sheet.wholeSheetGridRange,
      description: declaration.description ?? "",
      users: [],
      groups: [],
      unprotectedRanges: declaration.unprotectedRanges ?? [],
    });
  }
  addEditLockWholeSheet(declaration: WholeSheetEditLockDeclaration = {}): void {
    this._queueProtection({
      kind: "lock",
      range: this.sheet.wholeSheetGridRange,
      description: declaration.description ?? "",
      users: declaration.users ?? [],
      groups: declaration.groups ?? [],
      unprotectedRanges: declaration.unprotectedRanges ?? [],
    });
  }
  // A Table's protections are queued on the Table, so it passes the ones it holds.
  hasPendingEditProtection(
    protection: EditProtectionContent,
    queuedOnTable: EditProtectionContent[],
  ): boolean {
    return [...this._pendingEditProtectionContents(), ...queuedOnTable].some(
      (pending) =>
        editProtectionContentSatisfies({
          present: pending,
          declared: protection,
        }),
    );
  }
  removeEditProtectionsAt(range: ProtectionGridRange): void {
    this._assertProtectionWriteRowIndexesNotStale(range, []);
    this.assertEditProtectionsNotStale();
    for (const protection of this.editProtections()) {
      if (protection.kind === "unmodelable") continue;
      if (!protectionRangeEqual(range, protection.range)) continue;
      this._queueDeleteEditProtection(protection.id);
    }
  }
  removeEditProtection(protection: EditProtection): void {
    this._removeProtectionsWhere((existing) =>
      editProtectionsEqual(existing, protection),
    );
  }
  removeEditProtectionByDescription(description: string): void {
    this._removeProtectionsWhere(
      (existing) =>
        existing.kind !== "unmodelable" && existing.description === description,
    );
  }
  removeEditProtectionById(protectionId: number): void {
    this._removeProtectionsWhere((existing) => existing.id === protectionId);
  }
  markEditProtectionsStale(): void {
    this.sheetState.working.editProtections.isStale = true;
  }
  assertEditProtectionsNotStale(): void {
    if (!this.sheetState.working.editProtections.isStale) return;
    throw new Error(
      `Edit protections are stale for sheetGid ${this.sheetGid}. Re-fetch the sheet's protections before reading or mutating them again.`,
    );
  }
  integrateEditProtections(protections: EditProtection[]): void {
    this.sheetState.working.editProtections.protections = protections;
    this.sheetState.fetchQueue.shouldGatherEditProtections = false;
    this.sheetState.working.editProtections.isStale = false;
  }

  private _queueProtection(protection: EditProtectionContent): void {
    this._assertProtectionWriteRowIndexesNotStale(
      protection.range,
      protection.unprotectedRanges,
    );
    this.assertEditProtectionsNotStale();
    if (this.hasPendingEditProtection(protection, [])) return;
    this.writeOperations.addProtectedRange.push({
      kind: "addProtectedRange",
      protection,
    });
  }
  private _pendingEditProtectionContents(): EditProtectionContent[] {
    const fetched = this.sheetState.working.editProtections.protections;
    const protections: EditProtection[] =
      fetched === undefined ? [] : [...fetched];
    const deletedIds = new Set(
      this.writeOperations.deleteProtectedRange
        .filter((operation) => operation.sheetId === this.sheetGid)
        .map((operation) => operation.protectedRangeId),
    );
    const remaining = protections.filter(
      (protection) => !deletedIds.has(protection.id),
    );
    const queued = this.writeOperations.addProtectedRange
      .filter(
        (operation) => operation.protection.range.sheetId === this.sheetGid,
      )
      .map((operation) => operation.protection);
    return [
      ...remaining.flatMap((protection) =>
        protection.kind === "unmodelable" ? [] : [protection],
      ),
      ...queued,
    ];
  }
  private _removeProtectionsWhere(
    matches: (protection: EditProtection) => boolean,
  ): void {
    this.assertEditProtectionsNotStale();
    for (const existing of this.editProtections()) {
      if (!matches(existing)) continue;
      if (existing.kind !== "unmodelable") {
        this._assertProtectionWriteRowIndexesNotStale(
          existing.range,
          existing.unprotectedRanges,
        );
      }
      this._queueDeleteEditProtection(existing.id);
    }
  }
  private _queueDeleteEditProtection(protectionId: number): void {
    this.writeOperations.deleteProtectedRange.push({
      kind: "deleteProtectedRange",
      sheetId: this.sheetGid,
      protectedRangeId: protectionId,
    });
  }
  private _assertProtectionWriteRowIndexesNotStale(
    range: ProtectionGridRange,
    unprotectedRanges: ProtectionGridRange[],
  ): void {
    for (const item of [range, ...unprotectedRanges]) {
      this._assertOneProtectionRangeRowIndexesNotStale(item);
    }
  }
  private _assertOneProtectionRangeRowIndexesNotStale(
    range: ProtectionGridRange,
  ): void {
    if (isWholeColumnGridRange(range)) return;
    if (!protectionRangeHasRowCoordinates(range)) return;
    this.sheet.assertRowIndexesNotStale();
  }
}
