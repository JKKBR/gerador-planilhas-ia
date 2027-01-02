import type { WorkbookModel } from "./types";
import { planWorkbookLinks } from "./workbook-link-plan";

/** Qualidade dos vínculos, sem substituir as verificações já existentes. */
export function inspectLinkQuality(book: WorkbookModel) {
  const plan = planWorkbookLinks(book);
  const declared = book.sheets.reduce((n, s) => n + (s.links?.length ?? 0), 0);
  const covered = new Set(plan.valid ? plan.items.map(i => `${i.sheetId}::${i.targetColumnKey}`) : []);
  return {
    declared,
    valid: plan.valid,
    issues: plan.issues,
    covers(sheetId: string, key: string): boolean {
      return covered.has(`${sheetId}::${key}`);
    },
  };
}
