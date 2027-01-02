import type { Formula } from "./types";
import { buildLinkFormula, validateWorkbookLinks, type LinkedWorkbook, type LinkIssue } from "./workbook-links";
import { inspectWorkbookSecurity } from "./workbook-security";

export type LinkPlanItem = {
  sheetId: string;
  sheetName: string;
  targetColumnKey: string;
  targetColumnIndex: number;
  fromRow: number;
  toRow: number;
  formulaAtFirstRow: string;
};
export type LinkPlanIssue = {
  code: string;
  severity: "error" | "warning";
  sheet: string;
  message: string;
};
export type LinkPlan = { valid: boolean; items: LinkPlanItem[]; issues: LinkPlanIssue[] };

const colNumber = (address: string): number => {
  const match = /^\$?([A-Z]+)\$?[1-9]\d*$/i.exec(address);
  if (!match) return -1;
  return match[1].toUpperCase().split("").reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0);
};
const rangeStartColumn = (range?: string): number => {
  if (!range) return -1;
  return colNumber(range.split(":")[0]);
};
const rangeEndColumn = (range?: string): number => {
  if (!range) return -1;
  return colNumber(range.split(":").at(-1) ?? "");
};

/** Prepare and audit formulas. This module does NOT write to ExcelJS or mutate the workbook. */
export function planWorkbookLinks(workbook: LinkedWorkbook): LinkPlan {
  const issues: LinkPlanIssue[] = validateWorkbookLinks(workbook).map((issue: LinkIssue) => ({
    code: issue.code, severity: issue.severity, sheet: issue.sheet, message: issue.message,
  }));
  const items: LinkPlanItem[] = [];
  if (issues.some(i => i.severity === "error")) return { valid: false, items, issues };

  for (const sheet of workbook.sheets) {
    for (const link of sheet.links ?? []) {
      const targetIndex = sheet.columns.findIndex(c => c.key === link.targetColumnKey);
      const keyIndex = sheet.columns.findIndex(c => c.key === link.targetKeyColumn);
      if (targetIndex < 0 || keyIndex < 0) continue; // already reported by validator
      const target = sheet.columns[targetIndex];
      if (target.inputMode !== "calculated") {
        issues.push({ code: "LINK_TARGET_NOT_CALCULATED", severity: "error", sheet: sheet.name,
          message: `A coluna ${target.label} precisa ser calculated para receber vínculo.` });
      }
      if (targetIndex === keyIndex) {
        issues.push({ code: "LINK_SELF_REFERENCE", severity: "error", sheet: sheet.name,
          message: `A coluna ${target.label} não pode consultar sua própria célula como chave.` });
      }
      const index = targetIndex + 1;
      for (const rule of sheet.formulas ?? []) {
        if ((rule.mode ?? "fill") === "fill" && "key" in rule && rule.key === link.targetColumnKey) {
          issues.push({ code: "LINK_FORMULA_COLLISION", severity: "error", sheet: sheet.name,
            message: `A coluna ${target.label} já possui fórmula fill.` });
        } else if (rule.mode === "single" || rule.mode === "dynamic") {
          const start = colNumber(rule.targetCell);
          const end = rule.mode === "dynamic" ? rangeEndColumn(rule.clearRange) : start;
          const first = rule.mode === "dynamic" ? rangeStartColumn(rule.clearRange) : start;
          if (index >= Math.min(first, start) && index <= Math.max(end, start)) {
            issues.push({ code: "LINK_FORMULA_COLLISION", severity: "error", sheet: sheet.name,
              message: `A coluna ${target.label} pode colidir com fórmula em ${rule.targetCell}.` });
          }
        }
      }
      for (const row of sheet.rows) {
        const value = row[link.targetColumnKey];
        if (value !== null && value !== undefined && value !== "") {
          issues.push({ code: "LINK_FIXED_VALUE", severity: "error", sheet: sheet.name,
            message: `A coluna ${target.label} possui valor fixo em rows; remova-o antes de gerar o vínculo.` });
          break;
        }
      }
      const fromRow = 2;
      const toRow = Math.max(sheet.rows.length, sheet.preparedRows ?? 0) + 1;
      if (toRow < fromRow || toRow > 5001) {
        issues.push({ code: "LINK_INVALID_RANGE", severity: "error", sheet: sheet.name, message: "Intervalo de linhas inválido." });
        continue;
      }
      const expression = buildLinkFormula(workbook, sheet.id, link, fromRow);
      const security = inspectWorkbookSecurity({
        ...workbook,
        sheets: workbook.sheets.map(s => ({
          ...s,
          formulas: s.id === sheet.id
            ? [...(s.formulas ?? []), { mode: "single", targetCell: "A2", expression } as Formula]
            : s.formulas,
        })),
      });
      for (const issue of security.issues) {
        if (issue.sheet === sheet.name) issues.push({ code: issue.code, severity: "error", sheet: sheet.name, message: issue.message });
      }
      items.push({ sheetId: sheet.id, sheetName: sheet.name, targetColumnKey: link.targetColumnKey,
        targetColumnIndex: index, fromRow, toRow, formulaAtFirstRow: expression });
    }
  }
  return { valid: !issues.some(i => i.severity === "error"), items, issues };
}
