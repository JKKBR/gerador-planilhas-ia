import type { WorkbookModel } from "./types";

export type ConsistencyIssue = {
  code: "STOCK_IN_OUT_SAME_FORMULA";
  severity: "warning";
  sheet: string;
  message: string;
};

function fold(text: string): string {
  return text.normalize("NFD").replace(/[\u0300-\u036f]/g, "").toLowerCase().trim();
}

function normalizedFormula(expression: string): string {
  return expression.replace(/^\s*=/, "").replace(/\s+/g, "").toUpperCase();
}

/** Warns about a concrete business-logic error without guessing user intent. */
export function inspectWorkbookConsistency(workbook: WorkbookModel): ConsistencyIssue[] {
  const issues: ConsistencyIssue[] = [];
  for (const sheet of workbook.sheets) {
    const entry = sheet.columns.find(c => /^(entradas?|quantidade de entradas?)$/.test(fold(c.label)));
    const exit = sheet.columns.find(c => /^(saidas?|quantidade de saidas?)$/.test(fold(c.label)));
    if (!entry || !exit) continue;
    const formulas = sheet.formulas ?? [];
    const entryRule = formulas.find(f => (f.mode ?? "fill") === "fill" && "key" in f && f.key === entry.key);
    const exitRule = formulas.find(f => (f.mode ?? "fill") === "fill" && "key" in f && f.key === exit.key);
    if (!entryRule || !exitRule) continue;
    if (normalizedFormula(entryRule.expression) === normalizedFormula(exitRule.expression)) {
      issues.push({
        code: "STOCK_IN_OUT_SAME_FORMULA",
        severity: "warning",
        sheet: sheet.name,
        message: `As colunas ${entry.label} e ${exit.label} usam a mesma fórmula. Confira se o tipo da movimentação está sendo considerado, por exemplo com SUMIFS e critério Entrada/Saída.`,
      });
    }
  }
  return issues;
}
