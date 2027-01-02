import type { Formula, WorkbookModel } from "./types";
import { formatWorkbookValidationErrors, validateWorkbook } from "./workbook-schema";
import { planWorkbookLinks } from "./workbook-link-plan";

export type QualityStatus = "ready" | "warning" | "blocked";
export type WorkbookQualityReport = {
  status: QualityStatus;
  title: string;
  errors: string[];
  warnings: string[];
  sheetCount: number;
  columnCount: number;
  exampleRowCount: number;
  preparedRowCount: number;
  formulaCount: number;
  dynamicFormulaCount: number;
};
function formulaMode(formula: Formula): "fill" | "single" | "dynamic" {
  return formula.mode ?? "fill";
}
export function inspectWorkbookQuality(input: unknown): WorkbookQualityReport {
  const validation = validateWorkbook(input);
  if (!validation.success) {
    return {
      status: "blocked", title: "Download bloqueado",
      errors: formatWorkbookValidationErrors(validation.error), warnings: [],
      sheetCount: 0, columnCount: 0, exampleRowCount: 0,
      preparedRowCount: 0, formulaCount: 0, dynamicFormulaCount: 0,
    };
  }
  const workbook = validation.data as WorkbookModel;
  const errors: string[] = [];
  const warnings: string[] = [];
  const linkPlan = planWorkbookLinks(workbook);
  for (const issue of linkPlan.issues) {
    const text = `${issue.sheet}: ${issue.code} - ${issue.message}`;
    (issue.severity === "error" ? errors : warnings).push(text);
  }
  const covered = new Set(linkPlan.valid
    ? linkPlan.items.map(item => `${item.sheetId}::${item.targetColumnKey}`)
    : []);
  let columnCount = 0;
  let exampleRowCount = 0;
  let preparedRowCount = 0;
  let formulaCount = 0;
  let dynamicFormulaCount = 0;
  let linkCount = 0;
  for (const sheet of workbook.sheets) {
    columnCount += sheet.columns.length;
    exampleRowCount += sheet.rows.length;
    preparedRowCount += sheet.preparedRows ?? sheet.rows.length;
    const formulas = sheet.formulas ?? [];
    formulaCount += formulas.length;
    linkCount += sheet.links?.length ?? 0;
    const formulaKeys = new Set(formulas
      .filter(formula => formulaMode(formula) === "fill" && "key" in formula)
      .map(formula => "key" in formula ? formula.key : "")
      .filter(Boolean));
    for (const formula of formulas) {
      if (formulaMode(formula) === "dynamic") dynamicFormulaCount++;
    }
    for (const column of sheet.columns.filter(c => c.inputMode === "calculated")) {
      const index = sheet.columns.findIndex(c => c.key === column.key) + 1;
      const pointCoversColumn = formulas.some(formula => {
        if (formulaMode(formula) === "fill" || !("targetCell" in formula)) return false;
        const match = /^([A-Z]+)\d+$/i.exec(formula.targetCell);
        if (!match) return false;
        const col = match[1].toUpperCase().split("").reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0);
        return col === index;
      });
      if (!formulaKeys.has(column.key) && !pointCoversColumn && !covered.has(`${sheet.id}::${column.key}`)) {
        errors.push(`A aba "${sheet.name}" possui a coluna calculada "${column.label}" sem regra de fórmula ou vínculo válido.`);
      }
    }
    if ((sheet.preparedRows ?? 0) === 0 && sheet.rows.length === 0)
      warnings.push(`A aba "${sheet.name}" não possui linhas preparadas nem exemplos.`);
    if (sheet.columns.length >= 18)
      warnings.push(`A aba "${sheet.name}" possui ${sheet.columns.length} colunas e pode exigir rolagem horizontal.`);
  }
  if (dynamicFormulaCount > 0)
    warnings.push(`${dynamicFormulaCount} fórmula(s) dinâmica(s) possuem instruções de ajuste manual no arquivo.`);
  if (formulaCount === 0 && linkCount === 0) {
    warnings.push(
      "A planilha não possui regras de fórmula."
    );
  }
  const status: QualityStatus = errors.length ? "blocked" : warnings.length ? "warning" : "ready";
  return {
    status,
    title: status === "blocked" ? "Download bloqueado" : status === "warning" ? "Pronto com avisos" : "Pronto para baixar",
    errors, warnings,
    sheetCount: workbook.sheets.length, columnCount, exampleRowCount,
    preparedRowCount,
    // Mantém o campo atual da interface, incluindo vínculos no contador de regras.
    formulaCount: formulaCount + linkCount,
    dynamicFormulaCount,
  };
}
