import type { WorkbookModel } from "./types";

export type SecurityIssue = {
  code: string;
  severity: "error";
  message: string;
  sheet?: string;
  cell?: string;
};

// The model is untrusted. This allowlist applies only to formula rules,
// not to user-supplied plain text values.
const ALLOWED = new Set([
  "IF", "IFERROR", "AND", "OR", "NOT", "SUM", "SUMIF", "SUMIFS",
  "COUNT", "COUNTA", "COUNTIF", "COUNTIFS", "AVERAGE", "AVERAGEIF",
  "AVERAGEIFS", "MIN", "MAX", "ROUND", "ROUNDUP", "ROUNDDOWN",
  "ABS", "FILTER", "SORT", "UNIQUE", "XLOOKUP", "INDEX", "MATCH",
  "AGGREGATE", "ROW", "ROWS", "COLUMN", "COLUMNS", "LEFT", "RIGHT",
  "MID", "LEN", "TRIM", "UPPER", "LOWER", "TODAY", "DATE", "YEAR",
  "MONTH", "DAY",
]);

function inspectFormula(expression: string, sheetNames: Set<string>, sheet: string, cell?: string): SecurityIssue[] {
  const issues: SecurityIssue[] = [];
  const add = (code: string, message: string) => issues.push({ code, severity: "error", sheet, cell, message });
  if (expression.length > 4000) add("FORMULA_TOO_LONG", "Fórmula excede o limite de 4.000 caracteres.");
  // Mask quoted string literals, but preserve single-quoted worksheet names.
  let code = "";
  let quoted = false;
  for (let i = 0; i < expression.length; i++) {
    const ch = expression[i];
    if (ch === '"') {
      if (quoted && expression[i + 1] === '"') { code += "  "; i++; continue; }
      quoted = !quoted; code += " "; continue;
    }
    code += quoted ? " " : ch;
  }
  if (quoted) add("UNTERMINATED_STRING", "Texto entre aspas não foi fechado.");
  if (/"[^"\r\n]+"\s*!/.test(expression)) add("INVALID_SHEET_REFERENCE", "Nome de aba entre aspas duplas; use aspas simples.");
  if (/\[[^\]]+\]\s*[^!]*!/.test(code) || /\b(?:https?:\/\/|file:\/\/|\\\\)/i.test(code))
    add("EXTERNAL_REFERENCE", "Referência a arquivo ou endereço externo não permitida.");
  if (/\b(?:WEBSERVICE|HYPERLINK|DDE|RTD|CALL|REGISTER|EXEC|EVALUATE|IMPORTDATA|IMPORTXML)\s*\(/i.test(code))
    add("UNSAFE_FUNCTION", "A fórmula contém uma função não permitida.");
  for (const match of code.matchAll(/\b([A-Z][A-Z0-9_.]*)\s*\(/gi)) {
    const name = match[1].toUpperCase();
    if (!ALLOWED.has(name)) add("UNSUPPORTED_FUNCTION", `Função não permitida: ${name}.`);
  }
  for (const match of code.matchAll(/'((?:[^']|'')+)'!/g)) {
    const name = match[1].replace(/''/g, "'").toLowerCase();
    if (!sheetNames.has(name)) add("MISSING_REFERENCED_SHEET", `A aba referenciada não existe: ${match[1]}.`);
  }
  // Bare sheet names, e.g. Estoque!A2, are also supported if known.
  for (const match of code.matchAll(/(?:^|[,(+\-*/=<> ])([\p{L}_][\p{L}\p{N}_.]*)!/gu)) {
    if (!sheetNames.has(match[1].toLowerCase())) add("MISSING_REFERENCED_SHEET", `A aba referenciada não existe: ${match[1]}.`);
  }
  return issues;
}

export function inspectWorkbookSecurity(workbook: WorkbookModel): { approved: boolean; issues: SecurityIssue[] } {
  const issues: SecurityIssue[] = [];
  const names = new Set(workbook.sheets.map(s => s.name.toLowerCase()));
  for (const sheet of workbook.sheets) {
    for (const formula of sheet.formulas ?? []) {
      const cell = "targetCell" in formula ? formula.targetCell : undefined;
      issues.push(...inspectFormula(formula.expression, names, sheet.name, cell));
    }
    // Model rows are data, never executable formulas. This is enforced again by the exporter.
    for (const [index, row] of sheet.rows.entries()) {
      for (const [key, value] of Object.entries(row)) {
        if (typeof value === "string" && value.length > 20000)
          issues.push({ code: "CELL_TOO_LONG", severity: "error", sheet: sheet.name, cell: `${key} (registro ${index + 1})`, message: "Texto de célula excede o limite permitido." });
      }
    }
  }
  return { approved: issues.length === 0, issues };
}
