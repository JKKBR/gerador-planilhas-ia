import type { WorkbookModel } from "./types";

export type SheetLink = {
  targetColumnKey: string;
  sourceSheetId: string;
  sourceColumnKey: string;
  targetKeyColumn: string;
  sourceKeyColumn: string;
  onMissing: "blank" | "warning";
};
export type LinkedSheet = WorkbookModel["sheets"][number] & { links?: SheetLink[] };
export type LinkedWorkbook = Omit<WorkbookModel, "sheets"> & { sheets: LinkedSheet[] };
export type LinkIssue = {
  code: "LINK_SOURCE_NOT_FOUND" | "LINK_COLUMN_NOT_FOUND" | "LINK_TARGET_NOT_FOUND" | "LINK_DUPLICATE_TARGET" | "LINK_CYCLE" | "LINK_DUPLICATE_SOURCE_KEY";
  sheet: string;
  message: string;
  severity: "error" | "warning";
};
const letter = (n: number): string => {
  let result = "";
  for (let i = n; i > 0; i = Math.floor((i - 1) / 26)) result = String.fromCharCode(65 + ((i - 1) % 26)) + result;
  return result;
};
const quoteSheet = (name: string): string => `'${name.replace(/'/g, "''")}'`;

export function validateWorkbookLinks(workbook: LinkedWorkbook): LinkIssue[] {
  const issues: LinkIssue[] = [];
  const byId = new Map(workbook.sheets.map(s => [s.id, s]));
  const graph = new Map<string, string[]>();
  for (const sheet of workbook.sheets) {
    const used = new Set<string>();
    for (const link of sheet.links ?? []) {
      const source = byId.get(link.sourceSheetId);
      if (!source) {
        issues.push({ code: "LINK_SOURCE_NOT_FOUND", severity: "error", sheet: sheet.name, message: `Aba de origem não encontrada: ${link.sourceSheetId}.` });
        continue;
      }
      if (!graph.has(sheet.id)) graph.set(sheet.id, []);
      graph.get(sheet.id)!.push(source.id);
      if (used.has(link.targetColumnKey)) issues.push({ code: "LINK_DUPLICATE_TARGET", severity: "error", sheet: sheet.name, message: `Coluna de destino vinculada mais de uma vez: ${link.targetColumnKey}.` });
      used.add(link.targetColumnKey);
      if (!sheet.columns.some(c => c.key === link.targetColumnKey) || !sheet.columns.some(c => c.key === link.targetKeyColumn))
        issues.push({ code: "LINK_TARGET_NOT_FOUND", severity: "error", sheet: sheet.name, message: `Coluna de destino ou chave inexistente: ${link.targetColumnKey}.` });
      if (!source.columns.some(c => c.key === link.sourceColumnKey) || !source.columns.some(c => c.key === link.sourceKeyColumn))
        issues.push({ code: "LINK_COLUMN_NOT_FOUND", severity: "error", sheet: sheet.name, message: `Coluna de origem ou chave inexistente: ${link.sourceColumnKey}.` });
      const keys = source.rows.map(row => String(row[link.sourceKeyColumn] ?? "").trim()).filter(Boolean);
      if (new Set(keys).size !== keys.length)
        issues.push({ code: "LINK_DUPLICATE_SOURCE_KEY", severity: "warning", sheet: sheet.name, message: `Chaves duplicadas em ${source.name}.${link.sourceKeyColumn}; revise antes de utilizar o vínculo.` });
    }
  }
  const visiting = new Set<string>();
  const visited = new Set<string>();
  const visit = (id: string): boolean => {
    if (visiting.has(id)) return true;
    if (visited.has(id)) return false;
    visiting.add(id);
    for (const next of graph.get(id) ?? []) if (visit(next)) return true;
    visiting.delete(id);
    visited.add(id);
    return false;
  };
  for (const id of graph.keys()) if (visit(id)) {
    issues.push({ code: "LINK_CYCLE", severity: "error", sheet: byId.get(id)?.name ?? id, message: "Dependência circular entre abas." });
    break;
  }
  return issues;
}

export function buildLinkFormula(workbook: LinkedWorkbook, sheetId: string, link: SheetLink, row: number): string {
  const target = workbook.sheets.find(s => s.id === sheetId);
  const source = workbook.sheets.find(s => s.id === link.sourceSheetId);
  if (!target || !source || !Number.isInteger(row) || row < 2) throw new Error("Vínculo ou linha inválida.");
  const targetKey = target.columns.findIndex(c => c.key === link.targetKeyColumn) + 1;
  const sourceKey = source.columns.findIndex(c => c.key === link.sourceKeyColumn) + 1;
  const sourceValue = source.columns.findIndex(c => c.key === link.sourceColumnKey) + 1;
  if (!targetKey || !sourceKey || !sourceValue) throw new Error("Coluna de vínculo inexistente.");
  const last = Math.max(2, (source.preparedRows ?? source.rows.length) + 1);
  const cell = `${letter(targetKey)}${row}`;
  const sheetName = quoteSheet(source.name);
  const lookup = `${sheetName}!$${letter(sourceKey)}$2:$${letter(sourceKey)}$${last}`;
  const values = `${sheetName}!$${letter(sourceValue)}$2:$${letter(sourceValue)}$${last}`;
  return `IF(${cell}="","",_xlfn.XLOOKUP(${cell},${lookup},${values},""))`;
}
