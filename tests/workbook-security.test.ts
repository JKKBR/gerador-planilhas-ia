import { describe, expect, it } from "vitest";
import { inspectWorkbookSecurity } from "../lib/workbook-security";
import type { WorkbookModel } from "../lib/types";
const base = (expression: string): WorkbookModel => ({
  name: "Teste", category: "Personalizada", description: "Teste de segurança",
  sheets: [
    { id: "a", name: "Estoque", columns: [{ key: "v", label: "Valor", type: "number", inputMode: "manual" }], rows: [], preparedRows: 10, formulas: [] },
    { id: "b", name: "Resumo", columns: [{ key: "v", label: "Valor", type: "number", inputMode: "calculated" }], rows: [], preparedRows: 10,
      formulas: [{ mode: "single", targetCell: "A2", expression }] },
  ],
});
describe("workbook security", () => {
  it("permite soma interna", () => expect(inspectWorkbookSecurity(base("SUM('Estoque'!A2:A10)" )).approved).toBe(true));
  it("bloqueia aspas duplas em referência de aba", () => expect(inspectWorkbookSecurity(base('SUM("Estoque"!A2:A10)')).issues.some(i => i.code === "INVALID_SHEET_REFERENCE")).toBe(true));
  it("bloqueia referência externa", () => expect(inspectWorkbookSecurity(base("SUM('[outro.xlsx]Estoque'!A2)" )).approved).toBe(false));
  it("bloqueia funções não permitidas", () => expect(inspectWorkbookSecurity(base('WEBSERVICE("https://example.org")')).approved).toBe(false));
  it("aceita texto normal com ponto e vírgula", () => expect(inspectWorkbookSecurity(base('IF(A2="A;B",1,0)')).approved).toBe(true));
  it("detecta aba inexistente", () => expect(inspectWorkbookSecurity(base("SUM('Outra'!A2)" )).approved).toBe(false));
});
