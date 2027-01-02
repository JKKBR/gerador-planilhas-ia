import { describe, expect, it } from "vitest";
import { planWorkbookLinks } from "../lib/workbook-link-plan";
import type { LinkedWorkbook } from "../lib/workbook-links";
const make = (): LinkedWorkbook => ({
  name: "Teste", description: "Vínculos", category: "Personalizada",
  sheets: [
    { id: "p", name: "Produtos", preparedRows: 10, rows: [{ codigo: "P-001", valor: 20 }],
      columns: [{ key: "codigo", label: "Código", type: "text", inputMode: "manual" },
        { key: "valor", label: "Valor", type: "number", inputMode: "manual" }], formulas: [] },
    { id: "e", name: "Estoque Atual", preparedRows: 10, rows: [{ codigo: "P-001" }],
      columns: [{ key: "codigo", label: "Código", type: "text", inputMode: "manual" },
        { key: "valor", label: "Valor", type: "number", inputMode: "calculated" }], formulas: [],
      links: [{ targetColumnKey: "valor", sourceSheetId: "p", sourceColumnKey: "valor",
        targetKeyColumn: "codigo", sourceKeyColumn: "codigo", onMissing: "blank" }] },
  ],
});
describe("plano de vínculos (etapa 3.1)", () => {
  it("prepara fórmula segura e linhas", () => {
    const p = planWorkbookLinks(make());
    expect(p.valid).toBe(true);
    expect(p.items).toHaveLength(1);
    expect(p.items[0].toRow).toBe(11);
    expect(p.items[0].formulaAtFirstRow).toContain("XLOOKUP(A2,'Produtos'!$A$2:$A$11");
  });
  it("bloqueia coluna manual", () => {
    const w = make(); w.sheets[1].columns[1].inputMode = "manual";
    expect(planWorkbookLinks(w).issues.some(i => i.code === "LINK_TARGET_NOT_CALCULATED")).toBe(true);
  });
  it("bloqueia fórmula fill concorrente", () => {
    const w = make(); w.sheets[1].formulas = [{ mode: "fill", key: "valor", expression: "SUM(A{row}:A{row})", fromRow: 2, toRow: 11 }];
    expect(planWorkbookLinks(w).issues.some(i => i.code === "LINK_FORMULA_COLLISION")).toBe(true);
  });
  it("bloqueia valor fixo na coluna vinculada", () => {
    const w = make(); w.sheets[1].rows[0].valor = 20;
    expect(planWorkbookLinks(w).issues.some(i => i.code === "LINK_FIXED_VALUE")).toBe(true);
  });
  it("bloqueia vínculo que usa a própria coluna como chave", () => {
    const w = make(); w.sheets[1].links![0].targetKeyColumn = "valor";
    expect(planWorkbookLinks(w).issues.some(i => i.code === "LINK_SELF_REFERENCE")).toBe(true);
  });
});
