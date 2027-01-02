import { describe, expect, it } from "vitest";
import { buildLinkFormula, validateWorkbookLinks, type LinkedWorkbook } from "../lib/workbook-links";
const model = (): LinkedWorkbook => ({
  name: "Teste", description: "Vínculos", category: "Personalizada",
  sheets: [
    {
      id: "prod", name: "Produtos", preparedRows: 100, rows: [{ codigo: "P1", valor: 20 }], columns: [
        { key: "codigo", label: "Código", type: "text", inputMode: "manual" },
        { key: "valor", label: "Valor", type: "number", inputMode: "manual" },
      ], formulas: []
    },
    {
      id: "estoque", name: "Estoque Atual", preparedRows: 100, rows: [], columns: [
        { key: "codigo", label: "Código", type: "text", inputMode: "manual" },
        { key: "valor", label: "Valor", type: "number", inputMode: "calculated" },
      ], formulas: [], links: [{ targetColumnKey: "valor", sourceSheetId: "prod", sourceColumnKey: "valor", targetKeyColumn: "codigo", sourceKeyColumn: "codigo", onMissing: "blank" }]
    },
  ],
});
describe("vínculos por chave", () => {
  it("gera XLOOKUP com intervalos absolutos e chave local", () => {
    const m = model();

    expect(
      buildLinkFormula(m, "estoque", m.sheets[1].links![0], 2)
    ).toBe(
      'IF(A2="","",_xlfn.XLOOKUP(A2,\'Produtos\'!$A$2:$A$101,\'Produtos\'!$B$2:$B$101,""))'
    );
  });
  it("valida vínculo existente", () => expect(validateWorkbookLinks(model())).toEqual([]));
  it("bloqueia aba inexistente", () => { const m = model(); m.sheets[1].links![0].sourceSheetId = "ausente"; expect(validateWorkbookLinks(m).some(i => i.code === "LINK_SOURCE_NOT_FOUND")).toBe(true); });
  it("avisa chave duplicada", () => { const m = model(); m.sheets[0].rows.push({ codigo: "P1", valor: 30 }); expect(validateWorkbookLinks(m).some(i => i.code === "LINK_DUPLICATE_SOURCE_KEY")).toBe(true); });
  it("bloqueia ciclo", () => { const m = model(); m.sheets[0].links = [{ ...m.sheets[1].links![0], sourceSheetId: "estoque" }]; expect(validateWorkbookLinks(m).some(i => i.code === "LINK_CYCLE")).toBe(true); });
});
