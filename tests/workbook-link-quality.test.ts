import { describe, expect, it } from "vitest";
import { inspectLinkQuality } from "../lib/workbook-link-quality";
import type { WorkbookModel } from "../lib/types";
const sample = (): WorkbookModel => ({
  name: "Teste", description: "Qualidade", category: "Personalizada",
  sheets: [
    { id: "produtos", name: "Produtos", preparedRows: 20, rows: [{ codigo: "P1", nome: "Mouse" }],
      columns: [{ key: "codigo", label: "Código", type: "text", inputMode: "manual" }, { key: "nome", label: "Nome", type: "text", inputMode: "manual" }], formulas: [] },
    { id: "estoque", name: "Estoque Atual", preparedRows: 20, rows: [{ codigo: "P1" }],
      columns: [{ key: "codigo", label: "Código", type: "text", inputMode: "manual" }, { key: "nome", label: "Nome", type: "text", inputMode: "calculated" }], formulas: [],
      links: [{ targetColumnKey: "nome", sourceSheetId: "produtos", sourceColumnKey: "nome", targetKeyColumn: "codigo", sourceKeyColumn: "codigo", onMissing: "blank" }] },
  ],
});
describe("qualidade dos vínculos", () => {
  it("reconhece coluna calculada coberta por vínculo válido", () => {
    const report = inspectLinkQuality(sample());
    expect(report.valid).toBe(true);
    expect(report.declared).toBe(1);
    expect(report.covers("estoque", "nome")).toBe(true);
  });
  it("não considera válido vínculo com origem inexistente", () => {
    const book = sample(); book.sheets[1].links![0].sourceSheetId = "inexistente";
    const report = inspectLinkQuality(book);
    expect(report.valid).toBe(false);
    expect(report.covers("estoque", "nome")).toBe(false);
  });
});
