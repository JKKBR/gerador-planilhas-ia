import { describe, expect, it } from "vitest";
import { inspectWorkbookConsistency } from "../lib/workbook-consistency";
import type { WorkbookModel } from "../lib/types";
function make(entry: string, exit: string): WorkbookModel {
  return {
    name: "Controle", description: "Teste", category: "Estoque",
    sheets: [{
      id: "s1", name: "Estoque Atual", preparedRows: 15, rows: [],
      columns: [
        { key: "codigo", label: "Código", type: "text", inputMode: "manual" },
        { key: "entradas", label: "Entradas", type: "number", inputMode: "calculated" },
        { key: "saidas", label: "Saídas", type: "number", inputMode: "calculated" },
      ],
      formulas: [
        { mode: "fill", key: "entradas", fromRow: 2, toRow: 16, expression: entry },
        { mode: "fill", key: "saidas", fromRow: 2, toRow: 16, expression: exit },
      ],
    }],
  };
}
describe("consistência de movimentações", () => {
  it("avisa quando entradas e saídas usam fórmula idêntica", () => {
    expect(inspectWorkbookConsistency(make("SUMIF(A2:A16,B2,C2:C16)", "SUMIF(A2:A16,B2,C2:C16)"))).toHaveLength(1);
  });
  it("não acusa fórmulas com critérios distintos", () => {
    expect(inspectWorkbookConsistency(make('SUMIFS(E2:E16,C2:C16,A2,B2:B16,"Entrada")', 'SUMIFS(E2:E16,C2:C16,A2,B2:B16,"Saída")'))).toHaveLength(0);
  });
  it("não acusa planilha sem colunas de movimentação", () => {
    const book = make("SUM(A2:A16)", "SUM(A2:A16)");
    book.sheets[0].columns[1].label = "Compras";
    expect(inspectWorkbookConsistency(book)).toHaveLength(0);
  });
});
