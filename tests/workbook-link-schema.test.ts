import { describe, expect, it } from "vitest";
import { sheetLinkSchema } from "../lib/workbook-link-schema";

const valid = {
  targetColumnKey: "estoqueInicial",
  sourceSheetId: "produtos",
  sourceColumnKey: "estoqueInicial",
  targetKeyColumn: "codigo",
  sourceKeyColumn: "codigo",
  onMissing: "blank",
};

describe("schema declarativo de vínculos", () => {
  it("aceita relação por chave", () => expect(sheetLinkSchema.safeParse(valid).success).toBe(true));
  it("rejeita propriedade extra", () => {
    const result = sheetLinkSchema.safeParse({
      ...valid,
      formula: 'WEBSERVICE("x")',
    });

    expect(result.success).toBe(false);
  });
  it("rejeita origem vazia", () => expect(sheetLinkSchema.safeParse({ ...valid, sourceSheetId: "" }).success).toBe(false));
  it("rejeita comportamento desconhecido", () => expect(sheetLinkSchema.safeParse({ ...valid, onMissing: "execute" }).success).toBe(false));
});
