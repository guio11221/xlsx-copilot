import { describe, expect, it } from "vitest";
import { expandNames, usableNames } from "../src/names.ts";

const names = usableNames(
  [
    { name: "Taxa", formula: "Config!$B$1" },
    { name: "Vendas", formula: "'Ano 2026'!$C$2:$C$9" },
    { name: "Dobro", formula: "Taxa*2" },
    { name: "Relativo", formula: "A1" },
    { name: "Quebrado", formula: "Config!#REF!" },
    { name: "Local", formula: "$A$1" },
    { name: "Local", formula: "$B$1", sheet: "Resumo" },
    { name: "Local", formula: "$C$1", sheet: "Outra" },
    { name: "Eu", formula: "Eu+1" },
  ],
  "Resumo",
);

describe("nomes definidos", () => {
  it.each([
    ["Taxa*2", "Config!$B$1*2"],
    ["SUM(vendas)", "SUM('Ano 2026'!$C$2:$C$9)"],
    ["A1/Dobro", "A1/(Config!$B$1*2)"],
    ["Local", "$B$1"],
    ['"Taxa"&Taxa', '"Taxa"&Config!$B$1'],
    ["'Taxa'!A1+Taxa!A1+Taxa(1)", "'Taxa'!A1+Taxa!A1+Taxa(1)"],
    ["Relativo+Quebrado", "Relativo+Quebrado"],
    ["Taxas+MinhaTaxa+Taxa.x", "Taxas+MinhaTaxa+Taxa.x"],
  ])("%s → %s", (formula, expected) => expect(expandNames(formula, names)).toBe(expected));

  it("não anda em círculo para sempre", () => expect(expandNames("Eu", names).length).toBeLessThan(100));
});
