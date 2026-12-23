import type { CompiledChart } from "@xlsx-copilot/core";
import { chartXml, drawingXml } from "./chart-xml.ts";
import type { Package, Relationship } from "./package.ts";

/**
 * Grava os gráficos: um desenho por aba, que diz onde cada um fica, e um
 * arquivo por gráfico.
 */
export class ChartParts {
  readonly #file: Package;
  #drawings = 0;
  #charts = 0;

  constructor(file: Package) {
    this.#file = file;
  }

  /** @returns a ligação que a aba precisa ter com o desenho */
  add(charts: readonly CompiledChart[]): Relationship {
    const links = charts.map((chart, index): Relationship => {
      const name = `chart${++this.#charts}.xml`;
      this.#file.add(`xl/charts/${name}`, "drawingml.chart", chartXml(chart));
      return { id: `rId${index + 1}`, type: "chart", target: `../charts/${name}` };
    });
    const name = `drawing${++this.#drawings}.xml`;
    this.#file.add(`xl/drawings/${name}`, "drawing", drawingXml(charts), links);
    return { id: "rId1", type: "drawing", target: `../drawings/${name}` };
  }
}
