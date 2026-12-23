import type { ChartType } from "@xlsx-copilot/core";
import type { ReactNode } from "react";
import { Icon } from "../icons/Icon.tsx";

/** Nomes e ícones dos tipos de gráfico, na ordem em que aparecem nos menus. */
export const CHART_TYPES: Record<ChartType, { label: string; icon: ReactNode }> = {
  column: { label: "Colunas", icon: <Icon name="columnChart" /> },
  bar: { label: "Barras", icon: <Icon name="barChart" /> },
  line: { label: "Linhas", icon: <Icon name="lineChart" /> },
  area: { label: "Área", icon: <Icon name="areaChart" /> },
  pie: { label: "Pizza", icon: <Icon name="pieChart" /> },
  doughnut: { label: "Rosca", icon: <Icon name="doughnutChart" /> },
  scatter: { label: "Dispersão", icon: <Icon name="scatterChart" /> },
};

export const CHART_TYPE_LIST = Object.keys(CHART_TYPES) as ChartType[];

/** Pizza, rosca e dispersão não têm séries para empilhar. */
export const canStack = (type: ChartType): boolean => type === "column" || type === "bar" || type === "line" || type === "area";
/** Pizza e rosca não têm eixos. */
export const hasAxes = (type: ChartType): boolean => type !== "pie" && type !== "doughnut";
