import type { ChartType } from "@xlsx-copilot/core";
import { DataArea20Regular, DataBarHorizontal20Regular, DataBarVertical20Regular, DataLine20Regular, DataPie20Regular, DataScatter20Regular, DataSunburst20Regular } from "@fluentui/react-icons";
import type { ReactNode } from "react";

/** Nomes e ícones dos tipos de gráfico, na ordem em que aparecem nos menus. */
export const CHART_TYPES: Record<ChartType, { label: string; icon: ReactNode }> = {
  column: { label: "Colunas", icon: <DataBarVertical20Regular /> },
  bar: { label: "Barras", icon: <DataBarHorizontal20Regular /> },
  line: { label: "Linhas", icon: <DataLine20Regular /> },
  area: { label: "Área", icon: <DataArea20Regular /> },
  pie: { label: "Pizza", icon: <DataPie20Regular /> },
  doughnut: { label: "Rosca", icon: <DataSunburst20Regular /> },
  scatter: { label: "Dispersão", icon: <DataScatter20Regular /> },
};

export const CHART_TYPE_LIST = Object.keys(CHART_TYPES) as ChartType[];

/** Pizza, rosca e dispersão não têm séries para empilhar. */
export const canStack = (type: ChartType): boolean => type === "column" || type === "bar" || type === "line" || type === "area";
/** Pizza e rosca não têm eixos. */
export const hasAxes = (type: ChartType): boolean => type !== "pie" && type !== "doughnut";
