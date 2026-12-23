import type { ChartType, CompiledChart } from "@xlsx-copilot/core";
import { Add16Regular, Dismiss16Regular } from "@fluentui/react-icons";
import { checkChartRange, normalizeChartRange } from "../document/charts.ts";
import { DraftField, Field, TextField } from "../inspector/fields.tsx";
import { ColorPicker } from "../shell/ColorPicker.tsx";
import { PopoverButton } from "../shell/controls.tsx";
import type { ChartActions } from "./chart-actions.ts";
import { canStack, CHART_TYPE_LIST, CHART_TYPES, hasAxes } from "./types.tsx";

interface ChartFieldsProps {
  charts: ChartActions;
  compiled: CompiledChart | undefined;
  sheetNames: readonly string[];
  /** Erro de um campo do gráfico, como `.categories`. */
  errorAt: (field: string) => string | undefined;
}

const LEGENDS = { bottom: "Embaixo", top: "Em cima", right: "À direita", left: "À esquerda", none: "Sem legenda" } as const;
const ignore = () => undefined;

/** Propriedades do gráfico selecionado. */
export function ChartFields({ charts, compiled, sheetNames, errorAt }: ChartFieldsProps) {
  const chart = charts.current!;
  const { type, series } = chart;
  const isRound = !hasAxes(type);
  const check = (text: string) => checkChartRange(text, sheetNames);

  return (
    // Ao trocar de gráfico, os campos começam do zero.
    <div key={chart.id} className="chart-fields">
      <Field label="Tipo">
        {(props) => (
          <select {...props} value={type} onChange={(event) => charts.change({ type: event.target.value as ChartType })}>
            {CHART_TYPE_LIST.map((id) => (
              <option key={id} value={id}>{CHART_TYPES[id].label}</option>
            ))}
          </select>
        )}
      </Field>
      {canStack(type) && (
        <Field label="Séries">
          {(props) => (
            <select {...props} value={chart.stack ?? "none"} onChange={(event) => charts.change({ stack: event.target.value === "none" ? null : (event.target.value as "normal") })}>
              <option value="none">{type === "column" || type === "bar" ? "Lado a lado" : "Sobrepostas"}</option>
              <option value="normal">Empilhadas</option>
              <option value="percent">Empilhadas até 100%</option>
            </select>
          )}
        </Field>
      )}
      <TextField label="Título" value={chart.title ?? ""} error={errorAt(".title")} onChange={(title, mergeKey) => charts.change({ title: title.slice(0, 255) || null }, mergeKey)} />

      <h2>Dados</h2>
      <DraftField
        label={type === "scatter" ? "Valores de X" : isRound ? "Nomes das fatias" : "Categorias"}
        value={chart.categories ?? ""}
        error={errorAt(".categories")}
        validate={(text) => (text === "" ? undefined : check(text))}
        normalize={normalizeChartRange}
        onCommit={(categories) => charts.change({ categories: categories || null })}
      />
      {series.map((item, index) => {
        const color = charts.colorOf(index);
        const isIgnored = isRound && index > 0;
        return (
          <fieldset key={index} className={isIgnored ? "ignored" : undefined}>
            <legend>{compiled?.series[index]?.name || `Série ${index + 1}`}</legend>
            {!isRound && (
              <PopoverButton label={`Cor da série ${index + 1}`} icon={<i className="chart-color" style={{ background: color }} />} onClosed={ignore}>
                {(close) => (
                  <ColorPicker
                    value={item.color}
                    noneLabel="Cor automática"
                    onPick={(picked) => {
                      charts.changeSeries(index, { color: picked });
                      close();
                    }}
                  />
                )}
              </PopoverButton>
            )}
            <button type="button" className="icon-button" aria-label={`Remover a série ${index + 1}`} title="Remover a série" onClick={() => charts.removeSeries(index)}>
              <Dismiss16Regular />
            </button>
            <DraftField
              label="Nome"
              value={item.nameFrom ? `=${item.nameFrom}` : (item.name ?? "")}
              error={errorAt(`.series[${index}].name`) ?? errorAt(`.series[${index}].nameFrom`)}
              validate={(text) => (text.startsWith("=") ? checkChartRange(normalizeChartRange(text), sheetNames, true) : undefined)}
              onCommit={(text) => charts.changeSeries(index, text.startsWith("=") ? { nameFrom: normalizeChartRange(text), name: null } : { name: text.slice(0, 255) || null, nameFrom: null })}
            />
            <DraftField
              label="Valores"
              value={item.values}
              error={errorAt(`.series[${index}].values`)}
              validate={check}
              normalize={normalizeChartRange}
              onCommit={(values) => charts.changeSeries(index, { values })}
            />
          </fieldset>
        );
      })}
      {isRound && series.length > 1 && <p className="hint">Pizza e rosca mostram só a primeira série.</p>}
      <div className="actions">
        <button type="button" onClick={charts.addSeries}>
          <Add16Regular /> Adicionar série
        </button>
      </div>

      <h2>Elementos</h2>
      <Field label="Legenda">
        {(props) => (
          <select {...props} value={chart.legend ?? compiled?.legend ?? "none"} onChange={(event) => charts.change({ legend: event.target.value as keyof typeof LEGENDS })}>
            {Object.entries(LEGENDS).map(([id, label]) => (
              <option key={id} value={id}>{label}</option>
            ))}
          </select>
        )}
      </Field>
      <label className="check">
        <input type="checkbox" checked={chart.labels ?? false} onChange={(event) => charts.change({ labels: event.target.checked || null })} />
        {isRound ? "Mostrar as porcentagens" : "Mostrar os valores"}
      </label>
      {type === "bar" && (
        <label className="check">
          <input type="checkbox" checked={chart.firstAtBottom ?? false} onChange={(event) => charts.change({ firstAtBottom: event.target.checked || null })} />
          Primeira categoria embaixo
        </label>
      )}
      {!isRound && (
        <>
          <TextField label="Título das categorias" value={chart.categoryTitle ?? ""} error={errorAt(".categoryTitle")} onChange={(text, mergeKey) => charts.change({ categoryTitle: text.slice(0, 255) || null }, mergeKey)} />
          <TextField label="Título dos valores" value={chart.valueTitle ?? ""} error={errorAt(".valueTitle")} onChange={(text, mergeKey) => charts.change({ valueTitle: text.slice(0, 255) || null }, mergeKey)} />
        </>
      )}
      <div className="actions">
        <button type="button" onClick={charts.remove}>Excluir gráfico</button>
      </div>
    </div>
  );
}
