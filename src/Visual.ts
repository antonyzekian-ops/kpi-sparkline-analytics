"use strict";

import "./../style/visual.less";
import powerbi from "powerbi-visuals-api";

import { textMeasurementService } from "powerbi-visuals-utils-formattingutils";
import { valueFormatter } from "powerbi-visuals-utils-formattingutils";

import VisualConstructorOptions = powerbi.extensibility.visual.VisualConstructorOptions;
import VisualUpdateOptions = powerbi.extensibility.visual.VisualUpdateOptions;
import EnumerateVisualObjectInstancesOptions = powerbi.EnumerateVisualObjectInstancesOptions;
import VisualObjectInstance = powerbi.VisualObjectInstance;
import DataView = powerbi.DataView;

import { FormattingSettingsService } from "powerbi-visuals-utils-formattingmodel";
import { VisualFormattingSettingsModel } from "./settings";


type TextProps = {
  text?: string;
  fontFamily: string;
  fontSize: string;
  fontWeight?: string;
  fontStyle?: string;
  fontVariant?: string;
  whiteSpace?: string;
};

type Fill = { solid?: { color?: string } };

interface Settings {
  padding: number;
  compress: boolean; // (legacy interne)

  displayMode: "compact" | "normal" | "details";
  detailsColumns: number;
  detailsRowHeight: number;

  headerShowTitle: boolean;
  headerTitleFontSize: number;
  headerTitleColor: string;

  kpiShow: boolean;
  kpiFontSize: number;
  kpiColor: string;

  labelShow: boolean;
  labelFontSize: number;
  labelColor: string;
  labelMaxItems: number;
  labelFallback: string;

  chartShowAxes: boolean;
  chartShowGrid: boolean;
  chartYStartAtZero: boolean;
  chartXTicks: number; // conservé (pane), mais plus utilisé par l’axe X standard
  chartYTicks: number;
  chartAxisColor: string;
  chartGridColor: string;
  chartGridOpacity: number;

  lineSmooth: boolean;
  lineWidth: number;
  lineAutoColor: boolean;
  lineUpColor: string;
  lineDownColor: string;
  lineFlatColor: string;

  lastBoxShow: boolean;
  lastBoxFontSize: number;
  lastBoxTextColor: string;
  lastBoxBgColor: string;
  lastBoxBorderColor: string;

  hoverEnabled: boolean;
  hoverCrossColor: string;
  hoverCrossOpacity: number;
  hoverDotRadius: number;
  hoverDotColor: string;
  hoverBoxBg: string;
  hoverBoxBorder: string;
}

// UX thresholds centralisés
const UX = {
  MIN_VIEW_W: 40,
  MIN_VIEW_H: 28,

  INTER_GAP: 10,
  LABEL_TO_KPI_GAP: 10,

  MIN_TEXT_AREA_W: 90,
  MIN_KPI_AREA_W: 70,
  MIN_LABEL_AREA_W: 40,

  MIN_KPI_FONT: 8,
  MIN_LABEL_FONT: 8,
  MIN_STACK_VALUE_FONT: 8,
  MIN_STACK_SIGN_FONT: 7,
  MIN_PCT_FONT: 8,

  MIN_DRAWABLE_TEXT_W: 18,
  MIN_DRAWABLE_LABEL_W: 26,

  SPARK_RATIO_W: 0.38,
  SPARK_MIN_W: 75,
  SPARK_MAX_W: 220,
  SPARK_MIN_H: 20,
  SPARK_MAX_H: 44,
  SPARK_HIDE_W: 65,
  SPARK_HIDE_H: 18,

  TICK_H: 4,
  AXIS_SAFE_PAD: 6,
  X_TICKS_HARD_MAX: 12,

  HOVER_MAX_W: 360,
  HOVER_MIN_W: 140,
  HOVER_OFFSET: 10,

  HEADER_MIN_GAP: 12,
  HEADER_MAX_GAP_MULT: 4,

  LASTBOX_W: 62,
  LASTBOX_H: 44,

  BBOX_MARGIN: 1.0
};

// Axe X standard: 1 ligne -> 1/2 -> stagger 2 lignes (toutes les valeurs)
type XAxisPlan = {
  stride: 1 | 2;       // 1 = tous, 2 = un sur deux
  stagger: boolean;    // true = 2 lignes alternées (on ne l’utilisera plus en mode "trop étroit")
  vertical: boolean;   // true = labels tournés à 90° sous l’axe
  bottomPad: number;   // padding bas nécessaire
  fontSize: number;
  labelPad: number;
};

export class Visual implements powerbi.extensibility.visual.IVisual {
  
  private formattingSettingsService: FormattingSettingsService;
  private formattingSettings: VisualFormattingSettingsModel;
  private root: HTMLDivElement;
  private rootSvg: SVGSVGElement;
  private layer: SVGElement;
  private currentCategoryItems: string[] = [];

  private settings: Settings = {
    padding: 6,
    compress: false,

    displayMode: "compact",
    detailsColumns: 2,
    detailsRowHeight: 90,

    headerShowTitle: true,
    headerTitleFontSize: 12,
    headerTitleColor: "#111111",

    kpiShow: true,
    kpiFontSize: 32,
    kpiColor: "#111111",

    labelShow: true,
    labelFontSize: 12,
    labelColor: "#777777",
    labelMaxItems: 6,
    labelFallback: "Total",

    chartShowAxes: true,
    chartShowGrid: true,
    chartYStartAtZero: true,
    chartXTicks: 6,
    chartYTicks: 5,
    chartAxisColor: "#666666",
    chartGridColor: "#cfcfcf",
    chartGridOpacity: 0.35,

    lineSmooth: true,
    lineWidth: 2,
    lineAutoColor: true,
    lineUpColor: "#d32f2f",
    lineDownColor: "#2e7d32",
    lineFlatColor: "#111111",

    lastBoxShow: true,
    lastBoxFontSize: 12,
    lastBoxTextColor: "#111111",
    lastBoxBgColor: "#ffffff",
    lastBoxBorderColor: "#e0e0e0",

    hoverEnabled: true,
    hoverCrossColor: "#808080",
    hoverCrossOpacity: 0.75,
    hoverDotRadius: 4,
    hoverDotColor: "",
    hoverBoxBg: "#ffffff",
    hoverBoxBorder: "#d0d0d0"
  };

  constructor(options: VisualConstructorOptions) {
	this.formattingSettingsService = new FormattingSettingsService();
	this.formattingSettings = new VisualFormattingSettingsModel();
    this.root = document.createElement("div");
    this.root.style.width = "100%";
    this.root.style.height = "100%";
    this.root.style.overflow = "hidden";
    options.element.appendChild(this.root);

    this.rootSvg = document.createElementNS("http://www.w3.org/2000/svg", "svg");
    this.rootSvg.setAttribute("width", "100%");
    this.rootSvg.setAttribute("height", "100%");
    this.root.appendChild(this.rootSvg);

    // couche de dessin courante (peut basculer sur un <g> pour les cartes Détails)
    this.layer = this.rootSvg;
  }


public update(options: VisualUpdateOptions): void {
  while (this.rootSvg.firstChild) this.rootSvg.removeChild(this.rootSvg.firstChild);
  this.layer = this.rootSvg;

  const dv: DataView | undefined = options.dataViews && options.dataViews[0];
  const vw = Math.max(0, options.viewport.width ?? 360);
  const vh = Math.max(0, options.viewport.height ?? 200);
  this.rootSvg.setAttribute("viewBox", `0 0 ${vw} ${vh}`);

  this.readSettings(dv);
  

this.formattingSettings =
    this.formattingSettingsService.populateFormattingSettingsModel(
        VisualFormattingSettingsModel,
        options.dataViews[0]   
    );


  if (vw < UX.MIN_VIEW_W || vh < UX.MIN_VIEW_H) return;

  const cat = dv?.categorical;
  const trendCol = cat?.categories?.[0];
  const valCols = cat?.values;

  if (!trendCol || !trendCol.values) {
    this.drawCenteredText("Ajoute un champ dans 'Trendline axis'", vw, vh, 12, "#666");
    return;
  }
  if (!valCols || (valCols as any).length === 0) {
    this.drawCenteredText("Ajoute une mesure dans 'Measure'", vw, vh, 12, "#666");
    return;
  }

  const padding = Math.max(0, this.settings.padding);
  const centerX = vw / 2;

  const trendValues = trendCol.values as any[];
  const n = trendValues.length;

  if (n < 2) {
    this.drawCenteredText("Pas assez de points pour tracer une courbe", vw, vh, 12, "#666");
    return;
  }

  type DVCol = powerbi.DataViewValueColumn;

  const groups: any[] = (typeof (valCols as any).grouped === "function")
    ? ((valCols as any).grouped() || [])
    : [];

  const readNums = (col: DVCol | undefined): number[] => {
    const raw = (col?.values ?? []) as any[];
    const out = new Array(n);
    for (let i = 0; i < n; i++) {
      const v = raw[i];
      const num = v == null ? 0 : Number(v);
      out[i] = isFinite(num) ? num : 0;
    }
    return out;
  };

  const seriesList: { name: string; values: number[]; open: number[]; closed: number[] }[] = [];

  // Fallback si group.by n'est pas actif
  if (!groups || groups.length === 0) {
    const flatCols: DVCol[] = (((valCols as any).values ?? (valCols as any)) as DVCol[]);
    const mainCols = flatCols.filter(c => c?.source?.roles?.measure);
    const openCols = flatCols.filter(c => c?.source?.roles?.openPoints);
    const closedCols = flatCols.filter(c => c?.source?.roles?.closedPoints);

    for (let k = 0; k < mainCols.length; k++) {
      const mcol = mainCols[k];
      const name = mcol?.source?.displayName ?? `Série ${k + 1}`;
      const values = readNums(mcol);

      let open: number[];
      if (openCols.length === mainCols.length) open = readNums(openCols[k]);
      else if (openCols.length === 1) open = readNums(openCols[0]);
      else open = new Array(n).fill(0);

      let closed: number[];
      if (closedCols.length === mainCols.length) closed = readNums(closedCols[k]);
      else if (closedCols.length === 1) closed = readNums(closedCols[0]);
      else closed = new Array(n).fill(0);

      seriesList.push({ name, values, open, closed });
    }
  } else {
    for (const g of groups) {
      const cols: DVCol[] = (g.values ?? []) as DVCol[];
      const mainCol = cols.find(c => c?.source?.roles?.measure);
      const openCol = cols.find(c => c?.source?.roles?.openPoints);
      const closedCol = cols.find(c => c?.source?.roles?.closedPoints);

      const values = readNums(mainCol);
      const open = readNums(openCol);
      const closed = readNums(closedCol);

      const name = (g.name == null) ? (mainCol?.source?.displayName ?? "") : String(g.name);
      seriesList.push({ name, values, open, closed });
    }
  }

  if (seriesList.length === 0) {
    this.drawCenteredText("Ajoute une Catégorie (séries) et des mesures", vw, vh, 12, "#666");
    return;
  }

  const anyCols: DVCol[] = (groups && groups.length > 0)
    ? ((groups[0].values ?? []) as DVCol[])
    : (((valCols as any).values ?? (valCols as any)) as DVCol[]);

  const mainCol0 = anyCols.find(c => c?.source?.roles?.measure);
  const openCol0 = anyCols.find(c => c?.source?.roles?.openPoints);
  const closedCol0 = anyCols.find(c => c?.source?.roles?.closedPoints);

  const measureName = mainCol0?.source?.displayName ?? "";
  const mainFormatter = valueFormatter.create({ format: mainCol0?.source?.format ?? "" });
  const openFormatter = valueFormatter.create({ format: openCol0?.source?.format ?? "" });
  const closedFormatter = valueFormatter.create({ format: closedCol0?.source?.format ?? "" });

  const selectedCats = this.distinctStrings(seriesList.map(ss => ss.name).filter(s => s && s.trim().length > 0));

  this.currentCategoryItems = selectedCats;
  const categoryLabel = selectedCats.length ? selectedCats.join(", ") : this.settings.labelFallback;

  const { totalMain, totalOpen, totalClosed } = this.computeTotals(seriesList, n);

	const deltaInfo = this.computeDelta(totalMain);

	const lastValue = deltaInfo.lastValue;
	const prevValue = deltaInfo.prevValue;
	const delta = deltaInfo.delta;
	const pctText = deltaInfo.pctText;

	const deltaColor = this.getDeltaColor(delta);

  let lineColor = this.settings.lineFlatColor;
  if (this.settings.lineAutoColor) {
    if (lastValue > prevValue) lineColor = this.settings.lineUpColor;
    else if (lastValue < prevValue) lineColor = this.settings.lineDownColor;
    else lineColor = this.settings.lineFlatColor;
  }

  const mode = this.settings.displayMode;

  if (mode === "details") {
    const cards = seriesList.map(ss => ({ name: ss.name, values: ss.values, open: ss.open, closed: ss.closed }));
    this.drawDetails(
      vw, vh, padding, centerX,
      categoryLabel,
      measureName,
      trendValues,
      totalMain,
      totalOpen,
      totalClosed,
      mainFormatter,
      openFormatter,
      closedFormatter,
      pctText,
      deltaColor,
      lineColor,
      cards
    );
    return;
  }

  if (mode === "compact") {
    this.drawCompact(
      vw, vh, padding,
      categoryLabel,
      trendValues,
      totalMain,
      totalOpen,
      totalClosed,
      mainFormatter,
      openFormatter,
      closedFormatter,
      pctText,
      deltaColor,
      lineColor
    );
    return;
  }

  this.drawNormal(
    vw, vh, padding, centerX,
    categoryLabel, measureName,
    trendValues,
    totalMain,
    totalOpen,
    totalClosed,
    mainFormatter,
    openFormatter,
    closedFormatter,
    pctText,
    deltaColor,
    lineColor
  );
}

  // -------------------- Compact (pas de labels X, seulement ticks) --------------------
// -------------------- Compact : layout linéaire + gap dynamique comme en Normal --------------------
private drawCompact(
  vw: number,
  vh: number,
  padding: number,
  categoryLabel: string,
  trendValues: any[],
  totalMain: number[],
  totalOpen: number[],
  totalClosed: number[],
  mainFormatter: any,
  openFormatter: any,
  closedFormatter: any,
  pctText: string,
  deltaColor: string,
  lineColor: string
): void {
  const clamp = (v: number, a: number, b: number) => Math.max(a, Math.min(b, v));
  const n = totalMain.length;

  const availW = Math.max(0, vw - 2 * padding);
  const availH = Math.max(0, vh - 2 * padding);
  if (availW <= 10 || availH <= 10) return;

  // ---- Texts (valeurs finales) ----
  const labelText = (this.settings.labelShow ? (categoryLabel ?? "") : "").trim();
  const kpiText = mainFormatter.format(totalMain[n - 1] ?? 0);
  const openText = openFormatter.format(totalOpen[n - 1] ?? 0);
  const closedText = closedFormatter.format(totalClosed[n - 1] ?? 0);

  // ---- base font comme ton code actuel (dynamique avec vh) ----
  let font = Math.min(this.settings.kpiFontSize, Math.max(UX.MIN_KPI_FONT, Math.floor(vh * 0.45)));

  // ---- règles de gap comme en mode normal ----
  const minGap = UX.HEADER_MIN_GAP;                 // même constante que normal
  const maxGap = minGap * UX.HEADER_MAX_GAP_MULT;   // idem

  // ---- graph sizing (comme ton compact) ----
  const graphMinW = UX.SPARK_MIN_W;
  const graphMaxW = UX.SPARK_MAX_W;

  // Helpers mesure
  const W = (s: string, fs: number) => this.measureTextWidthSingle(s ?? "", fs);

  type Mode = "full" | "noStack" | "kpiOnly";

  const measureStackW = (fs: number) => {
    const valueFs = Math.max(UX.MIN_STACK_VALUE_FONT, Math.round(fs * 0.55));
    const signFs = Math.max(UX.MIN_STACK_SIGN_FONT, Math.round(valueFs * 0.70));
    const signW = Math.max(W("+", signFs), W("-", signFs));
    const valW = Math.max(W(openText, valueFs), W(closedText, valueFs));
    return { stackW: signW + 2 + valW, valueFs, signFs };
  };

  // Essaye de trouver une solution qui rentre : police ↓ puis mode ↓
  const tryLayout = (fs: number, mode: Mode) => {
    const items: { key: string; w: number }[] = [];

    if (labelText) items.push({ key: "label", w: W(labelText, fs) });

    items.push({ key: "kpi", w: W(kpiText, fs) });

    if (mode !== "kpiOnly") items.push({ key: "pct", w: W(pctText, fs) });

    let stackInfo = { stackW: 0, valueFs: 0, signFs: 0 };
    if (mode === "full") {
      stackInfo = measureStackW(fs);
      items.push({ key: "stack", w: stackInfo.stackW });
    }

    // graph : ratio cible, mais on le réduit si besoin
    let graphW = clamp(Math.round(availW * UX.SPARK_RATIO_W), graphMinW, graphMaxW);
    items.push({ key: "graph", w: graphW });

    const gapsCount = Math.max(1, items.length - 1);

    // 1) Est-ce que ça rentre avec minGap ?
    const sumW = items.reduce((a, b) => a + b.w, 0);
    const needMin = sumW + gapsCount * minGap;

    // si ça ne rentre pas, on tente d’abord de réduire le graphW jusqu’à graphMinW
    if (needMin > availW && graphW > graphMinW) {
      const overflow = needMin - availW;
      graphW = Math.max(graphMinW, graphW - overflow);
      items[items.length - 1].w = graphW;
    }

    const sumW2 = items.reduce((a, b) => a + b.w, 0);
    const needMin2 = sumW2 + gapsCount * minGap;

    if (needMin2 > availW) return null; // pas faisable à ce fs/mode

    // 2) Gap dynamique (comme normal)
    const remaining = availW - sumW2;
    const g = clamp(remaining / gapsCount, minGap, maxGap);

    return { fs, mode, items, g, graphW, stackInfo };
  };

  let best: ReturnType<typeof tryLayout> | null = null;
  const modes: Mode[] = ["full", "noStack", "kpiOnly"];

  for (const mode of modes) {
    for (let fs = font; fs >= UX.MIN_KPI_FONT; fs--) {
      const res = tryLayout(fs, mode);
      if (res) { best = res; break; }
    }
    if (best) break;
  }

  if (!best) return;

// ✅ Axe visuel commun (centre réel) : tout doit s'aligner sur cette ligne
const centerY = clamp(
  Math.round(vh / 2),
  padding + best.fs,
  vh - padding - best.fs
);

// ✅ Compensation baseline (car les textes sont en dominant-baseline="alphabetic")
// On décale la baseline pour que le CENTRE VISUEL du texte tombe sur centerY.
const TEXT_CENTER_RATIO = 0.38; // bon compromis Segoe UI
const baselineY = clamp(
  centerY + Math.round(best.fs * TEXT_CENTER_RATIO),
  padding + best.fs,
  vh - padding - 2
);

  // ---- Draw (séquentiel + gap unique) ----
  let x = padding;

  for (const it of best.items) {
    if (it.key === "label") {
      const t = this.makeText(labelText, x, baselineY, best.fs, this.settings.labelColor, "start", "alphabetic", 600);
      this.layer.appendChild(t);
      x += it.w + best.g;
      continue;
    }

    if (it.key === "kpi") {
      const t = this.makeText(kpiText, x, baselineY, best.fs, this.settings.kpiColor, "start", "alphabetic", 700);
      this.layer.appendChild(t);
      x += it.w + best.g;
      continue;
    }

    if (it.key === "pct") {
      const t = this.makeText(pctText, x, baselineY, best.fs, deltaColor, "start", "alphabetic", 700);
      this.layer.appendChild(t);
      x += it.w + best.g;
      continue;
    }

    if (it.key === "stack") {
      const valueFs = best.stackInfo.valueFs;
      const signFs = best.stackInfo.signFs;

      const stackG = document.createElementNS("http://www.w3.org/2000/svg", "g");
      this.drawOpenClosedMiniStack(
        stackG,
        x,
        baselineY,
        openText,
        closedText,
        this.settings.lineUpColor,
        this.settings.lineDownColor,
        valueFs,
        signFs
      );
      this.layer.appendChild(stackG);
      x += it.w + best.g;
      continue;
    }

    if (it.key === "graph") {
      const graphW = best.graphW;

      // hauteur graphique comme ton compact (lié à la police)
      const graphH = clamp(Math.round(1.2 * best.fs), UX.SPARK_MIN_H, UX.SPARK_MAX_H);
      if (graphW < UX.SPARK_HIDE_W || graphH < UX.SPARK_HIDE_H) return;

      const sparkX2 = clamp(Math.round(x), padding, vw - padding - graphW);
// ✅ Graphique centré sur le même axe visuel (centerY)
const sparkY = clamp(
  Math.round(centerY - graphH / 2),
  padding,
  vh - padding - graphH
);

      const innerPad = Math.ceil(Math.max(this.settings.lineWidth / 2, this.settings.hoverDotRadius, 3));
      if (graphW <= innerPad * 2 + 4 || graphH <= innerPad * 2 + 4) return;

      const yMin = 0;
      const maxV = Math.max(0, ...totalMain);
      const yMax = maxV <= 0 ? 1 : maxV * 1.12;

// Axe X (Y=0 au bon endroit)
const axisY = this.yScale(0, sparkY + innerPad, graphH - innerPad * 2, yMin, yMax);

const xAxis = document.createElementNS("http://www.w3.org/2000/svg", "line");


xAxis.setAttribute("x1", String(sparkX2 + innerPad));
xAxis.setAttribute("x2", String(sparkX2 + graphW - innerPad));
xAxis.setAttribute("y1", String(axisY));
xAxis.setAttribute("y2", String(axisY));
xAxis.setAttribute("stroke", "#c2c2c2");
xAxis.setAttribute("stroke-width", "1");
xAxis.setAttribute("stroke-opacity", "0.55");
this.layer.appendChild(xAxis);

// ✅ ticks adaptatifs : même logique que le mode normal (computeXAxisPlan), mais SANS labels
const usableW = graphW - innerPad * 2;

// On réutilise la logique du normal : stride=1 (tous), stride=2 (un sur deux), sinon vertical.
// En compact, on ne montre pas les labels, mais on garde la logique de densité.
const xFontForPlan = 10;
const xPlan = this.computeXAxisPlan(trendValues, usableW, xFontForPlan);

// En compact : on n'affiche que des ticks, en suivant le stride du plan.
// Si le plan normal bascule en vertical, on conserve juste la cadence (stride).
const idx: number[] = [];
for (let i = 0; i < n; i += xPlan.stride) idx.push(i);
if (idx[idx.length - 1] !== n - 1) idx.push(n - 1);

for (const i of idx) {
  const cx = this.xScale(i, sparkX2 + innerPad, usableW, n);
  const tick = document.createElementNS("http://www.w3.org/2000/svg", "line");
  tick.setAttribute("x1", String(cx));
  tick.setAttribute("x2", String(cx));
  tick.setAttribute("y1", String(axisY));
  tick.setAttribute("y2", String(axisY + UX.TICK_H));
  tick.setAttribute("stroke", "#b0b0b0");
  tick.setAttribute("stroke-width", "1");
  tick.setAttribute("stroke-opacity", "0.65");
  this.layer.appendChild(tick);
}

      const ptsSpark = this.computeSparklinePoints(
        totalMain,
        n,
        sparkX2 + innerPad,
        sparkY + innerPad,
        usableW,
        graphH - innerPad * 2,
        yMin,
        yMax
      );

      if (ptsSpark.length >= 2) {

this.drawLine(ptsSpark, lineColor);


        const lastPt = ptsSpark[ptsSpark.length - 1];
        const endDot = document.createElementNS("http://www.w3.org/2000/svg", "circle");
        endDot.setAttribute("cx", String(lastPt.x));
        endDot.setAttribute("cy", String(lastPt.y));
        endDot.setAttribute("r", "3");
        endDot.setAttribute("fill", lineColor);
        this.layer.appendChild(endDot);
      }

      if (this.settings.hoverEnabled) {
        this.attachHover(
          vw, vh,
          sparkX2, sparkY, graphW, graphH,
          ptsSpark,
          trendValues,
          totalMain,
          mainFormatter,
          categoryLabel,
          lineColor,
          true,
          true
        );
      }
    }
  }
}
  // -------------------- Format Pane --------------------

// -------------------- Format Pane --------------------
public enumerateObjectInstances(options: EnumerateVisualObjectInstancesOptions): VisualObjectInstance[] {
  const instances: VisualObjectInstance[] = [];
  const obj = options.objectName;

  if (obj === "displayMode") {
    const properties = (this.settings.displayMode === "details")
      ? { mode: this.settings.displayMode, detailsColumns: this.settings.detailsColumns, detailsRowHeight: this.settings.detailsRowHeight }
      : { mode: this.settings.displayMode };
    instances.push({ objectName: "displayMode", properties, selector: null });
  }

  if (obj === "general") {
    instances.push({ objectName: "general", properties: { padding: this.settings.padding }, selector: null });
  }

  if (obj === "header") {
    instances.push({
      objectName: "header",
      properties: {
        showTitle: this.settings.headerShowTitle,
        titleFontSize: this.settings.headerTitleFontSize,
        titleColor: { solid: { color: this.settings.headerTitleColor } }
      },
      selector: null
    });
  }

  if (obj === "kpi") {
    instances.push({
      objectName: "kpi",
      properties: {
        show: this.settings.kpiShow,
        fontSize: this.settings.kpiFontSize,
        color: { solid: { color: this.settings.kpiColor } }
      },
      selector: null
    });
  }

  if (obj === "label") {
    instances.push({
      objectName: "label",
      properties: {
        show: this.settings.labelShow,
        fontSize: this.settings.labelFontSize,
        color: { solid: { color: this.settings.labelColor } },
        maxItems: this.settings.labelMaxItems,
        fallback: this.settings.labelFallback
      },
      selector: null
    });
  }

  if (obj === "chart") {
    instances.push({
      objectName: "chart",
      properties: {
        showAxes: this.settings.chartShowAxes,
        showGrid: this.settings.chartShowGrid,
        yStartAtZero: this.settings.chartYStartAtZero,
        xTicks: this.settings.chartXTicks,
        yTicks: this.settings.chartYTicks,
        axisColor: { solid: { color: this.settings.chartAxisColor } },
        gridColor: { solid: { color: this.settings.chartGridColor } },
        gridOpacity: this.settings.chartGridOpacity
      },
      selector: null
    });
  }

  if (obj === "line") {
    instances.push({
      objectName: "line",
      properties: {
        smooth: this.settings.lineSmooth,
        lineWidth: this.settings.lineWidth,
        autoColor: this.settings.lineAutoColor,
        upColor: { solid: { color: this.settings.lineUpColor } },
        downColor: { solid: { color: this.settings.lineDownColor } },
        flatColor: { solid: { color: this.settings.lineFlatColor } }
      },
      selector: null
    });
  }

  if (obj === "lastBox") {
    instances.push({
      objectName: "lastBox",
      properties: {
        show: this.settings.lastBoxShow,
        fontSize: this.settings.lastBoxFontSize,
        textColor: { solid: { color: this.settings.lastBoxTextColor } },
        bgColor: { solid: { color: this.settings.lastBoxBgColor } },
        borderColor: { solid: { color: this.settings.lastBoxBorderColor } }
      },
      selector: null
    });
  }

  if (obj === "hover") {
    instances.push({
      objectName: "hover",
      properties: {
        enabled: this.settings.hoverEnabled,
        crossColor: { solid: { color: this.settings.hoverCrossColor } },
        crossOpacity: this.settings.hoverCrossOpacity,
        dotRadius: this.settings.hoverDotRadius,
        dotColor: { solid: { color: this.settings.hoverDotColor } },
        boxBg: { solid: { color: this.settings.hoverBoxBg } },
        boxBorder: { solid: { color: this.settings.hoverBoxBorder } }
      },
      selector: null
    });
  }

  return instances;
}

  // -------------------- Settings read --------------------

// -------------------- Settings read --------------------
private readSettings(dv?: DataView): void {
  const objects: any = dv?.metadata?.objects;

  this.settings.padding = this.getNumber(objects, "general", "padding", this.settings.padding, 0, 40);

  const dm = this.getText(objects, "displayMode", "mode", this.settings.displayMode);
  this.settings.displayMode = (dm === "compact" || dm === "normal" || dm === "details") ? (dm as Settings["displayMode"]) : "compact";
  this.settings.detailsColumns = this.getNumber(objects, "displayMode", "detailsColumns", this.settings.detailsColumns, 1, 4);
  this.settings.detailsRowHeight = this.getNumber(objects, "displayMode", "detailsRowHeight", this.settings.detailsRowHeight, 60, 220);

  // compat interne: l'ancien bool compress reflète le mode compact
  this.settings.compress = (this.settings.displayMode === "compact");

  this.settings.headerShowTitle = this.getBool(objects, "header", "showTitle", this.settings.headerShowTitle);
  this.settings.headerTitleFontSize = this.getNumber(objects, "header", "titleFontSize", this.settings.headerTitleFontSize, 8, 18);
  this.settings.headerTitleColor = this.getColor(objects, "header", "titleColor", this.settings.headerTitleColor);

  this.settings.kpiShow = this.getBool(objects, "kpi", "show", this.settings.kpiShow);
  this.settings.kpiFontSize = this.getNumber(objects, "kpi", "fontSize", this.settings.kpiFontSize, 10, 72);
  this.settings.kpiColor = this.getColor(objects, "kpi", "color", this.settings.kpiColor);

  this.settings.labelShow = this.getBool(objects, "label", "show", this.settings.labelShow);
  this.settings.labelFontSize = this.getNumber(objects, "label", "fontSize", this.settings.labelFontSize, 8, 30);
  this.settings.labelColor = this.getColor(objects, "label", "color", this.settings.labelColor);
  this.settings.labelMaxItems = this.getNumber(objects, "label", "maxItems", this.settings.labelMaxItems, 1, 50);
  this.settings.labelFallback = this.getText(objects, "label", "fallback", this.settings.labelFallback);

  this.settings.chartShowAxes = this.getBool(objects, "chart", "showAxes", this.settings.chartShowAxes);
  this.settings.chartShowGrid = this.getBool(objects, "chart", "showGrid", this.settings.chartShowGrid);
  this.settings.chartYStartAtZero = this.getBool(objects, "chart", "yStartAtZero", this.settings.chartYStartAtZero);

  this.settings.chartXTicks = this.getNumber(objects, "chart", "xTicks", this.settings.chartXTicks, 2, 12);
  this.settings.chartYTicks = this.getNumber(objects, "chart", "yTicks", this.settings.chartYTicks, 2, 10);
  this.settings.chartAxisColor = this.getColor(objects, "chart", "axisColor", this.settings.chartAxisColor);
  this.settings.chartGridColor = this.getColor(objects, "chart", "gridColor", this.settings.chartGridColor);
  this.settings.chartGridOpacity = this.getNumber(objects, "chart", "gridOpacity", this.settings.chartGridOpacity, 0, 1);

  this.settings.lineSmooth = this.getBool(objects, "line", "smooth", this.settings.lineSmooth);
  this.settings.lineWidth = this.getNumber(objects, "line", "lineWidth", this.settings.lineWidth, 1, 8);
  this.settings.lineAutoColor = this.getBool(objects, "line", "autoColor", this.settings.lineAutoColor);
  this.settings.lineUpColor = this.getColor(objects, "line", "upColor", this.settings.lineUpColor);
  this.settings.lineDownColor = this.getColor(objects, "line", "downColor", this.settings.lineDownColor);
  this.settings.lineFlatColor = this.getColor(objects, "line", "flatColor", this.settings.lineFlatColor);

  this.settings.lastBoxShow = this.getBool(objects, "lastBox", "show", this.settings.lastBoxShow);
  this.settings.lastBoxFontSize = this.getNumber(objects, "lastBox", "fontSize", this.settings.lastBoxFontSize, 8, 18);
  this.settings.lastBoxTextColor = this.getColor(objects, "lastBox", "textColor", this.settings.lastBoxTextColor);
  this.settings.lastBoxBgColor = this.getColor(objects, "lastBox", "bgColor", this.settings.lastBoxBgColor);
  this.settings.lastBoxBorderColor = this.getColor(objects, "lastBox", "borderColor", this.settings.lastBoxBorderColor);

  this.settings.hoverEnabled = this.getBool(objects, "hover", "enabled", this.settings.hoverEnabled);
  this.settings.hoverCrossColor = this.getColor(objects, "hover", "crossColor", this.settings.hoverCrossColor);
  this.settings.hoverCrossOpacity = this.getNumber(objects, "hover", "crossOpacity", this.settings.hoverCrossOpacity, 0, 1);
  this.settings.hoverDotRadius = this.getNumber(objects, "hover", "dotRadius", this.settings.hoverDotRadius, 1, 12);
  this.settings.hoverDotColor = this.getColor(objects, "hover", "dotColor", this.settings.hoverDotColor);
  this.settings.hoverBoxBg = this.getColor(objects, "hover", "boxBg", this.settings.hoverBoxBg);
  this.settings.hoverBoxBorder = this.getColor(objects, "hover", "boxBorder", this.settings.hoverBoxBorder);
}

// -------------------- Axe X standard : 1 ligne -> 1/2 -> stagger 2 lignes --------------------
private computeXAxisPlan(xValues: any[], plotW: number, baseFontSize: number): XAxisPlan {
  const n = xValues.length;
  const labelPad = 6;

  if (n <= 1 || plotW <= 1) {
    return { stride: 1, stagger: false, vertical: false, bottomPad: 16, fontSize: baseFontSize, labelPad };
  }

  // Mesure largeur max label (horizontal)
  let maxLabelW = 0;
  for (let i = 0; i < n; i++) {
    const s = this.formatTrendLabel(xValues[i]);
    const w = this.measureTextWidthSingle(s, baseFontSize);
    if (w > maxLabelW) maxLabelW = w;
  }

  const stepPx = plotW / Math.max(1, n - 1);
  const need = maxLabelW + 6;
  const oneLinePad = Math.max(16, 14 + baseFontSize);

  // 1) Tous horizontaux
  if (stepPx >= need) {
    return { stride: 1, stagger: false, vertical: false, bottomPad: oneLinePad, fontSize: baseFontSize, labelPad };
  }

  // 2) Un sur deux horizontaux
  if (2 * stepPx >= need) {
    return { stride: 2, stagger: false, vertical: false, bottomPad: oneLinePad, fontSize: baseFontSize, labelPad };
  }

  // 3) Trop serré -> mode VERTICAL (-90°)
  //    Règle anti-chevauchement : épaisseur ~ fontSize + 4
  let fontSize = baseFontSize;
  const minFont = 7;
  const thickness = (fs: number) => fs + 4;

  // On essaie vertical avec stride=1, sinon stride=2
  let stride: 1 | 2 = (stepPx >= thickness(fontSize)) ? 1 : 2;

  // Si c’est encore trop serré, on réduit la police jusqu’à ce que (stride * stepPx) soit suffisant
  while (fontSize > minFont && (stride * stepPx) < thickness(fontSize)) {
    fontSize -= 1;
  }

  // Padding bas vertical : la "hauteur" dépend de la largeur du texte horizontal
  let maxLabelW2 = 0;
  for (let i = 0; i < n; i++) {
    const s = this.formatTrendLabel(xValues[i]);
    const w = this.measureTextWidthSingle(s, fontSize);
    if (w > maxLabelW2) maxLabelW2 = w;
  }
  const bottomPad = Math.min(220, Math.max(40, Math.ceil(maxLabelW2 + 18)));

  return { stride, stagger: false, vertical: true, bottomPad, fontSize, labelPad };
}

// -------------------- Normal renderer (axe X standard) --------------------
private drawNormal(
  vw: number,
  vh: number,
  padding: number,
  centerX: number,
  categoryLabel: string,
  measureName: string,
  trendValues: any[],
  totalMain: number[],
  totalOpen: number[],
  totalClosed: number[],
  mainFormatter: any,
  openFormatter: any,
  closedFormatter: any,
  pctText: string,
  deltaColor: string,
  lineColor: string
): void {
  const n = totalMain.length;

  let headerKpiFontUsed = this.settings.kpiFontSize;
  let headerBottomY = padding;
  let stackValueFontUsed = Math.max(UX.MIN_STACK_VALUE_FONT, Math.round(this.settings.kpiFontSize * 0.55));

  // KPI header (responsive)
  if (this.settings.kpiShow) {
    const kpiText = mainFormatter.format(totalMain[n - 1] ?? 0);

    const headerG = document.createElementNS("http://www.w3.org/2000/svg", "g");
    this.layer.appendChild(headerG);

    const minGap = UX.HEADER_MIN_GAP;
    const maxGap = minGap * UX.HEADER_MAX_GAP_MULT;
    const headerAvailW = Math.max(40, vw - 2 * padding);

    const openText = openFormatter.format(totalOpen[n - 1] ?? 0);
    const closedText = closedFormatter.format(totalClosed[n - 1] ?? 0);

    const baseKpiFont = this.settings.kpiFontSize;
    let kpiFont = baseKpiFont;

    const measureHeaderNeeded = (kpiFontSize: number, gapBetween: number) => {
      const deltaFontSize = kpiFontSize;
      const stackValueFont = Math.max(UX.MIN_STACK_VALUE_FONT, Math.round(deltaFontSize * 0.55));
      const stackSignFont = Math.max(UX.MIN_STACK_SIGN_FONT, Math.round(stackValueFont * 0.70));

      const kpiW = this.measureTextWidthSingle(kpiText, kpiFontSize);
      const pctW = this.measureTextWidthSingle(pctText, deltaFontSize);

      const plusW = this.measureTextWidthSingle("+", stackSignFont);
      const minusW = this.measureTextWidthSingle("-", stackSignFont);
      const signW = Math.max(plusW, minusW);
      const openW = this.measureTextWidthSingle(openText, stackValueFont);
      const closeW = this.measureTextWidthSingle(closedText, stackValueFont);
      const stackW = signW + 2 + Math.max(openW, closeW);

      const total = kpiW + gapBetween + pctW + gapBetween + stackW;
      return { deltaFontSize, stackValueFont, stackSignFont, kpiW, pctW, total };
    };

    let gapBetween = minGap;
    let m = measureHeaderNeeded(kpiFont, gapBetween);

    if (m.total > headerAvailW) {
      const scale = headerAvailW / Math.max(1, m.total);
      kpiFont = Math.max(10, Math.floor(baseKpiFont * scale));
      m = measureHeaderNeeded(kpiFont, gapBetween);
      while (m.total > headerAvailW && kpiFont > UX.MIN_KPI_FONT) {
        kpiFont -= 1;
        m = measureHeaderNeeded(kpiFont, gapBetween);
      }
    } else {
      const extra = headerAvailW - m.total;
      gapBetween = Math.min(maxGap, minGap + extra / 2);
      m = measureHeaderNeeded(kpiFont, gapBetween);
    }

    headerKpiFontUsed = kpiFont;
    const headerBaseY = padding + kpiFont;

    const kpiEl = this.makeText(kpiText, 0, headerBaseY, kpiFont, this.settings.kpiColor, "start", "alphabetic", 600);
    headerG.appendChild(kpiEl);

    const pctX = m.kpiW + gapBetween;
    const pctEl = this.makeText(pctText, pctX, headerBaseY, m.deltaFontSize, deltaColor, "start", "alphabetic", 600);
    headerG.appendChild(pctEl);

    const stackG = document.createElementNS("http://www.w3.org/2000/svg", "g");
    headerG.appendChild(stackG);

    this.drawOpenClosedMiniStack(
      stackG,
      pctX + m.pctW + gapBetween,
      headerBaseY,
      openText,
      closedText,
      this.settings.lineUpColor,
      this.settings.lineDownColor,
      m.stackValueFont,
      m.stackSignFont
    );

    const bb = headerG.getBBox();
    const shiftX = centerX - (bb.x + bb.width / 2);
    headerG.setAttribute("transform", `translate(${shiftX}, 0)`);

    const hb = headerG.getBBox();
    headerBottomY = Math.max(headerBottomY, hb.y + hb.height);
  }

// Label (mode normal) :
{
  const usableWidth = Math.max(10, vw - 2 * padding);
  const drawLabel = this.settings.labelShow;
  const labelFont = Math.max(UX.MIN_LABEL_FONT, stackValueFontUsed);

  const labelText = drawLabel
    ? this.buildCategoryLabelResponsive(this.currentCategoryItems, usableWidth, labelFont, this.settings.labelFallback)
    : "";

  if (drawLabel && labelText) {
    const KPI_LABEL_GAP = Math.round(labelFont * 0.6);
    const labelY = padding + headerKpiFontUsed + KPI_LABEL_GAP + labelFont;

    const label = this.makeText(
      labelText,
      centerX,
      labelY,
      labelFont,
      this.settings.labelColor,
      "middle",
      "alphabetic",
      400
    );
    this.layer.appendChild(label);

    const lb = label.getBBox();
    headerBottomY = Math.max(headerBottomY, lb.y + lb.height);
  }
}

  // Title
  if (this.settings.headerShowTitle) {
    const title = `${categoryLabel}${categoryLabel ? " - " : ""}${measureName}`;
    const titleText = this.truncateToWidth(title, Math.max(20, vw - 2 * padding), this.settings.headerTitleFontSize);

    const t = this.makeText(
      titleText,
      centerX,
      headerBottomY + this.settings.headerTitleFontSize + 10,
      this.settings.headerTitleFontSize,
      this.settings.headerTitleColor,
      "middle",
      "alphabetic",
      500
    );
    this.layer.appendChild(t);

    const tb = t.getBBox();
    headerBottomY = Math.max(headerBottomY, tb.y + tb.height);
  }

  // plot pads
  const plotTop = headerBottomY + 4;
  const plotLeftPad = this.settings.chartShowAxes ? 16 : 6;

  const reserveLastBox = this.settings.lastBoxShow && vw > 220;
  const plotRightPad = reserveLastBox ? 70 : 8;

  const plotX = padding + plotLeftPad;
  const plotY = plotTop;
  const plotW = Math.max(40, vw - plotX - plotRightPad - padding);

// Axe X standard (fix TS2345)
const xFont = 10;


const fallbackXPlan: XAxisPlan = {
  stride: 1,
  stagger: false,
  vertical: false,
  bottomPad: 6,
  fontSize: xFont,
  labelPad: 6
};


const xPlan: XAxisPlan = this.settings.chartShowAxes
  ? this.computeXAxisPlan(trendValues, plotW, xFont)
  : fallbackXPlan;

// ✅ IMPORTANT : plotBottomPad + plotH doivent être calculés après xPlan
const plotBottomPad = this.settings.chartShowAxes ? xPlan.bottomPad : 6;
const plotH = Math.max(40, vh - plotY - plotBottomPad - padding);

  // y domain
  const maxV = Math.max(0, ...totalMain);
  const yMin = this.settings.chartYStartAtZero ? 0 : Math.min(...totalMain);
  const yMax = maxV <= 0 ? 1 : maxV * 1.12;

  if (this.settings.chartShowGrid) {
    this.drawGrid(plotX, plotY, plotW, plotH, yMin, yMax, this.settings.chartYTicks);
  }
  if (this.settings.chartShowAxes) {
    this.drawAxes(plotX, plotY, plotW, plotH, yMin, yMax, trendValues, this.settings.chartYTicks, xPlan);
  }

  const pts = this.computeSparklinePoints(totalMain, n, plotX, plotY, plotW, plotH, yMin, yMax);


this.drawLine(pts, lineColor);


  const lastPt = pts[pts.length - 1];
  const dot = document.createElementNS("http://www.w3.org/2000/svg", "circle");
  dot.setAttribute("cx", String(lastPt.x));
  dot.setAttribute("cy", String(lastPt.y));
  dot.setAttribute("r", "3");
  dot.setAttribute("fill", lineColor);
  this.layer.appendChild(dot);

  if (reserveLastBox) {
    const lastDateLabel = this.formatTrendLabel(trendValues[n - 1]);
    const lastValLabel = mainFormatter.format(totalMain[n - 1] ?? 0);

    const boxW = UX.LASTBOX_W;
    const boxH = UX.LASTBOX_H;
    const boxX = vw - padding - boxW;
    const boxY = plotY + 8;

    const rect = document.createElementNS("http://www.w3.org/2000/svg", "rect");
    rect.setAttribute("x", String(boxX));
    rect.setAttribute("y", String(boxY));
    rect.setAttribute("width", String(boxW));
    rect.setAttribute("height", String(boxH));
    rect.setAttribute("rx", "6");
    rect.setAttribute("fill", this.settings.lastBoxBgColor);
    rect.setAttribute("stroke", this.settings.lastBoxBorderColor);
    rect.setAttribute("stroke-width", "1");
    this.layer.appendChild(rect);

    const t1 = this.makeText(lastDateLabel, boxX + boxW / 2, boxY + 16, this.settings.lastBoxFontSize, this.settings.lastBoxTextColor, "middle", "middle", 500);
    this.layer.appendChild(t1);

    const t2 = this.makeText(lastValLabel, boxX + boxW / 2, boxY + 33, this.settings.lastBoxFontSize, this.settings.lastBoxTextColor, "middle", "middle", 700);
    this.layer.appendChild(t2);
  }

  if (this.settings.hoverEnabled) {
this.attachHover(
  vw, vh,
  plotX, plotY, plotW, plotH,
  pts,
  trendValues,
  totalMain,
  mainFormatter,
  `${categoryLabel}`,
  lineColor,
  false,
  true,
  totalOpen,
  totalClosed,
  openFormatter,
  closedFormatter
);
  }
}

  

// -------------------- Compact aligned (used for Details cards) --------------------
private drawCompactAligned(
  vw: number,
  vh: number,
  padding: number,
  categoryLabel: string,
  trendValues: any[],
  totalMain: number[],
  totalOpen: number[],
  totalClosed: number[],
  mainFormatter: any,
  openFormatter: any,
  closedFormatter: any,
  pctText: string,
  deltaColor: string,
  lineColor: string
): void {
  const clamp = (v: number, a: number, b: number) => Math.max(a, Math.min(b, v));
  const n = totalMain.length;

  const availW = Math.max(0, vw - 2 * padding);
  const availH = Math.max(0, vh - 2 * padding);
  if (availW <= 10 || availH <= 10) return;

  // Fonts: fixed per card size (no per-card shrinking) => alignment
const baseFs = Math.min(this.settings.kpiFontSize, Math.max(UX.MIN_KPI_FONT, Math.floor(vh * 0.42)));

const kpiFs = baseFs;
const pctFs = baseFs; // ✅ même taille → alignement parfait
const labelFs = Math.round(baseFs * 0.55); // plus petit volontairement


  const labelText = (this.settings.labelShow ? (categoryLabel ?? "") : "").trim();
  const kpiText = mainFormatter.format(totalMain[n - 1] ?? 0);
  const openText = openFormatter.format(totalOpen[n - 1] ?? 0);
  const closedText = closedFormatter.format(totalClosed[n - 1] ?? 0);

  // Common baseline (same in every card)
  const centerY = clamp(Math.round(vh / 2), padding + kpiFs, vh - padding - kpiFs);
  const baselineY = clamp(centerY + Math.round(kpiFs * 0.38), padding + kpiFs, vh - padding - 2);

  // Fixed horizontal grid
  const gap = 10;
  let graphW = clamp(Math.round(availW * 0.32), 70, 180);
  const minGraphW = 60;

  // Ensure we keep some room for text
  const maxGraphW = Math.max(minGraphW, availW - 4 * gap - 120);
  graphW = Math.min(graphW, maxGraphW);

// ✅ Nouvelle grille : 5 colonnes égales
const totalCols = 5;
const colW = Math.floor((availW - (totalCols - 1) * gap) / totalCols);

// Attribution fixe
const labelW = colW;
const kpiW   = colW;
const pctW   = colW;
const stackW = colW;
graphW       = colW;


// Largeur totale utilisée par les 5 zones
const usedW = labelW + gap + kpiW + gap + pctW + gap + stackW + gap + graphW;

// Centrage horizontal du "groupe" (si place disponible)
const xStart = padding + Math.max(0, (availW - usedW) / 2);

const xLabel = xStart;
const xKpi   = xLabel + labelW + gap;
const xPct   = xKpi + kpiW + gap;
const xStack = xPct + pctW + gap;

// ✅ verrouillage : le graphe commence après le stack -> pas d'overlap possible
let xGraph   = xStack + stackW + gap;

// ✅ si la carte est trop étroite, on réduit graphW pour rester dans la carte
const maxGraphW2 = (padding + availW) - xGraph;
if (graphW > maxGraphW2) {
  graphW = Math.max(0, Math.floor(maxGraphW2));
}
// ✅ centrage réel du graph dans sa colonne
const graphX = xGraph + (colW - graphW) / 2;

// Auto-fit (réduit la police avant de tronquer)
const labelFit = this.fitTextToWidth(labelText, labelW, labelFs, 8);
const kpiFit   = this.fitTextToWidth(kpiText,   kpiW,   kpiFs, 10);
const pctFit   = this.fitTextToWidth(pctText,   pctW,   pctFs, 8);

if (labelFit.text) {
  this.layer.appendChild(
this.makeText(
  labelFit.text,
  xLabel + labelW / 2,
  centerY,
  labelFit.fontSize,
  this.settings.labelColor,
  "middle",
  "middle",
  600

    )
  );
}

this.layer.appendChild(
this.makeText(
  kpiFit.text,
  xKpi + kpiW / 2,
  centerY,
  kpiFit.fontSize,
  this.settings.kpiColor,
  "middle",
  "middle",
  700
  )
);

this.layer.appendChild(
this.makeText(
  pctFit.text,
  xPct + pctW / 2,
  centerY,
  pctFit.fontSize,
  deltaColor,
  "middle",
  "middle",
  700
  )
);

  // Stack (open/closed) aligned
  const stackValueFs = Math.max(UX.MIN_STACK_VALUE_FONT, Math.round(kpiFs * 0.48));
  const stackSignFs = Math.max(UX.MIN_STACK_SIGN_FONT, Math.round(stackValueFs * 0.70));
  const stackG = document.createElementNS("http://www.w3.org/2000/svg", "g");


this.drawOpenClosedMiniStackCentered(
  stackG,
  xStack + stackW / 2 - 10,
  centerY,
  this.truncateToWidth(openText, stackW, stackValueFs),
  this.truncateToWidth(closedText, stackW, stackValueFs),
  this.settings.lineUpColor,
  this.settings.lineDownColor,
  stackValueFs,
  stackSignFs
);

  this.layer.appendChild(stackG);

  // Sparkline aligned (fixed position + size)
  const graphH = clamp(Math.round(vh * 0.45), 18, 44);
  const sparkY = clamp(Math.round(centerY - graphH / 2), padding, vh - padding - graphH);

  const innerPad = Math.ceil(Math.max(this.settings.lineWidth / 2, this.settings.hoverDotRadius, 3));
  if (graphW <= innerPad * 2 + 4) return;
  const usableW = Math.max(1, graphW - innerPad * 2);
  const usableH = Math.max(1, graphH - innerPad * 2);

  const yMin = 0;
  const maxV = Math.max(0, ...totalMain);
  const yMax = maxV <= 0 ? 1 : maxV * 1.12;

  // Axis line
  const axisY = this.yScale(0, sparkY + innerPad, usableH, yMin, yMax);
  const xAxis = document.createElementNS("http://www.w3.org/2000/svg", "line");
  xAxis.setAttribute("x1", String(graphX + innerPad));
  xAxis.setAttribute("x2", String(graphX + graphW - innerPad));
  xAxis.setAttribute("y1", String(axisY));
  xAxis.setAttribute("y2", String(axisY));
  xAxis.setAttribute("stroke", "#c2c2c2");
  xAxis.setAttribute("stroke-width", "1");
  xAxis.setAttribute("stroke-opacity", "0.55");
  this.layer.appendChild(xAxis);

  // Ticks (no labels)
  const xPlan = this.computeXAxisPlan(trendValues, usableW, 10);
  const idx: number[] = [];
  for (let i = 0; i < n; i += xPlan.stride) idx.push(i);
  if (idx[idx.length - 1] !== n - 1) idx.push(n - 1);
  for (const i of idx) {
    const cx = this.xScale(i, graphX + innerPad, usableW, n);
    const tick = document.createElementNS("http://www.w3.org/2000/svg", "line");
    tick.setAttribute("x1", String(cx));
    tick.setAttribute("x2", String(cx));
    tick.setAttribute("y1", String(axisY));
    tick.setAttribute("y2", String(axisY + UX.TICK_H));
    tick.setAttribute("stroke", "#b0b0b0");
    tick.setAttribute("stroke-width", "1");
    tick.setAttribute("stroke-opacity", "0.65");
    this.layer.appendChild(tick);
  }

  const pts = this.computeSparklinePoints(totalMain, n, graphX + innerPad, sparkY + innerPad, usableW, usableH, yMin, yMax);
  if (pts.length >= 2) {
this.drawLine(pts, lineColor);

    const lastPt = pts[pts.length - 1];
    const endDot = document.createElementNS("http://www.w3.org/2000/svg", "circle");
    endDot.setAttribute("cx", String(lastPt.x));
    endDot.setAttribute("cy", String(lastPt.y));
    endDot.setAttribute("r", "3");
    endDot.setAttribute("fill", lineColor);
    this.layer.appendChild(endDot);
  }
}

// -------------------- Details mode renderer --------------------
private drawDetails(
  vw: number,
  vh: number,
  padding: number,
  centerX: number,
  categoryLabel: string,
  measureName: string,
  trendValues: any[],
  totalMain: number[],
  totalOpen: number[],
  totalClosed: number[],
  mainFormatter: any,
  openFormatter: any,
  closedFormatter: any,
  pctText: string,
  deltaColor: string,
  lineColor: string,
  cards: { name: string; values: number[]; open: number[]; closed: number[] }[]
): void {
  const gap = 6;
  const cols = Math.max(1, Math.min(4, Math.floor(this.settings.detailsColumns || 2)));
  const cardCount = cards.length;

  if (cardCount === 0) {
    this.drawNormal(
      vw, vh, padding, centerX,
      categoryLabel, measureName,
      trendValues,
      totalMain,
      totalOpen,
      totalClosed,
      mainFormatter,
      openFormatter,
      closedFormatter,
      pctText,
      deltaColor,
      lineColor
    );
    return;
  }

  const rows = Math.ceil(cardCount / cols);
  const minHeaderH = 150;

  const availForCards = Math.max(0, vh - minHeaderH - padding * 3);

  // hauteur définie par l'utilisateur, mais ajustée si l'espace manque
  let cardH = this.settings.detailsRowHeight;
  cardH = Math.min(cardH, (availForCards - gap * (rows - 1)) / rows);
  cardH = Math.max(60, Math.min(cardH, 220));
  if (!isFinite(cardH) || cardH <= 0) cardH = 90;

  const detailsH = rows * cardH + gap * (rows - 1);
  let headerH = vh - detailsH - padding * 3;
  if (headerH < minHeaderH) headerH = minHeaderH;

  const yCardsStart = headerH + padding * 2;

  // Header normal
  this.drawNormal(
    vw, headerH, padding, centerX,
    categoryLabel, measureName,
    trendValues,
    totalMain,
    totalOpen,
    totalClosed,
    mainFormatter,
    openFormatter,
    closedFormatter,
    pctText,
    deltaColor,
    lineColor
  );

  // Separator
  const sep = document.createElementNS("http://www.w3.org/2000/svg", "line");
  sep.setAttribute("x1", String(padding));
  sep.setAttribute("x2", String(vw - padding));
  sep.setAttribute("y1", String(yCardsStart - padding));
  sep.setAttribute("y2", String(yCardsStart - padding));
  sep.setAttribute("stroke", "#6e7d8a");
  sep.setAttribute("stroke-width", "1");
  sep.setAttribute("stroke-opacity", "0.8");
  this.layer.appendChild(sep);

  const cardW = (vw - padding * 2 - gap * (cols - 1)) / cols;

  for (let i = 0; i < cardCount; i++) {
    const card = cards[i];
    const col = i % cols;
    const row = Math.floor(i / cols);
    const x = padding + col * (cardW + gap);
    const y = yCardsStart + row * (cardH + gap);

    const rect = document.createElementNS("http://www.w3.org/2000/svg", "rect");
    rect.setAttribute("x", String(x));
    rect.setAttribute("y", String(y));
    rect.setAttribute("width", String(cardW));
    rect.setAttribute("height", String(cardH));
    rect.setAttribute("rx", "8");
    rect.setAttribute("fill", "#ffffff");
    rect.setAttribute("stroke", "#6e7d8a");
    rect.setAttribute("stroke-width", "1");
    this.layer.appendChild(rect);

    const last = card.values[card.values.length - 1] ?? 0;
    const prev = card.values.length >= 2 ? (card.values[card.values.length - 2] ?? 0) : last;
    const rawDelta = last - prev;
    const EPS = 1e-6;
    const d = Math.abs(rawDelta) < EPS ? 0 : rawDelta;

    let cardPctText = "—";
    if (prev !== 0 && d !== 0) {
      const pct = (d / Math.abs(prev)) * 100;
      const sign = pct > 0 ? "+" : "";
      cardPctText = `${sign}${pct.toFixed(1).replace(".", ",")}%`;
    }

    const cardDeltaColor = d > 0 ? this.settings.lineUpColor : d < 0 ? this.settings.lineDownColor : "#666666";

    let cardLineColor = this.settings.lineFlatColor;
    if (this.settings.lineAutoColor) {
      if (last > prev) cardLineColor = this.settings.lineUpColor;
      else if (last < prev) cardLineColor = this.settings.lineDownColor;
    }

    this.drawCompactAt(
      x, y,
      cardW, cardH,
      6,
      card.name,
      trendValues,
      card.values,
      card.open,
      card.closed,
      mainFormatter,
      openFormatter,
      closedFormatter,
      cardPctText,
      cardDeltaColor,
      cardLineColor,
      false
    );
  }
}

private drawCompactAt(
  x0: number,
  y0: number,
  vw: number,
  vh: number,
  padding: number,
  categoryLabel: string,
  trendValues: any[],
  totalMain: number[],
  totalOpen: number[],
  totalClosed: number[],
  mainFormatter: any,
  openFormatter: any,
  closedFormatter: any,
  pctText: string,
  deltaColor: string,
  lineColor: string,
  enableHover: boolean
): void {
  const g = document.createElementNS("http://www.w3.org/2000/svg", "g");
  g.setAttribute("transform", `translate(${x0}, ${y0})`);
  this.rootSvg.appendChild(g);

  const oldLayer = this.layer;
  this.layer = g;

  const oldHover = this.settings.hoverEnabled;
  if (!enableHover) this.settings.hoverEnabled = false;

  // ✅ version alignée utilisée dans le mode Détails
  this.drawCompactAligned(
    vw, vh, padding,
    categoryLabel,
    trendValues,
    totalMain,
    totalOpen,
    totalClosed,
    mainFormatter,
    openFormatter,
    closedFormatter,
    pctText,
    deltaColor,
    lineColor
  );

  this.settings.hoverEnabled = oldHover;
  this.layer = oldLayer;
}

// -------------------- Axes (X standard: 1 ligne / 1 sur 2 / stagger 2 lignes) --------------------
  private drawAxes(
    x: number, y: number, w: number, h: number,
    yMin: number, yMax: number,
    xValues: any[],
    yTicks: number,
    xPlan: XAxisPlan
  ): void {
    // X axis line
    const axisLine = document.createElementNS("http://www.w3.org/2000/svg", "line");
    axisLine.setAttribute("x1", String(x));
    axisLine.setAttribute("y1", String(y + h));
    axisLine.setAttribute("x2", String(x + w));
    axisLine.setAttribute("y2", String(y + h));
    axisLine.setAttribute("stroke", this.settings.chartAxisColor);
    axisLine.setAttribute("stroke-width", "1");
    this.layer.appendChild(axisLine);

    // Y labels
    const yt = this.buildTicks(yMin, yMax, yTicks);
    for (const t of yt) {
      const yy = this.yScale(t, y, h, yMin, yMax);
      const lbl = this.makeText(this.formatNumberSimple(t), x - 6, yy, 10, this.settings.chartAxisColor, "end", "middle", 400);
      this.layer.appendChild(lbl);
    }

    // X ticks + labels
    const fontSize = xPlan.fontSize;
    const lh = Math.round(fontSize * 1.35);
    const rowGap = 2;
    const rowOffset = lh + rowGap;

    const idx: number[] = [];
    for (let i = 0; i < xValues.length; i += xPlan.stride) idx.push(i);
    if (idx[idx.length - 1] !== xValues.length - 1) idx.push(xValues.length - 1);

    for (const i of idx) {
      const xx = this.xScale(i, x, w, xValues.length);

      const tick = document.createElementNS("http://www.w3.org/2000/svg", "line");
      tick.setAttribute("x1", String(xx));
      tick.setAttribute("x2", String(xx));
      tick.setAttribute("y1", String(y + h));
      tick.setAttribute("y2", String(y + h + 4));
      tick.setAttribute("stroke", this.settings.chartAxisColor);
      tick.setAttribute("stroke-width", "1");
      this.layer.appendChild(tick);

     const labelText = this.formatTrendLabel(xValues[i]);

	const baseY = y + h + 14;

	// Horizontal
	if (!xPlan.vertical) {
	  const yLabel = baseY;

// On veut que même les extrémités soient centrées sur leur tick
const anchor: "start" | "middle" | "end" = "middle";

const lbl = this.makeText(labelText, xx, yLabel, xPlan.fontSize, this.settings.chartAxisColor, anchor, "middle", 400);
	  this.layer.appendChild(lbl);


// garde-fou : en horizontal, on autorise le débordement horizontal pour garder les extrémités centrées sur leur tick
const hugeX = 10000;
if (!this.fitsInRect(lbl, x - hugeX, y, w + 2 * hugeX, h + xPlan.bottomPad + 40)) {
  this.layer.removeChild(lbl);
}

	} else {
	  // Vertical -90° : lecture dans "l'autre sens" + sous l’axe
const yLabel = baseY + 2;

// Centré sur le tick (xx), puis rotation -90° autour du tick
const lbl = this.makeText(labelText, xx, yLabel, xPlan.fontSize, this.settings.chartAxisColor, "middle", "middle", 400);
lbl.setAttribute("transform", `rotate(-90 ${xx} ${yLabel})`);
this.layer.appendChild(lbl);

// garde-fou : on ne supprime PAS pour débordement horizontal (sinon les extrémités sautent)
// On ne contrôle que le débordement vertical grossier (en gardant x très large)
const hugeX = 10000;
if (!this.fitsInRect(lbl, x - hugeX, y, w + 2 * hugeX, h + xPlan.bottomPad + 40)) {
  this.layer.removeChild(lbl);
}


	}

    }
  }
  
private computeDelta(values: number[]) {
    const n = values.length;

    const lastValue = values[n - 1] ?? 0;
    const prevValue = values[n - 2] ?? 0;

    const rawDelta = lastValue - prevValue;
    const EPS = 1e-6;

    const delta = Math.abs(rawDelta) < EPS ? 0 : rawDelta;

    let pctText = "—";

    if (prevValue !== 0 && delta !== 0) {
        const pct = (delta / Math.abs(prevValue)) * 100;
        const sign = pct > 0 ? "+" : "";
        pctText = `${sign}${pct.toFixed(1).replace(".", ",")}%`;
    }

    return {
        lastValue,
        prevValue,
        delta,
        pctText
    };
}

private getDeltaColor(delta: number): string {
    if (delta > 0) return this.settings.lineUpColor;
    if (delta < 0) return this.settings.lineDownColor;
    return "#666666";
}

private computeTotals(seriesList: { values: number[]; open: number[]; closed: number[] }[], n: number) {
    const totalMain = new Array<number>(n).fill(0);
    const totalOpen = new Array<number>(n).fill(0);
    const totalClosed = new Array<number>(n).fill(0);

    for (const ss of seriesList) {
        for (let i = 0; i < n; i++) {
            totalMain[i] += ss.values[i] ?? 0;
            totalOpen[i] += ss.open[i] ?? 0;
            totalClosed[i] += ss.closed[i] ?? 0;
        }
    }

    return { totalMain, totalOpen, totalClosed };
}

private computeSparklinePoints(
    values: number[],
    n: number,
    x: number,
    y: number,
    w: number,
    h: number,
    yMin: number,
    yMax: number
) {
    return this.buildPoints(values, n, x, y, w, h, yMin, yMax);
}

private drawLine(
  points: { x: number; y: number }[],
  color: string
): void {

  if (points.length < 2) return;

  if (this.settings.lineSmooth) {

    const path = document.createElementNS("http://www.w3.org/2000/svg", "path");
    path.setAttribute("d", this.catmullRomToBezierPath(points));
    path.setAttribute("fill", "none");
    path.setAttribute("stroke", color);
    path.setAttribute("stroke-width", String(this.settings.lineWidth));
    path.setAttribute("stroke-linecap", "round");
    path.setAttribute("stroke-linejoin", "round");

    this.layer.appendChild(path);

  } else {

    const poly = document.createElementNS("http://www.w3.org/2000/svg", "polyline");
    poly.setAttribute("points", points.map(p => `${p.x},${p.y}`).join(" "));
    poly.setAttribute("fill", "none");
    poly.setAttribute("stroke", color);
    poly.setAttribute("stroke-width", String(this.settings.lineWidth));
    poly.setAttribute("stroke-linecap", "round");
    poly.setAttribute("stroke-linejoin", "round");

    this.layer.appendChild(poly);
  }
}


  // -------------------- Helpers --------------------
  private getBool(o: any, g: string, p: string, d: boolean): boolean {
    const v = o?.[g]?.[p];
    return typeof v === "boolean" ? v : d;
  }

  private getNumber(o: any, g: string, p: string, d: number, min: number, max: number): number {
    const v = o?.[g]?.[p];
    const n = typeof v === "number" ? v : d;
    return Math.max(min, Math.min(max, n));
  }

  private getColor(o: any, g: string, p: string, d: string): string {
    const v: Fill | undefined = o?.[g]?.[p];
    const c = v?.solid?.color;
    return typeof c === "string" && c.length > 0 ? c : d;
  }

  private getText(o: any, g: string, p: string, d: string): string {
    const v = o?.[g]?.[p];
    return typeof v === "string" ? v : d;
  }

  private drawCenteredText(text: string, w: number, h: number, fontSize: number, color: string): void {
    const t = this.makeText(text, w / 2, h / 2, fontSize, color, "middle", "middle", 400);
    this.layer.appendChild(t);
  }

  private makeText(
    text: string,
    x: number,
    y: number,
    fontSize: number,
    fill: string,
    anchor: "start" | "middle" | "end",
    baseline: "alphabetic" | "middle" | "hanging",
    weight: number
  ): SVGTextElement {
    const el = document.createElementNS("http://www.w3.org/2000/svg", "text");
    el.textContent = text;
    el.setAttribute("x", String(x));
    el.setAttribute("y", String(y));
    el.setAttribute("text-anchor", anchor);
    el.setAttribute("dominant-baseline", baseline);
    el.setAttribute("font-size", String(fontSize));
    el.setAttribute("font-weight", String(weight));
    el.setAttribute("fill", fill);
    el.setAttribute("font-family", "Segoe UI, Arial, sans-serif");
    return el;
  }

  private measureTextWidthSingle(text: string, fontSize: number): number {
    const props: TextProps = {
      text: text ?? "",
      fontFamily: "Segoe UI, Arial, sans-serif",
      fontSize: `${fontSize}px`,
      whiteSpace: "nowrap"
    };
    return textMeasurementService.measureSvgTextWidth(props as any);
  }

  private measureTextMaxWidth(lines: string[], fontSize: number, fontFamily: string): number {
    let maxW = 0;
    for (const s of lines) {
      const props: TextProps = {
        text: s || "",
        fontFamily,
        fontSize: `${fontSize}px`,
        whiteSpace: "nowrap"
      };
      const w = textMeasurementService.measureSvgTextWidth(props as any);
      if (w > maxW) maxW = w;
    }
    return maxW;
  }

  private distinctStrings(values: string[]): string[] {
    const s = new Set<string>();
    values.forEach(v => v && s.add(v.trim()));
    return Array.from(s);
  }

  private buildCategoryLabel(distinctCats: string[], maxItems: number, fallback: string): string {
    if (!distinctCats.length) return fallback;
    if (distinctCats.length <= maxItems) return distinctCats.join(", ");
    return `${distinctCats.slice(0, maxItems).join(", ")}, ... (+${distinctCats.length - maxItems})`;
  }

  private buildCategoryLabelResponsive(
    items: string[],
    maxWidthPx: number,
    fontSize: number,
    fallback: string
  ): string {
    const clean = (items ?? []).map(v => (v ?? "").trim()).filter(v => v.length > 0);
    if (clean.length === 0) return fallback;
    if (maxWidthPx <= UX.MIN_DRAWABLE_LABEL_W) return "";

    const full = clean.join(", ");
    if (this.measureTextWidthSingle(full, fontSize) <= maxWidthPx) return full;

    for (let keep = clean.length - 1; keep >= 1; keep--) {
      const hidden = clean.length - keep;
      const candidate = clean.slice(0, keep).join(", ") + `, ... (+${hidden})`;
      if (this.measureTextWidthSingle(candidate, fontSize) <= maxWidthPx) return candidate;
    }

    const only = `... (+${clean.length})`;
    if (this.measureTextWidthSingle(only, fontSize) <= maxWidthPx) return only;

    return "";
  }


  private truncateToWidth(text: string, maxWidthPx: number, fontSize: number): string {
    if (!text) return "";
    if (maxWidthPx <= UX.MIN_DRAWABLE_TEXT_W) return "";

    const props: TextProps = {
      text,
      fontFamily: "Segoe UI, Arial, sans-serif",
      fontSize: `${fontSize}px`,
      whiteSpace: "nowrap"
    };

    if (textMeasurementService.measureSvgTextWidth(props as any) <= maxWidthPx) return text;

    const ell = "…";
    let lo = 0;
    let hi = text.length;

    while (lo < hi) {
      const mid = Math.floor((lo + hi) / 2);
      props.text = text.slice(0, mid) + ell;
      if (textMeasurementService.measureSvgTextWidth(props as any) <= maxWidthPx) lo = mid + 1;
      else hi = mid;
    }

    const out = text.slice(0, Math.max(0, lo - 1)) + ell;
    props.text = out;

    if (textMeasurementService.measureSvgTextWidth(props as any) > maxWidthPx) return "";
    return out;
  }

private fitTextToWidth(
  text: string,
  maxWidthPx: number,
  startFontSize: number,
  minFontSize: number
): { text: string; fontSize: number } {

  const clean = (text ?? "").toString();
  if (!clean || maxWidthPx <= 0) return { text: "", fontSize: startFontSize };

  let fs = startFontSize;

  // 1) Réduire la police jusqu'à ce que ça rentre (ou min atteint)
  while (fs > minFontSize && this.measureTextWidthSingle(clean, fs) > maxWidthPx) {
    fs -= 1;
  }

  // 2) Si ça rentre -> pas de "…"
  if (this.measureTextWidthSingle(clean, fs) <= maxWidthPx) {
    return { text: clean, fontSize: fs };
  }

  // 3) Sinon, seulement là on tronque
  return { text: this.truncateToWidth(clean, maxWidthPx, fs), fontSize: fs };
}

  private fitsInRect(el: SVGGraphicsElement, x: number, y: number, w: number, h: number): boolean {
    try {
      const bb = el.getBBox();
      const left = x - UX.BBOX_MARGIN;
      const top = y - UX.BBOX_MARGIN;
      const right = x + w + UX.BBOX_MARGIN;
      const bottom = y + h + UX.BBOX_MARGIN;
      return bb.x >= left && bb.y >= top && (bb.x + bb.width) <= right && (bb.y + bb.height) <= bottom;
    } catch {
      return true;
    }
  }

  // -------------------- Grid --------------------
  private drawGrid(x: number, y: number, w: number, h: number, yMin: number, yMax: number, yTicks: number): void {
    const ticks = this.buildTicks(yMin, yMax, yTicks);
    for (const t of ticks) {
      const yy = this.yScale(t, y, h, yMin, yMax);
      const line = document.createElementNS("http://www.w3.org/2000/svg", "line");
      line.setAttribute("x1", String(x));
      line.setAttribute("x2", String(x + w));
      line.setAttribute("y1", String(yy));
      line.setAttribute("y2", String(yy));
      line.setAttribute("stroke", this.settings.chartGridColor);
      line.setAttribute("stroke-opacity", String(this.settings.chartGridOpacity));
      line.setAttribute("stroke-width", "1");
      this.layer.appendChild(line);
    }
  }

  // -------------------- Formatting --------------------
  private formatTrendLabel(v: any): string {
    if (v instanceof Date) {
      const mm = String(v.getMonth() + 1).padStart(2, "0");
      const yy = String(v.getFullYear()).slice(-2);
      return `${mm}/${yy}`;
    }
    return String(v ?? "");
  }

  private formatNumberSimple(v: number): string {
    const n = Math.round(v * 100) / 100;
    return String(n);
  }

  // -------------------- scaling / ticks --------------------
  private xScale(i: number, x: number, w: number, n: number): number {
    if (n <= 1) return x;
    return x + (i / (n - 1)) * w;
  }

  private yScale(v: number, y: number, h: number, yMin: number, yMax: number): number {
    const denom = (yMax - yMin);
    const safeDenom = (!isFinite(denom) || Math.abs(denom) < 1e-9) ? 1 : denom;
    const t = (v - yMin) / safeDenom;
    const tt = isFinite(t) ? t : 0;
    return y + (1 - tt) * h;
  }

  private buildTicks(min: number, max: number, count: number): number[] {
    const range = Math.max(1e-9, max - min);
    const rawStep = range / Math.max(1, count - 1);

    const pow = Math.pow(10, Math.floor(Math.log10(rawStep)));
    let step = pow;

    if (rawStep / pow > 5) step = 10 * pow;
    else if (rawStep / pow > 2) step = 5 * pow;
    else if (rawStep / pow > 1) step = 2 * pow;

    const ticks: number[] = [];
    let v = Math.ceil(min / step) * step;
    if (min === 0) v = 0;

    while (v <= max + 1e-9) {
      ticks.push(v);
      v += step;
    }
    if (ticks.length < 2) ticks.push(min + step);
    return ticks;
  }

  private pickIndices(n: number, count: number): number[] {
    const c = Math.max(2, Math.min(n, Math.floor(count)));
    const idx: number[] = [];
    for (let k = 0; k < c; k++) idx.push(Math.round((k * (n - 1)) / (c - 1)));
    return Array.from(new Set(idx));
  }

  private buildPoints(
    values: number[],
    n: number,
    x: number,
    y: number,
    w: number,
    h: number,
    yMin: number,
    yMax: number
  ): { x: number; y: number }[] {
    return values.map((v, i) => ({
      x: this.xScale(i, x, w, n),
      y: this.yScale(v ?? 0, y, h, yMin, yMax)
    }));
  }

  // -------------------- smooth curve --------------------
  private catmullRomToBezierPath(pts: { x: number; y: number }[]): string {
    if (pts.length < 2) return "";
    if (pts.length === 2) return `M ${pts[0].x} ${pts[0].y} L ${pts[1].x} ${pts[1].y}`;

    let d = `M ${pts[0].x} ${pts[0].y}`;
    for (let i = 0; i < pts.length - 1; i++) {
      const p0 = i === 0 ? pts[i] : pts[i - 1];
      const p1 = pts[i];
      const p2 = pts[i + 1];
      const p3 = i + 2 < pts.length ? pts[i + 2] : p2;

      const c1x = (-p0.x + 6 * p1.x + p2.x) / 6;
      const c1y = (-p0.y + 6 * p1.y + p2.y) / 6;
      const c2x = (p1.x + 6 * p2.x - p3.x) / 6;
      const c2y = (p1.y + 6 * p2.y - p3.y) / 6;

      d += ` C ${c1x} ${c1y}, ${c2x} ${c2y}, ${p2.x} ${p2.y}`;
    }
    return d;
  }

// -------------------- Hover (bulle : spacing propre + viewport safe) --------------------
private attachHover(
  viewportW: number,
  viewportH: number,
  plotX: number,
  plotY: number,
  plotW: number,
  plotH: number,
  pts: { x: number; y: number }[],
  trendValues: any[],
  values: number[],
  formatter: any,
  title: string,
  lineColor: string,
  compact: boolean = false,
  keepTooltipInsidePlot: boolean = true,
  openValues?: number[],
  closedValues?: number[],
  openFormatter?: any,
  closedFormatter?: any
): void {

  const clamp = (v: number, a: number, b: number) => Math.max(a, Math.min(b, v));
  const n = pts.length;
  if (n === 0) return;

  const hit = document.createElementNS("http://www.w3.org/2000/svg", "rect");
  hit.setAttribute("x", String(plotX));
  hit.setAttribute("y", String(plotY));
  hit.setAttribute("width", String(plotW));
  hit.setAttribute("height", String(plotH));
  hit.setAttribute("fill", "transparent");
  hit.style.cursor = "crosshair";
  hit.style.pointerEvents = "all";
  this.layer.appendChild(hit);

  const g = document.createElementNS("http://www.w3.org/2000/svg", "g");
  g.setAttribute("pointer-events", "none");
  this.layer.appendChild(g);

  const vLine = document.createElementNS("http://www.w3.org/2000/svg", "line");
  vLine.setAttribute("y1", String(plotY));
  vLine.setAttribute("y2", String(plotY + plotH));
  vLine.setAttribute("stroke", this.settings.hoverCrossColor);
  vLine.setAttribute("stroke-width", "1");
  vLine.setAttribute("stroke-opacity", String(this.settings.hoverCrossOpacity));
  g.appendChild(vLine);

  const dot = document.createElementNS("http://www.w3.org/2000/svg", "circle");
  dot.setAttribute("r", String(this.settings.hoverDotRadius));
  dot.setAttribute("fill", this.settings.hoverDotColor || lineColor);
  dot.setAttribute("stroke", "none");
  g.appendChild(dot);

  const box = document.createElementNS("http://www.w3.org/2000/svg", "rect");
  box.setAttribute("rx", "6");
  box.setAttribute("fill", this.settings.hoverBoxBg);
  box.setAttribute("stroke", this.settings.hoverBoxBorder);
  box.setAttribute("stroke-width", "1");
  g.appendChild(box);

  const tDate   = this.makeText("", 0, 0, 11, "#111111", "start", "hanging", 600);
  const tTitle  = this.makeText("", 0, 0, 11, "#111111", "start", "hanging", 400);
  const tValue  = this.makeText("", 0, 0, 11, "#111111", "start", "hanging", 700);
  const tDelta  = this.makeText("", 0, 0, 11, "#111111", "start", "hanging", 600);
  const tOpen   = this.makeText("", 0, 0, 11, "#111111", "start", "hanging", 600);
  const tClosed = this.makeText("", 0, 0, 11, "#111111", "start", "hanging", 600);

  g.appendChild(tDate);
  g.appendChild(tTitle);
  g.appendChild(tValue);
  g.appendChild(tDelta);
  g.appendChild(tOpen);
  g.appendChild(tClosed);

  const tOneLine = this.makeText("", 0, 0, 11, "#111111", "start", "hanging", 600);
  g.appendChild(tOneLine);

  if (compact) {
    tDate.setAttribute("display", "none");
    tTitle.setAttribute("display", "none");
    tValue.setAttribute("display", "none");
    tDelta.setAttribute("display", "none");
    tOpen.setAttribute("display", "none");
    tClosed.setAttribute("display", "none");
  } else {
    tOneLine.setAttribute("display", "none");
  }

  const hide = () => g.setAttribute("display", "none");
  const show = () => g.setAttribute("display", "block");
  hide();

  hit.addEventListener("mousemove", (ev: MouseEvent) => {
    const p = this.clientToSvgPoint(ev);
    if (!p) return;

    if (p.x < plotX || p.x > plotX + plotW || p.y < plotY || p.y > plotY + plotH) {
      hide();
      return;
    }

    const rel = (p.x - plotX) / Math.max(1, plotW);
    let idx = Math.round(rel * (n - 1));
    idx = Math.max(0, Math.min(n - 1, idx));

    const pt = pts[idx];

    const dateStr = this.formatTrendLabel(trendValues[idx]);
    const cur = values[idx] ?? 0;
    const prev = idx > 0 ? (values[idx - 1] ?? 0) : cur;

    const valStr = formatter?.format ? formatter.format(cur) : String(cur);
    const titleStr = this.truncateToWidth(title, 260, 11);

    const d = cur - prev;
    let pct = "—";
    if (prev !== 0) {
      const p = (d / Math.abs(prev)) * 100;
      pct = `${p > 0 ? "+" : ""}${p.toFixed(1).replace(".", ",")}%`;
    }
    const deltaStr = `Δ ${d > 0 ? "+" : ""}${formatter.format(d)} (${pct})`;

    let openLine = "";
    let closedLine = "";
    if (openValues && closedValues) {
      const o = openFormatter?.format ? openFormatter.format(openValues[idx] ?? 0) : String(openValues[idx] ?? 0);
      const c = closedFormatter?.format ? closedFormatter.format(closedValues[idx] ?? 0) : String(closedValues[idx] ?? 0);
      openLine = `Ouverts : ${o}`;
      closedLine = `Fermés : ${c}`;
    }

    if (compact) {
      tOneLine.textContent = `${dateStr} • ${titleStr} • ${valStr} • ${deltaStr}`;
    } else {
      tDate.textContent = dateStr;
      tTitle.textContent = titleStr;
      tValue.textContent = valStr;
      tDelta.textContent = deltaStr;
      tOpen.textContent = openLine;
      tClosed.textContent = closedLine;
    }

    vLine.setAttribute("x1", String(pt.x));
    vLine.setAttribute("x2", String(pt.x));
    dot.setAttribute("cx", String(pt.x));
    dot.setAttribute("cy", String(pt.y));

    const fontSize = 11;
    const lh = Math.round(fontSize * 1.15);
    const padX = 10;
    const padYTop = 6;
    const interLine = 2;

    const lines = compact
      ? [tOneLine.textContent ?? ""]
      : [dateStr, titleStr, valStr, deltaStr, openLine, closedLine].filter(l => l.length > 0);

    const boxW = 260;
    const boxH = padYTop + lines.length * lh + (lines.length - 1) * interLine + 6;

    let boxX = p.x + UX.HOVER_OFFSET;
    if (boxX + boxW > plotX + plotW) boxX = p.x - boxW - UX.HOVER_OFFSET;
    boxX = clamp(boxX, plotX, plotX + plotW - boxW);

    let boxY = p.y - boxH - UX.HOVER_OFFSET;
    if (boxY < 0) boxY = p.y + UX.HOVER_OFFSET;

    box.setAttribute("x", String(boxX));
    box.setAttribute("y", String(boxY));
    box.setAttribute("width", String(boxW));
    box.setAttribute("height", String(boxH));

    let y = boxY + padYTop;
    for (const t of [tDate, tTitle, tValue, tDelta, tOpen, tClosed]) {
      if (t.textContent) {
        t.setAttribute("x", String(boxX + padX));
        t.setAttribute("y", String(y));
        y += lh + interLine;
      }
    }

    show();
  });

  hit.addEventListener("mouseleave", hide);
}

  private clientToSvgPoint(ev: MouseEvent): { x: number; y: number } | null {
    const ctm = this.rootSvg.getScreenCTM();
    if (!ctm) return null;

    const pt = this.rootSvg.createSVGPoint();
    pt.x = ev.clientX;
    pt.y = ev.clientY;

    const res = pt.matrixTransform(ctm.inverse());
    return { x: res.x, y: res.y };
  }

// -------------------- Mini stack (+/-) --------------------
private drawOpenClosedMiniStack(
  container: SVGGElement,
  x: number,
  yBaseline: number,
  openText: string,
  closedText: string,
  openColor: string,
  closedColor: string,
  valueFont: number,
  signFont: number
): number {
  const gapX = 2;
  const rowGap = Math.max(2, Math.round(valueFont * 0.15));
  const rowStep = valueFont + rowGap;

  const yTop = yBaseline - Math.round(rowStep * 0.55);
  const yBottom = yBaseline + Math.round(rowStep * 0.45);

  const plusW = this.measureTextWidthSingle("+", signFont);
  const minusW = this.measureTextWidthSingle("-", signFont);
  const signW = Math.max(plusW, minusW);

  const valueX = x + signW + gapX;

  container.appendChild(this.makeText("+", x, yTop, signFont, openColor, "start", "alphabetic", 700));
  container.appendChild(this.makeText(openText, valueX, yTop, valueFont, openColor, "start", "alphabetic", 700));
  container.appendChild(this.makeText("-", x, yBottom, signFont, closedColor, "start", "alphabetic", 700));
  container.appendChild(this.makeText(closedText, valueX, yBottom, valueFont, closedColor, "start", "alphabetic", 700));

  return Math.max(
    valueX + this.measureTextWidthSingle(openText, valueFont),
    valueX + this.measureTextWidthSingle(closedText, valueFont)
  );
}

// ✅ Variante centrée (dominant-baseline = middle) -> à utiliser dans les vignettes
private drawOpenClosedMiniStackCentered(
  container: SVGGElement,
  x: number,
  centerY: number,
  openText: string,
  closedText: string,
  openColor: string,
  closedColor: string,
  valueFont: number,
  signFont: number
): number {
  const gapX = 2;
  const rowGap = Math.max(2, Math.round(valueFont * 0.15));
  const rowStep = valueFont + rowGap;

  const yTop = centerY - rowStep / 2;
  const yBottom = centerY + rowStep / 2;

  const plusW = this.measureTextWidthSingle("+", signFont);
  const minusW = this.measureTextWidthSingle("-", signFont);
  const signW = Math.max(plusW, minusW);

  const valueX = x + signW + gapX;

  container.appendChild(this.makeText("+", x, yTop, signFont, openColor, "start", "middle", 700));
  container.appendChild(this.makeText(openText, valueX, yTop, valueFont, openColor, "start", "middle", 700));
  container.appendChild(this.makeText("-", x, yBottom, signFont, closedColor, "start", "middle", 700));
  container.appendChild(this.makeText(closedText, valueX, yBottom, valueFont, closedColor, "start", "middle", 700));

  return Math.max(
    valueX + this.measureTextWidthSingle(openText, valueFont),
    valueX + this.measureTextWidthSingle(closedText, valueFont)
  );
}


public getFormattingModel(): powerbi.visuals.FormattingModel {
  return this.formattingSettingsService.buildFormattingModel(this.formattingSettings);
}
}