import path from "path";
import os from "os";
import Automizer, { ISlide, IPptxGenJSSlide } from "pptx-automizer";
import { prisma } from "@/lib/db";

// Nomi di colonna fissi, cosi' come appaiono nell'header del file Excel aziendale
// (foglio "1.1_Progetti Execution" e "1.2_Lista IT Board"). Questo modulo e' scritto
// per quel layout specifico, non per un formato Excel generico.
const COL = {
  demand: "Demand",
  area: "Area",
  titolo: "Titolo progetto",
  pm: "PM",
  commentiPpt: "Commenti per ppt",
  rag: "RAG",
  statusPj: "Status Pj",
  avvioSviluppi: "Avvio Sviluppi Actual",
  avvioTest: "Avvio test Actual",
  glActual: "GL Actual",
} as const;

const COL2 = {
  dominio: "Dominio",
  avvioAnalisi: "Avvio Analisi IT",
  programmaCalcolato: "Programma Calcolato",
  statoApprovazioneCalcolato: "Stato approvazione Calcolato",
  titolo: "Titolo progetto",
} as const;

const FONT = "Arial";
const EMU_PER_INCH = 914400;
const emuToIn = (v: number) => v / EMU_PER_INCH;

const TEMPLATE_DIR = path.join(process.cwd(), "templates");
const TEMPLATE_FILE = "report-template.pptx";

// ---------------------------------------------------------------------------
// Dati: lettura + join tra i due fogli (rowKey coincide tra SourceRow e
// SourceRow2 quando entrambe le colonne chiave puntano alla stessa colonna
// logica, es. "Demand" — vedi il commento in prisma/schema.prisma).
// ---------------------------------------------------------------------------

interface RagRow {
  area: string;
  titolo: string;
  pm: string;
  commenti: string;
}

interface TimelineRow {
  demand: string;
  dominio: string;
  area: string;
  titolo: string;
  avvioAnalisi: string;
  avvioSviluppi: string;
  avvioTest: string;
  glActual: string;
  rag: string;
  note: string;
}

async function getSheet1Rows(): Promise<Record<string, string>[]> {
  const rows = await prisma.sourceRow.findMany({ orderBy: { rowIndex: "asc" } });
  return rows.map((r) => r.data as Record<string, string>);
}

async function getSheet1RowsWithKey(): Promise<{ rowKey: string; data: Record<string, string> }[]> {
  const rows = await prisma.sourceRow.findMany({ orderBy: { rowIndex: "asc" } });
  return rows.map((r) => ({ rowKey: r.rowKey, data: r.data as Record<string, string> }));
}

async function getSheet1ByKey(): Promise<Map<string, Record<string, string>>> {
  const rows = await prisma.sourceRow.findMany();
  return new Map(rows.map((r) => [r.rowKey, r.data as Record<string, string>]));
}

async function getSheet2ByKey(): Promise<Map<string, Record<string, string>>> {
  const rows = await prisma.sourceRow2.findMany();
  return new Map(rows.map((r) => [r.rowKey, r.data as Record<string, string>]));
}

async function getSheet2RowsWithKey(): Promise<{ rowKey: string; data: Record<string, string> }[]> {
  const rows = await prisma.sourceRow2.findMany();
  return rows.map((r) => ({ rowKey: r.rowKey, data: r.data as Record<string, string> }));
}

// Slide 3/4: progetti filtrati per RAG, esclusi quelli gia' rilasciati ("Live").
async function getRagRows(rag: "Rosso" | "Giallo"): Promise<RagRow[]> {
  const rows = await getSheet1Rows();
  return rows
    .filter((r) => r[COL.rag] === rag && r[COL.statusPj] !== "Live")
    .map((r) => ({
      area: r[COL.area] ?? "",
      titolo: r[COL.titolo] ?? "",
      pm: r[COL.pm] ?? "",
      commenti: r[COL.commentiPpt] ?? "",
    }));
}

// Slide 10: solo progetti con un match nel secondo foglio, Dominio IT4BU, non
// live/sospesi (decisioni confermate con l'utente, vedi memoria di progetto).
async function getTimelineRows(): Promise<TimelineRow[]> {
  const [rows1, byKey2] = await Promise.all([getSheet1RowsWithKey(), getSheet2ByKey()]);
  const result: TimelineRow[] = [];
  for (const { rowKey, data } of rows1) {
    const data2 = byKey2.get(rowKey);
    if (!data2) continue;
    const dominio = data2[COL2.dominio] ?? "";
    if (dominio !== "IT4BU") continue;
    const status = data[COL.statusPj] ?? "";
    if (status === "Live" || status === "Sospeso") continue;
    result.push({
      demand: data[COL.demand] ?? "",
      dominio,
      area: data[COL.area] ?? "",
      titolo: data[COL.titolo] ?? "",
      avvioAnalisi: data2[COL2.avvioAnalisi] ?? "",
      avvioSviluppi: data[COL.avvioSviluppi] ?? "",
      avvioTest: data[COL.avvioTest] ?? "",
      glActual: data[COL.glActual] ?? "",
      rag: data[COL.rag] ?? "",
      note: data[COL.commentiPpt] ?? "",
    });
  }
  return result;
}

// ---------------------------------------------------------------------------
// Slide 5 — Overview Progetti (3 card riepilogative)
// ---------------------------------------------------------------------------

// Le sole 3 fasi "in pipeline" del processo di approvazione IT Board (le altre
// possibili es. "Approvato Comitato Esecutivo"/"Carry Over"/"Non Approvato" sono
// gia' decise e non compaiono in questa overview) — ordine confermato sul file
// Excel reale, foglio "2.1_Pipeline proj. in approv.".
const OVERVIEW_APPROVAL_STATES = ["Da Portare in IT Board", "Deroga", "In approvazione Comitato"] as const;
const OVERVIEW_DOMINIO_ORDER = ["IT4BU", "IT4IT", "IT4REG"] as const;
const OVERVIEW_EXEC_STATUS_ORDER = ["Da avviare", "Analysis", "Development", "Test/UAT"] as const;
const OVERVIEW_EXCLUDED_STATUS = new Set(["Live", "Sospeso"]);

// Struttura "grezza" (con l'elenco titoli, non solo il conteggio): fonte comune sia
// per le card riassuntive di slide 5 sia per il dettaglio di slide 6/7/8.
interface OverviewBucket {
  label: string;
  titles: string[];
}
interface OverviewGroupDetail {
  label: string;
  buckets: OverviewBucket[];
}
interface OverviewData {
  progettiGroups: OverviewGroupDetail[];
  strategiciGroups: OverviewGroupDetail[];
  esecuzioneBuckets: OverviewBucket[];
}

async function getOverviewData(): Promise<OverviewData> {
  const [rows1, rows2WithKey, sheet1ByKey] = await Promise.all([getSheet1Rows(), getSheet2RowsWithKey(), getSheet1ByKey()]);

  // Un progetto puo' comparire ancora come "Deroga"/ecc. sul foglio 1.2 (dato non
  // aggiornato) pur essendo gia' Live/Sospeso sul foglio 1.1 — va escluso anche qui,
  // stessa regola delle card 3/slide 3/4. Se non c'e' match su 1.1 (progetto non ancora
  // in Execution) la riga resta inclusa: non abbiamo elementi per escluderla.
  const rows2 = rows2WithKey
    .filter(({ rowKey }) => {
      const status = sheet1ByKey.get(rowKey)?.[COL.statusPj];
      return status === undefined || !OVERVIEW_EXCLUDED_STATUS.has(status);
    })
    .map(({ data }) => data);

  // Le 3 fasi (e i 4 stati esecuzione, sotto) sono sempre presenti nell'array, anche
  // quando vuote: slide 6/7/8 assegnano una colonna FISSA per indice a ciascuna fase/
  // stato (vedi renderApprovalDetailSlide/renderExecutionDetailSlide), quindi filtrare
  // qui le voci vuote farebbe scivolare le fasi successive nella colonna sbagliata.
  // Chi vuole nascondere le voci vuote (slide 5) lo fa a valle, in toApprovalCard/
  // toExecutionCard.
  const buildApprovalGroups = (programmaValue: string): OverviewGroupDetail[] => {
    const filtered = rows2.filter((r) => (r[COL2.programmaCalcolato] ?? "") === programmaValue);
    return OVERVIEW_APPROVAL_STATES.map((state) => {
      const byDominio = new Map<string, string[]>();
      for (const r of filtered) {
        if (r[COL2.statoApprovazioneCalcolato] !== state) continue;
        const dominio = r[COL2.dominio] ?? "";
        if (!dominio) continue;
        if (!byDominio.has(dominio)) byDominio.set(dominio, []);
        byDominio.get(dominio)!.push(r[COL2.titolo] ?? "");
      }
      const buckets = OVERVIEW_DOMINIO_ORDER.filter((d) => byDominio.has(d)).map((d) => ({ label: d, titles: byDominio.get(d)! }));
      return { label: state, buckets };
    });
  };

  const esecuzioneBuckets: OverviewBucket[] = (() => {
    const byStatus = new Map<string, string[]>();
    for (const r of rows1) {
      const status = r[COL.statusPj] ?? "";
      if (!status || OVERVIEW_EXCLUDED_STATUS.has(status)) continue;
      if (!byStatus.has(status)) byStatus.set(status, []);
      byStatus.get(status)!.push(r[COL.titolo] ?? "");
    }
    return OVERVIEW_EXEC_STATUS_ORDER.map((s) => ({ label: s, titles: byStatus.get(s) ?? [] }));
  })();

  return {
    progettiGroups: buildApprovalGroups("Progetti"),
    strategiciGroups: buildApprovalGroups("Programma strategico"),
    esecuzioneBuckets,
  };
}

interface OverviewCard {
  cardLabel: string;
  total: number;
  groups: { label: string; rows: { label: string; count: number }[] }[];
}

function toApprovalCard(groups: OverviewGroupDetail[], cardLabel: string): OverviewCard {
  const outGroups = groups
    .map((g) => ({ label: g.label, rows: g.buckets.map((b) => ({ label: b.label, count: b.titles.length })).filter((r) => r.count > 0) }))
    .filter((g) => g.rows.length > 0);
  const total = outGroups.reduce((sum, g) => sum + g.rows.reduce((s, r) => s + r.count, 0), 0);
  return { cardLabel, total, groups: outGroups };
}

function toExecutionCard(buckets: OverviewBucket[]): OverviewCard {
  const rows = buckets.map((b) => ({ label: b.label, count: b.titles.length })).filter((r) => r.count > 0);
  const total = rows.reduce((sum, r) => sum + r.count, 0);
  return { cardLabel: "PROGETTI IN ESECUZIONE", total, groups: rows.length ? [{ label: "Stato progetti", rows }] : [] };
}

// Geometria misurata sulla slide 5 originale del template (le 3 card condividono
// esattamente lo stesso schema verticale, solo traslate orizzontalmente).
const OVERVIEW_CARD_X_OFFSETS = [0, 5816575, 11633150];
const OVERVIEW_CONTENT_X = 876300;
const OVERVIEW_TEXT_WIDTH = 5392393; // larghezza box numero/etichetta card/header gruppo
const OVERVIEW_PILL_WIDTH = 4902175;
const OVERVIEW_PILL_RIGHT_PAD = 76200;
const OVERVIEW_ROW_TEXT_INSET = 152400;
const OVERVIEW_COUNT_Y = 2700338;
const OVERVIEW_COUNT_H = 723900;
const OVERVIEW_LABEL_Y = 3500438;
const OVERVIEW_LABEL_H = 276225;
const OVERVIEW_FIRST_HEADER_Y = 3967163;
const OVERVIEW_HEADER_H = 252413;
const OVERVIEW_GAP_HEADER_TO_PILL = 57149;
const OVERVIEW_PILL_H = 423863;
const OVERVIEW_ROW_PITCH = 500063;
const OVERVIEW_ROW_GAP = OVERVIEW_ROW_PITCH - OVERVIEW_PILL_H;
const OVERVIEW_GROUP_GAP = 190500;
const OVERVIEW_PILL_RADIUS_IN = emuToIn(133385); // = raggio "adj" del roundRect originale (31461/100000 * min(w,h)/2)

function renderOverviewCard(pSlide: IPptxGenJSSlide, xOffset: number, card: OverviewCard) {
  const x = OVERVIEW_CONTENT_X + xOffset;

  pSlide.addText(String(card.total), {
    x: emuToIn(x), y: emuToIn(OVERVIEW_COUNT_Y), w: emuToIn(OVERVIEW_TEXT_WIDTH), h: emuToIn(OVERVIEW_COUNT_H),
    fontFace: FONT, fontSize: 54, bold: true, color: "005F63", valign: "top",
  } as never);
  pSlide.addText(card.cardLabel, {
    x: emuToIn(x), y: emuToIn(OVERVIEW_LABEL_Y), w: emuToIn(OVERVIEW_TEXT_WIDTH), h: emuToIn(OVERVIEW_LABEL_H),
    fontFace: FONT, fontSize: 16.5, bold: true, color: "585858", valign: "top",
  } as never);

  let y = OVERVIEW_FIRST_HEADER_Y;
  for (const group of card.groups) {
    pSlide.addText(group.label, {
      x: emuToIn(x), y: emuToIn(y), w: emuToIn(OVERVIEW_TEXT_WIDTH), h: emuToIn(OVERVIEW_HEADER_H),
      fontFace: FONT, fontSize: 15, bold: true, color: "008085", valign: "top",
    } as never);
    y += OVERVIEW_HEADER_H + OVERVIEW_GAP_HEADER_TO_PILL;

    for (const row of group.rows) {
      pSlide.addShape("roundRect" as never, {
        x: emuToIn(x), y: emuToIn(y), w: emuToIn(OVERVIEW_PILL_WIDTH), h: emuToIn(OVERVIEW_PILL_H),
        fill: { color: "F2F5F7" }, line: { type: "none" }, rectRadius: OVERVIEW_PILL_RADIUS_IN,
      } as never);
      pSlide.addText(row.label, {
        x: emuToIn(x + OVERVIEW_ROW_TEXT_INSET), y: emuToIn(y), w: emuToIn(OVERVIEW_PILL_WIDTH - OVERVIEW_ROW_TEXT_INSET), h: emuToIn(OVERVIEW_PILL_H),
        fontFace: FONT, fontSize: 15, color: "2E3033", valign: "middle",
      } as never);
      pSlide.addText(String(row.count), {
        x: emuToIn(x), y: emuToIn(y), w: emuToIn(OVERVIEW_PILL_WIDTH - OVERVIEW_PILL_RIGHT_PAD), h: emuToIn(OVERVIEW_PILL_H),
        fontFace: FONT, fontSize: 15, bold: true, color: "2E3033", align: "right", valign: "middle",
      } as never);
      y += OVERVIEW_ROW_PITCH;
    }
    y = y - OVERVIEW_ROW_GAP + OVERVIEW_GROUP_GAP;
  }
}

function renderOverviewSlide(
  pSlide: IPptxGenJSSlide,
  cards: { progetti: OverviewCard; strategici: OverviewCard; esecuzione: OverviewCard }
) {
  const today = new Date().toLocaleDateString("it-IT", { day: "2-digit", month: "long", year: "numeric" });
  pSlide.addText(today, {
    x: emuToIn(16089511), y: emuToIn(535781), w: emuToIn(1789688), h: emuToIn(300038),
    fontFace: FONT, fontSize: 18, bold: true, color: "8E8E8E", align: "left",
  } as never);

  renderOverviewCard(pSlide, OVERVIEW_CARD_X_OFFSETS[0], cards.progetti);
  renderOverviewCard(pSlide, OVERVIEW_CARD_X_OFFSETS[1], cards.strategici);
  renderOverviewCard(pSlide, OVERVIEW_CARD_X_OFFSETS[2], cards.esecuzione);
}

// ---------------------------------------------------------------------------
// Slide 6/7 — dettaglio progetti per stato di approvazione (Progetti / Strategici)
// ---------------------------------------------------------------------------
// Stesso schema a 3 colonne del template (una colonna per stato, ordine fisso
// OVERVIEW_APPROVAL_STATES), riusando gli stessi OVERVIEW_CARD_X_OFFSETS di
// slide 5. A differenza dell'originale (badge posizionato subito dopo il testo
// dell'etichetta, larghezza hardcoded per stato) il badge conteggio qui e'
// ancorato al bordo destro della colonna: piu' robusto, non richiede conoscere
// in anticipo la larghezza del testo di ogni stato.

const OVERVIEW_DETAIL_COL_W = 5511775;
const OVERVIEW_DETAIL_SUBTITLE_Y = 1900238;
const OVERVIEW_DETAIL_SUBTITLE_H = 338138;
const OVERVIEW_DETAIL_HEADER_Y = 2574131;
const OVERVIEW_DETAIL_HEADER_H = 300038;
// Diametro allargato rispetto all'originale (323850, tarato solo su cifre singole):
// con conteggi a 2 cifre il testo andava a capo dentro il cerchio. Y ricalcolata per
// mantenere lo stesso centro verticale del badge originale.
const OVERVIEW_DETAIL_BADGE_D = 400050;
const OVERVIEW_DETAIL_BADGE_Y = 2505050;
const OVERVIEW_DETAIL_FIRST_BOX_Y = 3019425;
const OVERVIEW_DETAIL_BOX_GAP = 95250; // tra un box-dominio e il successivo nella stessa colonna
const OVERVIEW_DETAIL_BOX_INSET = 152400; // padding orizzontale interno al box
const OVERVIEW_DETAIL_BOX_LABEL_Y_OFFSET = 114300;
const OVERVIEW_DETAIL_BOX_LABEL_H = 252413;
const OVERVIEW_DETAIL_BOX_BULLETS_Y_OFFSET = 385763;
const OVERVIEW_DETAIL_BOX_BOTTOM_PAD = 76200;
const OVERVIEW_DETAIL_BOX_RADIUS_IN = emuToIn(60000); // arrotondamento sottile, uniforme (l'originale variava leggermente per box)
// Stima empirica per il font/larghezza dei bullet (17pt Arial in ~5.86in di colonna,
// interlinea 119259%) calibrata sul template — approssimata, come altrove nel file.
const OVERVIEW_DETAIL_BULLET_CHARS_PER_LINE = 46;
const OVERVIEW_DETAIL_BULLET_LINE_H = 257482;
const OVERVIEW_DETAIL_BULLET_FONT_SIZE = 17;
const OVERVIEW_DETAIL_BULLET_LINE_SPACING = 20.27;
// Come per slide 8: una colonna puo' avere piu' progetti di quanti ne mostrasse
// l'esempio statico del template — se il contenuto normale eccede lo spazio
// disponibile, l'intera colonna si rimpicciolisce in proporzione (vedi
// computeExecColumnScale per lo stesso principio applicato a slide 8).
const OVERVIEW_DETAIL_MIN_SCALE = 0.6;
const OVERVIEW_DETAIL_BUDGET_BOTTOM = 9600000;

function estimateBulletLines(text: string): number {
  return Math.max(1, Math.ceil(("• " + text).length / OVERVIEW_DETAIL_BULLET_CHARS_PER_LINE));
}

function computeApprovalColumnScale(buckets: OverviewBucket[]): number {
  if (buckets.length === 0) return 1;
  const boxHeight = (bucket: OverviewBucket) => {
    const lines = bucket.titles.reduce((sum, t) => sum + estimateBulletLines(t), 0);
    return OVERVIEW_DETAIL_BOX_BULLETS_Y_OFFSET + lines * OVERVIEW_DETAIL_BULLET_LINE_H + OVERVIEW_DETAIL_BOX_BOTTOM_PAD;
  };
  const naturalHeight = buckets.reduce((sum, b) => sum + boxHeight(b), 0) + (buckets.length - 1) * OVERVIEW_DETAIL_BOX_GAP;
  const budget = OVERVIEW_DETAIL_BUDGET_BOTTOM - OVERVIEW_DETAIL_FIRST_BOX_Y;
  if (naturalHeight <= budget) return 1;
  return Math.max(OVERVIEW_DETAIL_MIN_SCALE, budget / naturalHeight);
}

function renderApprovalDetailColumn(pSlide: IPptxGenJSSlide, colX: number, group: OverviewGroupDetail) {
  const count = group.buckets.reduce((sum, b) => sum + b.titles.length, 0);
  const badgeX = colX + OVERVIEW_DETAIL_COL_W - OVERVIEW_DETAIL_BADGE_D;

  pSlide.addText(group.label, {
    x: emuToIn(colX), y: emuToIn(OVERVIEW_DETAIL_HEADER_Y), w: emuToIn(badgeX - colX - 38100), h: emuToIn(OVERVIEW_DETAIL_HEADER_H),
    fontFace: FONT, fontSize: 18, bold: true, color: "2E3033", valign: "top",
  } as never);
  pSlide.addShape("ellipse" as never, {
    x: emuToIn(badgeX), y: emuToIn(OVERVIEW_DETAIL_BADGE_Y), w: emuToIn(OVERVIEW_DETAIL_BADGE_D), h: emuToIn(OVERVIEW_DETAIL_BADGE_D),
    fill: { color: "E6EBF0" }, line: { type: "none" },
  } as never);
  pSlide.addText(String(count), {
    x: emuToIn(badgeX), y: emuToIn(OVERVIEW_DETAIL_BADGE_Y), w: emuToIn(OVERVIEW_DETAIL_BADGE_D), h: emuToIn(OVERVIEW_DETAIL_BADGE_D),
    fontFace: FONT, fontSize: 15, bold: true, color: "4F4F4F", align: "center", valign: "middle", wrap: false,
  } as never);

  const scale = computeApprovalColumnScale(group.buckets);
  let y = OVERVIEW_DETAIL_FIRST_BOX_Y;
  for (const bucket of group.buckets) {
    const lines = bucket.titles.reduce((sum, t) => sum + estimateBulletLines(t), 0);
    const bulletsH = lines * OVERVIEW_DETAIL_BULLET_LINE_H * scale;
    const bulletsYOffset = OVERVIEW_DETAIL_BOX_BULLETS_Y_OFFSET * scale;
    const boxH = bulletsYOffset + bulletsH + OVERVIEW_DETAIL_BOX_BOTTOM_PAD * scale;

    pSlide.addShape("roundRect" as never, {
      x: emuToIn(colX), y: emuToIn(y), w: emuToIn(OVERVIEW_DETAIL_COL_W), h: emuToIn(boxH),
      fill: { color: "F2F5F7" }, line: { type: "none" }, rectRadius: OVERVIEW_DETAIL_BOX_RADIUS_IN,
    } as never);
    pSlide.addText(bucket.label, {
      x: emuToIn(colX + OVERVIEW_DETAIL_BOX_INSET), y: emuToIn(y + OVERVIEW_DETAIL_BOX_LABEL_Y_OFFSET * scale),
      w: emuToIn(OVERVIEW_DETAIL_COL_W - 2 * OVERVIEW_DETAIL_BOX_INSET), h: emuToIn(OVERVIEW_DETAIL_BOX_LABEL_H * scale),
      fontFace: FONT, fontSize: 15 * scale, bold: true, color: "008085", valign: "top",
    } as never);

    const bulletRuns = bucket.titles.map((t, i) => ({
      text: "• " + t,
      options: { breakLine: i < bucket.titles.length - 1 },
    }));
    pSlide.addText(bulletRuns as never, {
      x: emuToIn(colX + OVERVIEW_DETAIL_BOX_INSET), y: emuToIn(y + bulletsYOffset),
      w: emuToIn(OVERVIEW_DETAIL_COL_W - 2 * OVERVIEW_DETAIL_BOX_INSET), h: emuToIn(bulletsH),
      fontFace: FONT, fontSize: OVERVIEW_DETAIL_BULLET_FONT_SIZE * scale, color: "2E3033", valign: "top",
      lineSpacing: OVERVIEW_DETAIL_BULLET_LINE_SPACING * scale,
    } as never);

    y += boxH + OVERVIEW_DETAIL_BOX_GAP * scale;
  }
}

function renderApprovalDetailSlide(pSlide: IPptxGenJSSlide, subtitle: string, groups: OverviewGroupDetail[]) {
  const today = new Date().toLocaleDateString("it-IT", { day: "2-digit", month: "long", year: "numeric" });
  pSlide.addText(today, {
    x: emuToIn(16089511), y: emuToIn(535781), w: emuToIn(1789688), h: emuToIn(300038),
    fontFace: FONT, fontSize: 18, bold: true, color: "8E8E8E", align: "left",
  } as never);
  pSlide.addText(subtitle, {
    x: emuToIn(571500), y: emuToIn(OVERVIEW_DETAIL_SUBTITLE_Y), w: emuToIn(18859500), h: emuToIn(OVERVIEW_DETAIL_SUBTITLE_H),
    fontFace: FONT, fontSize: 16.5, color: "585858", valign: "top",
  } as never);

  groups.forEach((group, i) => {
    renderApprovalDetailColumn(pSlide, 571500 + OVERVIEW_CARD_X_OFFSETS[i], group);
  });
}

// ---------------------------------------------------------------------------
// Slide 8 — dettaglio progetti in esecuzione (per Status Pj)
// ---------------------------------------------------------------------------
// 4 colonne uguali (una per stato, ordine fisso OVERVIEW_EXEC_STATUS_ORDER), ognuna
// con un'intestazione piena e un elenco verticale di righe (una per progetto) — niente
// raggruppamento per Dominio qui, a differenza di slide 6/7.

const OVERVIEW_EXEC_COL_X = [571500, 4905375, 9239250, 13573125];
const OVERVIEW_EXEC_COL_W = 4143375;
const OVERVIEW_EXEC_HEADER_Y = 2543175;
const OVERVIEW_EXEC_HEADER_H = 395288;
const OVERVIEW_EXEC_HEADER_LABEL_INSET_X = 119743;
const OVERVIEW_EXEC_HEADER_LABEL_Y_OFFSET = 84365;
const OVERVIEW_EXEC_HEADER_RADIUS_IN = emuToIn(38103);
const OVERVIEW_EXEC_FIRST_ROW_Y = 3033713;
const OVERVIEW_EXEC_ROW_GAP = 76200;
const OVERVIEW_EXEC_ROW_TEXT_INSET = 133350;
const OVERVIEW_EXEC_ROW_TEXT_Y_OFFSET = 95250;
const OVERVIEW_EXEC_ROW_RADIUS_IN = emuToIn(66675);
// Stima empirica: 1 riga -> 381000 EMU, 2 righe -> 571500 EMU (12pt Arial, ~4.38in di colonna).
const OVERVIEW_EXEC_ROW_BASE_H = 381000;
const OVERVIEW_EXEC_ROW_EXTRA_LINE_H = 190500;
const OVERVIEW_EXEC_CHARS_PER_LINE = 49;
const OVERVIEW_EXEC_ROW_FONT_SIZE = 12;
// Sotto quest'altezza il testo diventerebbe illeggibile: meglio un overflow visibile
// (segnale che serve rivedere il layout) che testo indecifrabile.
const OVERVIEW_EXEC_MIN_SCALE = 0.6;
const OVERVIEW_EXEC_BUDGET_BOTTOM = 9600000; // margine di sicurezza sopra al numero di pagina

function estimateExecRowHeight(title: string): number {
  const lines = Math.max(1, Math.ceil(title.length / OVERVIEW_EXEC_CHARS_PER_LINE));
  return OVERVIEW_EXEC_ROW_BASE_H + Math.max(0, lines - 1) * OVERVIEW_EXEC_ROW_EXTRA_LINE_H;
}

// Una colonna puo' avere un numero di progetti imprevedibile (a differenza del
// template originale, il cui esempio statico si fermava a 10): se il contenuto a
// dimensione normale eccede lo spazio disponibile, l'intera colonna viene rimpicciolita
// (font + altezza riga + spaziatura) in proporzione, cosi' da restare sempre dentro la
// slide invece di sconfinare oltre il numero di pagina.
function computeExecColumnScale(titles: string[]): number {
  if (titles.length === 0) return 1;
  const naturalHeight = titles.reduce((sum, t) => sum + estimateExecRowHeight(t), 0) + (titles.length - 1) * OVERVIEW_EXEC_ROW_GAP;
  const budget = OVERVIEW_EXEC_BUDGET_BOTTOM - OVERVIEW_EXEC_FIRST_ROW_Y;
  if (naturalHeight <= budget) return 1;
  return Math.max(OVERVIEW_EXEC_MIN_SCALE, budget / naturalHeight);
}

function renderExecutionColumn(pSlide: IPptxGenJSSlide, colX: number, bucket: OverviewBucket) {
  pSlide.addShape("roundRect" as never, {
    x: emuToIn(colX), y: emuToIn(OVERVIEW_EXEC_HEADER_Y), w: emuToIn(OVERVIEW_EXEC_COL_W), h: emuToIn(OVERVIEW_EXEC_HEADER_H),
    fill: { color: "005F63" }, line: { type: "none" }, rectRadius: OVERVIEW_EXEC_HEADER_RADIUS_IN,
  } as never);
  pSlide.addText(bucket.label, {
    x: emuToIn(colX + OVERVIEW_EXEC_HEADER_LABEL_INSET_X), y: emuToIn(OVERVIEW_EXEC_HEADER_Y + OVERVIEW_EXEC_HEADER_LABEL_Y_OFFSET),
    w: emuToIn(OVERVIEW_EXEC_COL_W - 2 * OVERVIEW_EXEC_HEADER_LABEL_INSET_X - 400000), h: emuToIn(253773),
    fontFace: FONT, fontSize: 14.25, bold: true, color: "FFFFFF", valign: "top",
  } as never);
  pSlide.addText(String(bucket.titles.length), {
    x: emuToIn(colX), y: emuToIn(OVERVIEW_EXEC_HEADER_Y + OVERVIEW_EXEC_HEADER_LABEL_Y_OFFSET),
    w: emuToIn(OVERVIEW_EXEC_COL_W - OVERVIEW_EXEC_HEADER_LABEL_INSET_X), h: emuToIn(253773),
    fontFace: FONT, fontSize: 14.25, bold: true, color: "FFFFFF", align: "right", valign: "top",
  } as never);

  const scale = computeExecColumnScale(bucket.titles);
  let y = OVERVIEW_EXEC_FIRST_ROW_Y;
  for (const title of bucket.titles) {
    const rowH = estimateExecRowHeight(title) * scale;
    const textYOffset = OVERVIEW_EXEC_ROW_TEXT_Y_OFFSET * scale;
    pSlide.addShape("roundRect" as never, {
      x: emuToIn(colX), y: emuToIn(y), w: emuToIn(OVERVIEW_EXEC_COL_W), h: emuToIn(rowH),
      fill: { color: "F2F5F7" }, line: { type: "none" }, rectRadius: OVERVIEW_EXEC_ROW_RADIUS_IN,
    } as never);
    pSlide.addText(title, {
      x: emuToIn(colX + OVERVIEW_EXEC_ROW_TEXT_INSET), y: emuToIn(y + textYOffset),
      w: emuToIn(OVERVIEW_EXEC_COL_W - 2 * OVERVIEW_EXEC_ROW_TEXT_INSET), h: emuToIn(rowH - 2 * textYOffset),
      fontFace: FONT, fontSize: OVERVIEW_EXEC_ROW_FONT_SIZE * scale, color: "2E3033", valign: "top",
    } as never);
    y += rowH + OVERVIEW_EXEC_ROW_GAP * scale;
  }
}

function renderExecutionDetailSlide(pSlide: IPptxGenJSSlide, subtitle: string, buckets: OverviewBucket[]) {
  const today = new Date().toLocaleDateString("it-IT", { day: "2-digit", month: "long", year: "numeric" });
  pSlide.addText(today, {
    x: emuToIn(16089511), y: emuToIn(535781), w: emuToIn(1789688), h: emuToIn(300038),
    fontFace: FONT, fontSize: 18, bold: true, color: "8E8E8E", align: "left",
  } as never);
  pSlide.addText(subtitle, {
    x: emuToIn(571500), y: emuToIn(OVERVIEW_DETAIL_SUBTITLE_Y), w: emuToIn(18859500), h: emuToIn(OVERVIEW_DETAIL_SUBTITLE_H),
    fontFace: FONT, fontSize: 16.5, color: "585858", valign: "top",
  } as never);

  buckets.forEach((bucket, i) => {
    renderExecutionColumn(pSlide, OVERVIEW_EXEC_COL_X[i] ?? OVERVIEW_EXEC_COL_X[OVERVIEW_EXEC_COL_X.length - 1], bucket);
  });
}

// ---------------------------------------------------------------------------
// Slide 3/4 — tabelle RAG Rosso/Giallo
// ---------------------------------------------------------------------------

const RAG_LAYOUT = {
  marginX: emuToIn(571500),
  contentW: emuToIn(17145000),
  firstRowY: emuToIn(2543175),
  rowAreaBottomEmu: 9600000, // spazio prima del numero di pagina in basso
  tableRightEdgeEmu: 571500 + 17145000,
  cols: {
    dominio: { textX: emuToIn(771525), textW: emuToIn(1993999) },
    progetto: { textX: emuToIn(2994124), textW: emuToIn(3921640) },
    pm: { textX: emuToIn(7097464), textW: emuToIn(1823070) },
    issue: { textX: emuToIn(9149135), textW: emuToIn(3393316) },
    owner: { textX: emuToIn(12739539), textW: emuToIn(2864992) },
    due: { textX: emuToIn(15817007), textW: emuToIn(1139130) },
  },
};

const RAG_ACCENT: Record<"Rosso" | "Giallo", string> = { Rosso: "E32118", Giallo: "EDA900" };
const RAG_TITLE: Record<"Rosso" | "Giallo", string> = {
  Rosso: "Overview Progetti — RAG Rosso",
  Giallo: "Overview Progetti — RAG Giallo",
};

// Stima empirica: 1 riga -> 657225 EMU, 2 righe -> 1123950 EMU (calibrata sul template).
function estimateRagRowHeightEmu(issueText: string): number {
  const charsPerLine = 58;
  const lines = Math.max(1, Math.ceil(issueText.length / charsPerLine));
  return 657225 + Math.max(0, lines - 1) * 466725;
}

function paginateRagRows(rows: RagRow[]): RagRow[][] {
  const budget = RAG_LAYOUT.rowAreaBottomEmu - 2543175;
  const pages: RagRow[][] = [];
  let current: RagRow[] = [];
  let currentHeight = 0;
  for (const row of rows) {
    const h = estimateRagRowHeightEmu(row.commenti);
    if (current.length > 0 && currentHeight + h > budget) {
      pages.push(current);
      current = [];
      currentHeight = 0;
    }
    current.push(row);
    currentHeight += h;
  }
  if (current.length) pages.push(current);
  return pages;
}

function renderRagSlide(
  pSlide: IPptxGenJSSlide,
  pageRows: RagRow[],
  rag: "Rosso" | "Giallo",
  opts: { isContinuation: boolean; totalCount: number }
) {
  const accentColor = RAG_ACCENT[rag];
  const today = new Date().toLocaleDateString("it-IT", { day: "2-digit", month: "long", year: "numeric" });

  pSlide.addText(today, {
    x: emuToIn(16089511), y: emuToIn(535781), w: emuToIn(1789688), h: emuToIn(300038),
    fontFace: FONT, fontSize: 18, bold: true, color: "8E8E8E", align: "left",
  } as never);

  if (opts.isContinuation) {
    pSlide.addText(`${RAG_TITLE[rag]} (segue)`, {
      x: emuToIn(571500), y: emuToIn(1366838), w: emuToIn(8000000), h: emuToIn(428625),
      fontFace: FONT, fontSize: 27, bold: true, color: "2E3033",
    } as never);
  }

  const badgeD = emuToIn(419100);
  const badgeX = emuToIn(RAG_LAYOUT.tableRightEdgeEmu) - badgeD;
  const badgeY = emuToIn(1352550);
  pSlide.addShape("ellipse" as never, {
    x: badgeX, y: badgeY, w: badgeD, h: badgeD, fill: { color: accentColor }, line: { type: "none" },
  } as never);
  pSlide.addText(String(opts.totalCount), {
    x: badgeX - emuToIn(38100), y: badgeY, w: badgeD + emuToIn(76200), h: emuToIn(457200),
    align: "center", valign: "middle", fontFace: FONT, fontSize: 18, bold: true, color: "FFFFFF",
  } as never);

  let y = RAG_LAYOUT.firstRowY;
  pageRows.forEach((row, i) => {
    const rowH = emuToIn(estimateRagRowHeightEmu(row.commenti));
    const shaded = i % 2 === 0;

    if (shaded) {
      pSlide.addShape("rect" as never, {
        x: RAG_LAYOUT.marginX, y, w: RAG_LAYOUT.contentW, h: rowH, fill: { color: "F2F2F2" }, line: { type: "none" },
      } as never);
    }
    pSlide.addShape("rect" as never, {
      x: RAG_LAYOUT.marginX, y, w: emuToIn(47625), h: rowH, fill: { color: accentColor }, line: { type: "none" },
    } as never);

    const textY = y + emuToIn(95250);
    const cellCommon = { y: textY, h: rowH - emuToIn(95250) * 2, fontFace: FONT, fontSize: 15, valign: "top" };
    pSlide.addText(row.area, { ...cellCommon, x: RAG_LAYOUT.cols.dominio.textX, w: RAG_LAYOUT.cols.dominio.textW, color: "4F4F4F" } as never);
    pSlide.addText(row.titolo, { ...cellCommon, x: RAG_LAYOUT.cols.progetto.textX, w: RAG_LAYOUT.cols.progetto.textW, color: "2E3033", bold: true } as never);
    pSlide.addText(row.pm, { ...cellCommon, x: RAG_LAYOUT.cols.pm.textX, w: RAG_LAYOUT.cols.pm.textW, color: "4F4F4F" } as never);
    pSlide.addText(row.commenti, { ...cellCommon, x: RAG_LAYOUT.cols.issue.textX, w: RAG_LAYOUT.cols.issue.textW, color: "4F4F4F" } as never);
    pSlide.addText("", { ...cellCommon, x: RAG_LAYOUT.cols.owner.textX, w: RAG_LAYOUT.cols.owner.textW, color: "4F4F4F" } as never);
    pSlide.addText("", { ...cellCommon, x: RAG_LAYOUT.cols.due.textX, w: RAG_LAYOUT.cols.due.textW, color: "4F4F4F" } as never);

    y += rowH;
  });
}

// ---------------------------------------------------------------------------
// Slide 10 — timeline annuale per Area (solo Dominio IT4BU)
// ---------------------------------------------------------------------------

const REPORT_YEAR = 2026; // anno mostrato in "Timeline 2026" (testo statico nel template)
const BAR_START = 4000500;
const BAR_WIDTH = 9772650;
const MAX_TIMELINE_ROWS_PER_PAGE = 4; // verificato sui dati reali: 27 progetti / 4 = 7 pagine, come il template originale

const TIMELINE_ROW1 = {
  titleY: 2238375,
  trackY: 2486025,
  dateAboveY: 2305050,
  dateBelowY: 2781300,
  ragDotY: 2514600,
  noteY: 2171700,
};
const TIMELINE_TITLE_X = 571500;
const TIMELINE_TITLE_W = 3531870;
const TIMELINE_RAG_DOT_X = 14268450;
const TIMELINE_RAG_DOT_D = 209550;
const TIMELINE_NOTE_X = 14973300;
const TIMELINE_NOTE_W = 2825496;
const TIMELINE_ROW_PITCH = 1285875;

// Un colore per fase/milestone, nell'ordine Avvio Analisi -> Avvio Sviluppi -> Avvio Test -> Go Live
// (colori identici agli swatch della legenda gia' presenti nel template, incluso l'oro per Go Live).
const PHASE_COLORS = ["65DCE2", "00B7BD", "008085", "FFC627"];
const TIMELINE_RAG_COLORS: Record<string, string> = { Rosso: "E32118", Giallo: "EDA900", Verde: "1F8A5F" };

function isValidIsoDate(s: string | undefined): s is string {
  return typeof s === "string" && /^\d{4}-\d{2}-\d{2}$/.test(s);
}
function yearOf(s: string): number {
  return parseInt(s.slice(0, 4), 10);
}
function dayOfYear(dateStr: string): number {
  const d = new Date(dateStr + "T00:00:00Z");
  const start = new Date(Date.UTC(d.getUTCFullYear(), 0, 1));
  return Math.round((d.getTime() - start.getTime()) / 86400000) + 1;
}
function dateX(dateStr: string): number {
  const doy = dayOfYear(dateStr);
  return BAR_START + ((doy - 1) / 365) * BAR_WIDTH;
}
function formatDateLabel(s: string): string {
  const [, m, d] = s.split("-");
  return `${d}/${m}`;
}

// Il box del titolo ospita ~29 caratteri/riga a 17.25pt bold in una colonna di 3.86in;
// TIMELINE_ROW_PITCH e' calibrato su un titolo di riferimento a 2 righe, quindi un
// titolo piu' lungo necessita di altezza extra (altrimenti si sovrappone alla riga
// successiva) — stessa euristica delle slide 3/4.
const TITLE_CHARS_PER_LINE = 29;
const TITLE_LINE_HEIGHT_EMU = 276225;
const TITLE_BASE_LINES = 2;
function computeTimelineRowHeight(displayTitle: string): number {
  const lines = Math.max(1, Math.ceil(displayTitle.length / TITLE_CHARS_PER_LINE));
  const extraLines = Math.max(0, lines - TITLE_BASE_LINES);
  return TIMELINE_ROW_PITCH + extraLines * TITLE_LINE_HEIGHT_EMU;
}

function paginateFixed<T>(rows: T[], size: number): T[][] {
  const pages: T[][] = [];
  for (let i = 0; i < rows.length; i += size) pages.push(rows.slice(i, i + size));
  return pages;
}

function renderTimelineSlide(
  pSlide: IPptxGenJSSlide,
  pageRows: TimelineRow[],
  opts: { area: string; dominio: string; pageIndex: number; totalPages: number }
) {
  const today = new Date().toLocaleDateString("it-IT", { day: "2-digit", month: "long", year: "numeric" });
  const headerText = `${opts.dominio} - ${opts.area} · ${opts.pageIndex + 1}/${opts.totalPages}`;
  pSlide.addText(headerText, {
    x: emuToIn(2248421), y: emuToIn(535781), w: emuToIn(9000000), h: emuToIn(300038),
    fontFace: FONT, fontSize: 18, bold: true, color: "008085",
  } as never);
  pSlide.addText(today, {
    x: emuToIn(16089511), y: emuToIn(535781), w: emuToIn(1789688), h: emuToIn(300038),
    fontFace: FONT, fontSize: 18, bold: true, color: "8E8E8E",
  } as never);

  let y0 = 0;
  pageRows.forEach((row) => {
    const displayTitle = `${row.demand} — ${row.titolo}`;
    const rowHeight = computeTimelineRowHeight(displayTitle);

    // Demand + titolo come un unico blocco di testo (niente riga sottotitolo separata,
    // che altrimenti collide con la successiva quando il titolo va su piu' righe). Il
    // Demand ha uno stile diverso (corsivo, non in grassetto, colore attenuato) per
    // restare distinguibile dal titolo; il PM non viene piu' mostrato.
    pSlide.addText(
      [
        { text: `${row.demand} — `, options: { bold: false, italic: true, color: "8E8E8E" } },
        { text: row.titolo, options: { bold: true, color: "2E3033" } },
      ] as never,
      {
        x: emuToIn(TIMELINE_TITLE_X), y: emuToIn(TIMELINE_ROW1.titleY + y0), w: emuToIn(TIMELINE_TITLE_W),
        h: emuToIn(rowHeight - 133350), fontFace: FONT, fontSize: 17.25, valign: "top",
      } as never
    );

    pSlide.addShape("roundRect" as never, {
      x: emuToIn(BAR_START), y: emuToIn(TIMELINE_ROW1.trackY + y0), w: emuToIn(BAR_WIDTH), h: emuToIn(266700),
      fill: { color: "F2F5F7" }, line: { type: "none" }, rectRadius: 0.5,
    } as never);

    const milestoneDates = [row.avvioAnalisi, row.avvioSviluppi, row.avvioTest, row.glActual];
    // Salta le milestone iniziali di un anno precedente (progetti "Carry Over" con
    // Analisi iniziata nel 2025 - gia' avvenuta prima dell'asse di quest'anno), poi
    // tiene una sequenza di date valide, fermandosi alla prima fase non ancora raggiunta.
    let start = 0;
    while (start < milestoneDates.length && isValidIsoDate(milestoneDates[start]) && yearOf(milestoneDates[start]) < REPORT_YEAR) {
      start++;
    }
    const validDates: { date: string; phaseIndex: number }[] = [];
    for (let k = start; k < milestoneDates.length; k++) {
      const d = milestoneDates[k];
      if (!isValidIsoDate(d) || yearOf(d) < REPORT_YEAR) break;
      validDates.push({ date: d, phaseIndex: k });
    }

    for (let s = 0; s < validDates.length - 1; s++) {
      const x1 = dateX(validDates[s].date);
      const x2 = dateX(validDates[s + 1].date);
      pSlide.addShape("rect" as never, {
        x: emuToIn(x1), y: emuToIn(TIMELINE_ROW1.trackY + y0), w: emuToIn(Math.max(0, x2 - x1)), h: emuToIn(266700),
        fill: { color: PHASE_COLORS[validDates[s].phaseIndex] }, line: { type: "none" },
      } as never);
    }

    // Riquadro largo + wrap disabilitato cosi' "17/06" non va mai a capo (centrato
    // sul punto della milestone). Ogni data ha anche un pallino colorato per fase,
    // cosi' resta chiaro a quale fase appartiene anche quando non segue un segmento.
    const DATE_LABEL_W = 750000;
    const DATE_DOT_D = 114300;
    validDates.forEach(({ date, phaseIndex }, di) => {
      const x = dateX(date);
      const above = di % 2 === 0;
      const phaseColor = PHASE_COLORS[phaseIndex];
      pSlide.addShape("ellipse" as never, {
        x: emuToIn(x - DATE_DOT_D / 2), y: emuToIn(TIMELINE_ROW1.trackY + y0 + (266700 - DATE_DOT_D) / 2),
        w: emuToIn(DATE_DOT_D), h: emuToIn(DATE_DOT_D), fill: { color: phaseColor }, line: { color: "FFFFFF", width: 0.75 },
      } as never);
      pSlide.addText(formatDateLabel(date), {
        x: emuToIn(x - DATE_LABEL_W / 2), y: emuToIn((above ? TIMELINE_ROW1.dateAboveY : TIMELINE_ROW1.dateBelowY) + y0),
        w: emuToIn(DATE_LABEL_W), h: emuToIn(214313), fontFace: FONT, fontSize: 11.25,
        bold: di === validDates.length - 1, color: "8E8E8E", align: "center", wrap: false,
      } as never);
    });

    const ragColor = TIMELINE_RAG_COLORS[row.rag] || "C9C9C9";
    pSlide.addShape("ellipse" as never, {
      x: emuToIn(TIMELINE_RAG_DOT_X), y: emuToIn(TIMELINE_ROW1.ragDotY + y0), w: emuToIn(TIMELINE_RAG_DOT_D), h: emuToIn(TIMELINE_RAG_DOT_D),
      fill: { color: ragColor }, line: { type: "none" },
    } as never);

    pSlide.addText(row.note, {
      x: emuToIn(TIMELINE_NOTE_X), y: emuToIn(TIMELINE_ROW1.noteY + y0), w: emuToIn(TIMELINE_NOTE_W), h: emuToIn(933450),
      fontFace: FONT, fontSize: 14.25, color: "4F4F4F", valign: "top",
    } as never);

    y0 += rowHeight;
  });
}

// ---------------------------------------------------------------------------
// Generazione del file .pptx completo
// ---------------------------------------------------------------------------

// Scopre a runtime i nomi delle shape "dinamiche" da rimuovere da una slide del
// template (righe/esempi gia' presenti), invece di trascriverli a mano: tutto cio'
// che sta tra l'ultima shape statica e la prima shape statica successiva (footer o
// legenda) e' contenuto dinamico da rigenerare.
async function getDynamicShapeNames(
  // eslint-disable-next-line @typescript-eslint/no-explicit-any
  pres: any,
  slideNumber: number,
  firstDynamicName: string,
  firstNameAfter: string
): Promise<string[]> {
  const info = await pres.getInfo();
  const slide = info.slideByNumber("src", slideNumber);
  const names: string[] = slide.elements.map((e: { name: string }) => e.name);
  const startIdx = names.indexOf(firstDynamicName);
  const endIdx = names.indexOf(firstNameAfter);
  return names.slice(startIdx, endIdx);
}

export async function generateReportPptx(): Promise<Buffer> {
  const automizer = new Automizer({
    templateDir: TEMPLATE_DIR,
    outputDir: os.tmpdir(),
    removeExistingSlides: true,
    verbosity: 0,
  });

  const pres = automizer.loadRoot(TEMPLATE_FILE).load(TEMPLATE_FILE, "src");

  const [ragRosso, ragGiallo, timelineRows, overviewData] = await Promise.all([
    getRagRows("Rosso"),
    getRagRows("Giallo"),
    getTimelineRows(),
    getOverviewData(),
  ]);

  const overviewCards = {
    progetti: toApprovalCard(overviewData.progettiGroups, "PROGETTI"),
    strategici: toApprovalCard(overviewData.strategiciGroups, "PROGETTI STRATEGICI"),
    esecuzione: toExecutionCard(overviewData.esecuzioneBuckets),
  };

  // "Shape 28"/"Shape 47" sono gli sfondi statici (bordo) delle card 2/3: cadono
  // nel range solo per ordine di dichiarazione nell'XML, vanno esclusi dalla rimozione.
  const overviewShapeNames = (await getDynamicShapeNames(pres, 5, "Text 5", "Text 64")).filter(
    (name) => name !== "Shape 28" && name !== "Shape 47"
  );
  const progettiDetailShapeNames = await getDynamicShapeNames(pres, 6, "Text 3", "Text 37");
  const strategiciDetailShapeNames = await getDynamicShapeNames(pres, 7, "Text 3", "Text 25");
  const esecuzioneDetailShapeNames = await getDynamicShapeNames(pres, 8, "Text 3", "Text 72");
  const rossoShapeNames = await getDynamicShapeNames(pres, 3, "Shape 12", "Text 65");
  const gialloShapeNames = await getDynamicShapeNames(pres, 4, "Shape 12", "Text 50");
  const timelineShapeNames = await getDynamicShapeNames(pres, 10, "Shape 21", "Shape 71");

  const rossoPages = paginateRagRows(ragRosso);
  const gialloPages = paginateRagRows(ragGiallo);

  const byArea = new Map<string, TimelineRow[]>();
  for (const row of timelineRows) {
    if (!byArea.has(row.area)) byArea.set(row.area, []);
    byArea.get(row.area)!.push(row);
  }
  const areaPages: { area: string; dominio: string; pageRows: TimelineRow[]; pageIndex: number; totalPages: number }[] = [];
  for (const [area, rows] of byArea) {
    const pages = paginateFixed(rows, MAX_TIMELINE_ROWS_PER_PAGE);
    pages.forEach((pageRows, pageIndex) => {
      areaPages.push({ area, dominio: rows[0]?.dominio ?? "", pageRows, pageIndex, totalPages: pages.length });
    });
  }

  for (let slideNumber = 1; slideNumber <= 10; slideNumber++) {
    if (slideNumber === 5) {
      pres.addSlide("src", 5, (slide: ISlide) => {
        slide.removeElement("Text 1");
        overviewShapeNames.forEach((name) => slide.removeElement(name));
        slide.generate((pSlide) => renderOverviewSlide(pSlide, overviewCards));
      });
      continue;
    }
    if (slideNumber === 6) {
      pres.addSlide("src", 6, (slide: ISlide) => {
        slide.removeElement("Text 1");
        progettiDetailShapeNames.forEach((name) => slide.removeElement(name));
        slide.generate((pSlide) =>
          renderApprovalDetailSlide(pSlide, `${overviewCards.progetti.total} progetti per stato di approvazione`, overviewData.progettiGroups)
        );
      });
      continue;
    }
    if (slideNumber === 7) {
      pres.addSlide("src", 7, (slide: ISlide) => {
        slide.removeElement("Text 1");
        strategiciDetailShapeNames.forEach((name) => slide.removeElement(name));
        slide.generate((pSlide) =>
          renderApprovalDetailSlide(pSlide, `${overviewCards.strategici.total} iniziative strategiche in corso`, overviewData.strategiciGroups)
        );
      });
      continue;
    }
    if (slideNumber === 8) {
      pres.addSlide("src", 8, (slide: ISlide) => {
        slide.removeElement("Text 1");
        esecuzioneDetailShapeNames.forEach((name) => slide.removeElement(name));
        slide.generate((pSlide) =>
          renderExecutionDetailSlide(pSlide, `${overviewCards.esecuzione.total} progetti attivi lungo il ciclo di delivery`, overviewData.esecuzioneBuckets)
        );
      });
      continue;
    }
    if (slideNumber === 3) {
      rossoPages.forEach((pageRows, pageIndex) => {
        pres.addSlide("src", 3, (slide: ISlide) => {
          slide.removeElement("Text 1");
          slide.removeElement("Text 4");
          slide.removeElement("Shape 3");
          if (pageIndex > 0) slide.removeElement("Text 2");
          rossoShapeNames.forEach((name) => slide.removeElement(name));
          slide.generate((pSlide) => renderRagSlide(pSlide, pageRows, "Rosso", { isContinuation: pageIndex > 0, totalCount: ragRosso.length }));
        });
      });
      continue;
    }
    if (slideNumber === 4) {
      gialloPages.forEach((pageRows, pageIndex) => {
        pres.addSlide("src", 4, (slide: ISlide) => {
          slide.removeElement("Text 1");
          slide.removeElement("Text 4");
          slide.removeElement("Shape 3");
          if (pageIndex > 0) slide.removeElement("Text 2");
          gialloShapeNames.forEach((name) => slide.removeElement(name));
          slide.generate((pSlide) => renderRagSlide(pSlide, pageRows, "Giallo", { isContinuation: pageIndex > 0, totalCount: ragGiallo.length }));
        });
      });
      continue;
    }
    if (slideNumber === 10) {
      areaPages.forEach(({ area, dominio, pageRows, pageIndex, totalPages }) => {
        pres.addSlide("src", 10, (slide: ISlide) => {
          slide.removeElement("Text 2");
          slide.removeElement("Text 3");
          timelineShapeNames.forEach((name) => slide.removeElement(name));
          slide.generate((pSlide) => renderTimelineSlide(pSlide, pageRows, { area, dominio, pageIndex, totalPages }));
        });
      });
      continue;
    }
    pres.addSlide("src", slideNumber);
  }

  const zip = await pres.getJSZip();
  const buffer = await zip.generateAsync({ type: "nodebuffer" });
  return buffer;
}
