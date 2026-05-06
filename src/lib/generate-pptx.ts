// Gera apresentação .pptx mensal de Brand Bidding com TODOS os 30 slides
// 100% fiel ao modelo Branddi (Archivo/Inter, gradiente #299FB1→#031C2D, 10"×5.625")
import pptxgen from "pptxgenjs";

// ─── Tipos ────────────────────────────────────────────────────────────────────

export interface BigNumbers {
  identificados: string;
  inativos: string;
  ocorrencias: string;
  notificados: string;
  resolvidos: string;
  notificacoesEnviadas: string;
}

export interface TratativaRow {
  agressor: string;
  agressividade: string;
  termos: string;
  topLeilao: "sim" | "nao" | "—";
  notificacoes: string;
  ultimaComunicacao: string;
  respondeu: "sim" | "nao" | "—";
  observacao: string;
}

export interface NegativacaoRow {
  agressor: string;
  data: string;
  observacao: string;
}

export interface EvolucaoRow {
  domain: string;
  mes1: string;
  mes2: string;
  mes3: string;
}

export interface ResolvidoEntry { domain: string; logoDataUrl?: string; }
export interface ProximoPasso { text: string; enabled: boolean; }

export type HeatmapIcon = "sucesso" | "whitelist" | "tratativa" | "parceiro" | "nenhum";

export interface HeatmapRow {
  icon: HeatmapIcon;
  domain: string;
}

export interface TrademarkEvidence {
  caption: string;
  imageDataUrl: string | null;
}

export interface MediacaoStep {
  text: string;
}

export interface CampanhaSlideData {
  keywordIs: string;
  keywordContains: string;
  inicioAtuacao: string;
  imageDataUrlIs: string | null;
  imageDataUrlContains: string | null;
  analysis: string;
}

export interface PresentationData {
  clientName: string;
  monthYear: string;

  bigNumbersTotal: BigNumbers;
  bigNumbersTotalAnalysis: string;
  economiaTotal: string;

  bigNumbersMes: BigNumbers;
  periodoMes: string;
  taxaSucessoMes: string;
  economiaMes: string;

  branddiScoreImage: string | null;
  branddiScoreAnalysis: string;
  branddiScoreSideNote: string;

  agressoresTotalImage: string | null;
  agressoresTotalAnalysis: string;
  agressoresTotalSideNote: string;

  agressoresSemanalImage: string | null;
  agressoresSemanalAnalysis: string;
  agressoresSemanalSideNote: string;

  termosCompostoImage: string | null;
  termoPuroImage: string | null;
  termosAnalysis: string;

  shareKeywordImage: string | null;
  shareKeywordAnalysis: string;

  shareAgressorImage: string | null;
  shareAgressorAnalysis: string;
  shareAgressorAnalysis2: string;

  afiliadosBarImage: string | null;

  bingPizzaPlataformaImage: string | null;
  bingPizzaTermosImage: string | null;
  bingAnalysisPlataforma: string;
  bingAnalysisTermos: string;

  bingShareBarImage: string | null;
  bingShareAnalysis: string;

  concorrentesBarImage: string | null;
  concorrentesPizzaImage: string | null;
  concorrentesAnalysis: string;
  concorrentesAnalysisPizza: string;

  whitelistBarImage: string | null;
  whitelistPizzaImage: string | null;
  whitelistAnalysis: string;
  whitelistAnalysisPizza: string;

  trademarkAgressores: string;
  trademarkOcorrencias: string;
  trademarkShareImage: string | null;
  trademarkAnalysis: string;
  trademarkEvidences: TrademarkEvidence[];

  trademarkAprovAgressores: string;
  trademarkAprovOcorrencias: string;
  trademarkAprovImage: string | null;
  trademarkAprovAnalysis: string;

  heatmapImage: string | null;
  heatmapAnalysis: string;
  heatmapRows: HeatmapRow[];

  evolucaoMeses: [string, string, string];
  evolucaoRows: EvolucaoRow[];
  evolucaoAnalysis: string;

  tratativas: TratativaRow[];
  termosAtingidosRows: { agressor: string; termos: string }[];

  prioridadeAgressor: string;
  prioridadeTexto: string;
  prioridadeMediacaoSteps: MediacaoStep[];

  negativacoes: NegativacaoRow[];

  resolvedTitle: string;
  resolved: ResolvidoEntry[];

  cpc: CampanhaSlideData;
  ctr: CampanhaSlideData;
  parcelaImpressao: CampanhaSlideData;
  impressao1aPosicao: CampanhaSlideData;
  impressaoParteSuperior: CampanhaSlideData;

  saving: {
    keywordIs: string;
    keywordContains: string;
    inicioAtuacao: string;
    savingValue: string;
    roiValue: string;
    tableImageIs: string | null;
    tableImageContains: string | null;
    analysis: string;
  };

  proximosPassos: ProximoPasso[];
}

// ─── Design tokens 100% extraídos do modelo .pptx ───────────────────────────

const W = 10.0;
const H = 5.625;

const C = {
  grad1:  "299FB1",  // master BG gradiente início
  grad2:  "031C2D",  // master BG gradiente fim
  teal:   "0296A6",  // accent2 — títulos internos
  cyan:   "0ACFDE",  // accent3
  cyan2:  "4BBECD",  // accent5
  coral:  "FF6B65",  // accent4
  white:  "FFFFFF",
  black:  "000000",
  gray:   "595959",  // dk2 — texto secundário
  border: "E0E0E0",
};

// Fontes exatas do modelo
const FH  = "Archivo SemiBold";  // títulos internos 18pt
const FB  = "Inter";              // corpo 9–11.25pt
const FBL = "Inter Light";        // subtítulos, rodapé

// Margens exatas extraídas do XML
const ML = 0.591;   // margin-left
const TY = 0.605;   // y do ícone/título

// ─── Defaults exportáveis ────────────────────────────────────────────────────

export const PROXIMOS_PASSOS_DEFAULT: ProximoPasso[] = [
  { text: "Concessão do acesso de leitura à conta do Google Ads;", enabled: false },
  { text: "Start em Consultoria de Marketing de Blindagem;", enabled: false },
  { text: "Enviaremos o NPS no final da reunião, sua avaliação é importante para que possamos melhorar nossos serviços;", enabled: true },
  { text: "Verificar possíveis atualizações de whitelist/safelist;", enabled: false },
  { text: "Definirmos os principais concorrentes para monitoramento (somente brandbidding);", enabled: false },
];

export const HEATMAP_ICON_LABEL: Record<HeatmapIcon, string> = {
  sucesso:  "✅ Sucesso",
  whitelist:"🚫 Whitelist",
  tratativa:"🔔 Em tratativa",
  parceiro: "🤝 Parceiro",
  nenhum:   "—",
};

const HEATMAP_EMOJI: Record<HeatmapIcon, string> = {
  sucesso:"✅", whitelist:"🚫", tratativa:"🔔", parceiro:"🤝", nenhum:"",
};

// ─── Helpers ──────────────────────────────────────────────────────────────────

async function loadAsset(path: string): Promise<string | null> {
  try {
    const res = await fetch(path);
    if (!res.ok) return null;
    const blob = await res.blob();
    return new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onload  = () => resolve(reader.result as string);
      reader.onerror = reject;
      reader.readAsDataURL(blob);
    });
  } catch { return null; }
}

/**
 * Fundo dos slides de CONTEÚDO:
 * Painel esquerdo escuro (~75% largura) com a imagem do painel da marca
 * + painel direito branco (~25% largura)
 * Replica o layout que no modelo vem do slide master + layout herdado.
 */
function applyContentBg(slide: pptxgen.Slide, panelLeft: string | null) {
  // Fundo escuro do painel esquerdo
  slide.addShape("rect", {
    x: 0, y: 0, w: 7.528, h: H,
    fill: { color: C.grad2 }, line: { type: "none" },
  });
  // Overlay teal claro (simula o gradiente diagonal do master)
  slide.addShape("rect", {
    x: 0, y: 0, w: 7.528, h: H,
    fill: { color: C.grad1, transparency: 65 }, line: { type: "none" },
  });
  // Imagem do painel da marca (formas curvas, semi-transparente)
  if (panelLeft) {
    slide.addImage({
      data: panelLeft, x: 0, y: 0, w: 7.528, h: H,
      sizing: { type: "cover", w: 7.528, h: H },
    });
  }
  // Painel direito branco
  slide.addShape("rect", {
    x: 7.528, y: 0, w: W - 7.528, h: H,
    fill: { color: C.white }, line: { type: "none" },
  });
}

/**
 * Header dos slides de conteúdo:
 * Ícone (x=0.394, y=0.605) + Título Archivo SemiBold 18pt teal (x=0.591, y=0.605)
 * + Período opcional à direita (x=7.361)
 */
function addSlideHeader(
  slide: pptxgen.Slide, title: string, icon: string | null, periodo?: string
) {
  if (icon) slide.addImage({ data: icon, x: 0.394, y: TY, w: 0.197, h: 0.310 });
  slide.addText(title, {
    x: ML, y: TY, w: 4.232, h: 0.310,
    fontFace: FH, fontSize: 18, bold: false, color: C.teal, valign: "middle",
  });
  if (periodo) {
    slide.addText(periodo, {
      x: 7.361, y: 0.591, w: 2.048, h: 0.606,
      fontFace: FB, fontSize: 11.25, color: C.gray, align: "right", valign: "middle",
    });
  }
}

/** Container branco para gráficos (retângulo + imagem contain) */
function addChartBox(
  slide: pptxgen.Slide, img: string | null,
  x: number, y: number, w: number, h: number
) {
  slide.addShape("rect", {
    x, y, w, h, fill: { color: C.white }, line: { color: C.border, width: 0.5 },
  });
  if (img) {
    const p = 0.04;
    slide.addImage({
      data: img, x: x+p, y: y+p, w: w-p*2, h: h-p*2,
      sizing: { type: "contain", w: w-p*2, h: h-p*2 },
    });
  }
}

// ─── SLIDE 1 — Capa ───────────────────────────────────────────────────────────

function addCoverSlide(
  pptx: pptxgen, data: PresentationData, logoWhite: string | null
) {
  const slide = pptx.addSlide();
  // Fundo: gradiente escuro simulado (não diagonal, pptxgenjs limitado)
  slide.background = { color: C.grad2 };
  slide.addShape("rect", { x:0, y:0, w:W, h:H,
    fill: { color: C.grad1, transparency: 55 }, line: { type: "none" } });

  // Logo branca — x=0.568, y=0.420, w=0.618, h=0.169 (posição exata do modelo)
  if (logoWhite) slide.addImage({ data: logoWhite, x: 0.568, y: 0.420, w: 0.618, h: 0.169 });

  // "Status Mensal" — Archivo SemiBold 36pt branco — x=0.591, y=2.157, w=4.409, h=0.758
  slide.addText("Status Mensal", {
    x: 0.591, y: 2.157, w: 4.409, h: 0.758,
    fontFace: "Archivo SemiBold", fontSize: 36, bold: false, color: C.white, valign: "middle",
  });

  // Mês/Ano — Inter Light 16.5pt branco — x=0.591, y=2.966, w=7.906, h=0.502
  slide.addText(data.monthYear, {
    x: 0.591, y: 2.966, w: 7.906, h: 0.502,
    fontFace: FBL, fontSize: 16.5, color: C.white,
  });

  // Nome do cliente — posição da logo cliente: x=5.986, y=2.333, w=3.028, h=1.073
  if (data.clientName) {
    slide.addText(data.clientName, {
      x: 5.986, y: 2.333, w: 3.028, h: 1.073,
      fontFace: "Archivo SemiBold", fontSize: 24, bold: false,
      color: C.white, align: "center", valign: "middle", shrinkText: true,
    });
  }
}

// ─── SLIDE 2 — Divisor ────────────────────────────────────────────────────────

function addDividerSlide(
  pptx: pptxgen, title: string,
  divisorBg: string | null, logoWhite: string | null
) {
  const slide = pptx.addSlide();
  if (divisorBg) {
    slide.addImage({ data: divisorBg, x:0, y:0, w:W, h:H, sizing:{ type:"cover", w:W, h:H } });
  } else {
    slide.background = { color: C.grad2 };
  }
  // Overlay teal — reproduz o efeito "filtro" do modelo
  slide.addShape("rect", { x:0, y:0, w:W, h:H,
    fill: { color: C.grad2, transparency: 30 }, line: { type: "none" } });

  // Logo branca — x=0.591, y=0.394, w=0.824, h=0.226
  if (logoWhite) slide.addImage({ data: logoWhite, x: 0.591, y: 0.394, w: 0.824, h: 0.226 });

  // Título 2 linhas — Archivo 48pt Regular — x=0.591, y=2.779, w=3.630, h=1.767
  const pts = title.split(" ");
  const h1  = Math.ceil(pts.length / 2);
  [pts.slice(0,h1).join(" "), pts.slice(h1).join(" ")].forEach((line, i) => {
    if (!line) return;
    slide.addText(line, {
      x: 0.591, y: 2.779 + i * 0.883, w: 3.630, h: 0.883,
      fontFace: "Archivo", fontSize: 48, bold: false, color: C.white,
    });
  });
}

// ─── SLIDE 3 — Big Numbers Total ─────────────────────────────────────────────

function addBigNumbersTotalSlide(
  pptx: pptxgen, data: PresentationData, logo: string | null, pl: string | null
) {
  const slide = pptx.addSlide();
  applyContentBg(slide, pl);
  addSlideHeader(slide, "Big Numbers", logo, "Período: Toda a parceria");

  slide.addText("Total:", { x:ML, y:1.640, w:4.232, h:0.341,
    fontFace: FB, fontSize: 11.25, color: C.black });

  const notif = parseInt(data.bigNumbersTotal.notificados) || 0;
  const resolv = parseInt(data.bigNumbersTotal.resolvidos) || 0;
  const taxa   = notif > 0 ? Math.round((resolv / notif) * 100) : 0;

  // Posições exatas do modelo (slide 3)
  const ns = [
    { v: data.bigNumbersTotal.identificados,       l: "Agressores Identificados", x: 0.590, w: 1.508, y: 2.120 },
    { v: data.bigNumbersTotal.inativos,            l: "Inativos",                 x: 2.173, w: 1.067, y: 2.120 },
    { v: data.bigNumbersTotal.ocorrencias,         l: "Ocorrências",              x: 3.315, w: 1.508, y: 2.120 },
    { v: data.bigNumbersTotal.notificados,         l: "Notificados",              x: 0.590, w: 1.508, y: 3.262 },
    { v: data.bigNumbersTotal.resolvidos,          l: "Resolvidos",               x: 2.173, w: 1.067, y: 3.262 },
    { v: data.bigNumbersTotal.notificacoesEnviadas,l: "Notificações enviadas*",   x: 3.315, w: 1.508, y: 3.262 },
  ];
  ns.forEach(n => {
    slide.addText(n.v || "—", { x: n.x, y: n.y, w: n.w, h: 0.56,
      fontFace: FBL, fontSize: 36, color: C.black, shrinkText: true });
    slide.addText(n.l, { x: n.x, y: n.y+0.56, w: n.w+0.3, h: 0.34,
      fontFace: FB, fontSize: 8.25, color: C.gray });
  });

  // Taxa — x=5.177, y=1.978, w=4.232, h=1.414
  slide.addText(`${taxa}%`, { x:5.177, y:1.978, w:4.232, h:1.414,
    fontFace: FBL, fontSize: 75, color: C.black, align: "center", shrinkText: true });
  slide.addText("de sucesso em Takedowns", { x:5.177, y:3.378, w:4.232, h:0.341,
    fontFace: FB, fontSize: 11.25, color: C.gray, align: "center" });

  if (data.economiaTotal) {
    slide.addText(`*Economia total de R$${data.economiaTotal} em notificações enviadas.`, {
      x:ML, y:4.796, w:3.522, h:0.290, fontFace: FBL, fontSize: 8.25, color: C.gray, italic: true });
  }
  if (data.bigNumbersTotalAnalysis) {
    slide.addText(data.bigNumbersTotalAnalysis, { x:ML, y:5.10, w:9.0, h:0.40,
      fontFace: FB, fontSize: 11.25, color: C.teal });
  }
}

// ─── SLIDE 4 — Big Numbers Duplo ─────────────────────────────────────────────

function addBigNumbersDuploSlide(
  pptx: pptxgen, data: PresentationData, logo: string | null, pl: string | null
) {
  const slide = pptx.addSlide();
  applyContentBg(slide, pl);
  addSlideHeader(slide, "Big Numbers", logo);

  const col = (
    items: { v:string; l:string }[], sx: number, label: string, ly: number
  ) => {
    slide.addText(label, { x:sx, y:ly, w:4.232, h:0.341,
      fontFace: FB, fontSize: 11.25, color: C.black });
    const xs = [sx, sx+1.56, sx+2.55];
    const ws = [1.40, 1.07, 1.40];
    items.forEach((n, i) => {
      const c = i%3; const r = Math.floor(i/3);
      const y = ly + 0.40 + r * 1.10;
      slide.addText(n.v||"—", { x:xs[c], y, w:ws[c], h:0.56,
        fontFace:FBL, fontSize:28, color:C.black, shrinkText:true });
      slide.addText(n.l, { x:xs[c], y:y+0.56, w:ws[c]+0.2, h:0.34,
        fontFace:FB, fontSize:8.25, color:C.gray });
    });
  };

  col([
    { v:data.bigNumbersTotal.identificados, l:"Agressores Identificados" },
    { v:data.bigNumbersTotal.inativos, l:"Inativos" },
    { v:data.bigNumbersTotal.ocorrencias, l:"Ocorrências" },
    { v:data.bigNumbersTotal.notificados, l:"Notificados" },
    { v:data.bigNumbersTotal.resolvidos, l:"Resolvidos" },
  ], 0.34, "Todo o Período:", 1.64);

  col([
    { v:data.bigNumbersMes.identificados, l:"Agressores Identificados" },
    { v:data.bigNumbersMes.inativos, l:"Inativos" },
    { v:data.bigNumbersMes.ocorrencias, l:"Ocorrências" },
    { v:data.bigNumbersMes.notificados, l:"Notificados" },
    { v:data.bigNumbersMes.resolvidos, l:"Resolvidos" },
    { v:data.bigNumbersMes.notificacoesEnviadas, l:"Notificações enviadas" },
  ], 5.25, `${data.periodoMes||"Mês atual"}:`, 1.64);

  if (data.economiaMes) {
    slide.addText(`*Economia total de R$${data.economiaMes} em notificações enviadas.`, {
      x:ML, y:4.80, w:5.5, h:0.29, fontFace:FBL, fontSize:8.25, color:C.gray, italic:true });
  }
}

// ─── SLIDE 5 — Branddi Score ──────────────────────────────────────────────────

function addBranddiScoreSlide(
  pptx: pptxgen, data: PresentationData, logo: string | null, pl: string | null
) {
  const slide = pptx.addSlide();
  applyContentBg(slide, pl);
  addSlideHeader(slide, "Branddi Score", logo);
  slide.addText(
    "O Branddi Score mede a blindagem de sua marca a partir da agressividade total dos agressores capturados.",
    { x:ML, y:1.08, w:8.819, h:0.341, fontFace:FB, fontSize:11.25, color:C.black }
  );
  // asset_5_5: x=0.718, y=1.784, w=8.506, h=2.285
  addChartBox(slide, data.branddiScoreImage, 0.718, 1.784, 8.506, 2.285);
  if (data.branddiScoreAnalysis) {
    slide.addText(data.branddiScoreAnalysis, { x:ML, y:4.35, w:8.1, h:0.58,
      fontFace:FB, fontSize:11.25, color:C.teal });
  }
}

// ─── SLIDES 6–7 — Agressores ─────────────────────────────────────────────────

function addAgressoresSlide(
  pptx: pptxgen, data: PresentationData, variant: "total"|"semanal",
  logo: string | null, pl: string | null
) {
  const slide = pptx.addSlide();
  applyContentBg(slide, pl);
  const periodo  = variant==="total" ? "Período: Toda a parceria" : "Período: Últimos 2 meses";
  const analysis = variant==="total" ? data.agressoresTotalAnalysis  : data.agressoresSemanalAnalysis;
  const sideNote = variant==="total" ? data.agressoresTotalSideNote   : data.agressoresSemanalSideNote;
  const image    = variant==="total" ? data.agressoresTotalImage      : data.agressoresSemanalImage;
  addSlideHeader(slide, "Agressores", logo, periodo);

  const txtY = 1.081;
  if (analysis) slide.addText(analysis, { x:ML, y:txtY, w:8.819, h:0.341, fontFace:FB, fontSize:11.25, color:C.black });
  if (sideNote) slide.addText(sideNote, { x:ML, y:txtY, w:8.819, h:0.341, fontFace:FB, fontSize:11.25, color:C.teal });

  const chartY = analysis||sideNote ? 1.924 : 1.640;
  addChartBox(slide, image, 0.710, chartY, 8.547, H - chartY - 0.25);
}

// ─── SLIDE 8 — Análise de Termos ─────────────────────────────────────────────

function addAnaliseTermosSlide(
  pptx: pptxgen, data: PresentationData, _variant: 1|2,
  logo: string | null, pl: string | null
) {
  const slide = pptx.addSlide();
  applyContentBg(slide, pl);
  addSlideHeader(slide, "Análise de Termos", logo, "Período: Últimos 3 meses");

  if (data.termosAnalysis) {
    slide.addText(data.termosAnalysis, { x:ML, y:1.96, w:3.70, h:2.50,
      fontFace:FB, fontSize:11.25, color:C.black });
  }
  // Todos os termos — asset_8_2: x=5.377 y=1.041 w=3.681 h=1.917
  slide.addText("Todos os termos", { x:5.377, y:0.929, w:3.681, h:0.341,
    fontFace:"Inter SemiBold", fontSize:9.25, color:C.black });
  addChartBox(slide, data.termosCompostoImage, 5.377, 1.041, 3.581, 1.817);

  // Termo puro — asset_8_6: x=5.377 y=3.462 w=3.762 h=1.727
  slide.addText("Termo puro - Página 1", { x:5.377, y:3.350, w:3.762, h:0.341,
    fontFace:"Inter SemiBold", fontSize:9.25, color:C.black });
  addChartBox(slide, data.termoPuroImage, 5.377, 3.462, 3.662, H-3.462-0.20);
}

// ─── SLIDE 10 — Vazio decorativo ─────────────────────────────────────────────

function addEmptySlide(pptx: pptxgen, logo: string|null, pl: string|null) {
  const slide = pptx.addSlide();
  applyContentBg(slide, pl);
  if (logo) slide.addImage({ data:logo, x:0.394, y:TY, w:0.197, h:0.310 });
}

// ─── SLIDES 11–12 — Share de Ocorrências ─────────────────────────────────────

function addShareSlide(
  pptx: pptxgen, data: PresentationData, variant: "keyword"|"agressor",
  logo: string|null, pl: string|null
) {
  const slide = pptx.addSlide();
  applyContentBg(slide, pl);
  addSlideHeader(slide, "Análise de Share de Ocorrências", logo, "Período: Últimos 30 dias");

  const image     = variant==="keyword" ? data.shareKeywordImage    : data.shareAgressorImage;
  const analysis  = variant==="keyword" ? data.shareKeywordAnalysis  : data.shareAgressorAnalysis;
  const analysis2 = variant==="agressor" ? data.shareAgressorAnalysis2 : "";

  if (variant==="keyword") {
    // asset_10_5: x=1.319, y=1.321, w=7.549, h=3.182
    addChartBox(slide, image, 1.319, 1.321, 7.549, 3.182);
    if (analysis) slide.addText(analysis, { x:2.20, y:4.72, w:5.24, h:0.52, fontFace:FB, fontSize:11.25, color:C.teal });
  } else {
    // asset_11_4: x=0.466, y=1.462, w=6.234, h=2.823
    addChartBox(slide, image, 0.466, 1.462, 6.234, 2.823);
    if (analysis)  slide.addText(analysis,  { x:0.86, y:4.50, w:3.52, h:0.56, fontFace:FB, fontSize:11.25, color:C.teal });
    if (analysis2) slide.addText(analysis2, { x:7.00, y:4.50, w:2.40, h:0.56, fontFace:FB, fontSize:11.25, color:C.teal });
  }
}

// ─── Slides adicionais (afiliados, bing, concorrentes, whitelist) ─────────────

function addAfiliadosSlide(pptx: pptxgen, data: PresentationData, logo: string|null, pl: string|null) {
  const slide = pptx.addSlide();
  applyContentBg(slide, pl); addSlideHeader(slide, "Afiliados", logo);
  addChartBox(slide, data.afiliadosBarImage, ML, 1.40, 8.819, 3.50);
}

function addAnaliseBingSlide(pptx: pptxgen, data: PresentationData, logo: string|null, pl: string|null) {
  const slide = pptx.addSlide();
  applyContentBg(slide, pl); addSlideHeader(slide, "Análise de Bing", logo);
  addChartBox(slide, data.bingPizzaPlataformaImage, ML, 1.20, 4.1, 2.8);
  addChartBox(slide, data.bingPizzaTermosImage, 5.0, 1.20, 4.1, 2.8);
  if (data.bingAnalysisPlataforma) slide.addText(data.bingAnalysisPlataforma, { x:ML, y:4.20, w:4.1, h:0.80, fontFace:FB, fontSize:11.25, color:C.teal });
  if (data.bingAnalysisTermos) slide.addText(data.bingAnalysisTermos, { x:5.0, y:4.20, w:4.1, h:0.80, fontFace:FB, fontSize:11.25, color:C.teal });
}

function addBingShareSlide(pptx: pptxgen, data: PresentationData, logo: string|null, pl: string|null) {
  const slide = pptx.addSlide();
  applyContentBg(slide, pl); addSlideHeader(slide, "Share de Ocorrências — Bing", logo);
  addChartBox(slide, data.bingShareBarImage, 0.466, 1.462, 8.819, 3.00);
  if (data.bingShareAnalysis) slide.addText(data.bingShareAnalysis, { x:ML, y:4.65, w:8.819, h:0.56, fontFace:FB, fontSize:11.25, color:C.teal });
}

function addShareConcorrentesSlide(pptx: pptxgen, data: PresentationData, logo: string|null, pl: string|null) {
  const slide = pptx.addSlide();
  applyContentBg(slide, pl); addSlideHeader(slide, "Share de Ocorrências — Concorrentes", logo);
  addChartBox(slide, data.concorrentesBarImage, 0.466, 1.462, 6.234, 2.823);
  if (data.concorrentesPizzaImage) addChartBox(slide, data.concorrentesPizzaImage, 6.934, 1.478, 2.755, 2.98);
  if (data.concorrentesAnalysis) slide.addText(data.concorrentesAnalysis, { x:0.86, y:4.50, w:3.52, h:0.56, fontFace:FB, fontSize:11.25, color:C.teal });
}

function addShareWhitelistSlide(pptx: pptxgen, data: PresentationData, logo: string|null, pl: string|null) {
  const slide = pptx.addSlide();
  applyContentBg(slide, pl); addSlideHeader(slide, "Share de Ocorrências — Whitelist", logo);
  addChartBox(slide, data.whitelistBarImage, 0.466, 1.462, 6.234, 2.823);
  if (data.whitelistPizzaImage) addChartBox(slide, data.whitelistPizzaImage, 6.934, 1.478, 2.755, 2.98);
  if (data.whitelistAnalysis) slide.addText(data.whitelistAnalysis, { x:0.86, y:4.50, w:3.52, h:0.56, fontFace:FB, fontSize:11.25, color:C.teal });
}

// ─── SLIDE 13 — Trademark Evidências ─────────────────────────────────────────

function addTrademarkEvidenciaSlide(pptx: pptxgen, data: PresentationData, logo: string|null, pl: string|null) {
  const slide = pptx.addSlide();
  applyContentBg(slide, pl);
  addSlideHeader(slide, "Uso Indevido de Trademark em Anúncios", logo, "Últimos 30 dias");

  [[data.trademarkAgressores,"Agressores",3.96],[data.trademarkOcorrencias,"Ocorrências",5.05]].forEach(([v,l,x]) => {
    slide.addText(String(v||"—"), { x:Number(x), y:1.53, w:1.10, h:0.36, fontFace:FBL, fontSize:30, color:C.black, align:"center", shrinkText:true });
    slide.addText(String(l), { x:Number(x), y:1.89, w:1.10, h:0.29, fontFace:FB, fontSize:8.25, color:C.gray, align:"center" });
  });

  // asset_13_4: x=0.591, y=2.911, w=8.819, h=1.594
  addChartBox(slide, data.trademarkShareImage, 0.591, 2.911, 8.819, 1.594);
  if (data.trademarkAnalysis) slide.addText(data.trademarkAnalysis, { x:ML, y:4.72, w:8.1, h:0.56, fontFace:FB, fontSize:11.25, color:C.teal });

  data.trademarkEvidences.slice(0,2).forEach((ev,i) => {
    if (ev.imageDataUrl) {
      slide.addImage({ data:ev.imageDataUrl, x:6.87, y:1.10+i*1.0, w:2.70, h:0.80, sizing:{ type:"contain",w:2.70,h:0.80 } });
    }
  });
}

// ─── SLIDE 14 — Trademark Aprovação ──────────────────────────────────────────

function addTrademarkAprovSlide(pptx: pptxgen, data: PresentationData, logo: string|null, pl: string|null) {
  const slide = pptx.addSlide();
  applyContentBg(slide, pl);
  addSlideHeader(slide, "Uso Indevido de Trademark em Anúncios", logo);
  slide.addText("Aguardando aprovação", { x:6.96, y:0.59, w:2.45, h:0.63, fontFace:FB, fontSize:11.25, color:C.gray, align:"right" });
  slide.addText("Agressores aguardando aprovação para entrarem no fluxo de denúncia.", { x:ML, y:0.95, w:6.50, h:0.34, fontFace:FB, fontSize:11.25, color:C.black });

  [[data.trademarkAprovAgressores,"Agressores",ML],[data.trademarkAprovOcorrencias,"Ocorrências",1.65]].forEach(([v,l,x]) => {
    slide.addText(String(v||"—"), { x:Number(x), y:1.60, w:1.0, h:0.36, fontFace:FBL, fontSize:30, color:C.black, align:"center", shrinkText:true });
    slide.addText(String(l), { x:Number(x), y:1.96, w:1.0, h:0.25, fontFace:FB, fontSize:8.25, color:C.gray, align:"center" });
  });

  // asset_14_12: x=0.957, y=1.535, w=8.275, h=2.784
  addChartBox(slide, data.trademarkAprovImage, 0.957, 2.50, 8.275, 2.20);
  if (data.trademarkAprovAnalysis) slide.addText(data.trademarkAprovAnalysis, { x:ML, y:4.90, w:8.1, h:0.50, fontFace:FB, fontSize:11.25, color:C.teal });
}

// ─── SLIDE 15 — Heatmap ───────────────────────────────────────────────────────

function addHeatmapSlide(pptx: pptxgen, data: PresentationData, logo: string|null, pl: string|null) {
  const slide = pptx.addSlide();
  applyContentBg(slide, pl);
  addSlideHeader(slide, "Heatmap", logo, "Período: Últimos 3 meses");

  const usados = (["sucesso","whitelist","tratativa","parceiro"] as HeatmapIcon[])
    .filter(ic => data.heatmapRows.some(r => r.icon===ic && r.domain.trim()));
  const lbls: Record<HeatmapIcon,string> = { sucesso:"Sucesso", whitelist:"Whitelist", tratativa:"Em tratativa", parceiro:"Parceiro", nenhum:"" };
  let xL = ML;
  usados.forEach(ic => {
    slide.addText(`${HEATMAP_EMOJI[ic]}  ${lbls[ic]}`, { x:xL, y:1.38, w:1.5, h:0.22, fontFace:"Inter SemiBold", fontSize:8.25, color:C.teal });
    xL += 1.6;
  });

  addChartBox(slide, data.heatmapImage, ML, 1.65, 8.819, 3.50);
  if (data.heatmapAnalysis) slide.addText(data.heatmapAnalysis, { x:ML, y:5.28, w:8.1, h:0.25, fontFace:FB, fontSize:11.25, color:C.teal });
}

// ─── SLIDE 16 — Evolução ──────────────────────────────────────────────────────

function addEvolucaoSlide(pptx: pptxgen, data: PresentationData, logo: string|null, pl: string|null) {
  const slide = pptx.addSlide();
  applyContentBg(slide, pl);
  addSlideHeader(slide, "Evolução de agressividade", logo, "Período: Últimos 3 meses");

  const hS = { fontFace:"Inter SemiBold", fontSize:11.25, color:C.white, bold:true, valign:"middle" as const, align:"center" as const, fill:{ color:C.teal }, margin:0.05 };
  const cS = { fontFace:FB, fontSize:11.25, color:C.gray, valign:"middle" as const, margin:0.05 };

  const rows: pptxgen.TableRow[] = [
    [
      { text:"Domínio", options:{ ...hS, align:"left" as const } },
      { text:data.evolucaoMeses[0]||"Mês 1", options:hS },
      { text:data.evolucaoMeses[1]||"Mês 2", options:hS },
      { text:data.evolucaoMeses[2]||"Mês 3", options:hS },
    ],
    ...data.evolucaoRows.slice(0,8).map((r): pptxgen.TableRow => [
      { text:r.domain, options:{ ...cS, color:C.black } },
      { text:r.mes1,   options:{ ...cS, align:"center" as const } },
      { text:r.mes2,   options:{ ...cS, align:"center" as const } },
      { text:r.mes3,   options:{ ...cS, align:"center" as const } },
    ]),
  ];
  slide.addTable(rows, { x:ML, y:1.38, w:8.819, colW:[4.2,1.5,1.5,1.5], border:{ type:"solid",pt:0.5,color:C.border }, autoPage:false, rowH:0.40 });
  if (data.evolucaoAnalysis) slide.addText(data.evolucaoAnalysis, { x:ML, y:4.80, w:8.1, h:0.56, fontFace:FB, fontSize:11.25, color:C.teal });
}

// ─── SLIDE 17 — Tratativas ────────────────────────────────────────────────────

function addTratativasSlide(pptx: pptxgen, data: PresentationData, logo: string|null, pl: string|null) {
  const slide = pptx.addSlide();
  applyContentBg(slide, pl);
  addSlideHeader(slide, "Tratativas em Andamento", logo);
  slide.addText("Agressores: Principais", { x:7.361, y:0.591, w:2.048, h:0.606, fontFace:FB, fontSize:11.25, color:C.gray, align:"right" });

  const hS = { fontFace:"Inter SemiBold", fontSize:9, color:C.white, bold:true, valign:"middle" as const, align:"center" as const, fill:{ color:C.teal }, margin:0.04 };
  const cS = { fontFace:FB, fontSize:8.5, color:C.gray, valign:"middle" as const, margin:0.04 };

  const rows: pptxgen.TableRow[] = [
    [
      { text:"Agressor",         options:{ ...hS, align:"left" as const } },
      { text:"Termos atingidos", options:hS },
      { text:"Top Leilão",       options:hS },
      { text:"Notif.",           options:hS },
      { text:"Última",           options:hS },
      { text:"Resp.",            options:hS },
      { text:"Observação",       options:hS },
    ],
    ...data.tratativas.slice(0,6).map((t): pptxgen.TableRow => {
      const cs = t.topLeilao==="sim" ? "✓" : t.topLeilao==="nao" ? "✗" : "—";
      const cr = t.respondeu==="sim"  ? "✓" : t.respondeu==="nao"  ? "✗" : "—";
      return [
        { text:`${t.agressividade?`${t.agressividade} - `:""}${t.agressor}`, options:{ ...cS, color:C.black } },
        { text:t.termos, options:cS },
        { text:cs, options:{ ...cS, align:"center" as const } },
        { text:t.notificacoes, options:{ ...cS, align:"center" as const } },
        { text:t.ultimaComunicacao, options:{ ...cS, align:"center" as const } },
        { text:cr, options:{ ...cS, align:"center" as const } },
        { text:t.observacao, options:cS },
      ];
    }),
  ];
  slide.addTable(rows, { x:ML, y:1.38, w:8.819, colW:[1.6,1.5,0.8,0.7,0.9,0.6,2.6], border:{ type:"solid",pt:0.5,color:C.border }, autoPage:false, rowH:0.40 });
}

// ─── SLIDE 18 — Termos Atingidos ──────────────────────────────────────────────

function addTermosAtingidosSlide(pptx: pptxgen, data: PresentationData, logo: string|null, pl: string|null) {
  const slide = pptx.addSlide();
  applyContentBg(slide, pl);
  addSlideHeader(slide, "Tratativas em Andamento", logo);
  slide.addText("Termos atingidos pelos principais agressores", { x:ML, y:1.38, w:8.819, h:0.34, fontFace:"Inter SemiBold", fontSize:11.25, color:C.black });

  const hS = { fontFace:"Inter SemiBold", fontSize:11.25, color:C.white, bold:true, fill:{ color:C.teal }, valign:"middle" as const, margin:0.05 };
  const cS = { fontFace:FB, fontSize:11.25, color:C.gray, valign:"middle" as const, margin:0.05 };

  const rows: pptxgen.TableRow[] = [
    [{ text:"Agressor", options:hS },{ text:"Termos atingidos", options:hS }],
    ...data.termosAtingidosRows.slice(0,8).map((r): pptxgen.TableRow => [
      { text:r.agressor, options:{ ...cS, color:C.black } },
      { text:r.termos, options:cS },
    ]),
  ];
  slide.addTable(rows, { x:ML, y:1.84, w:8.819, colW:[3.2,5.6], border:{ type:"solid",pt:0.5,color:C.border }, autoPage:false, rowH:0.42 });
}

// ─── SLIDE 19 — Tratativa em Prioridade ──────────────────────────────────────

function addTratativaPrioridadeSlide(pptx: pptxgen, data: PresentationData, logo: string|null, pl: string|null) {
  const slide = pptx.addSlide();
  applyContentBg(slide, pl);
  addSlideHeader(slide, "Tratativa em Prioridade", logo);
  slide.addText("Mediação", { x:0.82, y:1.60, w:3.86, h:0.46, fontFace:"Archivo SemiBold", fontSize:22, bold:false, color:C.black });
  data.prioridadeMediacaoSteps.filter(s=>s.text.trim()).slice(0,5).forEach((step,i) => {
    slide.addText(step.text, { x:ML, y:2.15+i*0.42, w:4.23, h:0.40, fontFace:FB, fontSize:9.75, color:C.black });
  });
  slide.addShape("rect", { x:5.18, y:2.27, w:4.23, h:2.56, fill:{ color:"F5F5F5" }, line:{ color:C.border, width:0.5 } });
  if (data.prioridadeAgressor) slide.addText(data.prioridadeAgressor, { x:6.06, y:1.94, w:2.46, h:0.33, fontFace:"Inter SemiBold", fontSize:15, color:C.black });
  if (data.prioridadeTexto) slide.addText(data.prioridadeTexto, { x:5.34, y:2.48, w:4.0, h:1.68, fontFace:FB, fontSize:12, color:C.black });
}

// ─── SLIDE 20 — Negativações ──────────────────────────────────────────────────

function addNegativacoesSlide(pptx: pptxgen, data: PresentationData, logo: string|null, pl: string|null) {
  const slide = pptx.addSlide();
  applyContentBg(slide, pl);
  addSlideHeader(slide, "Negativações confirmadas", logo);

  const hS = { fontFace:"Inter SemiBold", fontSize:11.25, color:C.white, bold:true, fill:{ color:C.teal }, valign:"middle" as const, align:"center" as const, margin:0.05 };
  const cS = { fontFace:FB, fontSize:11.25, color:C.gray, valign:"middle" as const, margin:0.05 };

  const rows: pptxgen.TableRow[] = [
    [{ text:"Agressor",options:{ ...hS, align:"left" as const } },{ text:"Data",options:hS },{ text:"Observação",options:hS }],
    ...data.negativacoes.slice(0,7).map((n): pptxgen.TableRow => [
      { text:n.agressor, options:{ ...cS, color:C.black } },
      { text:n.data, options:{ ...cS, align:"center" as const } },
      { text:n.observacao, options:cS },
    ]),
  ];
  slide.addTable(rows, { x:ML, y:1.38, w:8.819, colW:[3.0,1.8,4.0], border:{ type:"solid",pt:0.5,color:C.border }, autoPage:false, rowH:0.42 });
}

// ─── SLIDE 21 — Resolvidos (fundo escuro) ────────────────────────────────────

function addResolvidosSlide(pptx: pptxgen, data: PresentationData, logoWhite: string|null, divisorBg: string|null) {
  const slide = pptx.addSlide();
  if (divisorBg) {
    slide.addImage({ data:divisorBg, x:0, y:0, w:W, h:H, sizing:{ type:"cover",w:W,h:H } });
  } else {
    slide.background = { color:C.grad2 };
  }
  slide.addShape("rect", { x:0, y:0, w:W, h:H, fill:{ color:C.grad2, transparency:30 }, line:{ type:"none" } });

  if (logoWhite) slide.addImage({ data:logoWhite, x:0.591, y:0.394, w:0.824, h:0.226 });

  slide.addText(data.resolvedTitle||"Agressores resolvidos", { x:ML, y:0.59, w:4.23, h:1.02, fontFace:"Archivo SemiBold", fontSize:24, bold:false, color:C.white });
  slide.addText("A Branddi atuou 24/7 em todas as plataformas para Detectar, Classificar e Remover.", { x:ML, y:1.66, w:4.06, h:0.59, fontFace:FB, fontSize:12, color:C.white });
  slide.addText("Principais resolvidos:", { x:5.18, y:0.93, w:4.23, h:0.32, fontFace:"Inter SemiBold", fontSize:11.25, color:C.white });

  data.resolved.slice(0,18).forEach((r,i) => {
    const cx = 5.18 + (i%6)*0.78;
    const cy = 1.30 + Math.floor(i/6)*0.55;
    slide.addShape("rect", { x:cx, y:cy, w:0.70, h:0.42, fill:{ color:C.white }, line:{ type:"none" } });
    slide.addText(r.domain, { x:cx, y:cy, w:0.70, h:0.42, fontFace:FB, fontSize:7, color:C.grad2, align:"center", valign:"middle", bold:true, shrinkText:true });
  });
}

// ─── SLIDES 23–27 — Campanha (2 imagens empilhadas) ──────────────────────────

function addCampanhaSlide(
  pptx: pptxgen, title: string, sd: CampanhaSlideData,
  logo: string|null, pl: string|null
) {
  const slide = pptx.addSlide();
  applyContentBg(slide, pl);
  addSlideHeader(slide, title, logo);
  if (sd.inicioAtuacao) {
    slide.addText(`Início da Atuação: ${sd.inicioAtuacao}`, { x:7.361, y:0.591, w:2.048, h:0.606, fontFace:FB, fontSize:11.25, color:C.gray, align:"right" });
  }

  // "Palavra-Chave é:" + imagem É empilhada em cima
  slide.addText(`Palavra-Chave é: "${sd.keywordIs||"—"}"`, { x:ML, y:1.38, w:8.819, h:0.34, fontFace:FB, fontSize:11.25, color:C.black });
  // x=0.591, y=1.771, w=8.819, h=1.226 — posição exata do modelo (asset_21_1)
  addChartBox(slide, sd.imageDataUrlIs, 0.591, 1.771, 8.819, 1.226);

  // "Palavra-Chave contém:" + imagem Contém empilhada embaixo
  slide.addText(`Palavra-Chave contém: "${sd.keywordContains||"—"}"`, { x:ML, y:3.18, w:8.819, h:0.34, fontFace:FB, fontSize:11.25, color:C.black });
  // x=0.591, y=3.888, w=8.819, h=1.226 — posição exata do modelo (asset_21_2)
  addChartBox(slide, sd.imageDataUrlContains, 0.591, 3.888, 8.819, 1.226);

  if (sd.analysis) {
    slide.addText(sd.analysis, { x:ML, y:5.16, w:8.819, h:0.35, fontFace:FB, fontSize:9.75, color:C.teal, italic:true });
  }
}

// ─── SLIDE 28 — Saving ───────────────────────────────────────────────────────

function addSavingSlide(pptx: pptxgen, data: PresentationData, logo: string|null, pl: string|null) {
  const slide = pptx.addSlide();
  applyContentBg(slide, pl);
  addSlideHeader(slide, "Análise de Saving", logo);
  if (data.saving.inicioAtuacao) {
    slide.addText(`Início da Atuação: ${data.saving.inicioAtuacao}`, { x:7.361, y:0.591, w:2.048, h:0.606, fontFace:FB, fontSize:11.25, color:C.gray, align:"right" });
  }

  // Boxes ROI e Saving
  [{ lbl:"Saving", val:`R$ ${data.saving.savingValue||"—"}`, x:6.68 },
   { lbl:"ROI", val:data.saving.roiValue||"—", x:8.09 }].forEach(b => {
    slide.addShape("rect", { x:b.x, y:1.30, w:1.32, h:0.82, fill:{ color:"F5F5F5" }, line:{ color:C.border, width:0.5 } });
    slide.addText(b.lbl, { x:b.x, y:1.34, w:1.32, h:0.25, fontFace:"Inter SemiBold", fontSize:9, color:C.gray, align:"center" });
    slide.addText(b.val, { x:b.x, y:1.59, w:1.32, h:0.45, fontFace:FBL, fontSize:20, color:C.teal, align:"center", shrinkText:true });
  });

  slide.addText(`Palavra-Chave é: "${data.saving.keywordIs||"—"}"`, { x:ML, y:1.38, w:5.0, h:0.34, fontFace:FB, fontSize:11.25, color:C.black });
  addChartBox(slide, data.saving.tableImageIs, 0.591, 1.771, 5.80, 1.226);

  slide.addText(`Palavra-Chave contém: "${data.saving.keywordContains||"—"}"`, { x:ML, y:3.18, w:5.0, h:0.34, fontFace:FB, fontSize:11.25, color:C.black });
  addChartBox(slide, data.saving.tableImageContains, 0.591, 3.888, 5.80, 1.226);

  if (data.saving.analysis) {
    slide.addText(data.saving.analysis, { x:ML, y:5.16, w:8.819, h:0.35, fontFace:FB, fontSize:9.75, color:C.teal, italic:true });
  }
}

// ─── SLIDE 29 — Próximos Passos ───────────────────────────────────────────────

function addProximosPassosSlide(pptx: pptxgen, data: PresentationData, logo: string|null, pl: string|null) {
  const slide = pptx.addSlide();
  applyContentBg(slide, pl);
  addSlideHeader(slide, "Próximos Passos", logo);
  data.proximosPassos.filter(p=>p.enabled).forEach((step,i) => {
    slide.addText(step.text, { x:ML, y:1.49+i*0.50, w:7.71, h:0.45, fontFace:FB, fontSize:12, color:C.black });
  });
}

// ─── SLIDE 30 — Encerramento ──────────────────────────────────────────────────

function addEncerramentoSlide(pptx: pptxgen, divisorBg: string|null, logoWhite: string|null) {
  const slide = pptx.addSlide();
  if (divisorBg) {
    slide.addImage({ data:divisorBg, x:0, y:0, w:W, h:H, sizing:{ type:"cover",w:W,h:H } });
  } else {
    slide.background = { color:C.grad2 };
  }
  slide.addShape("rect", { x:0, y:0, w:W, h:H, fill:{ color:C.grad2, transparency:30 }, line:{ type:"none" } });

  // Logo maior — asset_28_0: x=0.591, y=0.394, w=1.185, h=0.394
  if (logoWhite) slide.addImage({ data:logoWhite, x:0.591, y:0.394, w:1.185, h:0.394 });

  slide.addText("Você investe todos os dias para crescer.", { x:ML, y:1.72, w:5.46, h:1.29, fontFace:"Archivo", fontSize:32, bold:true, color:C.white });
  slide.addText("E a Branddi garante que esse esforço não seja desperdiçado.", { x:ML, y:3.02, w:7.91, h:0.50, fontFace:FBL, fontSize:18, color:C.white });
  slide.addText("Ficou com alguma dúvida? Entre em contato!", { x:ML, y:4.06, w:4.23, h:0.39, fontFace:FB, fontSize:14, bold:true, color:C.white });
  slide.addText("atendimento@branddi.com\n+55 11 92145-8912\nbranddi.com", { x:ML, y:4.46, w:4.23, h:0.80, fontFace:FB, fontSize:12, color:C.white });
}

// ─── SlidesAtivos type ────────────────────────────────────────────────────────

export type SlidesAtivos = {
  bigNumbersTotal: boolean; bigNumbersMes: boolean;
  branddiScore: boolean; agressoresTotal: boolean; agressoresSemanal: boolean;
  termos1: boolean; slideVazio: boolean;
  shareKeyword: boolean; shareAgressor: boolean;
  afiliados: boolean; analiseBing: boolean; bingShare: boolean;
  shareConcorrentes: boolean; shareWhitelist: boolean;
  trademarkEvidencia: boolean; trademarkAprov: boolean;
  heatmap: boolean; evolucao: boolean;
  tratativas: boolean; termosAtingidos: boolean; prioridade: boolean; negativacoes: boolean;
  resolvidos: boolean; campanha: boolean; saving: boolean; proximosPassos: boolean;
};

// ─── Função principal ─────────────────────────────────────────────────────────

export async function generatePresentationPpt(data: PresentationData, ativos?: Partial<SlidesAtivos>): Promise<void> {
  const a = ativos || {};
  const on = (key: keyof SlidesAtivos): boolean => {
    const val = a[key];
    if (val === undefined) return true;
    return val === true;
  };

  const pptx = new pptxgen();
  pptx.defineLayout({ name: "BRANDDI_10x5625", width: W, height: H });
  pptx.layout = "BRANDDI_10x5625";
  pptx.title = `Status Mensal - ${data.clientName}`;
  pptx.company = "Branddi";

  // Assets do modelo
  const [logoWhite, logoIcon, panelLeft, divisorBg] = await Promise.all([
    loadAsset("/branding/asset_2_2_0.82x0.23.png"),    // logo branca (capa/divisores/encerramento)
    loadAsset("/branding/asset_3_11_0.20x0.31.png"),   // ícone pequeno (slides de conteúdo)
    loadAsset("/branding/panel-left.png"),               // painel esquerdo teal
    loadAsset("/branding/divisor_pic_216.jpg"),          // foto escudo cyber (divisores)
  ]);

  // 1 — Capa
  addCoverSlide(pptx, data, logoWhite);
  // 2 — Divisor Brand Bidding
  addDividerSlide(pptx, "Brand Bidding", divisorBg, logoWhite);
  // 3–29
  if (on("bigNumbersTotal"))   addBigNumbersTotalSlide(pptx, data, logoIcon, panelLeft);
  if (on("bigNumbersMes"))     addBigNumbersDuploSlide(pptx, data, logoIcon, panelLeft);
  if (on("branddiScore"))      addBranddiScoreSlide(pptx, data, logoIcon, panelLeft);
  if (on("agressoresTotal"))   addAgressoresSlide(pptx, data, "total",   logoIcon, panelLeft);
  if (on("agressoresSemanal")) addAgressoresSlide(pptx, data, "semanal", logoIcon, panelLeft);
  if (on("termos1"))           addAnaliseTermosSlide(pptx, data, 1, logoIcon, panelLeft);
  if (on("slideVazio"))        addEmptySlide(pptx, logoIcon, panelLeft);
  if (on("shareKeyword"))      addShareSlide(pptx, data, "keyword",  logoIcon, panelLeft);
  if (on("shareAgressor"))     addShareSlide(pptx, data, "agressor", logoIcon, panelLeft);
  if (on("afiliados"))         addAfiliadosSlide(pptx, data, logoIcon, panelLeft);
  if (on("analiseBing"))       addAnaliseBingSlide(pptx, data, logoIcon, panelLeft);
  if (on("bingShare"))         addBingShareSlide(pptx, data, logoIcon, panelLeft);
  if (on("shareConcorrentes")) addShareConcorrentesSlide(pptx, data, logoIcon, panelLeft);
  if (on("shareWhitelist"))    addShareWhitelistSlide(pptx, data, logoIcon, panelLeft);
  if (on("trademarkEvidencia"))addTrademarkEvidenciaSlide(pptx, data, logoIcon, panelLeft);
  if (on("trademarkAprov"))    addTrademarkAprovSlide(pptx, data, logoIcon, panelLeft);
  if (on("heatmap"))           addHeatmapSlide(pptx, data, logoIcon, panelLeft);
  if (on("evolucao"))          addEvolucaoSlide(pptx, data, logoIcon, panelLeft);
  if (on("tratativas"))        addTratativasSlide(pptx, data, logoIcon, panelLeft);
  if (on("termosAtingidos"))   addTermosAtingidosSlide(pptx, data, logoIcon, panelLeft);
  if (on("prioridade"))        addTratativaPrioridadeSlide(pptx, data, logoIcon, panelLeft);
  if (on("negativacoes"))      addNegativacoesSlide(pptx, data, logoIcon, panelLeft);
  if (on("resolvidos"))        addResolvidosSlide(pptx, data, logoWhite, divisorBg);
  if (on("campanha")||on("saving")) addDividerSlide(pptx, "Resultados de campanha", divisorBg, logoWhite);
  if (on("campanha")) {
    addCampanhaSlide(pptx, "CPC mensal",                                       data.cpc,                  logoIcon, panelLeft);
    addCampanhaSlide(pptx, "CTR mensal",                                       data.ctr,                  logoIcon, panelLeft);
    addCampanhaSlide(pptx, "Parcela de impressão mensal",                      data.parcelaImpressao,     logoIcon, panelLeft);
    addCampanhaSlide(pptx, "Porcentagem de impressão: 1ª posição (Mensal)",    data.impressao1aPosicao,   logoIcon, panelLeft);
    addCampanhaSlide(pptx, "Porcentagem de impressão: Parte Superior (Mensal)",data.impressaoParteSuperior,logoIcon, panelLeft);
  }
  if (on("saving"))            addSavingSlide(pptx, data, logoIcon, panelLeft);
  if (on("proximosPassos"))    addProximosPassosSlide(pptx, data, logoIcon, panelLeft);
  // 30 — Encerramento
  addEncerramentoSlide(pptx, divisorBg, logoWhite);

  const safeName = (data.clientName||"cliente").toLowerCase().replace(/\s+/g,"-");
  await pptx.writeFile({ fileName: `apresentacao-bb-${safeName}-${Date.now()}.pptx` });
}
