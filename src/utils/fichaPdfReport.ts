import { jsPDF } from 'jspdf';
import autoTable, { type RowInput } from 'jspdf-autotable';
import type {
  AprendizResumen,
  CompetenciaResumen,
  GrupoResumen,
} from '../types/juicios';

interface EstadoSummaryRow {
  estado: string;
  count: number;
  disponibles: number;
  conNoAprobados: number;
  pct: number;
}

export interface GenerateFichaPdfParams {
  grupo: GrupoResumen;
  aprendices: AprendizResumen[];
  competencias: CompetenciaResumen[];
}

type DocWithAutoTable = jsPDF & {
  lastAutoTable?: {
    finalY?: number;
  };
};

// Institutional Palette (Blanco predominante + SENA institutional colors)
const HEX_GREEN = '#39A900';
const HEX_YELLOW = '#FDC300';
const HEX_CYAN = '#50E5F9';
const HEX_GRAY_BG = '#F6F6F6';
const HEX_NAVY = '#00304D';
const HEX_WHITE = '#FFFFFF';

const RGB_GREEN: [number, number, number] = [57, 169, 0];
const RGB_YELLOW: [number, number, number] = [253, 195, 0];
const RGB_CYAN: [number, number, number] = [80, 229, 249];
const RGB_GRAY_BG: [number, number, number] = [246, 246, 246];
const RGB_NAVY: [number, number, number] = [0, 48, 77];
const RGB_WHITE: [number, number, number] = [255, 255, 255];

function cleanInstructorName(raw: string): string {
  const trimmed = raw.trim();
  if (!trimmed || trimmed === '-' || trimmed === '--' || trimmed.toUpperCase() === 'N/A') {
    return '';
  }
  return trimmed;
}

function resolveFichaNumber(grupo: GrupoResumen, aprendices: AprendizResumen[]): string {
  if (grupo.ficha && grupo.ficha.trim()) return grupo.ficha.trim();
  const fromAprendiz = aprendices.find((a) => a.ficha && a.ficha.trim())?.ficha?.trim();
  if (fromAprendiz) return fromAprendiz;
  const match = grupo.grupo.match(/\b(\d{5,9})\b/);
  return match ? match[1] : grupo.grupo;
}

function getLastTableY(doc: jsPDF, fallbackY: number): number {
  const d = doc as DocWithAutoTable;
  return d.lastAutoTable?.finalY ?? fallbackY;
}

function truncateText(text: string, maxLen: number): string {
  const clean = text.replace(/\s+/g, ' ').trim();
  if (clean.length <= maxLen) return clean;
  return `${clean.slice(0, maxLen - 1)}…`;
}

function getEstadoColor(estado: string): string {
  const u = estado.toUpperCase();
  if (u.includes('FORMACION')) return HEX_GREEN;
  if (u.includes('CONDICIONADO')) return HEX_YELLOW;
  if (u.includes('TRASLADADO') || u.includes('APLAZADO') || u.includes('CERTIFICADO')) {
    return HEX_CYAN;
  }
  return HEX_NAVY;
}

function renderEstadoBarChartDataUrl(
  estadoRows: EstadoSummaryRow[],
  totalAprendices: number
): string {
  const width = 1120;
  const height = 640;
  const canvas = document.createElement('canvas');
  canvas.width = width;
  canvas.height = height;
  const ctx = canvas.getContext('2d');
  if (!ctx) return '';

  // Predominant white background
  ctx.fillStyle = HEX_WHITE;
  ctx.fillRect(0, 0, width, height);

  ctx.fillStyle = HEX_NAVY;
  ctx.font = 'bold 26px Helvetica, Arial, sans-serif';
  ctx.fillText('Distribución de Aprendices por Estado', 34, 48);

  ctx.fillStyle = '#4A6577';
  ctx.font = '19px Helvetica, Arial, sans-serif';
  ctx.fillText(`Total ficha: ${totalAprendices} aprendiz(ces)`, 34, 78);

  const visibleRows = estadoRows.slice(0, 7);
  if (visibleRows.length === 0) {
    ctx.fillStyle = '#6B8291';
    ctx.font = '22px Helvetica, Arial, sans-serif';
    ctx.fillText('Sin aprendices registrados', 34, 180);
    return canvas.toDataURL('image/png');
  }

  const labelColWidth = 310;
  const rightPadding = 165;
  const chartLeft = labelColWidth;
  const chartRight = width - rightPadding;
  const chartWidth = chartRight - chartLeft;
  const topY = 116;
  const bottomY = height - 48;
  const maxCount = Math.max(...visibleRows.map((r) => r.count), 1);

  // Subtle gridlines
  const steps = 4;
  ctx.strokeStyle = '#E5E7EB';
  ctx.lineWidth = 2;
  ctx.font = '18px Helvetica, Arial, sans-serif';
  ctx.fillStyle = '#6B8291';
  for (let i = 0; i <= steps; i++) {
    const gx = chartLeft + (chartWidth * i) / steps;
    ctx.beginPath();
    ctx.setLineDash(i === 0 ? [] : [6, 6]);
    ctx.moveTo(gx, topY);
    ctx.lineTo(gx, bottomY);
    ctx.stroke();
    const tickVal = Math.round((maxCount * i) / steps);
    const label = String(tickVal);
    const tw = ctx.measureText(label).width;
    ctx.fillText(label, gx - tw / 2, bottomY + 26);
  }
  ctx.setLineDash([]);

  const availableH = bottomY - topY;
  const rowStep = availableH / visibleRows.length;
  const barH = Math.min(44, Math.max(22, rowStep * 0.54));

  visibleRows.forEach((row, idx) => {
    const cy = topY + idx * rowStep + rowStep / 2;
    const barY = cy - barH / 2;
    const barW = Math.max(8, (row.count / maxCount) * chartWidth);

    // Label on left
    ctx.fillStyle = HEX_NAVY;
    ctx.font = 'bold 20px Helvetica, Arial, sans-serif';
    const label = truncateText(row.estado, 22);
    const lw = ctx.measureText(label).width;
    ctx.fillText(label, Math.max(28, chartLeft - 18 - lw), cy + 7);

    // Track (#F6F6F6)
    ctx.fillStyle = HEX_GRAY_BG;
    ctx.beginPath();
    ctx.roundRect(chartLeft, barY, chartWidth, barH, 8);
    ctx.fill();

    // Institutional colored bar
    ctx.fillStyle = getEstadoColor(row.estado);
    ctx.beginPath();
    ctx.roundRect(chartLeft, barY, barW, barH, 8);
    ctx.fill();

    // Value + pct on right
    const valueText = `${row.count} (${row.pct.toFixed(1)}%)`;
    ctx.fillStyle = HEX_NAVY;
    ctx.font = 'bold 20px Helvetica, Arial, sans-serif';
    ctx.fillText(valueText, chartRight + 16, cy + 7);
  });

  return canvas.toDataURL('image/png');
}

function renderJuiciosDonutChartDataUrl(
  aprobados: number,
  porEvaluar: number,
  noAprobados: number
): string {
  const width = 1120;
  const height = 640;
  const canvas = document.createElement('canvas');
  canvas.width = width;
  canvas.height = height;
  const ctx = canvas.getContext('2d');
  if (!ctx) return '';

  ctx.fillStyle = HEX_WHITE;
  ctx.fillRect(0, 0, width, height);

  ctx.fillStyle = HEX_NAVY;
  ctx.font = 'bold 26px Helvetica, Arial, sans-serif';
  ctx.fillText('Consolidado Global de Juicios Evaluativos', 34, 48);

  const total = aprobados + porEvaluar + noAprobados;
  const pctA = total > 0 ? (aprobados / total) * 100 : 0;

  ctx.fillStyle = '#4A6577';
  ctx.font = '19px Helvetica, Arial, sans-serif';
  ctx.fillText(`Total de juicios analizados: ${total.toLocaleString('es-CO')}`, 34, 78);

  const cx = 290;
  const cy = 365;
  const outerR = 195;
  const innerR = 118;

  const segments = [
    { label: 'Aprobados', value: aprobados, color: HEX_GREEN },
    { label: 'Por Evaluar', value: porEvaluar, color: HEX_YELLOW },
    { label: 'No Aprobados', value: noAprobados, color: HEX_NAVY },
  ];

  if (total === 0) {
    ctx.fillStyle = HEX_GRAY_BG;
    ctx.beginPath();
    ctx.arc(cx, cy, outerR, 0, Math.PI * 2);
    ctx.arc(cx, cy, innerR, 0, Math.PI * 2, true);
    ctx.fill();
  } else {
    let startAngle = -Math.PI / 2;
    const nonZeroCount = segments.filter((s) => s.value > 0).length;
    const gap = nonZeroCount > 1 ? 0.025 : 0;

    for (const seg of segments) {
      if (seg.value <= 0) continue;
      const slice = (seg.value / total) * Math.PI * 2;
      const a0 = startAngle + gap / 2;
      const a1 = startAngle + slice - gap / 2;

      ctx.fillStyle = seg.color;
      ctx.beginPath();
      ctx.arc(cx, cy, outerR, a0, Math.max(a0 + 0.01, a1), false);
      ctx.arc(cx, cy, innerR, Math.max(a0 + 0.01, a1), a0, true);
      ctx.closePath();
      ctx.fill();

      startAngle += slice;
    }
  }

  // Center readout
  ctx.fillStyle = HEX_NAVY;
  ctx.font = 'bold 54px Helvetica, Arial, sans-serif';
  const pctStr = `${Math.round(pctA)}%`;
  const pctW = ctx.measureText(pctStr).width;
  ctx.fillText(pctStr, cx - pctW / 2, cy + 8);

  ctx.fillStyle = HEX_GREEN;
  ctx.font = 'bold 20px Helvetica, Arial, sans-serif';
  const subStr = 'APROBADO';
  const subW = ctx.measureText(subStr).width;
  ctx.fillText(subStr, cx - subW / 2, cy + 40);

  // Legend cards on right (white + #F6F6F6 institutional surface)
  const legX = 560;
  const legW = 520;
  let legY = 185;
  const legH = 104;
  const legGap = 24;

  for (const seg of segments) {
    const pct = total > 0 ? (seg.value / total) * 100 : 0;

    ctx.fillStyle = HEX_GRAY_BG;
    ctx.strokeStyle = '#E2E8F0';
    ctx.lineWidth = 2;
    ctx.beginPath();
    ctx.roundRect(legX, legY, legW, legH, 12);
    ctx.fill();
    ctx.stroke();

    // Accent bar
    ctx.fillStyle = seg.color;
    ctx.beginPath();
    ctx.roundRect(legX + 18, legY + 24, 14, legH - 48, 6);
    ctx.fill();

    ctx.fillStyle = HEX_NAVY;
    ctx.font = 'bold 22px Helvetica, Arial, sans-serif';
    ctx.fillText(seg.label, legX + 48, legY + 44);

    ctx.fillStyle = '#4A6577';
    ctx.font = '19px Helvetica, Arial, sans-serif';
    ctx.fillText(`${pct.toFixed(1)}% del total`, legX + 48, legY + 76);

    const valStr = seg.value.toLocaleString('es-CO');
    ctx.fillStyle = HEX_NAVY;
    ctx.font = 'bold 34px Helvetica, Arial, sans-serif';
    const vw = ctx.measureText(valStr).width;
    ctx.fillText(valStr, legX + legW - 24 - vw, legY + 62);

    legY += legH + legGap;
  }

  return canvas.toDataURL('image/png');
}

function renderCompetenciasStackedChartDataUrl(
  competencias: Array<{
    competencia: string;
    esEtapaPractica: boolean;
    aprobados: number;
    porEvaluar: number;
    noAprobados: number;
    totalJuicios: number;
  }>
): { dataUrl: string; aspectHeightMm: number } {
  const ordered = [...competencias]
    .sort((a, b) => {
      if (a.esEtapaPractica !== b.esEtapaPractica) return a.esEtapaPractica ? 1 : -1;
      const pendingA = a.noAprobados * 10 + a.porEvaluar;
      const pendingB = b.noAprobados * 10 + b.porEvaluar;
      if (pendingB !== pendingA) return pendingB - pendingA;
      return b.totalJuicios - a.totalJuicios;
    })
    .slice(0, 8);

  const width = 1800;
  const rowHeight = 56;
  const headerHeight = 96;
  const footerPad = 24;
  const height = headerHeight + Math.max(ordered.length, 1) * rowHeight + footerPad;

  const canvas = document.createElement('canvas');
  canvas.width = width;
  canvas.height = height;
  const ctx = canvas.getContext('2d');
  if (!ctx) return { dataUrl: '', aspectHeightMm: 40 };

  ctx.fillStyle = HEX_WHITE;
  ctx.fillRect(0, 0, width, height);

  ctx.fillStyle = HEX_NAVY;
  ctx.font = 'bold 26px Helvetica, Arial, sans-serif';
  ctx.fillText('Avance de Juicios por Competencia (Resumen)', 32, 42);

  // Legend on top right
  const legendItems = [
    { label: 'Aprobado', color: HEX_GREEN },
    { label: 'Por Evaluar', color: HEX_YELLOW },
    { label: 'No Aprobado', color: HEX_NAVY },
  ];
  let lx = width - 480;
  for (const li of legendItems) {
    ctx.fillStyle = li.color;
    ctx.beginPath();
    ctx.roundRect(lx, 24, 18, 18, 4);
    ctx.fill();
    ctx.fillStyle = HEX_NAVY;
    ctx.font = 'bold 19px Helvetica, Arial, sans-serif';
    ctx.fillText(li.label, lx + 26, 40);
    lx += 155;
  }

  ctx.strokeStyle = '#E5E7EB';
  ctx.lineWidth = 2;
  ctx.beginPath();
  ctx.moveTo(32, 66);
  ctx.lineTo(width - 32, 66);
  ctx.stroke();

  const labelMaxX = 760;
  const barLeft = labelMaxX + 20;
  const barRight = width - 170;
  const barW = barRight - barLeft;

  ordered.forEach((comp, idx) => {
    const cy = headerHeight + idx * rowHeight + rowHeight / 2;
    const barH = 26;
    const barY = cy - barH / 2;

    const compLabel = truncateText(comp.competencia, 56);
    ctx.fillStyle = comp.esEtapaPractica ? HEX_GREEN : HEX_NAVY;
    ctx.font = comp.esEtapaPractica
      ? 'bold 19px Helvetica, Arial, sans-serif'
      : '19px Helvetica, Arial, sans-serif';
    ctx.fillText(compLabel, 32, cy + 6);

    const total = Math.max(comp.totalJuicios, 1);
    const wA = (comp.aprobados / total) * barW;
    const wP = (comp.porEvaluar / total) * barW;
    const wN = (comp.noAprobados / total) * barW;

    ctx.fillStyle = HEX_GRAY_BG;
    ctx.beginPath();
    ctx.roundRect(barLeft, barY, barW, barH, 6);
    ctx.fill();

    ctx.save();
    ctx.beginPath();
    ctx.roundRect(barLeft, barY, barW, barH, 6);
    ctx.clip();

    let curX = barLeft;
    if (wA > 0) {
      ctx.fillStyle = HEX_GREEN;
      ctx.fillRect(curX, barY, wA, barH);
      curX += wA;
    }
    if (wP > 0) {
      ctx.fillStyle = HEX_YELLOW;
      ctx.fillRect(curX, barY, wP, barH);
      curX += wP;
    }
    if (wN > 0) {
      ctx.fillStyle = HEX_NAVY;
      ctx.fillRect(curX, barY, wN, barH);
    }
    ctx.restore();

    const pct = Math.round((comp.aprobados / total) * 100);
    ctx.fillStyle = HEX_NAVY;
    ctx.font = 'bold 20px Helvetica, Arial, sans-serif';
    ctx.fillText(`${pct}% (${comp.aprobados}/${comp.totalJuicios})`, barRight + 14, cy + 7);
  });

  const targetWidthMm = 187.9;
  const aspectHeightMm = (height / width) * targetWidthMm;
  return { dataUrl: canvas.toDataURL('image/png'), aspectHeightMm };
}

export function generateFichaExecutivePdf({
  grupo,
  aprendices,
}: GenerateFichaPdfParams): void {
  const doc = new jsPDF({
    orientation: 'portrait',
    unit: 'mm',
    format: 'letter',
  });

  const pageWidth = doc.internal.pageSize.getWidth();
  const pageHeight = doc.internal.pageSize.getHeight();
  const marginX = 14;
  const contentWidth = pageWidth - marginX * 2;
  const fichaCode = resolveFichaNumber(grupo, aprendices);
  const programa =
    grupo.denominacion ||
    aprendices.find((a) => a.programaFormacion)?.programaFormacion ||
    aprendices.find((a) => a.perfil.especialidad)?.perfil.especialidad ||
    'No registrado';
  const modalidad =
    grupo.modalidadFormacion ||
    aprendices.find((a) => a.modalidadFormacion)?.modalidadFormacion ||
    'No registrada';
  const fechaInicio =
    grupo.fechaInicio ||
    aprendices.find((a) => a.fechaInicioFicha)?.fechaInicioFicha ||
    'No registrada';
  const fechaFin =
    grupo.fechaFin ||
    aprendices.find((a) => a.fechaFinFicha)?.fechaFinFicha ||
    'No registrada';
  const fechaReporte = grupo.fechaReporte || 'No registrada';
  const estadoFicha = grupo.estadoFicha || 'EN EJECUCIÓN';

  // Aggregate learner status counts
  const estadoMap = new Map<
    string,
    { estado: string; count: number; disponibles: number; conNoAprobados: number }
  >();
  for (const apr of aprendices) {
    const estado = (apr.estadoAprendiz || 'Sin estado').trim() || 'Sin estado';
    const cur = estadoMap.get(estado) || {
      estado,
      count: 0,
      disponibles: 0,
      conNoAprobados: 0,
    };
    cur.count += 1;
    if (apr.esDisponible) cur.disponibles += 1;
    if (apr.noAprobados > 0) cur.conNoAprobados += 1;
    estadoMap.set(estado, cur);
  }
  const totalAprendices = aprendices.length;
  const estadoRows: EstadoSummaryRow[] = Array.from(estadoMap.values())
    .map((r) => ({
      ...r,
      pct: totalAprendices > 0 ? (r.count / totalAprendices) * 100 : 0,
    }))
    .sort((a, b) => b.count - a.count || a.estado.localeCompare(b.estado, 'es'));

  // Learner cohorts
  const disponiblesList = [...aprendices]
    .filter((a) => a.esDisponible)
    .sort((a, b) => a.nombreCompleto.localeCompare(b.nombreCompleto, 'es'));

  const dosOMasPorEvaluarList = [...aprendices]
    .filter((a) => a.porEvaluar >= 2)
    .sort(
      (a, b) =>
        b.porEvaluar - a.porEvaluar || a.nombreCompleto.localeCompare(b.nombreCompleto, 'es')
    );

  const conNoAprobadosList = [...aprendices]
    .filter((a) => a.noAprobados > 0)
    .sort((a, b) => a.nombreCompleto.localeCompare(b.nombreCompleto, 'es'));

  const noAprobadosRows: Array<{
    aprendiz: AprendizResumen;
    resultado: string;
    competencia: string;
    instructor: string;
    fecha: string;
  }> = [];

  for (const apr of conNoAprobadosList) {
    const failedJuicios = apr.juicios
      .filter((j) => j.juicioEstado === 'NO_APROBADO')
      .sort((a, b) => (a.fechaJuicio || '').localeCompare(b.fechaJuicio || ''));

    for (const j of failedJuicios) {
      noAprobadosRows.push({
        aprendiz: apr,
        resultado: j.resultadoAprendizaje || j.competencia || 'Resultado sin registrar',
        competencia: j.competencia || '',
        instructor: cleanInstructorName(j.funcionario) || 'Instructor sin registrar',
        fecha: j.fechaJuicio || 'Sin fecha',
      });
    }
  }

  // Competency summary for chart
  const compMap = new Map<
    string,
    {
      competencia: string;
      esEtapaPractica: boolean;
      aprobados: number;
      porEvaluar: number;
      noAprobados: number;
      totalJuicios: number;
    }
  >();
  let totalAprobados = 0;
  let totalPorEvaluar = 0;
  let totalNoAprobados = 0;

  for (const apr of aprendices) {
    totalAprobados += apr.aprobados;
    totalPorEvaluar += apr.porEvaluar;
    totalNoAprobados += apr.noAprobados;

    for (const jr of apr.juicios) {
      const key = jr.competencia || 'Sin competencia especificada';
      const cur = compMap.get(key) || {
        competencia: key,
        esEtapaPractica: jr.esEtapaPractica,
        aprobados: 0,
        porEvaluar: 0,
        noAprobados: 0,
        totalJuicios: 0,
      };
      cur.totalJuicios += 1;
      if (jr.juicioEstado === 'APROBADO') cur.aprobados += 1;
      else if (jr.juicioEstado === 'POR_EVALUAR') cur.porEvaluar += 1;
      else if (jr.juicioEstado === 'NO_APROBADO') cur.noAprobados += 1;
      compMap.set(key, cur);
    }
  }
  const competenciasFicha = Array.from(compMap.values());

  const now = new Date();
  const emissionDate = now.toLocaleDateString('es-CO', {
    day: '2-digit',
    month: '2-digit',
    year: 'numeric',
  });
  const emissionDateTime = now.toLocaleString('es-CO', {
    day: '2-digit',
    month: '2-digit',
    year: 'numeric',
    hour: '2-digit',
    minute: '2-digit',
  });

  const ensurePageSpace = (curY: number, neededHeight: number): number => {
    if (curY + neededHeight > pageHeight - 18) {
      doc.addPage();
      return 22;
    }
    return curY;
  };

  const drawSectionHeader = (
    curY: number,
    num: string,
    title: string,
    subtitle: string,
    accentRgb: [number, number, number] = RGB_GREEN
  ): number => {
    const startY = ensurePageSpace(curY, 22);
    doc.setFillColor(accentRgb[0], accentRgb[1], accentRgb[2]);
    doc.rect(marginX, startY, 2.4, 8.8, 'F');

    doc.setFont('helvetica', 'bold');
    doc.setFontSize(10.5);
    doc.setTextColor(RGB_NAVY[0], RGB_NAVY[1], RGB_NAVY[2]);
    doc.text(`${num}. ${title}`, marginX + 5.2, startY + 4.2);

    doc.setFont('helvetica', 'normal');
    doc.setFontSize(8);
    doc.setTextColor(74, 101, 119);
    const subLines = doc.splitTextToSize(subtitle, contentWidth - 6) as string[];
    doc.text(subLines, marginX + 5.2, startY + 8.4);

    return startY + 8.4 + subLines.length * 3.4 + 1.5;
  };

  // ============================================================================
  // PAGE 1: INSTITUTIONAL WHITE-PREDOMINANT BANNER + EXCEL-STYLE HEADER
  // ============================================================================
  let y = 12;

  // Predominantly white executive header card with institutional borders & color bars
  doc.setFillColor(RGB_WHITE[0], RGB_WHITE[1], RGB_WHITE[2]);
  doc.setDrawColor(218, 226, 232);
  doc.setLineWidth(0.3);
  doc.roundedRect(marginX, y, contentWidth, 22, 2, 2, 'FD');

  // Left vertical institutional green stripe (#39A900)
  doc.setFillColor(RGB_GREEN[0], RGB_GREEN[1], RGB_GREEN[2]);
  doc.rect(marginX, y, 3.2, 22, 'F');

  // Bottom institutional tri-accent hairline (#39A900, #FDC300, #50E5F9)
  const thirdW = (contentWidth - 3.2) / 3;
  doc.setFillColor(RGB_GREEN[0], RGB_GREEN[1], RGB_GREEN[2]);
  doc.rect(marginX + 3.2, y + 21.1, thirdW, 0.9, 'F');
  doc.setFillColor(RGB_YELLOW[0], RGB_YELLOW[1], RGB_YELLOW[2]);
  doc.rect(marginX + 3.2 + thirdW, y + 21.1, thirdW, 0.9, 'F');
  doc.setFillColor(RGB_CYAN[0], RGB_CYAN[1], RGB_CYAN[2]);
  doc.rect(marginX + 3.2 + thirdW * 2, y + 21.1, thirdW, 0.9, 'F');

  doc.setFont('helvetica', 'bold');
  doc.setFontSize(7.5);
  doc.setTextColor(RGB_GREEN[0], RGB_GREEN[1], RGB_GREEN[2]);
  doc.text('ANEXO ACTA DE VERIFICACIÓN DE JUICIOS EVALUATIVOS', marginX + 7, y + 6.2);

  doc.setFont('helvetica', 'bold');
  doc.setFontSize(13);
  doc.setTextColor(RGB_NAVY[0], RGB_NAVY[1], RGB_NAVY[2]);
  doc.text(`INFORME DE ANÁLISIS ACADÉMICO — FICHA ${fichaCode}`, marginX + 7, y + 12.8);

  doc.setFont('helvetica', 'normal');
  doc.setFontSize(7.5);
  doc.setTextColor(74, 101, 119);
  doc.text(
    `Generado el ${emissionDateTime} · Consolidado desde Reporte SOFIA Plus (Drive)`,
    marginX + 7,
    y + 17.8
  );

  // Right Ficha Pill inside banner (#F6F6F6 with #39A900 top accent and #00304D text)
  const pillX = pageWidth - marginX - 39;
  const pillY = y + 4.2;
  doc.setFillColor(RGB_GRAY_BG[0], RGB_GRAY_BG[1], RGB_GRAY_BG[2]);
  doc.setDrawColor(RGB_GREEN[0], RGB_GREEN[1], RGB_GREEN[2]);
  doc.setLineWidth(0.35);
  doc.roundedRect(pillX, pillY, 35, 12.6, 1.5, 1.5, 'FD');

  doc.setFillColor(RGB_GREEN[0], RGB_GREEN[1], RGB_GREEN[2]);
  doc.rect(pillX, pillY, 35, 1.2, 'F');

  doc.setFont('helvetica', 'bold');
  doc.setFontSize(7);
  doc.setTextColor(RGB_GREEN[0], RGB_GREEN[1], RGB_GREEN[2]);
  doc.text('FICHA N°', pillX + 17.5, pillY + 5.2, { align: 'center' });

  doc.setFontSize(10.5);
  doc.setTextColor(RGB_NAVY[0], RGB_NAVY[1], RGB_NAVY[2]);
  doc.text(truncateText(fichaCode, 12), pillX + 17.5, pillY + 10.6, { align: 'center' });

  y += 25;

  // Excel-like Metadata Header Block (SOFIA Plus style with #F6F6F6 labels & white values)
  const centroRegional = [grupo.centro, grupo.regional].filter(Boolean).join(' · ');
  const metaRows: RowInput[] = [
    [
      {
        content: 'Número de Ficha:',
        styles: { fontStyle: 'bold', fillColor: RGB_GRAY_BG, textColor: RGB_NAVY },
      },
      {
        content: fichaCode,
        styles: { fontStyle: 'bold', fillColor: RGB_WHITE, textColor: RGB_NAVY },
      },
      {
        content: 'Estado de la Ficha:',
        styles: { fontStyle: 'bold', fillColor: RGB_GRAY_BG, textColor: RGB_NAVY },
      },
      {
        content: estadoFicha,
        styles: { fontStyle: 'bold', fillColor: RGB_WHITE, textColor: RGB_GREEN },
      },
    ],
    [
      {
        content: 'Programa de Formación:',
        styles: { fontStyle: 'bold', fillColor: RGB_GRAY_BG, textColor: RGB_NAVY },
      },
      {
        content: programa,
        colSpan: 3,
        styles: { fontStyle: 'bold', fillColor: RGB_WHITE, textColor: RGB_NAVY },
      },
    ],
    [
      {
        content: 'Modalidad de Formación:',
        styles: { fontStyle: 'bold', fillColor: RGB_GRAY_BG, textColor: RGB_NAVY },
      },
      {
        content: modalidad,
        styles: { fontStyle: 'bold', fillColor: RGB_WHITE, textColor: RGB_NAVY },
      },
      {
        content: 'Total de Aprendices:',
        styles: { fontStyle: 'bold', fillColor: RGB_GRAY_BG, textColor: RGB_NAVY },
      },
      {
        content: `${totalAprendices} aprendiz(ces) (${disponiblesList.length} disponibles)`,
        styles: { fontStyle: 'bold', fillColor: RGB_WHITE, textColor: RGB_NAVY },
      },
    ],
    [
      {
        content: 'Fecha de Inicio:',
        styles: { fontStyle: 'bold', fillColor: RGB_GRAY_BG, textColor: RGB_NAVY },
      },
      {
        content: fechaInicio,
        styles: { fillColor: RGB_WHITE, textColor: RGB_NAVY },
      },
      {
        content: 'Fecha Fin:',
        styles: { fontStyle: 'bold', fillColor: RGB_GRAY_BG, textColor: RGB_NAVY },
      },
      {
        content: fechaFin,
        styles: { fillColor: RGB_WHITE, textColor: RGB_NAVY },
      },
    ],
    [
      {
        content: 'Fecha del Reporte (SOFIA Plus):',
        styles: { fontStyle: 'bold', fillColor: RGB_GRAY_BG, textColor: RGB_NAVY },
      },
      {
        content: fechaReporte,
        styles: { fontStyle: 'bold', fillColor: RGB_WHITE, textColor: RGB_GREEN },
      },
      {
        content: centroRegional ? 'Centro / Regional:' : 'Total Juicios Reportados:',
        styles: { fontStyle: 'bold', fillColor: RGB_GRAY_BG, textColor: RGB_NAVY },
      },
      {
        content:
          centroRegional ||
          `${(totalAprobados + totalPorEvaluar + totalNoAprobados).toLocaleString('es-CO')} juicios`,
        styles: { fillColor: RGB_WHITE, textColor: RGB_NAVY },
      },
    ],
  ];

  autoTable(doc, {
    startY: y,
    margin: { left: marginX, right: marginX },
    theme: 'grid',
    body: metaRows,
    styles: {
      font: 'helvetica',
      fontSize: 8,
      cellPadding: { top: 2.1, right: 2.8, bottom: 2.1, left: 2.8 },
      lineColor: [214, 222, 228],
      lineWidth: 0.25,
      textColor: RGB_NAVY,
      valign: 'middle',
    },
    columnStyles: {
      0: { cellWidth: 45 },
      1: { cellWidth: 49 },
      2: { cellWidth: 43 },
      3: { cellWidth: contentWidth - 137 },
    },
  });

  y = getLastTableY(doc, y + 36) + 5;

  // ============================================================================
  // EXECUTIVE KPI CARDS (4 CARDS, PREDOMINANTLY WHITE WITH INSTITUTIONAL ACCENTS)
  // ============================================================================
  const kpiGap = 3.5;
  const kpiW = (contentWidth - kpiGap * 3) / 4;
  const kpiH = 20;
  const dispPct =
    totalAprendices > 0 ? Math.round((disponiblesList.length / totalAprendices) * 100) : 0;

  const kpis: Array<{
    label: string;
    value: string;
    sub: string;
    accent: [number, number, number];
    valColor: [number, number, number];
  }> = [
    {
      label: 'TOTAL APRENDICES',
      value: String(totalAprendices),
      sub: `${estadoRows[0]?.estado || 'Sin estado'}: ${estadoRows[0]?.count ?? 0}`,
      accent: RGB_NAVY,
      valColor: RGB_NAVY,
    },
    {
      label: 'APTOS ETAPA PRODUCTIVA',
      value: String(disponiblesList.length),
      sub: `${dispPct}% disponibles para inicio`,
      accent: RGB_GREEN,
      valColor: RGB_GREEN,
    },
    {
      label: '2+ RESULTADOS POR EVALUAR',
      value: String(dosOMasPorEvaluarList.length),
      sub: 'En seguimiento académico',
      accent: RGB_YELLOW,
      valColor: RGB_NAVY,
    },
    {
      label: 'CON NO APROBADOS',
      value: String(conNoAprobadosList.length),
      sub: `${noAprobadosRows.length} juicio(s) no aprobado(s)`,
      accent: RGB_CYAN,
      valColor: RGB_NAVY,
    },
  ];

  kpis.forEach((kpi, idx) => {
    const kx = marginX + idx * (kpiW + kpiGap);
    doc.setFillColor(RGB_WHITE[0], RGB_WHITE[1], RGB_WHITE[2]);
    doc.setDrawColor(214, 222, 228);
    doc.setLineWidth(0.25);
    doc.roundedRect(kx, y, kpiW, kpiH, 1.8, 1.8, 'FD');

    // Top color accent bar
    doc.setFillColor(kpi.accent[0], kpi.accent[1], kpi.accent[2]);
    doc.rect(kx, y, kpiW, 1.5, 'F');

    doc.setFont('helvetica', 'bold');
    doc.setFontSize(6.5);
    doc.setTextColor(74, 101, 119);
    doc.text(kpi.label, kx + 3, y + 5.7);

    doc.setFont('helvetica', 'bold');
    doc.setFontSize(14);
    doc.setTextColor(kpi.valColor[0], kpi.valColor[1], kpi.valColor[2]);
    doc.text(kpi.value, kx + 3, y + 12.6);

    doc.setFont('helvetica', 'normal');
    doc.setFontSize(7);
    doc.setTextColor(74, 101, 119);
    doc.text(truncateText(kpi.sub, 28), kx + 3, y + 17.5);
  });

  y += kpiH + 5;

  // ============================================================================
  // EXECUTIVE CHARTS DASHBOARD (HIGH-DPI)
  // ============================================================================
  const chartGap = 4;
  const halfChartW = (contentWidth - chartGap) / 2;
  const halfChartH = (640 / 1120) * halfChartW;

  const estadoBarImg = renderEstadoBarChartDataUrl(estadoRows, totalAprendices);
  const juiciosDonutImg = renderJuiciosDonutChartDataUrl(
    totalAprobados,
    totalPorEvaluar,
    totalNoAprobados
  );

  if (estadoBarImg) {
    doc.setDrawColor(214, 222, 228);
    doc.setLineWidth(0.25);
    doc.roundedRect(marginX, y, halfChartW, halfChartH, 2, 2, 'S');
    doc.addImage(estadoBarImg, 'PNG', marginX + 0.5, y + 0.5, halfChartW - 1, halfChartH - 1);
  }

  if (juiciosDonutImg) {
    const rx = marginX + halfChartW + chartGap;
    doc.setDrawColor(214, 222, 228);
    doc.setLineWidth(0.25);
    doc.roundedRect(rx, y, halfChartW, halfChartH, 2, 2, 'S');
    doc.addImage(juiciosDonutImg, 'PNG', rx + 0.5, y + 0.5, halfChartW - 1, halfChartH - 1);
  }

  y += halfChartH + 4.5;

  if (competenciasFicha.length > 0) {
    const compChart = renderCompetenciasStackedChartDataUrl(competenciasFicha);
    y = ensurePageSpace(y, compChart.aspectHeightMm + 4);
    if (compChart.dataUrl) {
      doc.setDrawColor(214, 222, 228);
      doc.setLineWidth(0.25);
      doc.roundedRect(marginX, y, contentWidth, compChart.aspectHeightMm, 2, 2, 'S');
      doc.addImage(
        compChart.dataUrl,
        'PNG',
        marginX + 0.5,
        y + 0.5,
        contentWidth - 1,
        compChart.aspectHeightMm - 1
      );
      y += compChart.aspectHeightMm + 6;
    }
  }

  // ============================================================================
  // SECTION 1: CONTEO DE APRENDICES POR ESTADO
  // ============================================================================
  y = drawSectionHeader(
    y,
    '1',
    'CONTEO DE APRENDICES POR ESTADO',
    'Resumen cuantitativo de la matrícula registrada en el reporte de la ficha según su estado académico actual.',
    RGB_NAVY
  );

  const estadoTableBody: RowInput[] = estadoRows.map((row) => [
    row.estado,
    String(row.count),
    `${row.pct.toFixed(1)}%`,
    String(row.disponibles),
    String(row.conNoAprobados),
  ]);

  autoTable(doc, {
    startY: y,
    margin: { left: marginX, right: marginX, top: 20, bottom: 18 },
    theme: 'grid',
    head: [
      [
        'Estado del Aprendiz',
        'Cantidad de Aprendices',
        '% Participación',
        'Disponibles Etapa Prod.',
        'Con Juicios No Aprob.',
      ],
    ],
    body:
      estadoTableBody.length > 0
        ? estadoTableBody
        : [['Sin estados registrados', '0', '0.0%', '0', '0']],
    foot: [
      [
        'TOTAL FICHA',
        String(totalAprendices),
        '100.0%',
        String(disponiblesList.length),
        String(conNoAprobadosList.length),
      ],
    ],
    styles: {
      font: 'helvetica',
      fontSize: 8,
      cellPadding: 2.4,
      lineColor: [222, 228, 234],
      lineWidth: 0.25,
      fillColor: RGB_WHITE,
      textColor: RGB_NAVY,
    },
    headStyles: {
      fillColor: RGB_NAVY,
      textColor: RGB_WHITE,
      fontStyle: 'bold',
      fontSize: 8,
    },
    alternateRowStyles: {
      fillColor: RGB_GRAY_BG,
    },
    footStyles: {
      fillColor: RGB_GRAY_BG,
      textColor: RGB_NAVY,
      fontStyle: 'bold',
      fontSize: 8,
    },
    columnStyles: {
      0: { fontStyle: 'bold' },
      1: { halign: 'right' },
      2: { halign: 'right' },
      3: { halign: 'right', textColor: RGB_GREEN, fontStyle: 'bold' },
      4: { halign: 'right', textColor: RGB_NAVY },
    },
    showHead: 'everyPage',
    showFoot: 'lastPage',
  });

  y = getLastTableY(doc, y + 20) + 7;

  // ============================================================================
  // SECTION 2: APRENDICES DISPONIBLES PARA INICIO DE ETAPA PRODUCTIVA
  // ============================================================================
  y = drawSectionHeader(
    y,
    '2',
    `APRENDICES DISPONIBLES PARA INICIO DE ETAPA PRODUCTIVA (${disponiblesList.length})`,
    'Aprendices aptos para aprobar el inicio de la etapa productiva: registran su etapa lectiva aprobada sin juicios No Aprobados y únicamente tienen pendiente por evaluar la Etapa Productiva.',
    RGB_GREEN
  );

  const disponiblesBody: RowInput[] = disponiblesList.map((apr, idx) => [
    String(idx + 1),
    `${apr.tipoDocumento ? `${apr.tipoDocumento} ` : ''}${apr.numeroDocumento}`,
    apr.nombreCompleto,
    apr.estadoAprendiz || 'Sin estado',
    String(apr.aprobados),
    String(apr.etapaPracticaPorEvaluar),
    'APTO INICIO ETAPA PROD.',
  ]);

  autoTable(doc, {
    startY: y,
    margin: { left: marginX, right: marginX, top: 20, bottom: 18 },
    theme: 'striped',
    head: [
      [
        '#',
        'Documento',
        'Nombre del Aprendiz',
        'Estado',
        'Aprobados',
        'Etapa Prod. (Por Eval.)',
        'Dictamen',
      ],
    ],
    body:
      disponiblesBody.length > 0
        ? disponiblesBody
        : [
            [
              {
                content:
                  'No se encontraron aprendices que cumplan actualmente con las condiciones para aprobar inicio de etapa productiva.',
                colSpan: 7,
                styles: { halign: 'center', textColor: [74, 101, 119], fontStyle: 'italic' },
              },
            ],
          ],
    styles: {
      font: 'helvetica',
      fontSize: 7.8,
      cellPadding: 2.2,
      lineColor: [222, 228, 234],
      lineWidth: 0.2,
      fillColor: RGB_WHITE,
      textColor: RGB_NAVY,
    },
    headStyles: {
      fillColor: RGB_GREEN,
      textColor: RGB_WHITE,
      fontStyle: 'bold',
      fontSize: 7.8,
    },
    alternateRowStyles: {
      fillColor: RGB_GRAY_BG,
    },
    columnStyles: {
      0: { cellWidth: 9, halign: 'center' },
      1: { cellWidth: 28 },
      2: { cellWidth: 56, fontStyle: 'bold' },
      3: { cellWidth: 26 },
      4: { cellWidth: 18, halign: 'right' },
      5: { cellWidth: 22, halign: 'right' },
      6: {
        cellWidth: contentWidth - 159,
        halign: 'center',
        textColor: RGB_GREEN,
        fontStyle: 'bold',
      },
    },
    showHead: 'everyPage',
  });

  y = getLastTableY(doc, y + 20) + 7;

  // ============================================================================
  // SECTION 3: APRENDICES CON DOS (2) O MÁS RESULTADOS POR EVALUAR
  // ============================================================================
  y = drawSectionHeader(
    y,
    '3',
    `APRENDICES CON DOS (2) O MÁS RESULTADOS POR EVALUAR (${dosOMasPorEvaluarList.length})`,
    'Listado consolidado de aprendices que presentan dos o más resultados en estado Por Evaluar pendientes de valoración.',
    RGB_YELLOW
  );

  const porEvaluarBody: RowInput[] = dosOMasPorEvaluarList.map((apr, idx) => {
    const total = Math.max(apr.totalJuicios, 1);
    const avance = Math.round((apr.aprobados / total) * 100);
    return [
      String(idx + 1),
      `${apr.tipoDocumento ? `${apr.tipoDocumento} ` : ''}${apr.numeroDocumento}`,
      apr.nombreCompleto,
      apr.estadoAprendiz || 'Sin estado',
      String(apr.aprobados),
      String(apr.porEvaluar),
      String(apr.noAprobados),
      `${avance}%`,
    ];
  });

  autoTable(doc, {
    startY: y,
    margin: { left: marginX, right: marginX, top: 20, bottom: 18 },
    theme: 'striped',
    head: [
      [
        '#',
        'Documento',
        'Nombre del Aprendiz',
        'Estado',
        'Aprobados',
        'Por Evaluar',
        'No Aprobados',
        'Avance',
      ],
    ],
    body:
      porEvaluarBody.length > 0
        ? porEvaluarBody
        : [
            [
              {
                content:
                  'No se registran aprendices con dos o más resultados por evaluar en esta ficha.',
                colSpan: 8,
                styles: { halign: 'center', textColor: [74, 101, 119], fontStyle: 'italic' },
              },
            ],
          ],
    styles: {
      font: 'helvetica',
      fontSize: 7.8,
      cellPadding: 2.2,
      lineColor: [222, 228, 234],
      lineWidth: 0.2,
      fillColor: RGB_WHITE,
      textColor: RGB_NAVY,
    },
    headStyles: {
      fillColor: RGB_YELLOW,
      textColor: RGB_NAVY,
      fontStyle: 'bold',
      fontSize: 7.8,
    },
    alternateRowStyles: {
      fillColor: RGB_GRAY_BG,
    },
    columnStyles: {
      0: { cellWidth: 9, halign: 'center' },
      1: { cellWidth: 28 },
      2: { cellWidth: 58, fontStyle: 'bold' },
      3: { cellWidth: 27 },
      4: { cellWidth: 18, halign: 'right' },
      5: { cellWidth: 18, halign: 'right', textColor: RGB_NAVY, fontStyle: 'bold' },
      6: { cellWidth: 18, halign: 'right' },
      7: { cellWidth: contentWidth - 176, halign: 'right' },
    },
    showHead: 'everyPage',
  });

  y = getLastTableY(doc, y + 20) + 7;

  // ============================================================================
  // SECTION 4: JUICIOS NO APROBADOS (ÚNICA SECCIÓN CON RESULTADO, INSTRUCTOR Y FECHA)
  // ============================================================================
  y = drawSectionHeader(
    y,
    '4',
    `APRENDICES CON JUICIOS DE EVALUACIÓN NO APROBADOS (${conNoAprobadosList.length} aprendices · ${noAprobadosRows.length} juicios)`,
    'Detalle específico de los resultados de aprendizaje en estado No Aprobado, indicando el instructor evaluador y la fecha de registro del juicio.',
    RGB_CYAN
  );

  const noAprobadosBody: RowInput[] = noAprobadosRows.map((item, idx) => {
    const docLine = `${item.aprendiz.tipoDocumento ? `${item.aprendiz.tipoDocumento} ` : ''}${item.aprendiz.numeroDocumento}`;
    const estadoLine = item.aprendiz.estadoAprendiz || 'Sin estado';
    const resultadoText =
      item.competencia && item.competencia !== item.resultado
        ? `${item.resultado}\nComp.: ${item.competencia}`
        : item.resultado;

    return [
      String(idx + 1),
      `${item.aprendiz.nombreCompleto}\n${docLine} · ${estadoLine}`,
      resultadoText,
      item.instructor,
      item.fecha,
    ];
  });

  autoTable(doc, {
    startY: y,
    margin: { left: marginX, right: marginX, top: 20, bottom: 18 },
    theme: 'grid',
    head: [
      [
        '#',
        'Aprendiz / Documento / Estado',
        'Resultado de Aprendizaje No Aprobado',
        'Instructor Evaluador',
        'Fecha del Juicio',
      ],
    ],
    body:
      noAprobadosBody.length > 0
        ? noAprobadosBody
        : [
            [
              {
                content: 'La ficha no registra juicios de evaluación en estado No Aprobado.',
                colSpan: 5,
                styles: { halign: 'center', textColor: RGB_GREEN, fontStyle: 'bold' },
              },
            ],
          ],
    styles: {
      font: 'helvetica',
      fontSize: 7.6,
      cellPadding: 2.3,
      lineColor: [222, 228, 234],
      lineWidth: 0.25,
      fillColor: RGB_WHITE,
      textColor: RGB_NAVY,
      valign: 'top',
    },
    headStyles: {
      fillColor: RGB_NAVY,
      textColor: RGB_WHITE,
      fontStyle: 'bold',
      fontSize: 7.8,
    },
    alternateRowStyles: {
      fillColor: RGB_GRAY_BG,
    },
    columnStyles: {
      0: { cellWidth: 8, halign: 'center' },
      1: { cellWidth: 48, fontStyle: 'bold' },
      2: { cellWidth: 74 },
      3: { cellWidth: 36 },
      4: { cellWidth: contentWidth - 166, halign: 'center' },
    },
    showHead: 'everyPage',
  });

  y = getLastTableY(doc, y + 20) + 10;

  // ============================================================================
  // INSTITUTIONAL SIGN-OFF BLOCK (ANEXO DE ACTA)
  // ============================================================================
  y = ensurePageSpace(y, 34);
  doc.setFillColor(RGB_GRAY_BG[0], RGB_GRAY_BG[1], RGB_GRAY_BG[2]);
  doc.setDrawColor(214, 222, 228);
  doc.setLineWidth(0.25);
  doc.roundedRect(marginX, y, contentWidth, 28, 2, 2, 'FD');

  doc.setFillColor(RGB_GREEN[0], RGB_GREEN[1], RGB_GREEN[2]);
  doc.rect(marginX, y, contentWidth, 1, 'F');

  doc.setFont('helvetica', 'bold');
  doc.setFontSize(8);
  doc.setTextColor(RGB_NAVY[0], RGB_NAVY[1], RGB_NAVY[2]);
  doc.text('CONSTANCIA DE VERIFICACIÓN — ANEXO DE ACTA', marginX + 4, y + 6.2);

  const sigW = (contentWidth - 20) / 3;
  const sigLabels = [
    'Coordinación Académica',
    'Instructor Líder / Seguimiento de Ficha',
    `Fecha de Verificación (${emissionDate})`,
  ];

  sigLabels.forEach((lbl, idx) => {
    const sx = marginX + 4 + idx * (sigW + 6);
    doc.setDrawColor(RGB_NAVY[0], RGB_NAVY[1], RGB_NAVY[2]);
    doc.setLineWidth(0.25);
    doc.line(sx, y + 19, sx + sigW, y + 19);
    doc.setFont('helvetica', 'normal');
    doc.setFontSize(7.2);
    doc.setTextColor(74, 101, 119);
    doc.text(lbl, sx + sigW / 2, y + 23.5, { align: 'center' });
  });

  // ============================================================================
  // RUNNING HEADER (PAGES 2+) & FOOTER (ALL PAGES)
  // ============================================================================
  const totalPages = doc.getNumberOfPages();
  const shortPrograma = truncateText(programa, 52);

  for (let p = 1; p <= totalPages; p++) {
    doc.setPage(p);

    if (p > 1) {
      doc.setFont('helvetica', 'bold');
      doc.setFontSize(7.5);
      doc.setTextColor(RGB_NAVY[0], RGB_NAVY[1], RGB_NAVY[2]);
      doc.text(
        `ANEXO ACTA DE VERIFICACIÓN · FICHA ${fichaCode} · ${shortPrograma}`,
        marginX,
        10.5
      );
      doc.setFont('helvetica', 'normal');
      doc.setTextColor(74, 101, 119);
      doc.text(`Reporte SOFIA Plus: ${fechaReporte}`, pageWidth - marginX, 10.5, {
        align: 'right',
      });
      doc.setDrawColor(RGB_GREEN[0], RGB_GREEN[1], RGB_GREEN[2]);
      doc.setLineWidth(0.35);
      doc.line(marginX, 13, pageWidth - marginX, 13);
    }

    // Footer
    doc.setDrawColor(214, 222, 228);
    doc.setLineWidth(0.25);
    doc.line(marginX, pageHeight - 13, pageWidth - marginX, pageHeight - 13);

    doc.setFont('helvetica', 'normal');
    doc.setFontSize(7);
    doc.setTextColor(74, 101, 119);
    doc.text(
      `Analizador de Juicios Evaluativos SENA · Anexo Ficha ${fichaCode} · Emisión ${emissionDate}`,
      marginX,
      pageHeight - 8.5
    );
    doc.setFont('helvetica', 'bold');
    doc.setTextColor(RGB_NAVY[0], RGB_NAVY[1], RGB_NAVY[2]);
    doc.text(`Página ${p} de ${totalPages}`, pageWidth - marginX, pageHeight - 8.5, {
      align: 'right',
    });
  }

  const safeFichaName = fichaCode.replace(/[^a-zA-Z0-9_-]+/g, '_');
  doc.save(`Anexo_Verificacion_Juicios_Ficha_${safeFichaName}.pdf`);
}
