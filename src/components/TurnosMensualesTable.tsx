import React, { useMemo, useState, useRef } from 'react';
import { Filters } from '../types';
import { getMesName, sortMeses, cn } from '../lib/utils';
import DownloadExcelButton from './DownloadExcelButton';
import { Search, Percent, Hash, ChevronDown, ChevronUp, Download } from 'lucide-react';
import { jsPDF } from 'jspdf';
import autoTable from 'jspdf-autotable';

export type DimensionKey = 'caps' | 'dpto' | 'especialidad' | 'profesional';

interface Props {
  data: any[];
  dimensionKey: DimensionKey;
  title: string;
  col1Label: string;
  isPrinting?: boolean;
  setFilters?: React.Dispatch<React.SetStateAction<Filters>>;
  defaultCollapsed?: boolean;
}

interface MonthMetrics {
  count: number;
  sinTurno: number;
  conTurno: number;
  pctSinTurno: string;
  pctConTurno: string;
  bot: number;
  call: number;
  caps: number;
  pctCaps: string;
  pctBot: string;
  pctCall: string;
}

interface MonthlyRow {
  name: string;
  totalCount: number;
  totalSinTurno: number;
  totalConTurno: number;
  totalPctSinTurno: string;
  totalPctConTurno: string;
  totalBot: number;
  totalCall: number;
  totalCaps: number;
  totalPctCaps: string;
  totalPctBot: string;
  totalPctCall: string;
  byMonth: Record<string, MonthMetrics>;
}

export default function TurnosMensualesTable({
  data,
  dimensionKey,
  title,
  col1Label,
  isPrinting = false,
  setFilters,
  defaultCollapsed = false,
}: Props) {
  const tableRef = useRef<HTMLDivElement>(null);
  const [searchTerm, setSearchTerm] = useState('');
  const [viewMode, setViewMode] = useState<'pct' | 'raw'>('pct');
  const [isCollapsed, setIsCollapsed] = useState(defaultCollapsed);
  const [isExportingPdf, setIsExportingPdf] = useState(false);

  // 1. Extraer los meses únicos presentes en la data filtrada
  const months = useMemo(() => {
    if (!data || data.length === 0) return [];
    const set = new Set<string>();
    data.forEach(item => {
      const m = getMesName(item.fecha);
      if (m) set.add(m);
    });
    return sortMeses(Array.from(set));
  }, [data]);

  // 2. Agrupar por la dimensión seleccionada (CAPS, DPTO, ESPECIALIDAD, PROFESIONAL) y por Mes
  const { rows, totals } = useMemo(() => {
    if (!data || data.length === 0 || months.length === 0) {
      return { rows: [], totals: null };
    }

    const dimMap = new Map<string, {
      name: string;
      totalCount: number;
      totalSinTurno: number;
      totalConTurno: number;
      totalBot: number;
      totalCall: number;
      byMonth: Record<string, { count: number; sinTurno: number; conTurno: number; bot: number; call: number }>;
    }>();

    // Estructura para totales generales y por mes
    const monthTotalsAccum: Record<string, { count: number; sinTurno: number; conTurno: number; bot: number; call: number }> = {};
    months.forEach(m => {
      monthTotalsAccum[m] = { count: 0, sinTurno: 0, conTurno: 0, bot: 0, call: 0 };
    });
    let grandTotalCount = 0;
    let grandTotalSinTurno = 0;
    let grandTotalConTurno = 0;
    let grandTotalBot = 0;
    let grandTotalCall = 0;

    data.forEach(d => {
      const rawDimVal = d[dimensionKey];
      const dimName = (rawDimVal !== undefined && rawDimVal !== null && String(rawDimVal).trim() !== '')
        ? String(rawDimVal).trim()
        : 'Desconocido';

      const m = getMesName(d.fecha);
      if (!m || !monthTotalsAccum[m]) return;

      if (!dimMap.has(dimName)) {
        const initialByMonth: Record<string, { count: number; sinTurno: number; conTurno: number; bot: number; call: number }> = {};
        months.forEach(mo => {
          initialByMonth[mo] = { count: 0, sinTurno: 0, conTurno: 0, bot: 0, call: 0 };
        });
        dimMap.set(dimName, {
          name: dimName,
          totalCount: 0,
          totalSinTurno: 0,
          totalConTurno: 0,
          totalBot: 0,
          totalCall: 0,
          byMonth: initialByMonth
        });
      }

      const entry = dimMap.get(dimName)!;
      const atenciones = Number(d.atenciones) || 0;

      entry.totalCount += atenciones;
      entry.byMonth[m].count += atenciones;
      monthTotalsAccum[m].count += atenciones;
      grandTotalCount += atenciones;

      // Con Turno
      let conTurno = 0;
      if (d.conTurno !== undefined && d.conTurno !== null && !isNaN(Number(d.conTurno)) && String(d.conTurno).trim() !== '') {
        conTurno = Number(d.conTurno) || 0;
      } else {
        const tipoStr = String(d.tipo || '').toUpperCase();
        if (tipoStr.includes('CON TURNO') || (!tipoStr.includes('SIN TURNO') && (tipoStr.includes('PROGRAM') || tipoStr.includes('SOBRE')))) {
          conTurno = atenciones;
        }
      }
      entry.totalConTurno += conTurno;
      entry.byMonth[m].conTurno += conTurno;
      monthTotalsAccum[m].conTurno += conTurno;
      grandTotalConTurno += conTurno;

      // Sin Turno
      let sinTurno = 0;
      if (d.sinTurno !== undefined && d.sinTurno !== null && !isNaN(Number(d.sinTurno)) && String(d.sinTurno).trim() !== '') {
        sinTurno = Number(d.sinTurno) || 0;
      } else if (String(d.tipo || '').toUpperCase().includes('SIN TURNO')) {
        sinTurno = atenciones;
      } else {
        sinTurno = Math.max(0, atenciones - conTurno);
      }
      entry.totalSinTurno += sinTurno;
      entry.byMonth[m].sinTurno += sinTurno;
      monthTotalsAccum[m].sinTurno += sinTurno;
      grandTotalSinTurno += sinTurno;

      // BOT
      let bot = 0;
      if (d.canalBot !== undefined && d.canalBot !== null && !isNaN(Number(d.canalBot)) && String(d.canalBot).trim() !== '') {
        bot = Number(d.canalBot) || 0;
      } else if (String(d.anotador || '').toUpperCase().includes('BOT')) {
        bot = atenciones;
      }
      entry.totalBot += bot;
      entry.byMonth[m].bot += bot;
      monthTotalsAccum[m].bot += bot;
      grandTotalBot += bot;

      // CALL
      let call = 0;
      if (d.canalCall !== undefined && d.canalCall !== null && !isNaN(Number(d.canalCall)) && String(d.canalCall).trim() !== '') {
        call = Number(d.canalCall) || 0;
      } else if (String(d.anotador || '').toUpperCase().includes('CALL')) {
        call = atenciones;
      }
      entry.totalCall += call;
      entry.byMonth[m].call += call;
      monthTotalsAccum[m].call += call;
      grandTotalCall += call;
    });

    const calculatedRows: MonthlyRow[] = Array.from(dimMap.values()).map(entry => {
      const totalCaps = Math.max(0, entry.totalConTurno - entry.totalBot - entry.totalCall);
      const totalPctSinTurno = entry.totalCount > 0 ? Math.round((entry.totalSinTurno / entry.totalCount) * 100) + '%' : '0%';
      const totalPctConTurno = entry.totalCount > 0 ? Math.round((entry.totalConTurno / entry.totalCount) * 100) + '%' : '0%';
      const totalPctCaps = entry.totalConTurno > 0 ? Math.round((totalCaps / entry.totalConTurno) * 100) + '%' : '0%';
      const totalPctBot = entry.totalConTurno > 0 ? Math.round((entry.totalBot / entry.totalConTurno) * 100) + '%' : '0%';
      const totalPctCall = entry.totalConTurno > 0 ? Math.round((entry.totalCall / entry.totalConTurno) * 100) + '%' : '0%';

      const byMonthProcessed: Record<string, MonthMetrics> = {};
      months.forEach(m => {
        const mData = entry.byMonth[m] || { count: 0, sinTurno: 0, conTurno: 0, bot: 0, call: 0 };
        const capsVal = Math.max(0, mData.conTurno - mData.bot - mData.call);
        byMonthProcessed[m] = {
          count: mData.count,
          sinTurno: mData.sinTurno,
          conTurno: mData.conTurno,
          pctSinTurno: mData.count > 0 ? Math.round((mData.sinTurno / mData.count) * 100) + '%' : '0%',
          pctConTurno: mData.count > 0 ? Math.round((mData.conTurno / mData.count) * 100) + '%' : '0%',
          bot: mData.bot,
          call: mData.call,
          caps: capsVal,
          pctCaps: mData.conTurno > 0 ? Math.round((capsVal / mData.conTurno) * 100) + '%' : '0%',
          pctBot: mData.conTurno > 0 ? Math.round((mData.bot / mData.conTurno) * 100) + '%' : '0%',
          pctCall: mData.conTurno > 0 ? Math.round((mData.call / mData.conTurno) * 100) + '%' : '0%',
        };
      });

      return {
        name: entry.name,
        totalCount: entry.totalCount,
        totalSinTurno: entry.totalSinTurno,
        totalConTurno: entry.totalConTurno,
        totalPctSinTurno,
        totalPctConTurno,
        totalBot: entry.totalBot,
        totalCall: entry.totalCall,
        totalCaps,
        totalPctCaps,
        totalPctBot,
        totalPctCall,
        byMonth: byMonthProcessed
      };
    });

    // Ordenar de mayor a menor por cantidad total
    calculatedRows.sort((a, b) => b.totalCount - a.totalCount);

    // Totales generales
    const grandTotalCaps = Math.max(0, grandTotalConTurno - grandTotalBot - grandTotalCall);
    const byMonthTotalsProcessed: Record<string, MonthMetrics> = {};
    months.forEach(m => {
      const mData = monthTotalsAccum[m];
      const capsVal = Math.max(0, mData.conTurno - mData.bot - mData.call);
      byMonthTotalsProcessed[m] = {
        count: mData.count,
        sinTurno: mData.sinTurno,
        conTurno: mData.conTurno,
        pctSinTurno: mData.count > 0 ? Math.round((mData.sinTurno / mData.count) * 100) + '%' : '0%',
        pctConTurno: mData.count > 0 ? Math.round((mData.conTurno / mData.count) * 100) + '%' : '0%',
        bot: mData.bot,
        call: mData.call,
        caps: capsVal,
        pctCaps: mData.conTurno > 0 ? Math.round((capsVal / mData.conTurno) * 100) + '%' : '0%',
        pctBot: mData.conTurno > 0 ? Math.round((mData.bot / mData.conTurno) * 100) + '%' : '0%',
        pctCall: mData.conTurno > 0 ? Math.round((mData.call / mData.conTurno) * 100) + '%' : '0%',
      };
    });

    const calculatedTotals = {
      totalCount: grandTotalCount,
      totalSinTurno: grandTotalSinTurno,
      totalConTurno: grandTotalConTurno,
      totalPctSinTurno: grandTotalCount > 0 ? Math.round((grandTotalSinTurno / grandTotalCount) * 100) + '%' : '0%',
      totalPctConTurno: grandTotalCount > 0 ? Math.round((grandTotalConTurno / grandTotalCount) * 100) + '%' : '0%',
      totalBot: grandTotalBot,
      totalCall: grandTotalCall,
      totalCaps: grandTotalCaps,
      totalPctCaps: grandTotalConTurno > 0 ? Math.round((grandTotalCaps / grandTotalConTurno) * 100) + '%' : '0%',
      totalPctBot: grandTotalConTurno > 0 ? Math.round((grandTotalBot / grandTotalConTurno) * 100) + '%' : '0%',
      totalPctCall: grandTotalConTurno > 0 ? Math.round((grandTotalCall / grandTotalConTurno) * 100) + '%' : '0%',
      byMonth: byMonthTotalsProcessed
    };

    return { rows: calculatedRows, totals: calculatedTotals };
  }, [data, dimensionKey, months]);

  // Filtrado por buscador
  const filteredRows = useMemo(() => {
    if (!searchTerm.trim()) return rows;
    const term = searchTerm.trim().toLowerCase();
    return rows.filter(r => r.name.toLowerCase().includes(term));
  }, [rows, searchTerm]);

  // Datos para exportar a Excel (Orden exacto: Cant, Sin Turno, Con Turno, CAPS, BOT, CALL)
  const excelData = useMemo(() => {
    return filteredRows.map(r => {
      const obj: Record<string, any> = { [col1Label]: r.name };
      months.forEach(m => {
        const mm = r.byMonth[m];
        if (viewMode === 'pct') {
          obj[`${m} - Cant`] = mm ? mm.count : 0;
          obj[`${m} - Sin Turno`] = mm ? mm.pctSinTurno : '0%';
          obj[`${m} - Con Turno`] = mm ? mm.pctConTurno : '0%';
          obj[`${m} - CAPS`] = mm ? mm.pctCaps : '0%';
          obj[`${m} - BOT`] = mm ? mm.pctBot : '0%';
          obj[`${m} - CALL`] = mm ? mm.pctCall : '0%';
        } else {
          obj[`${m} - Cant`] = mm ? mm.count : 0;
          obj[`${m} - Sin Turno (cant)`] = mm ? mm.sinTurno : 0;
          obj[`${m} - Con Turno (cant)`] = mm ? mm.conTurno : 0;
          obj[`${m} - CAPS (cant)`] = mm ? mm.caps : 0;
          obj[`${m} - BOT (cant)`] = mm ? mm.bot : 0;
          obj[`${m} - CALL (cant)`] = mm ? mm.call : 0;
        }
      });
      if (months.length > 1) {
        if (viewMode === 'pct') {
          obj['Total - Cant'] = r.totalCount;
          obj['Total - Sin Turno'] = r.totalPctSinTurno;
          obj['Total - Con Turno'] = r.totalPctConTurno;
          obj['Total - CAPS'] = r.totalPctCaps;
          obj['Total - BOT'] = r.totalPctBot;
          obj['Total - CALL'] = r.totalPctCall;
        } else {
          obj['Total - Cant'] = r.totalCount;
          obj['Total - Sin Turno (cant)'] = r.totalSinTurno;
          obj['Total - Con Turno (cant)'] = r.totalConTurno;
          obj['Total - CAPS (cant)'] = r.totalCaps;
          obj['Total - BOT (cant)'] = r.totalBot;
          obj['Total - CALL (cant)'] = r.totalCall;
        }
      }
      return obj;
    });
  }, [filteredRows, col1Label, months, viewMode]);

  if (!data || data.length === 0 || months.length === 0) {
    return null;
  }

  const exportFilename = `turnos-mensuales-por-${dimensionKey}`;
  const exportSheetName = `Turnos Mensuales ${col1Label}`;

  const handleExportPdf = () => {
    if (isExportingPdf || filteredRows.length === 0 || months.length === 0) return;
    setIsExportingPdf(true);

    try {
      const doc = new jsPDF({
        orientation: 'landscape',
        unit: 'mm',
        format: 'a4',
      });

      const pageWidth = doc.internal.pageSize.getWidth();
      const pageHeight = doc.internal.pageSize.getHeight();
      const marginX = 8;
      const usableWidth = pageWidth - marginX * 2;
      const MONTHS_PER_PAGE = 3;

      const chunks: string[][] = [];
      for (let i = 0; i < months.length; i += MONTHS_PER_PAGE) {
        chunks.push(months.slice(i, i + MONTHS_PER_PAGE));
      }

      const modeLabel = viewMode === 'pct' ? 'Porcentajes (%)' : 'Cantidades absolutas (Cant)';
      const dateStr = new Date().toLocaleDateString('es-AR');

      const drawHeader = (subtitle: string) => {
        doc.setFont('helvetica', 'bold');
        doc.setFontSize(12);
        doc.setTextColor(30, 41, 59);
        doc.text(title.toUpperCase(), marginX, 11);

        doc.setFont('helvetica', 'normal');
        doc.setFontSize(8);
        doc.setTextColor(71, 85, 105);
        doc.text(
          `${subtitle}  |  Modo: ${modeLabel}  |  ${filteredRows.length} ${col1Label}  |  Generado: ${dateStr}`,
          marginX,
          16
        );
      };

      const renderTablePage = (
        chunkMonths: string[],
        includeTotal: boolean,
        isFirstPage: boolean
      ) => {
        if (!isFirstPage) {
          doc.addPage('a4', 'landscape');
        }

        const rangeLabel =
          chunkMonths.length > 0
            ? `Meses: ${chunkMonths.join(' • ')}${includeTotal ? ' + TOTAL ACUMULADO' : ''}`
            : 'Resumen: TOTAL ACUMULADO';

        const groupCount = chunkMonths.length + (includeTotal ? 1 : 0);
        const totalSubCols = groupCount * 6;
        const dimColWidth = totalSubCols >= 18 ? 44 : 58;
        const subColWidth = Math.max(8, (usableWidth - dimColWidth) / Math.max(1, totalSubCols));

        const headerRow1: any[] = [
          {
            content: col1Label,
            rowSpan: 2,
            styles: {
              halign: 'left',
              valign: 'middle',
              fillColor: [226, 232, 240],
              textColor: [30, 41, 59],
              fontStyle: 'bold',
              fontSize: 7.5,
            },
          },
        ];

        const headerRow2: any[] = [];

        chunkMonths.forEach((m) => {
          headerRow1.push({
            content: m.toUpperCase(),
            colSpan: 6,
            styles: {
              halign: 'center',
              valign: 'middle',
              fillColor: [226, 232, 240],
              textColor: [15, 23, 42],
              fontStyle: 'bold',
              fontSize: 8,
            },
          });
          headerRow2.push(
            { content: 'Cant', styles: { halign: 'right', textColor: [30, 41, 59], fillColor: [241, 245, 249] } },
            { content: 'Sin\nTurno', styles: { halign: 'right', textColor: [180, 83, 9], fillColor: [241, 245, 249] } },
            { content: 'Con\nTurno', styles: { halign: 'right', textColor: [4, 120, 87], fillColor: [241, 245, 249] } },
            { content: 'CAPS', styles: { halign: 'right', textColor: [67, 56, 202], fillColor: [241, 245, 249] } },
            { content: 'BOT', styles: { halign: 'right', textColor: [29, 78, 216], fillColor: [241, 245, 249] } },
            { content: 'CALL', styles: { halign: 'right', textColor: [126, 34, 206], fillColor: [241, 245, 249] } }
          );
        });

        if (includeTotal) {
          headerRow1.push({
            content: 'TOTAL ACUMULADO',
            colSpan: 6,
            styles: {
              halign: 'center',
              valign: 'middle',
              fillColor: [219, 234, 254],
              textColor: [30, 58, 138],
              fontStyle: 'bold',
              fontSize: 8,
            },
          });
          headerRow2.push(
            { content: 'Cant', styles: { halign: 'right', textColor: [15, 23, 42], fillColor: [239, 246, 255] } },
            { content: 'Sin\nTurno', styles: { halign: 'right', textColor: [146, 64, 14], fillColor: [239, 246, 255] } },
            { content: 'Con\nTurno', styles: { halign: 'right', textColor: [6, 95, 70], fillColor: [239, 246, 255] } },
            { content: 'CAPS', styles: { halign: 'right', textColor: [55, 48, 163], fillColor: [239, 246, 255] } },
            { content: 'BOT', styles: { halign: 'right', textColor: [30, 64, 175], fillColor: [239, 246, 255] } },
            { content: 'CALL', styles: { halign: 'right', textColor: [107, 33, 168], fillColor: [239, 246, 255] } }
          );
        }

        const bodyRows = filteredRows.map((row) => {
          const cells: string[] = [row.name];

          chunkMonths.forEach((m) => {
            const mm = row.byMonth[m];
            const hasData = Boolean(mm && mm.count > 0);
            if (!mm) {
              cells.push('0', '-', '-', '-', '-', '-');
              return;
            }
            cells.push(
              mm.count.toLocaleString('es-AR'),
              hasData ? (viewMode === 'pct' ? mm.pctSinTurno : mm.sinTurno.toLocaleString('es-AR')) : '-',
              hasData ? (viewMode === 'pct' ? mm.pctConTurno : mm.conTurno.toLocaleString('es-AR')) : '-',
              hasData && mm.conTurno > 0 ? (viewMode === 'pct' ? mm.pctCaps : mm.caps.toLocaleString('es-AR')) : '-',
              hasData && mm.conTurno > 0 ? (viewMode === 'pct' ? mm.pctBot : mm.bot.toLocaleString('es-AR')) : '-',
              hasData && mm.conTurno > 0 ? (viewMode === 'pct' ? mm.pctCall : mm.call.toLocaleString('es-AR')) : '-'
            );
          });

          if (includeTotal) {
            cells.push(
              row.totalCount.toLocaleString('es-AR'),
              viewMode === 'pct' ? row.totalPctSinTurno : row.totalSinTurno.toLocaleString('es-AR'),
              viewMode === 'pct' ? row.totalPctConTurno : row.totalConTurno.toLocaleString('es-AR'),
              viewMode === 'pct' ? row.totalPctCaps : row.totalCaps.toLocaleString('es-AR'),
              viewMode === 'pct' ? row.totalPctBot : row.totalBot.toLocaleString('es-AR'),
              viewMode === 'pct' ? row.totalPctCall : row.totalCall.toLocaleString('es-AR')
            );
          }

          return cells;
        });

        const footRow: string[] = [];
        if (totals) {
          footRow.push('TOTAL');
          chunkMonths.forEach((m) => {
            const tm = totals.byMonth[m];
            if (!tm) {
              footRow.push('0', '0%', '0%', '0%', '0%', '0%');
              return;
            }
            footRow.push(
              tm.count.toLocaleString('es-AR'),
              viewMode === 'pct' ? tm.pctSinTurno : tm.sinTurno.toLocaleString('es-AR'),
              viewMode === 'pct' ? tm.pctConTurno : tm.conTurno.toLocaleString('es-AR'),
              viewMode === 'pct' ? tm.pctCaps : tm.caps.toLocaleString('es-AR'),
              viewMode === 'pct' ? tm.pctBot : tm.bot.toLocaleString('es-AR'),
              viewMode === 'pct' ? tm.pctCall : tm.call.toLocaleString('es-AR')
            );
          });
          if (includeTotal) {
            footRow.push(
              totals.totalCount.toLocaleString('es-AR'),
              viewMode === 'pct' ? totals.totalPctSinTurno : totals.totalSinTurno.toLocaleString('es-AR'),
              viewMode === 'pct' ? totals.totalPctConTurno : totals.totalConTurno.toLocaleString('es-AR'),
              viewMode === 'pct' ? totals.totalPctCaps : totals.totalCaps.toLocaleString('es-AR'),
              viewMode === 'pct' ? totals.totalPctBot : totals.totalBot.toLocaleString('es-AR'),
              viewMode === 'pct' ? totals.totalPctCall : totals.totalCall.toLocaleString('es-AR')
            );
          }
        }

        const columnStyles: Record<number, any> = {
          0: {
            cellWidth: dimColWidth,
            halign: 'left',
            fontStyle: 'bold',
            textColor: [30, 41, 59],
          },
        };
        for (let c = 1; c <= totalSubCols; c++) {
          columnStyles[c] = {
            cellWidth: subColWidth,
            halign: 'right',
          };
        }

        const textColorsByOffset: [number, number, number][] = [
          [15, 23, 42],   // Cant
          [180, 83, 9],   // Sin Turno
          [4, 120, 87],   // Con Turno
          [67, 56, 202],  // CAPS
          [29, 78, 216],  // BOT
          [126, 34, 206], // CALL
        ];

        const totalGroupStartCol = includeTotal ? 1 + chunkMonths.length * 6 : Infinity;

        autoTable(doc, {
          startY: 20,
          margin: { top: 20, right: marginX, bottom: 12, left: marginX },
          tableWidth: usableWidth,
          head: [headerRow1, headerRow2],
          body: bodyRows,
          foot: footRow.length > 0 ? [footRow] : undefined,
          showFoot: 'lastPage',
          theme: 'grid',
          styles: {
            fontSize: totalSubCols >= 18 ? 6.5 : 7.5,
            cellPadding: { top: 1.4, right: 1.2, bottom: 1.4, left: 1.2 },
            lineColor: [226, 232, 240],
            lineWidth: 0.15,
            valign: 'middle',
            overflow: 'linebreak',
          },
          headStyles: {
            fontSize: 6.5,
            fontStyle: 'bold',
            lineColor: [148, 163, 184],
            lineWidth: 0.2,
            cellPadding: { top: 1.5, right: 1.0, bottom: 1.5, left: 1.0 },
          },
          footStyles: {
            fillColor: [226, 232, 240],
            textColor: [15, 23, 42],
            fontStyle: 'bold',
            fontSize: totalSubCols >= 18 ? 6.5 : 7.5,
            lineColor: [148, 163, 184],
            lineWidth: 0.25,
          },
          alternateRowStyles: {
            fillColor: [248, 250, 252],
          },
          columnStyles,
          didDrawPage: () => {
            drawHeader(rangeLabel);
          },
          didParseCell: (hookData) => {
            const colIdx = hookData.column.index;
            if (colIdx === 0) return;

            const offset = (colIdx - 1) % 6;

            if (hookData.section === 'body') {
              const rawVal = String(hookData.cell.raw ?? '');
              if (colIdx >= totalGroupStartCol) {
                hookData.cell.styles.fillColor = hookData.row.index % 2 === 1 ? [226, 238, 255] : [239, 246, 255];
              }
              if (rawVal === '-') {
                hookData.cell.styles.textColor = [148, 163, 184];
              } else {
                hookData.cell.styles.textColor = textColorsByOffset[offset];
                if (offset === 0) {
                  hookData.cell.styles.fontStyle = 'bold';
                }
              }
            } else if (hookData.section === 'foot') {
              if (colIdx >= totalGroupStartCol) {
                hookData.cell.styles.fillColor = [219, 234, 254];
              }
              hookData.cell.styles.textColor = textColorsByOffset[offset];
            }
          },
          didDrawCell: (hookData) => {
            const colIdx = hookData.column.index;
            const isGroupBoundary = colIdx === 0 || (colIdx > 0 && colIdx % 6 === 0);
            if (isGroupBoundary && hookData.section !== 'head') {
              doc.setDrawColor(148, 163, 184);
              doc.setLineWidth(0.35);
              doc.line(
                hookData.cell.x + hookData.cell.width,
                hookData.cell.y,
                hookData.cell.x + hookData.cell.width,
                hookData.cell.y + hookData.cell.height
              );
            } else if (colIdx === 0 && hookData.section === 'head') {
              doc.setDrawColor(100, 116, 139);
              doc.setLineWidth(0.35);
              doc.line(
                hookData.cell.x + hookData.cell.width,
                hookData.cell.y,
                hookData.cell.x + hookData.cell.width,
                hookData.cell.y + hookData.cell.height
              );
            }
          },
        });
      };

      let needsSeparateTotalPage = false;

      chunks.forEach((chunk, idx) => {
        const isFirst = idx === 0;
        const isLast = idx === chunks.length - 1;

        if (isLast && months.length > 1 && chunk.length < MONTHS_PER_PAGE) {
          // Si la última página tiene 1 o 2 meses, el Total Acumulado entra cómodo junto a ellos (máx. 18 subcolumnas)
          renderTablePage(chunk, true, isFirst);
        } else {
          renderTablePage(chunk, false, isFirst);
          if (isLast && months.length > 1 && chunk.length === MONTHS_PER_PAGE) {
            needsSeparateTotalPage = true;
          }
        }
      });

      if (needsSeparateTotalPage) {
        renderTablePage([], true, false);
      }

      // Numeración de páginas exacta al pie
      const totalPages = doc.getNumberOfPages();
      for (let p = 1; p <= totalPages; p++) {
        doc.setPage(p);
        doc.setFont('helvetica', 'normal');
        doc.setFontSize(7.5);
        doc.setTextColor(100, 116, 139);
        doc.text(
          `Página ${p} de ${totalPages}`,
          pageWidth - marginX,
          pageHeight - 5,
          { align: 'right' }
        );
      }

      doc.save(`${exportFilename}.pdf`);
    } catch (error) {
      console.error('Error generating Turnos Mensuales PDF:', error);
    } finally {
      setIsExportingPdf(false);
    }
  };

  return (
    <div
      ref={tableRef}
      className={cn(
        "bg-white border border-slate-200 rounded shadow-xs mb-2 transition-all",
        isPrinting ? "h-auto overflow-visible block" : (isCollapsed ? "h-auto" : "flex flex-col h-64 overflow-hidden")
      )}
    >
      {/* Header del Card */}
      <div className="bg-slate-50 px-3 py-1.5 border-b border-slate-200 flex flex-wrap justify-between items-center gap-2 shrink-0">
        <div className="flex items-center gap-2">
          {!isPrinting && (
            <button
              onClick={() => setIsCollapsed(!isCollapsed)}
              className="text-slate-500 hover:text-slate-800 p-0.5 rounded transition-colors cursor-pointer"
              title={isCollapsed ? "Expandir tabla" : "Minimizar tabla"}
            >
              {isCollapsed ? <ChevronDown className="w-3.5 h-3.5" /> : <ChevronUp className="w-3.5 h-3.5" />}
            </button>
          )}
          <h3 className="font-bold uppercase text-[11px] text-slate-700 tracking-tight flex items-center gap-1.5">
            {title}
          </h3>
          <span className="text-[9px] font-semibold text-slate-500 bg-slate-200 px-2 py-0.5 rounded-full">
            {filteredRows.length} {col1Label}
          </span>
          <span className="text-[9px] font-medium text-slate-400 hidden sm:inline">
            ({months.join(' • ')})
          </span>
        </div>

        <div className="flex items-center gap-2">
          {/* Selector de modo (% o valores numéricos) */}
          {!isCollapsed && (
            <div className="flex items-center bg-slate-200 rounded p-0.5 text-[9px] font-bold">
              <button
                onClick={() => setViewMode('pct')}
                className={cn(
                  "px-2 py-0.5 rounded transition-all flex items-center gap-0.5 cursor-pointer",
                  viewMode === 'pct' ? "bg-white text-blue-700 shadow-xs" : "text-slate-600 hover:text-slate-900"
                )}
                title="Mostrar canales y tipos en porcentajes"
              >
                <Percent className="w-2.5 h-2.5" /> %
              </button>
              <button
                onClick={() => setViewMode('raw')}
                className={cn(
                  "px-2 py-0.5 rounded transition-all flex items-center gap-0.5 cursor-pointer",
                  viewMode === 'raw' ? "bg-white text-blue-700 shadow-xs" : "text-slate-600 hover:text-slate-900"
                )}
                title="Mostrar cantidades absolutas"
              >
                <Hash className="w-2.5 h-2.5" /> Cant
              </button>
            </div>
          )}

          {/* Buscador */}
          {!isPrinting && !isCollapsed && (
            <div className="relative flex items-center">
              <Search className="w-3 h-3 text-slate-400 absolute left-2 pointer-events-none" />
              <input
                type="text"
                placeholder={`Buscar ${col1Label}...`}
                value={searchTerm}
                onChange={e => setSearchTerm(e.target.value)}
                className="text-[10px] pl-6 pr-2 py-0.5 bg-white border border-slate-300 rounded text-slate-700 placeholder:text-slate-400 focus:outline-none focus:ring-1 focus:ring-blue-500 w-28 sm:w-36"
              />
            </div>
          )}

          {/* Botones de Descarga */}
          {!isPrinting && (
            <div className="flex items-center gap-1">
              <DownloadExcelButton
                data={excelData}
                filename={exportFilename}
                sheetName={exportSheetName}
              />
              <button
                onClick={handleExportPdf}
                disabled={isExportingPdf}
                className="p-1 hover:bg-slate-200 rounded text-slate-400 hover:text-slate-600 transition-colors cursor-pointer disabled:opacity-50"
                title="Descargar PDF (3 meses por página)"
              >
                <Download size={14} />
              </button>
            </div>
          )}
        </div>
      </div>

      {/* Contenedor de la Tabla */}
      {!isCollapsed && (
        <div className={cn(
          "bg-white relative",
          isPrinting ? "w-full overflow-visible h-auto block" : "flex-1 overflow-auto custom-scrollbar"
        )}>
          <table className="w-full text-[10px] text-left border-collapse">
            {/* Encabezado Fila 1: Grupos de Meses */}
            <thead className="sticky top-0 bg-slate-100 z-10 shadow-xs">
              <tr className="border-b border-slate-300">
                <th
                  rowSpan={2}
                  className="px-2 py-1.5 font-bold text-slate-700 border-r border-slate-300 bg-slate-200 sticky left-0 z-20 min-w-[130px] uppercase tracking-wider text-[10px]"
                >
                  {col1Label}
                </th>
                {months.map(m => (
                  <th
                    key={m}
                    colSpan={6}
                    className="px-2 py-1 font-bold text-slate-800 text-center uppercase tracking-tight border-r border-slate-300 bg-slate-200/95 text-[10px]"
                  >
                    {m}
                  </th>
                ))}
                {months.length > 1 && (
                  <th
                    colSpan={6}
                    className="px-2 py-1 font-bold text-blue-900 text-center uppercase tracking-tight bg-blue-100/95 border-l border-blue-200 text-[10px]"
                  >
                    TOTAL ACUMULADO
                  </th>
                )}
              </tr>

              {/* Encabezado Fila 2: Subcolumnas en el orden exacto solicitado: Cant, Sin Turno, Con Turno, CAPS, BOT, CALL */}
              <tr className="border-b border-slate-300 bg-slate-100 text-[9px]">
                {months.map(m => (
                  <React.Fragment key={`${m}-sub`}>
                    <th className="px-1.5 py-1 font-bold text-slate-800 text-right w-12" title="Cantidad total de atenciones del mes">
                      Cant
                    </th>
                    <th className="px-1.5 py-1 font-bold text-amber-700 text-right w-12" title="Sin Turno">
                      Sin Turno
                    </th>
                    <th className="px-1.5 py-1 font-bold text-emerald-700 text-right w-12" title="Con Turno">
                      Con Turno
                    </th>
                    <th className="px-1.5 py-1 font-bold text-indigo-700 text-right w-11" title="Canal CAPS (% sobre Con Turno)">
                      CAPS
                    </th>
                    <th className="px-1.5 py-1 font-bold text-blue-700 text-right w-11" title="Canal BOT (% sobre Con Turno)">
                      BOT
                    </th>
                    <th className="px-1.5 py-1 font-bold text-purple-700 text-right border-r border-slate-300 w-11" title="Canal CALL (% sobre Con Turno)">
                      CALL
                    </th>
                  </React.Fragment>
                ))}

                {months.length > 1 && (
                  <>
                    <th className="px-1.5 py-1 font-bold text-slate-900 text-right bg-blue-50/80 w-12" title="Total general de atenciones">
                      Cant
                    </th>
                    <th className="px-1.5 py-1 font-bold text-amber-800 text-right bg-blue-50/80 w-12" title="Total Sin Turno">
                      Sin Turno
                    </th>
                    <th className="px-1.5 py-1 font-bold text-emerald-800 text-right bg-blue-50/80 w-12" title="Total Con Turno">
                      Con Turno
                    </th>
                    <th className="px-1.5 py-1 font-bold text-indigo-800 text-right bg-blue-50/80 w-11" title="Canal CAPS total">
                      CAPS
                    </th>
                    <th className="px-1.5 py-1 font-bold text-blue-800 text-right bg-blue-50/80 w-11" title="Canal BOT total">
                      BOT
                    </th>
                    <th className="px-1.5 py-1 font-bold text-purple-800 text-right bg-blue-50/80 w-11" title="Canal CALL total">
                      CALL
                    </th>
                  </>
                )}
              </tr>
            </thead>

            {/* Cuerpo de la Tabla */}
            <tbody className="divide-y divide-slate-100">
              {filteredRows.map((row, i) => (
                <tr
                  key={row.name}
                  className={cn(
                    "hover:bg-blue-50/50 transition-colors",
                    i % 2 === 1 ? "bg-slate-50/40" : "bg-white"
                  )}
                >
                  {/* Nombre de la dimensión */}
                  <td
                    className={cn(
                      "px-2 py-1 text-slate-800 font-medium border-r border-slate-200 sticky left-0 bg-inherit z-10",
                      isPrinting ? "whitespace-normal break-words" : "truncate max-w-[150px]",
                      setFilters && "cursor-pointer hover:text-blue-600 hover:font-bold"
                    )}
                    onDoubleClick={() => setFilters?.(prev => ({ ...prev, [dimensionKey]: [row.name] }))}
                    title={`${row.name} (Doble clic para filtrar)`}
                  >
                    {row.name}
                  </td>

                  {/* Columnas por Mes en el orden solicitado: Cant, Sin Turno, Con Turno, CAPS, BOT, CALL */}
                  {months.map(m => {
                    const mm = row.byMonth[m] || { 
                      count: 0, 
                      sinTurno: 0, 
                      conTurno: 0, 
                      pctSinTurno: '0%', 
                      pctConTurno: '0%', 
                      bot: 0, 
                      call: 0, 
                      caps: 0, 
                      pctCaps: '0%', 
                      pctBot: '0%', 
                      pctCall: '0%' 
                    };
                    const hasData = mm.count > 0;
                    return (
                      <React.Fragment key={`${row.name}-${m}`}>
                        {/* 1. Cant */}
                        <td className="px-1.5 py-1 text-right font-mono font-bold text-slate-800">
                          {mm.count.toLocaleString('es-AR')}
                        </td>

                        {/* 2. Sin Turno */}
                        <td
                          className={cn(
                            "px-1.5 py-1 text-right font-mono font-medium",
                            hasData && mm.sinTurno > 0 ? "text-amber-700" : "text-slate-300"
                          )}
                          title={`Sin Turno: ${mm.sinTurno.toLocaleString('es-AR')} (${mm.pctSinTurno} sobre total)`}
                        >
                          {hasData ? (viewMode === 'pct' ? mm.pctSinTurno : mm.sinTurno.toLocaleString('es-AR')) : '-'}
                        </td>

                        {/* 3. Con Turno */}
                        <td
                          className={cn(
                            "px-1.5 py-1 text-right font-mono font-medium",
                            hasData && mm.conTurno > 0 ? "text-emerald-700" : "text-slate-300"
                          )}
                          title={`Con Turno: ${mm.conTurno.toLocaleString('es-AR')} (${mm.pctConTurno} sobre total)`}
                        >
                          {hasData ? (viewMode === 'pct' ? mm.pctConTurno : mm.conTurno.toLocaleString('es-AR')) : '-'}
                        </td>

                        {/* 4. CAPS */}
                        <td
                          className={cn(
                            "px-1.5 py-1 text-right font-mono font-medium",
                            hasData && mm.conTurno > 0 ? "text-indigo-700" : "text-slate-300"
                          )}
                          title={`Canal CAPS: ${mm.caps.toLocaleString('es-AR')} de ${mm.conTurno.toLocaleString('es-AR')} con turno`}
                        >
                          {hasData && mm.conTurno > 0 ? (viewMode === 'pct' ? mm.pctCaps : mm.caps.toLocaleString('es-AR')) : '-'}
                        </td>

                        {/* 5. BOT */}
                        <td
                          className={cn(
                            "px-1.5 py-1 text-right font-mono font-medium",
                            hasData && mm.conTurno > 0 ? "text-blue-700" : "text-slate-300"
                          )}
                          title={`Canal BOT: ${mm.bot.toLocaleString('es-AR')} de ${mm.conTurno.toLocaleString('es-AR')} con turno`}
                        >
                          {hasData && mm.conTurno > 0 ? (viewMode === 'pct' ? mm.pctBot : mm.bot.toLocaleString('es-AR')) : '-'}
                        </td>

                        {/* 6. CALL */}
                        <td
                          className={cn(
                            "px-1.5 py-1 text-right font-mono font-medium border-r border-slate-200",
                            hasData && mm.conTurno > 0 ? "text-purple-700" : "text-slate-300"
                          )}
                          title={`Canal CALL: ${mm.call.toLocaleString('es-AR')} de ${mm.conTurno.toLocaleString('es-AR')} con turno`}
                        >
                          {hasData && mm.conTurno > 0 ? (viewMode === 'pct' ? mm.pctCall : mm.call.toLocaleString('es-AR')) : '-'}
                        </td>
                      </React.Fragment>
                    );
                  })}

                  {/* Columnas de Total Acumulado */}
                  {months.length > 1 && (
                    <>
                      <td className="px-1.5 py-1 text-right font-mono font-bold text-slate-900 bg-blue-50/50">
                        {row.totalCount.toLocaleString('es-AR')}
                      </td>
                      <td 
                        className="px-1.5 py-1 text-right font-mono font-semibold text-amber-800 bg-blue-50/30"
                        title={`Total Sin Turno: ${row.totalSinTurno.toLocaleString('es-AR')} (${row.totalPctSinTurno})`}
                      >
                        {viewMode === 'pct' ? row.totalPctSinTurno : row.totalSinTurno.toLocaleString('es-AR')}
                      </td>
                      <td 
                        className="px-1.5 py-1 text-right font-mono font-semibold text-emerald-800 bg-blue-50/30"
                        title={`Total Con Turno: ${row.totalConTurno.toLocaleString('es-AR')} (${row.totalPctConTurno})`}
                      >
                        {viewMode === 'pct' ? row.totalPctConTurno : row.totalConTurno.toLocaleString('es-AR')}
                      </td>
                      <td 
                        className="px-1.5 py-1 text-right font-mono font-semibold text-indigo-800 bg-blue-50/30"
                        title={`Total Canal CAPS: ${row.totalCaps.toLocaleString('es-AR')}`}
                      >
                        {viewMode === 'pct' ? row.totalPctCaps : row.totalCaps.toLocaleString('es-AR')}
                      </td>
                      <td 
                        className="px-1.5 py-1 text-right font-mono font-semibold text-blue-800 bg-blue-50/30"
                        title={`Total Canal BOT: ${row.totalBot.toLocaleString('es-AR')}`}
                      >
                        {viewMode === 'pct' ? row.totalPctBot : row.totalBot.toLocaleString('es-AR')}
                      </td>
                      <td 
                        className="px-1.5 py-1 text-right font-mono font-semibold text-purple-800 bg-blue-50/30"
                        title={`Total Canal CALL: ${row.totalCall.toLocaleString('es-AR')}`}
                      >
                        {viewMode === 'pct' ? row.totalPctCall : row.totalCall.toLocaleString('es-AR')}
                      </td>
                    </>
                  )}
                </tr>
              ))}
            </tbody>

            {/* Fila de Totales en el Pie de la Tabla */}
            {totals && (
              <tfoot className="sticky bottom-0 bg-slate-200 border-t-2 border-slate-300 font-bold z-10 shadow-xs">
                <tr>
                  <td className="px-2 py-1.5 text-slate-900 uppercase font-bold border-r border-slate-300 sticky left-0 bg-slate-200 z-20">
                    TOTAL
                  </td>
                  {months.map(m => {
                    const tm = totals.byMonth[m];
                    return (
                      <React.Fragment key={`tot-${m}`}>
                        {/* Cant */}
                        <td className="px-1.5 py-1 text-right font-mono text-slate-900 font-extrabold">
                          {tm.count.toLocaleString('es-AR')}
                        </td>
                        {/* Sin Turno */}
                        <td className="px-1.5 py-1 text-right font-mono text-amber-900 font-bold" title="Sin Turno global del mes">
                          {viewMode === 'pct' ? tm.pctSinTurno : tm.sinTurno.toLocaleString('es-AR')}
                        </td>
                        {/* Con Turno */}
                        <td className="px-1.5 py-1 text-right font-mono text-emerald-900 font-bold" title="Con Turno global del mes">
                          {viewMode === 'pct' ? tm.pctConTurno : tm.conTurno.toLocaleString('es-AR')}
                        </td>
                        {/* CAPS */}
                        <td className="px-1.5 py-1 text-right font-mono text-indigo-900 font-bold" title="Canal CAPS global del mes">
                          {viewMode === 'pct' ? tm.pctCaps : tm.caps.toLocaleString('es-AR')}
                        </td>
                        {/* BOT */}
                        <td className="px-1.5 py-1 text-right font-mono text-blue-900 font-bold" title="Canal BOT global del mes">
                          {viewMode === 'pct' ? tm.pctBot : tm.bot.toLocaleString('es-AR')}
                        </td>
                        {/* CALL */}
                        <td className="px-1.5 py-1 text-right font-mono text-purple-900 font-bold border-r border-slate-300" title="Canal CALL global del mes">
                          {viewMode === 'pct' ? tm.pctCall : tm.call.toLocaleString('es-AR')}
                        </td>
                      </React.Fragment>
                    );
                  })}

                  {months.length > 1 && (
                    <>
                      <td className="px-1.5 py-1 text-right font-mono text-slate-950 font-extrabold bg-blue-100">
                        {totals.totalCount.toLocaleString('es-AR')}
                      </td>
                      <td className="px-1.5 py-1 text-right font-mono text-amber-950 font-bold bg-blue-100">
                        {viewMode === 'pct' ? totals.totalPctSinTurno : totals.totalSinTurno.toLocaleString('es-AR')}
                      </td>
                      <td className="px-1.5 py-1 text-right font-mono text-emerald-950 font-bold bg-blue-100">
                        {viewMode === 'pct' ? totals.totalPctConTurno : totals.totalConTurno.toLocaleString('es-AR')}
                      </td>
                      <td className="px-1.5 py-1 text-right font-mono text-indigo-950 font-bold bg-blue-100">
                        {viewMode === 'pct' ? totals.totalPctCaps : totals.totalCaps.toLocaleString('es-AR')}
                      </td>
                      <td className="px-1.5 py-1 text-right font-mono text-blue-950 font-bold bg-blue-100">
                        {viewMode === 'pct' ? totals.totalPctBot : totals.totalBot.toLocaleString('es-AR')}
                      </td>
                      <td className="px-1.5 py-1 text-right font-mono text-purple-950 font-bold bg-blue-100">
                        {viewMode === 'pct' ? totals.totalPctCall : totals.totalCall.toLocaleString('es-AR')}
                      </td>
                    </>
                  )}
                </tr>
              </tfoot>
            )}
          </table>
        </div>
      )}
    </div>
  );
}
