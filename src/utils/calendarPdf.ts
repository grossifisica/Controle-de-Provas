import {jsPDF} from 'jspdf';
import {ExamRecord, ExamTypeCatalogEntry, PrintConfig} from '../types/exam';
import {resolveTipoSigla} from './xlsParser';

interface GenerateCalendarPdfParams {
  currentMonthDate: Date;
  exams: ExamRecord[];
  examTypesCatalog: ExamTypeCatalogEntry[];
  printConfig: PrintConfig;
}

const WEEKDAYS = ['Dom', 'Seg', 'Ter', 'Qua', 'Qui', 'Sex', 'Sáb'];

function toIsoDate(year: number, monthIndex: number, day: number): string {
  const m = String(monthIndex + 1).padStart(2, '0');
  const d = String(day).padStart(2, '0');
  return `${year}-${m}-${d}`;
}

function buildCalendarWeeks(year: number, month: number) {
  const firstDayOfMonth = new Date(year, month, 1);
  const startWeekday = firstDayOfMonth.getDay();
  const daysInMonth = new Date(year, month + 1, 0).getDate();
  const daysInPrevMonth = new Date(year, month, 0).getDate();

  const cells: Array<{iso: string; dayNumber: number; isCurrentMonth: boolean}> = [];

  for (let i = startWeekday - 1; i >= 0; i--) {
    const dayNumber = daysInPrevMonth - i;
    const prevDate = new Date(year, month - 1, dayNumber);
    cells.push({
      iso: toIsoDate(prevDate.getFullYear(), prevDate.getMonth(), dayNumber),
      dayNumber,
      isCurrentMonth: false,
    });
  }

  for (let day = 1; day <= daysInMonth; day++) {
    cells.push({
      iso: toIsoDate(year, month, day),
      dayNumber: day,
      isCurrentMonth: true,
    });
  }

  const totalCells = Math.ceil(cells.length / 7) * 7;
  const remaining = totalCells - cells.length;
  for (let day = 1; day <= remaining; day++) {
    const nextDate = new Date(year, month + 1, day);
    cells.push({
      iso: toIsoDate(nextDate.getFullYear(), nextDate.getMonth(), day),
      dayNumber: day,
      isCurrentMonth: false,
    });
  }

  const weeks: Array<typeof cells> = [];
  for (let i = 0; i < cells.length; i += 7) {
    weeks.push(cells.slice(i, i + 7));
  }
  return weeks;
}

function fitTextSingleLine(doc: jsPDF, text: string, maxWidth: number): string {
  const clean = text.trim();
  if (!clean) return '';
  if (doc.getTextWidth(clean) <= maxWidth) return clean;
  const ellipsis = '...';
  let end = clean.length;
  while (end > 1 && doc.getTextWidth(clean.slice(0, end) + ellipsis) > maxWidth) {
    end -= 1;
  }
  return clean.slice(0, end).trimEnd() + ellipsis;
}

export function generateCalendarPdf({
  currentMonthDate,
  exams,
  examTypesCatalog,
  printConfig,
}: GenerateCalendarPdfParams): void {
  const year = currentMonthDate.getFullYear();
  const month = currentMonthDate.getMonth();
  const weeks = buildCalendarWeeks(year, month);

  const examsByDate = new Map<string, ExamRecord[]>();
  for (const exam of exams) {
    if (!exam.dataProva) continue;
    const list = examsByDate.get(exam.dataProva) ?? [];
    list.push(exam);
    examsByDate.set(exam.dataProva, list);
  }

  const rawMonthLabel = new Date(year, month, 1).toLocaleDateString('pt-BR', {
    month: 'long',
    year: 'numeric',
  });
  const monthTitle = rawMonthLabel.charAt(0).toUpperCase() + rawMonthLabel.slice(1);

  const doc = new jsPDF({
    orientation: 'landscape',
    unit: 'mm',
    format: 'a4',
  });

  const pageWidth = doc.internal.pageSize.getWidth(); // 297mm
  const pageHeight = doc.internal.pageSize.getHeight(); // 210mm
  const marginX = 10;
  const marginTop = 11;
  const marginBottom = 10;
  const usableWidth = pageWidth - marginX * 2; // 277mm

  const colegioText = printConfig.colegio.trim();
  const trimestreText = printConfig.trimestre.trim();
  const observacaoText = printConfig.observacao.trim();

  // Strictly monochrome header
  doc.setTextColor(0, 0, 0);
  doc.setDrawColor(0, 0, 0);

  let cursorY = marginTop;

  // Top-right: Month / Year
  doc.setFont('helvetica', 'bold');
  doc.setFontSize(12);
  doc.text(monthTitle, pageWidth - marginX, cursorY + 4.5, {align: 'right'});

  // Top-left: School name (Col A) and Trimestre (Col B)
  if (colegioText) {
    doc.setFont('helvetica', 'bold');
    doc.setFontSize(13);
    const maxSchoolWidth = usableWidth - 65;
    const schoolLines = doc.splitTextToSize(colegioText, maxSchoolWidth) as string[];
    doc.text(schoolLines, marginX, cursorY + 4.5);
    cursorY += 4.5 + (schoolLines.length - 1) * 5.2 + 1.5;
  } else {
    cursorY += 4.5;
  }

  if (trimestreText) {
    doc.setFont('helvetica', 'normal');
    doc.setFontSize(10);
    doc.text(trimestreText, marginX, cursorY + 3.8);
    cursorY += 5.2;
  }

  if (observacaoText) {
    doc.setFont('helvetica', 'normal');
    doc.setFontSize(9);
    const obsLines = doc.splitTextToSize(observacaoText, usableWidth) as string[];
    doc.text(obsLines, marginX, cursorY + 3.5);
    cursorY += 3.5 + (obsLines.length - 1) * 4.2 + 2;
  } else {
    cursorY += 2;
  }

  // Subtle black divider above calendar
  doc.setLineWidth(0.35);
  doc.line(marginX, cursorY, pageWidth - marginX, cursorY);
  cursorY += 2.5;

  const colWidth = usableWidth / 7;
  const weekdayHeaderHeight = 7;

  const drawWeekdayHeader = (startY: number) => {
    doc.setDrawColor(0, 0, 0);
    doc.setLineWidth(0.3);
    doc.setFont('helvetica', 'bold');
    doc.setFontSize(8.5);
    doc.setTextColor(0, 0, 0);

    for (let c = 0; c < 7; c++) {
      const x = marginX + c * colWidth;
      doc.rect(x, startY, colWidth, weekdayHeaderHeight);
      doc.text(WEEKDAYS[c], x + colWidth / 2, startY + 4.8, {align: 'center'});
    }
  };

  // Compute needed height per week based on max number of exams in a day of that week
  const weekMaxExams = weeks.map((week) =>
    Math.max(0, ...week.map((cell) => (examsByDate.get(cell.iso) ?? []).length))
  );

  const availableGridHeight = pageHeight - marginBottom - (cursorY + weekdayHeaderHeight);
  const equalWeekHeight = availableGridHeight / weeks.length;

  const dayHeaderSpace = 5.2;
  const cellBottomPad = 1.4;
  const itemHeight = 6.6;
  const itemGap = 0.9;

  // Check if equal distribution already fits all exams cleanly; otherwise distribute proportionally
  const minNeededPerWeek = weekMaxExams.map((count) =>
    count === 0 ? 16 : dayHeaderSpace + count * (itemHeight + itemGap) + cellBottomPad
  );
  const totalMinNeeded = minNeededPerWeek.reduce((acc, h) => acc + h, 0);

  let weekHeights: number[];
  if (minNeededPerWeek.every((h) => h <= equalWeekHeight)) {
    weekHeights = weeks.map(() => equalWeekHeight);
  } else if (totalMinNeeded <= availableGridHeight) {
    const extraSpace = availableGridHeight - totalMinNeeded;
    const extraPerWeek = extraSpace / weeks.length;
    weekHeights = minNeededPerWeek.map((h) => h + extraPerWeek);
  } else {
    weekHeights = minNeededPerWeek;
  }

  drawWeekdayHeader(cursorY);
  let rowY = cursorY + weekdayHeaderHeight;

  weeks.forEach((week, weekIdx) => {
    const rowHeight = weekHeights[weekIdx];

    // If this week does not fit on the current page, start a new page with weekday headers
    if (rowY + rowHeight > pageHeight - marginBottom + 0.1 && weekIdx > 0) {
      doc.addPage();
      rowY = marginTop;
      drawWeekdayHeader(rowY);
      rowY += weekdayHeaderHeight;
    }

    const effectiveRowHeight = Math.min(rowHeight, pageHeight - marginBottom - rowY);

    for (let c = 0; c < 7; c++) {
      const cell = week[c];
      const x = marginX + c * colWidth;

      doc.setDrawColor(0, 0, 0);
      doc.setLineWidth(0.25);
      doc.rect(x, rowY, colWidth, effectiveRowHeight);

      // Day number (black for current month, medium gray for adjacent months)
      doc.setFont('helvetica', cell.isCurrentMonth ? 'bold' : 'normal');
      doc.setFontSize(8);
      if (cell.isCurrentMonth) {
        doc.setTextColor(0, 0, 0);
      } else {
        doc.setTextColor(135, 135, 135);
      }
      doc.text(String(cell.dayNumber), x + 1.8, rowY + 4);

      const dayExams = examsByDate.get(cell.iso) ?? [];
      if (dayExams.length === 0) continue;

      const usableCellHeight = effectiveRowHeight - dayHeaderSpace - cellBottomPad;
      const perItemStep = Math.min(
        itemHeight + itemGap,
        usableCellHeight / dayExams.length
      );
      const boxHeight = Math.max(4.4, perItemStep - 0.7);
      const compact = boxHeight < 5.6;

      let itemY = rowY + dayHeaderSpace;
      const innerPadX = 1.4;
      const boxWidth = colWidth - innerPadX * 2;
      const textMaxWidth = boxWidth - 2;

      for (const exam of dayExams) {
        if (itemY + boxHeight > rowY + effectiveRowHeight - 0.5) {
          break;
        }

        // Monochrome exam box (white background, thin dark gray/black border, black text)
        doc.setDrawColor(70, 70, 70);
        doc.setLineWidth(0.2);
        doc.rect(x + innerPadX, itemY, boxWidth, boxHeight);

        const tipoSigla = resolveTipoSigla(exam.tipoProva, examTypesCatalog);
        const line1Raw = `${exam.serie} · ${tipoSigla}`;
        const line2Raw = exam.disciplina;

        doc.setTextColor(0, 0, 0);
        if (compact) {
          doc.setFont('helvetica', 'bold');
          doc.setFontSize(6);
          const singleLine = fitTextSingleLine(doc, `${line1Raw} — ${line2Raw}`, textMaxWidth);
          doc.text(singleLine, x + innerPadX + 1, itemY + boxHeight / 2 + 1);
        } else {
          doc.setFont('helvetica', 'bold');
          doc.setFontSize(6.6);
          const line1 = fitTextSingleLine(doc, line1Raw, textMaxWidth);
          doc.text(line1, x + innerPadX + 1, itemY + 2.6);

          doc.setFont('helvetica', 'normal');
          doc.setFontSize(6.2);
          const line2 = fitTextSingleLine(doc, line2Raw, textMaxWidth);
          doc.text(line2, x + innerPadX + 1, itemY + 5.2);
        }

        itemY += perItemStep;
      }
    }

    rowY += effectiveRowHeight;
  });

  const monthStr = String(month + 1).padStart(2, '0');
  doc.save(`calendario_provas_${year}-${monthStr}.pdf`);
}
