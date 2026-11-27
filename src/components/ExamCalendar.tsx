import React, {useMemo, useState} from 'react';
import {ChevronLeft, ChevronRight, Plus, Printer, X} from 'lucide-react';
import {
  ExamRecord,
  ExamTypeCatalogEntry,
  PrintConfig,
  STATUS_META,
  STATUS_ORDER,
} from '../types/exam';
import {generateCalendarPdf} from '../utils/calendarPdf';
import {formatDatePtBr, getTodayIso, resolveTipoSigla} from '../utils/xlsParser';

interface ExamCalendarProps {
  exams: ExamRecord[];
  examTypesCatalog: ExamTypeCatalogEntry[];
  printConfig: PrintConfig;
  getLatestPrintConfig?: () => PrintConfig;
  currentMonthDate: Date;
  onChangeMonth: (nextMonthDate: Date) => void;
  onSelectExam: (exam: ExamRecord) => void;
  onCreateExamOnDate: (isoDate: string) => void;
  hasLoadedFile: boolean;
  onOpenFileClick: () => void;
}

const WEEKDAYS = ['Dom', 'Seg', 'Ter', 'Qua', 'Qui', 'Sex', 'Sáb'];

const MAX_VISIBLE_PER_DAY = 4;

function toIsoDate(year: number, monthIndex: number, day: number): string {
  const m = String(monthIndex + 1).padStart(2, '0');
  const d = String(day).padStart(2, '0');
  return `${year}-${m}-${d}`;
}

export const ExamCalendar: React.FC<ExamCalendarProps> = ({
  exams,
  examTypesCatalog,
  printConfig,
  getLatestPrintConfig,
  currentMonthDate,
  onChangeMonth,
  onSelectExam,
  onCreateExamOnDate,
  hasLoadedFile,
  onOpenFileClick,
}) => {
  const [expandedDayIso, setExpandedDayIso] = useState<string | null>(null);

  const year = currentMonthDate.getFullYear();
  const month = currentMonthDate.getMonth();
  const todayIso = getTodayIso();

  const monthTitle = useMemo(() => {
    const label = new Date(year, month, 1).toLocaleDateString('pt-BR', {
      month: 'long',
      year: 'numeric',
    });
    return label.charAt(0).toUpperCase() + label.slice(1);
  }, [year, month]);

  const examsByDate = useMemo(() => {
    const map = new Map<string, ExamRecord[]>();
    for (const exam of exams) {
      if (!exam.dataProva) continue;
      const list = map.get(exam.dataProva) ?? [];
      list.push(exam);
      map.set(exam.dataProva, list);
    }
    return map;
  }, [exams]);

  const monthsWithExams = useMemo(() => {
    const counts = new Map<string, {year: number; month: number; count: number; label: string}>();
    for (const exam of exams) {
      if (!exam.dataProva) continue;
      const [yStr, mStr] = exam.dataProva.split('-');
      const y = Number(yStr);
      const m = Number(mStr) - 1;
      if (!Number.isFinite(y) || !Number.isFinite(m)) continue;
      const key = `${y}-${mStr}`;
      const existing = counts.get(key);
      if (existing) {
        existing.count += 1;
      } else {
        const shortMonth = new Date(y, m, 1).toLocaleDateString('pt-BR', {
          month: 'short',
          year: 'numeric',
        });
        counts.set(key, {
          year: y,
          month: m,
          count: 1,
          label: shortMonth.replace('.', ''),
        });
      }
    }
    return Array.from(counts.entries())
      .sort(([a], [b]) => a.localeCompare(b))
      .map(([, v]) => v);
  }, [exams]);

  const calendarDays = useMemo(() => {
    const firstDayOfMonth = new Date(year, month, 1);
    const startWeekday = firstDayOfMonth.getDay();
    const daysInMonth = new Date(year, month + 1, 0).getDate();
    const daysInPrevMonth = new Date(year, month, 0).getDate();

    const cells: Array<{
      iso: string;
      dayNumber: number;
      isCurrentMonth: boolean;
    }> = [];

    for (let i = startWeekday - 1; i >= 0; i--) {
      const dayNumber = daysInPrevMonth - i;
      const prevMonthDate = new Date(year, month - 1, dayNumber);
      cells.push({
        iso: toIsoDate(prevMonthDate.getFullYear(), prevMonthDate.getMonth(), dayNumber),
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
      const nextMonthDate = new Date(year, month + 1, day);
      cells.push({
        iso: toIsoDate(nextMonthDate.getFullYear(), nextMonthDate.getMonth(), day),
        dayNumber: day,
        isCurrentMonth: false,
      });
    }

    return cells;
  }, [year, month]);

  const currentMonthExamCount = useMemo(() => {
    const prefix = `${year}-${String(month + 1).padStart(2, '0')}-`;
    return exams.filter((e) => e.dataProva?.startsWith(prefix)).length;
  }, [exams, year, month]);

  const expandedDayExams = expandedDayIso ? examsByDate.get(expandedDayIso) ?? [] : [];

  return (
    <section
      aria-label="Calendário de provas"
      className="bg-white border border-slate-200 rounded-xl overflow-hidden"
    >
      {/* Calendar toolbar */}
      <div className="px-5 py-4 border-b border-slate-200 flex flex-col lg:flex-row lg:items-center lg:justify-between gap-4">
        <div className="flex flex-wrap items-center gap-4">
          <div className="flex items-center gap-1.5">
            <button
              type="button"
              onClick={() => onChangeMonth(new Date(year, month - 1, 1))}
              aria-label="Mês anterior"
              className="p-2 rounded-lg border border-slate-200 text-slate-700 hover:bg-slate-50 hover:text-slate-900 transition-colors cursor-pointer"
            >
              <ChevronLeft className="w-4 h-4" aria-hidden="true" />
            </button>
            <button
              type="button"
              onClick={() => {
                const now = new Date();
                onChangeMonth(new Date(now.getFullYear(), now.getMonth(), 1));
              }}
              className="px-3 py-1.5 text-xs font-medium rounded-lg border border-slate-200 text-slate-700 hover:bg-slate-50 hover:text-slate-900 transition-colors cursor-pointer whitespace-nowrap shrink-0"
            >
              Hoje
            </button>
            <button
              type="button"
              onClick={() => onChangeMonth(new Date(year, month + 1, 1))}
              aria-label="Próximo mês"
              className="p-2 rounded-lg border border-slate-200 text-slate-700 hover:bg-slate-50 hover:text-slate-900 transition-colors cursor-pointer"
            >
              <ChevronRight className="w-4 h-4" aria-hidden="true" />
            </button>
          </div>

          <div className="flex items-baseline gap-2.5">
            <h2 className="text-lg sm:text-xl font-bold tracking-tight text-slate-900">
              {monthTitle}
            </h2>
            <span className="text-xs text-slate-500 tabular-nums">
              · {currentMonthExamCount} {currentMonthExamCount === 1 ? 'prova' : 'provas'} neste mês
            </span>
          </div>
        </div>

        {/* Status legend + Print PDF button */}
        <div className="flex flex-wrap items-center gap-x-4 gap-y-2 text-xs text-slate-600">
          {STATUS_ORDER.map((code) => {
            const meta = STATUS_META[code];
            return (
              <div key={code} className="inline-flex items-center gap-1.5 whitespace-nowrap">
                <span
                  className={`w-2.5 h-2.5 rounded-sm ${meta.swatchClass}`}
                  aria-hidden="true"
                />
                <span className="text-slate-700">{meta.label}</span>
              </div>
            );
          })}

          <button
            type="button"
            onClick={() =>
              generateCalendarPdf({
                currentMonthDate,
                exams,
                examTypesCatalog,
                printConfig: getLatestPrintConfig ? getLatestPrintConfig() : printConfig,
              })
            }
            className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 hover:text-slate-900 rounded-lg transition-colors cursor-pointer whitespace-nowrap shrink-0"
          >
            <Printer className="w-3.5 h-3.5" aria-hidden="true" />
            Imprimir
          </button>
        </div>
      </div>

      {/* Quick month jump bar when spreadsheet spans multiple months */}
      {monthsWithExams.length > 0 && (
        <div className="px-5 py-2.5 bg-slate-50/70 border-b border-slate-200 flex items-center gap-2 overflow-x-auto">
          <span className="text-xs font-medium text-slate-500 whitespace-nowrap shrink-0 mr-1">
            Meses com provas:
          </span>
          {monthsWithExams.map((m) => {
            const isActive = m.year === year && m.month === month;
            return (
              <button
                key={`${m.year}-${m.month}`}
                type="button"
                onClick={() => onChangeMonth(new Date(m.year, m.month, 1))}
                className={`px-2.5 py-1 text-xs font-medium rounded-md transition-colors cursor-pointer whitespace-nowrap shrink-0 tabular-nums ${
                  isActive
                    ? 'bg-slate-900 text-white'
                    : 'bg-white text-slate-700 border border-slate-200 hover:border-slate-300 hover:text-slate-900'
                }`}
              >
                {m.label} ({m.count})
              </button>
            );
          })}
        </div>
      )}

      {/* Weekday headers */}
      <div className="grid grid-cols-7 border-b border-slate-200 bg-slate-50">
        {WEEKDAYS.map((day) => (
          <div
            key={day}
            className="py-2.5 px-2 sm:px-3 text-xs font-semibold text-slate-600 text-center sm:text-left border-r last:border-r-0 border-slate-200"
          >
            {day}
          </div>
        ))}
      </div>

      {/* Calendar Grid */}
      <div className="grid grid-cols-7">
        {calendarDays.map((cell, idx) => {
          const dayExams = examsByDate.get(cell.iso) ?? [];
          const visibleExams = dayExams.slice(0, MAX_VISIBLE_PER_DAY);
          const hiddenCount = dayExams.length - visibleExams.length;
          const isToday = cell.iso === todayIso;
          const isLastColumn = (idx + 1) % 7 === 0;
          const isLastRow = idx >= calendarDays.length - 7;

          return (
            <div
              key={cell.iso}
              className={`group min-h-[126px] sm:min-h-[144px] p-1.5 sm:p-2 flex flex-col gap-1.5 transition-colors ${
                !isLastColumn ? 'border-r border-slate-200' : ''
              } ${!isLastRow ? 'border-b border-slate-200' : ''} ${
                isToday
                  ? 'bg-blue-50 ring-2 ring-inset ring-blue-500 shadow-[inset_0_0_28px_rgba(37,99,235,0.16)]'
                  : cell.isCurrentMonth
                    ? 'bg-white'
                    : 'bg-slate-50/60'
              }`}
            >
              <div className="flex items-center justify-between px-1">
                <div className="inline-flex items-center gap-1.5">
                  <span
                    className={`text-xs font-semibold tabular-nums inline-flex items-center justify-center ${
                      isToday
                        ? 'w-6 h-6 rounded-md bg-blue-700 text-white'
                        : cell.isCurrentMonth
                          ? 'text-slate-800'
                          : 'text-slate-400'
                    }`}
                  >
                    {cell.dayNumber}
                  </span>
                  {isToday && (
                    <span className="text-[10px] font-bold uppercase tracking-wide text-blue-700">
                      Hoje
                    </span>
                  )}
                </div>

                <div className="flex items-center gap-1">
                  {dayExams.length > 0 && (
                    <span className="text-[11px] text-slate-400 tabular-nums hidden sm:inline">
                      {dayExams.length}
                    </span>
                  )}
                  <button
                    type="button"
                    onClick={() => onCreateExamOnDate(cell.iso)}
                    title={`Adicionar prova em ${formatDatePtBr(cell.iso)}`}
                    aria-label={`Adicionar prova em ${formatDatePtBr(cell.iso)}`}
                    className="w-5 h-5 rounded flex items-center justify-center text-slate-400 hover:text-blue-700 hover:bg-blue-50 opacity-0 group-hover:opacity-100 focus:opacity-100 transition-opacity cursor-pointer"
                  >
                    <Plus className="w-3.5 h-3.5" aria-hidden="true" />
                  </button>
                </div>
              </div>

              <div className="flex flex-col gap-1">
                {visibleExams.map((exam) => {
                  const statusMeta = STATUS_META[exam.situacao];
                  const tipoSigla = resolveTipoSigla(exam.tipoProva, examTypesCatalog);
                  return (
                    <button
                      key={exam.id}
                      type="button"
                      onClick={() => onSelectExam(exam)}
                      title={`${exam.serie} · ${exam.tipoProva} · ${exam.disciplina} (${statusMeta.label})`}
                      className={`w-full text-left rounded-md border px-2 py-1.5 transition-colors cursor-pointer focus-visible:outline-2 focus-visible:outline-offset-1 focus-visible:outline-blue-700 ${statusMeta.surfaceClass} ${statusMeta.borderClass} ${statusMeta.textClass}`}
                    >
                      <div className="text-[11px] font-semibold leading-tight truncate">
                        {exam.serie} · {tipoSigla}
                      </div>
                      <div className="text-[11px] leading-tight truncate opacity-85 mt-0.5">
                        {exam.disciplina}
                      </div>
                    </button>
                  );
                })}

                {hiddenCount > 0 && (
                  <button
                    type="button"
                    onClick={() => setExpandedDayIso(cell.iso)}
                    className="w-full text-left px-2 py-1 text-[11px] font-semibold text-blue-700 hover:bg-blue-50 rounded-md transition-colors cursor-pointer tabular-nums"
                  >
                    + {hiddenCount} {hiddenCount === 1 ? 'prova' : 'provas'}
                  </button>
                )}
              </div>
            </div>
          );
        })}
      </div>

      {/* Empty guidance footer when no spreadsheet is loaded */}
      {!hasLoadedFile && (
        <div className="px-5 py-4 bg-slate-50 border-t border-slate-200 flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3">
          <p className="text-xs text-slate-600">
            Nenhuma planilha carregada no momento. Abra um arquivo <span className="font-mono">.xls</span>{' '}
            local ou clique em <span className="font-semibold">+</span> em qualquer dia para criar uma nova prova.
          </p>
          <button
            type="button"
            onClick={onOpenFileClick}
            className="text-xs font-semibold text-blue-700 hover:text-blue-800 cursor-pointer whitespace-nowrap shrink-0 text-left sm:text-right"
          >
            Selecionar planilha .xls
          </button>
        </div>
      )}

      {/* Day overflow dialog */}
      {expandedDayIso && (
        <div
          className="fixed inset-0 z-40 bg-slate-900/35 flex items-center justify-center p-4"
          onClick={() => setExpandedDayIso(null)}
        >
          <div
            role="dialog"
            aria-modal="true"
            aria-label={`Provas de ${formatDatePtBr(expandedDayIso)}`}
            onClick={(e) => e.stopPropagation()}
            className="bg-white border border-slate-200 rounded-xl w-full max-w-md overflow-hidden shadow-lg"
          >
            <div className="px-5 py-4 border-b border-slate-200 flex items-center justify-between">
              <div>
                <h3 className="text-base font-semibold text-slate-900 tabular-nums">
                  Provas em {formatDatePtBr(expandedDayIso)}
                </h3>
                <p className="text-xs text-slate-500 mt-0.5 tabular-nums">
                  {expandedDayExams.length} provas agendadas neste dia
                </p>
              </div>
              <button
                type="button"
                onClick={() => setExpandedDayIso(null)}
                aria-label="Fechar lista do dia"
                className="p-1.5 rounded-lg text-slate-500 hover:text-slate-900 hover:bg-slate-100 cursor-pointer"
              >
                <X className="w-4 h-4" aria-hidden="true" />
              </button>
            </div>
            <div className="p-4 space-y-2 max-h-[60vh] overflow-y-auto">
              {expandedDayExams.map((exam) => {
                const statusMeta = STATUS_META[exam.situacao];
                const tipoSigla = resolveTipoSigla(exam.tipoProva, examTypesCatalog);
                return (
                  <button
                    key={exam.id}
                    type="button"
                    onClick={() => {
                      setExpandedDayIso(null);
                      onSelectExam(exam);
                    }}
                    title={`${exam.serie} · ${exam.tipoProva} · ${exam.disciplina} (${statusMeta.label})`}
                    className={`w-full text-left rounded-lg border px-3.5 py-2.5 transition-colors cursor-pointer ${statusMeta.surfaceClass} ${statusMeta.borderClass} ${statusMeta.textClass}`}
                  >
                    <div className="text-sm font-semibold">
                      {exam.serie} · {tipoSigla}
                    </div>
                    <div className="text-xs opacity-90 mt-0.5">{exam.disciplina}</div>
                  </button>
                );
              })}
            </div>
          </div>
        </div>
      )}
    </section>
  );
};
