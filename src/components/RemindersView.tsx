import React, {useMemo} from 'react';
import {MessageCircle} from 'lucide-react';
import {ExamRecord, STATUS_META} from '../types/exam';
import {
  buildReminderWhatsAppHref,
  formatDatePtBr,
  getTodayIso,
} from '../utils/xlsParser';

interface RemindersViewProps {
  exams: ExamRecord[];
  hasAnyExams?: boolean;
  onSelectExam: (exam: ExamRecord) => void;
  onMarkReminderSent: (examId: string, recipientLabel?: string) => void;
  onOpenFileClick: () => void;
}

export const RemindersView: React.FC<RemindersViewProps> = ({
  exams,
  hasAnyExams = false,
  onSelectExam,
  onMarkReminderSent,
  onOpenFileClick,
}) => {
  const todayIso = getTodayIso();

  const sortedReminders = useMemo(() => {
    return exams
      .filter((exam) => exam.situacao === 'A' && !exam.lembreteEnviado)
      .sort((a, b) => {
        const dateA = a.dataLembrete ?? '9999-99-99';
        const dateB = b.dataLembrete ?? '9999-99-99';
        return dateA.localeCompare(dateB);
      });
  }, [exams]);

  if (!hasAnyExams && exams.length === 0) {
    return (
      <section className="bg-white border border-slate-200 rounded-xl p-10 text-center">
        <h3 className="text-base font-semibold text-slate-900">Nenhum lembrete programado</h3>
        <p className="text-sm text-slate-600 mt-1 max-w-md mx-auto">
          Importe uma planilha <span className="font-mono">.xls</span> para acompanhar as datas de
          envio de lembrete aos professores responsáveis.
        </p>
        <button
          type="button"
          onClick={onOpenFileClick}
          className="mt-4 px-4 py-2 text-xs font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded-lg transition-colors cursor-pointer"
        >
          Selecionar planilha .xls
        </button>
      </section>
    );
  }

  if (sortedReminders.length === 0) {
    return (
      <section className="bg-white border border-slate-200 rounded-xl p-10 text-center">
        <h3 className="text-base font-semibold text-slate-900">Nenhum lembrete pendente</h3>
        <p className="text-sm text-slate-600 mt-1 max-w-md mx-auto">
          Todas as provas já tiveram o lembrete enviado ou já foram recebidas, impressas ou
          finalizadas.
        </p>
      </section>
    );
  }

  return (
    <section
      aria-label="Agenda de lembretes"
      className="bg-white border border-slate-200 rounded-xl overflow-hidden"
    >
      <div className="px-5 py-4 border-b border-slate-200 flex flex-col sm:flex-row sm:items-center sm:justify-between gap-2">
        <div>
          <h2 className="text-base font-semibold text-slate-900">
            Agenda de envio de lembretes
          </h2>
          <p className="text-xs text-slate-500 mt-0.5">
            Exibindo apenas provas em Aguardando recebimento cujo lembrete ainda não foi enviado.
          </p>
        </div>
        <span className="text-xs text-slate-500 tabular-nums">
          {sortedReminders.length}{' '}
          {sortedReminders.length === 1 ? 'lembrete pendente' : 'lembretes pendentes'} · Hoje:{' '}
          <span className="font-mono">{formatDatePtBr(todayIso)}</span>
        </span>
      </div>

      <div className="divide-y divide-slate-200">
        {sortedReminders.map((exam) => {
          const meta = STATUS_META[exam.situacao];
          const isDueOrOverdue = exam.dataLembrete !== null && exam.dataLembrete <= todayIso;

          let urgencyText = 'Lembrete programado';
          let urgencyClass = 'text-slate-600';
          if (!exam.dataLembrete) {
            urgencyText = 'Sem data de lembrete';
            urgencyClass = 'text-slate-500';
          } else if (exam.dataLembrete < todayIso) {
            urgencyText = 'Lembrete em atraso';
            urgencyClass = 'text-red-700 font-semibold';
          } else if (exam.dataLembrete === todayIso) {
            urgencyText = 'Enviar lembrete hoje';
            urgencyClass = 'text-amber-700 font-semibold';
          }

          const whatsappHref = buildReminderWhatsAppHref({
            celularProfessor: exam.celularProfessor,
            professor: exam.professor,
            tipoProva: exam.tipoProva,
            disciplina: exam.disciplina,
            dataProva: exam.dataProva,
            dataProvaRaw: exam.dataProvaRaw,
          });

          return (
            <div
              key={exam.id}
              className={`px-5 py-4 flex flex-col md:flex-row md:items-center md:justify-between gap-4 transition-colors ${
                isDueOrOverdue ? 'bg-amber-50/40' : 'bg-white'
              }`}
            >
              <button
                type="button"
                onClick={() => onSelectExam(exam)}
                className="text-left flex-1 min-w-0 cursor-pointer group"
              >
                <div className="flex flex-wrap items-center gap-x-2.5 gap-y-1 text-xs">
                  <span className="font-mono font-semibold text-slate-900 tabular-nums">
                    Lembrete: {formatDatePtBr(exam.dataLembrete, exam.dataLembreteRaw)}
                  </span>
                  <span className="text-slate-300" aria-hidden="true">
                    ·
                  </span>
                  <span className={urgencyClass}>{urgencyText}</span>
                  <span className="text-slate-300" aria-hidden="true">
                    ·
                  </span>
                  <span className="text-slate-500 tabular-nums">
                    Prova em {formatDatePtBr(exam.dataProva, exam.dataProvaRaw)}
                  </span>
                </div>

                <div className="mt-1 text-sm font-semibold text-slate-900 group-hover:text-blue-700 transition-colors">
                  {exam.serie} · {exam.tipoProva} · {exam.disciplina}
                </div>

                <div className="mt-0.5 text-xs text-slate-600 flex flex-wrap items-center gap-x-2 gap-y-0.5">
                  <span>{exam.professor}</span>
                  {exam.celularProfessor && (
                    <>
                      <span className="text-slate-300" aria-hidden="true">
                        ·
                      </span>
                      <span className="font-mono text-slate-500">{exam.celularProfessor}</span>
                    </>
                  )}
                  <span className="text-slate-300" aria-hidden="true">
                    ·
                  </span>
                  <span className="inline-flex items-center gap-1.5">
                    <span
                      className={`w-2 h-2 rounded-sm ${meta.swatchClass}`}
                      aria-hidden="true"
                    />
                    <span>{meta.label}</span>
                  </span>
                </div>
              </button>

              <div className="flex items-center gap-2.5 shrink-0">
                <button
                  type="button"
                  onClick={() => onSelectExam(exam)}
                  className="px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-lg transition-colors cursor-pointer whitespace-nowrap"
                >
                  Detalhes
                </button>
                {whatsappHref ? (
                  <a
                    href={whatsappHref}
                    target="_blank"
                    rel="noopener noreferrer"
                    onClick={() => {
                      window.setTimeout(() => {
                        onMarkReminderSent(exam.id, exam.celularProfessor);
                      }, 150);
                    }}
                    className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-white bg-blue-700 hover:bg-blue-800 rounded-lg transition-colors cursor-pointer whitespace-nowrap"
                  >
                    <MessageCircle className="w-3.5 h-3.5" aria-hidden="true" />
                    Enviar lembrete
                  </a>
                ) : exam.celularProfessor.trim() ? (
                  <button
                    type="button"
                    disabled
                    title="Informe um celular válido com DDD para enviar o lembrete"
                    className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-400 bg-slate-100 border border-slate-200 rounded-lg cursor-not-allowed whitespace-nowrap"
                  >
                    <MessageCircle className="w-3.5 h-3.5" aria-hidden="true" />
                    Enviar lembrete
                  </button>
                ) : null}
              </div>
            </div>
          );
        })}
      </div>
    </section>
  );
};
