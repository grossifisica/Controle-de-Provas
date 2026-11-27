import React from 'react';
import {ExamRecord, STATUS_META} from '../types/exam';
import {formatDatePtBr} from '../utils/xlsParser';

interface ExamTableViewProps {
  exams: ExamRecord[];
  onSelectExam: (exam: ExamRecord) => void;
  onOpenFileClick: () => void;
}

export const ExamTableView: React.FC<ExamTableViewProps> = ({
  exams,
  onSelectExam,
  onOpenFileClick,
}) => {
  if (exams.length === 0) {
    return (
      <section className="bg-white border border-slate-200 rounded-xl p-10 text-center">
        <h3 className="text-base font-semibold text-slate-900">Nenhuma prova para exibir</h3>
        <p className="text-sm text-slate-600 mt-1 max-w-md mx-auto">
          Abra uma planilha local <span className="font-mono">.xls</span> com a aba{' '}
          <span className="font-mono">provas</span> ou ajuste os filtros selecionados.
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

  return (
    <section
      aria-label="Tabela completa de provas"
      className="bg-white border border-slate-200 rounded-xl overflow-hidden"
    >
      <div className="px-5 py-4 border-b border-slate-200 flex items-center justify-between gap-4">
        <h2 className="text-base font-semibold text-slate-900">
          Lista completa da aba <span className="font-mono text-sm">provas</span>
        </h2>
        <span className="text-xs text-slate-500 tabular-nums">
          {exams.length} {exams.length === 1 ? 'registro' : 'registros'}
        </span>
      </div>

      <div className="overflow-x-auto">
        <table className="w-full text-left border-collapse">
          <thead>
            <tr className="bg-slate-50 border-b border-slate-200 text-xs font-semibold text-slate-600">
              <th className="py-3 px-4 whitespace-nowrap">Série</th>
              <th className="py-3 px-4 whitespace-nowrap">Tipo</th>
              <th className="py-3 px-4 whitespace-nowrap">Data da prova</th>
              <th className="py-3 px-4 whitespace-nowrap">Data lembrete</th>
              <th className="py-3 px-4 whitespace-nowrap">Disciplina</th>
              <th className="py-3 px-4 whitespace-nowrap">Professor responsável</th>
              <th className="py-3 px-4 whitespace-nowrap">Celular</th>
              <th className="py-3 px-4 whitespace-nowrap">Situação</th>
              <th className="py-3 px-4 whitespace-nowrap">Lembrete</th>
            </tr>
          </thead>
          <tbody className="divide-y divide-slate-200 text-sm">
            {exams.map((exam) => {
              const meta = STATUS_META[exam.situacao];
              return (
                <tr
                  key={exam.id}
                  onClick={() => onSelectExam(exam)}
                  tabIndex={0}
                  onKeyDown={(e) => {
                    if (e.key === 'Enter' || e.key === ' ') {
                      e.preventDefault();
                      onSelectExam(exam);
                    }
                  }}
                  className="hover:bg-slate-50 transition-colors cursor-pointer focus-visible:outline-2 focus-visible:outline-inset focus-visible:outline-blue-700"
                >
                  <td className="py-3 px-4 font-medium text-slate-900 whitespace-nowrap">
                    {exam.serie}
                  </td>
                  <td className="py-3 px-4 text-slate-700 whitespace-nowrap">{exam.tipoProva}</td>
                  <td className="py-3 px-4 font-mono text-xs text-slate-800 tabular-nums whitespace-nowrap">
                    {formatDatePtBr(exam.dataProva, exam.dataProvaRaw)}
                  </td>
                  <td className="py-3 px-4 font-mono text-xs text-slate-600 tabular-nums whitespace-nowrap">
                    {formatDatePtBr(exam.dataLembrete, exam.dataLembreteRaw)}
                  </td>
                  <td className="py-3 px-4 font-medium text-slate-900 whitespace-nowrap">
                    {exam.disciplina}
                  </td>
                  <td className="py-3 px-4 text-slate-700 whitespace-nowrap">{exam.professor}</td>
                  <td className="py-3 px-4 font-mono text-xs text-slate-600 whitespace-nowrap">
                    {exam.celularProfessor || '—'}
                  </td>
                  <td className="py-3 px-4 whitespace-nowrap">
                    <span className="inline-flex items-center gap-2 text-xs font-medium text-slate-800">
                      <span
                        className={`w-2 h-2 rounded-sm shrink-0 ${meta.swatchClass}`}
                        aria-hidden="true"
                      />
                      <span className="text-slate-700">{meta.label}</span>
                    </span>
                  </td>
                  <td className="py-3 px-4 text-xs text-slate-600 whitespace-nowrap">
                    {exam.lembreteEnviado ? 'Enviado' : 'Não enviado'}
                  </td>
                </tr>
              );
            })}
          </tbody>
        </table>
      </div>
    </section>
  );
};
