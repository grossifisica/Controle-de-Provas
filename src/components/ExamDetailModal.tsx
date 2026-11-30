import React, {useEffect, useMemo, useRef, useState} from 'react';
import {Check, Copy, MessageCircle, Save, Trash2, X} from 'lucide-react';
import {
  DisciplinaCatalogEntry,
  ExamRecord,
  ExamStatus,
  ExamTypeCatalogEntry,
  STATUS_META,
  STATUS_ORDER,
} from '../types/exam';
import {
  buildReminderWhatsAppHref,
  formatDatePtBr,
  formatWeekdayPtBr,
  getTodayIso,
} from '../utils/xlsParser';

export interface ExamFormValues {
  serie: string;
  tipoProva: string;
  dataProva: string | null;
  dataLembrete: string | null;
  disciplina: string;
  professor: string;
  celularProfessor: string;
  situacao: ExamStatus;
  lembreteEnviado: boolean;
}

interface ExamDetailModalProps {
  exam: ExamRecord | null;
  isCreateMode?: boolean;
  initialDateIso?: string | null;
  disciplinasCatalog: DisciplinaCatalogEntry[];
  examTypesCatalog: ExamTypeCatalogEntry[];
  knownProfessorPhones: Record<string, string>;
  onClose: () => void;
  onSaveExam: (values: ExamFormValues, existingExamId?: string) => void;
  onDeleteExam?: (examId: string) => void;
  onMarkReminderSent?: (examId: string, recipientLabel?: string) => void;
}

function getReminderSummary(dataLembrete: string | null, situacao: ExamStatus): string {
  if (!dataLembrete) {
    return 'Data de lembrete não informada';
  }
  if (situacao !== 'A') {
    return 'Prova já recebida ou em andamento';
  }
  const today = getTodayIso();
  if (dataLembrete === today) {
    return 'Enviar lembrete hoje';
  }
  if (dataLembrete < today) {
    return 'Lembrete vencido (aguardando recebimento)';
  }
  return 'Lembrete programado';
}

const DEFAULT_REMINDER_DAYS_BEFORE = 10;

function subtractDaysFromIso(isoDate: string, days: number): string {
  const parts = isoDate.split('-').map(Number);
  if (parts.length !== 3 || parts.some((n) => !Number.isFinite(n))) {
    return '';
  }
  const [y, m, d] = parts;
  const date = new Date(y, m - 1, d - days);
  const yy = date.getFullYear();
  const mm = String(date.getMonth() + 1).padStart(2, '0');
  const dd = String(date.getDate()).padStart(2, '0');
  return `${yy}-${mm}-${dd}`;
}

export const ExamDetailModal: React.FC<ExamDetailModalProps> = ({
  exam,
  isCreateMode = false,
  initialDateIso = null,
  disciplinasCatalog,
  examTypesCatalog,
  knownProfessorPhones,
  onClose,
  onSaveExam,
  onDeleteExam,
  onMarkReminderSent,
}) => {
  const isOpen = Boolean(exam) || isCreateMode;
  const currentExamId = exam?.id ?? null;
  const lastInitializedRef = useRef<string | null>(null);

  const [serie, setSerie] = useState('');
  const [tipoProva, setTipoProva] = useState('');
  const [dataProva, setDataProva] = useState('');
  const [dataLembrete, setDataLembrete] = useState('');
  const [disciplina, setDisciplina] = useState('');
  const [professor, setProfessor] = useState('');
  const [celularProfessor, setCelularProfessor] = useState('');
  const [situacao, setSituacao] = useState<ExamStatus>('A');
  const [lembreteEnviado, setLembreteEnviado] = useState(false);
  const [copiedPhone, setCopiedPhone] = useState(false);
  const [validationError, setValidationError] = useState<string | null>(null);
  const [reminderManuallyEdited, setReminderManuallyEdited] = useState(false);
  const [reminderFeedback, setReminderFeedback] = useState<string | null>(null);
  const [confirmingDelete, setConfirmingDelete] = useState(false);

  useEffect(() => {
    if (!isOpen) {
      lastInitializedRef.current = null;
      return;
    }

    const initKey = isCreateMode
      ? `create:${initialDateIso ?? ''}`
      : `edit:${currentExamId ?? ''}`;

    if (lastInitializedRef.current !== initKey) {
      lastInitializedRef.current = initKey;
      setCopiedPhone(false);
      setValidationError(null);
      setReminderFeedback(null);
      setConfirmingDelete(false);

      if (exam) {
        setSerie(exam.serie);
        setTipoProva(exam.tipoProva);
        setDataProva(exam.dataProva ?? '');
        const suggested = exam.dataProva
          ? subtractDaysFromIso(exam.dataProva, DEFAULT_REMINDER_DAYS_BEFORE)
          : '';
        const initialReminder = exam.dataLembrete ?? suggested;
        setDataLembrete(initialReminder);
        setReminderManuallyEdited(
          Boolean(exam.dataLembrete && suggested && exam.dataLembrete !== suggested)
        );
        setDisciplina(exam.disciplina);
        setProfessor(exam.professor);
        setCelularProfessor(exam.celularProfessor);
        setSituacao(exam.situacao);
        setLembreteEnviado(exam.lembreteEnviado);
      } else if (isCreateMode) {
        const defaultExamDate = initialDateIso ?? getTodayIso();
        setSerie('');
        setTipoProva('');
        setDataProva(defaultExamDate);
        setDataLembrete(subtractDaysFromIso(defaultExamDate, DEFAULT_REMINDER_DAYS_BEFORE));
        setReminderManuallyEdited(false);
        setDisciplina('');
        setProfessor('');
        setCelularProfessor('');
        setSituacao('A');
        setLembreteEnviado(false);
      }
    }

    const handleKeyDown = (event: KeyboardEvent) => {
      if (event.key === 'Escape') {
        onClose();
      }
    };
    window.addEventListener('keydown', handleKeyDown);
    return () => window.removeEventListener('keydown', handleKeyDown);
  }, [exam, currentExamId, isCreateMode, initialDateIso, isOpen, onClose]);

  const hasDisciplinasCatalog = disciplinasCatalog.length > 0;
  const hasTiposCatalog = examTypesCatalog.length > 0;

  const availableSeries = useMemo(() => {
    const list = Array.from(new Set(disciplinasCatalog.map((d) => d.sala)));
    if (serie && !list.includes(serie)) {
      list.push(serie);
    }
    return list;
  }, [disciplinasCatalog, serie]);

  const availableDisciplinas = useMemo(() => {
    if (!serie) return [];
    const list = Array.from(
      new Set(
        disciplinasCatalog
          .filter((d) => d.sala === serie)
          .map((d) => d.disciplina)
          .filter(Boolean)
      )
    );
    if (!isCreateMode && disciplina && !list.includes(disciplina)) {
      list.push(disciplina);
    }
    return list;
  }, [disciplinasCatalog, serie, disciplina, isCreateMode]);

  const availableTipos = useMemo(() => {
    const list = examTypesCatalog.map((item) => item.tipo);
    if (tipoProva && !list.includes(tipoProva)) {
      list.push(tipoProva);
    }
    return list;
  }, [examTypesCatalog, tipoProva]);

  if (!isOpen) {
    return null;
  }

  const currentMeta = STATUS_META[situacao];
  const weekday = formatWeekdayPtBr(dataProva || null);
  const reminderWeekday = formatWeekdayPtBr(dataLembrete || null);

  const findPhoneForSelection = (
    targetSala: string,
    targetDisciplina: string,
    targetProfessor: string
  ): string | undefined => {
    const match = disciplinasCatalog.find(
      (d) =>
        d.sala === targetSala &&
        d.disciplina === targetDisciplina &&
        d.professor === targetProfessor &&
        d.celular
    );
    if (match?.celular) return match.celular;
    return knownProfessorPhones[targetProfessor.trim().toLowerCase()];
  };

  const handleSerieChange = (nextSerie: string) => {
    setSerie(nextSerie);
    if (hasDisciplinasCatalog) {
      const nextDisciplinas = disciplinasCatalog
        .filter((d) => d.sala === nextSerie)
        .map((d) => d.disciplina);
      if (!nextDisciplinas.includes(disciplina)) {
        setDisciplina('');
        setProfessor('');
      } else if (disciplina) {
        const match = disciplinasCatalog.find(
          (d) => d.sala === nextSerie && d.disciplina === disciplina && d.professor
        );
        if (match?.professor) {
          setProfessor(match.professor);
          const foundPhone = findPhoneForSelection(nextSerie, disciplina, match.professor);
          if (foundPhone) {
            setCelularProfessor(foundPhone);
          }
        }
      }
    }
  };

  const handleDisciplinaChange = (nextDisciplina: string) => {
    setDisciplina(nextDisciplina);
    if (hasDisciplinasCatalog) {
      const exactMatch = disciplinasCatalog.find(
        (d) => d.sala === serie && d.disciplina === nextDisciplina && d.professor
      );
      const fallbackMatch =
        exactMatch ??
        disciplinasCatalog.find((d) => d.disciplina === nextDisciplina && d.professor);

      if (fallbackMatch?.professor) {
        const chosenProf = fallbackMatch.professor;
        setProfessor(chosenProf);
        const foundPhone = findPhoneForSelection(
          exactMatch ? serie : fallbackMatch.sala,
          nextDisciplina,
          chosenProf
        );
        if (foundPhone) {
          setCelularProfessor(foundPhone);
        }
      } else {
        setProfessor('');
      }
    }
  };

  const handleProfessorChange = (nextProfessor: string) => {
    setProfessor(nextProfessor);
    if (nextProfessor) {
      const foundPhone = findPhoneForSelection(serie, disciplina, nextProfessor);
      if (foundPhone) {
        setCelularProfessor(foundPhone);
      }
    }
  };

  const buildCurrentValues = (overrideStatus?: ExamStatus): ExamFormValues => ({
    serie: serie.trim() || 'Série não informada',
    tipoProva: tipoProva.trim() || 'Prova',
    dataProva: dataProva.trim() || null,
    dataLembrete: dataLembrete.trim() || null,
    disciplina: disciplina.trim() || 'Disciplina não informada',
    professor: professor.trim() || 'Não informado',
    celularProfessor: celularProfessor.trim(),
    situacao: overrideStatus ?? situacao,
    lembreteEnviado,
  });

  const handleSubmit = (event: React.FormEvent) => {
    event.preventDefault();
    if (!serie.trim() || !disciplina.trim()) {
      setValidationError('Selecione a Série e a Disciplina para salvar.');
      return;
    }
    setValidationError(null);
    onSaveExam(buildCurrentValues(), exam?.id);
    onClose();
  };

  const handleQuickStatusChange = (nextStatus: ExamStatus) => {
    setSituacao(nextStatus);
  };

  const handleCopyPhone = async () => {
    if (!celularProfessor.trim()) return;
    try {
      await navigator.clipboard.writeText(celularProfessor.trim());
      setCopiedPhone(true);
      window.setTimeout(() => setCopiedPhone(false), 2000);
    } catch {
      // Clipboard blocked fallback
    }
  };

  const whatsappHref = buildReminderWhatsAppHref({
    celularProfessor,
    professor,
    tipoProva,
    disciplina,
    dataProva: dataProva || null,
    dataProvaRaw: exam?.dataProvaRaw,
  });

  const handleWhatsAppReminderClick = () => {
    const recipient = celularProfessor.trim();
    setLembreteEnviado(true);
    setReminderFeedback(`WhatsApp aberto para ${recipient}.`);
    if (exam) {
      const targetId = exam.id;
      window.setTimeout(() => {
        onMarkReminderSent?.(targetId, recipient);
      }, 150);
    }
  };

  return (
    <div
      className="fixed inset-0 z-50 bg-slate-900/40 flex items-center justify-center p-4"
      onClick={onClose}
    >
      <div
        role="dialog"
        aria-modal="true"
        aria-labelledby="exam-modal-title"
        onClick={(e) => e.stopPropagation()}
        className="bg-white border border-slate-200 rounded-xl w-full max-w-2xl overflow-hidden shadow-xl"
      >
        {/* Modal Header */}
        <div className="px-6 py-5 border-b border-slate-200 flex items-start justify-between gap-4">
          <div className="min-w-0">
            <div className="flex flex-wrap items-center gap-2 text-xs text-slate-500">
              <span>{isCreateMode ? 'Nova linha na aba provas' : `Linha ${exam?.rowNumber}`}</span>
              {!isCreateMode && (
                <>
                  <span aria-hidden="true">·</span>
                  <span>{serie || exam?.serie}</span>
                  <span aria-hidden="true">·</span>
                  <span>{tipoProva || exam?.tipoProva}</span>
                </>
              )}
            </div>
            <h2
              id="exam-modal-title"
              className="text-xl font-bold text-slate-900 tracking-tight mt-1"
            >
              {isCreateMode ? 'Adicionar nova prova' : disciplina || 'Detalhes da prova'}
            </h2>
          </div>

          <button
            type="button"
            onClick={onClose}
            aria-label="Fechar janela de detalhes"
            className="p-2 rounded-lg text-slate-500 hover:text-slate-900 hover:bg-slate-100 transition-colors cursor-pointer shrink-0"
          >
            <X className="w-5 h-5" aria-hidden="true" />
          </button>
        </div>

        {/* Editable Form */}
        <form onSubmit={handleSubmit} noValidate>
          <div className="p-6 space-y-5 max-h-[70vh] overflow-y-auto">
            {validationError && (
              <div
                role="alert"
                className="rounded-lg border border-red-200 bg-red-50 px-3.5 py-2.5 text-xs font-medium text-red-800"
              >
                {validationError}
              </div>
            )}

            <div className="grid grid-cols-1 sm:grid-cols-2 gap-x-5 gap-y-4">
              <div>
                <label
                  htmlFor="field-serie"
                  className="block text-xs font-medium text-slate-600 mb-1.5"
                >
                  Série
                </label>
                {hasDisciplinasCatalog ? (
                  <select
                    id="field-serie"
                    value={serie}
                    onChange={(e) => handleSerieChange(e.target.value)}
                    className="w-full px-3 py-2 text-sm bg-slate-50 border border-slate-200 rounded-lg text-slate-900 focus:bg-white focus:outline-none focus:border-blue-600 cursor-pointer"
                  >
                    <option value="">Selecione a série...</option>
                    {availableSeries.map((item) => (
                      <option key={item} value={item}>
                        {item}
                      </option>
                    ))}
                  </select>
                ) : (
                  <input
                    id="field-serie"
                    type="text"
                    value={serie}
                    onChange={(e) => setSerie(e.target.value)}
                    placeholder="Ex.: 9º Ano A"
                    className="w-full px-3 py-2 text-sm bg-slate-50 border border-slate-200 rounded-lg text-slate-900 focus:bg-white focus:outline-none focus:border-blue-600"
                  />
                )}
              </div>

              <div>
                <label
                  htmlFor="field-tipo"
                  className="block text-xs font-medium text-slate-600 mb-1.5"
                >
                  Tipo de prova
                </label>
                {hasTiposCatalog ? (
                  <select
                    id="field-tipo"
                    value={tipoProva}
                    onChange={(e) => setTipoProva(e.target.value)}
                    className="w-full px-3 py-2 text-sm bg-slate-50 border border-slate-200 rounded-lg text-slate-900 focus:bg-white focus:outline-none focus:border-blue-600 cursor-pointer"
                  >
                    <option value="">Selecione o tipo de prova...</option>
                    {availableTipos.map((tipo) => (
                      <option key={tipo} value={tipo}>
                        {tipo}
                      </option>
                    ))}
                  </select>
                ) : (
                  <input
                    id="field-tipo"
                    type="text"
                    value={tipoProva}
                    onChange={(e) => setTipoProva(e.target.value)}
                    placeholder="Ex.: P1, Simulado, Mensal"
                    className="w-full px-3 py-2 text-sm bg-slate-50 border border-slate-200 rounded-lg text-slate-900 focus:bg-white focus:outline-none focus:border-blue-600"
                  />
                )}
              </div>

              <div>
                <label
                  htmlFor="field-data-prova"
                  className="block text-xs font-medium text-slate-600 mb-1.5"
                >
                  Data da prova
                </label>
                <input
                  id="field-data-prova"
                  type="date"
                  value={dataProva}
                  onChange={(e) => {
                    const nextDate = e.target.value;
                    setDataProva(nextDate);
                    if (!reminderManuallyEdited) {
                      setDataLembrete(
                        nextDate
                          ? subtractDaysFromIso(nextDate, DEFAULT_REMINDER_DAYS_BEFORE)
                          : ''
                      );
                    }
                  }}
                  className="w-full px-3 py-2 text-sm font-mono tabular-nums bg-slate-50 border border-slate-200 rounded-lg text-slate-900 focus:bg-white focus:outline-none focus:border-blue-600"
                />
                {weekday && (
                  <p className="text-xs text-slate-500 mt-1 capitalize">{weekday}</p>
                )}
              </div>

              <div>
                <label
                  htmlFor="field-data-lembrete"
                  className="block text-xs font-medium text-slate-600 mb-1.5"
                >
                  Data de enviar o lembrete
                </label>
                <input
                  id="field-data-lembrete"
                  type="date"
                  value={dataLembrete}
                  onChange={(e) => {
                    setDataLembrete(e.target.value);
                    setReminderManuallyEdited(true);
                  }}
                  className="w-full px-3 py-2 text-sm font-mono tabular-nums bg-slate-50 border border-slate-200 rounded-lg text-slate-900 focus:bg-white focus:outline-none focus:border-blue-600"
                />
                <p className="text-xs text-slate-500 mt-1">
                  {reminderWeekday ? (
                    <span className="capitalize">{reminderWeekday} · </span>
                  ) : null}
                  {getReminderSummary(dataLembrete || null, situacao)}
                </p>
                {dataProva &&
                  subtractDaysFromIso(dataProva, DEFAULT_REMINDER_DAYS_BEFORE) !==
                    dataLembrete && (
                    <button
                      type="button"
                      onClick={() => {
                        setDataLembrete(
                          subtractDaysFromIso(dataProva, DEFAULT_REMINDER_DAYS_BEFORE)
                        );
                        setReminderManuallyEdited(false);
                      }}
                      className="mt-1 text-xs font-medium text-blue-700 hover:text-blue-800 underline underline-offset-2 cursor-pointer"
                    >
                      Usar sugestão:{' '}
                      {formatDatePtBr(
                        subtractDaysFromIso(dataProva, DEFAULT_REMINDER_DAYS_BEFORE)
                      )}{' '}
                      (10 dias antes)
                    </button>
                  )}
              </div>

              <div>
                <label
                  htmlFor="field-disciplina"
                  className="block text-xs font-medium text-slate-600 mb-1.5"
                >
                  Disciplina
                </label>
                {hasDisciplinasCatalog ? (
                  <select
                    id="field-disciplina"
                    value={disciplina}
                    disabled={!serie}
                    onChange={(e) => handleDisciplinaChange(e.target.value)}
                    className="w-full px-3 py-2 text-sm bg-slate-50 border border-slate-200 rounded-lg text-slate-900 focus:bg-white focus:outline-none focus:border-blue-600 cursor-pointer disabled:opacity-60 disabled:cursor-not-allowed"
                  >
                    <option value="">
                      {serie ? 'Selecione a disciplina...' : 'Selecione a série primeiro'}
                    </option>
                    {availableDisciplinas.map((item) => (
                      <option key={item} value={item}>
                        {item}
                      </option>
                    ))}
                  </select>
                ) : (
                  <input
                    id="field-disciplina"
                    type="text"
                    value={disciplina}
                    onChange={(e) => setDisciplina(e.target.value)}
                    placeholder="Ex.: Matemática"
                    className="w-full px-3 py-2 text-sm bg-slate-50 border border-slate-200 rounded-lg text-slate-900 focus:bg-white focus:outline-none focus:border-blue-600"
                  />
                )}
              </div>

              <div>
                <label
                  htmlFor="field-professor"
                  className="block text-xs font-medium text-slate-600 mb-1.5"
                >
                  Professor responsável
                </label>
                <input
                  id="field-professor"
                  type="text"
                  value={professor}
                  onChange={(e) => handleProfessorChange(e.target.value)}
                  placeholder={
                    hasDisciplinasCatalog
                      ? 'Preenchido pela disciplina'
                      : 'Ex.: Prof. Ricardo Almeida'
                  }
                  className="w-full px-3 py-2 text-sm bg-slate-50 border border-slate-200 rounded-lg text-slate-900 focus:bg-white focus:outline-none focus:border-blue-600"
                />
              </div>

              <div className="sm:col-span-2">
                <label
                  htmlFor="field-celular"
                  className="block text-xs font-medium text-slate-600 mb-1.5"
                >
                  Celular do professor responsável
                </label>
                <div className="flex flex-col sm:flex-row sm:items-center gap-2">
                  <input
                    id="field-celular"
                    type="tel"
                    value={celularProfessor}
                    onChange={(e) => setCelularProfessor(e.target.value)}
                    placeholder="(11) 99999-9999"
                    className="flex-1 px-3 py-2 text-sm font-mono bg-slate-50 border border-slate-200 rounded-lg text-slate-900 focus:bg-white focus:outline-none focus:border-blue-600"
                  />
                  {celularProfessor.trim() && (
                    <div className="flex items-center gap-2 shrink-0">
                      <button
                        type="button"
                        onClick={handleCopyPhone}
                        className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-medium text-slate-700 bg-slate-100 hover:bg-slate-200 rounded-lg transition-colors cursor-pointer whitespace-nowrap"
                      >
                        {copiedPhone ? (
                          <>
                            <Check className="w-3.5 h-3.5 text-blue-700" aria-hidden="true" />
                            Copiado
                          </>
                        ) : (
                          <>
                            <Copy className="w-3.5 h-3.5" aria-hidden="true" />
                            Copiar
                          </>
                        )}
                      </button>
                      {situacao === 'A' && whatsappHref ? (
                        <a
                          href={whatsappHref}
                          target="_blank"
                          rel="noopener noreferrer"
                          onClick={handleWhatsAppReminderClick}
                          className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-medium text-white bg-blue-700 hover:bg-blue-800 rounded-lg transition-colors cursor-pointer whitespace-nowrap"
                        >
                          <MessageCircle className="w-3.5 h-3.5" aria-hidden="true" />
                          {lembreteEnviado ? 'Reenviar lembrete' : 'Enviar lembrete'}
                        </a>
                      ) : (
                        <button
                          type="button"
                          disabled
                          title={
                            situacao !== 'A'
                              ? 'Disponível apenas quando a prova está em Aguardando recebimento'
                              : 'Informe um celular válido com DDD para enviar o lembrete'
                          }
                          className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-medium text-slate-400 bg-slate-100 border border-slate-200 rounded-lg cursor-not-allowed whitespace-nowrap"
                        >
                          <MessageCircle className="w-3.5 h-3.5" aria-hidden="true" />
                          {lembreteEnviado ? 'Reenviar lembrete' : 'Enviar lembrete'}
                        </button>
                      )}
                    </div>
                  )}
                </div>
                {reminderFeedback && (
                  <div
                    role="status"
                    className="mt-2 rounded-lg border border-emerald-200 bg-emerald-50 px-3 py-2 text-xs font-medium text-emerald-800"
                  >
                    {reminderFeedback}
                  </div>
                )}
              </div>
            </div>

            {/* Status selector */}
            <div className="pt-1">
              <div className="flex items-center justify-between mb-2">
                <span className="text-xs font-medium text-slate-600">Situação da prova</span>
                <span className="text-xs font-medium text-slate-700">
                  Atual: <span className="font-semibold">{currentMeta.label}</span>
                </span>
              </div>

              <div className="grid grid-cols-1 sm:grid-cols-2 gap-2">
                {STATUS_ORDER.map((code) => {
                  const meta = STATUS_META[code];
                  const isSelected = situacao === code;
                  return (
                    <button
                      key={code}
                      type="button"
                      onClick={() => handleQuickStatusChange(code)}
                      className={`flex items-center justify-between px-3.5 py-2.5 rounded-lg border text-left transition-colors cursor-pointer ${
                        isSelected
                          ? `${meta.surfaceClass} ${meta.borderClass} ${meta.textClass} font-semibold`
                          : 'bg-white border-slate-200 text-slate-700 hover:bg-slate-50'
                      }`}
                    >
                      <span className="flex items-center gap-2.5 text-xs sm:text-sm">
                        <span
                          className={`w-2.5 h-2.5 rounded-sm shrink-0 ${meta.swatchClass}`}
                          aria-hidden="true"
                        />
                        <span>{meta.label}</span>
                      </span>
                      {isSelected && <Check className="w-4 h-4 shrink-0" aria-hidden="true" />}
                    </button>
                  );
                })}
              </div>
            </div>

            {/* Reminder Sent toggle (Column I) */}
            <div className="pt-3 flex flex-col sm:flex-row sm:items-center sm:justify-between gap-2 border-t border-slate-100">
              <span className="text-xs font-medium text-slate-600">Lembrete enviado</span>
              <div className="inline-flex items-center gap-1 p-1 bg-slate-100 rounded-lg shrink-0 self-start sm:self-auto">
                <button
                  type="button"
                  onClick={() => setLembreteEnviado(false)}
                  className={`px-3 py-1.5 text-xs font-medium rounded-md transition-colors cursor-pointer whitespace-nowrap ${
                    !lembreteEnviado
                      ? 'bg-white text-slate-900 shadow-xs'
                      : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  Não enviado
                </button>
                <button
                  type="button"
                  onClick={() => setLembreteEnviado(true)}
                  className={`px-3 py-1.5 text-xs font-medium rounded-md transition-colors cursor-pointer whitespace-nowrap ${
                    lembreteEnviado
                      ? 'bg-white text-slate-900 shadow-xs'
                      : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  Enviado
                </button>
              </div>
            </div>
          </div>

          {/* Footer */}
          <div className="px-6 py-4 bg-slate-50 border-t border-slate-200 flex flex-wrap items-center justify-between gap-2.5">
            {!isCreateMode && exam && onDeleteExam ? (
              confirmingDelete ? (
                <div className="flex flex-wrap items-center gap-2">
                  <span className="text-xs font-medium text-red-800">Apagar esta prova?</span>
                  <button
                    type="button"
                    onClick={() => {
                      onDeleteExam(exam.id);
                      onClose();
                    }}
                    className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-white bg-red-600 hover:bg-red-700 rounded-lg transition-colors cursor-pointer whitespace-nowrap"
                  >
                    <Trash2 className="w-3.5 h-3.5" aria-hidden="true" />
                    Confirmar exclusão
                  </button>
                  <button
                    type="button"
                    onClick={() => setConfirmingDelete(false)}
                    className="px-2.5 py-1.5 text-xs font-medium text-slate-600 hover:text-slate-900 bg-white border border-slate-300 rounded-lg transition-colors cursor-pointer whitespace-nowrap"
                  >
                    Não
                  </button>
                </div>
              ) : (
                <button
                  type="button"
                  onClick={() => setConfirmingDelete(true)}
                  className="inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-semibold text-red-700 bg-red-50 border border-red-200 hover:bg-red-100 rounded-lg transition-colors cursor-pointer whitespace-nowrap"
                >
                  <Trash2 className="w-3.5 h-3.5" aria-hidden="true" />
                  Apagar prova
                </button>
              )
            ) : (
              <div />
            )}

            <div className="ml-auto flex items-center gap-2.5">
              <button
                type="button"
                onClick={onClose}
                className="px-4 py-2 text-xs font-semibold text-slate-700 bg-white border border-slate-300 hover:bg-slate-100 rounded-lg transition-colors cursor-pointer whitespace-nowrap"
              >
                Cancelar
              </button>
              <button
                type="submit"
                className="inline-flex items-center gap-1.5 px-4 py-2 text-xs font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded-lg transition-colors cursor-pointer whitespace-nowrap"
              >
                <Save className="w-3.5 h-3.5" aria-hidden="true" />
                {isCreateMode ? 'Adicionar na planilha' : 'Salvar alterações'}
              </button>
            </div>
          </div>
        </form>
      </div>
    </div>
  );
};
