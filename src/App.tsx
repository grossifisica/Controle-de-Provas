import React, {useCallback, useEffect, useMemo, useRef, useState} from 'react';
import * as XLSX from 'xlsx';
import {CheckCircle2, ExternalLink, HardDrive, Plus, Search, ShieldAlert} from 'lucide-react';
import {ExamCalendar} from './components/ExamCalendar';
import {ExamDetailModal, ExamFormValues} from './components/ExamDetailModal';
import {ExamTableView} from './components/ExamTableView';
import {RemindersView} from './components/RemindersView';
import {FileSaveState, SpreadsheetImporter} from './components/SpreadsheetImporter';
import {
  DisciplinaCatalogEntry,
  ExamRecord,
  ExamStatus,
  ExamTypeCatalogEntry,
  PrintConfig,
  STATUS_META,
  STATUS_ORDER,
} from './types/exam';
import {
  FileSystemFileHandleLike,
  requestFileHandlePermission,
  triggerBrowserDownload,
  tryGetDroppedFileHandle,
  tryOpenWithFileSystemPicker,
  trySaveAsWithFileSystemPicker,
  writeBufferToFileHandle,
} from './utils/fileSystem';
import {clearWorkbookBuffer} from './utils/workbookStorage';
import {
  buildSampleCatalog,
  buildSampleExams,
  buildWorkbookBytes,
  createNewWorkbookBytes,
  DEFAULT_HEADERS,
  DEFAULT_PRINT_CONFIG,
  exportExamsToXls,
  formatDatePtBr,
  getTodayIso,
  parseImprimirSheet,
  parseProvasWorkbook,
} from './utils/xlsParser';

type ActiveView = 'calendar' | 'table' | 'reminders';

const LEGACY_STORAGE_KEY = 'controle_provas_state_v1';

function pickInitialMonthForExams(exams: ExamRecord[]): Date {
  const dated = exams
    .map((e) => e.dataProva)
    .filter((d): d is string => Boolean(d))
    .sort();

  if (dated.length === 0) {
    const now = new Date();
    return new Date(now.getFullYear(), now.getMonth(), 1);
  }

  const today = getTodayIso();
  const currentMonthPrefix = today.slice(0, 7);
  if (dated.some((d) => d.startsWith(currentMonthPrefix))) {
    const now = new Date();
    return new Date(now.getFullYear(), now.getMonth(), 1);
  }

  const upcoming = dated.find((d) => d >= today) ?? dated[0];
  const [y, m] = upcoming.split('-').map(Number);
  return new Date(y, m - 1, 1);
}

function formatCurrentTime(): string {
  return new Date().toLocaleTimeString('pt-BR', {
    hour: '2-digit',
    minute: '2-digit',
    second: '2-digit',
  });
}

export default function App() {
  const fileInputRef = useRef<HTMLInputElement>(null);
  const fileHandleRef = useRef<FileSystemFileHandleLike | null>(null);
  const workbookRef = useRef<XLSX.WorkBook | null>(null);
  const iframeBlockedRef = useRef<boolean>(false);
  const isSampleRef = useRef<boolean>(false);

  const [activeView, setActiveView] = useState<ActiveView>('calendar');
  const [exams, setExams] = useState<ExamRecord[]>([]);
  const [disciplinasCatalog, setDisciplinasCatalog] = useState<DisciplinaCatalogEntry[]>([]);
  const [examTypesCatalog, setExamTypesCatalog] = useState<ExamTypeCatalogEntry[]>([]);
  const [printConfig, setPrintConfig] = useState<PrintConfig>(DEFAULT_PRINT_CONFIG);
  const [fileName, setFileName] = useState<string | null>(null);
  const [sheetName, setSheetName] = useState<string | null>(null);
  const [hasHeaderRow, setHasHeaderRow] = useState(true);
  const [headerValues, setHeaderValues] = useState<string[]>(DEFAULT_HEADERS);
  const [warnings, setWarnings] = useState<string[]>([]);
  const [errorMessage, setErrorMessage] = useState<string | null>(null);
  const [isLoading, setIsLoading] = useState(false);

  const [hasWritableHandle, setHasWritableHandle] = useState(false);
  const [saveState, setSaveState] = useState<FileSaveState>({status: 'idle'});

  const [currentMonthDate, setCurrentMonthDate] = useState<Date>(() => {
    const now = new Date();
    return new Date(now.getFullYear(), now.getMonth(), 1);
  });

  const [selectedExamId, setSelectedExamId] = useState<string | null>(null);
  const [createModalDateIso, setCreateModalDateIso] = useState<string | null>(null);
  const [isCreateModalOpen, setIsCreateModalOpen] = useState(false);

  const [searchQuery, setSearchQuery] = useState('');
  const [serieFilter, setSerieFilter] = useState<string>('ALL');
  const [statusFilter, setStatusFilter] = useState<ExamStatus | 'ALL'>('ALL');

  const [reminderSentToast, setReminderSentToast] = useState<string | null>(null);

  // Never remember the previous .xls file on app launch; clear any legacy cached state.
  useEffect(() => {
    try {
      window.localStorage.removeItem(LEGACY_STORAGE_KEY);
    } catch {
      // Ignore
    }
    void clearWorkbookBuffer();
  }, []);

  const loadParsedFile = useCallback(
    async (
      file: File,
      handle: FileSystemFileHandleLike | null,
      options?: {blockedByIframe?: boolean}
    ) => {
      setIsLoading(true);
      setErrorMessage(null);
      setWarnings([]);

      try {
        const buffer = await file.arrayBuffer();
        const result = parseProvasWorkbook(buffer, file.name);
        workbookRef.current = result.workbook;
        fileHandleRef.current = handle;
        isSampleRef.current = false;

        let writable = false;
        if (handle) {
          const perm = await requestFileHandlePermission(handle);
          writable = perm === 'granted';
        }
        setHasWritableHandle(writable);
        if (writable) {
          iframeBlockedRef.current = false;
          setSaveState({status: 'idle'});
        } else {
          const blocked = Boolean(options?.blockedByIframe);
          if (blocked) {
            iframeBlockedRef.current = true;
          }
          setSaveState({
            status: 'permission_needed',
            reason: blocked
              ? 'O navegador bloqueou o acesso direto ao arquivo dentro desta janela incorporada. Abra em uma nova aba ou clique em "Permitir acesso ao arquivo".'
              : handle
                ? 'O navegador ainda não concedeu acesso de gravação direta ao arquivo. Clique em "Permitir acesso ao arquivo" para autorizar.'
                : 'Arquivo aberto sem permissão de gravação direta. Clique em "Permitir acesso ao arquivo" para autorizar a gravação automática no .xls.',
            blockedByIframe: blocked,
          });
        }

        setExams(result.exams);
        setDisciplinasCatalog(result.disciplinasCatalog);
        setExamTypesCatalog(result.examTypesCatalog);
        setPrintConfig(result.printConfig);
        setFileName(result.fileName);
        setSheetName(result.sheetName);
        setHasHeaderRow(result.hasHeaderRow);
        setHeaderValues(result.headerValues);
        setWarnings(result.warnings);
        setSearchQuery('');
        setSerieFilter('ALL');
        setStatusFilter('ALL');
        setSelectedExamId(null);
        setIsCreateModalOpen(false);
        setCurrentMonthDate(pickInitialMonthForExams(result.exams));
      } catch (err) {
        const message =
          err instanceof Error
            ? err.message
            : 'Erro desconhecido ao processar a planilha selecionada.';
        setErrorMessage(message);
      } finally {
        setIsLoading(false);
      }
    },
    []
  );

  const handleOpenFileClick = useCallback(async () => {
    const outcome = await tryOpenWithFileSystemPicker();
    if (outcome.status === 'picked') {
      iframeBlockedRef.current = false;
      await loadParsedFile(outcome.file, outcome.handle);
      return;
    }
    if (outcome.status === 'fallback') {
      iframeBlockedRef.current = Boolean(outcome.blockedByIframe);
      fileInputRef.current?.click();
    }
  }, [loadParsedFile]);

  const handleFileInputSelected = async (file: File) => {
    await loadParsedFile(file, null, {blockedByIframe: iframeBlockedRef.current});
  };

  const handleFileDropped = async (file: File, dataTransfer: DataTransfer) => {
    const droppedHandle = await tryGetDroppedFileHandle(dataTransfer);
    if (droppedHandle) {
      try {
        await requestFileHandlePermission(droppedHandle);
        const handleFile = await droppedHandle.getFile();
        await loadParsedFile(handleFile, droppedHandle);
        return;
      } catch {
        // Fallback to normal File read below
      }
    }
    await loadParsedFile(file, null, {blockedByIframe: iframeBlockedRef.current});
  };

  const autoSaveToFile = useCallback(
    async (
      nextExams: ExamRecord[],
      overrideMeta?: {
        fileName?: string;
        sheetName?: string;
        hasHeaderRow?: boolean;
        headerValues?: string[];
      }
    ) => {
      const targetFileName = overrideMeta?.fileName ?? fileName ?? 'controle_provas.xls';
      const targetSheetName = overrideMeta?.sheetName ?? sheetName ?? 'provas';
      const targetHasHeader = overrideMeta?.hasHeaderRow ?? hasHeaderRow;
      const targetHeaders = overrideMeta?.headerValues ?? headerValues;

      const bytes = buildWorkbookBytes(nextExams, {
        fileName: targetFileName,
        originalWorkbook: workbookRef.current,
        sheetName: targetSheetName,
        hasHeaderRow: targetHasHeader,
        headerValues: targetHeaders,
        disciplinasCatalog,
        examTypesCatalog,
      });

      workbookRef.current = XLSX.read(bytes, {type: 'array', cellDates: false});

      const handle = fileHandleRef.current;
      if (!handle) {
        triggerBrowserDownload(bytes, targetFileName);
        setHasWritableHandle(false);
        setSaveState({
          status: 'permission_needed',
          reason:
            'Cópia atualizada baixada automaticamente porque o navegador ainda não tem acesso direto ao arquivo .xls. Clique em "Permitir acesso ao arquivo" para gravar direto nele.',
          blockedByIframe: iframeBlockedRef.current,
        });
        return;
      }

      setSaveState({status: 'saving'});
      try {
        const ok = await writeBufferToFileHandle(handle, bytes);
        if (ok) {
          setHasWritableHandle(true);
          iframeBlockedRef.current = false;
          setSaveState({status: 'saved', savedAt: formatCurrentTime()});
        } else {
          setHasWritableHandle(false);
          triggerBrowserDownload(bytes, targetFileName);
          setSaveState({
            status: 'permission_needed',
            reason:
              'Permissão pendente ou negada pelo navegador para gravar direto no .xls. Uma cópia atualizada foi baixada; clique em "Permitir acesso ao arquivo" para autorizar.',
            blockedByIframe: iframeBlockedRef.current,
          });
        }
      } catch (err) {
        setHasWritableHandle(false);
        const isNotFound = err instanceof DOMException && err.name === 'NotFoundError';
        const isSecurityError = err instanceof DOMException && err.name === 'SecurityError';
        if (isSecurityError) {
          iframeBlockedRef.current = true;
        }
        if (isNotFound) {
          fileHandleRef.current = null;
        }
        triggerBrowserDownload(bytes, targetFileName);
        setSaveState({
          status: 'permission_needed',
          reason: isSecurityError
            ? 'O navegador bloqueou a gravação direta nesta janela incorporada. Uma cópia atualizada foi baixada; abra em nova aba para gravar direto no arquivo.'
            : isNotFound
              ? 'Não foi possível localizar o arquivo vinculado. Uma cópia atualizada foi baixada; clique em "Permitir acesso ao arquivo" para selecionar novamente.'
              : 'O navegador não permitiu gravar diretamente no arquivo. Uma cópia atualizada foi baixada; clique em "Permitir acesso ao arquivo" para autorizar.',
          blockedByIframe: isSecurityError || iframeBlockedRef.current,
        });
      }
    },
    [fileName, sheetName, hasHeaderRow, headerValues, disciplinasCatalog, examTypesCatalog]
  );

  const handleLinkSaveFile = useCallback(async () => {
    const suggested = fileName ?? 'controle_provas.xls';
    const targetSheet = sheetName ?? 'provas';
    const bytes = buildWorkbookBytes(exams, {
      fileName: suggested,
      originalWorkbook: workbookRef.current,
      sheetName: targetSheet,
      hasHeaderRow,
      headerValues,
      disciplinasCatalog,
      examTypesCatalog,
    });

    const outcome = await trySaveAsWithFileSystemPicker(suggested, bytes);
    if (outcome.status === 'saved') {
      fileHandleRef.current = outcome.handle;
      setHasWritableHandle(true);
      isSampleRef.current = false;
      iframeBlockedRef.current = false;
      setFileName(outcome.handle.name);
      setSaveState({status: 'saved', savedAt: formatCurrentTime()});
      return;
    }

    if (outcome.status === 'cancelled') {
      return;
    }

    if (outcome.blockedByIframe) {
      iframeBlockedRef.current = true;
    }
    triggerBrowserDownload(bytes, suggested);
    setSaveState({
      status: 'permission_needed',
      reason: outcome.reason,
      blockedByIframe: outcome.blockedByIframe || iframeBlockedRef.current,
    });
  }, [
    exams,
    fileName,
    sheetName,
    hasHeaderRow,
    headerValues,
    disciplinasCatalog,
    examTypesCatalog,
  ]);

  const handleRequestFileAccess = useCallback(async () => {
    const existingHandle = fileHandleRef.current;

    if (existingHandle) {
      const perm = await requestFileHandlePermission(existingHandle);
      if (perm === 'granted') {
        setHasWritableHandle(true);
        iframeBlockedRef.current = false;
        const targetFileName = fileName ?? existingHandle.name ?? 'controle_provas.xls';
        const targetSheetName = sheetName ?? 'provas';
        const bytes = buildWorkbookBytes(exams, {
          fileName: targetFileName,
          originalWorkbook: workbookRef.current,
          sheetName: targetSheetName,
          hasHeaderRow,
          headerValues,
          disciplinasCatalog,
          examTypesCatalog,
        });
        try {
          const ok = await writeBufferToFileHandle(existingHandle, bytes);
          if (ok) {
            setSaveState({status: 'saved', savedAt: formatCurrentTime()});
            return;
          }
        } catch {
          // Fall back to save picker below
        }
      }
    }
    await handleLinkSaveFile();
  }, [
    exams,
    fileName,
    sheetName,
    hasHeaderRow,
    headerValues,
    disciplinasCatalog,
    examTypesCatalog,
    handleLinkSaveFile,
  ]);

  const handleHeaderSaveClick = async () => {
    if (fileHandleRef.current && hasWritableHandle) {
      await autoSaveToFile(exams);
      return;
    }
    await handleRequestFileAccess();
  };

  const handleLoadSample = () => {
    const sample = buildSampleExams(new Date());
    const catalog = buildSampleCatalog();
    workbookRef.current = null;
    fileHandleRef.current = null;
    isSampleRef.current = true;
    setHasWritableHandle(false);
    setSaveState({status: 'idle'});
    setExams(sample);
    setDisciplinasCatalog(catalog.disciplinasCatalog);
    setExamTypesCatalog(catalog.examTypesCatalog);
    setPrintConfig(DEFAULT_PRINT_CONFIG);
    setFileName('exemplo_provas.xls');
    setSheetName('provas');
    setHasHeaderRow(true);
    setHeaderValues(DEFAULT_HEADERS);
    setWarnings([]);
    setErrorMessage(null);
    setSearchQuery('');
    setSerieFilter('ALL');
    setStatusFilter('ALL');
    setSelectedExamId(null);
    setIsCreateModalOpen(false);
    setCurrentMonthDate(pickInitialMonthForExams(sample));
  };

  const handleClearSpreadsheet = () => {
    workbookRef.current = null;
    fileHandleRef.current = null;
    iframeBlockedRef.current = false;
    isSampleRef.current = false;
    setHasWritableHandle(false);
    setSaveState({status: 'idle'});
    setExams([]);
    setDisciplinasCatalog([]);
    setExamTypesCatalog([]);
    setPrintConfig(DEFAULT_PRINT_CONFIG);
    setFileName(null);
    setSheetName(null);
    setHasHeaderRow(true);
    setHeaderValues(DEFAULT_HEADERS);
    setWarnings([]);
    setErrorMessage(null);
    setSelectedExamId(null);
    setIsCreateModalOpen(false);
    setSearchQuery('');
    setSerieFilter('ALL');
    setStatusFilter('ALL');
  };

  const handleCreateNewXls = useCallback(async () => {
    const defaultName = 'controle_provas.xls';
    const bytes = createNewWorkbookBytes(defaultName);
    const outcome = await trySaveAsWithFileSystemPicker(defaultName, bytes);

    if (outcome.status === 'cancelled') {
      return;
    }

    const shouldLoadIntoApp = !fileName || isSampleRef.current;

    if (outcome.status === 'saved') {
      if (shouldLoadIntoApp) {
        let createdFile: File;
        try {
          createdFile = await outcome.handle.getFile();
        } catch {
          createdFile = new File([new Uint8Array(bytes)], outcome.handle.name, {
            type: 'application/vnd.ms-excel',
          });
        }
        await loadParsedFile(createdFile, outcome.handle);
      }
      const msg = `Arquivo "${outcome.handle.name}" criado com as abas Provas, Disciplinas, Tipos e Imprimir.`;
      setReminderSentToast(msg);
      window.setTimeout(() => {
        setReminderSentToast((prev) => (prev === msg ? null : prev));
      }, 6000);
      return;
    }

    if (outcome.blockedByIframe) {
      iframeBlockedRef.current = true;
    }
    triggerBrowserDownload(bytes, defaultName);

    if (shouldLoadIntoApp) {
      const createdFile = new File([new Uint8Array(bytes)], defaultName, {
        type: 'application/vnd.ms-excel',
      });
      await loadParsedFile(createdFile, null, {
        blockedByIframe: outcome.blockedByIframe || iframeBlockedRef.current,
      });
    }

    const msg = `Arquivo "${defaultName}" criado e baixado com as abas Provas, Disciplinas, Tipos e Imprimir.`;
    setReminderSentToast(msg);
    window.setTimeout(() => {
      setReminderSentToast((prev) => (prev === msg ? null : prev));
    }, 6000);
  }, [fileName, loadParsedFile]);

  const handleSaveExam = async (values: ExamFormValues, existingExamId?: string) => {
    let nextExams: ExamRecord[];
    let nextFileName = fileName;
    let nextSheetName = sheetName;

    if (existingExamId) {
      nextExams = exams.map((item) =>
        item.id === existingExamId
          ? {
              ...item,
              serie: values.serie,
              tipoProva: values.tipoProva,
              dataProva: values.dataProva,
              dataProvaRaw: formatDatePtBr(values.dataProva, ''),
              dataLembrete: values.dataLembrete,
              dataLembreteRaw: formatDatePtBr(values.dataLembrete, ''),
              disciplina: values.disciplina,
              professor: values.professor,
              celularProfessor: values.celularProfessor,
              situacao: values.situacao,
              situacaoRaw: values.situacao,
              lembreteEnviado: values.lembreteEnviado,
            }
          : item
      );
    } else {
      const nextRowNumber =
        exams.length > 0
          ? Math.max(...exams.map((e) => e.rowNumber)) + 1
          : hasHeaderRow
            ? 2
            : 1;
      const newRecord: ExamRecord = {
        id: `exam-${Date.now()}-${Math.random().toString(36).slice(2, 7)}`,
        rowNumber: nextRowNumber,
        serie: values.serie,
        tipoProva: values.tipoProva,
        dataProva: values.dataProva,
        dataProvaRaw: formatDatePtBr(values.dataProva, ''),
        dataLembrete: values.dataLembrete,
        dataLembreteRaw: formatDatePtBr(values.dataLembrete, ''),
        disciplina: values.disciplina,
        professor: values.professor,
        celularProfessor: values.celularProfessor,
        situacao: values.situacao,
        situacaoRaw: values.situacao,
        lembreteEnviado: values.lembreteEnviado,
      };
      nextExams = [...exams, newRecord];

      if (!nextFileName) {
        nextFileName = 'controle_provas.xls';
        nextSheetName = 'provas';
        setFileName(nextFileName);
        setSheetName(nextSheetName);
        setHasHeaderRow(true);
        setHeaderValues(DEFAULT_HEADERS);
      }
    }

    setExams(nextExams);
    await autoSaveToFile(nextExams, {
      fileName: nextFileName ?? undefined,
      sheetName: nextSheetName ?? undefined,
    });
  };

  const handleDeleteExam = useCallback(
    async (examId: string) => {
      const nextExams = exams.filter((item) => item.id !== examId);
      setExams(nextExams);
      setSelectedExamId((prev) => (prev === examId ? null : prev));
      await autoSaveToFile(nextExams);
    },
    [exams, autoSaveToFile]
  );

  const handleMarkReminderSent = useCallback(
    async (examId: string, recipientLabel?: string) => {
      const nextExams = exams.map((item) =>
        item.id === examId ? {...item, lembreteEnviado: true} : item
      );
      setExams(nextExams);
      await autoSaveToFile(nextExams);

      if (recipientLabel) {
        const toastMsg = `Lembrete aberto no WhatsApp para ${recipientLabel} e marcado como enviado.`;
        setReminderSentToast(toastMsg);
        window.setTimeout(() => {
          setReminderSentToast((prev) => (prev === toastMsg ? null : prev));
        }, 5000);
      }
    },
    [exams, autoSaveToFile]
  );

  const handleExportXls = () => {
    if (exams.length === 0) return;
    exportExamsToXls(
      exams,
      fileName ?? undefined,
      workbookRef.current,
      sheetName ?? 'provas',
      hasHeaderRow,
      headerValues,
      disciplinasCatalog,
      examTypesCatalog
    );
  };

  const knownProfessorPhones = useMemo(() => {
    const map: Record<string, string> = {};
    for (const exam of exams) {
      if (exam.professor && exam.celularProfessor) {
        map[exam.professor.trim().toLowerCase()] = exam.celularProfessor.trim();
      }
    }
    for (const entry of disciplinasCatalog) {
      if (entry.professor && entry.celular) {
        map[entry.professor.trim().toLowerCase()] = entry.celular.trim();
      }
    }
    return map;
  }, [exams, disciplinasCatalog]);

  const uniqueSeries = useMemo(() => {
    return Array.from(new Set(exams.map((e) => e.serie))).sort((a, b) =>
      a.localeCompare(b, 'pt-BR')
    );
  }, [exams]);

  const statusCounts = useMemo(() => {
    const counts: Record<ExamStatus, number> = {A: 0, R: 0, I: 0, F: 0};
    for (const exam of exams) {
      counts[exam.situacao] += 1;
    }
    return counts;
  }, [exams]);

  const filteredExams = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return exams.filter((exam) => {
      if (statusFilter !== 'ALL' && exam.situacao !== statusFilter) {
        return false;
      }
      if (serieFilter !== 'ALL' && exam.serie !== serieFilter) {
        return false;
      }
      if (q) {
        const haystack =
          `${exam.serie} ${exam.tipoProva} ${exam.disciplina} ${exam.professor} ${exam.celularProfessor}`.toLowerCase();
        if (!haystack.includes(q)) {
          return false;
        }
      }
      return true;
    });
  }, [exams, statusFilter, serieFilter, searchQuery]);

  const selectedExam = useMemo(
    () => exams.find((e) => e.id === selectedExamId) ?? null,
    [exams, selectedExamId]
  );

  const openCreateModal = (dateIso?: string) => {
    setSelectedExamId(null);
    setCreateModalDateIso(dateIso ?? getTodayIso());
    setIsCreateModalOpen(true);
  };

  return (
    <div className="min-h-screen bg-slate-50 text-slate-900 flex flex-col">
      {/* Top Bar: 3-zone contract separated by gap-8 */}
      <header className="bg-white border-b border-slate-200 sticky top-0 z-30">
        <div className="max-w-[1440px] mx-auto px-4 sm:px-6 lg:px-8 h-16 flex items-center justify-between gap-8">
          {/* Zone 1: Brand Title & Subtitle */}
          <div className="flex flex-col justify-center shrink-0 leading-tight">
            <h1 className="text-lg font-bold tracking-tight text-slate-900 whitespace-nowrap">
              Controle de Provas
            </h1>
            <p className="text-xs font-medium text-slate-500 whitespace-nowrap">
              Criado por Prof. Grossi - Física
            </p>
          </div>

          {/* Zone 2: Clean single-line navigation links */}
          <nav aria-label="Navegação principal" className="flex items-center gap-6 overflow-x-auto">
            <button
              type="button"
              disabled={!fileName}
              onClick={() => setActiveView('calendar')}
              className={`text-sm font-medium py-1 transition-colors whitespace-nowrap shrink-0 border-b-2 disabled:opacity-40 disabled:cursor-not-allowed ${
                activeView === 'calendar' && fileName
                  ? 'text-slate-900 border-blue-700 cursor-pointer'
                  : 'text-slate-600 border-transparent hover:text-slate-900 cursor-pointer'
              }`}
            >
              Calendário
            </button>
            <button
              type="button"
              disabled={!fileName}
              onClick={() => setActiveView('table')}
              className={`text-sm font-medium py-1 transition-colors whitespace-nowrap shrink-0 border-b-2 disabled:opacity-40 disabled:cursor-not-allowed ${
                activeView === 'table' && fileName
                  ? 'text-slate-900 border-blue-700 cursor-pointer'
                  : 'text-slate-600 border-transparent hover:text-slate-900 cursor-pointer'
              }`}
            >
              Tabela de Provas
            </button>
            <button
              type="button"
              disabled={!fileName}
              onClick={() => setActiveView('reminders')}
              className={`text-sm font-medium py-1 transition-colors whitespace-nowrap shrink-0 border-b-2 disabled:opacity-40 disabled:cursor-not-allowed ${
                activeView === 'reminders' && fileName
                  ? 'text-slate-900 border-blue-700 cursor-pointer'
                  : 'text-slate-600 border-transparent hover:text-slate-900 cursor-pointer'
              }`}
            >
              Lembretes
            </button>
          </nav>
          {/* Zone 3: Primary Action - Salvar alterações */}
          <div className="flex items-center gap-3 shrink-0">
            <button
              type="button"
              disabled={exams.length === 0 && !fileName}
              onClick={handleHeaderSaveClick}
              className="inline-flex items-center gap-2 px-4 py-2 text-xs font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded-lg transition-colors cursor-pointer disabled:opacity-50 disabled:cursor-not-allowed whitespace-nowrap shrink-0"
            >
              <HardDrive className="w-3.5 h-3.5" aria-hidden="true" />
              Salvar alterações
            </button>
          </div>
        </div>
      </header>

      {/* Main Workspace */}
      <main className="flex-1 max-w-[1440px] w-full mx-auto px-4 sm:px-6 lg:px-8 py-6 space-y-5">
        {reminderSentToast && (
          <div
            role="status"
            className="flex items-center gap-2.5 rounded-xl border border-emerald-200 bg-emerald-50 px-4 py-3 text-xs font-medium text-emerald-900"
          >
            <CheckCircle2 className="w-4 h-4 text-emerald-700 shrink-0" aria-hidden="true" />
            <span>{reminderSentToast}</span>
          </div>
        )}
        {fileName !== null && saveState.status === 'permission_needed' && (
          <div
            role="status"
            className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3 rounded-xl border border-amber-300 bg-amber-50 px-4 py-3 text-xs text-amber-950"
          >
            <div className="flex items-start sm:items-center gap-2.5">
              <ShieldAlert
                className="w-4 h-4 text-amber-700 shrink-0 mt-0.5 sm:mt-0"
                aria-hidden="true"
              />
              <span>{saveState.reason}</span>
            </div>
            <div className="flex flex-wrap items-center gap-2 shrink-0">
              {saveState.blockedByIframe && typeof window !== 'undefined' && (
                <a
                  href={window.location.href}
                  target="_blank"
                  rel="noopener noreferrer"
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-blue-800 bg-white border border-blue-200 hover:bg-blue-50 rounded-lg transition-colors whitespace-nowrap"
                >
                  <ExternalLink className="w-3.5 h-3.5" aria-hidden="true" />
                  Abrir em nova aba
                </a>
              )}
              <button
                type="button"
                onClick={handleRequestFileAccess}
                className="inline-flex items-center gap-1.5 px-3.5 py-1.5 text-xs font-semibold text-white bg-amber-700 hover:bg-amber-800 rounded-lg transition-colors cursor-pointer whitespace-nowrap"
              >
                Permitir acesso ao arquivo
              </button>
            </div>
          </div>
        )}
        {fileName === null ? (
          <SpreadsheetImporter
            fileName={fileName}
            sheetName={sheetName}
            totalExams={exams.length}
            warnings={warnings}
            errorMessage={errorMessage}
            isLoading={isLoading}
            hasWritableHandle={hasWritableHandle}
            saveState={saveState}
            onOpenFileClick={handleOpenFileClick}
            onFileInputSelected={handleFileInputSelected}
            onFileDropped={handleFileDropped}
            onLoadSample={handleLoadSample}
            onCreateNewXls={handleCreateNewXls}
            onExportXls={handleExportXls}
            onClearSpreadsheet={handleClearSpreadsheet}
            onRequestFileAccess={handleRequestFileAccess}
            fileInputRef={fileInputRef}
          />
        ) : (
          <>
            {/* 1. Active View (Calendário / Tabela / Lembretes) */}
            {activeView === 'calendar' && (
              <div className="space-y-3">
                <div className="flex items-center justify-end">
                  <button
                    type="button"
                    onClick={() => openCreateModal()}
                    className="inline-flex items-center gap-1.5 px-4 py-2 text-xs font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded-lg transition-colors cursor-pointer whitespace-nowrap shrink-0"
                  >
                    <Plus className="w-3.5 h-3.5" aria-hidden="true" />
                    Nova prova
                  </button>
                </div>

                <ExamCalendar
                  exams={filteredExams}
                  examTypesCatalog={examTypesCatalog}
                  printConfig={
                    workbookRef.current ? parseImprimirSheet(workbookRef.current) : printConfig
                  }
                  getLatestPrintConfig={() =>
                    workbookRef.current ? parseImprimirSheet(workbookRef.current) : printConfig
                  }
                  currentMonthDate={currentMonthDate}
                  onChangeMonth={setCurrentMonthDate}
                  onSelectExam={(exam) => {
                    setIsCreateModalOpen(false);
                    setSelectedExamId(exam.id);
                  }}
                  onCreateExamOnDate={(dateIso) => openCreateModal(dateIso)}
                  hasLoadedFile={fileName !== null}
                  onOpenFileClick={handleOpenFileClick}
                />
              </div>
            )}

            {activeView === 'table' && (
              <ExamTableView
                exams={filteredExams}
                onSelectExam={(exam) => {
                  setIsCreateModalOpen(false);
                  setSelectedExamId(exam.id);
                }}
                onOpenFileClick={handleOpenFileClick}
              />
            )}

            {activeView === 'reminders' && (
              <RemindersView
                exams={filteredExams.filter(
                  (exam) => exam.situacao === 'A' && !exam.lembreteEnviado
                )}
                hasAnyExams={exams.length > 0}
                onSelectExam={(exam) => {
                  setIsCreateModalOpen(false);
                  setSelectedExamId(exam.id);
                }}
                onMarkReminderSent={handleMarkReminderSent}
                onOpenFileClick={handleOpenFileClick}
              />
            )}

            {/* 2. Filters & Status Summary Toolbar (Setor buscar) */}
            {exams.length > 0 && (
              <section
                aria-label="Filtros e resumo de situação"
                className="bg-white border border-slate-200 rounded-xl px-5 py-3.5 flex flex-col xl:flex-row xl:items-center xl:justify-between gap-4"
              >
                <div className="flex flex-col sm:flex-row sm:items-center gap-3 flex-1">
                  <div className="relative flex-1 max-w-sm">
                    <Search
                      className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none"
                      aria-hidden="true"
                    />
                    <input
                      type="search"
                      value={searchQuery}
                      onChange={(e) => setSearchQuery(e.target.value)}
                      placeholder="Buscar disciplina, série, professor..."
                      aria-label="Buscar provas"
                      className="w-full pl-9 pr-3 py-1.5 text-sm bg-slate-50 border border-slate-200 rounded-lg text-slate-900 placeholder:text-slate-400 focus:bg-white focus:outline-none focus:border-blue-600"
                    />
                  </div>

                  <select
                    value={serieFilter}
                    onChange={(e) => setSerieFilter(e.target.value)}
                    aria-label="Filtrar por série"
                    className="px-3 py-1.5 text-sm bg-slate-50 border border-slate-200 rounded-lg text-slate-800 focus:bg-white focus:outline-none focus:border-blue-600 cursor-pointer"
                  >
                    <option value="ALL">Todas as séries</option>
                    {uniqueSeries.map((serie) => (
                      <option key={serie} value={serie}>
                        {serie}
                      </option>
                    ))}
                  </select>
                </div>

                {/* Segmented Status Filter */}
                <div className="flex items-center gap-1 p-1 bg-slate-100 rounded-lg overflow-x-auto">
                  <button
                    type="button"
                    onClick={() => setStatusFilter('ALL')}
                    className={`px-3 py-1.5 text-xs font-medium rounded-md transition-colors cursor-pointer whitespace-nowrap shrink-0 tabular-nums ${
                      statusFilter === 'ALL'
                        ? 'bg-white text-slate-900 shadow-xs'
                        : 'text-slate-600 hover:text-slate-900'
                    }`}
                  >
                    Todas ({exams.length})
                  </button>
                  {STATUS_ORDER.map((code) => {
                    const meta = STATUS_META[code];
                    const isActive = statusFilter === code;
                    return (
                      <button
                        key={code}
                        type="button"
                        onClick={() => setStatusFilter(code)}
                        className={`inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium rounded-md transition-colors cursor-pointer whitespace-nowrap shrink-0 tabular-nums ${
                          isActive
                            ? 'bg-white text-slate-900 shadow-xs'
                            : 'text-slate-600 hover:text-slate-900'
                        }`}
                      >
                        <span
                          className={`w-2 h-2 rounded-sm ${meta.swatchClass}`}
                          aria-hidden="true"
                        />
                        <span>{meta.label}</span>
                        <span>({statusCounts[code]})</span>
                      </button>
                    );
                  })}
                </div>
              </section>
            )}

            {/* 3. Sector for opening & auto-saving local .xls spreadsheet */}
            <SpreadsheetImporter
              fileName={fileName}
              sheetName={sheetName}
              totalExams={exams.length}
              warnings={warnings}
              errorMessage={errorMessage}
              isLoading={isLoading}
              hasWritableHandle={hasWritableHandle}
              saveState={saveState}
              onOpenFileClick={handleOpenFileClick}
              onFileInputSelected={handleFileInputSelected}
              onFileDropped={handleFileDropped}
              onLoadSample={handleLoadSample}
              onCreateNewXls={handleCreateNewXls}
              onExportXls={handleExportXls}
              onClearSpreadsheet={handleClearSpreadsheet}
              onRequestFileAccess={handleRequestFileAccess}
              fileInputRef={fileInputRef}
            />
          </>
        )}
      </main>

      {/* Exam Details / Edit / Create Modal */}
      <ExamDetailModal
        exam={isCreateModalOpen ? null : selectedExam}
        isCreateMode={isCreateModalOpen}
        initialDateIso={createModalDateIso}
        disciplinasCatalog={disciplinasCatalog}
        examTypesCatalog={examTypesCatalog}
        knownProfessorPhones={knownProfessorPhones}
        onClose={() => {
          setSelectedExamId(null);
          setIsCreateModalOpen(false);
        }}
        onSaveExam={handleSaveExam}
        onDeleteExam={handleDeleteExam}
        onMarkReminderSent={handleMarkReminderSent}
      />
    </div>
  );
}
