import React, {useRef, useState} from 'react';
import {
  AlertCircle,
  CheckCircle2,
  Download,
  ExternalLink,
  FilePlus2,
  FileSpreadsheet,
  FolderOpen,
  HardDrive,
  Loader2,
  RefreshCw,
  ShieldAlert,
  X,
} from 'lucide-react';
import {downloadTemplateXls} from '../utils/xlsParser';

export type FileSaveState =
  | {status: 'idle'}
  | {status: 'saving'}
  | {status: 'saved'; savedAt: string; viaDownload?: boolean}
  | {status: 'reloaded'; reloadedAt: string}
  | {status: 'permission_needed'; reason: string; blockedByIframe?: boolean}
  | {status: 'readonly_fallback'; reason: string}
  | {status: 'error'; message: string};

interface SpreadsheetImporterProps {
  fileName: string | null;
  sheetName: string | null;
  totalExams: number;
  warnings: string[];
  errorMessage: string | null;
  isLoading: boolean;
  hasWritableHandle: boolean;
  saveState: FileSaveState;
  onOpenFileClick: () => void;
  onFileInputSelected: (file: File) => void;
  onFileDropped: (file: File, dataTransfer: DataTransfer) => void;
  onLoadSample: () => void;
  onCreateNewXls: () => void;
  onExportXls: () => void;
  onClearSpreadsheet: () => void;
  onRequestFileAccess?: () => void;
  accessActionLabel?: string;
  fileInputRef: React.RefObject<HTMLInputElement | null>;
}

const COLUMN_SCHEMA = [
  {col: 'A', label: 'Série'},
  {col: 'B', label: 'Tipo de prova'},
  {col: 'C', label: 'Data da prova'},
  {col: 'D', label: 'Data de enviar o lembrete'},
  {col: 'E', label: 'Disciplina'},
  {col: 'F', label: 'Professor responsável'},
  {col: 'G', label: 'Celular do professor'},
  {col: 'H', label: 'Situação'},
  {col: 'I', label: 'Lembrete enviado (S/N)'},
];

export const SpreadsheetImporter: React.FC<SpreadsheetImporterProps> = ({
  fileName,
  sheetName,
  totalExams,
  warnings,
  errorMessage,
  isLoading,
  hasWritableHandle,
  saveState,
  onOpenFileClick,
  onFileInputSelected,
  onFileDropped,
  onLoadSample,
  onCreateNewXls,
  onExportXls,
  onClearSpreadsheet,
  onRequestFileAccess,
  accessActionLabel = 'Permitir acesso ao arquivo',
  fileInputRef,
}) => {
  const [isDragging, setIsDragging] = useState(false);
  const [showSchema, setShowSchema] = useState(false);
  const localDropRef = useRef<HTMLDivElement>(null);

  const handleInputChange = (event: React.ChangeEvent<HTMLInputElement>) => {
    const file = event.target.files?.[0];
    if (file) {
      onFileInputSelected(file);
    }
    event.target.value = '';
  };

  const handleDragOver = (event: React.DragEvent<HTMLDivElement>) => {
    event.preventDefault();
    event.stopPropagation();
    if (!isDragging) {
      setIsDragging(true);
    }
  };

  const handleDragLeave = (event: React.DragEvent<HTMLDivElement>) => {
    event.preventDefault();
    event.stopPropagation();
    if (localDropRef.current && !localDropRef.current.contains(event.relatedTarget as Node)) {
      setIsDragging(false);
    }
  };

  const handleDrop = (event: React.DragEvent<HTMLDivElement>) => {
    event.preventDefault();
    event.stopPropagation();
    setIsDragging(false);
    const file = event.dataTransfer.files?.[0];
    if (file) {
      onFileDropped(file, event.dataTransfer);
    }
  };

  const renderSaveFeedback = () => {
    if (saveState.status === 'saving') {
      return (
        <span className="inline-flex items-center gap-1.5 text-xs text-blue-700 font-medium">
          <Loader2 className="w-3.5 h-3.5 animate-spin" aria-hidden="true" />
          Salvando alterações no arquivo...
        </span>
      );
    }
    if (saveState.status === 'saved') {
      return (
        <span className="inline-flex items-center gap-1.5 text-xs text-slate-600 tabular-nums">
          <CheckCircle2 className="w-3.5 h-3.5 text-blue-700 shrink-0" aria-hidden="true" />
          {saveState.viaDownload
            ? `Arquivo .xls atualizado salvo automaticamente (Downloads) às ${saveState.savedAt}`
            : `Salvo automaticamente no arquivo às ${saveState.savedAt}`}
        </span>
      );
    }
    if (saveState.status === 'reloaded') {
      return (
        <span className="inline-flex items-center gap-1.5 text-xs text-slate-600 tabular-nums">
          <CheckCircle2 className="w-3.5 h-3.5 text-blue-700 shrink-0" aria-hidden="true" />
          Provas recarregadas do arquivo .xls às {saveState.reloadedAt}
        </span>
      );
    }
    if (saveState.status === 'permission_needed') {
      return (
        <div className="flex flex-wrap items-center gap-x-2.5 gap-y-1 text-xs text-amber-800">
          <span className="inline-flex items-center gap-1.5 font-medium">
            <ShieldAlert className="w-3.5 h-3.5 text-amber-600 shrink-0" aria-hidden="true" />
            {saveState.reason}
          </span>
          {saveState.blockedByIframe && typeof window !== 'undefined' && (
            <a
              href={window.location.href}
              target="_blank"
              rel="noopener noreferrer"
              className="inline-flex items-center gap-1 font-semibold text-blue-700 hover:text-blue-800 underline underline-offset-2 whitespace-nowrap"
            >
              <ExternalLink className="w-3 h-3" aria-hidden="true" />
              Abrir em nova aba
            </a>
          )}
        </div>
      );
    }
    if (saveState.status === 'error') {
      return (
        <span className="inline-flex items-center gap-1.5 text-xs text-red-700 font-medium">
          <AlertCircle className="w-3.5 h-3.5 shrink-0" aria-hidden="true" />
          {saveState.message}
        </span>
      );
    }
    if (hasWritableHandle) {
      return (
        <span className="inline-flex items-center gap-1.5 text-xs text-slate-600">
          <HardDrive className="w-3.5 h-3.5 text-blue-700 shrink-0" aria-hidden="true" />
          Salvamento automático direto no arquivo local após qualquer alteração
        </span>
      );
    }
    return (
      <span className="text-xs text-slate-500">
        {saveState.status === 'readonly_fallback'
          ? saveState.reason
          : 'Qualquer alteração salva automaticamente o arquivo .xls atualizado (use Permitir acesso ao arquivo para gravar direto no original).'}
      </span>
    );
  };

  return (
    <section
      aria-label="Abertura e salvamento de planilha local"
      className="bg-white border border-slate-200 rounded-xl p-5 sm:p-6"
    >
      <input
        ref={fileInputRef}
        type="file"
        accept=".xls,.xlsx,.xlsm,.ods"
        onChange={handleInputChange}
        className="sr-only"
        aria-label="Selecionar planilha local .xls"
      />

      {!fileName ? (
        <div
          ref={localDropRef}
          onDragOver={handleDragOver}
          onDragLeave={handleDragLeave}
          onDrop={handleDrop}
          className={`rounded-lg border border-dashed transition-colors p-6 sm:p-7 ${
            isDragging
              ? 'border-blue-600 bg-blue-50/50'
              : 'border-slate-300 bg-slate-50/60 hover:border-slate-400'
          }`}
        >
          <div className="flex flex-col lg:flex-row lg:items-center lg:justify-between gap-6">
            <div className="space-y-2 max-w-2xl">
              <div className="flex items-center gap-2.5 text-slate-900">
                <FolderOpen className="w-5 h-5 text-blue-700 shrink-0" aria-hidden="true" />
                <h2 className="text-base sm:text-lg font-semibold tracking-tight">
                  Abrir planilha local (.xls) para continuar
                </h2>
              </div>
              <p className="text-sm text-slate-600 leading-relaxed">
                Para visualizar e gerenciar as provas, selecione sua planilha{' '}
                <span className="font-mono text-xs text-slate-800">.xls</span> do computador ou crie
                um novo arquivo. O aplicativo lê a aba{' '}
                <span className="font-mono text-xs font-medium text-slate-900">provas</span> e
                salva as alterações diretamente no arquivo durante o uso.
              </p>

              <div className="pt-1 flex flex-wrap items-center gap-x-4 gap-y-2 text-xs text-slate-500">
                <button
                  type="button"
                  onClick={() => setShowSchema((prev) => !prev)}
                  className="font-medium text-slate-700 hover:text-slate-900 underline underline-offset-4 cursor-pointer whitespace-nowrap shrink-0"
                >
                  {showSchema
                    ? 'Ocultar estrutura das colunas'
                    : 'Ver estrutura esperada (Colunas A–I)'}
                </button>
                <span aria-hidden="true" className="text-slate-300">
                  ·
                </span>
                <button
                  type="button"
                  onClick={downloadTemplateXls}
                  className="inline-flex items-center gap-1.5 font-medium text-slate-700 hover:text-slate-900 cursor-pointer whitespace-nowrap shrink-0"
                >
                  <Download className="w-3.5 h-3.5" aria-hidden="true" />
                  Baixar modelo .xls
                </button>
                <span aria-hidden="true" className="text-slate-300">
                  ·
                </span>
                <button
                  type="button"
                  onClick={onLoadSample}
                  className="font-medium text-blue-700 hover:text-blue-800 cursor-pointer whitespace-nowrap shrink-0"
                >
                  Carregar exemplo editável
                </button>
              </div>
            </div>

            <div className="flex flex-wrap items-center gap-3 shrink-0">
              <button
                type="button"
                disabled={isLoading}
                onClick={onCreateNewXls}
                className="inline-flex items-center justify-center gap-2 px-4 py-2.5 text-sm font-semibold text-slate-800 bg-white border border-slate-300 hover:bg-slate-50 rounded-lg transition-colors cursor-pointer disabled:opacity-60 whitespace-nowrap shrink-0 focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-blue-700"
              >
                <FilePlus2 className="w-4 h-4 text-blue-700" aria-hidden="true" />
                Criar arquivo .xls
              </button>

              <button
                type="button"
                disabled={isLoading}
                onClick={onOpenFileClick}
                className="inline-flex items-center justify-center gap-2 px-5 py-2.5 text-sm font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded-lg transition-colors cursor-pointer disabled:opacity-60 whitespace-nowrap shrink-0 focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-blue-700"
              >
                <FileSpreadsheet className="w-4 h-4" aria-hidden="true" />
                {isLoading ? 'Lendo planilha...' : 'Selecionar planilha .xls'}
              </button>
            </div>
          </div>

          {showSchema && (
            <div className="mt-5 pt-5 border-t border-slate-200">
              <p className="text-xs font-medium text-slate-700 mb-3">
                Layout esperado na aba <span className="font-mono">provas</span>:
              </p>
              <div className="grid grid-cols-2 sm:grid-cols-4 gap-x-6 gap-y-2 text-xs">
                {COLUMN_SCHEMA.map((item) => (
                  <div
                    key={item.col}
                    className="flex items-baseline gap-2 py-1 border-b border-slate-200/70"
                  >
                    <span className="font-mono font-semibold text-blue-700 shrink-0">
                      Col {item.col}
                    </span>
                    <span className="text-slate-700 truncate" title={item.label}>
                      {item.label}
                    </span>
                  </div>
                ))}
              </div>
            </div>
          )}
        </div>
      ) : (
        <div
          ref={localDropRef}
          onDragOver={handleDragOver}
          onDragLeave={handleDragLeave}
          onDrop={handleDrop}
          className={`flex flex-col lg:flex-row lg:items-center lg:justify-between gap-4 transition-colors ${
            isDragging ? 'bg-blue-50/40 rounded-lg' : ''
          }`}
        >
          <div className="flex items-start sm:items-center gap-3.5 min-w-0">
            <div className="w-10 h-10 rounded-lg bg-slate-100 border border-slate-200 flex items-center justify-center shrink-0">
              <FileSpreadsheet className="w-5 h-5 text-blue-700" aria-hidden="true" />
            </div>
            <div className="min-w-0">
              <div className="flex flex-wrap items-center gap-x-2.5 gap-y-1">
                <h2 className="text-sm sm:text-base font-semibold text-slate-900 truncate">
                  {fileName}
                </h2>
                <span className="text-slate-300" aria-hidden="true">
                  ·
                </span>
                <span className="text-xs text-slate-600 tabular-nums">
                  Aba <span className="font-mono text-slate-800">{sheetName ?? 'provas'}</span>
                </span>
                <span className="text-slate-300" aria-hidden="true">
                  ·
                </span>
                <span className="text-xs font-medium text-slate-700 tabular-nums">
                  {totalExams} {totalExams === 1 ? 'prova' : 'provas'}
                </span>
              </div>
              <div className="mt-0.5">{renderSaveFeedback()}</div>
            </div>
          </div>

          <div className="flex flex-wrap items-center gap-2.5 shrink-0">
            {!hasWritableHandle && onRequestFileAccess && (
              <button
                type="button"
                onClick={onRequestFileAccess}
                className="inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-semibold text-amber-900 bg-amber-50 border border-amber-300 hover:bg-amber-100 rounded-lg transition-colors cursor-pointer whitespace-nowrap shrink-0"
              >
                <ShieldAlert className="w-3.5 h-3.5 text-amber-700" aria-hidden="true" />
                {accessActionLabel}
              </button>
            )}

            <button
              type="button"
              onClick={onCreateNewXls}
              className="inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-lg transition-colors cursor-pointer whitespace-nowrap shrink-0"
            >
              <FilePlus2 className="w-3.5 h-3.5 text-blue-700" aria-hidden="true" />
              Criar arquivo .xls
            </button>

            <button
              type="button"
              onClick={onOpenFileClick}
              className="inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-lg transition-colors cursor-pointer whitespace-nowrap shrink-0"
            >
              <RefreshCw className="w-3.5 h-3.5" aria-hidden="true" />
              Trocar planilha
            </button>

            <button
              type="button"
              onClick={onExportXls}
              className="inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-lg transition-colors cursor-pointer whitespace-nowrap shrink-0"
            >
              <Download className="w-3.5 h-3.5" aria-hidden="true" />
              Baixar .xls
            </button>

            <button
              type="button"
              onClick={onClearSpreadsheet}
              title="Fechar planilha"
              className="inline-flex items-center gap-1 px-3 py-2 text-xs font-medium text-slate-500 hover:text-slate-900 hover:bg-slate-100 rounded-lg transition-colors cursor-pointer whitespace-nowrap shrink-0"
            >
              <X className="w-3.5 h-3.5" aria-hidden="true" />
              Fechar
            </button>
          </div>
        </div>
      )}

      {errorMessage && (
        <div
          role="alert"
          className="mt-4 flex items-start gap-2.5 rounded-lg border border-red-200 bg-red-50 px-4 py-3 text-sm text-red-800"
        >
          <AlertCircle className="w-4 h-4 text-red-600 shrink-0 mt-0.5" aria-hidden="true" />
          <div>
            <p className="font-medium">Não foi possível ler a planilha</p>
            <p className="text-xs text-red-700 mt-0.5">{errorMessage}</p>
          </div>
        </div>
      )}

      {warnings.length > 0 && !errorMessage && (
        <div className="mt-4 rounded-lg border border-amber-200 bg-amber-50/80 px-4 py-3 text-xs text-amber-900">
          <p className="font-semibold mb-1">Avisos de leitura ({warnings.length}):</p>
          <ul className="space-y-0.5 list-disc list-inside text-amber-800">
            {warnings.slice(0, 4).map((warn, index) => (
              <li key={index}>{warn}</li>
            ))}
            {warnings.length > 4 && (
              <li>Mais {warnings.length - 4} linha(s) com datas ausentes ou inválidas.</li>
            )}
          </ul>
        </div>
      )}
    </section>
  );
};
