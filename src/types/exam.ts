export type ExamStatus = 'A' | 'R' | 'I' | 'F';

export interface ExamRecord {
  id: string;
  rowNumber: number;
  serie: string;
  tipoProva: string;
  dataProva: string | null;
  dataProvaRaw: string;
  dataLembrete: string | null;
  dataLembreteRaw: string;
  disciplina: string;
  professor: string;
  celularProfessor: string;
  situacao: ExamStatus;
  situacaoRaw: string;
  lembreteEnviado: boolean;
}

export interface DisciplinaCatalogEntry {
  sala: string;
  disciplina: string;
  professor: string;
  celular?: string;
}

export interface ExamTypeCatalogEntry {
  tipo: string;
  sigla: string;
}

export interface PrintConfig {
  colegio: string;
  trimestre: string;
  observacao: string;
}

export interface ParsedSpreadsheetResult {
  fileName: string;
  sheetName: string;
  hasHeaderRow: boolean;
  headerValues: string[];
  exams: ExamRecord[];
  disciplinasCatalog: DisciplinaCatalogEntry[];
  examTypesCatalog: ExamTypeCatalogEntry[];
  printConfig: PrintConfig;
  warnings: string[];
  loadedAt: string;
}

export interface StatusMeta {
  code: ExamStatus;
  label: string;
  shortLabel: string;
  surfaceClass: string;
  borderClass: string;
  textClass: string;
  swatchClass: string;
}

export const STATUS_ORDER: ExamStatus[] = ['A', 'R', 'I', 'F'];

export const STATUS_META: Record<ExamStatus, StatusMeta> = {
  A: {
    code: 'A',
    label: 'Aguardando recebimento',
    shortLabel: 'Aguardando',
    surfaceClass: 'bg-amber-50/90 hover:bg-amber-100/90',
    borderClass: 'border-amber-200',
    textClass: 'text-amber-900',
    swatchClass: 'bg-amber-500',
  },
  R: {
    code: 'R',
    label: 'Recebida',
    shortLabel: 'Recebida',
    surfaceClass: 'bg-blue-50/90 hover:bg-blue-100/90',
    borderClass: 'border-blue-200',
    textClass: 'text-blue-900',
    swatchClass: 'bg-blue-600',
  },
  I: {
    code: 'I',
    label: 'Impressa',
    shortLabel: 'Impressa',
    surfaceClass: 'bg-teal-50/90 hover:bg-teal-100/90',
    borderClass: 'border-teal-200',
    textClass: 'text-teal-900',
    swatchClass: 'bg-teal-600',
  },
  F: {
    code: 'F',
    label: 'Finalizada',
    shortLabel: 'Finalizada',
    surfaceClass: 'bg-purple-50/90 hover:bg-purple-100/90',
    borderClass: 'border-purple-200',
    textClass: 'text-purple-900',
    swatchClass: 'bg-purple-600',
  },
};
