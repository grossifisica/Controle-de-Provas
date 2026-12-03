import * as XLSX from 'xlsx';
import {
  DisciplinaCatalogEntry,
  ExamRecord,
  ExamStatus,
  ExamTypeCatalogEntry,
  ParsedSpreadsheetResult,
  PrintConfig,
  STATUS_META,
} from '../types/exam';

export const DEFAULT_PRINT_CONFIG: PrintConfig = {
  colegio: '',
  trimestre: '',
  observacao: '',
};

export const DEFAULT_HEADERS = [
  'Série',
  'Tipo de prova',
  'Data da prova',
  'Data de enviar o lembrete',
  'Disciplina',
  'Professor responsável',
  'Celular do professor responsável',
  'Situação',
  'Lembrete enviado',
];

function pad2(n: number): string {
  return String(n).padStart(2, '0');
}

function isValidYmd(year: number, month: number, day: number): boolean {
  if (year < 1900 || year > 2100 || month < 1 || month > 12 || day < 1 || day > 31) {
    return false;
  }
  const d = new Date(year, month - 1, day);
  return d.getFullYear() === year && d.getMonth() === month - 1 && d.getDate() === day;
}

export function parseSpreadsheetDate(value: unknown): {iso: string | null; raw: string} {
  if (value === null || value === undefined || value === '') {
    return {iso: null, raw: ''};
  }

  if (typeof value === 'number' && Number.isFinite(value)) {
    const parsed = XLSX.SSF.parse_date_code(value);
    if (parsed && isValidYmd(parsed.y, parsed.m, parsed.d)) {
      const iso = `${parsed.y}-${pad2(parsed.m)}-${pad2(parsed.d)}`;
      return {iso, raw: formatDatePtBr(iso)};
    }
    return {iso: null, raw: String(value)};
  }

  if (value instanceof Date && !Number.isNaN(value.getTime())) {
    const y = value.getFullYear();
    const m = value.getMonth() + 1;
    const d = value.getDate();
    if (isValidYmd(y, m, d)) {
      const iso = `${y}-${pad2(m)}-${pad2(d)}`;
      return {iso, raw: formatDatePtBr(iso)};
    }
  }

  const text = String(value).trim();
  if (!text) {
    return {iso: null, raw: ''};
  }

  const isoMatch = text.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})(?:[T\s].*)?$/);
  if (isoMatch) {
    const y = Number(isoMatch[1]);
    const m = Number(isoMatch[2]);
    const d = Number(isoMatch[3]);
    if (isValidYmd(y, m, d)) {
      return {iso: `${y}-${pad2(m)}-${pad2(d)}`, raw: text};
    }
  }

  const brMatch = text.match(/^(\d{1,2})[/\-.](\d{1,2})[/\-.](\d{2,4})(?:\s.*)?$/);
  if (brMatch) {
    const d = Number(brMatch[1]);
    const m = Number(brMatch[2]);
    let y = Number(brMatch[3]);
    if (y < 100) {
      y += y >= 70 ? 1900 : 2000;
    }
    if (isValidYmd(y, m, d)) {
      return {iso: `${y}-${pad2(m)}-${pad2(d)}`, raw: text};
    }
  }

  return {iso: null, raw: text};
}

export function parseSituacao(value: unknown): {code: ExamStatus; raw: string} {
  const raw = String(value ?? '').trim();
  const normalized = raw
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .toUpperCase()
    .trim();

  if (normalized === 'R' || /^R[\s\-.:]/.test(normalized) || normalized.includes('RECEB')) {
    return {code: 'R', raw};
  }
  if (normalized === 'I' || /^I[\s\-.:]/.test(normalized) || normalized.includes('IMPRESS')) {
    return {code: 'I', raw};
  }
  if (normalized === 'F' || /^F[\s\-.:]/.test(normalized) || normalized.includes('FINAL')) {
    return {code: 'F', raw};
  }
  if (normalized === 'A' || /^A[\s\-.:]/.test(normalized) || normalized.includes('AGUARD')) {
    return {code: 'A', raw};
  }

  return {code: 'A', raw: raw || 'A'};
}

export function parseLembreteEnviado(value: unknown): boolean {
  const raw = String(value ?? '').trim();
  const normalized = raw
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .toUpperCase()
    .trim();

  return (
    normalized === 'S' ||
    normalized === 'SIM' ||
    normalized === 'TRUE' ||
    normalized === '1' ||
    /^S[\s\-.:]/.test(normalized)
  );
}

function normalizeHeaderText(value: unknown): string {
  return String(value ?? '')
    .trim()
    .toLowerCase()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '');
}

function isHeaderRow(row: unknown[]): boolean {
  const colA = normalizeHeaderText(row[0]);
  const colB = normalizeHeaderText(row[1]);
  const colC = normalizeHeaderText(row[2]);
  const colE = normalizeHeaderText(row[4]);
  const colH = normalizeHeaderText(row[7]);

  return (
    colA.includes('serie') ||
    colB.includes('tipo') ||
    colC.includes('data') ||
    colE.includes('disciplina') ||
    colH.includes('situacao')
  );
}

function isDisciplinasHeaderRow(row: unknown[]): boolean {
  const colA = normalizeHeaderText(row[0]);
  const colB = normalizeHeaderText(row[1]);
  const colC = normalizeHeaderText(row[2]);

  return (
    colA.includes('serie') ||
    colA.includes('sala') ||
    colA.includes('turma') ||
    colB.includes('disciplina') ||
    colC.includes('professor')
  );
}

function isTiposHeaderRow(row: unknown[]): boolean {
  const colA = normalizeHeaderText(row[0]);
  const colB = normalizeHeaderText(row[1]);
  return (
    colA === 'tipo' ||
    colA === 'tipos' ||
    colA.includes('tipo de prova') ||
    colA.includes('tipos de prova') ||
    colA === 'info' ||
    colA === 'descricao' ||
    colA === 'avaliacao' ||
    colB === 'sigla' ||
    colB === 'siglas' ||
    colB === 'codigo' ||
    colB === 'cod' ||
    colB === 'abreviacao'
  );
}

function expandSheetRowsWithMerges(sheet: XLSX.WorkSheet): unknown[][] {
  const rows = XLSX.utils.sheet_to_json<unknown[]>(sheet, {
    header: 1,
    raw: true,
    defval: '',
  });

  const merges = sheet['!merges'] ?? [];
  for (const merge of merges) {
    const topLeftVal = rows[merge.s.r]?.[merge.s.c];
    if (topLeftVal === undefined || topLeftVal === '') continue;
    for (let r = merge.s.r; r <= merge.e.r; r++) {
      if (!rows[r]) rows[r] = [];
      for (let c = merge.s.c; c <= merge.e.c; c++) {
        if (rows[r][c] === undefined || rows[r][c] === '') {
          rows[r][c] = topLeftVal;
        }
      }
    }
  }

  return rows;
}

function findSheetNameCaseInsensitive(workbook: XLSX.WorkBook, target: string): string | undefined {
  const exact = workbook.SheetNames.find((name) => name === target);
  if (exact) return exact;
  const normTarget = normalizeHeaderText(target);
  return workbook.SheetNames.find((name) => normalizeHeaderText(name) === normTarget);
}

function parseDisciplinasSheet(workbook: XLSX.WorkBook): DisciplinaCatalogEntry[] {
  const sheetName = findSheetNameCaseInsensitive(workbook, 'Disciplinas');
  if (!sheetName) return [];

  const sheet = workbook.Sheets[sheetName];
  const rows = expandSheetRowsWithMerges(sheet);
  const entries: DisciplinaCatalogEntry[] = [];
  let lastSala = '';

  rows.forEach((row, index) => {
    const cells = Array.isArray(row) ? row : [];
    const rawA = String(cells[0] ?? '').trim();
    const rawB = String(cells[1] ?? '').trim();
    const rawC = String(cells[2] ?? '').trim();
    const rawD = String(cells[3] ?? '').trim();

    if (!rawA && !rawB && !rawC) {
      lastSala = '';
      return;
    }

    if (index === 0 && isDisciplinasHeaderRow(cells)) {
      return;
    }

    const sala = rawA || lastSala;
    if (rawA) {
      lastSala = rawA;
    }

    if (!sala || !rawB) {
      return;
    }

    entries.push({
      sala,
      disciplina: rawB,
      professor: rawC,
      celular: rawD && !rawD.includes('@') ? rawD : undefined,
    });
  });

  return entries;
}

function parseTiposSheet(workbook: XLSX.WorkBook): ExamTypeCatalogEntry[] {
  const sheetName =
    findSheetNameCaseInsensitive(workbook, 'Tipos') ??
    findSheetNameCaseInsensitive(workbook, 'Info');
  if (!sheetName) return [];

  const sheet = workbook.Sheets[sheetName];
  const rows = expandSheetRowsWithMerges(sheet);

  const types: ExamTypeCatalogEntry[] = [];
  const seen = new Set<string>();

  rows.forEach((row, index) => {
    const cells = Array.isArray(row) ? row : [];
    const tipo = String(cells[0] ?? '').trim();
    const sigla = String(cells[1] ?? '').trim();
    if (!tipo) return;

    if (index === 0 && isTiposHeaderRow(cells)) {
      return;
    }

    const key = tipo.toLowerCase();
    if (!seen.has(key)) {
      seen.add(key);
      types.push({tipo, sigla});
    }
  });

  return types;
}

function isImprimirHeaderRow(row: string[]): boolean {
  const clean = (v: string) =>
    normalizeHeaderText(v).replace(/[:\-–—]/g, '').trim();
  const colA = clean(row[0] ?? '');
  const colB = clean(row[1] ?? '');
  const colC = clean(row[2] ?? '');

  const aIsHeader = [
    'colegio',
    'nome do colegio',
    'escola',
    'nome da escola',
    'instituicao',
    'cabecalho',
    'unidade',
  ].includes(colA);
  const bIsHeader = [
    'trimestre',
    'periodo',
    'bimestre',
    'etapa',
    'semestre',
  ].includes(colB);
  const cIsHeader = [
    'observacao',
    'observacoes',
    'obs',
    'comentario',
    'comentarios',
    'nota',
    'notas',
  ].includes(colC);

  return aIsHeader || bIsHeader || cIsHeader;
}

function readSheetCellText(sheet: XLSX.WorkSheet, rowIdx: number, colIdx: number): string {
  const directCell = sheet[XLSX.utils.encode_cell({r: rowIdx, c: colIdx})];
  if (directCell && directCell.v !== undefined && directCell.v !== null) {
    let formatted = '';
    if (directCell.t === 's' || directCell.t === 'str') {
      formatted = String(directCell.v);
    } else if (
      typeof directCell.w === 'string' &&
      directCell.w.trim() !== '' &&
      !/^#+$/.test(directCell.w.trim()) &&
      !/^\d+(?:[.,]\d+)?[eE][+-]?\d+$/.test(directCell.w.trim())
    ) {
      formatted = directCell.w;
    } else {
      const fallback = XLSX.utils.format_cell(directCell) || String(directCell.v);
      formatted =
        /^#+$/.test(fallback.trim()) ||
        /^\d+(?:[.,]\d+)?[eE][+-]?\d+$/.test(fallback.trim())
          ? String(directCell.v)
          : fallback;
    }
    const trimmed = formatted.trim();
    if (trimmed) return trimmed;
  }

  // Fallback for vertically/horizontally merged cells starting at rowIdx/colIdx
  const merges = sheet['!merges'] ?? [];
  for (const merge of merges) {
    if (
      rowIdx >= merge.s.r &&
      rowIdx <= merge.e.r &&
      colIdx >= merge.s.c &&
      colIdx <= merge.e.c
    ) {
      // Only inherit from a merge that begins in the same column (avoid Col A bleeding into Col B/C)
      if (merge.s.c === colIdx) {
        const originCell = sheet[XLSX.utils.encode_cell({r: merge.s.r, c: merge.s.c})];
        if (originCell && originCell.v !== undefined && originCell.v !== null) {
          const text = String(originCell.w ?? originCell.v ?? '').trim();
          if (text) return text;
        }
      }
    }
  }

  return '';
}

export function parseImprimirSheet(workbook: XLSX.WorkBook): PrintConfig {
  const sheetName =
    findSheetNameCaseInsensitive(workbook, 'Imprimir') ??
    findSheetNameCaseInsensitive(workbook, 'Impressao');
  if (!sheetName) {
    return {...DEFAULT_PRINT_CONFIG};
  }

  const sheet = workbook.Sheets[sheetName];
  const ref = sheet['!ref'];
  const maxRow = ref ? XLSX.utils.decode_range(ref).e.r : 20;

  const nonEmptyRows: string[][] = [];
  for (let r = 0; r <= maxRow; r++) {
    const colA = readSheetCellText(sheet, r, 0);
    const colB = readSheetCellText(sheet, r, 1);
    const colC = readSheetCellText(sheet, r, 2);
    if (colA || colB || colC) {
      nonEmptyRows.push([colA, colB, colC]);
    }
  }

  if (nonEmptyRows.length === 0) {
    return {...DEFAULT_PRINT_CONFIG};
  }

  const startIndex = isImprimirHeaderRow(nonEmptyRows[0]) ? 1 : 0;
  const dataRows = nonEmptyRows.slice(startIndex);
  if (dataRows.length === 0) {
    return {...DEFAULT_PRINT_CONFIG};
  }

  const colegio = dataRows.map((r) => r[0]).find(Boolean) ?? '';
  const trimestre = dataRows.map((r) => r[1]).find(Boolean) ?? '';
  const observacaoLines = dataRows.map((r) => r[2]).filter(Boolean);

  return {
    colegio,
    trimestre,
    observacao: observacaoLines.join('\n'),
  };
}

export function resolveTipoSigla(
  tipoProva: string,
  examTypesCatalog: ExamTypeCatalogEntry[]
): string {
  const trimmed = tipoProva.trim();
  if (!trimmed) return '';
  const lower = trimmed.toLowerCase();
  const match = examTypesCatalog.find(
    (entry) => entry.tipo.trim().toLowerCase() === lower
  );
  if (match && match.sigla.trim()) {
    return match.sigla.trim();
  }
  return trimmed;
}

export function formatDatePtBr(isoDate: string | null, fallback = 'Não informada'): string {
  if (!isoDate) {
    return fallback || 'Não informada';
  }
  const parts = isoDate.split('-');
  if (parts.length !== 3) {
    return isoDate;
  }
  return `${parts[2]}/${parts[1]}/${parts[0]}`;
}

export function formatWeekdayPtBr(isoDate: string | null): string {
  if (!isoDate) return '';
  const [y, m, d] = isoDate.split('-').map(Number);
  if (!y || !m || !d) return '';
  const date = new Date(y, m - 1, d);
  return date.toLocaleDateString('pt-BR', {weekday: 'long'});
}

export function getTodayIso(): string {
  const now = new Date();
  return `${now.getFullYear()}-${pad2(now.getMonth() + 1)}-${pad2(now.getDate())}`;
}

export interface ParsedWorkbookWithMeta extends ParsedSpreadsheetResult {
  workbook: XLSX.WorkBook;
}

export function parseProvasWorkbook(
  arrayBuffer: ArrayBuffer,
  fileName: string
): ParsedWorkbookWithMeta {
  const workbook = XLSX.read(arrayBuffer, {type: 'array', cellDates: false});

  const matchedSheetName = findSheetNameCaseInsensitive(workbook, 'provas');

  if (!matchedSheetName) {
    const foundTabs =
      workbook.SheetNames.length > 0 ? workbook.SheetNames.join(', ') : 'nenhuma aba encontrada';
    throw new Error(
      `A aba "provas" não foi encontrada na planilha. Abas encontradas: ${foundTabs}.`
    );
  }

  const sheet = workbook.Sheets[matchedSheetName];
  const rows = XLSX.utils.sheet_to_json<unknown[]>(sheet, {
    header: 1,
    raw: true,
    defval: '',
  });

  const exams: ExamRecord[] = [];
  const warnings: string[] = [];
  let hasHeaderRow = false;
  let headerValues = [...DEFAULT_HEADERS];

  rows.forEach((row, index) => {
    const rowNumber = index + 1;
    const cells = Array.isArray(row) ? row : [];

    const hasAnyValue = cells
      .slice(0, 9)
      .some((cell) => cell !== null && cell !== undefined && String(cell).trim() !== '');

    if (!hasAnyValue) {
      return;
    }

    if (index === 0 && isHeaderRow(cells)) {
      hasHeaderRow = true;
      headerValues = DEFAULT_HEADERS.map((def, colIdx) => {
        const val = String(cells[colIdx] ?? '').trim();
        return val || def;
      });
      return;
    }

    const serie = String(cells[0] ?? '').trim();
    const tipoProva = String(cells[1] ?? '').trim();
    const parsedDataProva = parseSpreadsheetDate(cells[2]);
    const parsedDataLembrete = parseSpreadsheetDate(cells[3]);
    const disciplina = String(cells[4] ?? '').trim();
    const professor = String(cells[5] ?? '').trim();
    const celularProfessor = String(cells[6] ?? '').trim();
    const parsedSituacao = parseSituacao(cells[7]);
    const lembreteEnviado = parseLembreteEnviado(cells[8]);

    if (!parsedDataProva.iso) {
      warnings.push(
        `Linha ${rowNumber}: a data da prova (${parsedDataProva.raw || 'em branco'}) não pôde ser interpretada para o calendário.`
      );
    }

    exams.push({
      id: `row-${rowNumber}-${serie}-${disciplina}-${parsedDataProva.iso ?? 'nodate'}`,
      rowNumber,
      serie: serie || 'Série não informada',
      tipoProva: tipoProva || 'Prova',
      dataProva: parsedDataProva.iso,
      dataProvaRaw: parsedDataProva.raw,
      dataLembrete: parsedDataLembrete.iso,
      dataLembreteRaw: parsedDataLembrete.raw,
      disciplina: disciplina || 'Disciplina não informada',
      professor: professor || 'Não informado',
      celularProfessor,
      situacao: parsedSituacao.code,
      situacaoRaw: parsedSituacao.raw,
      lembreteEnviado,
    });
  });

  const disciplinasCatalog = parseDisciplinasSheet(workbook);
  const examTypesCatalog = parseTiposSheet(workbook);
  const printConfig = parseImprimirSheet(workbook);

  return {
    workbook,
    fileName,
    sheetName: matchedSheetName,
    hasHeaderRow,
    headerValues,
    exams,
    disciplinasCatalog,
    examTypesCatalog,
    printConfig,
    warnings,
    loadedAt: new Date().toISOString(),
  };
}

function addDaysIso(baseDate: Date, offsetDays: number): string {
  const d = new Date(baseDate.getFullYear(), baseDate.getMonth(), baseDate.getDate() + offsetDays);
  return `${d.getFullYear()}-${pad2(d.getMonth() + 1)}-${pad2(d.getDate())}`;
}

export function buildSampleExams(baseDate = new Date()): ExamRecord[] {
  const rawRows: Array<{
    serie: string;
    tipoProva: string;
    examOffset: number;
    reminderOffset: number;
    disciplina: string;
    professor: string;
    celular: string;
    situacao: ExamStatus;
  }> = [
    {
      serie: '9º Ano A',
      tipoProva: 'Prova 1',
      examOffset: 2,
      reminderOffset: -8,
      disciplina: 'Matemática',
      professor: 'Prof. Ricardo Almeida',
      celular: '(11) 99101-1001',
      situacao: 'F',
    },
    {
      serie: '1º Ano EM',
      tipoProva: 'Simulado',
      examOffset: 2,
      reminderOffset: -8,
      disciplina: 'Física',
      professor: 'Profa. Camila Nogueira',
      celular: '(11) 99102-1002',
      situacao: 'I',
    },
    {
      serie: '8º Ano B',
      tipoProva: 'Prova 2',
      examOffset: 5,
      reminderOffset: -5,
      disciplina: 'Língua Portuguesa',
      professor: 'Profa. Beatriz Fernandes',
      celular: '(11) 99103-1003',
      situacao: 'A',
    },
    {
      serie: '2º Ano EM',
      tipoProva: 'Prova Mensal',
      examOffset: 10,
      reminderOffset: 0,
      disciplina: 'Química',
      professor: 'Prof. Henrique Costa',
      celular: '(11) 99104-1004',
      situacao: 'A',
    },
    {
      serie: '3º Ano EM',
      tipoProva: 'Simulado ENEM',
      examOffset: 12,
      reminderOffset: 2,
      disciplina: 'Biologia',
      professor: 'Profa. Mariana Duarte',
      celular: '(11) 99105-1005',
      situacao: 'R',
    },
    {
      serie: '7º Ano A',
      tipoProva: 'Prova 1',
      examOffset: 14,
      reminderOffset: 4,
      disciplina: 'História',
      professor: 'Prof. Eduardo Tavares',
      celular: '(11) 99106-1006',
      situacao: 'I',
    },
    {
      serie: '9º Ano B',
      tipoProva: 'Recuperação',
      examOffset: 16,
      reminderOffset: 6,
      disciplina: 'Geografia',
      professor: 'Profa. Juliana Rocha',
      celular: '(11) 99107-1007',
      situacao: 'R',
    },
    {
      serie: '1º Ano EM',
      tipoProva: 'Prova Bimestral',
      examOffset: 18,
      reminderOffset: 8,
      disciplina: 'Inglês',
      professor: 'Prof. Lucas Mendes',
      celular: '(11) 99108-1008',
      situacao: 'A',
    },
  ];

  return rawRows.map((item, idx) => {
    const dataProva = addDaysIso(baseDate, item.examOffset);
    const dataLembrete = addDaysIso(baseDate, item.reminderOffset);
    return {
      id: `sample-${idx + 2}`,
      rowNumber: idx + 2,
      serie: item.serie,
      tipoProva: item.tipoProva,
      dataProva,
      dataProvaRaw: formatDatePtBr(dataProva),
      dataLembrete,
      dataLembreteRaw: formatDatePtBr(dataLembrete),
      disciplina: item.disciplina,
      professor: item.professor,
      celularProfessor: item.celular,
      situacao: item.situacao,
      situacaoRaw: item.situacao,
      lembreteEnviado: item.situacao !== 'A',
    };
  });
}

const SAMPLE_EXAM_TYPES: ExamTypeCatalogEntry[] = [
  {tipo: 'Prova 1', sigla: 'P1'},
  {tipo: 'Prova 2', sigla: 'P2'},
  {tipo: 'Prova Mensal', sigla: 'PM'},
  {tipo: 'Prova Bimestral', sigla: 'PB'},
  {tipo: 'Simulado', sigla: 'SIM'},
  {tipo: 'Simulado ENEM', sigla: 'ENEM'},
  {tipo: 'Recuperação', sigla: 'REC'},
];

export function buildSampleCatalog(): {
  disciplinasCatalog: DisciplinaCatalogEntry[];
  examTypesCatalog: ExamTypeCatalogEntry[];
} {
  const sample = buildSampleExams(new Date());
  const disciplinasCatalog: DisciplinaCatalogEntry[] = sample.map((item) => ({
    sala: item.serie,
    disciplina: item.disciplina,
    professor: item.professor,
    celular: item.celularProfessor,
  }));
  return {disciplinasCatalog, examTypesCatalog: SAMPLE_EXAM_TYPES};
}

function getBookTypeFromFileName(fileName?: string): XLSX.BookType {
  const lower = (fileName ?? '').toLowerCase();
  if (lower.endsWith('.xlsx')) return 'xlsx';
  if (lower.endsWith('.xlsm')) return 'xlsm';
  if (lower.endsWith('.ods')) return 'ods';
  return 'xls';
}

function appendDisciplinasSheetIfMissing(
  wb: XLSX.WorkBook,
  disciplinasCatalog?: DisciplinaCatalogEntry[]
): void {
  if (!disciplinasCatalog || disciplinasCatalog.length === 0) return;
  if (findSheetNameCaseInsensitive(wb, 'Disciplinas')) return;

  const hasPhones = disciplinasCatalog.some((d) => Boolean(d.celular));
  const aoa: string[][] = [
    hasPhones
      ? ['Série / Sala', 'Disciplina', 'Professor responsável', 'Celular']
      : ['Série / Sala', 'Disciplina', 'Professor responsável'],
    ...disciplinasCatalog.map((d) =>
      hasPhones
        ? [d.sala, d.disciplina, d.professor, d.celular ?? '']
        : [d.sala, d.disciplina, d.professor]
    ),
  ];
  const ws = XLSX.utils.aoa_to_sheet(aoa);
  ws['!cols'] = hasPhones
    ? [{wch: 16}, {wch: 22}, {wch: 28}, {wch: 22}]
    : [{wch: 16}, {wch: 22}, {wch: 28}];
  XLSX.utils.book_append_sheet(wb, ws, 'Disciplinas');
}

function appendTiposAndInfoSheetsIfMissing(
  wb: XLSX.WorkBook,
  examTypesCatalog?: ExamTypeCatalogEntry[]
): void {
  if (!examTypesCatalog || examTypesCatalog.length === 0) return;

  if (!findSheetNameCaseInsensitive(wb, 'Tipos')) {
    const aoaTipos: string[][] = [
      ['Tipo de prova', 'Sigla'],
      ...examTypesCatalog.map((item) => [item.tipo, item.sigla]),
    ];
    const wsTipos = XLSX.utils.aoa_to_sheet(aoaTipos);
    wsTipos['!cols'] = [{wch: 24}, {wch: 14}];
    XLSX.utils.book_append_sheet(wb, wsTipos, 'Tipos');
  }

  if (!findSheetNameCaseInsensitive(wb, 'Info')) {
    const aoaInfo: string[][] = [
      ['Tipo de prova', 'Sigla'],
      ...examTypesCatalog.map((item) => [item.tipo, item.sigla]),
    ];
    const wsInfo = XLSX.utils.aoa_to_sheet(aoaInfo);
    wsInfo['!cols'] = [{wch: 24}, {wch: 14}];
    XLSX.utils.book_append_sheet(wb, wsInfo, 'Info');
  }
}

export function buildWorkbookBytes(
  exams: ExamRecord[],
  options?: {
    fileName?: string;
    originalWorkbook?: XLSX.WorkBook | null;
    sheetName?: string;
    hasHeaderRow?: boolean;
    headerValues?: string[];
    disciplinasCatalog?: DisciplinaCatalogEntry[];
    examTypesCatalog?: ExamTypeCatalogEntry[];
  }
): Uint8Array {
  const targetSheetName = options?.sheetName || 'provas';
  const includeHeader = options?.hasHeaderRow ?? true;
  const headers =
    options?.headerValues && options.headerValues.length >= 8
      ? DEFAULT_HEADERS.map((def, i) => options.headerValues?.[i] || def)
      : DEFAULT_HEADERS;

  const dataRows: string[][] = exams.map((item) => [
    item.serie,
    item.tipoProva,
    item.dataProva ? formatDatePtBr(item.dataProva) : item.dataProvaRaw,
    item.dataLembrete ? formatDatePtBr(item.dataLembrete) : item.dataLembreteRaw,
    item.disciplina,
    item.professor,
    item.celularProfessor,
    item.situacao,
    item.lembreteEnviado ? 'S' : 'N',
  ]);

  const aoa: string[][] = includeHeader ? [headers, ...dataRows] : dataRows;

  const wb = options?.originalWorkbook
    ? {
        ...options.originalWorkbook,
        SheetNames: [...options.originalWorkbook.SheetNames],
        Sheets: {...options.originalWorkbook.Sheets},
      }
    : XLSX.utils.book_new();

  const ws = XLSX.utils.aoa_to_sheet(aoa);
  ws['!cols'] = [
    {wch: 14},
    {wch: 18},
    {wch: 15},
    {wch: 24},
    {wch: 22},
    {wch: 26},
    {wch: 22},
    {wch: 12},
    {wch: 18},
  ];

  const existingTarget = findSheetNameCaseInsensitive(wb, targetSheetName);
  if (existingTarget) {
    wb.Sheets[existingTarget] = ws;
  } else {
    XLSX.utils.book_append_sheet(wb, ws, targetSheetName);
  }

  // Fallback: if originalWorkbook was absent (e.g., sample or session without cached file bytes),
  // ensure Disciplinas, Tipos, and Info sheets are preserved from in-memory catalogs.
  if (!options?.originalWorkbook) {
    appendDisciplinasSheetIfMissing(wb, options?.disciplinasCatalog);
    appendTiposAndInfoSheetsIfMissing(wb, options?.examTypesCatalog);
  }

  const bookType = getBookTypeFromFileName(options?.fileName);
  const out = XLSX.write(wb, {bookType, type: 'array'});
  return out instanceof Uint8Array ? out : new Uint8Array(out);
}

export function createNewWorkbookBytes(fileName = 'controle_provas.xls'): Uint8Array {
  const wb = XLSX.utils.book_new();

  const wsProvas = XLSX.utils.aoa_to_sheet([DEFAULT_HEADERS]);
  wsProvas['!cols'] = [
    {wch: 14},
    {wch: 18},
    {wch: 15},
    {wch: 24},
    {wch: 22},
    {wch: 26},
    {wch: 30},
    {wch: 12},
    {wch: 18},
  ];

  const wsDisciplinas = XLSX.utils.aoa_to_sheet([
    ['Série / Sala', 'Disciplina', 'Professor responsável', 'Celular'],
  ]);
  wsDisciplinas['!cols'] = [{wch: 16}, {wch: 22}, {wch: 28}, {wch: 20}];

  const wsTipos = XLSX.utils.aoa_to_sheet([['Tipo de prova', 'Sigla']]);
  wsTipos['!cols'] = [{wch: 24}, {wch: 14}];

  const wsImprimir = XLSX.utils.aoa_to_sheet([
    ['Colégio', 'Trimestre', 'Observação'],
  ]);
  wsImprimir['!cols'] = [{wch: 32}, {wch: 20}, {wch: 42}];

  XLSX.utils.book_append_sheet(wb, wsProvas, 'Provas');
  XLSX.utils.book_append_sheet(wb, wsDisciplinas, 'Disciplinas');
  XLSX.utils.book_append_sheet(wb, wsTipos, 'Tipos');
  XLSX.utils.book_append_sheet(wb, wsImprimir, 'Imprimir');

  const bookType = getBookTypeFromFileName(fileName);
  const out = XLSX.write(wb, {bookType, type: 'array'});
  return out instanceof Uint8Array ? out : new Uint8Array(out);
}

export function downloadTemplateXls(): void {
  const sample = buildSampleExams(new Date());
  const {disciplinasCatalog, examTypesCatalog} = buildSampleCatalog();

  const aoaProvas: string[][] = [
    DEFAULT_HEADERS,
    ...sample.map((item) => [
      item.serie,
      item.tipoProva,
      formatDatePtBr(item.dataProva),
      formatDatePtBr(item.dataLembrete),
      item.disciplina,
      item.professor,
      item.celularProfessor,
      item.situacao,
      item.lembreteEnviado ? 'S' : 'N',
    ]),
  ];

  const aoaDisciplinas: string[][] = [
    ['Série / Sala', 'Disciplina', 'Professor responsável'],
    ...disciplinasCatalog.map((d) => [d.sala, d.disciplina, d.professor]),
  ];

  const aoaTipos: string[][] = [
    ['Tipo de prova', 'Sigla'],
    ...examTypesCatalog.map((item) => [item.tipo, item.sigla]),
  ];

  const wb = XLSX.utils.book_new();

  const wsProvas = XLSX.utils.aoa_to_sheet(aoaProvas);
  wsProvas['!cols'] = [
    {wch: 14},
    {wch: 18},
    {wch: 15},
    {wch: 24},
    {wch: 22},
    {wch: 26},
    {wch: 34},
    {wch: 12},
    {wch: 18},
  ];

  const wsDisciplinas = XLSX.utils.aoa_to_sheet(aoaDisciplinas);
  wsDisciplinas['!cols'] = [{wch: 16}, {wch: 22}, {wch: 28}];

  const wsTipos = XLSX.utils.aoa_to_sheet(aoaTipos);
  wsTipos['!cols'] = [{wch: 24}, {wch: 14}];

  const wsInfo = XLSX.utils.aoa_to_sheet(aoaTipos);
  wsInfo['!cols'] = [{wch: 24}, {wch: 14}];

  XLSX.utils.book_append_sheet(wb, wsProvas, 'provas');
  XLSX.utils.book_append_sheet(wb, wsDisciplinas, 'Disciplinas');
  XLSX.utils.book_append_sheet(wb, wsTipos, 'Tipos');
  XLSX.utils.book_append_sheet(wb, wsInfo, 'Info');
  XLSX.writeFile(wb, 'modelo_controle_provas.xls', {bookType: 'xls'});
}

export function exportExamsToXls(
  exams: ExamRecord[],
  originalFileName?: string,
  originalWorkbook?: XLSX.WorkBook | null,
  sheetName?: string,
  hasHeaderRow = true,
  headerValues?: string[],
  disciplinasCatalog?: DisciplinaCatalogEntry[],
  examTypesCatalog?: ExamTypeCatalogEntry[]
): void {
  const bytes = buildWorkbookBytes(exams, {
    fileName: originalFileName,
    originalWorkbook,
    sheetName,
    hasHeaderRow,
    headerValues,
    disciplinasCatalog,
    examTypesCatalog,
  });
  const ext = getBookTypeFromFileName(originalFileName);
  const baseName = originalFileName
    ? originalFileName.replace(/\.(xls|xlsx|xlsm|ods)$/i, '')
    : 'controle_provas';
  const blobPart = new Uint8Array(bytes);
  const blob = new Blob([blobPart], {type: 'application/vnd.ms-excel'});
  const url = URL.createObjectURL(blob);
  const anchor = document.createElement('a');
  anchor.href = url;
  anchor.download = `${baseName}_atualizado.${ext}`;
  document.body.appendChild(anchor);
  anchor.click();
  document.body.removeChild(anchor);
  window.setTimeout(() => URL.revokeObjectURL(url), 1000);
}

export function getStatusLabel(code: ExamStatus): string {
  return `${code} — ${STATUS_META[code].label}`;
}

export function normalizePhoneDigitsForWhatsApp(rawPhone: string): string {
  const digits = rawPhone.replace(/\D/g, '');
  if (!digits) return '';
  const withoutLeadingZero = digits.replace(/^0+/, '');
  if (withoutLeadingZero.length === 10 || withoutLeadingZero.length === 11) {
    return `55${withoutLeadingZero}`;
  }
  return withoutLeadingZero;
}

export function buildReminderMessageText(params: {
  professor: string;
  tipoProva: string;
  disciplina: string;
  dataProva: string | null;
  dataProvaRaw?: string;
}): string {
  const nomeProfessor = params.professor.trim() || 'Professor(a)';
  const tipo = params.tipoProva.trim() || 'prova';
  const disc = params.disciplina.trim() || 'Disciplina';
  const dataFormatted = formatDatePtBr(params.dataProva, params.dataProvaRaw ?? '');

  return `Olá, ${nomeProfessor} estamos lembrando que sua ${tipo} de ${disc} será no dia ${dataFormatted}.`;
}

export function buildReminderWhatsAppHref(params: {
  celularProfessor: string;
  professor: string;
  tipoProva: string;
  disciplina: string;
  dataProva: string | null;
  dataProvaRaw?: string;
}): string | null {
  const phoneDigits = normalizePhoneDigitsForWhatsApp(params.celularProfessor);
  if (phoneDigits.length < 8) {
    return null;
  }
  const text = buildReminderMessageText(params);
  return `https://wa.me/${phoneDigits}?text=${encodeURIComponent(text)}`;
}
