export interface FileSystemWritableStreamLike {
  write: (data: BufferSource | Blob | string) => Promise<void>;
  close: () => Promise<void>;
}

export interface FileSystemFileHandleLike {
  kind: 'file';
  name: string;
  getFile: () => Promise<File>;
  createWritable: () => Promise<FileSystemWritableStreamLike>;
  queryPermission?: (descriptor: {mode: 'read' | 'readwrite'}) => Promise<'granted' | 'denied' | 'prompt'>;
  requestPermission?: (descriptor: {mode: 'read' | 'readwrite'}) => Promise<'granted' | 'denied' | 'prompt'>;
}

interface PickerAcceptType {
  description?: string;
  accept: Record<string, string[]>;
}

interface OpenFilePickerOptions {
  multiple?: boolean;
  excludeAcceptAllOption?: boolean;
  types?: PickerAcceptType[];
}

interface SaveFilePickerOptions {
  suggestedName?: string;
  excludeAcceptAllOption?: boolean;
  types?: PickerAcceptType[];
}

interface WindowWithFileSystem extends Window {
  showOpenFilePicker?: (options?: OpenFilePickerOptions) => Promise<FileSystemFileHandleLike[]>;
  showSaveFilePicker?: (options?: SaveFilePickerOptions) => Promise<FileSystemFileHandleLike>;
}

const SPREADSHEET_PICKER_TYPES: PickerAcceptType[] = [
  {
    description: 'Planilhas Excel / Calc',
    accept: {
      'application/vnd.ms-excel': ['.xls'],
      'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': ['.xlsx'],
      'application/vnd.ms-excel.sheet.macroEnabled.12': ['.xlsm'],
      'application/vnd.oasis.opendocument.spreadsheet': ['.ods'],
    },
  },
];

export type OpenPickerOutcome =
  | {status: 'picked'; file: File; handle: FileSystemFileHandleLike}
  | {status: 'cancelled'}
  | {status: 'fallback'; blockedByIframe?: boolean};

export type SavePickerOutcome =
  | {status: 'saved'; handle: FileSystemFileHandleLike}
  | {status: 'cancelled'}
  | {status: 'blocked'; reason: string; blockedByIframe?: boolean};

export async function queryFileHandlePermissions(
  handle: FileSystemFileHandleLike
): Promise<{
  read: 'granted' | 'denied' | 'prompt';
  readwrite: 'granted' | 'denied' | 'prompt';
  supportsQuery: boolean;
}> {
  if (typeof handle.queryPermission !== 'function') {
    return {read: 'prompt', readwrite: 'prompt', supportsQuery: false};
  }
  try {
    const readwrite = await handle.queryPermission({mode: 'readwrite'});
    const read =
      readwrite === 'granted' ? 'granted' : await handle.queryPermission({mode: 'read'});
    return {read, readwrite, supportsQuery: true};
  } catch {
    return {read: 'prompt', readwrite: 'prompt', supportsQuery: true};
  }
}

export async function requestFileHandlePermission(
  handle: FileSystemFileHandleLike
): Promise<'granted' | 'denied' | 'prompt' | 'error'> {
  try {
    if (typeof handle.queryPermission === 'function') {
      const current = await handle.queryPermission({mode: 'readwrite'});
      if (current === 'granted') {
        return 'granted';
      }
    }
    if (typeof handle.requestPermission === 'function') {
      return await handle.requestPermission({mode: 'readwrite'});
    }
    return 'granted';
  } catch {
    return 'error';
  }
}

export async function tryOpenWithFileSystemPicker(): Promise<OpenPickerOutcome> {
  const win = window as WindowWithFileSystem;
  if (typeof win.showOpenFilePicker !== 'function') {
    return {status: 'fallback'};
  }

  try {
    const handles = await win.showOpenFilePicker({
      multiple: false,
      types: SPREADSHEET_PICKER_TYPES,
    });
    const handle = handles[0];
    if (!handle) {
      return {status: 'cancelled'};
    }

    await requestFileHandlePermission(handle);

    const file = await handle.getFile();
    return {status: 'picked', file, handle};
  } catch (err) {
    if (err instanceof DOMException && err.name === 'AbortError') {
      return {status: 'cancelled'};
    }
    if (err instanceof DOMException && err.name === 'SecurityError') {
      return {status: 'fallback', blockedByIframe: true};
    }
    return {status: 'fallback'};
  }
}

export async function tryGetDroppedFileHandle(
  dataTransfer: DataTransfer
): Promise<FileSystemFileHandleLike | null> {
  const items = dataTransfer.items;
  if (!items || items.length === 0) return null;

  const firstItem = items[0] as DataTransferItem & {
    getAsFileSystemHandle?: () => Promise<FileSystemFileHandleLike | null>;
  };

  if (typeof firstItem.getAsFileSystemHandle !== 'function') {
    return null;
  }

  try {
    const handle = await firstItem.getAsFileSystemHandle();
    if (handle && handle.kind === 'file') {
      return handle;
    }
  } catch {
    return null;
  }
  return null;
}

export async function writeBufferToFileHandle(
  handle: FileSystemFileHandleLike,
  buffer: Uint8Array
): Promise<boolean> {
  const perm = await requestFileHandlePermission(handle);
  if (perm !== 'granted') {
    return false;
  }

  const writable = await handle.createWritable();
  const blobPart = new Uint8Array(buffer);
  await writable.write(new Blob([blobPart]));
  await writable.close();
  return true;
}

export async function trySaveAsWithFileSystemPicker(
  suggestedName: string,
  buffer: Uint8Array
): Promise<SavePickerOutcome> {
  const win = window as WindowWithFileSystem;
  if (typeof win.showSaveFilePicker !== 'function') {
    return {
      status: 'blocked',
      reason: 'Este navegador não suporta gravação direta em arquivo local.',
    };
  }

  try {
    const handle = await win.showSaveFilePicker({
      suggestedName,
      types: SPREADSHEET_PICKER_TYPES,
    });
    const ok = await writeBufferToFileHandle(handle, buffer);
    if (!ok) {
      return {
        status: 'blocked',
        reason: 'Permissão de escrita negada pelo navegador.',
      };
    }
    return {status: 'saved', handle};
  } catch (err) {
    if (err instanceof DOMException && err.name === 'AbortError') {
      return {status: 'cancelled'};
    }
    if (err instanceof DOMException && err.name === 'SecurityError') {
      return {
        status: 'blocked',
        reason:
          'O navegador bloqueou o acesso direto ao arquivo dentro desta janela incorporada. Abra em uma nova aba para conceder acesso.',
        blockedByIframe: true,
      };
    }
    return {
      status: 'blocked',
      reason: 'Não foi possível obter permissão de gravação direta neste navegador.',
    };
  }
}

export function triggerBrowserDownload(buffer: Uint8Array, fileName: string): void {
  const blobPart = new Uint8Array(buffer);
  const blob = new Blob([blobPart], {type: 'application/vnd.ms-excel'});
  const url = URL.createObjectURL(blob);
  const anchor = document.createElement('a');
  anchor.href = url;
  anchor.download = fileName;
  document.body.appendChild(anchor);
  anchor.click();
  document.body.removeChild(anchor);
  window.setTimeout(() => URL.revokeObjectURL(url), 1000);
}
