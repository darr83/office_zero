import type { AppKind } from './types';

export interface AppFormat {
  kind: AppKind;
  /** Name shown in the interface, for example "Writer". */
  appName: string;
  /** What a file of this kind is called, for example "document". */
  noun: string;
  /** Extension new files are saved with, without the dot. */
  extension: string;
  /** Extensions the open dialog offers for this application. */
  openExtensions: readonly string[];
  /** Description for file dialogs. */
  fileTypeName: string;
}

export const APP_FORMATS: Readonly<Record<AppKind, AppFormat>> = {
  writer: {
    kind: 'writer',
    appName: 'Writer',
    noun: 'document',
    extension: 'docx',
    openExtensions: ['docx', 'docm', 'dotx', 'dotm'],
    fileTypeName: 'Word document',
  },
  sheets: {
    kind: 'sheets',
    appName: 'Sheets',
    noun: 'spreadsheet',
    extension: 'xlsx',
    openExtensions: ['xlsx', 'xlsm', 'xltx', 'xltm'],
    fileTypeName: 'Excel workbook',
  },
  slides: {
    kind: 'slides',
    appName: 'Slides',
    noun: 'presentation',
    extension: 'pptx',
    openExtensions: ['pptx', 'pptm', 'potx', 'potm', 'ppsx', 'ppsm'],
    fileTypeName: 'PowerPoint presentation',
  },
};

/** Every extension Office Zero opens today. */
export const OPEN_EXTENSIONS: readonly string[] = Object.values(APP_FORMATS).flatMap(
  (format) => format.openExtensions,
);

/** Legacy binary formats that will open through the optional converter add-on. */
export const CONVERTER_EXTENSIONS: readonly string[] = [
  'doc',
  'dot',
  'xls',
  'xlt',
  'ppt',
  'pot',
  'pps',
];

/** Formats on the roadmap that Office Zero does not open yet. */
export const PLANNED_EXTENSIONS: readonly string[] = [
  'odt',
  'ods',
  'odp',
  'rtf',
  'txt',
  'html',
  'htm',
  'csv',
  'tsv',
  'pdf',
];

export type FormatSupport =
  | { support: 'native'; kind: AppKind }
  | { support: 'converter' }
  | { support: 'planned' }
  | { support: 'unknown' };

/** The lower-case extension of a file name, without the dot, or `''`. */
export function extensionOf(fileName: string): string {
  const base = fileName.slice(Math.max(fileName.lastIndexOf('/'), fileName.lastIndexOf('\\')) + 1);
  const dot = base.lastIndexOf('.');
  return dot > 0 ? base.slice(dot + 1).toLowerCase() : '';
}

/** How well Office Zero supports a file, judged by its extension alone. */
export function supportFor(fileName: string): FormatSupport {
  const extension = extensionOf(fileName);
  for (const format of Object.values(APP_FORMATS)) {
    if (format.openExtensions.includes(extension)) return { support: 'native', kind: format.kind };
  }
  if (CONVERTER_EXTENSIONS.includes(extension)) return { support: 'converter' };
  if (PLANNED_EXTENSIONS.includes(extension)) return { support: 'planned' };
  return { support: 'unknown' };
}
