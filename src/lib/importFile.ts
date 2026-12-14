// Picks the reader for an imported file by its extension.

import type { WorkbookFile } from '../types';
import { EXCEL_EXTENSIONS, parseWorkbookFromBuffer } from './parser';
import { ACCESS_EXTENSIONS, isAccessFile, parseAccessFromBuffer } from './accessParser';

/** Every extension Tangle can open: Excel workbooks and Access databases. */
export const SUPPORTED_EXTENSIONS: readonly string[] = [...EXCEL_EXTENSIONS, ...ACCESS_EXTENSIONS];

export function isSupportedFile(name: string): boolean {
  const lower = name.toLowerCase();
  return SUPPORTED_EXTENSIONS.some((ext) => lower.endsWith(ext));
}

export function parseFileFromBuffer(buffer: ArrayBuffer, fileName: string, id: string): WorkbookFile {
  return isAccessFile(fileName)
    ? parseAccessFromBuffer(buffer, fileName, id)
    : parseWorkbookFromBuffer(buffer, fileName, id);
}
