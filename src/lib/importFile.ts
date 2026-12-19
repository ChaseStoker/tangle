// Picks the reader for an imported file by its extension, and turns away
// files that only look like workbooks.

import type { WorkbookFile } from '../types';
import { EXCEL_EXTENSIONS, parseWorkbookFromBuffer } from './parser';
import { ACCESS_EXTENSIONS, isAccessFile, parseAccessFromBuffer } from './accessParser';

/** Every extension Tangle can open: Excel workbooks and Access databases. */
export const SUPPORTED_EXTENSIONS: readonly string[] = [...EXCEL_EXTENSIONS, ...ACCESS_EXTENSIONS];

export function isSupportedFile(name: string): boolean {
  const lower = name.toLowerCase();
  return SUPPORTED_EXTENSIONS.some((ext) => lower.endsWith(ext));
}

/**
 * The owner file Excel keeps next to a workbook while it is open
 * (`~$Budget.xlsx`). It holds a user name, not a workbook.
 */
export function isLockFile(name: string): boolean {
  const base = name.slice(Math.max(name.lastIndexOf('/'), name.lastIndexOf('\\')) + 1);
  return base.startsWith('~$');
}

/** A file whose bytes aren't the workbook or database its extension promises. */
export class UnreadableFileError extends Error {
  constructor(fileName: string, reason: string) {
    super(`${fileName} ${reason}`);
    this.name = 'UnreadableFileError';
  }
}

const startsWith = (bytes: Uint8Array, magic: readonly number[]) => magic.every((b, i) => bytes[i] === b);
const ZIP = [0x50, 0x4b];
const CFB = [0xd0, 0xcf, 0x11, 0xe0];

/**
 * SheetJS reads any bytes as a one-sheet text file, so a corrupt or renamed
 * file would otherwise load as an empty workbook. .xlsx, .xlsm and .xlsb are
 * zip packages. .xls is a compound file, an old BIFF stream, or the HTML and
 * XML that Excel also saves under that extension.
 */
function checkExcelBytes(bytes: Uint8Array, fileName: string): void {
  const lower = fileName.toLowerCase();
  if (lower.endsWith('.xls')) {
    const encoding = bytes[0] === 0xff && bytes[1] === 0xfe ? 'utf-16le' : bytes[0] === 0xfe && bytes[1] === 0xff ? 'utf-16be' : 'utf-8';
    const text = new TextDecoder(encoding).decode(bytes.subarray(0, 128)).replace(/^\uFEFF/, '').trimStart();
    if (startsWith(bytes, CFB) || bytes[0] === 0x09 || text.startsWith('<')) return;
  } else if (startsWith(bytes, ZIP)) {
    return;
  }
  throw new UnreadableFileError(fileName, "isn't a valid Excel file. It may be damaged, or another kind of file renamed.");
}

/** A fingerprint of the file's bytes, to tell an unchanged re-add from a new version. */
export function contentHash(data: ArrayBuffer): string {
  const bytes = new Uint8Array(data);
  // Two FNV-1a passes with different seeds: 64 bits, enough to tell versions of one file apart
  let a = 0x811c9dc5, b = 0x01000193 ^ bytes.length;
  for (let i = 0; i < bytes.length; i++) {
    a = Math.imul(a ^ bytes[i], 0x01000193);
    b = Math.imul(b ^ bytes[i], 0x5bd1e995);
  }
  return `${bytes.length.toString(36)}-${(a >>> 0).toString(36)}-${(b >>> 0).toString(36)}`;
}

export function parseFileFromBuffer(buffer: ArrayBuffer, fileName: string, id: string): WorkbookFile {
  if (isAccessFile(fileName)) return { ...parseAccessFromBuffer(buffer, fileName, id), contentHash: contentHash(buffer) };
  checkExcelBytes(new Uint8Array(buffer), fileName);
  return { ...parseWorkbookFromBuffer(buffer, fileName, id), contentHash: contentHash(buffer) };
}
