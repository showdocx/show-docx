import { formatBytes } from '../shared/format';
import { forNotification } from './utils/forNotification';

export class DocxFileTooLargeError extends Error {
  public constructor(
    public readonly size: number,
    public readonly maxSize: number,
  ) {
    super(`File size (${formatBytes(size)}) exceeds maximum (${formatBytes(maxSize)}).`);
    this.name = 'DocxFileTooLargeError';
  }
}

export class InvalidDocxError extends Error {
  public constructor(message = 'This file is empty, corrupted, or is not a valid DOCX document.') {
    super(message);
    this.name = 'InvalidDocxError';
  }
}

export function isLikelyDocx(data: Uint8Array): boolean {
  return data.byteLength >= 4
    && data[0] === 0x50
    && data[1] === 0x4b
    && (data[2] === 0x03 || data[2] === 0x05 || data[2] === 0x07)
    && (data[3] === 0x04 || data[3] === 0x06 || data[3] === 0x08);
}

/**
 * A package whose XML would expand past what the extension host can parse
 * safely. XML is held as text and scanned several times, so it gets a much
 * smaller budget than images and other binary parts, which are only copied.
 */
export class DocxXmlTooLargeError extends InvalidDocxError {
  public constructor(
    public readonly partName: string | undefined,
    public readonly maxSize: number,
  ) {
    super(partName === undefined
      ? `This document's XML parts together expand beyond ${formatBytes(maxSize)}, which is more than ShowDocx reads safely.`
      : `This document's XML part "${forNotification(partName, 80)}" expands beyond ${formatBytes(maxSize)}, which is more than ShowDocx reads safely.`);
    this.name = 'DocxXmlTooLargeError';
  }
}
