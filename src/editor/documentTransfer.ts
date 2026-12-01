import * as path from 'node:path';
import type { DocxPackage } from '../docxLoader';
import { DEFAULT_CHUNK_SIZE, splitIntoChunks } from '../utils/chunks';
import type { ViewerSettings, ViewerState } from '../../shared/documentTypes';
import type { HostToWebviewMessage } from '../../shared/protocol';

export type PanelLifecycle = 'unready' | 'loading' | 'ready' | 'disposed';

export interface TransferEntry {
  readonly document: {
    readonly uri: { readonly path: string; toString(): string };
    readonly data: Uint8Array;
  };
  lifecycle: PanelLifecycle;
  disposed: boolean;
  transferId: number;
  facts?: unknown;
  validatedData?: Uint8Array;
  validatedZip?: DocxPackage;
  preparedData?: Uint8Array;
  renderedPages?: number;
}

export interface DocumentTransferHost<TEntry extends TransferEntry> {
  nextTransferId(): number;
  isTransferAlive(entry: TEntry, transferId: number): boolean;
  isWebviewVisibleOrRetained(entry: TEntry): boolean;
  getReloadedPackage(data: Uint8Array): DocxPackage | undefined;
  loadPackage(data: Uint8Array): Promise<DocxPackage>;
  prepareBytes(data: Uint8Array, zip: DocxPackage): Promise<Uint8Array>;
  getSettings(entry: TEntry): ViewerSettings;
  getSavedState(entry: TEntry): ViewerState | undefined;
  startReadingFacts(entry: TEntry, transferId: number, zip: DocxPackage): void;
  postToPanel(entry: TEntry, message: HostToWebviewMessage): Promise<boolean>;
  notifyError(message: string): void;
  toUserMessage(error: unknown): string;
  logError(message: string, error?: unknown): void;
}

/**
 * Bytes as a plain Uint8Array on a buffer of their own, for postMessage.
 *
 * VS Code sends typed arrays to a webview as binary — no base64, no third more
 * to send and decode — with two conditions, both found the hard way:
 *
 * - It recognises a typed array by its constructor's name, so a Node Buffer,
 *   which is what reading a file returns, is not one: it is turned into JSON
 *   and arrives empty.
 * - It sends the whole ArrayBuffer behind a view. A 1 MB chunk that is a view
 *   of a 100 MB document would send all 100 MB, every time.
 *
 * So a view is copied, and anything else is re-wrapped without copying.
 */
export function ownBuffer(view: Uint8Array): Uint8Array {
  if (view.byteOffset === 0 && view.byteLength === view.buffer.byteLength) {
    return view.constructor === Uint8Array ? view : new Uint8Array(view.buffer, 0, view.byteLength);
  }
  return new Uint8Array(view);
}

/**
 * Validates, prepares, and streams a document's bytes to its webview panel,
 * splitting large payloads into ordered binary chunks.
 */
export async function sendDocumentTransfer<TEntry extends TransferEntry>(
  entry: TEntry,
  reload: boolean,
  host: DocumentTransferHost<TEntry>,
): Promise<number | undefined> {
  if (entry.disposed || entry.lifecycle === 'unready' || entry.lifecycle === 'disposed') {
    return undefined;
  }

  const transferId = host.nextTransferId();
  entry.transferId = transferId;
  entry.facts = undefined;
  entry.renderedPages = undefined;
  const data = entry.document.data;
  let zip: DocxPackage;
  let transferData: Uint8Array;
  try {
    if (entry.validatedData === data && entry.validatedZip && entry.preparedData) {
      zip = entry.validatedZip;
      transferData = entry.preparedData;
    } else {
      // A reload already validated these exact bytes before accepting them.
      zip = host.getReloadedPackage(data) ?? await host.loadPackage(data);
      transferData = await host.prepareBytes(data, zip);
    }
  } catch (error: unknown) {
    host.logError('Validating or preparing ' + path.basename(entry.document.uri.path) + ' failed.', error);
    if (host.isTransferAlive(entry, transferId)) {
      entry.transferId = 0;
      await host.postToPanel(entry, {
        type: 'hostError',
        message: host.toUserMessage(error),
      });
      host.notifyError(host.toUserMessage(error));
    }
    return undefined;
  }
  if (!host.isTransferAlive(entry, transferId)) {
    return undefined;
  }
  // Publish the bytes and their source together only while this transfer is
  // current. A slow preparation for an older version must not poison retries.
  entry.validatedData = data;
  entry.validatedZip = zip;
  entry.preparedData = transferData;
  host.startReadingFacts(entry, transferId, zip);
  const chunks = splitIntoChunks(transferData, DEFAULT_CHUNK_SIZE);
  const meta = {
    transferId,
    fileName: path.basename(entry.document.uri.path),
    fileSize: transferData.byteLength,
    settings: host.getSettings(entry),
    // Travels with the document, so restoring the reading position costs no
    // extra round trip.
    savedState: host.getSavedState(entry),
    reload,
  };

  if (chunks.length === 1) {
    if (!await host.postToPanel(entry, {
      type: 'document',
      ...meta,
      data: ownBuffer(transferData),
    })) {
      await handleFailedDelivery(entry, transferId, meta.fileName, host);
      return undefined;
    }
    return transferId;
  }

  if (!await host.postToPanel(entry, {
    type: 'documentStart',
    ...meta,
    totalChunks: chunks.length,
  })) {
    await handleFailedDelivery(entry, transferId, meta.fileName, host);
    return undefined;
  }

  for (let index = 0; index < chunks.length; index += 1) {
    if (!host.isTransferAlive(entry, transferId)) {
      return undefined;
    }
    const chunk = chunks[index];
    if (!chunk) {
      continue;
    }
    // postMessage resolves false when the message was not delivered. Sending
    // the rest would complete a transfer the webview can never reassemble.
    if (!await host.postToPanel(entry, {
      type: 'documentChunk',
      transferId,
      index,
      data: ownBuffer(chunk),
    })) {
      await handleFailedDelivery(entry, transferId, meta.fileName, host);
      return undefined;
    }
  }

  if (!host.isTransferAlive(entry, transferId)) {
    return undefined;
  }
  if (!await host.postToPanel(entry, {
    type: 'documentEnd',
    transferId,
  })) {
    await handleFailedDelivery(entry, transferId, meta.fileName, host);
    return undefined;
  }
  return transferId;
}

export async function handleFailedDelivery<TEntry extends TransferEntry>(
  entry: TEntry,
  transferId: number,
  fileName: string,
  host: Pick<DocumentTransferHost<TEntry>, 'isTransferAlive' | 'isWebviewVisibleOrRetained' | 'postToPanel' | 'logError'>,
): Promise<void> {
  if (!host.isTransferAlive(entry, transferId)) {
    if (!entry.disposed && !host.isWebviewVisibleOrRetained(entry)) {
      entry.lifecycle = 'unready';
      entry.transferId = 0;
    }
    return;
  }
  await abortTransfer(entry, transferId, fileName, host);
}

/**
 * Tells the webview a transfer failed so it shows its error state with the
 * retry button, rather than waiting out its stall watchdog. Only the transfer
 * that failed may be aborted: a newer one started meanwhile is left alone.
 */
export async function abortTransfer<TEntry extends TransferEntry>(
  entry: TEntry,
  transferId: number,
  fileName: string,
  host: Pick<DocumentTransferHost<TEntry>, 'postToPanel' | 'logError'>,
): Promise<void> {
  if (entry.disposed || entry.transferId !== transferId) {
    return;
  }
  host.logError(`Transferring ${fileName} to the webview failed: a message was not delivered.`);
  entry.transferId = 0;
  await host.postToPanel(entry, {
    type: 'hostError',
    message: 'ShowDocx could not send the document to the viewer.',
  });
}
