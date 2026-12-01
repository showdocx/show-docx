import { createHash } from 'node:crypto';
import * as path from 'node:path';
import type * as vscode from 'vscode';
import type { DocxDocument } from '../docxDocument';
import { forNotification } from '../utils/forNotification';
import { stripDocumentExtension } from '../../shared/documentExtensions';
import type { CopyKind } from '../../shared/documentTypes';
import { AUTO_PRINT_SCRIPT, addAutoPrintScript } from '../../shared/exportDocument';

export type ExportLocation = 'ask' | 'alongside';

export interface ExportOptions {
  readonly extension: string;
  readonly filters: Record<string, string[]>;
  readonly title: string;
}

export interface DocumentExportHost {
  getExportLocation(sourceUri: vscode.Uri): ExportLocation;
  writeFile(target: vscode.Uri, bytes: Uint8Array): PromiseLike<void>;
  exists(target: vscode.Uri): Promise<boolean>;
  showSaveDialog(options: vscode.SaveDialogOptions): PromiseLike<vscode.Uri | undefined>;
  showWarningMessage(
    message: string,
    options?: vscode.MessageOptions,
    ...items: string[]
  ): PromiseLike<string | undefined>;
  showInformationMessage(message: string, ...items: string[]): PromiseLike<string | undefined>;
  setStatusBarMessage(message: string, hideAfterTimeout: number): unknown;
  withProgress<T>(title: string, task: () => Promise<T>): PromiseLike<T>;
  writeClipboard(text: string): PromiseLike<void>;
  openExternal(target: vscode.Uri): PromiseLike<boolean>;
  openFile(target: vscode.Uri): void;
  isUriContained(target: vscode.Uri, folder: vscode.Uri): Promise<boolean>;
  convertToMarkdown(document: DocxDocument): Promise<string>;
  convertToPlainText(document: DocxDocument): Promise<string>;
  notify(kind: 'error' | 'warning', message: string): Promise<void>;
  logWarn(message: string): void;
  logError(message: string, error: unknown): void;
}

export async function saveHtmlExport(
  sourceUri: vscode.Uri,
  html: string,
  write: (uri: vscode.Uri, contents: string, options: ExportOptions) => Promise<vscode.Uri | undefined>,
  host: Pick<DocumentExportHost, 'showInformationMessage' | 'openFile'>,
): Promise<void> {
  const target = await write(sourceUri, html, {
    extension: '.html',
    filters: { 'HTML document': ['html', 'htm'] },
    title: 'Export as HTML',
  });
  if (target) {
    announceExport(target, host);
  }
}

export async function saveMarkdownExport(
  document: DocxDocument,
  write: (uri: vscode.Uri, contents: string, options: ExportOptions) => Promise<vscode.Uri | undefined>,
  host: Pick<
    DocumentExportHost,
    'withProgress' | 'convertToMarkdown' | 'showInformationMessage' | 'openFile'
  >,
): Promise<void> {
  // Converting a large document takes a while; say so rather than sit silent.
  const markdown = await host.withProgress(
    `ShowDocx: converting ${forNotification(path.basename(document.uri.path))} to Markdown...`,
    () => host.convertToMarkdown(document),
  );
  const target = await write(document.uri, markdown, {
    extension: '.md',
    filters: { 'Markdown document': ['md', 'markdown'] },
    title: 'Export as Markdown',
  });
  if (target) {
    announceExport(target, host);
  }
}

export async function exportPdfDocument(
  sourceUri: vscode.Uri,
  html: string,
  write: (uri: vscode.Uri, contents: string, options: ExportOptions) => Promise<vscode.Uri | undefined>,
  host: Pick<DocumentExportHost, 'openExternal' | 'showInformationMessage' | 'openFile'>,
): Promise<void> {
  const printScriptHash = createHash('sha256').update(AUTO_PRINT_SCRIPT, 'utf8').digest('base64');
  const printHtml = addAutoPrintScript(html, printScriptHash);

  const target = await write(sourceUri, printHtml, {
    extension: '.html',
    filters: { 'Printable HTML': ['html', 'htm'] },
    title: 'Save printable HTML, then use Print to PDF in your browser',
  });
  if (!target) {
    return;
  }
  await host.openExternal(target);

  void Promise.resolve(
    host.showInformationMessage(
      `ShowDocx saved ${forNotification(path.basename(target.path))} and opened your browser's print dialog. Choose "Save as PDF" there to produce the PDF.`,
      'Open File',
    ),
  ).then((choice) => {
    if (choice === 'Open File') {
      host.openFile(target);
    }
  });
}

/**
 * Writes an export and says where it went. Which file that is depends on
 * showDocx.exportLocation: "ask" opens the save dialog, "alongside" writes
 * next to the document, because filling in the same dialog on every export of
 * the same file is friction with no decision behind it.
 */
export async function writeExportFile(
  sourceUri: vscode.Uri,
  contents: string,
  options: ExportOptions,
  host: Pick<
    DocumentExportHost,
    'getExportLocation' | 'writeFile' | 'exists' | 'showSaveDialog' | 'showWarningMessage' | 'isUriContained' | 'logWarn'
  >,
): Promise<vscode.Uri | undefined> {
  const target = await resolveExportTarget(sourceUri, options, host);
  if (!target) {
    return undefined;
  }
  await host.writeFile(target, new TextEncoder().encode(contents));
  return target;
}

export async function resolveExportTarget(
  sourceUri: vscode.Uri,
  options: ExportOptions,
  host: Pick<
    DocumentExportHost,
    'getExportLocation' | 'exists' | 'showSaveDialog' | 'showWarningMessage' | 'isUriContained' | 'logWarn'
  >,
): Promise<vscode.Uri | undefined> {
  const defaultUri = sourceUri.with({
    path: stripDocumentExtension(sourceUri.path) + options.extension,
  });
  if (host.getExportLocation(sourceUri) === 'ask') {
    return host.showSaveDialog({
      defaultUri,
      filters: options.filters,
      saveLabel: 'Export',
      title: options.title,
    });
  }

  const name = forNotification(path.basename(defaultUri.path));
  // Skipping the dialog must not mean silently replacing someone's work.
  if (await host.exists(defaultUri)) {
    const choice = await host.showWarningMessage(
      `${name} already exists. Replace it?`,
      { modal: true },
      'Replace',
    );
    if (choice !== 'Replace') {
      return undefined;
    }
  }
  // Nor writing through a link to somewhere else. A dangling one reads as
  // missing above, so it would otherwise be followed without a question.
  // Checked last, after the dialog, so it is as close to the write as it can be.
  const folder = defaultUri.with({ path: path.posix.dirname(defaultUri.path) });
  if (!(await host.isUriContained(defaultUri, folder))) {
    host.logWarn(`Not exporting ${path.basename(defaultUri.path)}: it is a link that leads outside the document's folder.`);
    void host.showWarningMessage(
      `ShowDocx did not export ${name}: a link with that name beside the document leads outside its folder. Set showDocx.exportLocation to "ask" to choose where the export goes.`,
    );
    return undefined;
  }
  return defaultUri;
}

export function announceExport(
  target: vscode.Uri,
  host: Pick<DocumentExportHost, 'showInformationMessage' | 'openFile'>,
): void {
  void Promise.resolve(
    host.showInformationMessage(
      `ShowDocx exported ${forNotification(path.basename(target.path))}.`,
      'Open File',
    ),
  ).then((choice) => {
    if (choice === 'Open File') {
      host.openFile(target);
    }
  });
}

export async function copyDocumentToClipboard(
  document: DocxDocument,
  format: 'Markdown' | 'plain text',
  host: Pick<
    DocumentExportHost,
    'withProgress' | 'convertToMarkdown' | 'convertToPlainText' | 'showWarningMessage' | 'writeClipboard' | 'setStatusBarMessage' | 'logError' | 'notify'
  >,
): Promise<void> {
  const name = path.basename(document.uri.path);
  const safeName = forNotification(name);
  try {
    const text = await host.withProgress(
      `ShowDocx: reading ${safeName}...`,
      () => (format === 'Markdown'
        ? host.convertToMarkdown(document)
        : host.convertToPlainText(document)),
    );
    if (text === '') {
      void host.showWarningMessage(`ShowDocx: ${safeName} has no text to copy.`);
      return;
    }
    await host.writeClipboard(text);
    void host.setStatusBarMessage(`ShowDocx copied ${safeName} as ${format}.`, 4000);
  } catch (error: unknown) {
    host.logError(`Copying ${name} as ${format} failed.`, error);
    void host.notify('error', `${safeName} could not be converted to ${format}.`);
  }
}

export function copyStatusMessage(kind: CopyKind | string | undefined): string {
  switch (kind) {
    case 'link':
      return 'ShowDocx copied the link address.';
    case 'table-markdown':
      return 'ShowDocx copied the table as Markdown.';
    case 'table-tsv':
      return 'ShowDocx copied the table as TSV.';
    case 'comments':
      return 'ShowDocx copied comments and changes as Markdown.';
    case 'selection':
    default:
      return 'ShowDocx copied the selection.';
  }
}
