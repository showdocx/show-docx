import * as path from 'node:path';
import * as vscode from 'vscode';
import { freeName, imageName, readMedia } from './text/documentFacts';
import { stripDocumentExtension } from '../shared/documentExtensions';
import { getLog } from './log';
import type { ZipValidationOptions } from './docxLoader';
import { forNotification } from './utils/forNotification';
import { isUriContained } from './utils/uriContainment';

/**
 * Writes the images out of a document to a folder.
 *
 * The pictures are already stored in the package as ordinary files, so this
 * copies them rather than decoding anything. Getting a diagram out of a
 * specification and into a README otherwise means opening Word.
 */

export interface ExtractImagesHost {
  read(uri: vscode.Uri): Promise<Uint8Array>;
  zipValidationOptions?(): ZipValidationOptions;
  /** Whether writing `file` stays inside `folder`. Defaults to following links on disk. */
  isContained?(file: vscode.Uri, folder: vscode.Uri): Promise<boolean>;
}

export async function extractImages(
  source: vscode.Uri | undefined,
  host: ExtractImagesHost,
): Promise<void> {
  if (!source) {
    void vscode.window.showWarningMessage(
      'ShowDocx: open or select a Word document to extract its valid images.',
    );
    return;
  }

  const name = path.basename(source.path);
  const safeName = forNotification(name);
  try {
    const media = await readMedia(await host.read(source), host.zipValidationOptions?.());
    if (media.length === 0) {
      void vscode.window.showInformationMessage(`ShowDocx: ${safeName} contains no valid images.`);
      return;
    }

    const folder = await vscode.window.showOpenDialog({
      canSelectFiles: false,
      canSelectFolders: true,
      canSelectMany: false,
      openLabel: 'Extract here',
      title: `Extract ${media.length} valid image${media.length === 1 ? '' : 's'} from ${name}`,
      defaultUri: source.with({ path: path.posix.dirname(source.path) }),
    });
    const target = folder?.[0];
    if (!target) {
      return;
    }

    const base = path.basename(stripDocumentExtension(source.path));
    const names = media.map((entry, index) => imageName(base, index, media.length, entry.name));
    // Compared without case: the file systems most people use ignore it.
    const inFolder = new Set((await listNames(target)).map((name) => name.toLowerCase()));
    const clashes = names.filter((name) => inFolder.has(name.toLowerCase()));

    // Extracting the same document twice, or two documents with the same name,
    // into one folder lands on names already there. Writing over them without
    // asking is what the export never does either.
    let keepBoth = false;
    if (clashes.length > 0) {
      const count = clashes.length;
      const choice = await vscode.window.showWarningMessage(
        `${count} of these images already exist${count === 1 ? 's' : ''} in ${forNotification(path.basename(target.path))}.`,
        {
          modal: true,
          detail: 'Replace them, or keep both by giving the new images numbered names.',
        },
        'Replace',
        'Keep Both',
      );
      if (choice === undefined) {
        return;
      }
      keepBoth = choice === 'Keep Both';
    }

    const isContained = host.isContained ?? isUriContained;
    const written: vscode.Uri[] = [];
    let refused = 0;
    for (const [index, entry] of media.entries()) {
      const planned = names[index] ?? imageName(base, index, media.length, entry.name);
      const name = keepBoth
        ? freeName(planned, (candidate) => inFolder.has(candidate.toLowerCase()))
        : planned;
      inFolder.add(name.toLowerCase());
      const file = vscode.Uri.joinPath(target, name);
      // A name already in the folder may be a link, dangling or not, to a file
      // somewhere else. Writing through it would replace that file instead.
      if (!(await isContained(file, target))) {
        getLog().warn(`Not extracting ${name}: it is a link that leads outside ${target.fsPath}.`);
        refused += 1;
        continue;
      }
      await vscode.workspace.fs.writeFile(file, entry.bytes);
      written.push(file);
    }

    getLog().info(`Extracted ${written.length} valid image(s) from ${name} to ${target.fsPath}.`);
    if (refused > 0) {
      void vscode.window.showWarningMessage(
        `ShowDocx skipped ${refused} image${refused === 1 ? '' : 's'}: the folder holds a link under that name that leads outside it. See the ShowDocx log.`,
      );
    }
    if (written.length === 0) {
      return;
    }
    void Promise.resolve(
      vscode.window.showInformationMessage(
        `ShowDocx extracted ${written.length} valid image${written.length === 1 ? '' : 's'} from ${safeName}.`,
        'Show Folder',
      ),
    ).then((choice) => {
      if (choice === 'Show Folder') {
        void Promise.resolve(
          vscode.commands.executeCommand('revealFileInOS', written[0] ?? target),
        ).catch((error: unknown) => {
          getLog().warn(`Revealing extracted images for ${name} failed.`, error);
        });
      }
    }).catch((error: unknown) => {
      getLog().warn(`Showing image extraction notification for ${name} failed.`, error);
    });
  } catch (error: unknown) {
    getLog().error(`Extracting images from ${name} failed.`, error);
    void vscode.window.showErrorMessage(`ShowDocx: could not extract images from ${safeName}.`);
  }
}

/** The names of the files in a folder, or none when it cannot be listed. */
async function listNames(folder: vscode.Uri): Promise<string[]> {
  try {
    return (await vscode.workspace.fs.readDirectory(folder)).map(([name]) => name);
  } catch {
    return [];
  }
}
