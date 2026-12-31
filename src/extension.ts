// FileStudio extension entry point: registers the six custom editors, the three commands and the fallback for
// text files VS Code cannot pass to a custom editor (too large, binary). All viewer logic lives in viewerProvider.ts.

import * as vscode from 'vscode';
import {
  DocxViewerProvider,
  PdfViewerProvider,
  PptxViewerProvider,
  SheetEditorProvider,
  TextViewerProvider,
  VIEW_TYPES,
  changeDelimiter,
  createTestApi,
  disposeLog,
  fileNameOf,
  getLog,
  markdownReturnStart,
  reopenAsText,
  viewTypeForUri,
  watchMarkdownReturn,
  watchUnreadableTextTabs,
  type FileStudioTestApi,
} from './viewerProvider';

// ===== ACTIVATION =====

/** Returns the test API (contract §13.3) only when VS Code runs the extension's tests (ExtensionMode.Test). */
export function activate(context: vscode.ExtensionContext): FileStudioTestApi | undefined {
  const webviewOptions = { retainContextWhenHidden: true };
  context.subscriptions.push(
    vscode.window.registerCustomEditorProvider(VIEW_TYPES.sheet, new SheetEditorProvider(context.extensionUri, context.globalStorageUri, context.globalState), {
      webviewOptions,
      supportsMultipleEditorsPerDocument: true,
    }),
    vscode.window.registerCustomEditorProvider(VIEW_TYPES.csv, new TextViewerProvider(context.extensionUri, 'csv'), {
      webviewOptions,
      supportsMultipleEditorsPerDocument: true,
    }),
    vscode.window.registerCustomEditorProvider(
      VIEW_TYPES.markdown,
      new TextViewerProvider(context.extensionUri, 'markdown', context.globalState),
      { webviewOptions, supportsMultipleEditorsPerDocument: true },
    ),
    vscode.window.registerCustomEditorProvider(VIEW_TYPES.docx, new DocxViewerProvider(context.extensionUri, context.globalStorageUri), {
      webviewOptions,
      supportsMultipleEditorsPerDocument: true,
    }),
    vscode.window.registerCustomEditorProvider(VIEW_TYPES.pdf, new PdfViewerProvider(context.extensionUri, context.globalStorageUri), {
      webviewOptions,
      supportsMultipleEditorsPerDocument: true,
    }),
    vscode.window.registerCustomEditorProvider(VIEW_TYPES.pptx, new PptxViewerProvider(context.extensionUri, context.globalStorageUri, context.workspaceState), {
      webviewOptions,
      supportsMultipleEditorsPerDocument: true,
    }),
    vscode.commands.registerCommand('fileStudio.openWith', openWithFileStudio),
    // (0.2.2) Ctrl+Shift+V after Markdown Text edit: a hidden command, so menus with Open with FileStudio show no key.
    vscode.commands.registerCommand('fileStudio.markdownBack', () => openWithFileStudio()),
    vscode.commands.registerCommand('fileStudio.reopenAsText', reopenActiveAsText),
    vscode.commands.registerCommand('fileStudio.changeDelimiter', changeActiveDelimiter),
    // CSV/Markdown files VS Code does not pass to extensions as text (over its 50 MB limit, or binary) cannot open in a
    // custom text editor: use the text editor.
    watchUnreadableTextTabs(),
    // (0.2.2) The "Back to Preview / Edit" status item and the Ctrl+Shift+V context key after Markdown Text edit.
    watchMarkdownReturn(),
    // Last, so anything logged while the registrations above are disposed still has a channel.
    { dispose: disposeLog },
  );
  // `vscode.ExtensionMode?.`: a fake `vscode` without the enum (older tests) means normal use, not a crash.
  const modes = vscode.ExtensionMode as typeof vscode.ExtensionMode | undefined;
  return modes && context.extensionMode === modes.Test ? createTestApi() : undefined;
}

export function deactivate(): void {
  // Everything is registered in context.subscriptions and disposed by VS Code.
}

// ===== COMMANDS =====

const SUPPORTED_FILES = '.xlsx, .csv, .tsv, .psv, .ssv, .md, .markdown, .docx, .pdf, .pptx, .pptm, .ppsx, .ppsm, .potx and .potm';

/** URI of the resource in the active editor tab (text, custom, notebook or the modified side of a diff). */
function activeResourceUri(): vscode.Uri | undefined {
  const input = vscode.window.tabGroups.activeTabGroup.activeTab?.input;
  if (
    input instanceof vscode.TabInputText ||
    input instanceof vscode.TabInputCustom ||
    input instanceof vscode.TabInputNotebook
  ) {
    return input.uri;
  }
  if (input instanceof vscode.TabInputTextDiff) return input.modified;
  return vscode.window.activeTextEditor?.document.uri;
}

/**
 * `fileStudio.openWith`. From the explorer the arguments are (clicked uri, all selected uris); from the editor title
 * the resource uri; from the command palette nothing (the active editor's resource is used).
 */
async function openWithFileStudio(arg?: unknown, selection?: unknown): Promise<void> {
  let uris: vscode.Uri[] = [];
  if (Array.isArray(selection) && selection.length > 0) {
    uris = selection.filter((item): item is vscode.Uri => item instanceof vscode.Uri);
  }
  if (uris.length === 0 && arg instanceof vscode.Uri) uris = [arg];
  if (uris.length === 0) {
    const active = activeResourceUri();
    if (active) uris = [active];
  }
  if (uris.length === 0) {
    void vscode.window.showInformationMessage(`Open or select a ${SUPPORTED_FILES} file first.`);
    return;
  }

  // From the palette or the editor title on a text tab of the file: replace that tab, like "Reopen Editor With".
  const group = vscode.window.tabGroups.activeTabGroup;
  const activeInput = group.activeTab?.input;
  const replaceText =
    !Array.isArray(selection) &&
    uris.length === 1 &&
    activeInput instanceof vscode.TabInputText &&
    activeInput.uri.toString() === uris[0].toString();

  // (0.2.2) The way back from Markdown Text edit: the view made now takes the remembered mode and line.
  const endReturn = replaceText ? markdownReturnStart(uris[0]) : undefined;
  try {
    for (const uri of uris) {
      const viewType = viewTypeForUri(uri);
      if (!viewType) {
        void vscode.window.showWarningMessage(`FileStudio cannot open "${fileNameOf(uri)}" (supported: ${SUPPORTED_FILES}).`);
        continue;
      }
      if (replaceText && (await reopenInPlace(uri, viewType))) continue;
      try {
        // Several files: open them as regular (non-preview) tabs so they do not replace each other.
        await vscode.commands.executeCommand('vscode.openWith', uri, viewType, uris.length > 1 ? { preview: false } : undefined);
        if (replaceText) await closeTextTabs(group, uri);
      } catch (err) {
        const message = err instanceof Error ? err.message : String(err);
        getLog().error(`Could not open ${uri.toString(true)} with ${viewType}: ${message}`);
        void vscode.window.showErrorMessage(`FileStudio could not open "${fileNameOf(uri)}": ${message}`);
      }
    }
  } finally {
    endReturn?.();
  }
}

/**
 * (0.2.2) The active text tab becomes FileStudio in place, like VS Code's own "Reopen Editor With": same tab and
 * position, no Save dialog, unsaved changes kept. False when VS Code has no such command (older versions) or it failed.
 */
async function reopenInPlace(uri: vscode.Uri, viewType: string): Promise<boolean> {
  try {
    await vscode.commands.executeCommand('reopenActiveEditorWith', viewType);
    return true;
  } catch (err) {
    const message = err instanceof Error ? err.message : String(err);
    getLog().info(`Could not reopen ${uri.toString(true)} in place with ${viewType} (${message}); opening it in a new tab`);
    return false;
  }
}

/** Closes the text tabs of `uri` in `group`, except unsaved ones (their changes must not be lost). */
async function closeTextTabs(group: vscode.TabGroup, uri: vscode.Uri): Promise<void> {
  const stale = group.tabs.filter(
    (tab) => tab.input instanceof vscode.TabInputText && tab.input.uri.toString() === uri.toString() && !tab.isDirty,
  );
  if (stale.length === 0) return;
  try {
    await vscode.window.tabGroups.close(stale, true);
  } catch (err) {
    const message = err instanceof Error ? err.message : String(err);
    getLog().error(`Could not close the text tab of ${uri.toString(true)}: ${message}`);
  }
}

/** `fileStudio.reopenAsText`: the uri comes from the editor title button, else from the active custom editor tab. */
async function reopenActiveAsText(arg?: unknown): Promise<void> {
  const input = vscode.window.tabGroups.activeTabGroup.activeTab?.input;
  const uri = arg instanceof vscode.Uri ? arg : input instanceof vscode.TabInputCustom ? input.uri : activeResourceUri();
  if (!uri) {
    void vscode.window.showInformationMessage('Open a CSV, TSV, PSV, SSV or Markdown file in FileStudio first.');
    return;
  }
  try {
    await reopenAsText(uri);
  } catch (err) {
    const message = err instanceof Error ? err.message : String(err);
    getLog().error(`Could not reopen ${uri.toString(true)} as text: ${message}`);
    void vscode.window.showErrorMessage(`FileStudio could not reopen "${fileNameOf(uri)}" as text: ${message}`);
  }
}

/** `fileStudio.changeDelimiter`: the uri comes from the editor title menu, else from the active CSV view tab. */
async function changeActiveDelimiter(arg?: unknown): Promise<void> {
  const input = vscode.window.tabGroups.activeTabGroup.activeTab?.input;
  const uri =
    arg instanceof vscode.Uri
      ? arg
      : input instanceof vscode.TabInputCustom && input.viewType === VIEW_TYPES.csv
        ? input.uri
        : undefined;
  if (!uri) {
    void vscode.window.showInformationMessage('Open a CSV, TSV, PSV or SSV file in FileStudio first.');
    return;
  }
  await changeDelimiter(uri);
}
