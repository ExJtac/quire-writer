import { SuperDoc, type DocumentMode } from 'superdoc';
import 'superdoc/style.css';
import type { SharedRoom } from './coauthor';
import { buildConditionalMerge, buildMergeInstruction, type MergeFieldOptions } from './mail-merge';
import type { MergeCondition } from './merge-condition';

export type EditorView = {
  engine: SuperDoc;
  canvas: HTMLElement;
  toolbar: HTMLElement;
  destroy: () => void;
};

type EditorEvents = {
  changed: () => void;
  pagination: (pages: number) => void;
  zoom: (value: number) => void;
  error: (error: unknown) => void;
};

export async function loadEditor(
  file: Blob,
  canvasHost: HTMLElement,
  toolbarHost: HTMLElement,
  events: EditorEvents,
  room?: SharedRoom,
): Promise<EditorView> {
  const id = crypto.randomUUID();
  const canvas = document.createElement('div');
  const toolbar = document.createElement('div');
  canvas.className = 'document-editor staging';
  toolbar.className = 'formatting-toolbar staging';
  toolbar.id = `toolbar-${id}`;
  canvasHost.append(canvas);
  toolbarHost.append(toolbar);

  let engine: SuperDoc | undefined;
  let ready = false;
  const destroy = () => {
    try {
      engine?.destroy();
    } finally {
      canvas.remove();
      toolbar.remove();
    }
  };

  try {
    const live = await new Promise<SuperDoc>((resolve, reject) => {
      const reportError = (error: unknown) => ready ? events.error(error) : reject(error);
      engine = new SuperDoc({
        superdocId: id,
        selector: canvas,
        toolbar: `#${toolbar.id}`,
        document: file,
        documentMode: 'editing',
        allowSelectionInViewMode: true,
        role: 'editor',
        user: { name: 'Quire author', email: 'local@quire.invalid' },
        telemetry: { enabled: false },
        uiDisplayFallbackFont: '"Manrope Variable", sans-serif',
        rulers: false,
        zoom: { initial: 86, mode: 'fit-width', fitWidth: { max: 86, min: 10, padding: 48 } },
        layoutEngineOptions: { virtualization: { enabled: false } },
        modules: {
          ...(room ? { collaboration: { ydoc: room.doc, provider: room.provider } } : {}),
          comments: { displayMode: 'inline' },
          surfaces: { findReplace: true, passwordPrompt: false },
          toolbar: { responsiveToContainer: true, excludeItems: ['zoom', 'documentMode'], showTableOfContentsButton: true },
        },
        onReady: ({ superdoc }) => resolve(superdoc),
        onEditorUpdate: events.changed,
        onCommentsUpdate: events.changed,
        onZoomChange: ({ zoom }) => events.zoom(zoom),
        onPaginationUpdate: ({ totalPages }) => events.pagination(totalPages),
        onContentError: ({ error }) => reportError(error),
        onException: ({ error }) => reportError(error),
      });
    });
    ready = true;
    return { engine: live, canvas, toolbar, destroy };
  } catch (error) {
    destroy();
    throw error;
  }
}

function presentationFor(engine: SuperDoc) {
  const documentId = engine.state.documents[0]?.id;
  return documentId ? engine.getPresentationEditorForDocument(documentId) : null;
}

export function insertSectionBreak(engine: SuperDoc): void {
  const presentation = presentationFor(engine);
  const story = presentation?.getActiveStoryLocator();
  const editor = engine.activeEditor;
  const selection = editor?.doc.selection.current().target;
  const blockId = selection?.segments.at(-1)?.blockId;
  if (!editor || !blockId || (story && story.storyType !== 'body') || (selection?.story && selection.story.storyType !== 'body')) {
    throw new Error('Place the cursor in a body paragraph before inserting a section break.');
  }
  const { address } = editor.doc.getNodeById({ nodeId: blockId });
  if (address.kind !== 'block') throw new Error('A section break needs a paragraph as its starting point.');
  const result = editor.doc.create.sectionBreak({
    at: { kind: 'after', target: address },
    breakType: 'nextPage',
  });
  if (!result.success) throw new Error(result.failure.message);
  editor.focus();
}

export function insertRunningPageField(engine: SuperDoc, field: 'page-number' | 'total-page-number'): void {
  const presentation = presentationFor(engine);
  const story = presentation?.getActiveStoryLocator();
  if (!presentation || (story?.storyType !== 'headerFooterPart' && story?.storyType !== 'headerFooterSlot')) {
    throw new Error('Open a header or footer before inserting a page field.');
  }
  const node = field === 'total-page-number'
    ? { type: field, attrs: { instruction: 'NUMPAGES \\* Arabic', pageNumberFormat: 'decimal' } }
    : { type: field };
  if (!presentation.getActiveEditor().commands.insertContent(node)) {
    throw new Error('The page field could not be inserted at this position.');
  }
  presentation.focus();
}

export function insertMergeField(engine: SuperDoc, name: string, options: MergeFieldOptions | MergeCondition): void {
  const presentation = presentationFor(engine);
  const editor = presentation?.getActiveEditor();
  if (!presentation || !editor || !editor.state.selection.empty) {
    throw new Error('Place the cursor where you want to insert the merge field.');
  }
  const marks = editor.state.storedMarks ?? editor.state.selection.$from.marks();
  const conditional = 'comparison' in options;
  // The pinned editor serializes this inline node as a complex Word field.
  if (!editor.commands.insertContent({
    type: 'sequenceField',
    attrs: {
      instruction: conditional ? ' IF ' : buildMergeInstruction(name, options),
      instructionTokens: conditional ? buildConditionalMerge(name, options) : null,
      identifier: conditional ? 'IF' : 'MERGEFIELD',
      resolvedNumber: conditional ? `«If ${name}»` : `«${name}»`,
      marksAsAttrs: marks.map((mark) => mark.toJSON()),
    },
  })) throw new Error('The merge field could not be inserted at this position.');
  presentation.focus();
}

export type { DocumentMode };
