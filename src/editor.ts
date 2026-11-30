import { SuperDoc, type DocumentMode } from 'superdoc';
import 'superdoc/style.css';
import type { SharedRoom } from './coauthor';
import { mergeFieldAttributes, type MergeInsertion } from './mail-merge';
import type { VbaEdit } from './vba-runtime';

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
        documentMode: room?.readOnly ? 'viewing' : 'editing',
        allowSelectionInViewMode: true,
        role: room?.readOnly ? 'viewer' : 'editor',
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

export function documentCaretHasFocus(engine: SuperDoc): boolean {
  const editor = presentationFor(engine)?.getActiveEditor();
  return Boolean(editor?.state.selection.empty && editor.view?.hasFocus());
}

export function selectedDocumentText({ canvas, engine }: EditorView, limit: number): string {
  const range = canvas.ownerDocument.getSelection();
  if (range?.anchorNode && range.focusNode && !range.isCollapsed &&
      canvas.contains(range.anchorNode) && canvas.contains(range.focusNode)) {
    return range.toString().slice(0, limit).trim();
  }
  const editor = presentationFor(engine)?.getActiveEditor();
  if (!editor) return '';
  const { doc, selection } = editor.state;
  return selection.empty ? '' : doc.textBetween(selection.from, Math.min(selection.to, selection.from + 2 * limit), ' ').slice(0, limit).trim();
}

export function handleSequenceFieldInput(engine: SuperDoc, event: InputEvent): void {
  if (event.defaultPrevented || !event.cancelable || event.isComposing || event.inputType !== 'insertText' || !event.data) return;
  const editor = presentationFor(engine)?.getActiveEditor();
  const view = editor?.view;
  if (!editor || !view?.editable || event.target !== view.dom) return;
  const selection = view.state.selection;
  if (!selection.empty || selection.$from.nodeBefore?.type.name !== 'sequenceField') return;
  // WebKit can insert native text inside the read-only field's DOM when the
  // caret is directly after it. Apply the input at the editor's document caret.
  if (editor.commands.insertContent(event.data, { asText: true, applyInputRules: true })) event.preventDefault();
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

export function prepareMergeField(engine: SuperDoc, insertion: MergeInsertion): () => void {
  const presentation = presentationFor(engine);
  const editor = presentation?.getActiveEditor();
  if (!presentation || !editor || !editor.state.selection.empty) {
    throw new Error('Place the cursor where you want to insert the merge field.');
  }
  const { doc, selection, storedMarks } = editor.state;
  const marks = storedMarks ?? selection.$from.marks();
  // The pinned editor serializes this inline node as a complex Word field.
  const field = {
    type: 'sequenceField',
    attrs: {
      ...mergeFieldAttributes(insertion),
      marksAsAttrs: marks.map((mark) => mark.toJSON()),
    },
  };
  return () => {
    const target = editor.state.doc === doc ? selection : editor.state.selection;
    presentation.focus();
    if (!target.empty || !editor.commands.insertContentAt(target.from, field)) {
      throw new Error('The merge field could not be inserted at this position.');
    }
  };
}

export function prepareMediaLink(engine: SuperDoc): (href: string, label: string) => void {
  const presentation = presentationFor(engine);
  const editor = presentation?.getActiveEditor();
  const original = editor?.state.doc;
  const story = presentation?.getActiveStoryLocator();
  const selection = editor?.doc.selection.current();
  return (href, label) => {
    if (!editor?.isEditable || !selection?.empty || !selection.target || (story && story.storyType !== 'body') ||
        (selection.target.story && selection.target.story.storyType !== 'body')) {
      throw new Error('Place the cursor in the document body before inserting a media link.');
    }
    if (editor.state.doc !== original) throw new Error('The document changed. Reopen Attachments at the new insertion point.');
    const [point] = selection.target.segments;
    const result = editor.doc.hyperlinks.insert({
      target: { kind: 'text', ...point },
      text: label,
      link: { destination: { href }, target: '_self' },
    });
    if (!result.success) throw new Error(result.failure.message);
  };
}

export function prepareVbaEdits(engine: SuperDoc): (edits: VbaEdit[]) => void {
  const presentation = presentationFor(engine);
  const editor = presentation?.getActiveEditor();
  const original = editor?.state;
  const story = presentation?.getActiveStoryLocator();
  return (edits) => {
    if (!editor || !original || !editor.isEditable || (story && story.storyType !== 'body')) {
      throw new Error('Open the document body in Editing mode before applying a macro.');
    }
    if (editor.state.doc !== original.doc) throw new Error('The document changed. Reopen the VBA project to capture the new document.');
    const { paragraph, tab } = editor.schema.nodes;
    const tr = editor.state.tr;
    let { from, to } = original.selection;
    let moved = false;

    function write(start: number, finish: number, text: string): number {
      let position = start;
      const point = tr.doc.resolve(start);
      const marks = (start === finish ? point.marks() : point.marksAcross(tr.doc.resolve(finish))) ?? [];
      tr.delete(start, finish);
      for (const [lineIndex, line] of text.split(/\r\n|\r|\n/).entries()) {
        if (lineIndex) {
          const depth = tr.doc.resolve(position).depth;
          tr.split(position, depth, [{ type: paragraph }]);
          position += depth * 2;
        }
        for (const [pieceIndex, piece] of line.split('\t').entries()) {
          if (pieceIndex) {
            const node = tab.create();
            tr.insert(position, node);
            position += node.nodeSize;
          }
          if (piece) {
            tr.insert(position, tr.doc.type.schema.text(piece, marks));
            position += piece.length;
          }
        }
      }
      return position;
    }

    for (const { target, text } of edits) {
      if (target === 'selection') {
        const start = tr.doc.resolve(from), finish = tr.doc.resolve(to);
        const inParagraph = (point: typeof start) => point.depth >= 1 && point.node(1).type === paragraph &&
          (point.depth === 1 || (point.depth === 2 && point.parent.type === editor.schema.nodes.run));
        if (!inParagraph(start) || !inParagraph(finish) || start.start(1) !== finish.start(1)) {
          throw new Error('Select text or place the cursor in one body paragraph before applying this macro.');
        }
        from = to = write(from, to, text);
        moved = true;
      } else {
        const firstStep = tr.steps.length;
        if (tr.doc.lastChild?.type !== paragraph) tr.insert(tr.doc.content.size, paragraph.create());
        const end = tr.doc.content.size - 1;
        write(end, end, text);
        const mapping = tr.mapping.slice(firstStep);
        from = mapping.map(from, -1);
        to = mapping.map(to, -1);
      }
    }
    if (!tr.docChanged) return;
    editor.dispatch(tr);
    if (moved) editor.commands.setTextSelection({ from, to });
  };
}

export type { DocumentMode };
