import type { VbaProject } from './macro-word';
import type { Attachment } from './attachments';
import type { MacroFormat } from './docx';

export type DraftSummary = {
  id: string;
  name: string;
  revision: number;
  modified: number;
};

export type DraftExtras = { macros?: VbaProject; macroFormat?: MacroFormat; attachments?: Attachment[] };
export type SavedDocument = DraftSummary & DraftExtras & { file: Blob };
export type LoadedAttachmentBytes = { attachmentBytes: Map<string, ArrayBuffer> };

export type VersionSummary = {
  id: string;
  documentId: string;
  name: string;
  modified: number;
};

export type DocumentVersion = VersionSummary & DraftExtras & { file: Blob };

export type TemplateSummary = { id: string; name: string; modified: number };
export type SavedTemplate = TemplateSummary & { file: Blob; attachments?: Attachment[] };

export class DraftConflict extends Error {
  constructor() {
    super('This document changed in another tab. Download your copy before switching documents.');
  }
}

type StoredFile = { file: Blob | ArrayBuffer; mimeType?: string };
type SnapshotStore = 'versions' | 'templates';
type StoreName = 'documents' | SnapshotStore;
type StoredDraft = DraftSummary & DraftExtras & StoredFile;
type StoredAttachment = { digest: string; bytes: ArrayBuffer; references: number };

function restoreFile({ file, mimeType }: StoredFile): Blob {
  return file instanceof Blob ? file : new Blob([file], { type: mimeType });
}

async function storeFile(file: Blob): Promise<StoredFile> {
  // IndexedDB can store the bytes directly without WebKit's Blob file staging.
  return { file: await file.arrayBuffer(), mimeType: file.type };
}

let connection: Promise<IDBDatabase> | undefined;

function database(): Promise<IDBDatabase> {
  return connection ??= new Promise<IDBDatabase>((resolve, reject) => {
    const request = indexedDB.open('quire-writer', 5);
    request.onupgradeneeded = ({ oldVersion }) => {
      const db = request.result;
      if (oldVersion < 1) db.createObjectStore('documents', { keyPath: 'id' });
      if (oldVersion < 2) db.createObjectStore('versions', { keyPath: 'id' });
      if (oldVersion < 3) {
        // Key cursors list the metadata without retrieving the document bytes.
        request.transaction!.objectStore('documents')
          .createIndex('draftHeaders', ['modified', 'id', 'name', 'revision']);
        request.transaction!.objectStore('versions')
          .createIndex('versionHeaders', ['documentId', 'modified', 'id', 'name']);
      }
      if (oldVersion < 4) db.createObjectStore('attachmentBytes', { keyPath: 'digest' });
      if (oldVersion < 5) {
        db.createObjectStore('templates', { keyPath: 'id' })
          .createIndex('templateHeaders', ['modified', 'id', 'name']);
      }
    };
    request.onsuccess = () => {
      const db = request.result;
      db.onversionchange = () => {
        db.close();
        connection = undefined;
      };
      resolve(db);
    };
    request.onerror = () => reject(request.error);
    request.onblocked = () => reject(new Error('Close other Quire Writer tabs to finish opening local storage.'));
  }).catch((error: unknown) => {
    connection = undefined;
    throw error;
  });
}

async function readHeaders<Key extends IDBValidKey[]>(
  store: StoreName,
  index: string,
  range?: IDBKeyRange,
): Promise<Key[]> {
  const db = await database();
  return new Promise((resolve, reject) => {
    const keys: Key[] = [];
    const request = db.transaction(store).objectStore(store).index(index).openKeyCursor(range, 'prev');
    request.onsuccess = () => {
      const cursor = request.result;
      if (!cursor) {
        resolve(keys);
        return;
      }
      keys.push(cursor.key as Key);
      cursor.continue();
    };
    request.onerror = () => reject(request.error);
  });
}

async function readRecord<Summary extends DraftExtras>(
  store: StoreName,
  id: string,
): Promise<(Summary & { file: Blob } & LoadedAttachmentBytes) | undefined> {
  const db = await database();
  return new Promise((resolve, reject) => {
    const transaction = db.transaction([store, 'attachmentBytes']);
    const request = transaction.objectStore(store).get(id) as IDBRequest<Summary & StoredFile | undefined>;
    const attachmentBytes = new Map<string, ArrayBuffer>();
    request.onsuccess = () => {
      const digests = new Set(request.result?.attachments?.map(({ digest }) => digest));
      const assets = transaction.objectStore('attachmentBytes');
      for (const digest of digests) {
        const attachment = assets.get(digest) as IDBRequest<StoredAttachment | undefined>;
        attachment.onsuccess = () => {
          if (attachment.result) attachmentBytes.set(digest, attachment.result.bytes);
        };
      }
    };
    transaction.oncomplete = () => {
      const record = request.result;
      if (!record) return resolve(undefined);
      resolve({ ...record, file: restoreFile(record), attachmentBytes });
    };
    transaction.onabort = () => reject(transaction.error);
  });
}

export async function readDrafts(): Promise<DraftSummary[]> {
  const keys = await readHeaders<[number, string, string, number]>('documents', 'draftHeaders');
  return keys.map(([modified, id, name, revision]) => ({ id, name, revision, modified }));
}

export function readDraft(id: string): Promise<(SavedDocument & LoadedAttachmentBytes) | undefined> {
  return readRecord<DraftSummary & DraftExtras>('documents', id);
}

function changeAttachmentReferences(
  store: IDBObjectStore,
  previous: readonly Attachment[],
  next: readonly Attachment[],
  newBytes: ReadonlyMap<string, ArrayBuffer> | undefined,
  onMissing: () => void,
): void {
  // Count document or version references, so aliases of one file in the
  // same draft can share the same stored payload.
  const before = new Set(previous.map(({ digest }) => digest));
  const after = new Map(next.map((attachment) => [attachment.digest, attachment.size]));
  for (const digest of before) {
    if (after.has(digest)) continue;
    const request = store.get(digest) as IDBRequest<StoredAttachment | undefined>;
    request.onsuccess = () => {
      const record = request.result;
      if (!record || record.references <= 1) store.delete(digest);
      else store.put({ ...record, references: record.references - 1 });
    };
  }
  for (const [digest, size] of after) {
    if (before.has(digest)) continue;
    const request = store.get(digest) as IDBRequest<StoredAttachment | undefined>;
    request.onsuccess = () => {
      const record = request.result;
      const bytes = record?.bytes ?? newBytes?.get(digest);
      if (!bytes || bytes.byteLength !== size) {
        onMissing();
        return;
      }
      store.put({ digest, bytes, references: (record?.references ?? 0) + 1 });
    };
  }
}

export async function writeDraft(
  draft: SavedDocument, expectedRevision: number, newBytes?: ReadonlyMap<string, ArrayBuffer>,
): Promise<void> {
  const record: StoredDraft = { ...draft, ...await storeFile(draft.file) };
  const db = await database();
  return new Promise((resolve, reject) => {
    const transaction = db.transaction(['documents', 'attachmentBytes'], 'readwrite');
    const store = transaction.objectStore('documents');
    let failure: Error | undefined;
    const abort = (error: Error) => {
      failure = error;
      transaction.abort();
    };
    const request = store.get(draft.id) as IDBRequest<StoredDraft | undefined>;
    request.onsuccess = () => {
      if ((request.result?.revision ?? 0) !== expectedRevision) {
        abort(new DraftConflict());
      } else {
        changeAttachmentReferences(transaction.objectStore('attachmentBytes'), request.result?.attachments ?? [],
          draft.attachments ?? [], newBytes, () => abort(new Error('An attachment is missing from local storage.')));
        store.put(record);
      }
    };
    transaction.oncomplete = () => resolve();
    transaction.onabort = () => reject(failure ?? transaction.error);
  });
}

export async function listVersions(documentId: string): Promise<VersionSummary[]> {
  const range = IDBKeyRange.bound([documentId], [documentId, []], false, true);
  const keys = await readHeaders<[string, number, string, string]>('versions', 'versionHeaders', range);
  return keys.map(([idOfDocument, modified, id, name]) => ({ id, documentId: idOfDocument, name, modified }));
}

export function readVersion(id: string): Promise<(DocumentVersion & LoadedAttachmentBytes) | undefined> {
  return readRecord<VersionSummary & DraftExtras>('versions', id);
}

export function saveVersion(version: DocumentVersion, newBytes?: ReadonlyMap<string, ArrayBuffer>): Promise<void> {
  return addSnapshot('versions', version, newBytes);
}

export async function listPersonalTemplates(): Promise<TemplateSummary[]> {
  const keys = await readHeaders<[number, string, string]>('templates', 'templateHeaders');
  return keys.map(([modified, id, name]) => ({ id, name, modified }));
}

export function readPersonalTemplate(id: string): Promise<(SavedTemplate & LoadedAttachmentBytes) | undefined> {
  return readRecord<TemplateSummary & Pick<SavedTemplate, 'attachments'>>('templates', id);
}

export function savePersonalTemplate(template: SavedTemplate, newBytes?: ReadonlyMap<string, ArrayBuffer>): Promise<void> {
  return addSnapshot('templates', template, newBytes);
}

async function addSnapshot(
  store: SnapshotStore, snapshot: DocumentVersion | SavedTemplate, newBytes?: ReadonlyMap<string, ArrayBuffer>,
): Promise<void> {
  const record = { ...snapshot, ...await storeFile(snapshot.file) };
  const db = await database();
  return new Promise((resolve, reject) => {
    const transaction = db.transaction([store, 'attachmentBytes'], 'readwrite');
    let failure: Error | undefined;
    changeAttachmentReferences(transaction.objectStore('attachmentBytes'), [], snapshot.attachments ?? [], newBytes, () => {
      failure = new Error('An attachment is missing from local storage.');
      transaction.abort();
    });
    transaction.objectStore(store).add(record);
    transaction.oncomplete = () => resolve();
    transaction.onabort = () => reject(failure ?? transaction.error);
  });
}

export async function removePersonalTemplate(id: string): Promise<void> {
  const db = await database();
  return new Promise((resolve, reject) => {
    const transaction = db.transaction(['templates', 'attachmentBytes'], 'readwrite');
    const templates = transaction.objectStore('templates');
    const request = templates.get(id) as IDBRequest<Pick<SavedTemplate, 'attachments'> | undefined>;
    request.onsuccess = () => {
      if (!request.result) return;
      changeAttachmentReferences(transaction.objectStore('attachmentBytes'), request.result.attachments ?? [], [],
        undefined, () => transaction.abort());
      templates.delete(id);
    };
    transaction.oncomplete = () => resolve();
    transaction.onabort = () => reject(transaction.error);
  });
}
