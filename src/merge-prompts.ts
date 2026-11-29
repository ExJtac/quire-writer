import { fieldKeyword, quoteFieldText, tokenizeInstruction, type Expression, type RawInstruction } from './merge-condition';
import { invalidXmlText } from './recipient-data';

type PromptOptions = { prompt: string; once: boolean; defaultText?: string };
export type PromptField = PromptOptions & ({ kind: 'FILLIN' } | { kind: 'ASK'; bookmark: string });
export type BookmarkReference = { kind: 'REF'; bookmark: string; letterCase?: 'upper' | 'lower' };
export type BookmarkAssignment<Field> = { kind: 'SET'; bookmark: string; value: Expression<Field> };
export type PromptInsertion = PromptField | BookmarkReference | { kind: 'SET'; bookmark: string; text: string };
export type MergePromptRequest = {
  prompt: string; once: boolean; defaultText: string; recipientNumber: number; recipientLabel: string;
};
export type RequestMergeAnswer = (prompt: MergePromptRequest) => Promise<string>;

// Word's field dialog requires a bookmark to start with a letter; imported hidden bookmarks can start with an underscore.
const bookmarkName = /^[\p{L}_][\p{L}\p{N}_]{0,39}$/u;
const invalidInstruction = (kind: string) => () => new Error(`The template contains an unsupported mail merge ${kind} field.`);

export function declaredBookmark(raw: RawInstruction): string | undefined {
  const keyword = fieldKeyword(raw);
  if (keyword !== 'ASK' && keyword !== 'SET') return;
  const name = readBookmark(raw, keyword);
  return name && bookmarkName.test(name) ? name.toLowerCase() : undefined;
}

function readBookmark(raw: RawInstruction, kind: string): string | undefined {
  const first = raw[0];
  if (typeof first !== 'string') return;
  const operands = kind ? first.trimStart().slice(kind.length).trimStart() : first.trimStart();
  const name = /^(?:"([^"\\]+)"|([^\s"\\]+))(?=\s|$)/u.exec(operands);
  return name?.[1] ?? name?.[2];
}

export function referencedBookmark(raw: RawInstruction, known: ReadonlySet<string>): string | undefined {
  const kind = fieldKeyword(raw);
  if (kind !== 'REF' && (raw.length !== 1 || typeof raw[0] !== 'string' || !bookmarkName.test(raw[0].trim()))) return;
  const name = readBookmark(raw, kind === 'REF' ? 'REF' : '')?.toLowerCase();
  return name && known.has(name) ? name : undefined;
}

function textOf<Field>(token: Expression<Field> | undefined): string | undefined {
  if (!token) return;
  if (token.quoted && !token.parts.length) return '';
  if (token.parts.length === 1 && typeof token.parts[0] === 'string') return token.parts[0];
}

function switchOf<Field>(token: Expression<Field>): string | undefined {
  const text = textOf(token);
  if (!token.quoted && text?.startsWith('\\')) return text.toLowerCase();
}

export function parsePrompt(raw: RawInstruction, kind: 'ASK'): Extract<PromptField, { kind: 'ASK' }>;
export function parsePrompt(raw: RawInstruction, kind: 'FILLIN'): Extract<PromptField, { kind: 'FILLIN' }>;
export function parsePrompt(raw: RawInstruction, kind: 'ASK' | 'FILLIN'): PromptField {
  const invalid = invalidInstruction(kind);
  const [, ...tokens] = tokenizeInstruction(raw, () => undefined, invalid);
  const bookmark = kind === 'ASK' ? textOf(tokens.shift()) : undefined;
  if (kind === 'ASK' && (!bookmark || !bookmarkName.test(bookmark))) throw invalid();
  const prompt = tokens[0] && !switchOf(tokens[0]) ? textOf(tokens.shift()) : undefined;
  let defaultText: string | undefined;
  let once = false;
  while (tokens.length) {
    const flag = switchOf(tokens.shift()!);
    if (flag === '\\o' && !once) once = true;
    else if (flag === '\\d' && defaultText === undefined) {
      const operand = tokens.shift();
      defaultText = textOf(operand);
      if (defaultText === undefined || operand && switchOf(operand)) throw invalid();
    } else if (flag === '\\*' && /^(mergeformat|charformat)$/i.test(textOf(tokens.shift()) ?? '')) continue;
    else throw invalid();
  }
  const options = { prompt: prompt || (bookmark ? `Enter a value for ${bookmark}.` : 'Enter the text to insert.'), once, defaultText };
  return kind === 'ASK' ? { kind, bookmark: bookmark!.toLowerCase(), ...options } : { kind, ...options };
}

export function parseAssignment<Field>(raw: RawInstruction, compile: (nested: RawInstruction) => Field | undefined): BookmarkAssignment<Field> {
  const invalid = invalidInstruction('SET');
  const [, name, value, ...flags] = tokenizeInstruction(raw, compile, invalid);
  const bookmark = textOf(name);
  const formatted = flags.length === 2 && switchOf(flags[0]) === '\\*' && /^(mergeformat|charformat)$/i.test(textOf(flags[1]) ?? '');
  if (!bookmark || !bookmarkName.test(bookmark) || !value || flags.length && !formatted) throw invalid();
  return { kind: 'SET', bookmark: bookmark.toLowerCase(), value };
}

export function parseReference(raw: RawInstruction, bookmark: string): BookmarkReference {
  const invalid = invalidInstruction('REF');
  const [, , ...flags] = tokenizeInstruction(raw, () => undefined, invalid);
  let letterCase: BookmarkReference['letterCase'];
  while (flags.length) {
    const flag = switchOf(flags.shift()!);
    if (flag === '\\h') continue;
    if (flag !== '\\*') throw invalid();
    const format = textOf(flags.shift())?.toLowerCase();
    if (format === 'upper' || format === 'lower') letterCase = format;
    else if (format !== 'mergeformat' && format !== 'charformat') throw invalid();
  }
  return { kind: 'REF', bookmark, letterCase };
}

export function promptFieldInstruction(insertion: PromptInsertion): string {
  if ('bookmark' in insertion && !bookmarkName.test(insertion.bookmark)) {
    throw new Error('Enter a bookmark name of up to 40 letters, numbers, or underscores, beginning with a letter or underscore.');
  }
  const prefix = insertion.kind + ('bookmark' in insertion ? ' ' + insertion.bookmark : '');
  if (insertion.kind === 'REF') return prefix;
  if (insertion.kind === 'SET') {
    if (invalidXmlText.test(insertion.text)) throw new Error('The bookmark text contains characters that Word cannot store.');
    return prefix + ' ' + quoteFieldText(insertion.text);
  }
  if (!insertion.prompt.trim() || invalidXmlText.test(insertion.prompt + (insertion.defaultText ?? ''))) {
    throw new Error('Enter a prompt that Word can store.');
  }
  return [prefix, quoteFieldText(insertion.prompt), insertion.defaultText !== undefined && '\\d ' + quoteFieldText(insertion.defaultText),
    insertion.once && '\\o'].filter(Boolean).join(' ');
}
