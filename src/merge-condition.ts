export const mergeComparisons = {
  '=': 'Equals', '<>': 'Does not equal', '>': 'Is greater than', '>=': 'Is at least',
  '<': 'Is less than', '<=': 'Is at most', blank: 'Is blank', filled: 'Is not blank',
} as const;

export type MergeComparison = keyof typeof mergeComparisons;
export type ComparisonOptions = { comparison: MergeComparison; compareTo: string };
export type MergeCondition = ComparisonOptions & { yes: string; no: string };
type Operator = Exclude<MergeComparison, 'blank' | 'filled'>;

// A Word field may contain other fields in its instruction, independently of
// the runs that hold its cached result.
export type RawInstruction = (string | RawInstruction)[];
export type Expression<Field> = { parts: (string | { field: Field })[]; quoted: boolean };
export type ComparisonInstruction<Field> = { left: Expression<Field>; operator: Operator; right: Expression<Field> };
export type ConditionalInstruction<Field> = ComparisonInstruction<Field> & {
  yes: Expression<Field>; no?: Expression<Field>;
};

export function quoteFieldText(value: string): string {
  return '"' + value.replace(/["\\]/g, '\\$&') + '"';
}

export function fieldKeyword(instruction: RawInstruction): string {
  const first = instruction[0];
  return typeof first === 'string' ? /^\s*([A-Z]+)/i.exec(first)?.[1].toUpperCase() ?? '' : '';
}

function decimal(value: string): { sign: number; whole: string; fraction: string } | undefined {
  const match = /^([+-]?)(\d*)(?:\.(\d*))?$/.exec(value.trim());
  if (!match || !(match[2] || match[3])) return undefined;
  const [, prefix, integer, digits = ''] = match;
  const whole = integer.replace(/^0+/, '');
  const fraction = digits.replace(/0+$/, '');
  return { sign: whole || fraction ? (prefix === '-' ? -1 : 1) : 0, whole, fraction };
}

export function comparisonSource(condition: ComparisonOptions): string {
  const blank = condition.comparison === 'blank' || condition.comparison === 'filled';
  const operator = condition.comparison === 'blank' ? '=' : condition.comparison === 'filled' ? '<>' : condition.comparison;
  const value = blank ? '' : condition.compareTo;
  const numeric = operator !== '=' && operator !== '<>' && decimal(value);
  return ' ' + operator + ' ' + (numeric ? value.trim() : quoteFieldText(value));
}

export function conditionalSource(condition: MergeCondition): string {
  return comparisonSource(condition) + ' ' + quoteFieldText(condition.yes) + ' ' + quoteFieldText(condition.no) + ' ';
}

export function tokenizeInstruction<Field>(
  source: RawInstruction, nested: (instruction: RawInstruction) => Field | undefined,
  invalid: () => Error,
): Expression<Field>[] {
  const tokens: Expression<Field>[] = [];
  let parts: Expression<Field>['parts'] = [];
  let text = '';
  let quoted = false;
  let inQuotes = false;
  const saveText = () => {
    if (text) parts.push(text);
    text = '';
  };
  const saveToken = () => {
    saveText();
    if (parts.length || quoted) tokens.push({ parts, quoted });
    parts = [];
    quoted = false;
  };

  for (const fragment of source) {
    if (typeof fragment !== 'string') {
      const field = nested(fragment);
      if (field === undefined) throw invalid();
      saveText();
      parts.push({ field });
      continue;
    }
    for (let index = 0; index < fragment.length; index += 1) {
      const character = fragment[index];
      const following = fragment[index + 1];
      if (inQuotes && character === '\\' && (following === '"' || following === '\\')) {
        text += following;
        index += 1;
      } else if (character === '"') {
        quoted = true;
        inQuotes = !inQuotes;
      } else if (!inQuotes && /\s/.test(character)) saveToken();
      else text += character;
    }
  }
  if (inQuotes) throw invalid();
  saveToken();
  return tokens;
}

function parseComparison<Field>(
  source: RawInstruction, nested: (instruction: RawInstruction) => Field | undefined,
  keyword: 'IF' | 'NEXTIF' | 'SKIPIF',
): { comparison: ComparisonInstruction<Field>; results: Expression<Field>[]; invalid: () => Error } {
  const invalid = () => new Error(`The template contains an unsupported mail merge ${keyword} field.`);
  const tokens = tokenizeInstruction(source, nested, invalid);
  const format = tokens.at(-1);
  if (tokens.length >= 6 && tokens.at(-2)?.parts[0] === '\\*' && format?.parts.length === 1 &&
      String(format.parts[0]).toUpperCase() === 'MERGEFORMAT') tokens.splice(-2);
  const [first, left, comparison, right, ...results] = tokens;
  const operator = comparison?.parts[0];
  if (first?.quoted || first?.parts.length !== 1 || String(first.parts[0]).toUpperCase() !== keyword || !left || !right ||
      !comparison || comparison.quoted || comparison.parts.length !== 1 || typeof operator !== 'string' ||
      !['=', '<>', '>', '>=', '<', '<='].includes(operator)) throw invalid();
  return { comparison: { left, operator: operator as Operator, right }, results, invalid };
}

export function parseConditional<Field>(
  source: RawInstruction, nested: (instruction: RawInstruction) => Field | undefined,
): ConditionalInstruction<Field> {
  const { comparison, results, invalid } = parseComparison(source, nested, 'IF');
  const [yes, no, extra] = results;
  if (!yes || extra) throw invalid();
  return { ...comparison, yes, no };
}

export function parseRecordComparison<Field>(
  source: RawInstruction, nested: (instruction: RawInstruction) => Field | undefined, keyword: 'NEXTIF' | 'SKIPIF',
): ComparisonInstruction<Field> {
  const { comparison, results, invalid } = parseComparison(source, nested, keyword);
  if (results.length) throw invalid();
  return comparison;
}

export function comparisonFields<Field>(condition: ComparisonInstruction<Field> & Partial<Pick<ConditionalInstruction<Field>, 'yes' | 'no'>>): Field[] {
  return [condition.left, condition.right, condition.yes, condition.no].flatMap(expressionFields);
}

export function expressionFields<Field>(expression?: Expression<Field>): Field[] {
  return expression?.parts.flatMap((part) => typeof part === 'string' ? [] : [part.field]) ?? [];
}

function compareText(left: string, right: string): number {
  return left < right ? -1 : Number(left > right);
}

function compareNumbers(left: ReturnType<typeof decimal>, right: ReturnType<typeof decimal>): number | undefined {
  if (!left || !right) return undefined;
  if (left.sign !== right.sign) return left.sign - right.sign;
  return left.sign * (left.whole.length - right.whole.length ||
    compareText(left.whole, right.whole) || compareText(left.fraction, right.fraction));
}

function wildcardMatches(text: string, pattern: string): boolean {
  const chars = [...text];
  const tokens = [...pattern];
  let position = 0;
  let token = 0;
  let star = -1;
  let matchedUntil = 0;
  while (position < chars.length) {
    if (tokens[token] === '*') {
      star = token++;
      matchedUntil = position;
    } else if (tokens[token] === '?' || tokens[token] === chars[position]) {
      position += 1;
      token += 1;
    } else if (star >= 0) {
      token = star + 1;
      position = ++matchedUntil;
    } else return false;
  }
  while (tokens[token] === '*') token += 1;
  return token === tokens.length;
}

function evaluateExpression<Field>(expression: Expression<Field> | undefined, evaluate: (field: Field) => string): string {
  return expression?.parts.map((part) => typeof part === 'string' ? part : evaluate(part.field)).join('') ?? '';
}

function compareValues<Field>(condition: ComparisonInstruction<Field>, leftValue: string, rightValue: string): boolean {
  const left = leftValue.toLowerCase();
  const right = rightValue.toLowerCase();
  const { operator } = condition;
  const comparison = !condition.right.quoted ? compareNumbers(decimal(left), decimal(right)) : undefined;
  const order = comparison ?? compareText(left, right);
  switch (operator) {
    case '=': return /[*?]/.test(right) ? wildcardMatches(left, right) : order === 0;
    case '<>': return /[*?]/.test(right) ? !wildcardMatches(left, right) : order !== 0;
    case '>': return order > 0;
    case '>=': return order >= 0;
    case '<': return order < 0;
    case '<=': return order <= 0;
  }
}

export function evaluateConditional<Field>(condition: ConditionalInstruction<Field>, evaluate: (field: Field) => string): string {
  const matches = compareValues(condition, evaluateExpression(condition.left, evaluate), evaluateExpression(condition.right, evaluate));
  return evaluateExpression(matches ? condition.yes : condition.no, evaluate);
}

export async function resolveExpression<Field>(
  expression: Expression<Field> | undefined, evaluate: (field: Field) => string | Promise<string>,
): Promise<string> {
  let text = '';
  for (const part of expression?.parts ?? []) text += typeof part === 'string' ? part : await evaluate(part.field);
  return text;
}

export async function resolveComparison<Field>(
  condition: ComparisonInstruction<Field>, evaluate: (field: Field) => string | Promise<string>,
): Promise<boolean> {
  return compareValues(condition, await resolveExpression(condition.left, evaluate), await resolveExpression(condition.right, evaluate));
}
