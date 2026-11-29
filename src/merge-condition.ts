export const mergeComparisons = {
  '=': 'Equals', '<>': 'Does not equal', '>': 'Is greater than', '>=': 'Is at least',
  '<': 'Is less than', '<=': 'Is at most', blank: 'Is blank', filled: 'Is not blank',
} as const;

export type MergeComparison = keyof typeof mergeComparisons;
export type MergeCondition = { comparison: MergeComparison; compareTo: string; yes: string; no: string };
type Operator = Exclude<MergeComparison, 'blank' | 'filled'>;

// A Word field may contain other fields in its instruction, independently of
// the runs that hold its cached result.
export type RawInstruction = (string | RawInstruction)[];
type Expression<Field> = { parts: (string | { field: Field })[]; quoted: boolean };
export type ConditionalInstruction<Field> = {
  left: Expression<Field>; operator: Operator; right: Expression<Field>;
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

export function conditionalSource(condition: MergeCondition): { prefix: string; suffix: string } {
  const blank = condition.comparison === 'blank' || condition.comparison === 'filled';
  const operator = condition.comparison === 'blank' ? '=' : condition.comparison === 'filled' ? '<>' : condition.comparison;
  const value = blank ? '' : condition.compareTo;
  const numeric = operator !== '=' && operator !== '<>' && decimal(value);
  return {
    prefix: ' IF ',
    suffix: ' ' + operator + ' ' + (numeric ? value.trim() : quoteFieldText(value)) +
      ' ' + quoteFieldText(condition.yes) + ' ' + quoteFieldText(condition.no) + ' ',
  };
}

export function parseConditional<Field>(
  source: RawInstruction, nested: (instruction: RawInstruction) => Field | undefined,
): ConditionalInstruction<Field> {
  const invalid = () => new Error('The template contains an unsupported mail merge IF field. Use a comparison and two text results.');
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
  if (tokens.length >= 7 && tokens.at(-2)?.parts[0] === '\\*' &&
      String(tokens.at(-1)?.parts[0]).toUpperCase() === 'MERGEFORMAT') tokens.splice(-2);
  const [keyword, left, comparison, right, yes, no, extra] = tokens;
  const operator = comparison?.parts[0];
  if (String(keyword?.parts[0]).toUpperCase() !== 'IF' || !left || !right || !yes || extra ||
      !comparison || comparison.quoted || comparison.parts.length !== 1 || typeof operator !== 'string' ||
      !['=', '<>', '>', '>=', '<', '<='].includes(operator)) throw invalid();
  return { left, operator: operator as Operator, right, yes, no };
}

export function conditionalFields<Field>(condition: ConditionalInstruction<Field>): Field[] {
  return [condition.left, condition.right, condition.yes, condition.no].flatMap((expression) =>
    expression?.parts.flatMap((part) => typeof part === 'string' ? [] : [part.field]) ?? []);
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

export function evaluateConditional<Field>(
  condition: ConditionalInstruction<Field>, evaluate: (field: Field) => string,
): string {
  const evaluateExpression = (expression?: Expression<Field>) => expression?.parts
    .map((part) => typeof part === 'string' ? part : evaluate(part.field)).join('') ?? '';
  const left = evaluateExpression(condition.left).toLowerCase();
  const right = evaluateExpression(condition.right).toLowerCase();
  const { operator } = condition;
  const comparison = !condition.right.quoted ? compareNumbers(decimal(left), decimal(right)) : undefined;
  const order = comparison ?? compareText(left, right);
  let match: boolean;
  switch (operator) {
    case '=': match = /[*?]/.test(right) ? wildcardMatches(left, right) : order === 0; break;
    case '<>': match = /[*?]/.test(right) ? !wildcardMatches(left, right) : order !== 0; break;
    case '>': match = order > 0; break;
    case '>=': match = order >= 0; break;
    case '<': match = order < 0; break;
    case '<=': match = order <= 0; break;
  }
  return evaluateExpression(match ? condition.yes : condition.no);
}
