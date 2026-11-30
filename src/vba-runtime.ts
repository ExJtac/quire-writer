type Value = string | number | boolean | null;
type Scalar = 'variant' | 'string' | 'integer' | 'long' | 'double' | 'boolean';
type Token = { kind: 'word' | 'string' | 'number' | 'symbol'; text: string; line: number };
type Expression =
  | { kind: 'literal'; value: Value }
  | { kind: 'variable'; name: string }
  | { kind: 'unary'; operator: string; operand: Expression }
  | { kind: 'binary'; operator: string; left: Expression; right: Expression }
  | { kind: 'function'; name: string; argument: Expression };

type LoopKind = 'do' | 'for';
type ExitTarget = LoopKind | 'sub';
type LoopCondition = { when: 'before' | 'after'; until: boolean; line: number; value: Expression };
type Statement = { line: number } & (
  | { kind: 'assign'; name: string; value: Expression }
  | { kind: 'call'; name: string }
  | { kind: 'exit'; target: ExitTarget }
  | { kind: 'output'; target: OutputTarget; value: Expression }
  | { kind: 'if'; branches: { line: number; condition: Expression; body: Statement[] }[]; otherwise: Statement[] }
  | { kind: 'for'; name: string; first: Expression; last: Expression; step: Expression; body: Statement[] }
  | { kind: 'loop'; loopKind: 'do' | 'while'; condition?: LoopCondition; body: Statement[] }
);

type Procedure = { name: string; isPrivate: boolean; variables: Map<string, Scalar>; body: Statement[] };
type OutputTarget = 'selection' | 'end' | 'output';
export type VbaEdit = { target: 'selection' | 'end'; text: string };
export type VbaPreview = { edits: VbaEdit[]; output: string[] };

const sourceLimit = 128 * 1024;
const textLimit = 64 * 1024;
const maxNesting = 32;
const maxSteps = 20_000;
const maxEdits = 1000;
const maxLayoutBreaks = 200;
const identifier = /^[a-z][a-z0-9_]*$/i;
const scalars = new Set<string>(['variant', 'string', 'integer', 'long', 'double', 'boolean']);
const functions = new Set(['cstr', 'len', 'trim', 'lcase', 'ucase']);
const constants = new Map<string, Value>([
  ['true', true], ['false', false], ['empty', null], ['vbcr', '\r'], ['vblf', '\n'], ['vbcrlf', '\r\n'],
  ['vbnewline', '\r\n'], ['vbtab', '\t'], ['vbnullstring', ''],
]);
const priorities = new Map<string, number>([
  ['or', 1], ['and', 2], ['=', 4], ['<>', 4], ['<', 4], ['>', 4], ['<=', 4], ['>=', 4],
  ['&', 5], ['+', 6], ['-', 6], ['*', 7], ['/', 7],
]);

function problem(line: number, message: string): never {
  throw new Error(`Line ${line}: ${message}`);
}

function statementsOf(source: string): Token[][] {
  if (source.length > sourceLimit) throw new Error('Compile a standard module of 128 KB or less.');
  const statements: Token[][] = [];
  let statement: Token[] = [];
  let continued = false;
  const lines = source.replace(/\0+$/, '').split(/\r\n|\n|\r/);
  const pattern = /\s+|'[^\r\n]*|"(?:[^"]|"")*"|\d+(?:\.\d+)?(?:e[+-]?\d+)?|[a-z_][a-z\d_]*|:=|<>|<=|>=|[.:(),+*/&=<>-]/iy;
  for (const [index, line] of lines.entries()) {
    const lineNumber = index + 1;
    if (!continued && /^\s*attribute\s+[a-z][\w.]*\s*=\s*(?:"(?:[^"]|"")*"|true|false|\d+)\s*$/i.test(line)) continue;
    continued = false;
    pattern.lastIndex = 0;
    while (pattern.lastIndex < line.length) {
      const offset = pattern.lastIndex;
      const text = pattern.exec(line)?.[0];
      if (!text) problem(lineNumber, `Unexpected ${JSON.stringify(line[offset])}.`);
      if (/^\s/.test(text)) continue;
      if (text.startsWith("'") || (!statement.length && /^rem$/i.test(text))) break;
      if (text === '_' && statement.length && offset > 0 && /\s/.test(line[offset - 1]) && !line.slice(pattern.lastIndex).trim()) {
        continued = true;
        break;
      }
      if (text === ':') {
        if (statement.length) statements.push(statement);
        statement = [];
        continue;
      }
      const kind = text.startsWith('"') ? 'string' : /^\d/.test(text) ? 'number' : /^[a-z_]/i.test(text) ? 'word' : 'symbol';
      statement.push({ kind, text, line: lineNumber });
    }
    if (!continued && statement.length) {
      statements.push(statement);
      statement = [];
    }
  }
  if (continued) problem(lines.length, 'Expected a continued statement.');
  return statements;
}

class Tokens {
  index = 0;
  constructor(readonly items: Token[], readonly line = items[0]?.line ?? 1) {}
  get empty() { return this.index >= this.items.length; }
  get word() { const token = this.items[this.index]; return token?.kind === 'string' ? '' : token?.text.toLowerCase() ?? ''; }
  take(word: string) { if (this.word !== word) return false; this.index++; return true; }
  require(word: string) { if (!this.take(word)) problem(this.line, `Expected ${word}.`); }
  end() { if (!this.empty) problem(this.line, `Unexpected ${JSON.stringify(this.items[this.index].text)}.`); }
  name(): string {
    const value = this.items[this.index++];
    if (value?.kind !== 'word' || !identifier.test(value.text)) problem(this.line, 'Expected a VBA name.');
    return value.text;
  }
}

function literal(value: Value): Expression { return { kind: 'literal', value }; }

function expression(input: Tokens, reference: (name: string) => void, minimum = 1, depth = 0): Expression {
  if (depth > maxNesting) problem(input.line, 'The expression is nested too deeply.');
  let left: Expression;
  const token = input.items[input.index++];
  if (!token) problem(input.line, 'Expected an expression.');
  const word = token.text.toLowerCase();
  if (token.kind === 'string') left = literal(token.text.slice(1, -1).replaceAll('""', '"'));
  else if (token.kind === 'number') {
    const number = Number(token.text);
    if (!Number.isFinite(number)) problem(input.line, 'The number is out of range.');
    left = literal(number);
  } else if (word === '(') {
    left = expression(input, reference, 1, depth + 1);
    input.require(')');
  } else if (word === 'not' || word === '+' || word === '-') {
    left = { kind: 'unary', operator: word, operand: expression(input, reference, word === 'not' ? 3 : 8, depth + 1) };
  } else if (constants.has(word)) left = literal(constants.get(word)!);
  else if (token.kind === 'word' && identifier.test(word)) {
    if (input.take('(')) {
      if (!functions.has(word)) problem(input.line, `Function ${token.text} is outside the supported VBA subset.`);
      left = { kind: 'function', name: word, argument: expression(input, reference, 1, depth + 1) };
      input.require(')');
    } else {
      reference(word);
      left = { kind: 'variable', name: word };
    }
  } else problem(input.line, 'Expected an expression.');

  for (let priority = priorities.get(input.word) ?? 0; priority >= minimum; priority = priorities.get(input.word) ?? 0) {
    const operator = input.items[input.index++].text.toLowerCase();
    left = { kind: 'binary', operator, left, right: expression(input, reference, priority + 1, depth + 1) };
    // Evaluation recurses through this left-associated tree as well.
    if (++depth > maxNesting) problem(input.line, 'The expression is nested too deeply.');
  }
  return left;
}

const wordMethods = new Map<string, { target: OutputTarget; paragraph?: boolean }>([
  ['selection.typetext', { target: 'selection' }], ['selection.typeparagraph', { target: 'selection', paragraph: true }],
  ['activedocument.content.insertafter', { target: 'end' }], ['activedocument.content.insertparagraphafter', { target: 'end', paragraph: true }],
  ['debug.print', { target: 'output' }],
]);

export function compileVba(source: string) {
  const lines = statementsOf(source);
  const procedures = new Map<string, Procedure>();
  const calls: { line: number; name: string }[] = [];
  let explicit = false;
  let binaryComparison = false;
  let cursor = 0;
  const peek = () => new Tokens(lines[cursor] ?? [], lines[cursor]?.[0]?.line ?? lines.at(-1)?.[0]?.line ?? 1);
  const next = () => { const value = peek(); cursor++; return value; };

  while (cursor < lines.length) {
    const head = next();
    if (head.take('option')) {
      if (procedures.size) problem(head.line, 'Option directives belong before the procedures.');
      if (head.take('explicit')) {
        if (explicit) problem(head.line, 'Option Explicit can appear only once.');
        explicit = true;
      } else {
        head.require('compare'); head.require('binary');
        if (binaryComparison) problem(head.line, 'Option Compare can appear only once.');
        binaryComparison = true;
      }
      head.end();
      continue;
    }
    const isPrivate = head.take('private');
    if (!isPrivate) head.take('public');
    head.require('sub');
    const name = head.name();
    const id = name.toLowerCase();
    if (procedures.has(id)) problem(head.line, `Duplicate procedure ${name}.`);
    if (head.take('(')) head.require(')');
    head.end();
    const variables = new Map<string, Scalar>();
    const references = new Map<string, number>();

    function referenceAt(line: number): (variable: string) => void {
      return (variable) => { if (!references.has(variable)) references.set(variable, line); };
    }

    function loopCondition(input: Tokens, when: LoopCondition['when']): LoopCondition | undefined {
      const clause = input.word;
      if (clause !== 'while' && clause !== 'until') return;
      input.require(clause);
      return { when, until: clause === 'until', line: input.line, value: expression(input, referenceAt(input.line)) };
    }

    function block(until: string[], depth: number, loops: LoopKind[] = []): Statement[] {
      if (depth > maxNesting) problem(peek().line, 'The procedure is nested too deeply.');
      const body: Statement[] = [];
      while (cursor < lines.length && !until.includes(peek().word)) {
        const input = next();
        const { line } = input;
        const reference = referenceAt(line);
        const read = () => expression(input, reference);
        if (input.take('dim')) {
          do {
            const variable = input.name().toLowerCase();
            const type = input.take('as') ? input.name().toLowerCase() : 'variant';
            if (!scalars.has(type)) problem(line, `Type ${type} is outside the supported VBA subset.`);
            if (variables.has(variable) || constants.has(variable)) problem(line, `Duplicate or reserved variable ${variable}.`);
            variables.set(variable, type as Scalar);
          } while (input.take(','));
        } else if (input.take('if')) {
          const condition = read();
          input.require('then');
          input.end();
          const ends = ['elseif', 'else', 'end'];
          const branches = [{ line, condition, body: block(ends, depth + 1, loops) }];
          while (peek().word === 'elseif') {
            const branch = next();
            branch.require('elseif');
            const test = expression(branch, referenceAt(branch.line));
            branch.require('then'); branch.end();
            branches.push({ line: branch.line, condition: test, body: block(ends, depth + 1, loops) });
          }
          let otherwise: Statement[] = [];
          if (peek().word === 'else') {
            const fallback = next();
            fallback.require('else'); fallback.end();
            otherwise = block(['end'], depth + 1, loops);
          }
          const end = next();
          end.require('end'); end.require('if'); end.end();
          body.push({ kind: 'if', line, branches, otherwise });
        } else if (input.take('for')) {
          const variable = input.name().toLowerCase();
          reference(variable);
          input.require('=');
          const first = read();
          input.require('to');
          const last = read();
          const step = input.take('step') ? read() : literal(1);
          input.end();
          const children = block(['next'], depth + 1, [...loops, 'for']);
          const end = next();
          end.require('next');
          if (!end.empty && end.name().toLowerCase() !== variable) problem(end.line, 'Next must name the matching For variable.');
          end.end();
          body.push({ kind: 'for', line, name: variable, first, last, step, body: children });
        } else if (input.take('do')) {
          const first = loopCondition(input, 'before');
          input.end();
          const children = block(['loop'], depth + 1, [...loops, 'do']);
          const end = next();
          end.require('loop');
          const last = loopCondition(end, 'after');
          if (first && last) problem(end.line, 'A Do loop can have only one condition.');
          end.end();
          body.push({ kind: 'loop', loopKind: 'do', line, condition: first ?? last, body: children });
        } else if (input.take('while')) {
          const condition: LoopCondition = { when: 'before', until: false, line, value: read() };
          input.end();
          const children = block(['wend'], depth + 1, loops);
          const end = next();
          end.require('wend'); end.end();
          body.push({ kind: 'loop', loopKind: 'while', line, condition, body: children });
        } else if (input.take('exit')) {
          const target = input.name().toLowerCase();
          if (target !== 'sub' && target !== 'for' && target !== 'do') problem(line, 'Expected Exit Sub, Exit For, or Exit Do.');
          if (target !== 'sub' && !loops.includes(target)) problem(line, 'Exit ' + target + ' requires a matching loop.');
          body.push({ kind: 'exit', line, target });
        } else {
          const call = input.take('call');
          const assign = !call && input.take('let');
          let target = input.name().toLowerCase();
          if (!call && input.take('=')) {
            reference(target);
            body.push({ kind: 'assign', line, name: target, value: read() });
          } else {
            if (assign) problem(line, 'Expected = after the variable name.');
            while (input.take('.')) target += '.' + input.name().toLowerCase();
            const method = wordMethods.get(target);
            const enclosed = call && input.take('(');
            if (method) {
              if (method.target !== 'output' && !method.paragraph && input.word === 'text' && input.items[input.index + 1]?.text === ':=') input.index += 2;
              const value = method.paragraph ? literal('\n') : read();
              if (enclosed) input.require(')');
              body.push({ kind: 'output', line, target: method.target, value });
            } else {
              if (target.includes('.')) problem(line, `Method ${target} is outside the supported VBA subset.`);
              if (enclosed || input.take('(')) input.require(')');
              calls.push({ line, name: target });
              body.push({ kind: 'call', line, name: target });
            }
          }
        }
        input.end();
      }
      return body;
    }

    const body = block(['end'], 0);
    const end = next();
    end.require('end'); end.require('sub'); end.end();
    for (const [variable, line] of references) {
      if (constants.has(variable)) problem(line, `${variable} is a constant.`);
      if (variables.has(variable)) continue;
      if (explicit) problem(line, `Variable ${variable} is undeclared.`);
      variables.set(variable, 'variant');
    }
    procedures.set(id, { name, isPrivate, variables, body });
  }

  for (const { line, name } of calls) {
    if (!procedures.has(name)) problem(line, `Procedure ${name} is outside the supported VBA subset or is missing from this module.`);
  }
  return { procedures, entries: [...procedures.values()].filter(({ isPrivate }) => !isPrivate).map(({ name }) => name) };
}

export type CompiledVba = ReturnType<typeof compileVba>;

function limitedText(text: string, line: number): string {
  if (text.length > textLimit) problem(line, 'The text exceeds the 64 KB macro limit.');
  return text;
}

function numericResult(number: number, line: number): number {
  if (!Number.isFinite(number)) problem(line, 'Numeric overflow.');
  return number;
}

function numberValue(value: Value, line: number): number {
  if (value === null || value === false) return 0;
  if (value === true) return -1;
  if (typeof value === 'number') return value;
  if (/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?$/i.test(value.trim())) return numericResult(Number(value), line);
  return problem(line, 'Expected a number.');
}

function textValue(value: Value): string { return value === null ? '' : value === true ? 'True' : value === false ? 'False' : String(value); }

function truth(value: Value, line: number): boolean {
  if (typeof value === 'boolean') return value;
  if (typeof value === 'string') {
    if (/^true$/i.test(value.trim())) return true;
    if (/^false$/i.test(value.trim())) return false;
  }
  return numberValue(value, line) !== 0;
}

function checkedValue(type: Scalar, value: Value, line: number): Value {
  if (type === 'variant') return value;
  if (type === 'string') return textValue(value);
  if (type === 'boolean') return truth(value, line);
  const number = numberValue(value, line);
  if (type === 'double') return number;
  const min = type === 'integer' ? -32768 : -2147483648;
  const floor = Math.floor(number);
  const rounded = number - floor === 0.5 && floor % 2 === 0 ? floor : Math.round(number);
  if (rounded < min || rounded >= -min) problem(line, `The value exceeds the VBA ${type} range.`);
  return rounded;
}

function binary(operator: string, a: Value, b: Value, line: number): Value {
  if (operator === '&' || (operator === '+' && typeof a === 'string' && typeof b === 'string')) {
    return limitedText(textValue(a) + textValue(b), line);
  }
  if (operator === 'and' || operator === 'or') {
    const x = truth(a, line), y = truth(b, line);
    if ((a !== null && typeof a !== 'boolean') || (b !== null && typeof b !== 'boolean')) {
      problem(line, `${operator} on non-Boolean operands is outside the supported VBA subset.`);
    }
    return operator === 'and' ? x && y : x || y;
  }
  if (priorities.get(operator) === 4) {
    const strings = (a === null || typeof a === 'string') && (b === null || typeof b === 'string');
    const x = strings ? textValue(a) : numberValue(a, line);
    const y = strings ? textValue(b) : numberValue(b, line);
    if (operator === '=') return x === y;
    if (operator === '<>') return x !== y;
    if (operator === '<') return x < y;
    if (operator === '>') return x > y;
    if (operator === '<=') return x <= y;
    return x >= y;
  }
  const x = numberValue(a, line), y = numberValue(b, line);
  if (operator === '+') return numericResult(x + y, line);
  if (operator === '-') return numericResult(x - y, line);
  if (operator === '*') return numericResult(x * y, line);
  if (!y) problem(line, 'Division by zero.');
  return numericResult(x / y, line);
}

export function previewVba(module: CompiledVba, entry: string): VbaPreview {
  const initial = module.procedures.get(entry.toLowerCase());
  if (!initial || initial.isPrivate) throw new Error('Choose a public Sub to run.');
  const edits: VbaEdit[] = [];
  const output: string[] = [];
  let steps = 0;
  let length = 0;
  let layoutBreaks = 0;
  const tick = (line: number) => { if (++steps > maxSteps) problem(line, 'The macro exceeded its execution limit.'); };

  function run(procedure: Procedure, depth: number, invocationLine: number) {
    if (depth > maxNesting) problem(invocationLine, 'The macro exceeded its procedure call depth limit.');
    const values = new Map([...procedure.variables].map(([name, type]) => [name, checkedValue(type, null, invocationLine)]));
    const set = (name: string, value: Value, line: number) => values.set(name, checkedValue(procedure.variables.get(name)!, value, line));

    function evaluate(expression: Expression, line: number): Value {
      tick(line);
      switch (expression.kind) {
        case 'literal': return expression.value;
        case 'variable': return values.get(expression.name) ?? null;
        case 'unary': {
          const value = evaluate(expression.operand, line);
          if (expression.operator === 'not') {
            if (value !== null && typeof value !== 'boolean') problem(line, 'Not on a non-Boolean operand is outside the supported VBA subset.');
            return !truth(value, line);
          }
          return (expression.operator === '-' ? -1 : 1) * numberValue(value, line);
        }
        case 'binary': return binary(expression.operator, evaluate(expression.left, line), evaluate(expression.right, line), line);
        case 'function': {
          const value = textValue(evaluate(expression.argument, line));
          if (expression.name === 'len') return value.length;
          if (expression.name === 'trim') return value.replace(/^ +| +$/g, '');
          if (expression.name === 'lcase') return limitedText(value.toLowerCase(), line);
          if (expression.name === 'ucase') return limitedText(value.toUpperCase(), line);
          return value;
        }
      }
    }

    function continueLoop(condition: LoopCondition): boolean {
      return truth(evaluate(condition.value, condition.line), condition.line) !== condition.until;
    }

    function block(body: Statement[]): ExitTarget | undefined {
      for (const statement of body) {
        const { line } = statement;
        tick(line);
        switch (statement.kind) {
          case 'assign': set(statement.name, evaluate(statement.value, line), line); break;
          case 'call': run(module.procedures.get(statement.name)!, depth + 1, line); break;
          case 'exit': return statement.target;
          case 'if': {
            const branch = statement.branches.find(({ line: testLine, condition }) => truth(evaluate(condition, testLine), testLine));
            const exit = block(branch?.body ?? statement.otherwise);
            if (exit) return exit;
            break;
          }
          case 'for': {
            const first = numberValue(evaluate(statement.first, line), line);
            const last = numberValue(evaluate(statement.last, line), line);
            const stride = numberValue(evaluate(statement.step, line), line);
            if (!stride) problem(line, 'For Step must be nonzero.');
            set(statement.name, first, line);
            const counter = () => numberValue(values.get(statement.name)!, line);
            while (stride > 0 ? counter() <= last : counter() >= last) {
              tick(line);
              const exit = block(statement.body);
              if (exit === 'for') break;
              if (exit) return exit;
              set(statement.name, numericResult(counter() + stride, line), line);
            }
            break;
          }
          case 'loop': {
            const { condition } = statement;
            while (condition?.when !== 'before' || continueLoop(condition)) {
              tick(line);
              const exit = block(statement.body);
              if (exit === 'do' && statement.loopKind === 'do') break;
              if (exit) return exit;
              if (condition?.when === 'after' && !continueLoop(condition)) break;
            }
            break;
          }
          case 'output': {
            const value = textValue(evaluate(statement.value, line));
            length += value.length;
            if (length > textLimit || edits.length + output.length >= maxEdits) problem(line, 'The macro produced too much output.');
            if (statement.target === 'output') output.push(value);
            else if (value) {
              if (/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]/.test(value)) problem(line, 'The output contains characters that cannot be saved in a Word file.');
              layoutBreaks += value.match(/\r\n|[\r\n\t]/g)?.length ?? 0;
              if (layoutBreaks > maxLayoutBreaks) problem(line, 'The macro produced more than 200 paragraph breaks and tabs.');
              const previous = edits.at(-1);
              if (previous?.target === statement.target) previous.text += value;
              else edits.push({ target: statement.target, text: value });
            }
            break;
          }
        }
      }
      return undefined;
    }

    block(procedure.body);
  }

  run(initial, 0, 1);
  return { edits, output };
}
