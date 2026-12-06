/**
 * Formula compiler for the simulation engine. Each Excel formula is parsed
 * once and turned into a JavaScript closure over a flat array of cell values,
 * so a simulation re-runs thousands of iterations without re-parsing.
 *
 * Functions are built in where speed matters (SUM, IF, NPV, ...). Others fall
 * back to formula.js (MIT). Anything still unknown is reported, and the engine's
 * base case is always checked against Excel before a run.
 */
import * as formulajs from "@formulajs/formulajs";
import { chanceCheck, DISTRIBUTIONS, isDistId, supportsChance, type DistId, type Param } from "../shared/distributions";
import { quantile, quantileWithChance } from "../shared/distMath";

export type Fn = (v: unknown[]) => unknown;

/** Cell registry shared by all formulas of one model. */
export interface CellIndex {
  slot(key: string): number;
}

export interface SampleSite {
  /** Index into the per-iteration uniform draws. */
  k: number;
  cell: string;
  dist: DistId;
  name: string;
  /** Parameters seen in the most recent evaluation. */
  params: Param[];
  /** Evaluates the name argument when it isn't a quoted string. */
  nameFn?: Fn;
  /** A risk event: SIM.EVENT, or a distribution with a chance argument. */
  event: boolean;
  /** Set once the input is actually evaluated (blank template rows never are). */
  used: boolean;
  /** Sampled value in the current iteration (NaN when not evaluated this iteration). */
  value: number;
}

/** A correlation matrix registered with =SIM.CORRELATION(range). */
export interface CorrelationSite {
  cell: string;
  slots: number[];
  rows: number;
  cols: number;
}

/** Shared evaluation state: static (base case) or sampling, and the current draws. */
export interface SimContext {
  sampling: boolean;
  u: Float64Array;
  sites: SampleSite[];
  correlations: CorrelationSite[];
  /** Index of the simulation being run (selects each SIM.SCENARIO value). */
  scenario: number;
  /** SIM.SCENARIO cells: the values they cycle through, read after the base case. */
  scenarios: { cell: string; name: string; nameFn?: Fn; values: (v: unknown[]) => number[] }[];
}

/** What =SIM.CORRELATION shows in its cell; the Excel function returns exactly the same text. */
export const correlationLabel = (rows: number, cols: number) =>
  rows === cols && rows >= 3 ? `Correlation matrix (${rows - 1} inputs)` : NaN;

export interface CompileResult {
  fn: Fn;
  deps: Set<number>;
  /** Set when the formula is wrapped in SIM.OUTPUT. */
  output?: OutputSpec;
}

export interface OutputSpec {
  name: string;
  nameFn?: Fn;
  /** Output range (third argument), e.g. "Cash flow". */
  group?: string;
  groupFn?: Fn;
}

// ---------------------------------------------------------------------------
// Tokenizer and parser
// ---------------------------------------------------------------------------
type Tok = { t: "num" | "str" | "ref" | "fn" | "bool" | "op" | "err"; v: string };

const REF = /^(?:('(?:[^']|'')+'|[A-Za-z_][\w.]*)!)?\$?[A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?/;

function tokenize(src: string): Tok[] {
  const out: Tok[] = [];
  let s = src.trim().replace(/^=/, "");
  while (s.length) {
    let m: RegExpMatchArray | null;
    if ((m = s.match(/^\s+/))) {
      s = s.slice(m[0].length);
      continue;
    }
    if ((m = s.match(/^"(?:[^"]|"")*"/))) out.push({ t: "str", v: m[0].slice(1, -1).replace(/""/g, '"') });
    else if ((m = s.match(/^(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?/))) out.push({ t: "num", v: m[0] });
    else if ((m = s.match(/^(?:_xlfn\.)?[A-Za-z_][\w.]*(?=\()/))) out.push({ t: "fn", v: m[0].replace(/^_xlfn\./, "").toUpperCase() });
    else if ((m = s.match(/^(TRUE|FALSE)(?![\w(])/i))) out.push({ t: "bool", v: m[0].toUpperCase() });
    else if ((m = s.match(REF))) out.push({ t: "ref", v: m[0] });
    else if ((m = s.match(/^#(DIV\/0!|N\/A|NAME\?|NULL!|NUM!|REF!|VALUE!)/))) out.push({ t: "err", v: m[0] });
    else if ((m = s.match(/^(<>|<=|>=|[-+*/^&=<>(),%])/))) out.push({ t: "op", v: m[0] });
    else throw new Error(`Can't read the formula at "${s.slice(0, 15)}"`);
    s = s.slice(m[0].length);
  }
  return out;
}

type Node =
  | { k: "num"; v: number }
  | { k: "str"; v: string }
  | { k: "bool"; v: boolean }
  | { k: "err" }
  | { k: "ref"; slot: number }
  | { k: "range"; slots: number[]; rows: number; cols: number }
  | { k: "fn"; name: string; args: Node[] }
  | { k: "bin"; op: string; l: Node; r: Node }
  | { k: "neg"; e: Node }
  | { k: "pct"; e: Node };

const BIN: Record<string, number> = { "=": 1, "<>": 1, "<": 1, ">": 1, "<=": 1, ">=": 1, "&": 2, "+": 3, "-": 3, "*": 4, "/": 4, "^": 5 };

export const colNum = (letters: string) => [...letters.toUpperCase()].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);
export const colName = (n: number) => {
  let s = "";
  for (; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
  return s;
};
export const cellKey = (sheet: string, col: number, row: number) => `${sheet.toUpperCase()}!${colName(col)}${row}`;

function parse(cells: CellIndex, sheet: string, toks: Tok[]): Node {
  let i = 0;
  const peek = () => toks.at(i);
  const take = () => toks[i++];
  const expect = (v: string) => {
    const t = take();
    if (!t || t.v !== v) throw new Error(`Expected "${v}"`);
  };
  const refNode = (text: string): Node => {
    const bang = text.lastIndexOf("!");
    const sh = bang >= 0 ? text.slice(0, bang).replace(/^'(.*)'$/, "$1").replace(/''/g, "'") : sheet;
    const [a, b] = (bang >= 0 ? text.slice(bang + 1) : text).replace(/\$/g, "").split(":");
    const pa = a.match(/^([A-Za-z]+)(\d+)$/)!;
    if (!b) return { k: "ref", slot: cells.slot(cellKey(sh, colNum(pa[1]), Number(pa[2]))) };
    const pb = b.match(/^([A-Za-z]+)(\d+)$/)!;
    const [c1, c2] = [colNum(pa[1]), colNum(pb[1])].sort((x, y) => x - y);
    const [r1, r2] = [Number(pa[2]), Number(pb[2])].sort((x, y) => x - y);
    if ((r2 - r1 + 1) * (c2 - c1 + 1) > 1_000_000) throw new Error("Range too large");
    const slots: number[] = [];
    for (let r = r1; r <= r2; r++) for (let c = c1; c <= c2; c++) slots.push(cells.slot(cellKey(sh, c, r)));
    return { k: "range", slots, rows: r2 - r1 + 1, cols: c2 - c1 + 1 };
  };
  const prefix = (): Node => {
    const t = take();
    if (!t) throw new Error("The formula ends unexpectedly");
    if (t.t === "num") return { k: "num", v: Number(t.v) };
    if (t.t === "str") return { k: "str", v: t.v };
    if (t.t === "bool") return { k: "bool", v: t.v === "TRUE" };
    if (t.t === "err") return { k: "err" };
    if (t.t === "ref") return refNode(t.v);
    if (t.t === "fn") {
      expect("(");
      const args: Node[] = [];
      if (peek()?.v !== ")") {
        for (;;) {
          // An empty argument, e.g. IF(A1,,2), counts as 0 / blank.
          args.push(peek()?.v === "," || peek()?.v === ")" ? { k: "num", v: 0 } : expr(0));
          if (peek()?.v !== ",") break;
          take();
        }
      }
      expect(")");
      return { k: "fn", name: t.v, args };
    }
    if (t.v === "(") {
      const e = expr(0);
      expect(")");
      return e;
    }
    if (t.v === "-") return { k: "neg", e: expr(6) };
    if (t.v === "+") return expr(6);
    throw new Error(`Unexpected "${t.v}"`);
  };
  const expr = (min: number): Node => {
    let l = prefix();
    for (;;) {
      const t = peek();
      if (t?.v === "%") {
        take();
        l = { k: "pct", e: l };
        continue;
      }
      const p = t && t.t === "op" ? BIN[t.v] : undefined;
      if (p === undefined || p <= min) break;
      take();
      l = { k: "bin", op: t!.v, l, r: expr(p) };
    }
    return l;
  };
  const n = expr(0);
  if (i !== toks.length) throw new Error(`Unexpected "${toks[i].v}"`);
  return n;
}

// ---------------------------------------------------------------------------
// Compiler
// ---------------------------------------------------------------------------
/** Excel-style coercion to a number (errors stay NaN). */
export const num = (x: unknown): number =>
  typeof x === "number" ? x : typeof x === "boolean" ? +x : x == null || x === "" ? 0 : typeof x === "string" && x.trim() !== "" && !Number.isNaN(Number(x)) ? Number(x) : NaN;

const isErr = (x: unknown) => (typeof x === "number" && !Number.isFinite(x)) || x instanceof Error;
const truthy = (x: unknown) => (typeof x === "string" ? x.toUpperCase() === "TRUE" : num(x) !== 0);

function criteria(c: unknown): (x: unknown) => boolean {
  if (typeof c === "number") return (x) => x === c;
  const m = String(c).match(/^(<=|>=|<>|<|>|=)?(.*)$/)!;
  const op = m[1] ?? "=";
  const n = Number(m[2]);
  if (m[2] === "" || Number.isNaN(n)) {
    const text = m[2].toLowerCase();
    return (x) => (op === "<>" ? String(x ?? "").toLowerCase() !== text : String(x ?? "").toLowerCase() === text);
  }
  return (x) => {
    if (typeof x !== "number") return false;
    return op === "<" ? x < n : op === "<=" ? x <= n : op === ">" ? x > n : op === ">=" ? x >= n : op === "<>" ? x !== n : x === n;
  };
}

class Compiler {
  readonly deps = new Set<number>();
  output?: OutputSpec;

  constructor(
    private ctx: SimContext,
    private cell: string,
    private displayCell: string,
  ) {}

  compile(n: Node, top = false): Fn {
    switch (n.k) {
      case "num":
      case "str":
      case "bool": {
        const c = n.v;
        return () => c;
      }
      case "err":
        return () => NaN;
      case "ref": {
        const s = n.slot;
        this.deps.add(s);
        return (v) => v[s] ?? 0;
      }
      case "range": {
        // A bare range outside a function: Excel uses implicit intersection; we take the first cell.
        const s = n.slots[0];
        n.slots.forEach((x) => this.deps.add(x));
        return (v) => v[s] ?? 0;
      }
      case "neg": {
        const e = this.compile(n.e);
        return (v) => -num(e(v));
      }
      case "pct": {
        const e = this.compile(n.e);
        return (v) => num(e(v)) / 100;
      }
      case "bin":
        return this.binary(n.op, this.compile(n.l), this.compile(n.r));
      case "fn":
        return this.call(n.name, n.args, top);
    }
  }

  private binary(op: string, l: Fn, r: Fn): Fn {
    const cmp = (a: unknown, b: unknown) =>
      typeof a === "string" || typeof b === "string" ? String(a ?? "").toLowerCase().localeCompare(String(b ?? "").toLowerCase()) : num(a) - num(b);
    switch (op) {
      case "+": return (v) => num(l(v)) + num(r(v));
      case "-": return (v) => num(l(v)) - num(r(v));
      case "*": return (v) => num(l(v)) * num(r(v));
      case "/": return (v) => num(l(v)) / num(r(v));
      case "^": return (v) => Math.pow(num(l(v)), num(r(v)));
      case "&": return (v) => `${l(v) ?? ""}${r(v) ?? ""}`;
      case "=": return (v) => cmp(l(v), r(v)) === 0;
      case "<>": return (v) => cmp(l(v), r(v)) !== 0;
      case "<": return (v) => cmp(l(v), r(v)) < 0;
      case ">": return (v) => cmp(l(v), r(v)) > 0;
      case "<=": return (v) => cmp(l(v), r(v)) <= 0;
      case ">=": return (v) => cmp(l(v), r(v)) >= 0;
    }
    throw new Error(`Operator ${op} isn't supported`);
  }

  /** Iterates the numbers in arguments; ranges skip text and blanks, like Excel. */
  private numbers(args: Node[]): (v: unknown[], each: (x: number) => void) => void {
    const parts = args.map((a) => {
      if (a.k === "range") {
        a.slots.forEach((s) => this.deps.add(s));
        const slots = Int32Array.from(a.slots);
        return (v: unknown[], each: (x: number) => void) => {
          for (let i = 0; i < slots.length; i++) {
            const x = v[slots[i]];
            if (typeof x === "number") each(x);
          }
        };
      }
      const f = this.compile(a);
      return (v: unknown[], each: (x: number) => void) => each(num(f(v)));
    });
    return (v, each) => {
      for (const p of parts) p(v, each);
    };
  }

  /** Argument as formula.js expects it: ranges become 2-D arrays. */
  private generic(a: Node): Fn {
    if (a.k !== "range") return this.compile(a);
    a.slots.forEach((s) => this.deps.add(s));
    const { slots, rows, cols } = a;
    return (v) => {
      const out: unknown[][] = [];
      for (let r = 0; r < rows; r++) {
        const line: unknown[] = [];
        for (let c = 0; c < cols; c++) line.push(v[slots[r * cols + c]] ?? null);
        out.push(line);
      }
      return out;
    };
  }

  private call(name: string, args: Node[], top: boolean): Fn {
    if (name.startsWith("SIM.")) return this.sim(name.slice(4), args, top);
    switch (name) {
      case "SUM": { const it = this.numbers(args); return (v) => { let t = 0; it(v, (x) => (t += x)); return t; }; }
      case "MAX": { const it = this.numbers(args); return (v) => { let t = -Infinity; it(v, (x) => (t = x > t ? x : t)); return t === -Infinity ? 0 : t; }; }
      case "MIN": { const it = this.numbers(args); return (v) => { let t = Infinity; it(v, (x) => (t = x < t ? x : t)); return t === Infinity ? 0 : t; }; }
      case "AVERAGE": { const it = this.numbers(args); return (v) => { let t = 0, c = 0; it(v, (x) => { t += x; c++; }); return c ? t / c : NaN; }; }
      case "COUNT": { const it = this.numbers(args); return (v) => { let c = 0; it(v, () => c++); return c; }; }
      case "PRODUCT": { const it = this.numbers(args); return (v) => { let t = 1; it(v, (x) => (t *= x)); return t; }; }
      case "ABS": { const a = this.compile(args[0]); return (v) => Math.abs(num(a(v))); }
      case "SQRT": { const a = this.compile(args[0]); return (v) => Math.sqrt(num(a(v))); }
      case "EXP": { const a = this.compile(args[0]); return (v) => Math.exp(num(a(v))); }
      case "LN": { const a = this.compile(args[0]); return (v) => Math.log(num(a(v))); }
      case "POWER": { const a = this.compile(args[0]), b = this.compile(args[1]); return (v) => Math.pow(num(a(v)), num(b(v))); }
      case "IF": {
        const c = this.compile(args[0]);
        const a = args[1] ? this.compile(args[1]) : () => true;
        const b = args[2] ? this.compile(args[2]) : () => false;
        return (v) => {
          const x = c(v);
          return isErr(x) ? NaN : truthy(x) ? a(v) : b(v);
        };
      }
      case "IFERROR": {
        const a = this.compile(args[0]), b = this.compile(args[1]);
        return (v) => {
          const x = a(v);
          return isErr(x) ? b(v) : x;
        };
      }
      case "AND": { const parts = args.map((a) => this.generic(a)); return (v) => parts.every((p) => [p(v)].flat(2).every(truthy)); }
      case "OR": { const parts = args.map((a) => this.generic(a)); return (v) => parts.some((p) => [p(v)].flat(2).some(truthy)); }
      case "NOT": { const a = this.compile(args[0]); return (v) => !truthy(a(v)); }
      case "ROUND":
      case "ROUNDUP":
      case "ROUNDDOWN": {
        const a = this.compile(args[0]), d = args[1] ? this.compile(args[1]) : () => 0;
        const mode = name;
        return (v) => {
          const f = 10 ** num(d(v));
          const x = num(a(v));
          const y = Math.abs(x) * f;
          const r = mode === "ROUND" ? Math.round(y + 1e-9) : mode === "ROUNDUP" ? Math.ceil(y - 1e-9) : Math.floor(y + 1e-9);
          return (Math.sign(x) * r) / f;
        };
      }
      case "NPV": {
        const rate = this.compile(args[0]), rest = this.numbers(args.slice(1));
        return (v) => {
          const r = 1 + num(rate(v));
          let t = 0, k = 0;
          rest(v, (x) => (t += x / r ** ++k));
          return t;
        };
      }
      case "COUNTIF":
      case "SUMIF": {
        const range = args[0];
        if (range.k !== "range") break; // let formula.js handle unusual forms
        range.slots.forEach((s) => this.deps.add(s));
        const crit = this.compile(args[1]);
        const sumRange = name === "SUMIF" && args[2]?.k === "range" ? args[2] : range;
        if (sumRange.k === "range") sumRange.slots.forEach((s) => this.deps.add(s));
        const slots = range.slots, sums = (sumRange as { slots: number[] }).slots;
        return (v) => {
          const test = criteria(crit(v));
          let t = 0;
          for (let i = 0; i < slots.length; i++) {
            if (!test(v[slots[i]])) continue;
            if (name === "COUNTIF") t++;
            else {
              const x = v[sums[i]];
              if (typeof x === "number") t += x;
            }
          }
          return t;
        };
      }
    }
    return this.fallback(name, args);
  }

  private fallback(name: string, args: Node[]): Fn {
    // formula.js names nested functions as objects, e.g. NORM.DIST -> formulajs.NORM.DIST.
    let impl: unknown = formulajs;
    for (const part of name.split(".")) impl = (impl as Record<string, unknown> | undefined)?.[part];
    if (typeof impl !== "function") throw new Error(`The function ${name} isn't supported yet`);
    const f = impl as (...a: unknown[]) => unknown;
    const parts = args.map((a) => this.generic(a));
    return (v) => {
      try {
        const r = f(...parts.map((p) => p(v)));
        return r instanceof Error ? NaN : r;
      } catch {
        return NaN;
      }
    };
  }

  /** SIM.<DIST>(params..., [name]) and SIM.OUTPUT(value, [name]). */
  private sim(fn: string, args: Node[], top: boolean): Fn {
    if (fn === "OUTPUT") {
      if (!top) throw new Error("SIM.OUTPUT must wrap the whole formula, e.g. =SIM.OUTPUT(B5*C5, \"Profit\")");
      if (!args.length) throw new Error("SIM.OUTPUT needs a value");
      const name = args[1]?.k === "str" ? args[1].v : this.displayCell;
      // Name and group given as cell references (e.g. =SIM.OUTPUT(SUM(E5:E54), A2, "Cash flow")) are read after the base case.
      const g = args.at(2);
      this.output = {
        name,
        nameFn: args[1] && args[1].k !== "str" ? this.compile(args[1]) : undefined,
        group: g?.k === "str" ? g.v : undefined,
        groupFn: g && g.k !== "str" ? this.compile(g) : undefined,
      };
      return this.compile(args[0]);
    }
    if (fn === "SCENARIO") {
      // One value per simulation, from a range: =SIM.SCENARIO(B2:D2, "Contractor"). Shows the first value.
      const r = args[0];
      if (!r) throw new Error("SIM.SCENARIO needs a range of values, one per simulation");
      let list: (v: unknown[]) => number[];
      if (r.k === "range") {
        r.slots.forEach((s) => this.deps.add(s));
        const slots = r.slots;
        list = (v) => slots.map((s) => v[s]).filter((x): x is number => typeof x === "number");
      } else {
        const single = this.compile(r);
        list = (v) => [num(single(v))];
      }
      const nameArg = args.at(1);
      this.ctx.scenarios.push({
        cell: this.displayCell,
        name: nameArg?.k === "str" ? nameArg.v : this.displayCell,
        nameFn: nameArg && nameArg.k !== "str" ? this.compile(nameArg) : undefined,
        values: list,
      });
      const ctx = this.ctx;
      return (v) => {
        const vals = list(v);
        return vals.length ? vals[Math.min(ctx.scenario, vals.length - 1)] : NaN;
      };
    }
    if (fn === "CORRELATION") {
      if (!top) throw new Error("SIM.CORRELATION must be the whole formula, e.g. =SIM.CORRELATION(A3:D6)");
      const m = args[0];
      if (m?.k !== "range") throw new Error("SIM.CORRELATION needs the matrix range, including its name row and column");
      this.ctx.correlations.push({ cell: this.displayCell, slots: m.slots, rows: m.rows, cols: m.cols });
      const label = correlationLabel(m.rows, m.cols);
      return () => label;
    }
    if (!isDistId(fn)) throw new Error(`SIM.${fn} isn't a SIM function`);
    const def = DISTRIBUTIONS[fn];
    const n = def.params.length;
    if (args.length < n) throw new Error(`SIM.${fn} needs ${n} values: ${def.params.map((p) => p.label.toLowerCase()).join(", ")}`);
    // Range parameters (e.g. DISCRETE's values) become lists of their numbers; blanks and text are
    // skipped, exactly as the Excel function does.
    const params = args.slice(0, n).map((a, i): Fn => {
      if (!def.params[i].array) return this.compile(a);
      if (a.k === "range") {
        a.slots.forEach((s) => this.deps.add(s));
        const slots = a.slots;
        return (v) => slots.map((s) => v[s]).filter((x): x is number => typeof x === "number");
      }
      const single = this.compile(a);
      return (v) => [num(single(v))];
    });
    const sameCell = this.ctx.sites.filter((s) => s.cell === this.displayCell).length;
    const nameArg = args.at(n);
    const label = nameArg?.k === "str" && nameArg.v ? nameArg.v : sameCell ? `${this.displayCell} (${sameCell + 1})` : this.displayCell;
    // Optional chance after the name (risk events): =SIM.TRIANGULAR(50, 120, 300, "Ground conditions", 0.3).
    const chanceArg = args.at(n + 1);
    if (chanceArg && !supportsChance(fn)) throw new Error("SIM.EVENT already has a probability; it takes no chance argument");
    const chanceFn = chanceArg ? this.compile(chanceArg) : null;
    const site: SampleSite = {
      k: this.ctx.sites.length,
      cell: this.displayCell,
      dist: fn,
      name: label,
      params: [],
      // A name given as a cell reference (e.g. =SIM.PERT(C5, D5, E5, B5)) is read after the base case.
      nameFn: nameArg && nameArg.k !== "str" ? this.compile(nameArg) : undefined,
      event: fn === "EVENT" || !!chanceArg,
      used: false,
      value: NaN,
    };
    this.ctx.sites.push(site);
    const ctx = this.ctx, k = site.k;
    const p = new Array<Param>(n);
    const isArray = def.params.map((x) => !!x.array);
    return (v) => {
      site.used = true;
      for (let i = 0; i < n; i++) p[i] = isArray[i] ? (params[i](v) as number[]) : num(params[i](v));
      if (!ctx.sampling) site.params = p.slice(); // record base-case parameters only (no allocation per iteration)
      if (def.check(p)) return NaN; // invalid parameters -> error value, like the cell function
      const chance = chanceFn ? num(chanceFn(v)) : 1;
      if (chanceFn && chanceCheck(chance)) return NaN;
      if (!ctx.sampling) return def.mean(p) * chance;
      return (site.value = chanceFn ? quantileWithChance(fn, p, ctx.u[k], chance) : quantile(fn, p, ctx.u[k]));
    };
  }
}

export function compileFormula(
  cells: CellIndex,
  ctx: SimContext,
  sheet: string,
  key: string,
  displayCell: string,
  formula: string,
): CompileResult {
  const c = new Compiler(ctx, key, displayCell);
  const fn = c.compile(parse(cells, sheet, tokenize(formula)), true);
  return { fn, deps: c.deps, output: c.output };
}
