// Tiny spreadsheet formula evaluator for live recalculation while editing.
// Supports arithmetic, comparisons, &, cell refs, ranges and common functions.
// Anything it doesn't understand throws → the caller keeps Excel's cached value
// (and Excel recalculates everything when the file is opened, via fullCalcOnLoad).

const ERR = (code) => { const e = new Error(code); e.xl = code; return e; };

function tokenize(s) {
  const out = []; let i = 0;
  while (i < s.length) {
    const c = s[i];
    if (c === ' ' || c === '\n') { i++; continue; }
    if (c === '"') { let j = i + 1, v = ''; while (j < s.length) { if (s[j] === '"') { if (s[j + 1] === '"') { v += '"'; j += 2; continue; } break; } v += s[j++]; } out.push({ t: 'str', v }); i = j + 1; continue; }
    let m;
    const rest = s.slice(i);
    if ((m = rest.match(/^\$?[A-Za-z]{1,3}\$?\d+(:\$?[A-Za-z]{1,3}\$?\d+)?/)) && !/^[A-Za-z]{1,3}\d+\(/.test(rest)) { out.push({ t: 'ref', v: m[0].replace(/\$/g, '').toUpperCase() }); i += m[0].length; continue; }
    if ((m = rest.match(/^\d+(\.\d*)?([eE][-+]?\d+)?|^\.\d+([eE][-+]?\d+)?/))) { out.push({ t: 'num', v: parseFloat(m[0]) }); i += m[0].length; continue; }
    if ((m = rest.match(/^[A-Za-z_][A-Za-z0-9_.]*(?=\s*\()/))) { out.push({ t: 'fn', v: m[0].toUpperCase() }); i += m[0].length; continue; }
    if ((m = rest.match(/^(TRUE|FALSE)\b/i))) { out.push({ t: 'bool', v: m[0].toUpperCase() === 'TRUE' }); i += m[0].length; continue; }
    if ((m = rest.match(/^(<=|>=|<>|[-+*/^&=<>(),%:;])/))) { out.push({ t: 'op', v: m[0] === ';' ? ',' : m[0] }); i += m[0].length; continue; }
    throw ERR('unsupported'); // sheet refs (!), names, arrays {…} …
  }
  return out;
}

function parse(tokens) {
  let p = 0;
  const peek = () => tokens[p];
  const eat = (v) => { const t = tokens[p]; if (!t || (v && t.v !== v)) throw ERR('syntax'); p++; return t; };
  const PREC = { '=': 1, '<>': 1, '<': 1, '>': 1, '<=': 1, '>=': 1, '&': 2, '+': 3, '-': 3, '*': 4, '/': 4, '^': 5 };
  function primary() {
    const t = eat();
    if (t.t === 'num' || t.t === 'str' || t.t === 'bool') return { k: 'lit', v: t.v };
    if (t.t === 'ref') return { k: 'ref', v: t.v };
    if (t.t === 'fn') {
      eat('('); const args = [];
      if (peek() && peek().v !== ')') { args.push(expr(0)); while (peek() && peek().v === ',') { p++; args.push(expr(0)); } }
      eat(')');
      return { k: 'fn', name: t.v, args };
    }
    if (t.v === '(') { const e = expr(0); eat(')'); return e; }
    if (t.v === '-') return { k: 'neg', e: unaryOperand() };
    if (t.v === '+') return unaryOperand();
    throw ERR('syntax');
  }
  function unaryOperand() { return postfix(primary()); }
  function postfix(e) { while (peek() && peek().v === '%') { p++; e = { k: 'pct', e }; } return e; }
  function expr(minP) {
    let left = postfix(primary());
    for (;;) {
      const t = peek();
      if (!t || t.t !== 'op' || !(t.v in PREC) || PREC[t.v] < minP) break;
      p++;
      const right = expr(t.v === '^' ? PREC[t.v] : PREC[t.v] + 1);
      left = { k: 'bin', op: t.v, a: left, b: right };
    }
    return left;
  }
  const e = expr(0);
  if (p !== tokens.length) throw ERR('syntax');
  return e;
}

const num = (v) => {
  if (v == null || v === '') return 0;
  if (typeof v === 'number') return v;
  if (typeof v === 'boolean') return v ? 1 : 0;
  const n = Number(v); if (isNaN(n)) throw ERR('#VALUE!'); return n;
};
const str = (v) => v == null ? '' : typeof v === 'boolean' ? (v ? 'TRUE' : 'FALSE') : String(v);
const flat = (args) => args.flatMap((a) => Array.isArray(a) ? a.flat() : [a]);
const nums = (args) => flat(args).filter((v) => typeof v === 'number');

const FN = {
  SUM: (a) => nums(a).reduce((s, v) => s + v, 0),
  AVERAGE: (a) => { const n = nums(a); if (!n.length) throw ERR('#DIV/0!'); return n.reduce((s, v) => s + v, 0) / n.length; },
  MIN: (a) => { const n = nums(a); return n.length ? Math.min(...n) : 0; },
  MAX: (a) => { const n = nums(a); return n.length ? Math.max(...n) : 0; },
  COUNT: (a) => nums(a).length,
  COUNTA: (a) => flat(a).filter((v) => v != null && v !== '').length,
  COUNTBLANK: (a) => flat(a).filter((v) => v == null || v === '').length,
  PRODUCT: (a) => nums(a).reduce((s, v) => s * v, 1),
  ROUND: ([x, d]) => { const k = 10 ** num(d ?? 0); return Math.round(num(x) * k + Math.sign(num(x)) * 1e-9) / k; },
  ROUNDUP: ([x, d]) => { const k = 10 ** num(d ?? 0), v = num(x); return Math.sign(v) * Math.ceil(Math.abs(v) * k - 1e-9) / k; },
  ROUNDDOWN: ([x, d]) => { const k = 10 ** num(d ?? 0), v = num(x); return Math.sign(v) * Math.floor(Math.abs(v) * k + 1e-9) / k; },
  INT: ([x]) => Math.floor(num(x)),
  ABS: ([x]) => Math.abs(num(x)),
  SQRT: ([x]) => { if (num(x) < 0) throw ERR('#NUM!'); return Math.sqrt(num(x)); },
  POWER: ([x, y]) => num(x) ** num(y),
  MOD: ([x, y]) => { const d = num(y); if (!d) throw ERR('#DIV/0!'); const r = num(x) % d; return r && (r < 0) !== (d < 0) ? r + d : r; },
  IF: ([c, a, b]) => (truthy(c) ? (a ?? true) : (b ?? false)),
  AND: (a) => flat(a).every(truthy),
  OR: (a) => flat(a).some(truthy),
  NOT: ([x]) => !truthy(x),
  CONCATENATE: (a) => flat(a).map(str).join(''),
  CONCAT: (a) => flat(a).map(str).join(''),
  LEN: ([x]) => str(x).length,
  UPPER: ([x]) => str(x).toUpperCase(),
  LOWER: ([x]) => str(x).toLowerCase(),
  TRIM: ([x]) => str(x).trim().replace(/\s+/g, ' '),
  LEFT: ([x, n]) => str(x).slice(0, n == null ? 1 : num(n)),
  RIGHT: ([x, n]) => { const s = str(x), k = n == null ? 1 : num(n); return k ? s.slice(-k) : ''; },
  SUMIF: null, // needs criteria parsing → unsupported, keep Excel's value
};
function truthy(v) { if (typeof v === 'string') { if (/^true$/i.test(v)) return true; if (/^false$/i.test(v)) return false; throw ERR('#VALUE!'); } return !!num(v); }

export function evaluate(formula, getVal, utils) {
  const ast = parse(tokenize(formula));
  const rangeVals = (ref) => {
    const r = utils.decode_range(ref);
    if ((r.e.r - r.s.r + 1) * (r.e.c - r.s.c + 1) > 200000) throw ERR('too big');
    const rows = [];
    for (let R = r.s.r; R <= r.e.r; R++) { const row = []; for (let C = r.s.c; C <= r.e.c; C++) row.push(getVal(utils.encode_cell({ r: R, c: C }))); rows.push(row); }
    return rows;
  };
  const ev = (n) => {
    switch (n.k) {
      case 'lit': return n.v;
      case 'ref': return n.v.includes(':') ? rangeVals(n.v) : getVal(n.v);
      case 'neg': return -num(ev(n.e));
      case 'pct': return num(ev(n.e)) / 100;
      case 'fn': {
        const f = FN[n.name]; if (!f) throw ERR('unsupported');
        if (n.name === 'IF') { const c = ev(n.args[0]); return truthy(c) ? (n.args[1] ? ev(n.args[1]) : true) : (n.args[2] ? ev(n.args[2]) : false); }
        return f(n.args.map(ev));
      }
      case 'bin': {
        let a = ev(n.a), b = ev(n.b);
        if (Array.isArray(a) || Array.isArray(b)) throw ERR('unsupported');
        switch (n.op) {
          case '+': return num(a) + num(b);
          case '-': return num(a) - num(b);
          case '*': return num(a) * num(b);
          case '/': { if (!num(b)) throw ERR('#DIV/0!'); return num(a) / num(b); }
          case '^': return num(a) ** num(b);
          case '&': return str(a) + str(b);
          default: {
            if (typeof a === 'string' || typeof b === 'string') { a = str(a).toLowerCase(); b = str(b).toLowerCase(); } else { a = num(a); b = num(b); }
            return { '=': a === b, '<>': a !== b, '<': a < b, '>': a > b, '<=': a <= b, '>=': a >= b }[n.op];
          }
        }
      }
    }
    throw ERR('syntax');
  };
  try {
    const v = ev(ast);
    if (Array.isArray(v)) throw ERR('unsupported');
    if (typeof v === 'number' && !isFinite(v)) return '#NUM!';
    return v;
  } catch (e) {
    if (e.xl && e.xl.startsWith('#')) return e.xl; // a real Excel error value
    throw e;
  }
}
