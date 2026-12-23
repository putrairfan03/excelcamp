/**
 * ExcelCamp Formula Engine
 * Lightweight, safe recursive-descent parser & evaluator for Excel formulas
 * Supports ranges, absolute refs ($), operators (&, +, -, *, /, ^, comparisons),
 * dynamic arrays (2D arrays), LET/LAMBDA closures, and Excel errors.
 */

(function (global) {
  'use strict';

  const EXCEL_ERRORS = {
    DIV0: '#DIV/0!',
    NA: '#N/A',
    VALUE: '#VALUE!',
    NAME: '#NAME?',
    REF: '#REF!',
    NUM: '#NUM!',
    ERROR: '#ERROR!'
  };

  function isError(v) {
    return typeof v === 'string' && Object.values(EXCEL_ERRORS).includes(v);
  }

  function colToIndex(colStr) {
    let idx = 0;
    const upper = colStr.toUpperCase();
    for (let i = 0; i < upper.length; i++) {
      idx = idx * 26 + (upper.charCodeAt(i) - 64);
    }
    return idx - 1;
  }

  function parseCellRef(ref) {
    const m = /^\$?([A-Za-z]+)\$?(\d+)$/.exec(ref.trim());
    if (!m) return null;
    return { col: colToIndex(m[1]), row: parseInt(m[2], 10) - 1, raw: ref.trim() };
  }

  function isRange(v) {
    return Array.isArray(v) && v._isExcelArray === true;
  }

  function makeArray(rows) {
    // Normalize to 2D array
    const arr = rows.map(r => (Array.isArray(r) ? r.slice() : [r]));
    arr._isExcelArray = true;
    return arr;
  }

  function flatten(val) {
    if (Array.isArray(val)) {
      const out = [];
      val.forEach(item => {
        if (Array.isArray(item)) out.push(...item);
        else out.push(item);
      });
      return out;
    }
    return [val];
  }

  function toNumber(v) {
    if (typeof v === 'number') return v;
    if (typeof v === 'boolean') return v ? 1 : 0;
    if (v === '' || v === null || v === undefined) return 0;
    if (typeof v === 'string') {
      // Strip currency/commas for realistic sheets
      const cleaned = v.replace(/[$,\s]/g, '');
      if (cleaned.endsWith('%') && cleaned.length > 1) {
        const n = Number(cleaned.slice(0, -1));
        if (!isNaN(n)) return n / 100;
      }
      // ISO date serial conversion
      if (/^\d{4}-\d{2}-\d{2}$/.test(v.trim())) {
        return dateToSerial(v.trim());
      }
      const n = Number(cleaned);
      if (!isNaN(n)) return n;
    }
    return NaN;
  }

  function toStrictNumber(v) {
    if (typeof v === 'number') return v;
    if (typeof v === 'boolean') return v ? 1 : 0;
    if (typeof v === 'string' && v.trim() !== '') {
      const cleaned = v.replace(/[$,\s]/g, '');
      if (cleaned.endsWith('%') && cleaned.length > 1) {
        const n = Number(cleaned.slice(0, -1));
        if (!isNaN(n)) return n / 100;
      }
      const n = Number(cleaned);
      if (!isNaN(n)) return n;
    }
    return NaN;
  }

  function toBool(v) {
    if (typeof v === 'boolean') return v;
    if (typeof v === 'number') return v !== 0;
    if (typeof v === 'string') {
      if (v.toUpperCase() === 'TRUE') return true;
      if (v.toUpperCase() === 'FALSE') return false;
      return v.length > 0;
    }
    return false;
  }

  function toStr(v) {
    if (v === null || v === undefined) return '';
    if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
    if (isRange(v)) return v.length && v[0].length ? toStr(v[0][0]) : '';
    return String(v);
  }

  function scalar(v) {
    if (isRange(v)) {
      return v.length && v[0].length ? v[0][0] : '';
    }
    return v;
  }

  // Date helpers (using UTC midnight ISO dates YYYY-MM-DD)
  function parseDate(v) {
    if (v instanceof Date) return new Date(Date.UTC(v.getUTCFullYear(), v.getUTCMonth(), v.getUTCDate()));
    if (typeof v === 'number') {
      // Excel serial offset (approx 1899-12-30)
      const ms = Date.UTC(1899, 11, 30) + Math.round(v) * 86400000;
      return new Date(ms);
    }
    if (typeof v === 'string') {
      const s = v.trim();
      const iso = /^(\d{4})-(\d{1,2})-(\d{1,2})$/.exec(s);
      if (iso) {
        return new Date(Date.UTC(+iso[1], +iso[2] - 1, +iso[3]));
      }
      const parsed = Date.parse(s);
      if (!isNaN(parsed)) {
        const d = new Date(parsed);
        return new Date(Date.UTC(d.getUTCFullYear(), d.getUTCMonth(), d.getUTCDate()));
      }
    }
    return null;
  }

  function formatDate(d) {
    if (!(d instanceof Date) || isNaN(d.getTime())) return EXCEL_ERRORS.VALUE;
    const y = d.getUTCFullYear();
    const m = String(d.getUTCMonth() + 1).padStart(2, '0');
    const day = String(d.getUTCDate()).padStart(2, '0');
    return `${y}-${m}-${day}`;
  }

  function dateToSerial(v) {
    const d = parseDate(v);
    if (!d) return NaN;
    return Math.round((d.getTime() - Date.UTC(1899, 11, 30)) / 86400000);
  }

  // Criteria matcher for SUMIF, COUNTIF, SUMIFS, etc.
  function matchesCriteria(cellVal, criteria) {
    const c = scalar(criteria);
    if (typeof c === 'string') {
      const opMatch = /^(<=|>=|<>|<|>|=)(.*)$/.exec(c.trim());
      if (opMatch) {
        const op = opMatch[1];
        const targetRaw = opMatch[2].trim();
        const targetNum = toStrictNumber(targetRaw);
        const cellNum = toStrictNumber(cellVal);
        const useNum = !isNaN(targetNum) && !isNaN(cellNum) && targetRaw !== '';
        const left = useNum ? cellNum : toStr(cellVal).toLowerCase();
        const right = useNum ? targetNum : targetRaw.toLowerCase();
        switch (op) {
          case '>': return left > right;
          case '<': return left < right;
          case '>=': return left >= right;
          case '<=': return left <= right;
          case '=': return left === right;
          case '<>': return left !== right;
        }
      }
      // Wildcards (* and ?)
      if (c.includes('*') || c.includes('?')) {
        const esc = c.replace(/[.+^${}()|[\]\\]/g, '\\$&').replace(/\*/g, '.*').replace(/\?/g, '.');
        return new RegExp(`^${esc}$`, 'i').test(toStr(cellVal));
      }
      const cNum = toStrictNumber(c);
      const vNum = toStrictNumber(cellVal);
      if (!isNaN(cNum) && !isNaN(vNum)) return vNum === cNum;
      return toStr(cellVal).trim().toLowerCase() === c.trim().toLowerCase();
    }
    if (typeof c === 'number') {
      const vNum = toStrictNumber(cellVal);
      return !isNaN(vNum) && vNum === c;
    }
    if (typeof c === 'boolean') {
      return toBool(cellVal) === c;
    }
    return false;
  }

  function valuesEqual(a, b) {
    if (typeof a === 'string' && typeof b === 'string') {
      return a.toLowerCase() === b.toLowerCase();
    }
    const na = toStrictNumber(a);
    const nb = toStrictNumber(b);
    if (!isNaN(na) && !isNaN(nb)) return Math.abs(na - nb) < 1e-9;
    return toStr(a).toLowerCase() === toStr(b).toLowerCase();
  }

  // Tokenizer
  function tokenize(expr) {
    const tokens = [];
    let i = 0;
    while (i < expr.length) {
      const ch = expr[i];
      if (/\s/.test(ch)) { i++; continue; }

      // String literal
      if (ch === '"') {
        let s = '';
        i++;
        while (i < expr.length) {
          if (expr[i] === '"' && expr[i + 1] === '"') {
            s += '"'; i += 2;
          } else if (expr[i] === '"') {
            i++; break;
          } else {
            s += expr[i++];
          }
        }
        tokens.push({ type: 'STRING', value: s });
        continue;
      }

      // Number literal
      if (/\d/.test(ch) || (ch === '.' && /\d/.test(expr[i + 1] || ''))) {
        let num = '';
        while (i < expr.length && /[\d.]/.test(expr[i])) num += expr[i++];
        let isPct = false;
        if (expr[i] === '%') { isPct = true; i++; }
        tokens.push({ type: 'NUMBER', value: isPct ? parseFloat(num) / 100 : parseFloat(num) });
        continue;
      }

      // Two-char comparison operators
      const two = expr.slice(i, i + 2);
      if (['<=', '>=', '<>'].includes(two)) {
        tokens.push({ type: 'OP', value: two });
        i += 2; continue;
      }

      // Single-char operators & punctuation
      if ('+-*/^&=<>'.includes(ch)) {
        tokens.push({ type: 'OP', value: ch });
        i++; continue;
      }
      if (ch === '(') { tokens.push({ type: 'LPAREN', value: '(' }); i++; continue; }
      if (ch === ')') { tokens.push({ type: 'RPAREN', value: ')' }); i++; continue; }
      if (ch === ',') { tokens.push({ type: 'COMMA', value: ',' }); i++; continue; }
      if (ch === ':') { tokens.push({ type: 'COLON', value: ':' }); i++; continue; }

      // Identifiers, cell references ($A$1), booleans, error literals
      if (ch === '#') {
        let err = '#'; i++;
        while (i < expr.length && /[A-Za-z0-9/!?]/.test(expr[i])) err += expr[i++];
        tokens.push({ type: 'ERROR', value: err.toUpperCase() });
        continue;
      }

      if (/[A-Za-z_$]/.test(ch)) {
        let id = '';
        while (i < expr.length && /[A-Za-z0-9_.$]/.test(expr[i])) id += expr[i++];
        const upper = id.toUpperCase();
        if (upper === 'TRUE') tokens.push({ type: 'BOOL', value: true });
        else if (upper === 'FALSE') tokens.push({ type: 'BOOL', value: false });
        else tokens.push({ type: 'IDENT', value: id });
        continue;
      }

      throw new Error(`Unexpected character "${ch}"`);
    }
    return tokens;
  }

  // Recursive descent parser -> AST
  function parse(tokens) {
    let pos = 0;
    const peek = () => tokens[pos];
    const consume = () => tokens[pos++];

    function parseComparison() {
      let left = parseConcat();
      while (peek() && peek().type === 'OP' && ['=', '<>', '<', '>', '<=', '>='].includes(peek().value)) {
        const op = consume().value;
        const right = parseConcat();
        left = { type: 'BINOP', op, left, right };
      }
      return left;
    }

    function parseConcat() {
      let left = parseAddSub();
      while (peek() && peek().type === 'OP' && peek().value === '&') {
        consume();
        const right = parseAddSub();
        left = { type: 'BINOP', op: '&', left, right };
      }
      return left;
    }

    function parseAddSub() {
      let left = parseMulDiv();
      while (peek() && peek().type === 'OP' && (peek().value === '+' || peek().value === '-')) {
        const op = consume().value;
        const right = parseMulDiv();
        left = { type: 'BINOP', op, left, right };
      }
      return left;
    }

    function parseMulDiv() {
      let left = parsePower();
      while (peek() && peek().type === 'OP' && (peek().value === '*' || peek().value === '/')) {
        const op = consume().value;
        const right = parsePower();
        left = { type: 'BINOP', op, left, right };
      }
      return left;
    }

    function parsePower() {
      let left = parseUnary();
      if (peek() && peek().type === 'OP' && peek().value === '^') {
        consume();
        const right = parsePower();
        left = { type: 'BINOP', op: '^', left, right };
      }
      return left;
    }

    function parseUnary() {
      if (peek() && peek().type === 'OP' && (peek().value === '-' || peek().value === '+')) {
        const op = consume().value;
        const arg = parseUnary();
        return { type: 'UNARY', op, arg };
      }
      return parsePrimary();
    }

    function parsePrimary() {
      const tok = peek();
      if (!tok) throw new Error('Unexpected end of formula');

      if (tok.type === 'NUMBER') { consume(); return { type: 'LITERAL', value: tok.value }; }
      if (tok.type === 'STRING') { consume(); return { type: 'LITERAL', value: tok.value }; }
      if (tok.type === 'BOOL') { consume(); return { type: 'LITERAL', value: tok.value }; }
      if (tok.type === 'ERROR') { consume(); return { type: 'LITERAL', value: tok.value }; }

      if (tok.type === 'LPAREN') {
        consume();
        const expr = parseComparison();
        if (!peek() || peek().type !== 'RPAREN') throw new Error('Missing closing parenthesis ")"');
        consume();
        return expr;
      }

      if (tok.type === 'IDENT') {
        consume();
        // Function call (including immediately invoked LAMBDA(...)(...))
        if (peek() && peek().type === 'LPAREN') {
          consume();
          const args = [];
          if (peek() && peek().type !== 'RPAREN') {
            while (true) {
              args.push(parseComparison());
              if (peek() && peek().type === 'COMMA') {
                consume();
              } else {
                break;
              }
            }
          }
          if (!peek() || peek().type !== 'RPAREN') throw new Error(`Missing closing ")" for ${tok.value}`);
          consume();
          let node = { type: 'CALL', name: tok.value.toUpperCase(), args };
          // Support trailing invocation e.g. LAMBDA(x, x*2)(5)
          while (peek() && peek().type === 'LPAREN') {
            consume();
            const callArgs = [];
            if (peek() && peek().type !== 'RPAREN') {
              while (true) {
                callArgs.push(parseComparison());
                if (peek() && peek().type === 'COMMA') consume();
                else break;
              }
            }
            if (!peek() || peek().type !== 'RPAREN') throw new Error('Missing closing ")" in function call');
            consume();
            node = { type: 'INVOKE', callee: node, args: callArgs };
          }
          return node;
        }

        // Range reference A1:B5
        if (peek() && peek().type === 'COLON') {
          consume();
          const endTok = consume();
          if (!endTok || endTok.type !== 'IDENT') throw new Error('Invalid range end reference');
          return { type: 'RANGE', start: tok.value, end: endTok.value };
        }

        // Cell reference or variable (LET/LAMBDA)
        return { type: 'IDENT', value: tok.value };
      }

      throw new Error(`Unexpected token "${tok.value}"`);
    }

    const ast = parseComparison();
    if (pos < tokens.length) {
      throw new Error(`Unexpected trailing token "${tokens[pos].value}"`);
    }
    return ast;
  }

  // Evaluator
  function evaluateAST(node, grid, env) {
    if (!node) return '';

    switch (node.type) {
      case 'LITERAL':
        return node.value;

      case 'IDENT': {
        const key = node.value.toLowerCase();
        if (env && Object.prototype.hasOwnProperty.call(env, key)) {
          return env[key];
        }
        const ref = parseCellRef(node.value);
        if (ref) {
          return getCellValue(grid, ref.row, ref.col);
        }
        return EXCEL_ERRORS.NAME;
      }

      case 'RANGE': {
        const s = parseCellRef(node.start);
        const e = parseCellRef(node.end);
        if (!s || !e) return EXCEL_ERRORS.REF;
        const r1 = Math.min(s.row, e.row);
        const r2 = Math.max(s.row, e.row);
        const c1 = Math.min(s.col, e.col);
        const c2 = Math.max(s.col, e.col);
        const rows = [];
        for (let r = r1; r <= r2; r++) {
          const rowArr = [];
          for (let c = c1; c <= c2; c++) {
            rowArr.push(getCellValue(grid, r, c));
          }
          rows.push(rowArr);
        }
        return makeArray(rows);
      }

      case 'UNARY': {
        const val = scalar(evaluateAST(node.arg, grid, env));
        if (isError(val)) return val;
        const num = toNumber(val);
        if (isNaN(num)) return EXCEL_ERRORS.VALUE;
        return node.op === '-' ? -num : num;
      }

      case 'BINOP': {
        const leftRaw = evaluateAST(node.left, grid, env);
        const rightRaw = evaluateAST(node.right, grid, env);

        // Support array element-wise comparison/math (useful for FILTER conditions like B2:B6="Sales")
        if (isRange(leftRaw) && !isRange(rightRaw)) {
          return makeArray(leftRaw.map(row => row.map(cell => applyBinOp(node.op, cell, rightRaw))));
        }
        if (!isRange(leftRaw) && isRange(rightRaw)) {
          return makeArray(rightRaw.map(row => row.map(cell => applyBinOp(node.op, leftRaw, cell))));
        }
        if (isRange(leftRaw) && isRange(rightRaw)) {
          const rows = Math.min(leftRaw.length, rightRaw.length);
          const cols = Math.min(leftRaw[0].length, rightRaw[0].length);
          const out = [];
          for (let r = 0; r < rows; r++) {
            const rowOut = [];
            for (let c = 0; c < cols; c++) {
              rowOut.push(applyBinOp(node.op, leftRaw[r][c], rightRaw[r][c]));
            }
            out.push(rowOut);
          }
          return makeArray(out);
        }

        return applyBinOp(node.op, leftRaw, rightRaw);
      }

      case 'INVOKE': {
        const callee = evaluateAST(node.callee, grid, env);
        if (typeof callee !== 'function') return EXCEL_ERRORS.VALUE;
        const evaluatedArgs = node.args.map(a => evaluateAST(a, grid, env));
        return callee(evaluatedArgs);
      }

      case 'CALL': {
        const fnName = node.name;
        const rawArgs = node.args;

        // Special-form functions (lazy evaluation / lexical bindings)
        if (fnName === 'IF') {
          if (rawArgs.length < 2) return EXCEL_ERRORS.VALUE;
          const cond = scalar(evaluateAST(rawArgs[0], grid, env));
          if (isError(cond)) return cond;
          if (toBool(cond)) {
            return evaluateAST(rawArgs[1], grid, env);
          }
          return rawArgs.length >= 3 ? evaluateAST(rawArgs[2], grid, env) : false;
        }

        if (fnName === 'IFS') {
          for (let i = 0; i < rawArgs.length - 1; i += 2) {
            const cond = scalar(evaluateAST(rawArgs[i], grid, env));
            if (isError(cond)) return cond;
            if (toBool(cond)) return evaluateAST(rawArgs[i + 1], grid, env);
          }
          return EXCEL_ERRORS.NA;
        }

        if (fnName === 'IFERROR') {
          const val = evaluateAST(rawArgs[0], grid, env);
          if (isError(val)) return rawArgs[1] ? evaluateAST(rawArgs[1], grid, env) : '';
          return val;
        }

        if (fnName === 'IFNA') {
          const val = evaluateAST(rawArgs[0], grid, env);
          if (val === EXCEL_ERRORS.NA) return rawArgs[1] ? evaluateAST(rawArgs[1], grid, env) : '';
          return val;
        }

        if (fnName === 'LET') {
          if (rawArgs.length < 3 || rawArgs.length % 2 === 0) return EXCEL_ERRORS.VALUE;
          const localEnv = Object.assign({}, env);
          for (let i = 0; i < rawArgs.length - 1; i += 2) {
            const nameNode = rawArgs[i];
            if (nameNode.type !== 'IDENT') return EXCEL_ERRORS.VALUE;
            const val = evaluateAST(rawArgs[i + 1], grid, localEnv);
            localEnv[nameNode.value.toLowerCase()] = val;
          }
          return evaluateAST(rawArgs[rawArgs.length - 1], grid, localEnv);
        }

        if (fnName === 'LAMBDA') {
          if (rawArgs.length < 2) return EXCEL_ERRORS.VALUE;
          const paramNames = rawArgs.slice(0, -1).map(n => {
            if (n.type !== 'IDENT') throw new Error('LAMBDA parameter must be a name');
            return n.value.toLowerCase();
          });
          const bodyNode = rawArgs[rawArgs.length - 1];
          const capturedEnv = Object.assign({}, env);
          return function (callArgs) {
            const fnEnv = Object.assign({}, capturedEnv);
            paramNames.forEach((p, idx) => {
              fnEnv[p] = callArgs[idx];
            });
            return evaluateAST(bodyNode, grid, fnEnv);
          };
        }

        // Check if fnName is a variable bound to a LAMBDA in env
        if (env && Object.prototype.hasOwnProperty.call(env, fnName.toLowerCase())) {
          const bound = env[fnName.toLowerCase()];
          if (typeof bound === 'function') {
            const evaluatedArgs = rawArgs.map(a => evaluateAST(a, grid, env));
            return bound(evaluatedArgs);
          }
        }

        // Eagerly evaluate args for standard Excel functions
        const args = rawArgs.map(a => evaluateAST(a, grid, env));
        return callFunction(fnName, args);
      }
    }
  }

  function applyBinOp(op, a, b) {
    if (isError(a)) return a;
    if (isError(b)) return b;

    if (op === '&') {
      return toStr(a) + toStr(b);
    }

    if (['=', '<>', '<', '>', '<=', '>='].includes(op)) {
      const na = toStrictNumber(a);
      const nb = toStrictNumber(b);
      const bothNum = !isNaN(na) && !isNaN(nb);
      const l = bothNum ? na : toStr(a).toLowerCase();
      const r = bothNum ? nb : toStr(b).toLowerCase();
      switch (op) {
        case '=': return l === r;
        case '<>': return l !== r;
        case '<': return l < r;
        case '>': return l > r;
        case '<=': return l <= r;
        case '>=': return l >= r;
      }
    }

    const na = toNumber(a);
    const nb = toNumber(b);
    if (isNaN(na) || isNaN(nb)) return EXCEL_ERRORS.VALUE;

    switch (op) {
      case '+': return na + nb;
      case '-': return na - nb;
      case '*': return na * nb;
      case '/': return nb === 0 ? EXCEL_ERRORS.DIV0 : na / nb;
      case '^': return Math.pow(na, nb);
    }
    return EXCEL_ERRORS.ERROR;
  }

  function getCellValue(grid, r, c) {
    if (!grid || r < 0 || c < 0 || r >= grid.length) return '';
    const row = grid[r];
    if (!row || c >= row.length) return '';
    const v = row[c];
    return v === null || v === undefined ? '' : v;
  }

  function numericValues(args) {
    const nums = [];
    for (const arg of args) {
      for (const item of flatten(arg)) {
        if (isError(item)) return item;
        if (typeof item === 'number') nums.push(item);
        else if (typeof item === 'string' && item.trim() !== '') {
          const n = toStrictNumber(item);
          if (!isNaN(n)) nums.push(n);
        }
      }
    }
    return nums;
  }

  function callFunction(name, args) {
    switch (name) {
      // ===== AGGREGATIONS =====
      case 'SUM': {
        const nums = numericValues(args);
        if (isError(nums)) return nums;
        return nums.reduce((a, b) => a + b, 0);
      }
      case 'AVERAGE': {
        const nums = numericValues(args);
        if (isError(nums)) return nums;
        if (nums.length === 0) return EXCEL_ERRORS.DIV0;
        return nums.reduce((a, b) => a + b, 0) / nums.length;
      }
      case 'MIN': {
        const nums = numericValues(args);
        if (isError(nums)) return nums;
        return nums.length ? Math.min(...nums) : 0;
      }
      case 'MAX': {
        const nums = numericValues(args);
        if (isError(nums)) return nums;
        return nums.length ? Math.max(...nums) : 0;
      }
      case 'COUNT': {
        let count = 0;
        for (const arg of args) {
          for (const item of flatten(arg)) {
            if (typeof item === 'number') count++;
            else if (typeof item === 'string' && item.trim() !== '' && !isNaN(toStrictNumber(item))) {
              count++;
            }
          }
        }
        return count;
      }
      case 'COUNTA': {
        let count = 0;
        for (const arg of args) {
          for (const item of flatten(arg)) {
            if (item !== '' && item !== null && item !== undefined) count++;
          }
        }
        return count;
      }

      // ===== LOGIC =====
      case 'AND': {
        const flat = flatten(args);
        if (flat.length === 0) return EXCEL_ERRORS.VALUE;
        return flat.every(toBool);
      }
      case 'OR': {
        const flat = flatten(args);
        if (flat.length === 0) return EXCEL_ERRORS.VALUE;
        return flat.some(toBool);
      }
      case 'NOT': {
        return !toBool(scalar(args[0]));
      }

      // ===== TEXT & CLEANING =====
      case 'CONCAT':
      case 'CONCATENATE': {
        return args.map(a => flatten(a).map(toStr).join('')).join('');
      }
      case 'UPPER': return toStr(scalar(args[0])).toUpperCase();
      case 'LOWER': return toStr(scalar(args[0])).toLowerCase();
      case 'PROPER': {
        return toStr(scalar(args[0])).replace(/\w\S*/g, w => w.charAt(0).toUpperCase() + w.slice(1).toLowerCase());
      }
      case 'TRIM': {
        return toStr(scalar(args[0])).replace(/\s+/g, ' ').trim();
      }
      case 'LEN': return toStr(scalar(args[0])).length;
      case 'LEFT': {
        const s = toStr(scalar(args[0]));
        const n = args.length >= 2 ? Math.max(0, Math.floor(toNumber(scalar(args[1])))) : 1;
        return s.slice(0, n);
      }
      case 'RIGHT': {
        const s = toStr(scalar(args[0]));
        const n = args.length >= 2 ? Math.max(0, Math.floor(toNumber(scalar(args[1])))) : 1;
        return n === 0 ? '' : s.slice(-n);
      }
      case 'MID': {
        const s = toStr(scalar(args[0]));
        const start = Math.floor(toNumber(scalar(args[1]))) - 1;
        const count = Math.floor(toNumber(scalar(args[2])));
        if (start < 0 || count < 0) return EXCEL_ERRORS.VALUE;
        return s.slice(start, start + count);
      }
      case 'SUBSTITUTE': {
        const text = toStr(scalar(args[0]));
        const oldText = toStr(scalar(args[1]));
        const newText = toStr(scalar(args[2]));
        if (!oldText) return text;
        if (args.length >= 4) {
          const instance = Math.floor(toNumber(scalar(args[3])));
          let idx = 0, count = 0;
          while ((idx = text.indexOf(oldText, idx)) !== -1) {
            count++;
            if (count === instance) {
              return text.slice(0, idx) + newText + text.slice(idx + oldText.length);
            }
            idx += oldText.length;
          }
          return text;
        }
        return text.split(oldText).join(newText);
      }
      case 'TEXTJOIN': {
        const delim = toStr(scalar(args[0]));
        const ignoreEmpty = toBool(scalar(args[1]));
        const items = [];
        for (let i = 2; i < args.length; i++) {
          for (const item of flatten(args[i])) {
            const s = toStr(item);
            if (!ignoreEmpty || s !== '') items.push(s);
          }
        }
        return items.join(delim);
      }
      case 'TEXTSPLIT': {
        const text = toStr(scalar(args[0]));
        const colDelim = args[1] !== undefined ? toStr(scalar(args[1])) : '';
        const rowDelim = args[2] !== undefined ? toStr(scalar(args[2])) : null;
        if (rowDelim) {
          const rows = text.split(rowDelim).map(r => (colDelim ? r.split(colDelim) : [r]));
          return makeArray(rows);
        }
        return makeArray([colDelim ? text.split(colDelim) : [text]]);
      }

      // ===== CONDITIONAL AGGREGATIONS =====
      case 'COUNTIF': {
        const range = flatten(args[0]);
        const crit = args[1];
        return range.filter(v => matchesCriteria(v, crit)).length;
      }
      case 'COUNTIFS': {
        if (args.length < 2 || args.length % 2 !== 0) return EXCEL_ERRORS.VALUE;
        const firstRange = flatten(args[0]);
        let count = 0;
        for (let i = 0; i < firstRange.length; i++) {
          let ok = true;
          for (let p = 0; p < args.length; p += 2) {
            const rng = flatten(args[p]);
            if (!matchesCriteria(rng[i], args[p + 1])) { ok = false; break; }
          }
          if (ok) count++;
        }
        return count;
      }
      case 'SUMIF': {
        const critRange = flatten(args[0]);
        const crit = args[1];
        const sumRange = args.length >= 3 ? flatten(args[2]) : critRange;
        let total = 0;
        for (let i = 0; i < critRange.length; i++) {
          if (matchesCriteria(critRange[i], crit)) {
            const n = toStrictNumber(sumRange[i]);
            if (!isNaN(n)) total += n;
          }
        }
        return total;
      }
      case 'SUMIFS': {
        if (args.length < 3 || (args.length - 1) % 2 !== 0) return EXCEL_ERRORS.VALUE;
        const sumRange = flatten(args[0]);
        let total = 0;
        for (let i = 0; i < sumRange.length; i++) {
          let ok = true;
          for (let p = 1; p < args.length; p += 2) {
            const critRange = flatten(args[p]);
            if (!matchesCriteria(critRange[i], args[p + 1])) { ok = false; break; }
          }
          if (ok) {
            const n = toStrictNumber(sumRange[i]);
            if (!isNaN(n)) total += n;
          }
        }
        return total;
      }
      case 'AVERAGEIF': {
        const critRange = flatten(args[0]);
        const crit = args[1];
        const avgRange = args.length >= 3 ? flatten(args[2]) : critRange;
        let sum = 0, count = 0;
        for (let i = 0; i < critRange.length; i++) {
          if (matchesCriteria(critRange[i], crit)) {
            const n = toStrictNumber(avgRange[i]);
            if (!isNaN(n)) { sum += n; count++; }
          }
        }
        return count === 0 ? EXCEL_ERRORS.DIV0 : sum / count;
      }
      case 'AVERAGEIFS': {
        if (args.length < 3 || (args.length - 1) % 2 !== 0) return EXCEL_ERRORS.VALUE;
        const avgRange = flatten(args[0]);
        let sum = 0, count = 0;
        for (let i = 0; i < avgRange.length; i++) {
          let ok = true;
          for (let p = 1; p < args.length; p += 2) {
            const critRange = flatten(args[p]);
            if (!matchesCriteria(critRange[i], args[p + 1])) { ok = false; break; }
          }
          if (ok) {
            const n = toStrictNumber(avgRange[i]);
            if (!isNaN(n)) { sum += n; count++; }
          }
        }
        return count === 0 ? EXCEL_ERRORS.DIV0 : sum / count;
      }

      // ===== LOOKUPS =====
      case 'VLOOKUP': {
        const lookupVal = scalar(args[0]);
        const table = isRange(args[1]) ? args[1] : null;
        const colIdx = Math.floor(toNumber(scalar(args[2])));
        const rangeLookup = args.length >= 4 ? toBool(scalar(args[3])) : true;
        if (!table || colIdx < 1 || colIdx > (table[0] ? table[0].length : 0)) {
          return EXCEL_ERRORS.REF;
        }
        for (let r = 0; r < table.length; r++) {
          if (valuesEqual(table[r][0], lookupVal)) {
            return table[r][colIdx - 1];
          }
        }
        if (rangeLookup) {
          let bestIdx = -1;
          const lNum = toStrictNumber(lookupVal);
          for (let r = 0; r < table.length; r++) {
            const curNum = toStrictNumber(table[r][0]);
            if (!isNaN(lNum) && !isNaN(curNum) && curNum <= lNum) bestIdx = r;
          }
          if (bestIdx >= 0) return table[bestIdx][colIdx - 1];
        }
        return EXCEL_ERRORS.NA;
      }
      case 'HLOOKUP': {
        const lookupVal = scalar(args[0]);
        const table = isRange(args[1]) ? args[1] : null;
        const rowIdx = Math.floor(toNumber(scalar(args[2])));
        if (!table || rowIdx < 1 || rowIdx > table.length) return EXCEL_ERRORS.REF;
        const firstRow = table[0];
        for (let c = 0; c < firstRow.length; c++) {
          if (valuesEqual(firstRow[c], lookupVal)) {
            return table[rowIdx - 1][c];
          }
        }
        return EXCEL_ERRORS.NA;
      }
      case 'XLOOKUP': {
        const lookupVal = scalar(args[0]);
        const lookupArr = flatten(args[1]);
        const returnArr = flatten(args[2]);
        const ifNotFound = args.length >= 4 ? args[3] : EXCEL_ERRORS.NA;
        for (let i = 0; i < lookupArr.length; i++) {
          if (valuesEqual(lookupArr[i], lookupVal)) {
            return returnArr[i] !== undefined ? returnArr[i] : EXCEL_ERRORS.REF;
          }
        }
        return ifNotFound;
      }
      case 'INDEX': {
        const arr = isRange(args[0]) ? args[0] : makeArray([flatten(args[0])]);
        const rowNum = args.length >= 2 ? Math.floor(toNumber(scalar(args[1]))) : 0;
        const colNum = args.length >= 3 ? Math.floor(toNumber(scalar(args[2]))) : 1;
        // 1D single-row or single-column lookup support
        if (arr.length === 1 && args.length === 2) {
          if (rowNum < 1 || rowNum > arr[0].length) return EXCEL_ERRORS.REF;
          return arr[0][rowNum - 1];
        }
        if (rowNum === 0) {
          if (colNum < 1 || colNum > arr[0].length) return EXCEL_ERRORS.REF;
          return makeArray(arr.map(r => [r[colNum - 1]]));
        }
        if (rowNum < 1 || rowNum > arr.length || colNum < 1 || colNum > arr[0].length) {
          return EXCEL_ERRORS.REF;
        }
        return arr[rowNum - 1][colNum - 1];
      }
      case 'MATCH': {
        const lookupVal = scalar(args[0]);
        const arr = flatten(args[1]);
        const matchType = args.length >= 3 ? Math.floor(toNumber(scalar(args[2]))) : 1;
        for (let i = 0; i < arr.length; i++) {
          if (valuesEqual(arr[i], lookupVal)) return i + 1;
        }
        if (matchType === 1) {
          let best = -1;
          const lv = toStrictNumber(lookupVal);
          for (let i = 0; i < arr.length; i++) {
            const av = toStrictNumber(arr[i]);
            if (!isNaN(lv) && !isNaN(av) && av <= lv) best = i + 1;
          }
          if (best !== -1) return best;
        }
        return EXCEL_ERRORS.NA;
      }

      // ===== DYNAMIC ARRAYS & ADVANCED =====
      case 'FILTER': {
        const arr = isRange(args[0]) ? args[0] : makeArray(flatten(args[0]).map(x => [x]));
        const include = isRange(args[1]) ? flatten(args[1]) : flatten(args[1]);
        const ifEmpty = args.length >= 3 ? args[2] : EXCEL_ERRORS.NA;
        const out = [];
        for (let r = 0; r < arr.length; r++) {
          if (toBool(include[r])) out.push(arr[r]);
        }
        if (out.length === 0) return ifEmpty;
        return makeArray(out);
      }
      case 'UNIQUE': {
        const arr = isRange(args[0]) ? args[0] : makeArray(flatten(args[0]).map(x => [x]));
        const seen = new Set();
        const out = [];
        for (const row of arr) {
          const key = row.map(c => toStr(c).toLowerCase()).join('\u0001');
          if (!seen.has(key)) {
            seen.add(key);
            out.push(row);
          }
        }
        return makeArray(out);
      }
      case 'SORT': {
        const arr = isRange(args[0]) ? args[0].map(r => r.slice()) : makeArray(flatten(args[0]).map(x => [x]));
        const sortIdx = args.length >= 2 ? Math.max(1, Math.floor(toNumber(scalar(args[1])))) - 1 : 0;
        const sortOrder = args.length >= 3 ? Math.floor(toNumber(scalar(args[2]))) : 1;
        arr.sort((a, b) => compareValues(a[sortIdx], b[sortIdx]) * (sortOrder < 0 ? -1 : 1));
        return makeArray(arr);
      }
      case 'SORTBY': {
        const arr = isRange(args[0]) ? args[0].map(r => r.slice()) : makeArray(flatten(args[0]).map(x => [x]));
        const byArr = flatten(args[1]);
        const sortOrder = args.length >= 3 ? Math.floor(toNumber(scalar(args[2]))) : 1;
        const indexed = arr.map((row, idx) => ({ row, key: byArr[idx] }));
        indexed.sort((a, b) => compareValues(a.key, b.key) * (sortOrder < 0 ? -1 : 1));
        return makeArray(indexed.map(i => i.row));
      }
      case 'SUMPRODUCT': {
        if (args.length === 0) return EXCEL_ERRORS.VALUE;
        const arrays = args.map(a => flatten(a));
        const len = arrays[0].length;
        let sum = 0;
        for (let i = 0; i < len; i++) {
          let prod = 1;
          for (let a = 0; a < arrays.length; a++) {
            const v = arrays[a][i];
            const n = typeof v === 'boolean' ? (v ? 1 : 0) : toNumber(v);
            if (isNaN(n)) { prod = 0; break; }
            prod *= n;
          }
          sum += prod;
        }
        return sum;
      }

      // ===== DATE & TIME =====
      case 'TODAY': {
        const now = new Date();
        return formatDate(new Date(Date.UTC(now.getUTCFullYear(), now.getUTCMonth(), now.getUTCDate())));
      }
      case 'DATE': {
        const y = Math.floor(toNumber(scalar(args[0])));
        const m = Math.floor(toNumber(scalar(args[1])));
        const d = Math.floor(toNumber(scalar(args[2])));
        return formatDate(new Date(Date.UTC(y, m - 1, d)));
      }
      case 'YEAR': {
        const d = parseDate(scalar(args[0]));
        return d ? d.getUTCFullYear() : EXCEL_ERRORS.VALUE;
      }
      case 'MONTH': {
        const d = parseDate(scalar(args[0]));
        return d ? d.getUTCMonth() + 1 : EXCEL_ERRORS.VALUE;
      }
      case 'DAY': {
        const d = parseDate(scalar(args[0]));
        return d ? d.getUTCDate() : EXCEL_ERRORS.VALUE;
      }
      case 'EDATE': {
        const d = parseDate(scalar(args[0]));
        const months = Math.floor(toNumber(scalar(args[1])));
        if (!d || isNaN(months)) return EXCEL_ERRORS.VALUE;
        return formatDate(new Date(Date.UTC(d.getUTCFullYear(), d.getUTCMonth() + months, d.getUTCDate())));
      }
      case 'EOMONTH': {
        const d = parseDate(scalar(args[0]));
        const months = Math.floor(toNumber(scalar(args[1])));
        if (!d || isNaN(months)) return EXCEL_ERRORS.VALUE;
        return formatDate(new Date(Date.UTC(d.getUTCFullYear(), d.getUTCMonth() + months + 1, 0)));
      }
      case 'NETWORKDAYS': {
        const s = parseDate(scalar(args[0]));
        const e = parseDate(scalar(args[1]));
        if (!s || !e) return EXCEL_ERRORS.VALUE;
        const holidaySet = new Set();
        if (args.length >= 3) {
          flatten(args[2]).forEach(h => {
            const hd = parseDate(h);
            if (hd) holidaySet.add(formatDate(hd));
          });
        }
        const dir = e >= s ? 1 : -1;
        let cur = new Date(s.getTime());
        let days = 0;
        while ((dir === 1 && cur <= e) || (dir === -1 && cur >= e)) {
          const dow = cur.getUTCDay();
          if (dow !== 0 && dow !== 6 && !holidaySet.has(formatDate(cur))) {
            days += dir;
          }
          cur.setUTCDate(cur.getUTCDate() + dir);
        }
        return days;
      }
      case 'DATEDIF': {
        const s = parseDate(scalar(args[0]));
        const e = parseDate(scalar(args[1]));
        const unit = toStr(scalar(args[2])).toUpperCase();
        if (!s || !e || e < s) return EXCEL_ERRORS.NUM;
        if (unit === 'D') {
          return Math.round((e - s) / 86400000);
        }
        if (unit === 'M') {
          let m = (e.getUTCFullYear() - s.getUTCFullYear()) * 12 + (e.getUTCMonth() - s.getUTCMonth());
          if (e.getUTCDate() < s.getUTCDate()) m--;
          return m;
        }
        if (unit === 'Y') {
          let y = e.getUTCFullYear() - s.getUTCFullYear();
          if (e.getUTCMonth() < s.getUTCMonth() || (e.getUTCMonth() === s.getUTCMonth() && e.getUTCDate() < s.getUTCDate())) {
            y--;
          }
          return y;
        }
        return EXCEL_ERRORS.NUM;
      }
      case 'ROUND': {
        const num = toNumber(scalar(args[0]));
        const digits = args.length >= 2 ? Math.floor(toNumber(scalar(args[1]))) : 0;
        const factor = Math.pow(10, digits);
        return Math.round(num * factor) / factor;
      }

      default:
        return EXCEL_ERRORS.NAME;
    }
  }

  function compareValues(a, b) {
    const na = toStrictNumber(a);
    const nb = toStrictNumber(b);
    if (!isNaN(na) && !isNaN(nb)) return na - nb;
    return toStr(a).localeCompare(toStr(b));
  }

  /**
   * Public API: evaluate(formulaString, gridData)
   * Returns { value, display, error, isArray, arrayRows }
   */
  function evaluate(formulaStr, grid) {
    if (typeof formulaStr !== 'string') {
      return { value: '', display: '', error: 'Please enter a valid formula.' };
    }
    const trimmed = formulaStr.trim();
    if (!trimmed.startsWith('=')) {
      return {
        value: trimmed,
        display: trimmed,
        error: 'Excel formulas must start with an equals sign (=). Example: =SUM(B2:B5)'
      };
    }
    const body = trimmed.slice(1).trim();
    if (!body) {
      return { value: '', display: '', error: 'Formula is empty after "=". Type a function or expression.' };
    }

    try {
      const tokens = tokenize(body);
      const ast = parse(tokens);
      const result = evaluateAST(ast, grid, {});

      if (isError(result)) {
        return { value: result, display: result, error: null, isExcelError: true };
      }

      if (typeof result === 'function') {
        return { value: '#CALC!', display: 'λ LAMBDA', error: null, isLambda: true };
      }

      if (isRange(result)) {
        const flatDisplay = result.map(r => r.map(formatOutput).join(' | ')).join(', ');
        return {
          value: result,
          display: flatDisplay,
          error: null,
          isArray: true,
          arrayRows: result
        };
      }

      return {
        value: result,
        display: formatOutput(result),
        error: null,
        isArray: false
      };
    } catch (err) {
      return {
        value: EXCEL_ERRORS.ERROR,
        display: EXCEL_ERRORS.ERROR,
        error: err.message
      };
    }
  }

  function formatOutput(val) {
    if (val === null || val === undefined) return '';
    if (typeof val === 'boolean') return val ? 'TRUE' : 'FALSE';
    if (typeof val === 'number') {
      if (Number.isInteger(val)) return String(val);
      return String(Math.round(val * 10000) / 10000);
    }
    return String(val);
  }

  global.ExcelEngine = {
    evaluate,
    formatOutput,
    isRange,
    isError,
    valuesEqual,
    EXCEL_ERRORS
  };
})(window);
