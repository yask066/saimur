/**
 * math-engine.js
 * Движок расчёта формул русского Excel, матричных операций,
 * солвера ЗЛП/ЦЛП и генератора учебных задач для тренажёра САиМУР.
 */

window.MathEngine = (() => {
  // === УТИЛИТЫ АДРЕСОВ EXCEL ===

  function colToIndex(colStr) {
    let idx = 0;
    const s = colStr.toUpperCase();
    for (let i = 0; i < s.length; i++) {
      idx = idx * 26 + (s.charCodeAt(i) - 64);
    }
    return idx - 1; // 0-based
  }

  function indexToCol(idx) {
    let s = '';
    let n = idx + 1;
    while (n > 0) {
      const rem = (n - 1) % 26;
      s = String.fromCharCode(65 + rem) + s;
      n = Math.floor((n - 1) / 26);
    }
    return s;
  }

  function parseCellRef(ref) {
    const m = String(ref).trim().match(/^\$?([A-Za-z]+)\$?(\d+)$/);
    if (!m) return null;
    return {
      col: colToIndex(m[1]),
      row: parseInt(m[2], 10) - 1, // 0-based
      key: `${m[1].toUpperCase()}${parseInt(m[2], 10)}`
    };
  }

  function normalizeRef(ref) {
    const p = parseCellRef(ref);
    return p ? p.key : String(ref).trim().toUpperCase().replace(/\$/g, '');
  }

  function parseRange(rangeStr) {
    const clean = String(rangeStr).trim().replace(/\$/g, '').toUpperCase();
    if (clean.includes(':')) {
      const parts = clean.split(':');
      if (parts.length !== 2) return null;
      const a = parseCellRef(parts[0]);
      const b = parseCellRef(parts[1]);
      if (!a || !b) return null;
      const r1 = Math.min(a.row, b.row);
      const r2 = Math.max(a.row, b.row);
      const c1 = Math.min(a.col, b.col);
      const c2 = Math.max(a.col, b.col);
      const cells = [];
      for (let r = r1; r <= r2; r++) {
        const rowArr = [];
        for (let c = c1; c <= c2; c++) {
          rowArr.push(`${indexToCol(c)}${r + 1}`);
        }
        cells.push(rowArr);
      }
      return {
        r1, r2, c1, c2,
        rows: r2 - r1 + 1,
        cols: c2 - c1 + 1,
        cells,
        flat: cells.flat(),
        normalized: `${indexToCol(c1)}${r1 + 1}:${indexToCol(c2)}${r2 + 1}`
      };
    } else {
      const a = parseCellRef(clean);
      if (!a) return null;
      return {
        r1: a.row, r2: a.row, c1: a.col, c2: a.col,
        rows: 1, cols: 1,
        cells: [[a.key]],
        flat: [a.key],
        normalized: a.key
      };
    }
  }

  function rangeToMatrix(rangeObj, getCellVal) {
    return rangeObj.cells.map(row =>
      row.map(key => {
        const v = getCellVal(key);
        if (typeof v === 'number' && !Number.isNaN(v)) return v;
        if (v === '' || v === null || v === undefined) return 0;
        const parsed = Number(String(v).replace(',', '.'));
        if (Number.isNaN(parsed)) throw new ExcelError('#ЗНАЧ!', `Ячейка ${key} содержит не число.`);
        return parsed;
      })
    );
  }

  // === МАТРИЧНЫЕ ОПЕРАЦИИ ===

  class ExcelError extends Error {
    constructor(code, detail) {
      super(detail || code);
      this.code = code;
      this.detail = detail || code;
    }
  }

  function matTranspose(M) {
    const rows = M.length;
    const cols = M[0].length;
    const res = Array.from({ length: cols }, () => Array(rows).fill(0));
    for (let r = 0; r < rows; r++) {
      for (let c = 0; c < cols; c++) {
        res[c][r] = M[r][c];
      }
    }
    return res;
  }

  function matMultiply(A, B) {
    const rA = A.length;
    const cA = A[0].length;
    const rB = B.length;
    const cB = B[0].length;
    if (cA !== rB) {
      throw new ExcelError(
        '#ЗНАЧ!',
        `МУМНОЖ: число столбцов 1-й матрицы (${cA}) не равно числу строк 2-й матрицы (${rB}). Поменяйте порядок или используйте ТРАНСП().`
      );
    }
    const res = Array.from({ length: rA }, () => Array(cB).fill(0));
    for (let i = 0; i < rA; i++) {
      for (let j = 0; j < cB; j++) {
        let sum = 0;
        for (let k = 0; k < cA; k++) {
          sum += A[i][k] * B[k][j];
        }
        res[i][j] = sum;
      }
    }
    return res;
  }

  function matDet(M) {
    const n = M.length;
    if (n === 0 || M[0].length !== n) {
      throw new ExcelError('#ЗНАЧ!', `МОПРЕД требует квадратную матрицу (у вас ${n}×${M[0]?.length || 0}).`);
    }
    const A = M.map(row => row.slice());
    let det = 1;
    for (let i = 0; i < n; i++) {
      let pivot = i;
      for (let r = i + 1; r < n; r++) {
        if (Math.abs(A[r][i]) > Math.abs(A[pivot][i])) pivot = r;
      }
      if (Math.abs(A[pivot][i]) < 1e-12) return 0;
      if (pivot !== i) {
        [A[i], A[pivot]] = [A[pivot], A[i]];
        det = -det;
      }
      det *= A[i][i];
      for (let r = i + 1; r < n; r++) {
        const factor = A[r][i] / A[i][i];
        for (let c = i; c < n; c++) {
          A[r][c] -= factor * A[i][c];
        }
      }
    }
    return det;
  }

  function matInverse(M) {
    const n = M.length;
    if (n === 0 || M[0].length !== n) {
      throw new ExcelError('#ЗНАЧ!', `МОБР требует квадратную матрицу (у вас ${n}×${M[0]?.length || 0}).`);
    }
    const aug = M.map((row, i) => [
      ...row.slice(),
      ...Array.from({ length: n }, (_, j) => (i === j ? 1 : 0))
    ]);
    for (let i = 0; i < n; i++) {
      let pivot = i;
      for (let r = i + 1; r < n; r++) {
        if (Math.abs(aug[r][i]) > Math.abs(aug[pivot][i])) pivot = r;
      }
      if (Math.abs(aug[pivot][i]) < 1e-12) {
        throw new ExcelError('#ЧИСЛО!', 'Определитель матрицы равен 0 — обратной матрицы не существует.');
      }
      if (pivot !== i) [aug[i], aug[pivot]] = [aug[pivot], aug[i]];
      const diag = aug[i][i];
      for (let c = 0; c < 2 * n; c++) aug[i][c] /= diag;
      for (let r = 0; r < n; r++) {
        if (r === i) continue;
        const factor = aug[r][i];
        for (let c = 0; c < 2 * n; c++) {
          aug[r][c] -= factor * aug[i][c];
        }
      }
    }
    return aug.map(row => row.slice(n));
  }

  function sumProduct(matrices) {
    if (matrices.length < 1) {
      throw new ExcelError('#ЗНАЧ!', 'СУММПРОИЗВ требует хотя бы один диапазон.');
    }
    const r0 = matrices[0].length;
    const c0 = matrices[0][0].length;
    for (let k = 1; k < matrices.length; k++) {
      if (matrices[k].length !== r0 || matrices[k][0].length !== c0) {
        throw new ExcelError(
          '#ЗНАЧ!',
          `СУММПРОИЗВ: не совпадают размеры диапазонов (${r0}×${c0} и ${matrices[k].length}×${matrices[k][0].length}). Оба диапазона должны быть одинаковой ориентации (оба столбцы или обе строки)!`
        );
      }
    }
    let total = 0;
    for (let r = 0; r < r0; r++) {
      for (let c = 0; c < c0; c++) {
        let prod = 1;
        for (let k = 0; k < matrices.length; k++) {
          prod *= matrices[k][r][c];
        }
        total += prod;
      }
    }
    return total;
  }

  // === ПАРСЕР ФОРМУЛ РУССКОГО EXCEL ===

  function splitTopLevelArgs(argStr) {
    const args = [];
    let current = '';
    let depth = 0;
    for (let i = 0; i < argStr.length; i++) {
      const ch = argStr[i];
      if (ch === '(') depth++;
      else if (ch === ')') depth--;
      else if (ch === ';' && depth === 0) {
        args.push(current.trim());
        current = '';
        continue;
      }
      current += ch;
    }
    if (current.trim() !== '') args.push(current.trim());
    return args;
  }

  function tokenizeFormula(expr) {
    const tokens = [];
    let i = 0;
    const s = expr.trim();
    while (i < s.length) {
      const ch = s[i];
      if (/\s/.test(ch)) { i++; continue; }
      if ('+-*/^();'.includes(ch)) {
        tokens.push({ type: 'op', value: ch });
        i++;
        continue;
      }
      // Number (supports dot or comma as decimal separator when not separating args)
      if (/\d/.test(ch)) {
        let num = '';
        while (i < s.length && /[\d.,]/.test(s[i])) {
          num += s[i] === ',' ? '.' : s[i];
          i++;
        }
        tokens.push({ type: 'num', value: parseFloat(num) });
        continue;
      }
      // Identifiers, functions (Cyrillic + Latin), cell refs & ranges ($A$1:$B$2)
      if (/[A-Za-zА-Яа-яЁё_$]/.test(ch)) {
        let id = '';
        while (i < s.length && /[A-Za-zА-Яа-яЁё0-9_$:]/.test(s[i])) {
          id += s[i];
          i++;
        }
        if (s[i] === '(') {
          tokens.push({ type: 'func', value: id.toUpperCase() });
        } else if (id.includes(':')) {
          tokens.push({ type: 'range', value: id });
        } else if (parseCellRef(id)) {
          tokens.push({ type: 'cell', value: id });
        } else {
          throw new ExcelError('#ИМЯ?', `Неизвестное имя или ссылка: ${id}`);
        }
        continue;
      }
      if (ch === ',') {
        throw new ExcelError(
          '#ОШИБКА',
          'В русском Excel аргументы функций разделяются точкой с запятой «;», а не запятой «,»!'
        );
      }
      throw new ExcelError('#ОШИБКА', `Неожиданный символ «${ch}» в формуле.`);
    }
    return tokens;
  }

  /**
   * Вычисляет формулу Excel. Возвращает:
   * - число (скаляр), или
   * - 2D-массив чисел (матрицу), если формула матричная (МУМНОЖ, МОБР, ТРАНСП).
   * Также собирает метаданные: usedFunctions, referencedCells.
   */
  function evaluateFormula(rawFormula, getCellVal) {
    const trimmed = String(rawFormula || '').trim();
    if (!trimmed.startsWith('=')) {
      const n = Number(trimmed.replace(',', '.'));
      if (trimmed !== '' && !Number.isNaN(n)) {
        return { value: n, isMatrix: false, usedFunctions: [], referencedCells: [] };
      }
      throw new ExcelError('#ОШИБКА', 'Формула в Excel должна начинаться со знака «=».');
    }

    const expr = trimmed.slice(1).trim();
    if (!expr) throw new ExcelError('#ОШИБКА', 'Пустая формула после знака «=».');

    const tokens = tokenizeFormula(expr);
    let pos = 0;
    const usedFunctions = new Set();
    const referencedCells = new Set();

    function peek() { return tokens[pos]; }
    function consume() { return tokens[pos++]; }

    function toScalar(v) {
      if (Array.isArray(v)) {
        if (v.length === 1 && v[0].length === 1) return v[0][0];
        throw new ExcelError('#ЗНАЧ!', 'Нельзя использовать матрицу вместо одного числа в арифметической операции.');
      }
      return v;
    }

    function toMatrix(v) {
      if (Array.isArray(v)) return v;
      return [[v]];
    }

    function parseExpr() {
      let left = parseTerm();
      while (peek() && peek().type === 'op' && (peek().value === '+' || peek().value === '-')) {
        const op = consume().value;
        const right = parseTerm();
        const a = toScalar(left);
        const b = toScalar(right);
        left = op === '+' ? a + b : a - b;
      }
      return left;
    }

    function parseTerm() {
      let left = parsePower();
      while (peek() && peek().type === 'op' && (peek().value === '*' || peek().value === '/')) {
        const op = consume().value;
        const right = parsePower();
        const a = toScalar(left);
        const b = toScalar(right);
        if (op === '/' && Math.abs(b) < 1e-15) {
          throw new ExcelError('#ДЕЛ/0!', 'Деление на ноль.');
        }
        left = op === '*' ? a * b : a / b;
      }
      return left;
    }

    function parsePower() {
      let left = parseUnary();
      while (peek() && peek().type === 'op' && peek().value === '^') {
        consume();
        const right = parseUnary();
        left = Math.pow(toScalar(left), toScalar(right));
      }
      return left;
    }

    function parseUnary() {
      if (peek() && peek().type === 'op' && (peek().value === '+' || peek().value === '-')) {
        const op = consume().value;
        const val = parseUnary();
        return op === '-' ? -toScalar(val) : toScalar(val);
      }
      return parsePrimary();
    }

    function parsePrimary() {
      const tok = peek();
      if (!tok) throw new ExcelError('#ОШИБКА', 'Незавершённое выражение.');

      if (tok.type === 'num') {
        consume();
        return tok.value;
      }
      if (tok.type === 'cell') {
        consume();
        const ref = parseCellRef(tok.value);
        referencedCells.add(ref.key);
        const v = getCellVal(ref.key);
        if (v === '' || v === null || v === undefined) return 0;
        const n = Number(v);
        if (Number.isNaN(n)) throw new ExcelError('#ЗНАЧ!', `В ячейке ${ref.key} не число.`);
        return n;
      }
      if (tok.type === 'range') {
        consume();
        const r = parseRange(tok.value);
        if (!r) throw new ExcelError('#ССЫЛКА!', `Некорректный диапазон: ${tok.value}`);
        r.flat.forEach(k => referencedCells.add(k));
        return rangeToMatrix(r, getCellVal);
      }
      if (tok.type === 'func') {
        const fnName = consume().value;
        usedFunctions.add(fnName);
        if (!peek() || peek().value !== '(') {
          throw new ExcelError('#ОШИБКА', `Ожидалась «(» после функции ${fnName}.`);
        }
        consume(); // '('
        const args = [];
        if (peek() && peek().value !== ')') {
          while (true) {
            args.push(parseExpr());
            if (peek() && peek().value === ';') {
              consume();
            } else {
              break;
            }
          }
        }
        if (!peek() || peek().value !== ')') {
          throw new ExcelError('#ОШИБКА', `Не закрыта скобка у функции ${fnName}.`);
        }
        consume(); // ')'
        return callFunction(fnName, args);
      }
      if (tok.type === 'op' && tok.value === '(') {
        consume();
        const val = parseExpr();
        if (!peek() || peek().value !== ')') {
          throw new ExcelError('#ОШИБКА', 'Не закрыта круглая скобка «)».');
        }
        consume();
        return val;
      }
      throw new ExcelError('#ОШИБКА', `Неожиданный элемент «${tok.value}».`);
    }

    function callFunction(name, args) {
      switch (name) {
        case 'СУММПРОИЗВ':
        case 'SUMPRODUCT':
          return sumProduct(args.map(toMatrix));

        case 'МУМНОЖ':
        case 'MMULT':
          if (args.length !== 2) {
            throw new ExcelError('#ЗНАЧ!', 'МУМНОЖ принимает ровно 2 аргумента (две матрицы через «;»).');
          }
          return matMultiply(toMatrix(args[0]), toMatrix(args[1]));

        case 'МОБР':
        case 'MINVERSE':
          if (args.length !== 1) {
            throw new ExcelError('#ЗНАЧ!', 'МОБР принимает ровно 1 аргумент (квадратную матрицу).');
          }
          return matInverse(toMatrix(args[0]));

        case 'МОПРЕД':
        case 'MDETERM':
          if (args.length !== 1) {
            throw new ExcelError('#ЗНАЧ!', 'МОПРЕД принимает ровно 1 аргумент (квадратную матрицу).');
          }
          return matDet(toMatrix(args[0]));

        case 'ТРАНСП':
        case 'TRANSPOSE':
          if (args.length !== 1) {
            throw new ExcelError('#ЗНАЧ!', 'ТРАНСП принимает ровно 1 аргумент.');
          }
          return matTranspose(toMatrix(args[0]));

        case 'СУММ':
        case 'SUM': {
          let total = 0;
          for (const a of args) {
            if (Array.isArray(a)) {
              for (const row of a) for (const v of row) total += v;
            } else {
              total += a;
            }
          }
          return total;
        }

        default:
          throw new ExcelError('#ИМЯ?', `Функция ${name} не поддерживается в тренажёре.`);
      }
    }

    const result = parseExpr();
    if (pos < tokens.length) {
      throw new ExcelError('#ОШИБКА', `Лишний элемент в конце формулы: «${tokens[pos].value}».`);
    }

    const isMatrix = Array.isArray(result);
    return {
      value: result,
      isMatrix,
      usedFunctions: Array.from(usedFunctions),
      referencedCells: Array.from(referencedCells)
    };
  }

  // === СОЛВЕР ЗЛП / ЦЛП (ДЛЯ РЕАЛЬНОГО ЗАПУСКА «ПОИСКА РЕШЕНИЯ») ===

  /**
   * Решает задачу оптимизации, извлекая линейные коэффициенты напрямую из пользовательских формул!
   * evalWithVars(varArray) -> { obj: number, constraints: Array<{lhs, op, rhs}> }
   */
  function solveOptimization({ numVars, sense, targetVal, evalWithVars, varConstraints, nonNegative }) {
    // 1. Извлекаем аффинные коэффициенты целевой функции и ограничений методом конечных разностей
    // (для линейных функций это абсолютно точно!)
    const zero = Array(numVars).fill(0);
    const base = evalWithVars(zero);

    const objConst = base.obj;
    const objCoeffs = [];
    const linConstraints = base.constraints.map(c => ({
      op: c.op,
      constPart: c.lhs,
      rhs: c.rhs,
      coeffs: []
    }));

    for (let i = 0; i < numVars; i++) {
      const unit = Array(numVars).fill(0);
      unit[i] = 1;
      const ev = evalWithVars(unit);
      objCoeffs.push(ev.obj - objConst);
      for (let k = 0; k < linConstraints.length; k++) {
        linConstraints[k].coeffs.push(ev.constraints[k].lhs - linConstraints[k].constPart);
      }
    }

    // Проверка, что все переменные бинарные или целые
    const isBin = Array(numVars).fill(false);
    const isInt = Array(numVars).fill(false);
    const lb = Array(numVars).fill(nonNegative ? 0 : -50);
    const ub = Array(numVars).fill(Infinity);

    for (const vc of varConstraints) {
      const idx = vc.varIndex;
      if (vc.op === 'бин') {
        isBin[idx] = true;
        isInt[idx] = true;
        lb[idx] = Math.max(lb[idx], 0);
        ub[idx] = Math.min(ub[idx], 1);
      } else if (vc.op === 'цел') {
        isInt[idx] = true;
      } else if (vc.op === '>=') {
        lb[idx] = Math.max(lb[idx], vc.rhs);
      } else if (vc.op === '<=') {
        ub[idx] = Math.min(ub[idx], vc.rhs);
      } else if (vc.op === '=') {
        lb[idx] = vc.rhs;
        ub[idx] = vc.rhs;
      }
    }

    // Оцениваем разумные верхние границы для перебора целых точек, если есть <= ограничения
    const effectiveUb = ub.slice();
    for (let i = 0; i < numVars; i++) {
      if (effectiveUb[i] === Infinity) {
        let bound = 25;
        for (const c of linConstraints) {
          if (c.op === '<=' && c.coeffs[i] > 1e-9 && c.coeffs.every(v => v >= -1e-9)) {
            const b = Math.floor((c.rhs - c.constPart) / c.coeffs[i] + 1e-9);
            if (b >= 0 && b < bound) bound = b;
          }
        }
        effectiveUb[i] = Math.max(bound, 0);
      }
    }

    function checkFeasible(x) {
      for (let i = 0; i < numVars; i++) {
        if (x[i] < lb[i] - 1e-7 || x[i] > ub[i] + 1e-7) return false;
      }
      for (const c of linConstraints) {
        let val = c.constPart;
        for (let i = 0; i < numVars; i++) val += c.coeffs[i] * x[i];
        if (c.op === '<=' && val > c.rhs + 1e-7) return false;
        if (c.op === '>=' && val < c.rhs - 1e-7) return false;
        if (c.op === '=' && Math.abs(val - c.rhs) > 1e-6) return false;
      }
      return true;
    }

    function evalObj(x) {
      let v = objConst;
      for (let i = 0; i < numVars; i++) v += objCoeffs[i] * x[i];
      return v;
    }

    // Если все переменные целые или бинарные — быстрый точный поиск (с отсечением)
    const allInt = isInt.every(Boolean);

    // Если число комбинаций небольшое (<= 250000), делаем точный перебор для целых
    if (allInt) {
      let bestX = null;
      let bestObj = sense === 'max' ? -Infinity : sense === 'min' ? Infinity : Infinity;
      const cur = Array(numVars).fill(0);
      let steps = 0;
      const MAX_STEPS = 350000;

      // Для задач на минимум, где все >=, ограничим перебор максимумом нужной границы
      for (let i = 0; i < numVars; i++) {
        if (ub[i] === Infinity && sense === 'min') {
          let maxNeed = 15;
          for (const c of linConstraints) {
            if (c.op === '>=' && c.coeffs[i] > 1e-9) {
              const need = Math.ceil((c.rhs - c.constPart) / c.coeffs[i]);
              if (need > maxNeed && need <= 30) maxNeed = need;
            }
          }
          effectiveUb[i] = Math.min(maxNeed, 25);
        }
      }

      function dfs(idx) {
        if (steps > MAX_STEPS) return;
        if (idx === numVars) {
          steps++;
          if (!checkFeasible(cur)) return;
          const val = evalObj(cur);
          if (sense === 'max') {
            if (val > bestObj + 1e-9) {
              bestObj = val;
              bestX = cur.slice();
            }
          } else if (sense === 'min') {
            if (val < bestObj - 1e-9) {
              bestObj = val;
              bestX = cur.slice();
            }
          } else {
            const diff = Math.abs(val - (targetVal || 0));
            if (diff < bestObj - 1e-9) {
              bestObj = diff;
              bestX = cur.slice();
            }
          }
          return;
        }
        const lo = Math.max(Math.ceil(lb[idx]), -15);
        const hi = Math.min(Math.floor(effectiveUb[idx]), 25);
        for (let v = lo; v <= hi; v++) {
          cur[idx] = v;
          dfs(idx + 1);
        }
      }

      dfs(0);
      if (!bestX) {
        return { found: false, reason: 'Не найдено ни одного допустимого решения, удовлетворяющего всем ограничениям.' };
      }
      return {
        found: true,
        x: bestX,
        obj: evalObj(bestX)
      };
    }

    // Непрерывный случай (если пользователь забыл поставить `цел` или решает СЛАУ через Поиск решения):
    // Перебираем вершины пересечения гиперплоскостей (работает точно для 2–4 переменных!)
    const planes = [];
    for (const c of linConstraints) {
      planes.push({ coeffs: c.coeffs, rhs: c.rhs - c.constPart });
    }
    for (let i = 0; i < numVars; i++) {
      if (lb[i] > -Infinity) {
        const e = Array(numVars).fill(0); e[i] = 1;
        planes.push({ coeffs: e, rhs: lb[i] });
      }
      if (ub[i] < Infinity) {
        const e = Array(numVars).fill(0); e[i] = 1;
        planes.push({ coeffs: e, rhs: ub[i] });
      }
    }

    let bestX = null;
    let bestScore = sense === 'max' ? -Infinity : Infinity;

    function checkCandidate(x) {
      if (!checkFeasible(x)) return;
      const val = evalObj(x);
      if (sense === 'max') {
        if (val > bestScore + 1e-8) { bestScore = val; bestX = x.slice(); }
      } else if (sense === 'min') {
        if (val < bestScore - 1e-8) { bestScore = val; bestX = x.slice(); }
      } else {
        const diff = Math.abs(val - (targetVal || 0));
        if (diff < bestScore - 1e-8) { bestScore = diff; bestX = x.slice(); }
      }
    }

    // Генерация всех сочетаний по numVars плоскостей
    function comb(start, chosen) {
      if (chosen.length === numVars) {
        const M = chosen.map(p => p.coeffs);
        const b = chosen.map(p => [p.rhs]);
        try {
          const det = matDet(M);
          if (Math.abs(det) < 1e-10) return;
          const inv = matInverse(M);
          const sol = matMultiply(inv, b).map(r => r[0]);
          checkCandidate(sol);
        } catch (_) {}
        return;
      }
      for (let i = start; i < planes.length; i++) {
        chosen.push(planes[i]);
        comb(i + 1, chosen);
        chosen.pop();
      }
    }

    comb(0, []);

    if (!bestX) {
      return { found: false, reason: 'Область допустимых решений пуста (или задача не ограничена). Проверьте знаки ограничений!' };
    }

    // Проверка на неограниченность сверху при max (если есть направление роста без ограничений)
    if (sense === 'max') {
      const testBig = bestX.map((v, i) => v + (objCoeffs[i] > 0 ? 1000 : 0));
      if (checkFeasible(testBig) && evalObj(testBig) > evalObj(bestX) + 1) {
        return { found: false, reason: 'Целевая функция не ограничена сверху (уходит в +∞). Скорее всего, перепутаны знаки ограничений (нужно «<=» вместо «>=»).' };
      }
    }

    return {
      found: true,
      x: bestX.map(v => Math.abs(v - Math.round(v)) < 1e-6 ? Math.round(v) : Number(v.toFixed(3))),
      obj: Number(evalObj(bestX).toFixed(3))
    };
  }

  // === БАНК ЗАДАЧ ЗЛП (МОДУЛЬ 1) ===

  const LP_TASKS = [
    {
      id: 'feed-photo4',
      badge: 'Фото 4 (ваш пример)',
      difficulty: 'Базовый',
      title: 'Задача о кормах (минимизация стоимости)',
      story: 'Нужно составить рацион из Корма 1 (x1) и Корма 2 (x2) так, чтобы получить не менее необходимого количества каждого из 3 питательных веществ, при этом минимизировать общую стоимость закупки.',
      sense: 'min',
      constraintOp: '>=',
      varType: 'цел',
      varLabels: ['x1', 'x2'],
      varCells: ['B10', 'B11'],
      objCell: 'B12',
      objCoeffsRange: 'C7:D7',
      matrixRange: 'C4:D6',
      lhsCells: ['A15', 'A16', 'A17'],
      rhsCells: ['C15', 'C16', 'C17'],
      rhsValues: [9, 8, 12],
      expectedX: [2, 3],
      expectedF: 26,
      matrixOrientation: 'direct', // (3x2)*(2x1) = (3x1)
      sumproductWarning: 'Внимание! В этой таблице переменные стоят столбцом (B10:B11), а коэффициенты — строками (C4:D4 и C7:D7). Поэтому СУММПРОИЗВ без ТРАНСП выдаст #ЗНАЧ! Используйте обычные формулы (=B10*C7+B11*D7) и матричный МУМНОЖ!',
      hints: {
        normal: {
          obj: 'Умножьте количество каждого корма (B10, B11) на его стоимость (C7, D7) и сложите: =B10*C7+B11*D7',
          lhs: 'В A15 умножьте B10 на C4 и B11 на D4: =B10*C4+B11*D4. Аналогично для A16 (строка 5) и A17 (строка 6).',
          solver: 'Целевая: $B$12 → Минимум. Переменные: $B$10:$B$11. Ограничения: $A$15:$A$17 >= $C$15:$C$17 и $B$10:$B$11 = цел.'
        },
        matrix: {
          obj: 'Строка цен C7:D7 (1×2) × столбец переменных B10:B11 (2×1): =МУМНОЖ(C7:D7;B10:B11) и Ctrl+Shift+Enter.',
          lhs: 'Выделите ВСЕ 3 ячейки A15:A17, введите =МУМНОЖ(C4:D6;B10:B11) и нажмите Ctrl+Shift+Enter!',
          solver: 'Целевая: $B$12 → Минимум. Переменные: $B$10:$B$11. Ограничения: $A$15:$A$17 >= $C$15:$C$17 и $B$10:$B$11 = цел.'
        }
      },
      // Сетка листа (1-based rows 1..17, cols A..D)
      cols: 4,
      rows: 17,
      staticCells: {
        A1: { text: 'Исходные данные', style: 'title' },
        A3: { text: 'Наименование', style: 'th' },
        B3: { text: 'Необходимо', style: 'th' },
        C3: { text: 'Корм 1', style: 'th' },
        D3: { text: 'Корм 2', style: 'th' },
        A4: { text: 'Вещество 1', style: 'td-label' }, B4: { value: 9, style: 'td-num' }, C4: { value: 3, style: 'td-num' }, D4: { value: 1, style: 'td-num' },
        A5: { text: 'Вещество 2', style: 'td-label' }, B5: { value: 8, style: 'td-num' }, C5: { value: 1, style: 'td-num' }, D5: { value: 2, style: 'td-num' },
        A6: { text: 'Вещество 3', style: 'td-label' }, B6: { value: 12, style: 'td-num' }, C6: { value: 1, style: 'td-num' }, D6: { value: 6, style: 'td-num' },
        A7: { text: 'Стоимость, у.е./ед.', style: 'td-bold' }, C7: { value: 4, style: 'td-num-bold' }, D7: { value: 6, style: 'td-num-bold' },
        A9: { text: 'Переменные величины', style: 'section' },
        A10: { text: 'x1 (Корм 1)', style: 'td-label' },
        A11: { text: 'x2 (Корм 2)', style: 'td-label' },
        A12: { text: 'F (стоимость)', style: 'td-bold' },
        C12: { text: 'min', style: 'sense-tag' },
        A14: { text: 'Ограничения', style: 'section' },
        B15: { text: '>=', style: 'op-cell' }, C15: { value: 9, style: 'td-num' },
        B16: { text: '>=', style: 'op-cell' }, C16: { value: 8, style: 'td-num' },
        B17: { text: '>=', style: 'op-cell' }, C17: { value: 12, style: 'td-num' }
      }
    },

    {
      id: 'invest-photo1',
      badge: 'Фото 1 (ваш пример)',
      difficulty: 'Средний',
      title: 'Выбор инвестиционных проектов по годам',
      story: 'У компании есть 4 варианта инвестиций с известной чистой прибылью и затратами на 5 лет вперёд. Нужно выбрать проекты (x1..x4 — 0 или 1), чтобы максимизировать чистую прибыль и каждый год уложиться в имеющиеся средства.',
      sense: 'max',
      constraintOp: '<=',
      varType: 'бин',
      allowIntAlternative: true, // на фото 3 ставили цел >= 0, и ответ тоже (1,1,1,0)
      varLabels: ['X1', 'X2', 'X3', 'X4'],
      varCells: ['B11', 'B12', 'B13', 'B14'],
      objCell: 'B9',
      objCoeffsRange: 'B3:B6',
      matrixRange: 'C3:G6',
      lhsCells: ['A16', 'A17', 'A18', 'A19', 'A20'],
      rhsCells: ['C16', 'C17', 'C18', 'C19', 'C20'],
      rhsValues: [500, 450, 700, 400, 300],
      expectedX: [1, 1, 1, 0],
      expectedF: 1960,
      matrixOrientation: 'transposed-cols', // C3:G6 is 4x5, B11:B14 is 4x1 -> ТРАНСП(C3:G6) * B11:B14 = 5x1!
      sumproductWarning: 'Здесь переменные B11:B14 и столбцы таблицы B3:B6, C3:C6... стоят одинаково (вертикально) — идеально для =СУММПРОИЗВ($B$11:$B$14;C3:C6)! А для матричного МУМНОЖ в столбец A16:A20 нужно транспонировать матрицу затрат: =МУМНОЖ(ТРАНСП(C3:G6);B11:B14).',
      hints: {
        normal: {
          obj: 'В B9 используйте СУММПРОИЗВ (или умножение вручную): =СУММПРОИЗВ(B11:B14;B3:B6)',
          lhs: 'В A16 (Год 1): =СУММПРОИЗВ($B$11:$B$14;C3:C6). В A17 — столбец D3:D6, в A18 — E3:E6, в A19 — F3:F6, в A20 — G3:G6.',
          solver: 'Целевая: $B$9 → Максимум. Переменные: $B$11:$B$14. Ограничения: $A$16:$A$20 <= $C$16:$C$20 и $B$11:$B$14 = бин (или цел).'
        },
        matrix: {
          obj: 'В B9 нужно умножить (1×4) на (4×1): =МУМНОЖ(ТРАНСП(B3:B6);B11:B14) и Ctrl+Shift+Enter.',
          lhs: 'Выделите A16:A20 (5×1). Так как C3:G6 имеет размер 4×5, поверните её через ТРАНСП (5×4): =МУМНОЖ(ТРАНСП(C3:G6);B11:B14) и Ctrl+Shift+Enter!',
          solver: 'Целевая: $B$9 → Максимум. Переменные: $B$11:$B$14. Ограничения: $A$16:$A$20 <= $C$16:$C$20 и $B$11:$B$14 = бин (или цел).'
        }
      },
      cols: 7,
      rows: 20,
      staticCells: {
        A2: { text: 'Варианты', style: 'th' },
        B2: { text: 'Чистая прибыль', style: 'th' },
        C1: { text: 'Вложения по годам →', style: 'title' },
        C2: { text: 'Год 1', style: 'th' }, D2: { text: 'Год 2', style: 'th' }, E2: { text: 'Год 3', style: 'th' }, F2: { text: 'Год 4', style: 'th' }, G2: { text: 'Год 5', style: 'th' },
        A3: { text: 'Расширение в стране А', style: 'td-label' }, B3: { value: 420, style: 'td-num-bold' }, C3: { value: 100, style: 'td-num' }, D3: { value: 50, style: 'td-num' }, E3: { value: 200, style: 'td-num' }, F3: { value: 100, style: 'td-num' }, G3: { value: 0, style: 'td-num' },
        A4: { text: 'Расширение мощностей', style: 'td-label' }, B4: { value: 720, style: 'td-num-bold' }, C4: { value: 300, style: 'td-num' }, D4: { value: 200, style: 'td-num' }, E4: { value: 100, style: 'td-num' }, F4: { value: 100, style: 'td-num' }, G4: { value: 100, style: 'td-num' },
        A5: { text: 'Открытие в стране Б', style: 'td-label' }, B5: { value: 820, style: 'td-num-bold' }, C5: { value: 100, style: 'td-num' }, D5: { value: 200, style: 'td-num' }, E5: { value: 270, style: 'td-num' }, F5: { value: 200, style: 'td-num' }, G5: { value: 100, style: 'td-num' },
        A6: { text: 'Расширение в стране Б', style: 'td-label' }, B6: { value: 1050, style: 'td-num-bold' }, C6: { value: 200, style: 'td-num' }, D6: { value: 100, style: 'td-num' }, E6: { value: 400, style: 'td-num' }, F6: { value: 200, style: 'td-num' }, G6: { value: 200, style: 'td-num' },
        A7: { text: 'ЕСТЬ СРЕДСТВ', style: 'td-bold' }, C7: { value: 500, style: 'td-num-bold' }, D7: { value: 450, style: 'td-num-bold' }, E7: { value: 700, style: 'td-num-bold' }, F7: { value: 400, style: 'td-num-bold' }, G7: { value: 300, style: 'td-num-bold' },
        A9: { text: 'F (прибыль)', style: 'td-bold' }, C9: { text: 'max', style: 'sense-tag' },
        A11: { text: 'X1', style: 'td-label' },
        A12: { text: 'X2', style: 'td-label' },
        A13: { text: 'X3', style: 'td-label' },
        A14: { text: 'X4', style: 'td-label' },
        A15: { text: 'Ограничения (Годы 1–5)', style: 'section' },
        B16: { text: '<=', style: 'op-cell' }, C16: { value: 500, style: 'td-num' }, D16: { text: 'Год 1', style: 'muted' },
        B17: { text: '<=', style: 'op-cell' }, C17: { value: 450, style: 'td-num' }, D17: { text: 'Год 2', style: 'muted' },
        B18: { text: '<=', style: 'op-cell' }, C18: { value: 700, style: 'td-num' }, D18: { text: 'Год 3', style: 'muted' },
        B19: { text: '<=', style: 'op-cell' }, C19: { value: 400, style: 'td-num' }, D19: { text: 'Год 4', style: 'muted' },
        B20: { text: '<=', style: 'op-cell' }, C20: { value: 300, style: 'td-num' }, D20: { text: 'Год 5', style: 'muted' }
      }
    },

    {
      id: 'furniture-max',
      badge: 'Тренировка №1',
      difficulty: 'Базовый',
      title: 'Производство столов и стульев (максимизация)',
      story: 'Цех изготавливает Столы (x1) и Стулья (x2). Известен расход трёх ресурсов (Дерево, Работа, Лак) и их запас на складе. Нужно найти план выпуска для получения максимальной прибыли.',
      sense: 'max',
      constraintOp: '<=',
      varType: 'цел',
      varLabels: ['x1', 'x2'],
      varCells: ['B10', 'B11'],
      objCell: 'B12',
      objCoeffsRange: 'C7:D7',
      matrixRange: 'C4:D6',
      lhsCells: ['A15', 'A16', 'A17'],
      rhsCells: ['C15', 'C16', 'C17'],
      rhsValues: [18, 16, 18],
      expectedX: [5, 3],
      expectedF: 37,
      matrixOrientation: 'direct',
      sumproductWarning: 'Таблица устроена как на фото 4: матрица C4:D6 имеет размер 3×2, переменные B10:B11 — 2×1. Идеально для МУМНОЖ(C4:D6;B10:B11) и обычных формул!',
      hints: {
        normal: {
          obj: 'Прибыль = 5*x1 + 4*x2 → в B12 напишите: =B10*C7+B11*D7',
          lhs: 'В A15: =B10*C4+B11*D4; в A16: =B10*C5+B11*D5; в A17: =B10*C6+B11*D6.',
          solver: 'Целевая: $B$12 → Максимум. Переменные: $B$10:$B$11. Ограничения: $A$15:$A$17 <= $C$15:$C$17 и $B$10:$B$11 = цел.'
        },
        matrix: {
          obj: 'В B12: =МУМНОЖ(C7:D7;B10:B11) → Ctrl+Shift+Enter.',
          lhs: 'Выделите A15:A17, введите =МУМНОЖ(C4:D6;B10:B11) и нажмите Ctrl+Shift+Enter.',
          solver: 'Целевая: $B$12 → Максимум. Переменные: $B$10:$B$11. Ограничения: $A$15:$A$17 <= $C$15:$C$17 и $B$10:$B$11 = цел.'
        }
      },
      cols: 4,
      rows: 17,
      staticCells: {
        A1: { text: 'План производства', style: 'title' },
        A3: { text: 'Ресурс', style: 'th' }, B3: { text: 'Запас', style: 'th' }, C3: { text: 'Стол', style: 'th' }, D3: { text: 'Стул', style: 'th' },
        A4: { text: 'Дерево', style: 'td-label' }, B4: { value: 18, style: 'td-num' }, C4: { value: 3, style: 'td-num' }, D4: { value: 1, style: 'td-num' },
        A5: { text: 'Работа', style: 'td-label' }, B5: { value: 16, style: 'td-num' }, C5: { value: 2, style: 'td-num' }, D5: { value: 2, style: 'td-num' },
        A6: { text: 'Лак', style: 'td-label' }, B6: { value: 18, style: 'td-num' }, C6: { value: 1, style: 'td-num' }, D6: { value: 3, style: 'td-num' },
        A7: { text: 'Прибыль, у.е./шт.', style: 'td-bold' }, C7: { value: 5, style: 'td-num-bold' }, D7: { value: 4, style: 'td-num-bold' },
        A9: { text: 'Переменные величины', style: 'section' },
        A10: { text: 'x1 (Столы)', style: 'td-label' },
        A11: { text: 'x2 (Стулья)', style: 'td-label' },
        A12: { text: 'F (прибыль)', style: 'td-bold' }, C12: { text: 'max', style: 'sense-tag' },
        A14: { text: 'Ограничения', style: 'section' },
        B15: { text: '<=', style: 'op-cell' }, C15: { value: 18, style: 'td-num' },
        B16: { text: '<=', style: 'op-cell' }, C16: { value: 16, style: 'td-num' },
        B17: { text: '<=', style: 'op-cell' }, C17: { value: 18, style: 'td-num' }
      }
    },

    {
      id: 'servers-min',
      badge: 'Тренировка №2',
      difficulty: 'Средний',
      title: 'Закупка серверов (3 переменные, минимум затрат)',
      story: 'Дата-центру нужно купить серверы трёх типов (x1, x2, x3), чтобы обеспечить не менее 24 ядер CPU, 32 ГБ RAM и 20 ТБ диска при минимальной стоимости.',
      sense: 'min',
      constraintOp: '>=',
      varType: 'цел',
      varLabels: ['x1', 'x2', 'x3'],
      varCells: ['B10', 'B11', 'B12'],
      objCell: 'B13',
      objCoeffsRange: 'C7:E7',
      matrixRange: 'C4:E6',
      lhsCells: ['A16', 'A17', 'A18'],
      rhsCells: ['C16', 'C17', 'C18'],
      rhsValues: [24, 32, 20],
      expectedX: [1, 2, 2], // Проверим! Снизу перепроверим реальным солвером при инициализации
      expectedF: 36,
      matrixOrientation: 'direct',
      sumproductWarning: 'Здесь 3 переменные (B10:B12 — 3×1) и матрица 3×3 (C4:E6). Заметили, насколько матричный МУМНОЖ(C4:E6;B10:B12) быстрее ручного ввода?',
      hints: {
        normal: {
          obj: 'В B13: =B10*C7+B11*D7+B12*E7',
          lhs: 'В A16: =B10*C4+B11*D4+B12*E4 (и аналогично для строк 5 и 6 в A17 и A18).',
          solver: 'Целевая: $B$13 → Минимум. Переменные: $B$10:$B$12. Ограничения: $A$16:$A$18 >= $C$16:$C$18 и $B$10:$B$12 = цел.'
        },
        matrix: {
          obj: 'В B13: =МУМНОЖ(C7:E7;B10:B12) → Ctrl+Shift+Enter.',
          lhs: 'Выделите A16:A18 (3×1) → =МУМНОЖ(C4:E6;B10:B12) → Ctrl+Shift+Enter.',
          solver: 'Целевая: $B$13 → Минимум. Переменные: $B$10:$B$12. Ограничения: $A$16:$A$18 >= $C$16:$C$18 и $B$10:$B$12 = цел.'
        }
      },
      cols: 5,
      rows: 18,
      staticCells: {
        A1: { text: 'Закупка серверов', style: 'title' },
        A3: { text: 'Параметр', style: 'th' }, B3: { text: 'Минимум', style: 'th' }, C3: { text: 'Сервер A', style: 'th' }, D3: { text: 'Сервер B', style: 'th' }, E3: { text: 'Сервер C', style: 'th' },
        A4: { text: 'Ядра CPU', style: 'td-label' }, B4: { value: 24, style: 'td-num' }, C4: { value: 8, style: 'td-num' }, D4: { value: 4, style: 'td-num' }, E4: { value: 4, style: 'td-num' },
        A5: { text: 'Память RAM', style: 'td-label' }, B5: { value: 32, style: 'td-num' }, C5: { value: 4, style: 'td-num' }, D5: { value: 10, style: 'td-num' }, E5: { value: 4, style: 'td-num' },
        A6: { text: 'Диск, ТБ', style: 'td-label' }, B6: { value: 20, style: 'td-num' }, C6: { value: 2, style: 'td-num' }, D6: { value: 4, style: 'td-num' }, E6: { value: 6, style: 'td-num' },
        A7: { text: 'Цена, тыс. у.е.', style: 'td-bold' }, C7: { value: 10, style: 'td-num-bold' }, D7: { value: 8, style: 'td-num-bold' }, E7: { value: 5, style: 'td-num-bold' },
        A9: { text: 'Переменные величины', style: 'section' },
        A10: { text: 'x1 (Сервер A)', style: 'td-label' },
        A11: { text: 'x2 (Сервер B)', style: 'td-label' },
        A12: { text: 'x3 (Сервер C)', style: 'td-label' },
        A13: { text: 'F (затраты)', style: 'td-bold' }, C13: { text: 'min', style: 'sense-tag' },
        A15: { text: 'Ограничения', style: 'section' },
        B16: { text: '>=', style: 'op-cell' }, C16: { value: 24, style: 'td-num' },
        B17: { text: '>=', style: 'op-cell' }, C17: { value: 32, style: 'td-num' },
        B18: { text: '>=', style: 'op-cell' }, C18: { value: 20, style: 'td-num' }
      }
    }
  ];

  // Автоматическая точная верификация ожидаемого ответа для servers-min и всех задач банка
  (function verifyBankTasks() {
    for (const task of LP_TASKS) {
      if (task.id === 'servers-min') {
        const A = [[8, 4, 4], [4, 10, 4], [2, 4, 6]];
        const c = [10, 8, 5];
        const b = [24, 32, 20];
        const res = solveOptimization({
          numVars: 3,
          sense: 'min',
          nonNegative: true,
          varConstraints: [
            { varIndex: 0, op: 'цел' }, { varIndex: 1, op: 'цел' }, { varIndex: 2, op: 'цел' }
          ],
          evalWithVars: x => ({
            obj: c[0] * x[0] + c[1] * x[1] + c[2] * x[2],
            constraints: A.map((row, idx) => ({
              lhs: row[0] * x[0] + row[1] * x[1] + row[2] * x[2],
              op: '>=',
              rhs: b[idx]
            }))
          })
        });
        if (res.found) {
          task.expectedX = res.x;
          task.expectedF = res.obj;
        }
      }
    }
  })();

  // === ГЕНЕРАТОР СЛУЧАЙНЫХ ЗАДАЧ ЗЛП ===

  function randInt(min, max) {
    return Math.floor(Math.random() * (max - min + 1)) + min;
  }

  function generateRandomLPTask() {
    const isMax = Math.random() < 0.5;
    const sense = isMax ? 'max' : 'min';
    const op = isMax ? '<=' : '>=';

    // Генерируем матрицу 3x2 с хорошими коэффициентами и гарантированным интересным целым оптимумом
    let A, c, b, sol;
    for (let attempt = 0; attempt < 60; attempt++) {
      A = [
        [randInt(2, 5), randInt(1, 3)],
        [randInt(1, 3), randInt(2, 5)],
        [randInt(1, 4), randInt(1, 4)]
      ];
      c = [randInt(3, 9), randInt(3, 9)];
      const tx1 = randInt(2, 5);
      const tx2 = randInt(2, 5);
      if (isMax) {
        b = [
          A[0][0] * tx1 + A[0][1] * tx2,
          A[1][0] * tx1 + A[1][1] * tx2,
          A[2][0] * tx1 + A[2][1] * tx2 + randInt(2, 6)
        ];
      } else {
        b = [
          A[0][0] * tx1 + A[0][1] * tx2,
          A[1][0] * tx1 + A[1][1] * tx2,
          Math.max(4, A[2][0] * tx1 + A[2][1] * tx2 - randInt(2, 6))
        ];
      }
      sol = solveOptimization({
        numVars: 2,
        sense,
        nonNegative: true,
        varConstraints: [{ varIndex: 0, op: 'цел' }, { varIndex: 1, op: 'цел' }],
        evalWithVars: x => ({
          obj: c[0] * x[0] + c[1] * x[1],
          constraints: A.map((row, idx) => ({
            lhs: row[0] * x[0] + row[1] * x[1],
            op,
            rhs: b[idx]
          }))
        })
      });
      if (sol.found && sol.x[0] >= 1 && sol.x[1] >= 1) break;
    }

    const theme = isMax
      ? {
          title: 'Сгенерированная задача: План выпуска продукции',
          story: 'Фабрика выпускает Изделие 1 (x1) и Изделие 2 (x2). Нужно максимизировать прибыль, не превысив запас каждого из трёх ресурсов.',
          headA: 'Ресурс', headB: 'Запас', colC: 'Изделие 1', colD: 'Изделие 2',
          rows: ['Сырьё А', 'Сырьё Б', 'Станки, ч'],
          objRow: 'Прибыль, у.е.', objLabel: 'F (прибыль)',
          x1Label: 'x1 (Изд. 1)', x2Label: 'x2 (Изд. 2)'
        }
      : {
          title: 'Сгенерированная задача: Оптимальная смесь',
          story: 'Нужно составить смесь из Компонента 1 (x1) и Компонента 2 (x2), чтобы выполнить нормы по 3 показателям при минимальной стоимости.',
          headA: 'Показатель', headB: 'Необходимо', colC: 'Комп. 1', colD: 'Комп. 2',
          rows: ['Элемент 1', 'Элемент 2', 'Элемент 3'],
          objRow: 'Цена, у.е.', objLabel: 'F (стоимость)',
          x1Label: 'x1 (Комп. 1)', x2Label: 'x2 (Комп. 2)'
        };

    return {
      id: `gen-${Date.now()}`,
      badge: 'Генератор',
      difficulty: 'Случайная',
      title: theme.title,
      story: theme.story,
      sense,
      constraintOp: op,
      varType: 'цел',
      varLabels: ['x1', 'x2'],
      varCells: ['B10', 'B11'],
      objCell: 'B12',
      objCoeffsRange: 'C7:D7',
      matrixRange: 'C4:D6',
      lhsCells: ['A15', 'A16', 'A17'],
      rhsCells: ['C15', 'C16', 'C17'],
      rhsValues: b,
      expectedX: sol.x,
      expectedF: sol.obj,
      matrixOrientation: 'direct',
      sumproductWarning: 'Тренируйтесь решать эту задачу обоими способами: обычными формулами и через МУМНОЖ + Ctrl+Shift+Enter!',
      hints: {
        normal: {
          obj: 'В B12: =B10*C7+B11*D7',
          lhs: 'В A15: =B10*C4+B11*D4; в A16: =B10*C5+B11*D5; в A17: =B10*C6+B11*D6.',
          solver: `Целевая: $B$12 → ${isMax ? 'Максимум' : 'Минимум'}. Переменные: $B$10:$B$11. Ограничения: $A$15:$A$17 ${op} $C$15:$C$17 и $B$10:$B$11 = цел.`
        },
        matrix: {
          obj: 'В B12: =МУМНОЖ(C7:D7;B10:B11) → Ctrl+Shift+Enter.',
          lhs: 'Выделите A15:A17 → =МУМНОЖ(C4:D6;B10:B11) → Ctrl+Shift+Enter.',
          solver: `Целевая: $B$12 → ${isMax ? 'Максимум' : 'Минимум'}. Переменные: $B$10:$B$11. Ограничения: $A$15:$A$17 ${op} $C$15:$C$17 и $B$10:$B$11 = цел.`
        }
      },
      cols: 4,
      rows: 17,
      staticCells: {
        A1: { text: 'Исходные данные', style: 'title' },
        A3: { text: theme.headA, style: 'th' }, B3: { text: theme.headB, style: 'th' }, C3: { text: theme.colC, style: 'th' }, D3: { text: theme.colD, style: 'th' },
        A4: { text: theme.rows[0], style: 'td-label' }, B4: { value: b[0], style: 'td-num' }, C4: { value: A[0][0], style: 'td-num' }, D4: { value: A[0][1], style: 'td-num' },
        A5: { text: theme.rows[1], style: 'td-label' }, B5: { value: b[1], style: 'td-num' }, C5: { value: A[1][0], style: 'td-num' }, D5: { value: A[1][1], style: 'td-num' },
        A6: { text: theme.rows[2], style: 'td-label' }, B6: { value: b[2], style: 'td-num' }, C6: { value: A[2][0], style: 'td-num' }, D6: { value: A[2][1], style: 'td-num' },
        A7: { text: theme.objRow, style: 'td-bold' }, C7: { value: c[0], style: 'td-num-bold' }, D7: { value: c[1], style: 'td-num-bold' },
        A9: { text: 'Переменные величины', style: 'section' },
        A10: { text: theme.x1Label, style: 'td-label' },
        A11: { text: theme.x2Label, style: 'td-label' },
        A12: { text: theme.objLabel, style: 'td-bold' }, C12: { text: sense, style: 'sense-tag' },
        A14: { text: 'Ограничения', style: 'section' },
        B15: { text: op, style: 'op-cell' }, C15: { value: b[0], style: 'td-num' },
        B16: { text: op, style: 'op-cell' }, C16: { value: b[1], style: 'td-num' },
        B17: { text: op, style: 'op-cell' }, C17: { value: b[2], style: 'td-num' }
      }
    };
  }

  // === БАНК ЗАДАЧ СЛАУ (МОДУЛЬ 2: МАТРИЦЫ AX = B) ===

  function generateSlaeTask(size = 3) {
    let A, xTrue, det;
    for (let tries = 0; tries < 100; tries++) {
      A = Array.from({ length: size }, () =>
        Array.from({ length: size }, () => randInt(-3, 5))
      );
      det = Math.round(matDet(A));
      if (Math.abs(det) >= 2 && Math.abs(det) <= 20) {
        xTrue = Array.from({ length: size }, () => randInt(-3, 5));
        if (xTrue.some(v => v !== 0)) break;
      }
    }
    const B = A.map(row => row.reduce((acc, v, j) => acc + v * xTrue[j], 0));
    const invA = matInverse(A);
    const dets = [];
    for (let col = 0; col < size; col++) {
      const Mi = A.map((row, r) => row.map((v, c) => (c === col ? B[r] : v)));
      dets.push(Math.round(matDet(Mi)));
    }
    return { size, A, B, xTrue, det, invA, dets };
  }

  const PRESET_SLAE = [
    (() => {
      const A = [[2, 3], [4, -1]];
      const xTrue = [2, 1];
      const B = [7, 7];
      return {
        id: 'slae-2x2',
        title: 'СЛАУ 2×2 (разминка)',
        size: 2, A, B, xTrue,
        det: -14,
        invA: matInverse(A),
        dets: [-28, -14]
      };
    })(),
    (() => {
      const A = [[2, 1, -1], [1, 3, 2], [3, -1, 1]];
      const xTrue = [1, 2, -1];
      const B = [5, 5, 0];
      return {
        id: 'slae-3x3-classic',
        title: 'СЛАУ 3×3 (типовая для контрольной)',
        size: 3, A, B, xTrue,
        det: Math.round(matDet(A)),
        invA: matInverse(A),
        dets: [0, 1, 2].map(col =>
          Math.round(matDet(A.map((row, r) => row.map((v, c) => (c === col ? B[r] : v)))))
        )
      };
    })()
  ];

  // === БЛИЦ-ТЕСТ (МОДУЛЬ 3) ===

  const QUIZ_QUESTIONS = [
    {
      q: 'Какую комбинацию клавиш нужно нажать в Excel 2016/2019 после ввода матричной формулы =МУМНОЖ(...) или =МОБР(...) на диапазон ячеек?',
      options: ['Просто Enter', 'Ctrl + Shift + Enter', 'Alt + Enter', 'Ctrl + Alt + Delete'],
      correct: 1,
      explain: 'В Excel 2016/2019 матричные формулы вводятся строго через Ctrl + Shift + Enter — вокруг формулы появятся фигурные скобки {=...}. Если нажать обычный Enter, заполнится только одна ячейка или выйдет #ЗНАЧ!'
    },
    {
      q: 'В таблице (как на вашем фото 4) переменные x1, x2 лежат в столбце B10:B11 (2×1), а цены кормов — в строке C7:D7 (1×2). Что произойдёт, если написать =СУММПРОИЗВ(B10:B11;C7:D7)?',
      options: [
        'Посчитает всё верно',
        'Выдаст ошибку #ЗНАЧ!, потому что один диапазон вертикальный, а другой горизонтальный',
        'Вернёт 0',
        'Автоматически транспонирует строку'
      ],
      correct: 1,
      explain: 'СУММПРОИЗВ требует абсолютно одинаковых размеров и ориентации диапазонов (оба столбцы или обе строки). Для умножения строки (1×2) на столбец (2×1) используйте =МУМНОЖ(C7:D7;B10:B11) или ручную формулу =B10*C7+B11*D7.'
    },
    {
      q: 'Какой размер матрицы получится при умножении =МУМНОЖ(A; B), если A имеет размер 3×2, а B — 2×1?',
      options: ['2×2', '3×1', '1×3', 'Ошибка #ЗНАЧ!'],
      correct: 1,
      explain: 'Правило умножения матриц: (m × k) · (k × n) = (m × n). Здесь внутренние размеры совпадают (2 = 2), значит результат будет размером 3×1 (3 строки, 1 столбец).'
    },
    {
      q: 'В задаче «необходимо обеспечить не менее 9 единиц витамина А» какой знак ограничения нужно выбрать в окне «Поиск решения»?',
      options: ['<=', '>=', '=', 'цел'],
      correct: 1,
      explain: 'Фразы «не менее», «необходимо», «минимум», «хотя бы» всегда соответствуют знаку >= (больше или равно).'
    },
    {
      q: 'В задаче «у компании есть 500 млн средств на 1-й год» какой знак ограничения нужно выбрать в «Поиске решения»?',
      options: ['<=', '>=', '=', 'бин'],
      correct: 0,
      explain: 'Фразы «есть средств», «запас ресурсов», «не более», «лимит бюджета» всегда соответствуют знаку <= (меньше или равно).'
    },
    {
      q: 'Как правильно записать ограничение для переменных X1..X4 в задаче выбора инвестпроектов (каждый проект можно либо взять один раз, либо не брать)?',
      options: ['$B$11:$B$14 = бин (двоичное)', '$B$11:$B$14 <= 10', '$B$11:$B$14 = 1', 'Никаких ограничений не нужно'],
      correct: 0,
      explain: 'Ограничение «бин» (двоичное) разрешает переменным принимать только значения 0 (не брать проект) или 1 (взять проект). Если поставить только «цел», в некоторых задачах Excel может взять один проект 2 или 3 раза!'
    },
    {
      q: 'Какая функция Excel находит обратную матрицу A⁻¹ для решения СЛАУ матричным способом?',
      options: ['=МУМНОЖ(...)', '=МОПРЕД(...)', '=МОБР(...)', '=ТРАНСП(...)'],
      correct: 2,
      explain: 'МОБР (Матрица ОБРатная) вычисляет A⁻¹. После этого ответ находят умножением X = A⁻¹ · B через =МУМНОЖ(обратная_матрица; столбец_B).'
    },
    {
      q: 'Для чего в русском Excel нужна функция =МОПРЕД(A1:C3)?',
      options: [
        'Находит обратную матрицу',
        'Умножает две матрицы',
        'Вычисляет определитель квадратной матрицы (нужен для метода Крамера)',
        'Находит среднее значение'
      ],
      correct: 2,
      explain: 'МОПРЕД (Матрица ОПРЕДелитель) считает детерминант Δ. В методе Крамера вы считаете главный Δ и вспомогательные Δ1, Δ2, Δ3 (подставляя столбец B вместо каждого столбца матрицы A), затем x_i = Δ_i / Δ.'
    },
    {
      q: 'Если на вкладке «Данные» в Excel нет кнопки «Поиск решения», как её включить?',
      options: [
        'Переустановить Windows',
        'Файл → Параметры → Надстройки → Надстройки Excel → Перейти → галочка «Поиск решения»',
        'Вставка → Диаграммы → Поиск решения',
        'Формулы → Автосумма'
      ],
      correct: 1,
      explain: '«Поиск решения» — это встроенная надстройка Excel, которая по умолчанию часто выключена на учебных компьютерах. Включается за 10 секунд через Файл → Параметры → Надстройки.'
    },
    {
      q: 'Какой разделитель аргументов используется внутри функций в русском Excel (например, в СУММПРОИЗВ и МУМНОЖ)?',
      options: ['Запятая (,)', 'Точка с запятой (;)', 'Двоеточие (:)', 'Пробел'],
      correct: 1,
      explain: 'В русском Excel запятая используется для дробной части числа (например, 2,5), поэтому аргументы функций разделяются точкой с запятой (;), а двоеточие (:) задаёт диапазон ячеек.'
    },
    {
      q: 'Если на листе Excel в столбце B между левой и правой частью ограничения написать текст «<=», а в окне «Поиск решения» случайно поставить «>=», на что посмотрит Excel?',
      options: [
        'На текст в столбце B',
        'Только на знак внутри окна «Поиск решения»',
        'Выдаст ошибку о противоречии',
        'Возьмёт знак равенства «=»'
      ],
      correct: 1,
      explain: 'Знаки <= и >= в ячейках таблицы на листе — это чисто визуальная подсказка для человека. Программа ориентируется ТОЛЬКО на то, что вы добавили в список ограничений внутри окна «Поиск решения».'
    },
    {
      q: 'В фото 1 таблица затрат C3:G6 имеет размер 4×5 (4 проекта × 5 лет), а переменные B11:B14 — 4×1. Как вычислить столбец затрат по 5 годам (5×1) одной формулой МУМНОЖ?',
      options: [
        '=МУМНОЖ(C3:G6;B11:B14)',
        '=МУМНОЖ(B11:B14;C3:G6)',
        '=МУМНОЖ(ТРАНСП(C3:G6);B11:B14)',
        '=МОБР(C3:G6)'
      ],
      correct: 2,
      explain: 'ТРАНСП(C3:G6) поворачивает таблицу 4×5 в 5×4. Тогда (5×4) · (4×1) = (5×1) — ровно столбец из 5 чисел по годам!'
    },
    {
      q: 'Какой метод решения в окне «Параметры поиска решения» наиболее точен и рекомендован для линейных задач (как на ваших фото)?',
      options: [
        'Поиск решения линейных задач симплекс-методом',
        'Эволюционный поиск решения',
        'Метод случайного тыка',
        'Линейный график'
      ],
      correct: 0,
      explain: 'Симплекс-метод гарантированно находит точный глобальный оптимум для линейных задач. Метод ОПГ (который стоит по умолчанию) предназначен для гладких нелинейных задач, хотя на простых линейных часто тоже срабатывает.'
    },
    {
      q: 'Что делать с жёлтыми ячейками переменных (x1, x2, ...) ДО нажатия кнопки «Найти решение»?',
      options: [
        'Написать туда формулу целевой функции',
        'Оставить пустыми или поставить нули (0)',
        'Написать туда текст "x1", "x2"',
        'Удалить их'
      ],
      correct: 1,
      explain: 'Ячейки переменных не должны содержать формул или текста — оставьте их пустыми или впишите нули. «Поиск решения» сам запишет туда оптимальные числа.'
    },
    {
      q: 'Можно ли в Excel в окне «Поиск решения» добавить сразу все однотипные ограничения одной строкой вместо 5 отдельных строк?',
      options: [
        'Нет, всегда нужно добавлять строго по одной ячейке',
        'Да! Например: $A$16:$A$20 <= $C$16:$C$20',
        'Только если ограничений меньше трёх',
        'Только для знака «=»'
      ],
      correct: 1,
      explain: 'Да, если знаки одинаковые (все <= или все >=), можно выделить сразу весь левый диапазон ($A$16:$A$20), выбрать знак <= и выделить правый диапазон ($C$16:$C$20) — это экономит время на контрольной!'
    }
  ];

  return {
    ExcelError,
    colToIndex,
    indexToCol,
    parseCellRef,
    normalizeRef,
    parseRange,
    matTranspose,
    matMultiply,
    matDet,
    matInverse,
    sumProduct,
    evaluateFormula,
    solveOptimization,
    LP_TASKS,
    generateRandomLPTask,
    PRESET_SLAE,
    generateSlaeTask,
    QUIZ_QUESTIONS
  };
})();
