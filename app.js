/**
 * app.js
 * Интерактивный контроллер тренажёра Excel:
 *  - Вкладка 1: ЗЛП (Поиск решения + обычные/СУММПРОИЗВ и матричные МУМНОЖ формулы)
 *  - Вкладка 2: СЛАУ AX=B (Матричный МОБР+МУМНОЖ и Метод Крамера МОПРЕД)
 *  - Вкладка 3: Блиц-тест (15 вопросов)
 *  - Режим «Обучение» / «Контрольная» с таймером и сохранением прогресса
 */

(() => {
  const M = window.MathEngine;
  const STORAGE_KEY = 'saimur_excel_trainer_v1';

  // === СОСТОЯНИЕ ПРИЛОЖЕНИЯ ===

  const state = {
    activeTab: 'lp',
    mode: 'learn', // 'learn' | 'exam'
    examSeconds: 0,
    examInterval: null,

    // Прогресс (сохраняется в localStorage)
    progress: loadProgress(),

    // Вкладка 1: ЗЛП
    lpTasks: [...M.LP_TASKS],
    lpTaskIndex: 0,
    lpMethod: 'normal', // 'normal' | 'matrix'
    lpSheet: null, // экземпляр листа
    solver: {
      objRef: '',
      sense: 'max',
      targetVal: 0,
      varsRef: '',
      constraints: [], // { lhs, op, rhs }
      selectedConstraintIdx: -1,
      nonNeg: true,
      method: 'simplex'
    },

    // Вкладка 2: СЛАУ
    slaeTasks: [...M.PRESET_SLAE],
    slaeTaskIndex: 0,
    slaeMethod: 'matrix', // 'matrix' | 'cramer'
    slaeSheet: null,

    // Вкладка 3: Блиц-тест
    quizIndex: 0,
    quizAnswered: {}, // idx -> chosenOptionIdx
    quizFinished: false
  };

  function loadProgress() {
    try {
      const raw = localStorage.getItem(STORAGE_KEY);
      if (raw) return JSON.parse(raw);
    } catch (_) {}
    return {
      lp: {},   // taskId -> { normal: bool, matrix: bool }
      slae: {}, // taskId -> { matrix: bool, cramer: bool }
      quizBest: 0
    };
  }

  function saveProgress() {
    try {
      localStorage.setItem(STORAGE_KEY, JSON.stringify(state.progress));
    } catch (_) {}
    updateGlobalProgressUI();
  }

  function formatNum(v) {
    if (v === '' || v === null || v === undefined) return '';
    if (typeof v !== 'number') return String(v);
    if (Math.abs(v) < 1e-9) return '0';
    if (Math.abs(v - Math.round(v)) < 1e-6) return String(Math.round(v));
    return String(Number(v.toFixed(3)));
  }

  // === КЛАСС ИНТЕРАКТИВНОГО ЛИСТА EXCEL ===

  class ExcelSheet {
    constructor(config) {
      this.id = config.id; // 'lp' | 'slae'
      this.rows = config.rows;
      this.cols = config.cols;
      this.staticCells = config.staticCells || {};
      this.roles = config.roles || {}; // cellKey -> 'var' | 'obj' | 'obj-mirror' | 'lhs' | 'target' | 'target-alt'
      this.placeholders = config.placeholders || {};
      this.mirrorPair = config.mirrorPair || null; // [cellA, cellB] для автоматического зеркалирования D8 <-> F8
      this.tableEl = config.tableEl;
      this.nameBoxEl = config.nameBoxEl;
      this.formulaInputEl = config.formulaInputEl;
      this.onChange = config.onChange || (() => {});
      this.onFeedback = config.onFeedback || (() => {});

      this.userFormulas = {}; // cellKey -> { formula, isCSE, groupRange, ar, ac }
      this.userNumbers = {};  // cellKey -> number (для переменных x)
      this.computed = {};     // cellKey -> { value, error, errorDetail }
      this.cellStatus = {};   // cellKey -> 'ok' | 'err' | null

      this.selStart = config.defaultSelection?.start || 'A1';
      this.selEnd = config.defaultSelection?.end || this.selStart;
      this.isDragging = false;
      this.isRefDragging = false;
      this.refDragStart = null;
      this.refInsertStart = null;
      this.refInsertEnd = null;

      // Инициализируем переменные нулями
      for (const [k, role] of Object.entries(this.roles)) {
        if (role === 'var') this.userNumbers[k] = 0;
      }

      this.bindInputs();
      this.recalculate();
      this.render();
      this.syncFormulaBar();
    }

    getSelectionRange() {
      const s = M.parseCellRef(this.selStart);
      const e = M.parseCellRef(this.selEnd);
      if (!s || !e) return M.parseRange('A1');
      const str = s.key === e.key ? s.key : `${s.key}:${e.key}`;
      return M.parseRange(str);
    }

    getCellValue(key, customVarsMap = null) {
      const k = M.normalizeRef(key);
      if (customVarsMap && Object.prototype.hasOwnProperty.call(customVarsMap, k)) {
        return customVarsMap[k];
      }
      if (this.roles[k] === 'var') {
        return this.userNumbers[k] ?? 0;
      }
      if (this.computed[k]) {
        if (this.computed[k].error) {
          throw new M.ExcelError(this.computed[k].error, this.computed[k].errorDetail);
        }
        return this.computed[k].value;
      }
      const st = this.staticCells[k];
      if (st && st.value !== undefined) return st.value;
      return 0;
    }

    recalculate(customVarsMap = null) {
      const targetComputed = customVarsMap ? {} : this.computed;
      if (!customVarsMap) this.computed = {};
      const store = customVarsMap ? targetComputed : this.computed;

      const getVal = key => {
        const k = M.normalizeRef(key);
        if (customVarsMap && Object.prototype.hasOwnProperty.call(customVarsMap, k)) {
          return customVarsMap[k];
        }
        if (this.roles[k] === 'var') return this.userNumbers[k] ?? 0;
        if (store[k]) {
          if (store[k].error) throw new M.ExcelError(store[k].error, store[k].errorDetail);
          return store[k].value;
        }
        const st = this.staticCells[k];
        if (st && st.value !== undefined) return st.value;
        return 0;
      };

      // 3 прохода для разрешения зависимостей (например, МОБР -> МУМНОЖ или МОПРЕД -> x_i)
      const keys = Object.keys(this.userFormulas);
      for (let pass = 0; pass < 3; pass++) {
        const evaluatedGroups = new Set();
        for (const key of keys) {
          const entry = this.userFormulas[key];
          if (!entry || !entry.formula) continue;
          if (entry.isCSE && entry.groupRange) {
            if (evaluatedGroups.has(entry.groupRange)) continue;
            evaluatedGroups.add(entry.groupRange);
            const grp = M.parseRange(entry.groupRange);
            try {
              const ev = M.evaluateFormula(entry.formula, getVal);
              if (ev.isMatrix) {
                for (let r = 0; r < grp.rows; r++) {
                  for (let c = 0; c < grp.cols; c++) {
                    const ck = grp.cells[r][c];
                    const mv = ev.value[r]?.[c];
                    if (mv === undefined) {
                      store[ck] = { value: null, error: '#Н/Д', errorDetail: 'Размер выделенного диапазона больше результата формулы.' };
                    } else {
                      store[ck] = { value: mv, error: null, usedFunctions: ev.usedFunctions, referencedCells: ev.referencedCells };
                    }
                  }
                }
              } else {
                for (const ck of grp.flat) {
                  store[ck] = { value: ev.value, error: null, usedFunctions: ev.usedFunctions, referencedCells: ev.referencedCells };
                }
              }
            } catch (err) {
              const code = err instanceof M.ExcelError ? err.code : '#ОШИБКА';
              const detail = err.detail || err.message;
              for (const ck of grp.flat) {
                store[ck] = { value: null, error: code, errorDetail: detail };
              }
            }
          } else {
            try {
              const ev = M.evaluateFormula(entry.formula, getVal);
              if (ev.isMatrix) {
                if (ev.value.length === 1 && ev.value[0].length === 1) {
                  store[key] = { value: ev.value[0][0], error: null, usedFunctions: ev.usedFunctions, referencedCells: ev.referencedCells };
                } else {
                  store[key] = {
                    value: null,
                    error: '#ЗНАЧ!',
                    errorDetail: `Формула вернула матрицу ${ev.value.length}×${ev.value[0].length}, но введена в одну ячейку через обычный Enter! Выделите диапазон ${ev.value.length}×${ev.value[0].length} и нажмите Ctrl+Shift+Enter.`
                  };
                }
              } else {
                store[key] = { value: ev.value, error: null, usedFunctions: ev.usedFunctions, referencedCells: ev.referencedCells };
              }
            } catch (err) {
              const code = err instanceof M.ExcelError ? err.code : '#ОШИБКА';
              store[key] = { value: null, error: code, errorDetail: err.detail || err.message };
            }
          }
        }
      }
      // Зеркалируем пару (например, D8 <-> F8), если формула введена только в одну из них
      if (this.mirrorPair && this.mirrorPair.length === 2) {
        const [a, b] = this.mirrorPair;
        const hasA = Boolean(this.userFormulas[a]);
        const hasB = Boolean(this.userFormulas[b]);
        if (hasA && !hasB && store[a] && !store[a].error) {
          store[b] = { value: store[a].value, error: null, mirroredFrom: a };
        } else if (hasB && !hasA && store[b] && !store[b].error) {
          store[a] = { value: store[b].value, error: null, mirroredFrom: b };
        }
      }
      return store;
    }

    isEditingFormulaRefPosition() {
      const inp = this.formulaInputEl;
      if (document.activeElement !== inp) return false;
      const val = inp.value;
      if (!val.trim().startsWith('=')) return false;
      const pos = inp.selectionStart ?? val.length;
      const before = val.slice(0, pos).trimEnd();
      if (!before) return false;
      const lastChar = before[before.length - 1];
      return '=(;+-*/^'.includes(lastChar);
    }

    applyInput(asCSE = false) {
      const raw = this.formulaInputEl.value.trim();
      const sel = this.getSelectionRange();

      // Проверка редактирования переменной
      if (sel.flat.length === 1 && this.roles[sel.flat[0]] === 'var') {
        if (raw === '') {
          this.userNumbers[sel.flat[0]] = 0;
        } else {
          const num = Number(raw.replace(',', '.'));
          if (Number.isNaN(num)) {
            this.onFeedback('err', 'В жёлтых ячейках переменных должны быть числа (оставьте 0 или пусто до запуска Поиска решения).');
            return;
          }
          this.userNumbers[sel.flat[0]] = num;
        }
        this.recalculate();
        this.render();
        this.syncFormulaBar();
        this.onChange();
        return;
      }

      // Проверяем, можно ли редактировать выделенные ячейки
      const editableCount = sel.flat.filter(k => this.roles[k] && this.roles[k] !== 'var').length;
      if (editableCount === 0) {
        this.onFeedback('warn', `Ячейка ${sel.normalized} относится к исходным данным (только для чтения). Вводите формулы в цветные ячейки (красную F или голубые/зелёные поля).`);
        return;
      }

      // Очистка ячейки / группы
      if (raw === '') {
        for (const k of sel.flat) {
          const old = this.userFormulas[k];
          if (old && old.isCSE && old.groupRange) {
            M.parseRange(old.groupRange).flat.forEach(gk => delete this.userFormulas[gk]);
          } else {
            delete this.userFormulas[k];
          }
        }
        this.cellStatus = {};
        this.recalculate();
        this.render();
        this.syncFormulaBar();
        this.onChange();
        return;
      }

      // Если пользователь ввёл формулу без '='
      if (!raw.startsWith('=')) {
        this.onFeedback('err', 'В Excel любая формула обязана начинаться со знака «=» (например, =B10*C7+B11*D7). Не вписывайте готовое число вручную!');
        return;
      }

      // Удаляем старые CSE-группы, пересекающиеся с новым выделением
      for (const k of sel.flat) {
        const old = this.userFormulas[k];
        if (old && old.isCSE && old.groupRange) {
          M.parseRange(old.groupRange).flat.forEach(gk => delete this.userFormulas[gk]);
        }
      }

      if (asCSE) {
        // Тестовый прогон, чтобы сразу подсказать, если размер диапазона не совпал
        try {
          const ev = M.evaluateFormula(raw, k => this.getCellValue(k));
          if (ev.isMatrix) {
            const mRows = ev.value.length;
            const mCols = ev.value[0].length;
            if (mRows !== sel.rows || mCols !== sel.cols) {
              this.onFeedback(
                'err',
                `Не совпадает размер выделения! Формула возвращает матрицу ${mRows}×${mCols}, а вы выделили ${sel.rows}×${sel.cols} (${sel.normalized}). Протяните мышкой ровно ${mRows}×${mCols} ячеек и нажмите Ctrl+Shift+Enter!`
              );
              return;
            }
          }
        } catch (err) {
          // Разрешаем записать, чтобы показать ошибку Excel прямо в ячейке + пояснение
        }

        for (let r = 0; r < sel.rows; r++) {
          for (let c = 0; c < sel.cols; c++) {
            const ck = sel.cells[r][c];
            this.userFormulas[ck] = {
              formula: raw,
              isCSE: true,
              groupRange: sel.normalized,
              ar: r,
              ac: c
            };
          }
        }
      } else {
        // Обычный Enter
        if (sel.flat.length > 1) {
          this.onFeedback(
            'warn',
            `Вы выделили диапазон из ${sel.flat.length} ячеек (${sel.normalized}), но нажали обычный Enter! Для матричных формул (МУМНОЖ / МОБР) нажмите синюю кнопку «Ctrl+Shift+Enter» (или Ctrl+Shift+Enter на клавиатуре).`
          );
          return;
        }
        const ck = sel.flat[0];
        this.userFormulas[ck] = {
          formula: raw,
          isCSE: false,
          groupRange: null
        };
      }

      this.cellStatus = {};
      this.recalculate();
      this.render();
      this.syncFormulaBar();

      // Показываем мгновенную диагностику, если формула дала ошибку Excel
      const firstErrKey = sel.flat.find(k => this.computed[k]?.error);
      if (firstErrKey) {
        const ce = this.computed[firstErrKey];
        this.onFeedback('err', `Ошибка Excel ${ce.error} в ${firstErrKey}: ${ce.errorDetail}`);
      } else if (asCSE) {
        this.onFeedback('ok', `Формула массива {${raw}} применена к диапазону ${sel.normalized}!`);
      } else {
        this.onFeedback('ok', `Формула записана в ${sel.normalized}. Результат: ${formatNum(this.computed[sel.flat[0]]?.value)}`);
      }
      this.onChange();
      this.formulaInputEl.blur();
    }

    bindInputs() {
      // Перепривязываем события чисто через замену слушателей на конкретных элементах
      const inp = this.formulaInputEl;
      inp.onkeydown = e => {
        if (e.key === 'Enter') {
          e.preventDefault();
          const asCSE = e.ctrlKey && e.shiftKey;
          this.applyInput(asCSE);
        }
      };

      const btnNormal = document.getElementById(`${this.id}ApplyNormal`);
      const btnCSE = document.getElementById(`${this.id}ApplyCSE`);
      if (btnNormal) btnNormal.onclick = () => this.applyInput(false);
      if (btnCSE) btnCSE.onclick = () => this.applyInput(true);
    }

    syncFormulaBar() {
      const sel = this.getSelectionRange();
      this.nameBoxEl.textContent = sel.normalized;
      const firstKey = sel.flat[0];
      if (this.roles[firstKey] === 'var') {
        this.formulaInputEl.value = String(this.userNumbers[firstKey] ?? 0);
      } else if (this.userFormulas[firstKey]) {
        const f = this.userFormulas[firstKey];
        this.formulaInputEl.value = f.formula;
      } else if (this.staticCells[firstKey]?.value !== undefined) {
        this.formulaInputEl.value = String(this.staticCells[firstKey].value);
      } else if (this.staticCells[firstKey]?.text) {
        this.formulaInputEl.value = this.staticCells[firstKey].text;
      } else {
        this.formulaInputEl.value = '';
      }
    }

    render() {
      const sel = this.getSelectionRange();
      const selSet = new Set(sel.flat);
      const frag = document.createDocumentFragment();

      // Заголовок столбцов
      const thead = document.createElement('thead');
      const htr = document.createElement('tr');
      const corner = document.createElement('th');
      corner.className = 'row-hdr';
      htr.appendChild(corner);
      for (let c = 0; c < this.cols; c++) {
        const th = document.createElement('th');
        th.textContent = M.indexToCol(c);
        htr.appendChild(th);
      }
      thead.appendChild(htr);
      frag.appendChild(thead);

      // Строки (с поддержкой rowSpan / colSpan как в объединённых ячейках Excel)
      const tbody = document.createElement('tbody');
      const covered = new Set();
      for (let r = 0; r < this.rows; r++) {
        const tr = document.createElement('tr');
        const rth = document.createElement('th');
        rth.className = 'row-hdr';
        rth.textContent = String(r + 1);
        tr.appendChild(rth);

        for (let c = 0; c < this.cols; c++) {
          const key = `${M.indexToCol(c)}${r + 1}`;
          if (covered.has(key)) continue;

          const td = document.createElement('td');
          td.dataset.cell = key;

          const st = this.staticCells[key];
          const role = this.roles[key];

          if (st?.rowSpan && st.rowSpan > 1) td.rowSpan = st.rowSpan;
          if (st?.colSpan && st.colSpan > 1) td.colSpan = st.colSpan;
          if ((st?.rowSpan || 1) > 1 || (st?.colSpan || 1) > 1) {
            for (let rr = r; rr < r + (st.rowSpan || 1); rr++) {
              for (let cc = c; cc < c + (st.colSpan || 1); cc++) {
                if (rr === r && cc === c) continue;
                covered.add(`${M.indexToCol(cc)}${rr + 1}`);
              }
            }
          }

          if (st?.style) td.classList.add(`cell-${st.style}`);
          if (role) td.classList.add(`role-${role}`);

          if (selSet.has(key)) {
            if (sel.flat.length === 1) td.classList.add('cell-selected');
            else {
              td.classList.add('cell-in-range');
              if (key === sel.flat[0]) td.classList.add('cell-selected');
            }
          }

          if (this.cellStatus[key] === 'ok') td.classList.add('cell-ok');
          if (this.cellStatus[key] === 'err') td.classList.add('cell-err');

          // Содержимое ячейки
          if (role === 'var') {
            td.textContent = formatNum(this.userNumbers[key] ?? 0);
            td.title = `Переменная ${key}. Поиск решения сам подберёт значение.`;
          } else if (this.userFormulas[key]) {
            const comp = this.computed[key];
            const fEntry = this.userFormulas[key];
            if (comp?.error) {
              td.textContent = comp.error;
              td.classList.add('cell-err');
              td.title = comp.errorDetail || comp.error;
            } else {
              td.textContent = formatNum(comp?.value);
              td.title = fEntry.isCSE ? `{${fEntry.formula}} (массив)` : fEntry.formula;
            }
            if (fEntry.isCSE) {
              const dot = document.createElement('span');
              dot.className = 'cse-dot';
              dot.textContent = '{}';
              td.appendChild(dot);
            }
          } else if (this.computed[key]?.mirroredFrom) {
            td.textContent = formatNum(this.computed[key].value);
            td.title = `Автоматически отображает значение из ${this.computed[key].mirroredFrom}`;
          } else if (role && this.placeholders[key]) {
            td.textContent = this.placeholders[key];
            td.classList.add('cell-placeholder');
          } else if (st) {
            td.textContent = st.text !== undefined ? st.text : formatNum(st.value);
          }

          // События мыши (выделение диапазона или вставка адреса в формулу!)
          td.addEventListener('mousedown', e => {
            if (e.button !== 0) return;
            if (this.isEditingFormulaRefPosition()) {
              e.preventDefault(); // Не теряем фокус строки формул!
              this.isRefDragging = true;
              this.refDragStart = key;
              const inp = this.formulaInputEl;
              this.refInsertStart = inp.selectionStart ?? inp.value.length;
              this.refInsertEnd = inp.selectionEnd ?? inp.value.length;
              this.replaceRefInFormulaInput(key);
              return;
            }
            this.isDragging = true;
            this.selStart = key;
            this.selEnd = key;
            this.render();
            this.syncFormulaBar();
          });

          td.addEventListener('mouseenter', () => {
            if (this.isRefDragging && this.refDragStart) {
              const rObj = M.parseRange(`${this.refDragStart}:${key}`);
              if (rObj) this.replaceRefInFormulaInput(rObj.normalized);
              return;
            }
            if (this.isDragging) {
              this.selEnd = key;
              this.render();
              this.nameBoxEl.textContent = this.getSelectionRange().normalized;
            }
          });

          td.addEventListener('dblclick', () => {
            this.selStart = key;
            this.selEnd = key;
            this.render();
            this.syncFormulaBar();
            this.formulaInputEl.focus();
            this.formulaInputEl.select();
          });

          tr.appendChild(td);
        }
        tbody.appendChild(tr);
      }
      frag.appendChild(tbody);

      this.tableEl.innerHTML = '';
      this.tableEl.appendChild(frag);
    }

    replaceRefInFormulaInput(refStr) {
      const inp = this.formulaInputEl;
      const before = inp.value.slice(0, this.refInsertStart);
      const after = inp.value.slice(this.refInsertEnd);
      inp.value = before + refStr + after;
      this.refInsertEnd = this.refInsertStart + refStr.length;
      inp.setSelectionRange(this.refInsertEnd, this.refInsertEnd);
    }
  }

  // Глобальное завершение перетаскивания мыши
  window.addEventListener('mouseup', () => {
    for (const sh of [state.lpSheet, state.slaeSheet]) {
      if (!sh) continue;
      if (sh.isDragging) {
        sh.isDragging = false;
        sh.syncFormulaBar();
        if (sh.getSelectionRange().flat.some(k => sh.roles[k] && sh.roles[k] !== 'var')) {
          sh.formulaInputEl.focus();
        }
      }
      if (sh.isRefDragging) {
        sh.isRefDragging = false;
        sh.refDragStart = null;
      }
    }
  });

  // =========================================================
  //  МОДУЛЬ 1: ЗЛП (ПОИСК РЕШЕНИЯ)
  // =========================================================

  function currentLPTask() {
    return state.lpTasks[state.lpTaskIndex];
  }

  function renderLPTaskSelector() {
    const container = document.getElementById('lpTaskSelector');
    container.innerHTML = '';
    state.lpTasks.forEach((task, idx) => {
      const btn = document.createElement('button');
      btn.className = 'task-pill' + (idx === state.lpTaskIndex ? ' active' : '');
      const prog = state.progress.lp[task.id] || {};
      btn.innerHTML = `
        <span>${task.badge}</span>
        <span class="pill-checks">
          <span class="mini-chk ${prog.normal ? 'done' : ''}" title="Способ 1 (обычный / СУММПРОИЗВ)">1</span>
          <span class="mini-chk ${prog.matrix ? 'done' : ''}" title="Способ 2 (матричный МУМНОЖ)">2</span>
        </span>
      `;
      btn.onclick = () => {
        state.lpTaskIndex = idx;
        loadCurrentLPTask();
      };
      container.appendChild(btn);
    });
  }

  function loadCurrentLPTask() {
    const task = currentLPTask();
    renderLPTaskSelector();

    document.getElementById('lpBadge').textContent = task.badge;
    document.getElementById('lpDifficulty').textContent = task.difficulty;
    document.getElementById('lpTitle').textContent = task.title;
    document.getElementById('lpStory').textContent = task.story;
    document.getElementById('lpOrientationNote').textContent = task.sumproductWarning;

    // Сброс окна Поиска решения под новую задачу
    state.solver = {
      objRef: '',
      sense: 'max',
      targetVal: 0,
      varsRef: '',
      constraints: [],
      selectedConstraintIdx: -1,
      nonNeg: true,
      method: 'simplex'
    };

    // Роли и заглушки на листе (в едином шаблоне как на фото)
    const roles = {};
    const placeholders = {};
    task.varCells.forEach(k => { roles[k] = 'var'; });
    roles[task.objCell] = 'obj';
    placeholders[task.objCell] = 'F';
    if (task.objMirrorCell) {
      roles[task.objMirrorCell] = 'obj-mirror';
      placeholders[task.objMirrorCell] = 'Формула F';
    }
    task.lhsCells.forEach((k, i) => {
      roles[k] = 'lhs';
      placeholders[k] = state.lpMethod === 'matrix' ? (i === 0 ? 'МУМНОЖ...' : '↓ массив') : 'Формула';
    });

    state.lpSheet = new ExcelSheet({
      id: 'lp',
      rows: task.rows,
      cols: task.cols,
      staticCells: task.staticCells,
      roles,
      placeholders,
      mirrorPair: task.objMirrorCell ? [task.objMirrorCell, task.objCell] : null,
      defaultSelection: { start: task.lhsCells[0], end: task.lhsCells[0] },
      tableEl: document.getElementById('lpGrid'),
      nameBoxEl: document.getElementById('lpNameBox'),
      formulaInputEl: document.getElementById('lpFormulaInput'),
      onChange: () => updateLPChecklist(false),
      onFeedback: (type, msg) => setFeedback('lpFeedback', type, msg)
    });

    document.getElementById('lpHintOutput').classList.add('hidden');
    updateLPMethodUI();
    updateLPChecklist(false);
    const lhsRange = `${task.lhsCells[0]}:${task.lhsCells[task.lhsCells.length - 1]}`;
    setFeedback(
      'lpFeedback',
      'neutral',
      state.lpMethod === 'matrix'
        ? `Режим «Матричный»: выделите столбец ${lhsRange} для =МУМНОЖ(${task.matrixRange};ТРАНСП(${task.varCells[0]}:${task.varCells[task.varCells.length - 1]})) + Ctrl+Shift+Enter и введите формулу целевой в ${task.objMirrorCell} (или ${task.objCell}).`
        : `Режим «Обычный / СУММПРОИЗВ»: заполните столбец «Фактически» (${lhsRange}) и целевую функцию (${task.objMirrorCell} или красную ${task.objCell}).`
    );
  }

  function updateLPMethodUI() {
    document.querySelectorAll('#lpMethodPills .method-pill').forEach(btn => {
      btn.classList.toggle('active', btn.dataset.method === state.lpMethod);
    });
    const task = currentLPTask();
    const prog = state.progress.lp[task.id] || {};
    const statusEl = document.getElementById('lpMethodStatus');
    if (prog[state.lpMethod]) {
      statusEl.textContent = '✓ Этот способ уже решён верно!';
    } else {
      statusEl.textContent = '';
    }
  }

  function setFeedback(elId, type, msg) {
    const el = document.getElementById(elId);
    if (!el) return;
    el.className = 'feedback-box' + (type === 'ok' ? ' ok' : type === 'err' ? ' err' : type === 'warn' ? ' warn' : '');
    el.textContent = msg;
  }

  /**
   * Математическая проверка формул листа ЗЛП (через подстановку тестовых векторов x!).
   */
  function validateLPFormulas() {
    const task = currentLPTask();
    const sheet = state.lpSheet;
    const n = task.varCells.length;

    // 1. Проверка целевой функции F (принимаем формулу в красной objCell ИЛИ в objMirrorCell в столбце «Фактически»)
    let objOk = false;
    let objMsg = '';
    const fObj = sheet.userFormulas[task.objCell];
    const fMir = task.objMirrorCell ? sheet.userFormulas[task.objMirrorCell] : null;
    const primaryObjKey = fObj ? task.objCell : (fMir ? task.objMirrorCell : task.objCell);
    const activeObjFormula = fObj || fMir;

    if (!activeObjFormula) {
      objMsg = `Ячейка целевой функции (${task.objMirrorCell} или красная ${task.objCell}) ещё пуста.`;
    } else if (sheet.computed[primaryObjKey]?.error) {
      objMsg = `В ${primaryObjKey} ошибка ${sheet.computed[primaryObjKey].error}: ${sheet.computed[primaryObjKey].errorDetail}`;
    } else {
      const cRange = M.parseRange(task.objCoeffsRange);
      const trueCoeffs = cRange.flat.map(k => task.staticCells[k].value);

      const testVectors = [
        Array.from({ length: n }, (_, i) => i + 1),
        Array.from({ length: n }, (_, i) => (i + 2) * 3)
      ];
      let matchesAll = true;
      for (const vec of testVectors) {
        const customMap = {};
        task.varCells.forEach((vk, i) => { customMap[vk] = vec[i]; });
        const comp = sheet.recalculate(customMap);
        const expected = vec.reduce((s, v, i) => s + v * trueCoeffs[i], 0);
        const actual = comp[primaryObjKey]?.value;
        if (comp[primaryObjKey]?.error || Math.abs(actual - expected) > 1e-6) {
          matchesAll = false;
          break;
        }
      }
      const usesMmult = [fObj, fMir].some(f => f && (f.formula.toUpperCase().includes('МУМНОЖ') || f.formula.toUpperCase().includes('MMULT')));
      if (!matchesAll) {
        objMsg = `Формула целевой функции в ${primaryObjKey} считает неверно (или не ссылается на жёлтые ячейки ${task.varCells[0]}:${task.varCells[n - 1]}).`;
      } else if (state.lpMethod === 'matrix' && !usesMmult) {
        objMsg = `Формула целевой функции верна математически, но для Способа 2 (Матричный) запишите её через =МУМНОЖ(...).`;
      } else {
        objOk = true;
      }
    }

    // 2. Проверка ограничений (левых частей)
    let lhsOk = true;
    let lhsMsg = '';
    const matRange = M.parseRange(task.matrixRange);
    const rawMat = matRange.cells.map(row => row.map(k => task.staticCells[k].value));
    // В direct-задачах строки матрицы = ограничения; в transposed-cols (фото 1) столбцы матрицы = ограничения
    const constraintRows = task.matrixOrientation === 'transposed-cols' ? M.matTranspose(rawMat) : rawMat;

    const testVectors = [
      Array.from({ length: n }, (_, i) => i + 1),
      Array.from({ length: n }, (_, i) => (n - i) + 2)
    ];

    for (let idx = 0; idx < task.lhsCells.length; idx++) {
      const ck = task.lhsCells[idx];
      const fEntry = sheet.userFormulas[ck];
      if (!fEntry) {
        lhsOk = false;
        lhsMsg = `Не заполнена ячейка ограничения ${ck}.`;
        break;
      }
      if (sheet.computed[ck]?.error) {
        lhsOk = false;
        lhsMsg = `Ошибка в ${ck} (${sheet.computed[ck].error}): ${sheet.computed[ck].errorDetail}`;
        break;
      }
      // Математическая проверка
      let rowMatches = true;
      for (const vec of testVectors) {
        const customMap = {};
        task.varCells.forEach((vk, i) => { customMap[vk] = vec[i]; });
        const comp = sheet.recalculate(customMap);
        const expected = vec.reduce((s, v, i) => s + v * constraintRows[idx][i], 0);
        const actual = comp[ck]?.value;
        if (comp[ck]?.error || Math.abs(actual - expected) > 1e-6) {
          rowMatches = false;
          break;
        }
      }
      if (!rowMatches) {
        lhsOk = false;
        lhsMsg = `Формула в ячейке ограничения ${ck} считает неверно (проверьте коэффициенты и ссылки на переменные).`;
        break;
      }
      if (state.lpMethod === 'matrix') {
        const upper = fEntry.formula.toUpperCase();
        if (!upper.includes('МУМНОЖ') && !upper.includes('MMULT')) {
          lhsOk = false;
          lhsMsg = `Сейчас выбран Способ 2 (Матричный): выделите ${task.lhsCells[0]}:${task.lhsCells[task.lhsCells.length - 1]} и введите единую формулу через =МУМНОЖ(...) с Ctrl+Shift+Enter!`;
          break;
        }
        if (!fEntry.isCSE) {
          lhsOk = false;
          lhsMsg = `Формула МУМНОЖ в ${ck} должна быть введена как формула массива через Ctrl+Shift+Enter!`;
          break;
        }
      }
    }

    // Возвращаем исходные вычисления листа
    sheet.recalculate();

    return { objOk, objMsg, lhsOk, lhsMsg };
  }

  function updateLPChecklist(showHighlights = false) {
    const task = currentLPTask();
    const res = validateLPFormulas();
    const prog = state.progress.lp[task.id] || {};
    const solverDone = Boolean(prog[state.lpMethod]);

    const setChk = (id, status) => {
      const li = document.getElementById(id);
      li.className = status === 'done' ? 'done' : status === 'fail' ? 'fail' : '';
      li.querySelector('.chk-icon').textContent = status === 'done' ? '✓' : status === 'fail' ? '✗' : '○';
    };

    const hasAnyObj = Boolean(state.lpSheet.userFormulas[task.objCell] || (task.objMirrorCell && state.lpSheet.userFormulas[task.objMirrorCell]));
    setChk('chk-lp-obj', res.objOk ? 'done' : (hasAnyObj ? 'fail' : ''));
    setChk('chk-lp-lhs', res.lhsOk ? 'done' : (task.lhsCells.some(k => state.lpSheet.userFormulas[k]) ? 'fail' : ''));
    setChk('chk-lp-solver', solverDone ? 'done' : '');

    if (showHighlights) {
      state.lpSheet.cellStatus = {};
      state.lpSheet.cellStatus[task.objCell] = res.objOk ? 'ok' : 'err';
      if (task.objMirrorCell) state.lpSheet.cellStatus[task.objMirrorCell] = res.objOk ? 'ok' : 'err';
      task.lhsCells.forEach(k => {
        state.lpSheet.cellStatus[k] = res.lhsOk ? 'ok' : 'err';
      });
      state.lpSheet.render();
    }
    return res;
  }

  // Автозаполнение готовыми формулами (в едином шаблоне как на фото)
  function autoFillLPFormulas() {
    const task = currentLPTask();
    const sh = state.lpSheet;
    sh.userFormulas = {};
    const n = task.varCells.length;
    const varAbsRange = `$${task.varCells[0].replace(/(\D+)(\d+)/, '$1$$$2')}:$${task.varCells[n - 1].replace(/(\D+)(\d+)/, '$1$$$2')}`;
    const matRange = M.parseRange(task.matrixRange);

    if (state.lpMethod === 'matrix') {
      const lhsRangeStr = `${task.lhsCells[0]}:${task.lhsCells[task.lhsCells.length - 1]}`;
      const lhsFormula = `=МУМНОЖ(${task.matrixRange};ТРАНСП(${varAbsRange}))`;
      task.lhsCells.forEach((ck, i) => {
        sh.userFormulas[ck] = {
          formula: lhsFormula,
          isCSE: true,
          groupRange: lhsRangeStr,
          ar: i, ac: 0
        };
      });

      const objFormula = `=МУМНОЖ(${task.objCoeffsRange};ТРАНСП(${varAbsRange}))`;
      if (task.objMirrorCell) {
        sh.userFormulas[task.objMirrorCell] = {
          formula: objFormula,
          isCSE: true,
          groupRange: task.objMirrorCell,
          ar: 0, ac: 0
        };
        sh.userFormulas[task.objCell] = { formula: `=${task.objMirrorCell}`, isCSE: false };
      } else {
        sh.userFormulas[task.objCell] = {
          formula: objFormula,
          isCSE: true,
          groupRange: task.objCell,
          ar: 0, ac: 0
        };
      }
    } else {
      // В новом горизонтальном шаблоне СУММПРОИЗВ работает напрямую на каждой строке!
      matRange.cells.forEach((rowCells, rIdx) => {
        const rowRange = `${rowCells[0]}:${rowCells[rowCells.length - 1]}`;
        sh.userFormulas[task.lhsCells[rIdx]] = {
          formula: `=СУММПРОИЗВ(${varAbsRange};${rowRange})`,
          isCSE: false
        };
      });
      if (task.objMirrorCell) {
        sh.userFormulas[task.objMirrorCell] = {
          formula: `=СУММПРОИЗВ(${varAbsRange};${task.objCoeffsRange})`,
          isCSE: false
        };
        sh.userFormulas[task.objCell] = { formula: `=${task.objMirrorCell}`, isCSE: false };
      } else {
        sh.userFormulas[task.objCell] = {
          formula: `=СУММПРОИЗВ(${varAbsRange};${task.objCoeffsRange})`,
          isCSE: false
        };
      }
    }

    sh.recalculate();
    updateLPChecklist(true);
    sh.syncFormulaBar();
    setFeedback('lpFeedback', 'ok', 'Готовые формулы подставлены! Кликните по ячейкам столбца «Фактически» и красной ячейке, чтобы изучить их, а затем откройте «Данные → Поиск решения».');
  }

  // === МОДАЛЬНОЕ ОКНО «ПОИСК РЕШЕНИЯ» ===

  function openSolverModal() {
    document.getElementById('solverObjInput').value = state.solver.objRef;
    document.getElementById('solverVarsInput').value = state.solver.varsRef;
    document.querySelectorAll('input[name="solverSense"]').forEach(r => {
      r.checked = r.value === state.solver.sense;
    });
    document.getElementById('solverTargetVal').disabled = state.solver.sense !== 'val';
    document.getElementById('solverTargetVal').value = state.solver.targetVal;
    document.getElementById('solverNonNeg').checked = state.solver.nonNeg;
    document.getElementById('solverMethodSelect').value = state.solver.method;
    document.getElementById('solverDialogMsg').classList.add('hidden');
    document.getElementById('addConstraintBox').classList.add('hidden');
    renderSolverConstraints();
    document.getElementById('solverModalBackdrop').classList.remove('hidden');
  }

  function closeSolverModal() {
    syncSolverInputsToState();
    document.getElementById('solverModalBackdrop').classList.add('hidden');
  }

  function syncSolverInputsToState() {
    state.solver.objRef = document.getElementById('solverObjInput').value.trim();
    state.solver.varsRef = document.getElementById('solverVarsInput').value.trim();
    const checkedSense = document.querySelector('input[name="solverSense"]:checked');
    if (checkedSense) state.solver.sense = checkedSense.value;
    state.solver.targetVal = Number(document.getElementById('solverTargetVal').value || 0);
    state.solver.nonNeg = document.getElementById('solverNonNeg').checked;
    state.solver.method = document.getElementById('solverMethodSelect').value;
  }

  function renderSolverConstraints() {
    const listEl = document.getElementById('solverConstraintsList');
    if (state.solver.constraints.length === 0) {
      listEl.innerHTML = '<div class="constraints-empty">Ограничения пока не добавлены. Нажмите «Добавить».</div>';
      return;
    }
    listEl.innerHTML = '';
    state.solver.constraints.forEach((c, idx) => {
      const div = document.createElement('div');
      div.className = 'constraint-item' + (idx === state.solver.selectedConstraintIdx ? ' selected' : '');
      const rhsDisplay = c.op === 'цел' ? 'целое' : c.op === 'бин' ? 'двоичное' : c.rhs;
      const opDisplay = (c.op === 'цел' || c.op === 'бин') ? '=' : c.op;
      div.textContent = `${c.lhs} ${opDisplay} ${rhsDisplay}`;
      div.onclick = () => {
        state.solver.selectedConstraintIdx = idx;
        renderSolverConstraints();
      };
      listEl.appendChild(div);
    });
  }

  function showSolverMsg(type, text) {
    const el = document.getElementById('solverDialogMsg');
    el.className = 'solver-msg ' + type;
    el.textContent = text;
    el.classList.remove('hidden');
  }

  function runSolverAction() {
    syncSolverInputsToState();
    const task = currentLPTask();
    const sheet = state.lpSheet;

    // 1. Сначала проверим формулы на листе
    const check = updateLPChecklist(true);
    if (!check.objOk) {
      showSolverMsg('err', `Сначала исправьте формулу целевой функции на листе: ${check.objMsg}`);
      return;
    }
    if (!check.lhsOk) {
      showSolverMsg('err', `Сначала исправьте формулы ограничений на листе: ${check.lhsMsg}`);
      return;
    }

    // 2. Проверка поля целевой функции (подходит и красная ячейка F8, и ячейка «Фактически» D8)
    const objNorm = M.normalizeRef(state.solver.objRef);
    const validObjCells = task.objMirrorCell ? [task.objCell, task.objMirrorCell] : [task.objCell];
    if (!validObjCells.includes(objNorm)) {
      const hintCells = task.objMirrorCell ? `${task.objCell} (или ${task.objMirrorCell})` : task.objCell;
      showSolverMsg('err', `Неверная ячейка целевой функции! Указано «${state.solver.objRef || 'пусто'}», а целевая функция находится в ${hintCells}.`);
      return;
    }

    // 3. Проверка направления оптимизации (Максимум / Минимум)
    if (state.solver.sense !== task.sense) {
      const needWord = task.sense === 'max' ? 'Максимум (прибыль)' : 'Минимум (затраты/стоимость)';
      showSolverMsg('err', `Неверно выбрано направление оптимизации «До:»! В этой задаче нужно найти ${needWord}.`);
      return;
    }

    // 4. Проверка диапазона переменных
    const varRange = M.parseRange(state.solver.varsRef);
    if (!varRange || varRange.flat.length !== task.varCells.length || !task.varCells.every(k => varRange.flat.includes(k))) {
      showSolverMsg('err', `Неверно указаны изменяемые ячейки переменных! Нужен диапазон ${task.varCells[0]}:${task.varCells[task.varCells.length - 1]}.`);
      return;
    }

    // 5. Разворачиваем ограничения (поддерживаем и одиночные, и диапазоны!)
    const expandedRowConstraints = []; // { lhsKey, op, rhsVal, rhsKey }
    const expandedVarConstraints = []; // { varIndex, op, rhs }

    for (const c of state.solver.constraints) {
      const lhsR = M.parseRange(c.lhs);
      if (!lhsR) {
        showSolverMsg('err', `Некорректная ссылка в ограничении: «${c.lhs}».`);
        return;
      }

      if (c.op === 'цел' || c.op === 'бин') {
        for (const k of lhsR.flat) {
          const vIdx = task.varCells.indexOf(k);
          if (vIdx === -1) {
            showSolverMsg('err', `Ограничение «${c.op}» нужно ставить на жёлтые ячейки переменных (${task.varCells[0]}:${task.varCells[task.varCells.length - 1]}), а не на ${k}.`);
            return;
          }
          expandedVarConstraints.push({ varIndex: vIdx, op: c.op });
        }
        continue;
      }

      const rhsR = M.parseRange(c.rhs);
      const rhsNum = Number(String(c.rhs).replace(',', '.'));

      if (lhsR.flat.every(k => task.varCells.includes(k))) {
        // Ограничение непосредственно на переменные (например, B10 >= 0)
        for (let i = 0; i < lhsR.flat.length; i++) {
          const vIdx = task.varCells.indexOf(lhsR.flat[i]);
          let val = rhsNum;
          if (rhsR) {
            const rk = rhsR.flat[rhsR.flat.length === 1 ? 0 : i];
            val = sheet.getCellValue(rk);
          }
          if (Number.isNaN(val)) {
            showSolverMsg('err', `Некорректная правая часть в ограничении ${c.lhs} ${c.op} ${c.rhs}.`);
            return;
          }
          expandedVarConstraints.push({ varIndex: vIdx, op: c.op, rhs: val });
        }
        continue;
      }

      // Ограничения на строки (A15 >= C15 или A15:A17 >= C15:C17)
      for (let i = 0; i < lhsR.flat.length; i++) {
        const lk = lhsR.flat[i];
        let rv = rhsNum;
        let rk = null;
        if (rhsR) {
          if (rhsR.flat.length !== 1 && rhsR.flat.length !== lhsR.flat.length) {
            showSolverMsg('err', `В ограничении ${c.lhs} ${c.op} ${c.rhs} не совпадает количество ячеек слева и справа!`);
            return;
          }
          rk = rhsR.flat[rhsR.flat.length === 1 ? 0 : i];
          rv = sheet.getCellValue(rk);
        }
        if (Number.isNaN(rv)) {
          showSolverMsg('err', `Некорректная правая часть «${c.rhs}».`);
          return;
        }
        expandedRowConstraints.push({ lhsKey: lk, op: c.op, rhsVal: rv, rhsKey: rk });
      }
    }

    // 6. Проверяем, все ли ограничения задачи добавлены с правильными знаками
    for (let i = 0; i < task.lhsCells.length; i++) {
      const needLhs = task.lhsCells[i];
      const needRhsVal = task.rhsValues[i];
      const found = expandedRowConstraints.find(rc => rc.lhsKey === needLhs);
      if (!found) {
        showSolverMsg('err', `Вы забыли добавить ограничение для ячейки ${needLhs}! (Можно добавить сразу диапазоном ${task.lhsCells[0]}:${task.lhsCells[task.lhsCells.length - 1]} ${task.constraintOp} ${task.rhsCells[0]}:${task.rhsCells[task.rhsCells.length - 1]}).`);
        return;
      }
      if (found.op !== task.constraintOp) {
        const why = task.constraintOp === '<='
          ? '«запас / есть средств / не более» требует знака <='
          : '«необходимо / минимум / не менее» требует знака >=';
        showSolverMsg('err', `Перепутан знак ограничения для ${needLhs}: у вас «${found.op}», а по условию (${why}) нужен знак «${task.constraintOp}»!`);
        return;
      }
      if (Math.abs(found.rhsVal - needRhsVal) > 1e-6) {
        showSolverMsg('err', `В ограничении для ${needLhs} неверная правая часть (${found.rhsVal} вместо ${needRhsVal}). Укажите ссылку на ${task.rhsCells[i]}.`);
        return;
      }
    }

    // 7. Проверка целочисленности / двоичности
    const missingInt = task.varCells.some((_, idx) => {
      const hasBin = expandedVarConstraints.some(v => v.varIndex === idx && v.op === 'бин');
      const hasInt = expandedVarConstraints.some(v => v.varIndex === idx && v.op === 'цел');
      if (task.varType === 'бин') {
        return task.allowIntAlternative ? !(hasBin || hasInt) : !hasBin;
      }
      return !(hasInt || hasBin);
    });
    if (missingInt) {
      const needLabel = task.varType === 'бин' ? 'бин (двоичное)' : 'цел (целое)';
      showSolverMsg('err', `Не задано условие целочисленности для всех переменных! Добавьте ограничение ${task.varCells[0]}:${task.varCells[task.varCells.length - 1]} = ${needLabel}.`);
      return;
    }

    // 8. Проверка неотрицательности
    const allNonNeg = state.solver.nonNeg || task.varCells.every((_, idx) =>
      expandedVarConstraints.some(v => v.varIndex === idx && (v.op === 'бин' || (v.op === '>=' && v.rhs >= 0)))
    );
    if (!allNonNeg) {
      showSolverMsg('err', 'Поставьте галочку «Сделать переменные без ограничений неотрицательными» (или добавьте >= 0 для каждой переменной)!');
      return;
    }

    // 9. Реальный запуск солвера на пользовательских формулах!
    const sol = M.solveOptimization({
      numVars: task.varCells.length,
      sense: state.solver.sense,
      targetVal: state.solver.targetVal,
      nonNegative: state.solver.nonNeg,
      varConstraints: expandedVarConstraints,
      evalWithVars: xArr => {
        const map = {};
        task.varCells.forEach((vk, i) => { map[vk] = xArr[i]; });
        const comp = sheet.recalculate(map);
        return {
          obj: comp[objNorm].value,
          constraints: expandedRowConstraints.map(rc => ({
            lhs: comp[rc.lhsKey].value,
            op: rc.op,
            rhs: rc.rhsVal
          }))
        };
      }
    });

    if (!sol.found) {
      showSolverMsg('err', `Поиск решения не смог найти ответ: ${sol.reason}`);
      return;
    }

    // Записываем найденный ответ в жёлтые ячейки и пересчитываем лист!
    task.varCells.forEach((vk, i) => {
      sheet.userNumbers[vk] = sol.x[i];
    });
    sheet.recalculate();
    sheet.render();
    sheet.syncFormulaBar();

    // Проверяем совпадение с оптимальным F
    if (Math.abs(sol.obj - task.expectedF) <= 1e-4) {
      if (!state.progress.lp[task.id]) state.progress.lp[task.id] = {};
      state.progress.lp[task.id][state.lpMethod] = true;
      saveProgress();
      renderLPTaskSelector();
      updateLPMethodUI();
      updateLPChecklist(true);
      closeSolverModal();

      const otherMethod = state.lpMethod === 'normal' ? 'Матричный (МУМНОЖ)' : 'Обычный / СУММПРОИЗВ';
      const bothDone = state.progress.lp[task.id].normal && state.progress.lp[task.id].matrix;
      const bonusNote = bothDone
        ? ' Вы решили эту задачу ОБОИМИ способами — переходите к следующей задаче!'
        : ` Теперь попробуйте переключить способ сверху на «${otherMethod}» и решить эту же задачу вторым способом!`;

      const binTip = (task.id === 'invest-photo1' && expandedVarConstraints.every(v => v.op !== 'бин'))
        ? ' (Совет: для проектов лучше использовать «бин», чтобы проект нельзя было выбрать дважды.)'
        : '';

      setFeedback(
        'lpFeedback',
        'ok',
        `🎉 Решение найдено! Оптимум: x = (${sol.x.join('; ')}), F = ${formatNum(sol.obj)}.${binTip}${bonusNote}`
      );
    } else {
      showSolverMsg('err', `Получен ответ F = ${formatNum(sol.obj)}, но оптимальное значение F = ${task.expectedF}. Перепроверьте ограничения!`);
    }
  }

  // =========================================================
  //  МОДУЛЬ 2: МАТРИЦЫ И СЛАУ (AX = B)
  // =========================================================

  function currentSlaeTask() {
    return state.slaeTasks[state.slaeTaskIndex];
  }

  function renderSlaeTaskSelector() {
    const container = document.getElementById('slaeTaskSelector');
    container.innerHTML = '';
    state.slaeTasks.forEach((task, idx) => {
      const btn = document.createElement('button');
      btn.className = 'task-pill' + (idx === state.slaeTaskIndex ? ' active' : '');
      const prog = state.progress.slae[task.id] || {};
      btn.innerHTML = `
        <span>${task.title}</span>
        <span class="pill-checks">
          <span class="mini-chk ${prog.matrix ? 'done' : ''}" title="Матричный способ (МОБР + МУМНОЖ)">М</span>
          <span class="mini-chk ${prog.cramer ? 'done' : ''}" title="Метод Крамера (МОПРЕД)">К</span>
        </span>
      `;
      btn.onclick = () => {
        state.slaeTaskIndex = idx;
        loadCurrentSlaeTask();
      };
      container.appendChild(btn);
    });
  }

  function formatEquationRow(row, rhs) {
    let s = '';
    row.forEach((coeff, j) => {
      if (coeff === 0) return;
      const sign = coeff < 0 ? ' − ' : (s === '' ? '' : ' + ');
      const absC = Math.abs(coeff);
      s += `${sign}${absC === 1 ? '' : absC}x${j + 1}`;
    });
    return `${s || '0'} = ${rhs}`;
  }

  function loadCurrentSlaeTask() {
    const task = currentSlaeTask();
    const n = task.size;
    renderSlaeTaskSelector();

    document.getElementById('slaeTitle').textContent = task.title;
    document.getElementById('slaeSizeTag').textContent = `${n}×${n}`;
    document.getElementById('slaeEquations').innerHTML = task.A
      .map((row, i) => `<div>${formatEquationRow(row, task.B[i])}</div>`)
      .join('');

    document.querySelectorAll('#slaeMethodPills .method-pill').forEach(btn => {
      btn.classList.toggle('active', btn.dataset.method === state.slaeMethod);
    });

    const prog = state.progress.slae[task.id] || {};
    document.getElementById('slaeMethodStatus').textContent = prog[state.slaeMethod] ? '✓ Способ отработан!' : '';

    const staticCells = {};
    const roles = {};
    const placeholders = {};
    let rows, cols, defaultSel, tipHtml, hintHtml, checklistHtml;

    const aRange = `A2:${M.indexToCol(n - 1)}${n + 1}`;
    const bCol = M.indexToCol(n + 1); // D для 2x2, E для 3x3
    const bRange = `${bCol}2:${bCol}${n + 1}`;

    // Заполняем исходную матрицу A и столбец B
    staticCells.A1 = { text: `Матрица A (${aRange})`, style: 'title' };
    staticCells[`${bCol}1`] = { text: `Столбец B`, style: 'title' };
    for (let r = 0; r < n; r++) {
      for (let c = 0; c < n; c++) {
        staticCells[`${M.indexToCol(c)}${r + 2}`] = { value: task.A[r][c], style: 'td-num' };
      }
      staticCells[`${bCol}${r + 2}`] = { value: task.B[r], style: 'td-num-bold' };
    }

    if (state.slaeMethod === 'matrix') {
      const invStartRow = n + 4; // 6 для 2x2, 7 для 3x3
      const invEndRow = invStartRow + n - 1;
      const invRange = `A${invStartRow}:${M.indexToCol(n - 1)}${invEndRow}`;
      const xRange = `${bCol}${invStartRow}:${bCol}${invEndRow}`;

      staticCells[`A${invStartRow - 1}`] = { text: `Обратная матрица A⁻¹ (${invRange})`, style: 'section' };
      staticCells[`${bCol}${invStartRow - 1}`] = { text: `Ответ X (${xRange})`, style: 'section' };

      for (let r = 0; r < n; r++) {
        for (let c = 0; c < n; c++) {
          const k = `${M.indexToCol(c)}${invStartRow + r}`;
          roles[k] = 'target';
          placeholders[k] = (r === 0 && c === 0) ? 'МОБР...' : '·';
        }
        const xk = `${bCol}${invStartRow + r}`;
        roles[xk] = 'target-alt';
        placeholders[xk] = r === 0 ? 'МУМНОЖ' : '↓';
      }

      rows = invEndRow + 1;
      cols = n + 2;
      defaultSel = { start: `A${invStartRow}`, end: `${M.indexToCol(n - 1)}${invEndRow}` };
      tipHtml = `💡 <strong>Шаг 1:</strong> Выделите синий квадрат <code>${invRange}</code> → введите <code>=МОБР(${aRange})</code> → нажмите <strong>Ctrl+Shift+Enter</strong>. <strong>Шаг 2:</strong> Выделите зелёный столбец <code>${xRange}</code> → <code>=МУМНОЖ(${invRange};${bRange})</code> → <strong>Ctrl+Shift+Enter</strong>.`;
      hintHtml = `1) Обратная матрица в <code>${invRange}</code>: <code>=МОБР(${aRange})</code> + <strong>Ctrl+Shift+Enter</strong>.<br/>2) Корни X в <code>${xRange}</code>: <code>=МУМНОЖ(${invRange};${bRange})</code> + <strong>Ctrl+Shift+Enter</strong>.`;
      checklistHtml = `
        <li id="chk-slae-1"><span class="chk-icon">○</span> Обратная матрица A⁻¹ в <code>${invRange}</code> через <code>МОБР</code> (CSE)</li>
        <li id="chk-slae-2"><span class="chk-icon">○</span> Вектор ответов X в <code>${xRange}</code> через <code>МУМНОЖ</code> (CSE)</li>
      `;
      state.slaeMeta = { invRange, xRange, aRange, bRange };
    } else {
      // Метод Крамера: раскладываем вспомогательные матрицы A1..An справа/снизу
      const matStartRow = n + 4;
      const matEndRow = matStartRow + n - 1;
      const auxRanges = [];

      for (let i = 0; i < n; i++) {
        const startCol = i * (n + 1);
        const cStartL = M.indexToCol(startCol);
        const cEndL = M.indexToCol(startCol + n - 1);
        const rStr = `${cStartL}${matStartRow}:${cEndL}${matEndRow}`;
        auxRanges.push(rStr);
        staticCells[`${cStartL}${matStartRow - 1}`] = { text: `A${i + 1} (ст.${i + 1}←B)`, style: 'section' };
        for (let r = 0; r < n; r++) {
          for (let c = 0; c < n; c++) {
            const val = c === i ? task.B[r] : task.A[r][c];
            staticCells[`${M.indexToCol(startCol + c)}${matStartRow + r}`] = {
              value: val,
              style: c === i ? 'td-num-bold' : 'td-num'
            };
          }
        }
      }

      const detRowStart = matEndRow + 2;
      staticCells[`A${detRowStart}`] = { text: 'Определитель Δ', style: 'td-bold' };
      const detCell = `B${detRowStart}`;
      roles[detCell] = 'target';
      placeholders[detCell] = '=МОПРЕД(...)';

      const auxDetCells = [];
      const xCells = [];
      for (let i = 0; i < n; i++) {
        const r = detRowStart + 1 + i;
        staticCells[`A${r}`] = { text: `Δ${i + 1}`, style: 'td-label' };
        const dk = `B${r}`;
        roles[dk] = 'target';
        placeholders[dk] = '=МОПРЕД(...)';
        auxDetCells.push(dk);

        staticCells[`C${r}`] = { text: `x${i + 1} = Δ${i + 1}/Δ`, style: 'td-bold' };
        const xk = `D${r}`;
        roles[xk] = 'target-alt';
        placeholders[xk] = `=${dk}/${detCell}`;
        xCells.push(xk);
      }

      rows = detRowStart + n + 1;
      cols = Math.max(n * (n + 1) - 1, 5);
      defaultSel = { start: detCell, end: detCell };
      tipHtml = `💡 Посчитайте главный определитель <code>Δ</code> в <code>${detCell}</code> через <code>=МОПРЕД(${aRange})</code>, затем вспомогательные <code>Δ1..Δ${n}</code> для матриц A1..A${n}, а в зелёных ячейках поделите <code>=Δi/Δ</code> (здесь достаточно обычного Enter!).`;
      hintHtml = `• Главный Δ (${detCell}): <code>=МОПРЕД(${aRange})</code><br/>` +
        auxRanges.map((ar, i) => `• Δ${i + 1} (${auxDetCells[i]}): <code>=МОПРЕД(${ar})</code> → x${i + 1} (${xCells[i]}): <code>=${auxDetCells[i]}/${detCell}</code>`).join('<br/>');
      checklistHtml = `
        <li id="chk-slae-1"><span class="chk-icon">○</span> Главный определитель Δ (${detCell}) и Δ1..Δ${n} через <code>МОПРЕД</code></li>
        <li id="chk-slae-2"><span class="chk-icon">○</span> Вычислены корни x1..x${n} делением <code>Δi / Δ</code></li>
      `;
      state.slaeMeta = { aRange, auxRanges, detCell, auxDetCells, xCells };
    }

    document.getElementById('slaeSheetTip').innerHTML = tipHtml;
    document.getElementById('slaeHintText').innerHTML = hintHtml;
    document.getElementById('slaeChecklist').innerHTML = checklistHtml;

    state.slaeSheet = new ExcelSheet({
      id: 'slae',
      rows,
      cols,
      staticCells,
      roles,
      placeholders,
      defaultSelection: defaultSel,
      tableEl: document.getElementById('slaeGrid'),
      nameBoxEl: document.getElementById('slaeNameBox'),
      formulaInputEl: document.getElementById('slaeFormulaInput'),
      onChange: () => checkSlaeProgress(false),
      onFeedback: (type, msg) => setFeedback('slaeFeedback', type, msg)
    });

    setFeedback('slaeFeedback', 'neutral', 'Введите нужные матричные формулы и нажмите «Проверить решение».');
  }

  function checkSlaeProgress(showFeedback = true) {
    const task = currentSlaeTask();
    const sh = state.slaeSheet;
    const meta = state.slaeMeta;
    const n = task.size;

    let step1Ok = false;
    let step2Ok = false;
    let errMsg = '';
    sh.cellStatus = {};

    if (state.slaeMethod === 'matrix') {
      const invR = M.parseRange(meta.invRange);
      const xR = M.parseRange(meta.xRange);

      step1Ok = true;
      for (let r = 0; r < n; r++) {
        for (let c = 0; c < n; c++) {
          const k = invR.cells[r][c];
          const f = sh.userFormulas[k];
          const val = sh.computed[k]?.value;
          const ok = f && f.isCSE && (f.formula.toUpperCase().includes('МОБР') || f.formula.toUpperCase().includes('MINVERSE')) &&
            !sh.computed[k]?.error && Math.abs(val - task.invA[r][c]) < 1e-4;
          if (!ok) {
            step1Ok = false;
            if (showFeedback) sh.cellStatus[k] = 'err';
          } else if (showFeedback) {
            sh.cellStatus[k] = 'ok';
          }
        }
      }
      if (!step1Ok) {
        errMsg = `Проверьте обратную матрицу A⁻¹ в ${meta.invRange}: выделите весь блок ${meta.invRange}, введите =МОБР(${meta.aRange}) и нажмите Ctrl+Shift+Enter.`;
      }

      step2Ok = true;
      for (let r = 0; r < n; r++) {
        const k = xR.cells[r][0];
        const f = sh.userFormulas[k];
        const val = sh.computed[k]?.value;
        const ok = f && f.isCSE && (f.formula.toUpperCase().includes('МУМНОЖ') || f.formula.toUpperCase().includes('MMULT')) &&
          !sh.computed[k]?.error && Math.abs(val - task.xTrue[r]) < 1e-4;
        if (!ok) {
          step2Ok = false;
          if (showFeedback) sh.cellStatus[k] = 'err';
        } else if (showFeedback) {
          sh.cellStatus[k] = 'ok';
        }
      }
      if (step1Ok && !step2Ok) {
        errMsg = `Обратная матрица верна! Теперь выделите ${meta.xRange}, введите =МУМНОЖ(${meta.invRange};${meta.bRange}) и нажмите Ctrl+Shift+Enter.`;
      }
    } else {
      // Метод Крамера
      const checkDet = (cellKey, expected) => {
        const f = sh.userFormulas[cellKey];
        const comp = sh.computed[cellKey];
        return Boolean(f && (f.formula.toUpperCase().includes('МОПРЕД') || f.formula.toUpperCase().includes('MDETERM')) &&
          !comp?.error && Math.abs(comp.value - expected) < 1e-4);
      };

      step1Ok = checkDet(meta.detCell, task.det) &&
        meta.auxDetCells.every((k, i) => checkDet(k, task.dets[i]));

      if (showFeedback) {
        sh.cellStatus[meta.detCell] = checkDet(meta.detCell, task.det) ? 'ok' : 'err';
        meta.auxDetCells.forEach((k, i) => {
          sh.cellStatus[k] = checkDet(k, task.dets[i]) ? 'ok' : 'err';
        });
      }
      if (!step1Ok) {
        errMsg = `Проверьте определители (Δ и Δ1..Δ${n}) — каждый должен быть посчитан функцией =МОПРЕД(...).`;
      }

      step2Ok = meta.xCells.every((k, i) => {
        const f = sh.userFormulas[k];
        const comp = sh.computed[k];
        const ok = Boolean(f && f.formula.includes('/') && !comp?.error && Math.abs(comp.value - task.xTrue[i]) < 1e-4);
        if (showFeedback) sh.cellStatus[k] = ok ? 'ok' : 'err';
        return ok;
      });
      if (step1Ok && !step2Ok) {
        errMsg = `Определители верны! Теперь в зелёных ячейках поделите Δi на Δ (например, =${meta.auxDetCells[0]}/${meta.detCell}).`;
      }
    }

    const setLi = (id, ok) => {
      const li = document.getElementById(id);
      if (!li) return;
      li.className = ok ? 'done' : '';
      li.querySelector('.chk-icon').textContent = ok ? '✓' : '○';
    };
    setLi('chk-slae-1', step1Ok);
    setLi('chk-slae-2', step2Ok);

    if (showFeedback) sh.render();

    if (step1Ok && step2Ok) {
      if (!state.progress.slae[task.id]) state.progress.slae[task.id] = {};
      state.progress.slae[task.id][state.slaeMethod] = true;
      saveProgress();
      renderSlaeTaskSelector();
      document.getElementById('slaeMethodStatus').textContent = '✓ Способ отработан!';
      if (showFeedback) {
        const other = state.slaeMethod === 'matrix' ? 'Метод Крамера (МОПРЕД)' : 'Матричный (МОБР + МУМНОЖ)';
        setFeedback('slaeFeedback', 'ok', `🎉 Отлично! Система решена верно: X = (${task.xTrue.join('; ')}). Попробуйте теперь решить её вторым способом — «${other}»!`);
      }
    } else if (showFeedback) {
      setFeedback('slaeFeedback', 'err', errMsg);
    }
  }

  function autoFillSlae() {
    const sh = state.slaeSheet;
    const meta = state.slaeMeta;
    sh.userFormulas = {};

    if (state.slaeMethod === 'matrix') {
      const invR = M.parseRange(meta.invRange);
      const xR = M.parseRange(meta.xRange);
      for (let r = 0; r < invR.rows; r++) {
        for (let c = 0; c < invR.cols; c++) {
          sh.userFormulas[invR.cells[r][c]] = {
            formula: `=МОБР(${meta.aRange})`,
            isCSE: true,
            groupRange: meta.invRange,
            ar: r, ac: c
          };
        }
      }
      for (let r = 0; r < xR.rows; r++) {
        sh.userFormulas[xR.cells[r][0]] = {
          formula: `=МУМНОЖ(${meta.invRange};${meta.bRange})`,
          isCSE: true,
          groupRange: meta.xRange,
          ar: r, ac: 0
        };
      }
    } else {
      sh.userFormulas[meta.detCell] = { formula: `=МОПРЕД(${meta.aRange})`, isCSE: false };
      meta.auxDetCells.forEach((dk, i) => {
        sh.userFormulas[dk] = { formula: `=МОПРЕД(${meta.auxRanges[i]})`, isCSE: false };
        sh.userFormulas[meta.xCells[i]] = { formula: `=${dk}/${meta.detCell}`, isCSE: false };
      });
    }

    sh.recalculate();
    sh.render();
    sh.syncFormulaBar();
    checkSlaeProgress(true);
  }

  // =========================================================
  //  МОДУЛЬ 3: БЛИЦ-ТЕСТ
  // =========================================================

  function renderQuiz() {
    const questions = M.QUIZ_QUESTIONS;
    const total = questions.length;
    const answeredCount = Object.keys(state.quizAnswered).length;
    const correctCount = Object.entries(state.quizAnswered).filter(
      ([idx, opt]) => questions[Number(idx)].correct === opt
    ).length;

    document.getElementById('quizScoreText').textContent = `Верно: ${correctCount} из ${total}`;
    document.getElementById('quizNavBadge').textContent = `${correctCount}/${total}`;
    document.getElementById('quizProgressFill').style.width = `${Math.round((answeredCount / total) * 100)}%`;

    const card = document.getElementById('quizCard');
    if (state.quizFinished) {
      if (correctCount > state.progress.quizBest) {
        state.progress.quizBest = correctCount;
        saveProgress();
      }
      const verdict = correctCount >= 13
        ? 'Отличный результат! Вы готовы к контрольной в Excel.'
        : correctCount >= 9
          ? 'Неплохо, но лучше просмотреть шпаргалку и перепройти сложные вопросы.'
          : 'Обязательно изучите вкладку «Шпаргалка» и повторите тест ещё раз!';

      card.innerHTML = `
        <div class="quiz-q-num">Результат блиц-теста</div>
        <h3 class="quiz-q-text">Вы ответили верно на ${correctCount} из ${total} вопросов (${Math.round((correctCount / total) * 100)}%)</h3>
        <p>${verdict}</p>
        <div class="quiz-nav-row">
          <button class="btn btn-primary" id="btnQuizRetryInner">↺ Пройти тест заново</button>
        </div>
      `;
      document.getElementById('btnQuizRetryInner').onclick = restartQuiz;
      return;
    }

    const q = questions[state.quizIndex];
    const chosen = state.quizAnswered[state.quizIndex];
    const isAnswered = chosen !== undefined;

    card.innerHTML = `
      <div class="quiz-q-num">Вопрос ${state.quizIndex + 1} из ${total}</div>
      <div class="quiz-q-text">${q.q}</div>
      <div class="quiz-options" id="quizOptionsBox"></div>
      ${isAnswered ? `<div class="quiz-explain"><strong>Пояснение:</strong> ${q.explain}</div>` : ''}
      <div class="quiz-nav-row">
        ${isAnswered ? `<button class="btn btn-primary" id="btnQuizNext">${state.quizIndex === total - 1 ? 'Показать итог →' : 'Следующий вопрос →'}</button>` : ''}
      </div>
    `;

    const optBox = document.getElementById('quizOptionsBox');
    q.options.forEach((optText, oIdx) => {
      const btn = document.createElement('button');
      btn.className = 'quiz-opt';
      btn.textContent = optText;
      btn.disabled = isAnswered;
      if (isAnswered) {
        if (oIdx === q.correct) btn.classList.add('correct');
        else if (oIdx === chosen) btn.classList.add('wrong');
      }
      btn.onclick = () => {
        state.quizAnswered[state.quizIndex] = oIdx;
        renderQuiz();
      };
      optBox.appendChild(btn);
    });

    const nextBtn = document.getElementById('btnQuizNext');
    if (nextBtn) {
      nextBtn.onclick = () => {
        if (state.quizIndex === total - 1) state.quizFinished = true;
        else state.quizIndex++;
        renderQuiz();
      };
    }
  }

  function restartQuiz() {
    state.quizIndex = 0;
    state.quizAnswered = {};
    state.quizFinished = false;
    renderQuiz();
  }

  // =========================================================
  //  ОБЩАЯ НАВИГАЦИЯ, РЕЖИМ КОНТРОЛЬНОЙ И ПРОГРЕСС
  // =========================================================

  function updateGlobalProgressUI() {
    let solvedMethods = 0;
    Object.values(state.progress.lp).forEach(p => {
      if (p.normal) solvedMethods++;
      if (p.matrix) solvedMethods++;
    });
    Object.values(state.progress.slae).forEach(p => {
      if (p.matrix) solvedMethods++;
      if (p.cramer) solvedMethods++;
    });
    document.getElementById('globalProgress').textContent = `Решено способов: ${solvedMethods}`;
  }

  function setMode(mode) {
    state.mode = mode;
    document.querySelectorAll('.mode-btn').forEach(b => {
      b.classList.toggle('active', b.dataset.mode === mode);
    });
    const isExam = mode === 'exam';
    document.getElementById('lpHintsCard').classList.toggle('hidden', isExam);
    document.getElementById('lpOrientationNote').classList.toggle('hidden', isExam);
    document.getElementById('slaeHintsCard').classList.toggle('hidden', isExam);
    document.getElementById('examTimer').classList.toggle('hidden', !isExam);

    if (state.examInterval) clearInterval(state.examInterval);
    if (isExam) {
      state.examSeconds = 0;
      updateTimerText();
      state.examInterval = setInterval(() => {
        state.examSeconds++;
        updateTimerText();
      }, 1000);
    }
  }

  function updateTimerText() {
    const mm = String(Math.floor(state.examSeconds / 60)).padStart(2, '0');
    const ss = String(state.examSeconds % 60).padStart(2, '0');
    document.getElementById('examTimer').textContent = `⏱ ${mm}:${ss}`;
  }

  // === ПРИВЯЗКА ВСЕХ СОБЫТИЙ ИНТЕРФЕЙСА ===

  function initEvents() {
    // Главные вкладки
    document.querySelectorAll('.nav-tab').forEach(btn => {
      btn.onclick = () => {
        state.activeTab = btn.dataset.tab;
        document.querySelectorAll('.nav-tab').forEach(b => {
          const act = b === btn;
          b.classList.toggle('active', act);
          b.setAttribute('aria-selected', String(act));
        });
        document.querySelectorAll('.tab-panel').forEach(p => {
          p.classList.toggle('active', p.id === `tab-${state.activeTab}`);
        });
      };
    });

    // Режим Обучение / Контрольная
    document.querySelectorAll('.mode-btn').forEach(btn => {
      btn.onclick = () => setMode(btn.dataset.mode);
    });

    // Кнопки быстрой вставки функций
    document.querySelectorAll('.chip-btn').forEach(btn => {
      btn.onclick = () => {
        const target = btn.dataset.target;
        const fn = btn.dataset.insertFn;
        const inp = document.getElementById(target === 'lp' ? 'lpFormulaInput' : 'slaeFormulaInput');
        if (!inp.value.trim().startsWith('=')) inp.value = '=' + fn;
        else inp.value += fn;
        inp.focus();
      };
    });

    // Переключение способов ЗЛП
    document.querySelectorAll('#lpMethodPills .method-pill').forEach(btn => {
      btn.onclick = () => {
        state.lpMethod = btn.dataset.method;
        loadCurrentLPTask();
      };
    });

    // Генерация случайной задачи ЗЛП
    document.getElementById('btnGenLP').onclick = () => {
      const newTask = M.generateRandomLPTask();
      // Заменяем предыдущую сгенерированную, чтобы не раздувать список
      const existingGenIdx = state.lpTasks.findIndex(t => t.badge === 'Генератор');
      if (existingGenIdx !== -1) {
        state.lpTasks[existingGenIdx] = newTask;
        state.lpTaskIndex = existingGenIdx;
      } else {
        state.lpTasks.push(newTask);
        state.lpTaskIndex = state.lpTasks.length - 1;
      }
      loadCurrentLPTask();
    };

    // Кнопки панели ЗЛП
    document.getElementById('btnOpenSolver').onclick = openSolverModal;
    document.getElementById('btnCheckLP').onclick = () => {
      const res = updateLPChecklist(true);
      if (res.objOk && res.lhsOk) {
        setFeedback('lpFeedback', 'ok', '✓ Все формулы на листе верны! Теперь нажмите зелёную кнопку «⚙ Данные → Поиск решения» и найдите ответ.');
      } else {
        setFeedback('lpFeedback', 'err', !res.objOk ? res.objMsg : res.lhsMsg);
      }
    };
    document.getElementById('btnResetLP').onclick = loadCurrentLPTask;

    // Подсказки ЗЛП
    const showHint = key => {
      const out = document.getElementById('lpHintOutput');
      out.textContent = currentLPTask().hints[state.lpMethod][key];
      out.classList.remove('hidden');
    };
    document.getElementById('btnHintObj').onclick = () => showHint('obj');
    document.getElementById('btnHintLhs').onclick = () => showHint('lhs');
    document.getElementById('btnHintSolver').onclick = () => showHint('solver');
    document.getElementById('btnAutoFillLP').onclick = autoFillLPFormulas;

    // События модального окна Поиска решения
    document.getElementById('solverCloseX').onclick = closeSolverModal;
    document.getElementById('btnCloseSolver').onclick = closeSolverModal;
    document.getElementById('btnRunSolver').onclick = runSolverAction;

    document.querySelectorAll('input[name="solverSense"]').forEach(r => {
      r.onchange = () => {
        document.getElementById('solverTargetVal').disabled = r.value !== 'val';
      };
    });

    document.getElementById('addCOp').onchange = e => {
      const op = e.target.value;
      const rhsInp = document.getElementById('addCRhs');
      if (op === 'цел') {
        rhsInp.value = 'целое';
        rhsInp.disabled = true;
      } else if (op === 'бин') {
        rhsInp.value = 'двоичное';
        rhsInp.disabled = true;
      } else {
        if (rhsInp.value === 'целое' || rhsInp.value === 'двоичное') rhsInp.value = '';
        rhsInp.disabled = false;
      }
    };

    document.getElementById('btnAddConstraintOpen').onclick = () => {
      document.getElementById('addConstraintBox').classList.remove('hidden');
      document.getElementById('addCLhs').focus();
    };
    document.getElementById('btnCancelAddConstraint').onclick = () => {
      document.getElementById('addConstraintBox').classList.add('hidden');
    };
    document.getElementById('btnConfirmAddConstraint').onclick = () => {
      const lhs = document.getElementById('addCLhs').value.trim();
      const op = document.getElementById('addCOp').value;
      const rhs = document.getElementById('addCRhs').value.trim();
      if (!lhs) {
        showSolverMsg('err', 'Введите ссылку на ячейку или диапазон слева (например, $A$15:$A$17).');
        return;
      }
      if (op !== 'цел' && op !== 'бин' && !rhs) {
        showSolverMsg('err', 'Введите правую часть ограничения (например, $C$15:$C$17 или 0).');
        return;
      }
      state.solver.constraints.push({ lhs, op, rhs });
      document.getElementById('addCLhs').value = '';
      if (op !== 'цел' && op !== 'бин') document.getElementById('addCRhs').value = '';
      document.getElementById('addConstraintBox').classList.add('hidden');
      document.getElementById('solverDialogMsg').classList.add('hidden');
      renderSolverConstraints();
    };

    document.getElementById('btnDelConstraint').onclick = () => {
      if (state.solver.selectedConstraintIdx >= 0) {
        state.solver.constraints.splice(state.solver.selectedConstraintIdx, 1);
        state.solver.selectedConstraintIdx = -1;
        renderSolverConstraints();
      }
    };

    document.getElementById('btnResetSolver').onclick = () => {
      state.solver.constraints = [];
      state.solver.selectedConstraintIdx = -1;
      document.getElementById('solverObjInput').value = '';
      document.getElementById('solverVarsInput').value = '';
      document.getElementById('solverDialogMsg').classList.add('hidden');
      renderSolverConstraints();
    };

    // Вкладка 2: СЛАУ
    document.querySelectorAll('#slaeMethodPills .method-pill').forEach(btn => {
      btn.onclick = () => {
        state.slaeMethod = btn.dataset.method;
        loadCurrentSlaeTask();
      };
    });
    document.getElementById('btnCheckSlae').onclick = () => checkSlaeProgress(true);
    document.getElementById('btnResetSlae').onclick = loadCurrentSlaeTask;
    document.getElementById('btnAutoFillSlae').onclick = autoFillSlae;

    const addRandomSlae = size => {
      const g = M.generateSlaeTask(size);
      const task = {
        id: `slae-gen-${size}-${Date.now()}`,
        title: `Случайная ${size}×${size}`,
        ...g
      };
      const existing = state.slaeTasks.findIndex(t => t.id.startsWith(`slae-gen-${size}-`));
      if (existing !== -1) {
        state.slaeTasks[existing] = task;
        state.slaeTaskIndex = existing;
      } else {
        state.slaeTasks.push(task);
        state.slaeTaskIndex = state.slaeTasks.length - 1;
      }
      loadCurrentSlaeTask();
    };
    document.getElementById('btnGenSlae2').onclick = () => addRandomSlae(2);
    document.getElementById('btnGenSlae3').onclick = () => addRandomSlae(3);

    // Вкладка 3: Блиц-тест
    document.getElementById('btnRestartQuiz').onclick = restartQuiz;
  }

  // === ЗАПУСК ===
  initEvents();
  updateGlobalProgressUI();
  loadCurrentLPTask();
  loadCurrentSlaeTask();
  renderQuiz();
})();
