let currentModuleIdx = 0;
let currentLessonIdx = 0;
let selectedCell = "A1";
let sheetData = {};
let completedLessons = JSON.parse(localStorage.getItem("excel_logistics_done") || "[]");
let failedAttempts = 0;
let inlineInputActive = null;

// Переменные для протягивания формул мышкой (Fill Handle)
let isDraggingFill = false;
let dragStartAddr = null;
let dragTargetAddrs = [];

const COL_LETTERS = ["A", "B", "C", "D", "E", "F", "G", "H"];

const FORMULA_HINTS = {
    "СУММ": "СУММ(начало:конец) — складывает все числа в диапазоне. Пример: =СУММ(D2:D4)",
    "SUM": "SUM(начало:конец) — складывает все числа в диапазоне. Пример: =SUM(D2:D4)",
    "СРЗНАЧ": "СРЗНАЧ(начало:конец) — среднее арифметическое чисел в диапазоне.",
    "AVERAGE": "AVERAGE(начало:конец) — среднее арифметическое чисел в диапазоне.",
    "МИН": "МИН(начало:конец) — находит минимальное число (например, лучшую ставку).",
    "MIN": "MIN(начало:конец) — находит минимальное число в диапазоне.",
    "МАКС": "МАКС(начало:конец) — находит максимальное число в диапазоне.",
    "MAX": "MAX(начало:конец) — находит максимальное число в диапазоне.",
    "СЧЁТ": "СЧЁТ(начало:конец) — считает количество ячеек с числами.",
    "СЧЕТ": "СЧЁТ(начало:конец) — считает количество ячеек с числами.",
    "COUNT": "COUNT(начало:конец) — считает количество ячеек с числами.",
    "СЧЁТЗ": "СЧЁТЗ(начало:конец) — считает все непустые ячейки (и числа, и текст).",
    "COUNTA": "COUNTA(начало:конец) — считает все непустые ячейки.",
    "ОКРУГЛ": "ОКРУГЛ(число; знаки) — математическое округление. Для копеек ставьте 2. Пример: =ОКРУГЛ(B2; 2)",
    "ROUND": "ROUND(число; знаки) — математическое округление. Пример: =ROUND(B2; 2)",
    "ОКРУГЛВВЕРХ": "ОКРУГЛВВЕРХ(число; 0) — округление в большую сторону до целого (паллеты, фуры).",
    "ROUNDUP": "ROUNDUP(число; 0) — округление в большую сторону до целого.",
    "ОКРУГЛВНИЗ": "ОКРУГЛВНИЗ(число; 0) — округление в меньшую сторону (отбрасывает дробную часть).",
    "ROUNDDOWN": "ROUNDDOWN(число; 0) — округление в меньшую сторону.",
    "ЕСЛИ": "ЕСЛИ(условие; если_да; если_нет) — проверка условия. Пример: =ЕСЛИ(B2<10; \"Заказать\"; \"Норма\")",
    "IF": "IF(условие; если_да; если_нет) — проверка условия.",
    "СЖПРОБЕЛЫ": "СЖПРОБЕЛЫ(текст) — удаляет лишние пробелы в начале, конце и внутри текста.",
    "TRIM": "TRIM(текст) — удаляет лишние пробелы в тексте."
};

document.addEventListener("DOMContentLoaded", () => {
    initModuleSelect();
    loadLesson(0, 0);
    setupEventListeners();
    updateProgress();

    // Показываем приветственный мини-тур при первом посещении
    if (!localStorage.getItem("excel_logistics_tour_seen")) {
        document.getElementById("tour-modal").classList.remove("hidden");
    }
});

function initModuleSelect() {
    const select = document.getElementById("module-select");
    select.innerHTML = "";
    COURSE_MODULES.forEach((mod, idx) => {
        const opt = document.createElement("option");
        opt.value = idx;
        opt.textContent = mod.title;
        select.appendChild(opt);
    });
}

function loadLesson(modIdx, lessIdx) {
    currentModuleIdx = modIdx;
    currentLessonIdx = lessIdx;
    failedAttempts = 0;
    inlineInputActive = null;

    document.getElementById("module-select").value = modIdx;
    const mod = COURSE_MODULES[modIdx];
    const lesson = mod.lessons[lessIdx];

    // Обновляем пилюли уроков
    const tabsContainer = document.getElementById("lesson-tabs");
    tabsContainer.innerHTML = "";
    mod.lessons.forEach((l, idx) => {
        const btn = document.createElement("button");
        btn.className = "lesson-tab" + (idx === lessIdx ? " active" : "") + (completedLessons.includes(l.id) ? " completed" : "");
        btn.textContent = l.tabTitle;
        btn.onclick = () => loadLesson(modIdx, idx);
        tabsContainer.appendChild(btn);
    });

    // Обновляем кнопки навигации «Предыдущий / Следующий урок»
    const prevBtn = document.getElementById("prev-lesson-btn");
    const nextBtn = document.getElementById("next-lesson-nav-btn");
    prevBtn.disabled = (modIdx === 0 && lessIdx === 0);
    nextBtn.disabled = (modIdx === COURSE_MODULES.length - 1 && lessIdx === mod.lessons.length - 1);

    document.getElementById("lesson-title").textContent = lesson.title;
    document.getElementById("lesson-theory").innerHTML = lesson.theory;
    document.getElementById("lesson-task").innerHTML = lesson.task;
    document.getElementById("show-answer-btn").classList.add("hidden");
    hideFeedback();
    hideFormulaHelper();

    // Скроллим теорию наверх при смене урока
    document.querySelector(".theory-container").scrollTop = 0;

    // Заполняем данные таблицы
    sheetData = {};
    lesson.headers.forEach((h, cIdx) => {
        sheetData[`${COL_LETTERS[cIdx]}1`] = h;
    });
    Object.entries(lesson.initialData).forEach(([cell, val]) => {
        sheetData[cell] = val;
    });

    renderGrid(lesson);

    const targetKeys = Object.keys(lesson.targets);
    const startAddr = targetKeys.length > 0 ? targetKeys[0] : "A2";
    selectCell(startAddr, false);
}

function renderGrid(lesson) {
    const table = document.getElementById("excel-grid");
    table.innerHTML = "";

    const thead = document.createElement("thead");
    const headRow = document.createElement("tr");
    const cornerTh = document.createElement("th");
    cornerTh.className = "row-header";
    headRow.appendChild(cornerTh);

    for (let c = 0; c < lesson.cols; c++) {
        const th = document.createElement("th");
        th.textContent = COL_LETTERS[c];
        headRow.appendChild(th);
    }
    thead.appendChild(headRow);
    table.appendChild(thead);

    const tbody = document.createElement("tbody");
    for (let r = 1; r <= lesson.rows; r++) {
        const tr = document.createElement("tr");
        const rowTh = document.createElement("th");
        rowTh.className = "row-header";
        rowTh.textContent = r;
        tr.appendChild(rowTh);

        for (let c = 0; c < lesson.cols; c++) {
            const addr = `${COL_LETTERS[c]}${r}`;
            const td = document.createElement("td");
            td.dataset.addr = addr;

            if (r === 1) {
                td.classList.add("header-cell");
            } else if (lesson.targets[addr]) {
                td.classList.add("target-cell");
            } else if (lesson.initialData[addr] !== undefined) {
                td.classList.add("readonly-cell");
            }

            // Одиночный клик по ячейке: если в другой ячейке пишется формула — подставляем адрес;
            // иначе выделяем ячейку и сразу открываем редактирование, если она разблокирована!
            td.addEventListener("mousedown", (e) => {
                if (e.target.classList.contains("fill-handle")) return;
                if (inlineInputActive && inlineInputActive.dataset.addr === addr) return;

                const activeInput = inlineInputActive || document.getElementById("formula-input");
                const isEditingFormula = (document.activeElement === activeInput) &&
                                         String(activeInput.value).trim().startsWith("=") &&
                                         addr !== selectedCell;

                if (isEditingFormula) {
                    e.preventDefault();
                    insertCellRefIntoFormula(addr, activeInput);
                    return;
                }

                e.preventDefault();
                selectCell(addr, true);
            });

            // Протягивание формул мышкой (Fill Handle)
            td.addEventListener("mouseenter", () => {
                if (isDraggingFill && dragStartAddr) {
                    updateFillPreview(dragStartAddr, addr);
                }
            });

            tr.appendChild(td);
        }
        tbody.appendChild(tr);
    }
    table.appendChild(tbody);
    recalculateAll();
}

function isCellLocked(addr) {
    const lesson = COURSE_MODULES[currentModuleIdx].lessons[currentLessonIdx];
    return addr.endsWith("1") || (lesson.initialData[addr] !== undefined && !lesson.targets[addr]);
}

function selectCell(addr, autoOpenEditor = true) {
    // Закрываем предыдущий встроенный редактор, если он был открыт
    if (inlineInputActive && inlineInputActive.dataset.addr !== addr) {
        closeInlineEditor(false);
    }

    selectedCell = addr;
    document.querySelectorAll("#excel-grid td").forEach(td => {
        td.classList.toggle("selected", td.dataset.addr === addr);
        const oldHandle = td.querySelector(".fill-handle");
        if (oldHandle) oldHandle.remove();
    });

    document.getElementById("active-cell-label").textContent = addr;

    const formulaInput = document.getElementById("formula-input");
    const locked = isCellLocked(addr);

    formulaInput.value = sheetData[addr] !== undefined ? sheetData[addr] : "";
    formulaInput.disabled = locked;

    const selectedTd = document.querySelector(`#excel-grid td[data-addr="${addr}"]`);
    if (selectedTd && !locked && !inlineInputActive) {
        addFillHandleToCell(selectedTd, addr);
    }

    updateFormulaHelperAndHighlights(formulaInput.value);

    // Сразу открываем редактирование внутри ячейки по одному клику!
    if (!locked && autoOpenEditor && !inlineInputActive) {
        openInlineEditor(addr);
    }
}

function addFillHandleToCell(td, addr) {
    const handle = document.createElement("div");
    handle.className = "fill-handle";
    handle.title = "Потяните вниз или вправо, чтобы протянуть формулу";
    handle.addEventListener("mousedown", (e) => {
        e.stopPropagation();
        e.preventDefault();
        if (inlineInputActive) closeInlineEditor(false);
        isDraggingFill = true;
        dragStartAddr = addr;
        dragTargetAddrs = [addr];
    });
    td.appendChild(handle);
}

// Встроенное редактирование прямо внутри ячейки по одному клику
function openInlineEditor(addr) {
    if (isCellLocked(addr)) return;
    const td = document.querySelector(`#excel-grid td[data-addr="${addr}"]`);
    if (!td || td.querySelector("input")) return;

    const currentVal = sheetData[addr] !== undefined ? String(sheetData[addr]) : "";
    td.textContent = "";

    const input = document.createElement("input");
    input.type = "text";
    input.className = "inline-cell-editor";
    input.dataset.addr = addr;
    input.value = currentVal;

    input.addEventListener("input", (e) => {
        sheetData[addr] = e.target.value;
        document.getElementById("formula-input").value = e.target.value;
        updateFormulaHelperAndHighlights(e.target.value);
    });

    input.addEventListener("keydown", (e) => {
        if (e.key === "F4") {
            e.preventDefault();
            toggleAbsoluteRefInInput(input);
        } else if (e.key === "Enter") {
            e.preventDefault();
            closeInlineEditor(true);
        } else if (e.key === "Escape") {
            e.preventDefault();
            closeInlineEditor(false);
        } else if (e.key === "Tab") {
            e.preventDefault();
            closeInlineEditor(false);
            moveSelectionByArrow("ArrowRight");
        }
    });

    input.addEventListener("blur", () => {
        // Небольшая задержка, чтобы успел отработать клик по другой ячейке при вводе формулы
        setTimeout(() => {
            if (inlineInputActive === input && document.activeElement !== input) {
                closeInlineEditor(false);
            }
        }, 120);
    });

    td.appendChild(input);
    inlineInputActive = input;
    input.focus();
    input.setSelectionRange(input.value.length, input.value.length);
}

function closeInlineEditor(moveDown = false) {
    if (!inlineInputActive) return;
    const addr = inlineInputActive.dataset.addr;
    inlineInputActive = null;

    recalculateAll();
    const td = document.querySelector(`#excel-grid td[data-addr="${addr}"]`);
    if (td && addr === selectedCell && !isCellLocked(addr)) {
        addFillHandleToCell(td, addr);
    }

    if (moveDown) {
        moveSelectionByArrow("ArrowDown");
    }
}

function insertCellRefIntoFormula(refAddr, inputEl) {
    const start = inputEl.selectionStart || inputEl.value.length;
    const end = inputEl.selectionEnd || inputEl.value.length;
    const val = inputEl.value;
    inputEl.value = val.slice(0, start) + refAddr + val.slice(end);
    sheetData[selectedCell] = inputEl.value;
    document.getElementById("formula-input").value = inputEl.value;
    inputEl.focus();
    const newPos = start + refAddr.length;
    inputEl.setSelectionRange(newPos, newPos);
    updateFormulaHelperAndHighlights(inputEl.value);
}

// Протягивание формул мышкой
function updateFillPreview(startAddr, currentAddr) {
    document.querySelectorAll("#excel-grid td").forEach(td => td.classList.remove("fill-preview"));
    const sCol = COL_LETTERS.indexOf(startAddr.match(/[A-Z]+/)[0]);
    const sRow = parseInt(startAddr.match(/\d+/)[0], 10);
    const cCol = COL_LETTERS.indexOf(currentAddr.match(/[A-Z]+/)[0]);
    const cRow = parseInt(currentAddr.match(/\d+/)[0], 10);

    dragTargetAddrs = [];
    if (Math.abs(cRow - sRow) >= Math.abs(cCol - sCol)) {
        const minR = Math.min(sRow, cRow);
        const maxR = Math.max(sRow, cRow);
        for (let r = minR; r <= maxR; r++) {
            const a = `${COL_LETTERS[sCol]}${r}`;
            dragTargetAddrs.push(a);
            const td = document.querySelector(`#excel-grid td[data-addr="${a}"]`);
            if (td) td.classList.add("fill-preview");
        }
    } else {
        const minC = Math.min(sCol, cCol);
        const maxC = Math.max(sCol, cCol);
        for (let c = minC; c <= maxC; c++) {
            const a = `${COL_LETTERS[c]}${sRow}`;
            dragTargetAddrs.push(a);
            const td = document.querySelector(`#excel-grid td[data-addr="${a}"]`);
            if (td) td.classList.add("fill-preview");
        }
    }
}

function applyFillSeries() {
    if (!dragStartAddr || dragTargetAddrs.length <= 1) return;
    const baseFormula = String(sheetData[dragStartAddr] || "");
    const sColIdx = COL_LETTERS.indexOf(dragStartAddr.match(/[A-Z]+/)[0]);
    const sRowNum = parseInt(dragStartAddr.match(/\d+/)[0], 10);

    dragTargetAddrs.forEach(targetAddr => {
        if (targetAddr === dragStartAddr || isCellLocked(targetAddr)) return;

        const tColIdx = COL_LETTERS.indexOf(targetAddr.match(/[A-Z]+/)[0]);
        const tRowNum = parseInt(targetAddr.match(/\d+/)[0], 10);
        const dCol = tColIdx - sColIdx;
        const dRow = tRowNum - sRowNum;

        if (baseFormula.startsWith("=")) {
            const shifted = baseFormula.replace(/(\$?)([A-Z]+)(\$?)(\d+)/g, (_, colLock, colStr, rowLock, rowStr) => {
                let newColIdx = COL_LETTERS.indexOf(colStr);
                let newRowNum = parseInt(rowStr, 10);
                if (!colLock) newColIdx = Math.max(0, Math.min(COL_LETTERS.length - 1, newColIdx + dCol));
                if (!rowLock) newRowNum = Math.max(2, newRowNum + dRow);
                return `${colLock}${COL_LETTERS[newColIdx]}${rowLock}${newRowNum}`;
            });
            sheetData[targetAddr] = shifted;
        } else {
            sheetData[targetAddr] = baseFormula;
        }
    });

    recalculateAll();
    selectCell(selectedCell, false);
}

// Цветная подсветка ячеек в формуле и подсказка синтаксиса
function updateFormulaHelperAndHighlights(rawText) {
    document.querySelectorAll("#excel-grid td").forEach(td => {
        td.classList.remove("ref-highlight-0", "ref-highlight-1", "ref-highlight-2");
    });

    const str = String(rawText || "").trim();
    if (!str.startsWith("=")) {
        hideFormulaHelper();
        return;
    }

    const refs = [...new Set((str.toUpperCase().match(/\$?[A-Z]+\$?\d+/g) || []).map(r => r.replace(/\$/g, "")))];
    refs.forEach((refAddr, idx) => {
        const td = document.querySelector(`#excel-grid td[data-addr="${refAddr}"]`);
        if (td && refAddr !== selectedCell) {
            td.classList.add(`ref-highlight-${idx % 3}`);
        }
    });

    const matchFunc = str.slice(1).toUpperCase().match(/([А-ЯA-ZЁ]+)\(?$/);
    if (matchFunc && FORMULA_HINTS[matchFunc[1]]) {
        const helper = document.getElementById("formula-helper");
        helper.textContent = "📘 Синтаксис: " + FORMULA_HINTS[matchFunc[1]];
        helper.classList.remove("hidden");
    } else {
        hideFormulaHelper();
    }
}

function hideFormulaHelper() {
    document.getElementById("formula-helper").classList.add("hidden");
}

function toggleAbsoluteRefInInput(inputEl) {
    const pos = inputEl.selectionStart;
    const val = inputEl.value;
    const regex = /\$?[A-Za-z]+\$?\d+/g;
    let match;
    while ((match = regex.exec(val)) !== null) {
        if (pos >= match.index && pos <= match.index + match[0].length) {
            const token = match[0];
            const col = token.match(/[A-Za-z]+/)[0];
            const row = token.match(/\d+/)[0];
            let nextToken = "";

            if (!token.includes("$")) nextToken = `$${col}$${row}`;
            else if (token.startsWith("$") && token.includes(`$${row}`)) nextToken = `${col}$${row}`;
            else if (!token.startsWith("$") && token.includes(`$${row}`)) nextToken = `$${col}${row}`;
            else nextToken = `${col}${row}`;

            inputEl.value = val.slice(0, match.index) + nextToken + val.slice(match.index + token.length);
            sheetData[selectedCell] = inputEl.value;
            document.getElementById("formula-input").value = inputEl.value;
            inputEl.setSelectionRange(match.index, match.index + nextToken.length);
            updateFormulaHelperAndHighlights(inputEl.value);
            break;
        }
    }
}

// Движок вычисления формул
function evaluateCell(addr, visited = new Set()) {
    if (visited.has(addr)) return "#ЦИКЛ!";
    visited.add(addr);

    const raw = sheetData[addr];
    if (raw === undefined || raw === "") return "";
    if (typeof raw === "number") return raw;

    const str = String(raw).trim();
    if (!str.startsWith("=")) {
        const num = Number(str.replace(",", "."));
        return isNaN(num) ? str : num;
    }

    try {
        let expr = str.slice(1).toUpperCase().replace(/,/g, ".");

        // Проценты вида 15% -> (15/100)
        expr = expr.replace(/(\d+(?:\.\d+)?)%/g, "($1/100)");

        // Диапазоны: СУММ / SUM
        expr = expr.replace(/(?:СУММ|SUM)\(\$?([A-Z]+)\$?(\d+):\$?([A-Z]+)\$?(\d+)\)/g, (_, c1, r1, c2, r2) => {
            const vals = getRangeValues(`${c1}${r1}`, `${c2}${r2}`, visited, true);
            return vals.reduce((acc, v) => acc + v, 0);
        });

        // Диапазоны: СРЗНАЧ / AVERAGE
        expr = expr.replace(/(?:СРЗНАЧ|AVERAGE)\(\$?([A-Z]+)\$?(\d+):\$?([A-Z]+)\$?(\d+)\)/g, (_, c1, r1, c2, r2) => {
            const vals = getRangeValues(`${c1}${r1}`, `${c2}${r2}`, visited, true);
            return vals.length === 0 ? 0 : vals.reduce((acc, v) => acc + v, 0) / vals.length;
        });

        // Диапазоны: МИН / MIN
        expr = expr.replace(/(?:МИН|MIN)\(\$?([A-Z]+)\$?(\d+):\$?([A-Z]+)\$?(\d+)\)/g, (_, c1, r1, c2, r2) => {
            const vals = getRangeValues(`${c1}${r1}`, `${c2}${r2}`, visited, true);
            return vals.length === 0 ? 0 : Math.min(...vals);
        });

        // Диапазоны: МАКС / MAX
        expr = expr.replace(/(?:МАКС|MAX)\(\$?([A-Z]+)\$?(\d+):\$?([A-Z]+)\$?(\d+)\)/g, (_, c1, r1, c2, r2) => {
            const vals = getRangeValues(`${c1}${r1}`, `${c2}${r2}`, visited, true);
            return vals.length === 0 ? 0 : Math.max(...vals);
        });

        // Диапазоны: СЧЁТЗ / COUNTA
        expr = expr.replace(/(?:СЧЁТЗ|СЧЕТЗ|COUNTA)\(\$?([A-Z]+)\$?(\d+):\$?([A-Z]+)\$?(\d+)\)/g, (_, c1, r1, c2, r2) => {
            const vals = getRangeValues(`${c1}${r1}`, `${c2}${r2}`, visited, false);
            return vals.filter(v => v !== "" && v !== undefined).length;
        });

        // Диапазоны: СЧЁТ / COUNT
        expr = expr.replace(/(?:СЧЁТ|СЧЕТ|COUNT)\(\$?([A-Z]+)\$?(\d+):\$?([A-Z]+)\$?(\d+)\)/g, (_, c1, r1, c2, r2) => {
            const vals = getRangeValues(`${c1}${r1}`, `${c2}${r2}`, visited, true);
            return vals.length;
        });

        // Подстановка одиночных ссылок на ячейки
        let hasTypeError = false;
        expr = expr.replace(/\$?([A-Z]+)\$?(\d+)/g, (_, col, row) => {
            const refAddr = `${col}${row}`;
            const val = evaluateCell(refAddr, new Set(visited));
            if (typeof val === "string" && val.startsWith("#")) {
                hasTypeError = val;
                return 0;
            }
            if (typeof val === "string" && val !== "") {
                hasTypeError = "#ЗНАЧ!";
                return 0;
            }
            return typeof val === "number" ? val : 0;
        });

        if (hasTypeError) return hasTypeError;

        // Округления
        expr = expr.replace(/(?:ОКРУГЛВВЕРХ|ROUNDUP)\(([^;]+);\s*(\d+)\)/g, (_, numExpr, digits) => {
            const n = Function(`"use strict"; return (${numExpr})`)();
            const f = Math.pow(10, Number(digits));
            return Math.ceil(n * f) / f;
        });

        expr = expr.replace(/(?:ОКРУГЛВНИЗ|ROUNDDOWN)\(([^;]+);\s*(\d+)\)/g, (_, numExpr, digits) => {
            const n = Function(`"use strict"; return (${numExpr})`)();
            const f = Math.pow(10, Number(digits));
            return Math.floor(n * f) / f;
        });

        expr = expr.replace(/(?:ОКРУГЛ|ROUND)\(([^;]+);\s*(\d+)\)/g, (_, numExpr, digits) => {
            const n = Function(`"use strict"; return (${numExpr})`)();
            const f = Math.pow(10, Number(digits));
            return Math.round(n * f) / f;
        });

        if (!/^[0-9+\-*/().\s]+$/.test(expr)) return "#ИМЯ?";
        const result = Function(`"use strict"; return (${expr})`)();
        if (!isFinite(result)) return "#ДЕЛ/0!";
        return Math.round(result * 10000) / 10000;
    } catch (e) {
        return "#ЗНАЧ!";
    }
}

function getRangeValues(startAddr, endAddr, visited, numbersOnly = true) {
    const startCol = COL_LETTERS.indexOf(startAddr.match(/[A-Z]+/)[0]);
    const startRow = parseInt(startAddr.match(/\d+/)[0], 10);
    const endCol = COL_LETTERS.indexOf(endAddr.match(/[A-Z]+/)[0]);
    const endRow = parseInt(endAddr.match(/\d+/)[0], 10);

    const values = [];
    for (let r = Math.min(startRow, endRow); r <= Math.max(startRow, endRow); r++) {
        for (let c = Math.min(startCol, endCol); c <= Math.max(startCol, endCol); c++) {
            const val = evaluateCell(`${COL_LETTERS[c]}${r}`, new Set(visited));
            if (numbersOnly) {
                if (typeof val === "number") values.push(val);
            } else {
                values.push(val);
            }
        }
    }
    return values;
}

function recalculateAll() {
    document.querySelectorAll("#excel-grid td").forEach(td => {
        const addr = td.dataset.addr;
        if (inlineInputActive && inlineInputActive.dataset.addr === addr) return;
        const val = evaluateCell(addr);
        td.textContent = val;
    });
}

// Умная педагогическая диагностика ошибок
function checkSolution() {
    if (inlineInputActive) closeInlineEditor(false);

    const lesson = COURSE_MODULES[currentModuleIdx].lessons[currentLessonIdx];
    const targetEntries = Object.entries(lesson.targets);
    if (targetEntries.length === 0) return;

    let allCorrect = true;
    let friendlyDiagnostic = "";

    document.querySelectorAll("#excel-grid td").forEach(td => {
        td.classList.remove("cell-correct", "cell-error");
    });

    targetEntries.forEach(([addr, rule]) => {
        const td = document.querySelector(`#excel-grid td[data-addr="${addr}"]`);
        const rawInput = String(sheetData[addr] || "").trim();
        const upperInput = rawInput.toUpperCase();
        const computedVal = evaluateCell(addr);

        let isValueOk = false;
        if (rule.expectedText !== undefined) {
            isValueOk = String(computedVal).trim().toLowerCase() === rule.expectedText.trim().toLowerCase();
        } else {
            isValueOk = (typeof computedVal === "number") && (Math.abs(computedVal - rule.expectedValue) < 0.01);
        }

        let isFormulaOk = true;
        if (rawInput === "") {
            isFormulaOk = false;
            if (!friendlyDiagnostic) friendlyDiagnostic = `Ячейка ${addr} пока пустая — кликните в неё и введите решение.`;
        } else if (!rule.allowPlainNumber && !upperInput.startsWith("=")) {
            isFormulaOk = false;
            if (!friendlyDiagnostic) {
                friendlyDiagnostic = isValueOk
                    ? `В ячейке ${addr} цифра верная, но она вписана вручную! Начните ввод со знака =, чтобы таблица считала автоматически.`
                    : `В ячейке ${addr} забыт знак = в начале — Excel воспринял ввод как обычный текст.`;
            }
        } else if (rule.requiredFormulaPart) {
            const hasRequired = rule.requiredFormulaPart.some(part => upperInput.includes(part.toUpperCase()));
            if (!hasRequired) {
                isFormulaOk = false;
                if (!friendlyDiagnostic) {
                    if (rule.requiredFormulaPart.some(p => p.includes("$"))) {
                        friendlyDiagnostic = `В ячейке ${addr} не закреплена ссылка знаком доллара (${rule.requiredFormulaPart.join(" или ")}). Поставьте курсор на адрес и нажмите F4!`;
                    } else {
                        friendlyDiagnostic = `В ячейке ${addr} нужно использовать функцию ${rule.requiredFormulaPart.join(" или ")}.`;
                    }
                }
            }
        }

        if (isValueOk && isFormulaOk) {
            td.classList.add("cell-correct");
        } else {
            td.classList.add("cell-error");
            allCorrect = false;
            if (!friendlyDiagnostic) {
                if (String(computedVal).startsWith("#")) {
                    friendlyDiagnostic = `В ячейке ${addr} возникла системная ошибка ${computedVal}. Проверьте синтаксис формулы и разделитель «;».`;
                } else {
                    const expectedDisplay = rule.expectedText !== undefined ? `«${rule.expectedText}»` : rule.expectedValue;
                    friendlyDiagnostic = `В ячейке ${addr} получилось ${computedVal === "" ? "пусто" : computedVal}, а ожидалось ${expectedDisplay}. Проверьте адреса ячеек!`;
                }
            }
        }
    });

    if (allCorrect) {
        failedAttempts = 0;
        document.getElementById("show-answer-btn").classList.add("hidden");

        if (!completedLessons.includes(lesson.id)) {
            completedLessons.push(lesson.id);
            localStorage.setItem("excel_logistics_done", JSON.stringify(completedLessons));
            updateProgress();
            document.querySelectorAll(".lesson-tab")[currentLessonIdx].classList.add("completed");
        }

        showFeedback("success", "🎉 Блестяще! Задача решена абсолютно верно.", true);
    } else {
        failedAttempts++;
        if (failedAttempts >= 2) {
            document.getElementById("show-answer-btn").classList.remove("hidden");
        }
        showFeedback("error", "❌ " + friendlyDiagnostic, false);
    }
}

function showFeedback(type, text, showNextButton = false) {
    const box = document.getElementById("feedback-box");
    box.className = `feedback-box ${type}`;
    box.innerHTML = "";

    const msgSpan = document.createElement("span");
    msgSpan.textContent = text;
    box.appendChild(msgSpan);

    if (showNextButton) {
        const mod = COURSE_MODULES[currentModuleIdx];
        const hasNextInMod = currentLessonIdx + 1 < mod.lessons.length;
        const hasNextMod = currentModuleIdx + 1 < COURSE_MODULES.length;

        if (hasNextInMod || hasNextMod) {
            const nextBtn = document.createElement("button");
            nextBtn.className = "btn-primary";
            nextBtn.textContent = "Следующий урок →";
            nextBtn.onclick = () => goToNextLesson();
            box.appendChild(nextBtn);
        }
    }
}

function goToPrevLesson() {
    if (currentLessonIdx > 0) {
        loadLesson(currentModuleIdx, currentLessonIdx - 1);
    } else if (currentModuleIdx > 0) {
        const prevModIdx = currentModuleIdx - 1;
        loadLesson(prevModIdx, COURSE_MODULES[prevModIdx].lessons.length - 1);
    }
}

function goToNextLesson() {
    const mod = COURSE_MODULES[currentModuleIdx];
    if (currentLessonIdx + 1 < mod.lessons.length) {
        loadLesson(currentModuleIdx, currentLessonIdx + 1);
    } else if (currentModuleIdx + 1 < COURSE_MODULES.length) {
        loadLesson(currentModuleIdx + 1, 0);
    }
}

function hideFeedback() {
    document.getElementById("feedback-box").className = "feedback-box hidden";
}

function updateProgress() {
    let total = 0;
    COURSE_MODULES.forEach(m => {
        m.lessons.forEach(l => {
            if (Object.keys(l.targets).length > 0) total++;
        });
    });

    const done = completedLessons.length;
    document.getElementById("progress-text").textContent = `Прогресс: ${done} / ${total}`;
    document.getElementById("progress-fill").style.width = total > 0 ? `${(done / total) * 100}%` : "0%";
}

function exportCurrentSheetToXlsx() {
    if (typeof XLSX === "undefined") {
        showFeedback("error", "Библиотека экспорта ещё загружается. Попробуйте через пару секунд.");
        return;
    }
    const lesson = COURSE_MODULES[currentModuleIdx].lessons[currentLessonIdx];
    const aoa = [];
    for (let r = 1; r <= lesson.rows; r++) {
        const rowArr = [];
        for (let c = 0; c < lesson.cols; c++) {
            const addr = `${COL_LETTERS[c]}${r}`;
            rowArr.push(evaluateCell(addr));
        }
        aoa.push(rowArr);
    }
    const ws = XLSX.utils.aoa_to_sheet(aoa);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Практика");
    XLSX.writeFile(wb, `${lesson.id}_logistics_excel.xlsx`);
}

function moveSelectionByArrow(key) {
    const lesson = COURSE_MODULES[currentModuleIdx].lessons[currentLessonIdx];
    let colIdx = COL_LETTERS.indexOf(selectedCell.match(/[A-Z]+/)[0]);
    let rowNum = parseInt(selectedCell.match(/\d+/)[0], 10);

    if (key === "ArrowUp" && rowNum > 1) rowNum--;
    if (key === "ArrowDown" && rowNum < lesson.rows) rowNum++;
    if (key === "ArrowLeft" && colIdx > 0) colIdx--;
    if (key === "ArrowRight" && colIdx < lesson.cols - 1) colIdx++;

    selectCell(`${COL_LETTERS[colIdx]}${rowNum}`, false);
}

function setupEventListeners() {
    const formulaInput = document.getElementById("formula-input");

    formulaInput.addEventListener("input", (e) => {
        sheetData[selectedCell] = e.target.value;
        if (inlineInputActive && inlineInputActive.dataset.addr === selectedCell) {
            inlineInputActive.value = e.target.value;
        }
        recalculateAll();
        updateFormulaHelperAndHighlights(e.target.value);
    });

    formulaInput.addEventListener("keydown", (e) => {
        if (e.key === "F4") {
            e.preventDefault();
            toggleAbsoluteRefInInput(formulaInput);
        } else if (e.key === "Enter") {
            e.preventDefault();
            moveSelectionByArrow("ArrowDown");
        }
    });

    document.addEventListener("mouseup", () => {
        if (isDraggingFill) {
            isDraggingFill = false;
            document.querySelectorAll("#excel-grid td").forEach(td => td.classList.remove("fill-preview"));
            applyFillSeries();
            dragStartAddr = null;
            dragTargetAddrs = [];
        }
    });

    document.addEventListener("keydown", (e) => {
        const activeTag = document.activeElement.tagName.toLowerCase();
        if (activeTag === "input" || activeTag === "select") return;

        if (["ArrowUp", "ArrowDown", "ArrowLeft", "ArrowRight"].includes(e.key)) {
            e.preventDefault();
            moveSelectionByArrow(e.key);
        } else if (e.ctrlKey && (e.key.toLowerCase() === "d" || e.key.toLowerCase() === "в")) {
            e.preventDefault();
            const col = selectedCell.match(/[A-Z]+/)[0];
            const row = parseInt(selectedCell.match(/\d+/)[0], 10);
            if (row > 2 && !isCellLocked(selectedCell)) {
                dragStartAddr = `${col}${row - 1}`;
                dragTargetAddrs = [dragStartAddr, selectedCell];
                applyFillSeries();
            }
        } else if (e.key === "Enter" || e.key === "F2") {
            if (!isCellLocked(selectedCell)) {
                e.preventDefault();
                openInlineEditor(selectedCell);
            }
        }
    });

    document.getElementById("module-select").addEventListener("change", (e) => {
        loadLesson(Number(e.target.value), 0);
    });

    document.getElementById("prev-lesson-btn").onclick = goToPrevLesson;
    document.getElementById("next-lesson-nav-btn").onclick = goToNextLesson;

    document.getElementById("check-btn").onclick = checkSolution;

    document.getElementById("hint-btn").onclick = () => {
        const lesson = COURSE_MODULES[currentModuleIdx].lessons[currentLessonIdx];
        showFeedback("hint", "💡 Подсказка: " + lesson.hint);
    };

    document.getElementById("show-answer-btn").onclick = () => {
        const lesson = COURSE_MODULES[currentModuleIdx].lessons[currentLessonIdx];
        showFeedback("hint", "👁 Разбор решения: " + lesson.hint);
    };

    document.getElementById("reset-btn").onclick = () => loadLesson(currentModuleIdx, currentLessonIdx);

    document.getElementById("reset-progress-btn").onclick = () => {
        completedLessons = [];
        localStorage.removeItem("excel_logistics_done");
        updateProgress();
        loadLesson(currentModuleIdx, currentLessonIdx);
        showFeedback("hint", "↺ Весь прогресс по курсу сброшен — можно начинать заново!");
    };

    document.getElementById("font-size-btn").onclick = () => {
        document.body.classList.toggle("font-large");
    };

    document.getElementById("layout-btn").onclick = () => {
        document.getElementById("main-container").classList.toggle("vertical-layout");
    };

    document.getElementById("export-xlsx-btn").onclick = exportCurrentSheetToXlsx;

    // Модальные окна
    document.getElementById("tour-btn").onclick = () => document.getElementById("tour-modal").classList.remove("hidden");
    const closeTourFn = () => {
        document.getElementById("tour-modal").classList.add("hidden");
        localStorage.setItem("excel_logistics_tour_seen", "1");
    };
    document.getElementById("close-tour").onclick = closeTourFn;
    document.getElementById("start-learning-btn").onclick = closeTourFn;

    document.getElementById("hotkeys-btn").onclick = () => document.getElementById("hotkeys-modal").classList.remove("hidden");
    document.getElementById("close-modal").onclick = () => document.getElementById("hotkeys-modal").classList.add("hidden");
}
