let currentModuleIdx = 0;
let currentLessonIdx = 0;
let selectedCell = "A1";
let sheetData = {};
let completedLessons = JSON.parse(localStorage.getItem("excel_logistics_done") || "[]");
let failedAttempts = 0;
let isInlineEditing = false;

// Переменные для протягивания маркера заполнения (Fill Handle)
let isDraggingFill = false;
let fillSourceCell = null;
let fillTargetCells = [];

const COL_LETTERS = ["A", "B", "C", "D", "E", "F", "G", "H", "I", "J"];

// Справочник подсказок для строки формул
const FORMULA_HINTS = {
    "СУММ": "СУММ(число1; [число2]; ...) — складывает все числа в диапазоне (например, =СУММ(B2:B4))",
    "SUM": "SUM(number1, [number2], ...) — складывает все числа в диапазоне (например, =SUM(B2:B4))",
    "СРЗНАЧ": "СРЗНАЧ(число1; [число2]; ...) — вычисляет среднее арифметическое",
    "AVERAGE": "AVERAGE(number1, [number2], ...) — вычисляет среднее арифметическое",
    "МИН": "МИН(число1; [число2]; ...) — находит минимальное значение в диапазоне",
    "MIN": "MIN(number1, [number2], ...) — находит минимальное значение в диапазоне",
    "МАКС": "МАКС(число1; [число2]; ...) — находит максимальное значение в диапазоне",
    "MAX": "MAX(number1, [number2], ...) — находит максимальное значение в диапазоне",
    "СЧЁТ": "СЧЁТ(значение1; ...) — подсчитывает количество ячеек, содержащих числа",
    "СЧЕТ": "СЧЕТ(значение1; ...) — подсчитывает количество ячеек, содержащих числа",
    "COUNT": "COUNT(value1, ...) — подсчитывает количество ячеек, содержащих числа",
    "СЧЁТЗ": "СЧЁТЗ(значение1; ...) — подсчитывает количество всех непустых ячеек",
    "COUNTA": "COUNTA(value1, ...) — подсчитывает количество всех непустых ячеек",
    "ОКРУГЛ": "ОКРУГЛ(число; число_разрядов) — округляет число до указанного количества знаков (например, 2 для копеек)",
    "ROUND": "ROUND(number, num_digits) — округляет число до указанного количества знаков",
    "ОКРУГЛВВЕРХ": "ОКРУГЛВВЕРХ(число; 0) — округляет число в большую сторону до целого (для паллет/фур)",
    "ROUNDUP": "ROUNDUP(number, 0) — округляет число в большую сторону до целого",
    "ОКРУГЛВНИЗ": "ОКРУГЛВНИЗ(число; 0) — округляет число в меньшую сторону до целого",
    "ROUNDDOWN": "ROUNDDOWN(number, 0) — округляет число в меньшую сторону до целого",
    "СЖПРОБЕЛЫ": "СЖПРОБЕЛЫ(текст) — удаляет лишние пробелы в начале, конце и двойные пробелы внутри текста",
    "TRIM": "TRIM(text) — удаляет лишние пробелы из текста",
    "ПРОПНАЧ": "ПРОПНАЧ(текст) — делает заглавной первую букву каждого слова",
    "PROPER": "PROPER(text) — делает заглавной первую букву каждого слова",
    "ЛЕВСИМВ": "ЛЕВСИМВ(текст; количество_знаков) — извлекает указанное число символов слева",
    "LEFT": "LEFT(text, num_chars) — извлекает указанное число символов слева",
    "ПРАВСИМВ": "ПРАВСИМВ(текст; количество_знаков) — извлекает указанное число символов справа",
    "RIGHT": "RIGHT(text, num_chars) — извлекает указанное число символов справа",
    "СЦЕПИТЬ": "СЦЕПИТЬ(текст1; текст2; ...) — объединяет несколько текстовых строк в одну",
    "CONCAT": "CONCAT(text1, text2, ...) — объединяет несколько текстовых строк в одну",
    "ЕСЛИ": "ЕСЛИ(лог_выражение; значение_если_истина; значение_если_ложь) — проверяет условие",
    "IF": "IF(logical_test, value_if_true, value_if_false) — проверяет условие",
    "СУММЕСЛИ": "СУММЕСЛИ(диапазон; критерий; [диапазон_суммирования]) — суммирует ячейки по условию",
    "SUMIF": "SUMIF(range, criteria, [sum_range]) — суммирует ячейки по условию",
    "ВПР": "ВПР(искомое_значение; таблица; номер_столбца; 0) — ищет значение в первом столбце таблицы и возвращает данные справа",
    "VLOOKUP": "VLOOKUP(lookup_value, table_array, col_index_num, FALSE) — вертикальный поиск по таблице"
};

document.addEventListener("DOMContentLoaded", () => {
    if (!window.COURSE_MODULES || window.COURSE_MODULES.length === 0) {
        document.getElementById("lesson-title").textContent = "Модули не найдены. Проверьте подключение module1.js";
        return;
    }
    initModuleSelect();
    loadLesson(0, 0);
    setupEventListeners();
    updateProgress();
});

function initModuleSelect() {
    const select = document.getElementById("module-select");
    select.innerHTML = "";
    window.COURSE_MODULES.forEach((mod, idx) => {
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
    isInlineEditing = false;
    document.getElementById("module-select").value = modIdx;

    const mod = window.COURSE_MODULES[modIdx];
    const lesson = mod.lessons[lessIdx];

    const tabsContainer = document.getElementById("lesson-tabs");
    tabsContainer.innerHTML = "";
    mod.lessons.forEach((l, idx) => {
        const btn = document.createElement("button");
        btn.className = "lesson-tab" + (idx === lessIdx ? " active" : "") + (completedLessons.includes(l.id) ? " completed" : "");
        btn.textContent = l.tabTitle;
        btn.onclick = () => loadLesson(modIdx, idx);
        tabsContainer.appendChild(btn);
    });

    document.getElementById("lesson-title").textContent = lesson.title;
    document.getElementById("lesson-theory").innerHTML = lesson.theory;
    document.getElementById("lesson-task").innerHTML = lesson.task;
    document.getElementById("solution-btn").classList.add("hidden");
    hideFeedback();
    hideFormulaHelper();

    sheetData = {};
    lesson.headers.forEach((h, cIdx) => {
        sheetData[`${COL_LETTERS[cIdx]}1`] = h;
    });
    Object.entries(lesson.initialData).forEach(([cell, val]) => {
        sheetData[cell] = val;
    });

    renderGrid(lesson);

    const targetKeys = Object.keys(lesson.targets);
    selectCell(targetKeys.length > 0 ? targetKeys[0] : "A2");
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

            td.addEventListener("mousedown", (e) => handleCellMouseDown(e, addr));
            td.addEventListener("mouseenter", () => handleCellMouseEnter(addr));
            td.addEventListener("dblclick", () => startInlineEdit(addr));
            tr.appendChild(td);
        }
        tbody.appendChild(tr);
    }
    table.appendChild(tbody);
    recalculateAll();
}

function isCellLocked(addr) {
    const lesson = window.COURSE_MODULES[currentModuleIdx].lessons[currentLessonIdx];
    return addr.endsWith("1") || (lesson.initialData[addr] !== undefined && !lesson.targets[addr]);
}

function handleCellMouseDown(e, clickedAddr) {
    if (e.target.classList.contains("fill-handle")) return;

    const formulaInput = document.getElementById("formula-input");
    const activeInput = isInlineEditing ? document.querySelector(".inline-cell-editor") : formulaInput;
    const val = activeInput ? activeInput.value : "";

    // Если сейчас вводится формула и кликнули по другой ячейке — подставляем адрес
    if (activeInput && !activeInput.disabled && val.startsWith("=") && clickedAddr !== selectedCell) {
        const lastChar = val.slice(-1);
        if (/[=+\-*/(;:<>,\s]/.test(lastChar)) {
            e.preventDefault();
            const cursorPos = activeInput.selectionStart || val.length;
            const newVal = val.slice(0, cursorPos) + clickedAddr + val.slice(cursorPos);
            activeInput.value = newVal;
            formulaInput.value = newVal;
            sheetData[selectedCell] = newVal;
            recalculateAll();
            updateFormulaHelper(newVal);
            highlightReferencedCells(newVal);
            activeInput.focus();
            activeInput.setSelectionRange(cursorPos + clickedAddr.length, cursorPos + clickedAddr.length);
            return;
        }
    }

    if (isInlineEditing && clickedAddr !== selectedCell) {
        finishInlineEdit();
    }
    selectCell(clickedAddr);
}

function selectCell(addr) {
    selectedCell = addr;
    document.querySelectorAll("#excel-grid td").forEach(td => {
        td.classList.toggle("selected", td.dataset.addr === addr);
    });
    document.getElementById("active-cell-label").textContent = addr;

    const formulaInput = document.getElementById("formula-input");
    const locked = isCellLocked(addr);

    formulaInput.value = sheetData[addr] !== undefined ? sheetData[addr] : "";
    formulaInput.disabled = locked;
    updateFormulaHelper(formulaInput.value);
    highlightReferencedCells(formulaInput.value);
    renderFillHandle();

    if (!locked && !isInlineEditing) {
        formulaInput.focus();
    }
}

// Прямой ввод текста прямо внутри ячейки
function startInlineEdit(addr, initialChar = null) {
    if (isCellLocked(addr) || isInlineEditing) return;
    isInlineEditing = true;

    const td = document.querySelector(`#excel-grid td[data-addr="${addr}"]`);
    const currentVal = initialChar !== null ? initialChar : (sheetData[addr] !== undefined ? String(sheetData[addr]) : "");

    td.innerHTML = "";
    const input = document.createElement("input");
    input.type = "text";
    input.className = "inline-cell-editor";
    input.value = currentVal;

    const formulaInput = document.getElementById("formula-input");
    formulaInput.value = currentVal;

    input.addEventListener("input", (e) => {
        sheetData[addr] = e.target.value;
        formulaInput.value = e.target.value;
        updateFormulaHelper(e.target.value);
        highlightReferencedCells(e.target.value);
    });

    input.addEventListener("keydown", (e) => {
        if (e.key === "F4") {
            e.preventDefault();
            toggleDollarSign(input);
            formulaInput.value = input.value;
            return;
        }
        if (e.key === "Enter") {
            e.preventDefault();
            finishInlineEdit();
            moveSelection(1, 0);
        } else if (e.key === "Tab") {
            e.preventDefault();
            finishInlineEdit();
            moveSelection(0, 1);
        } else if (e.key === "Escape") {
            e.preventDefault();
            finishInlineEdit();
            selectCell(addr);
        }
    });

    td.appendChild(input);
    input.focus();
    input.setSelectionRange(input.value.length, input.value.length);
}

function finishInlineEdit() {
    if (!isInlineEditing) return;
    isInlineEditing = false;
    recalculateAll();
    renderFillHandle();
}

// Зелёный квадратик в углу ячейки для протягивания формул (Fill Handle)
function renderFillHandle() {
    document.querySelectorAll(".fill-handle").forEach(el => el.remove());
    if (isCellLocked(selectedCell) || isInlineEditing) return;

    const td = document.querySelector(`#excel-grid td[data-addr="${selectedCell}"]`);
    if (!td) return;

    const handle = document.createElement("div");
    handle.className = "fill-handle";
    handle.title = "Потяните вниз или вправо, чтобы скопировать формулу с автосдвигом ссылок";

    handle.addEventListener("mousedown", (e) => {
        e.stopPropagation();
        e.preventDefault();
        isDraggingFill = true;
        fillSourceCell = selectedCell;
        fillTargetCells = [];
    });

    td.appendChild(handle);
}

function handleCellMouseEnter(hoverAddr) {
    if (!isDraggingFill || !fillSourceCell) return;

    document.querySelectorAll("#excel-grid td").forEach(td => td.classList.remove("fill-preview"));
    fillTargetCells = [];

    const sCol = COL_LETTERS.indexOf(fillSourceCell.match(/[A-Z]+/)[0]);
    const sRow = parseInt(fillSourceCell.match(/\d+/)[0], 10);
    const hCol = COL_LETTERS.indexOf(hoverAddr.match(/[A-Z]+/)[0]);
    const hRow = parseInt(hoverAddr.match(/\d+/)[0], 10);

    // Протягивание вниз по столбцу
    if (sCol === hCol && hRow > sRow) {
        for (let r = sRow + 1; r <= hRow; r++) {
            const addr = `${COL_LETTERS[sCol]}${r}`;
            if (!isCellLocked(addr)) {
                fillTargetCells.push(addr);
                const td = document.querySelector(`#excel-grid td[data-addr="${addr}"]`);
                if (td) td.classList.add("fill-preview");
            }
        }
    }
    // Протягивание вправо по строке
    else if (sRow === hRow && hCol > sCol) {
        for (let c = sCol + 1; c <= hCol; c++) {
            const addr = `${COL_LETTERS[c]}${sRow}`;
            if (!isCellLocked(addr)) {
                fillTargetCells.push(addr);
                const td = document.querySelector(`#excel-grid td[data-addr="${addr}"]`);
                if (td) td.classList.add("fill-preview");
            }
        }
    }
}

document.addEventListener("mouseup", () => {
    if (!isDraggingFill) return;
    isDraggingFill = false;

    document.querySelectorAll("#excel-grid td").forEach(td => td.classList.remove("fill-preview"));

    if (fillSourceCell && fillTargetCells.length > 0) {
        const sourceRaw = sheetData[fillSourceCell];
        const sCol = COL_LETTERS.indexOf(fillSourceCell.match(/[A-Z]+/)[0]);
        const sRow = parseInt(fillSourceCell.match(/\d+/)[0], 10);

        fillTargetCells.forEach(targetAddr => {
            const tCol = COL_LETTERS.indexOf(targetAddr.match(/[A-Z]+/)[0]);
            const tRow = parseInt(targetAddr.match(/\d+/)[0], 10);
            sheetData[targetAddr] = shiftFormulaReferences(sourceRaw, tCol - sCol, tRow - sRow);
        });

        recalculateAll();
        renderFillHandle();
    }

    fillSourceCell = null;
    fillTargetCells = [];
});

// Умный сдвиг ссылок при протягивании (учитывает знаки $)
function shiftFormulaReferences(rawVal, dCol, dRow) {
    if (rawVal === undefined) return "";
    const str = String(rawVal);
    if (!str.startsWith("=")) return rawVal;

    return str.replace(/(\$?)([A-Z]+)(\$?)(\d+)/gi, (match, colLock, colStr, rowLock, rowStr) => {
        let newCol = colStr.toUpperCase();
        let newRow = parseInt(rowStr, 10);

        if (!colLock) {
            const colIdx = COL_LETTERS.indexOf(newCol);
            if (colIdx !== -1) {
                const shiftedIdx = Math.max(0, Math.min(COL_LETTERS.length - 1, colIdx + dCol));
                newCol = COL_LETTERS[shiftedIdx];
            }
        }
        if (!rowLock) {
            newRow = Math.max(1, newRow + dRow);
        }
        return `${colLock}${newCol}${rowLock}${newRow}`;
    });
}

// Цветная подсветка ячеек, упоминаемых в текущей формуле
function highlightReferencedCells(formulaText) {
    document.querySelectorAll("#excel-grid td").forEach(td => {
        td.classList.remove("ref-highlight-0", "ref-highlight-1", "ref-highlight-2");
    });

    if (!formulaText || !String(formulaText).startsWith("=")) return;

    const refs = [];
    const regex = /\$?([A-Z]+)\$?(\d+)/gi;
    let match;
    while ((match = regex.exec(formulaText)) !== null) {
        const cleanAddr = `${match[1].toUpperCase()}${match[2]}`;
        if (!refs.includes(cleanAddr)) refs.push(cleanAddr);
    }

    refs.forEach((addr, idx) => {
        const td = document.querySelector(`#excel-grid td[data-addr="${addr}"]`);
        if (td) td.classList.add(`ref-highlight-${idx % 3}`);
    });
}

// Переключение знаков $ по нажатию F4
function toggleDollarSign(input) {
    const pos = input.selectionStart || input.value.length;
    const text = input.value;
    const regex = /(\$?)([A-Z]+)(\$?)(\d+)/gi;
    let match;

    while ((match = regex.exec(text)) !== null) {
        const start = match.index;
        const end = start + match[0].length;
        if (pos >= start && pos <= end) {
            const [, d1, col, d2, row] = match;
            let replacement = "";
            if (!d1 && !d2) replacement = `$${col}$${row}`;
            else if (d1 && d2) replacement = `${col}$${row}`;
            else if (!d1 && d2) replacement = `$${col}${row}`;
            else replacement = `${col}${row}`;

            const updated = text.slice(0, start) + replacement + text.slice(end);
            input.value = updated;
            sheetData[selectedCell] = updated;
            recalculateAll();
            input.setSelectionRange(start + replacement.length, start + replacement.length);
            return true;
        }
    }
    return false;
}

function updateFormulaHelper(val) {
    const helper = document.getElementById("formula-helper");
    if (!val || !val.startsWith("=")) {
        hideFormulaHelper();
        return;
    }
    const upper = val.toUpperCase();
    for (const [fnName, desc] of Object.entries(FORMULA_HINTS)) {
        if (upper.includes(fnName)) {
            helper.textContent = "💡 " + desc;
            helper.classList.remove("hidden");
            return;
        }
    }
    hideFormulaHelper();
}

function hideFormulaHelper() {
    document.getElementById("formula-helper").classList.add("hidden");
}

// Вычислительный движок
function evaluateCell(addr, visited = new Set()) {
    if (visited.has(addr)) return "#ЦИКЛ!";
    visited.add(addr);

    const raw = sheetData[addr];
    if (raw === undefined || raw === "") return "";
    if (typeof raw === "number") return raw;

    const str = String(raw).trim();
    if (!str.startsWith("=")) {
        if (/^-?\d+([.,]\d+)?%$/.test(str)) {
            return parseFloat(str.replace(",", ".")) / 100;
        }
        const num = Number(str.replace(",", "."));
        return isNaN(num) ? str : num;
    }

    try {
        let expr = str.slice(1).trim();

        // 1. Текстовые функции
        const textFnMatch = expr.match(/^(СЖПРОБЕЛЫ|TRIM|ПРОПНАЧ|PROPER|ЛЕВСИМВ|LEFT|ПРАВСИМВ|RIGHT|СЦЕПИТЬ|CONCAT)\((.*)\)$/i);
        if (textFnMatch) {
            const fn = textFnMatch[1].toUpperCase();
            const args = splitArgs(textFnMatch[2]);
            const resolvedArgs = args.map(a => resolveSingleValue(a, visited));

            if (fn === "СЖПРОБЕЛЫ" || fn === "TRIM") return String(resolvedArgs[0] ?? "").trim().replace(/\s+/g, " ");
            if (fn === "ПРОПНАЧ" || fn === "PROPER") return String(resolvedArgs[0] ?? "").toLowerCase().replace(/(^|\s)\S/g, l => l.toUpperCase());
            if (fn === "ЛЕВСИМВ" || fn === "LEFT") return String(resolvedArgs[0] ?? "").slice(0, Number(resolvedArgs[1]) || 1);
            if (fn === "ПРАВСИМВ" || fn === "RIGHT") {
                const s = String(resolvedArgs[0] ?? "");
                const n = Number(resolvedArgs[1]) || 1;
                return s.slice(-n);
            }
            if (fn === "СЦЕПИТЬ" || fn === "CONCAT") return resolvedArgs.join("");
        }

        // 2. Функции округления
        const roundMatch = expr.match(/^(ОКРУГЛ|ROUND|ОКРУГЛВВЕРХ|ROUNDUP|ОКРУГЛВНИЗ|ROUNDDOWN)\((.*)\)$/i);
        if (roundMatch) {
            const fn = roundMatch[1].toUpperCase();
            const args = splitArgs(roundMatch[2]);
            const num = Number(evaluateMathExpression(args[0], visited));
            const digits = Number(args[1] !== undefined ? evaluateMathExpression(args[1], visited) : 0);
            if (isNaN(num) || isNaN(digits)) return "#ЗНАЧ!";

            const factor = Math.pow(10, digits);
            if (fn === "ОКРУГЛ" || fn === "ROUND") return Math.round(num * factor) / factor;
            if (fn === "ОКРУГЛВВЕРХ" || fn === "ROUNDUP") return Math.ceil(num * factor - 1e-9) / factor;
            if (fn === "ОКРУГЛВНИЗ" || fn === "ROUNDDOWN") return Math.floor(num * factor + 1e-9) / factor;
        }

        // 3. Математика и статистика
        return evaluateMathExpression(expr, visited);
    } catch (e) {
        return "#ЗНАЧ!";
    }
}

function splitArgs(argStr) {
    const sep = argStr.includes(";") ? ";" : ",";
    return argStr.split(sep).map(s => s.trim());
}

function resolveSingleValue(token, visited) {
    if ((token.startsWith('"') && token.endsWith('"')) || (token.startsWith("'") && token.endsWith("'"))) {
        return token.slice(1, -1);
    }
    if (/^\$?[A-Z]+\$?\d+$/i.test(token)) {
        const cleanAddr = token.replace(/\$/g, "").toUpperCase();
        return evaluateCell(cleanAddr, new Set(visited));
    }
    const num = Number(token.replace(",", "."));
    return isNaN(num) ? token : num;
}

function evaluateMathExpression(rawExpr, visited) {
    let expr = rawExpr.toUpperCase().replace(/,/g, ".");

    expr = expr.replace(/(СУММ|SUM|СРЗНАЧ|AVERAGE|МИН|MIN|МАКС|MAX|СЧЁТЗ|COUNTA|СЧЁТ|СЧЕТ|COUNT)\(\$?([A-Z]+)\$?(\d+):\$?([A-Z]+)\$?(\d+)\)/g, (_, fn, c1, r1, c2, r2) => {
        const allVals = getRangeValues(`${c1}${r1}`, `${c2}${r2}`, visited, true);
        const numVals = allVals.filter(v => typeof v === "number");

        if (fn === "СУММ" || fn === "SUM") return numVals.reduce((a, b) => a + b, 0);
        if (fn === "СРЗНАЧ" || fn === "AVERAGE") return numVals.length ? numVals.reduce((a, b) => a + b, 0) / numVals.length : 0;
        if (fn === "МИН" || fn === "MIN") return numVals.length ? Math.min(...numVals) : 0;
        if (fn === "МАКС" || fn === "MAX") return numVals.length ? Math.max(...numVals) : 0;
        if (fn === "СЧЁТ" || fn === "СЧЕТ" || fn === "COUNT") return numVals.length;
        if (fn === "СЧЁТЗ" || fn === "COUNTA") return allVals.filter(v => v !== "").length;
        return 0;
    });

    expr = expr.replace(/(\d+(?:\.\d+)?)%/g, "($1/100)");

    let hasTextError = false;
    expr = expr.replace(/\$?([A-Z]+)\$?(\d+)/g, (_, col, row) => {
        const refAddr = `${col}${row}`;
        const val = evaluateCell(refAddr, new Set(visited));
        if (val === "") return 0;
        if (typeof val === "string") {
            if (val.startsWith("#")) hasTextError = val;
            else hasTextError = "#ЗНАЧ!";
            return 0;
        }
        return val;
    });

    if (hasTextError) return hasTextError;
    if (/[А-ЯA-Z_]+/i.test(expr)) return "#ИМЯ?";
    if (!/^[0-9+\-*/().\s]+$/.test(expr)) return "#ОШИБКА!";

    const result = Function(`"use strict"; return (${expr})`)();
    if (!isFinite(result)) return "#ДЕЛ/0!";
    return Math.round(result * 10000) / 10000;
}

function getRangeValues(startAddr, endAddr, visited, includeNonNumbers = false) {
    const startCol = COL_LETTERS.indexOf(startAddr.match(/[A-Z]+/)[0]);
    const startRow = parseInt(startAddr.match(/\d+/)[0], 10);
    const endCol = COL_LETTERS.indexOf(endAddr.match(/[A-Z]+/)[0]);
    const endRow = parseInt(endAddr.match(/\d+/)[0], 10);

    const values = [];
    for (let r = Math.min(startRow, endRow); r <= Math.max(startRow, endRow); r++) {
        for (let c = Math.min(startCol, endCol); c <= Math.max(startCol, endCol); c++) {
            const val = evaluateCell(`${COL_LETTERS[c]}${r}`, new Set(visited));
            if (includeNonNumbers || typeof val === "number") {
                values.push(val);
            }
        }
    }
    return values;
}

function recalculateAll() {
    document.querySelectorAll("#excel-grid td").forEach(td => {
        const addr = td.dataset.addr;
        if (isInlineEditing && addr === selectedCell) return;
        td.textContent = evaluateCell(addr);
    });
    if (!isInlineEditing) renderFillHandle();
}

function checkSolution() {
    if (isInlineEditing) finishInlineEdit();

    const mod = window.COURSE_MODULES[currentModuleIdx];
    const lesson = mod.lessons[currentLessonIdx];
    const targetEntries = Object.entries(lesson.targets);
    if (targetEntries.length === 0) return;

    let allCorrect = true;
    let errorDetails = [];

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
            isValueOk = String(computedVal).trim().toUpperCase() === String(rule.expectedText).trim().toUpperCase();
        } else {
            isValueOk = typeof computedVal === "number" && Math.abs(computedVal - rule.expectedValue) < 0.01;
        }

        let isFormulaOk = true;
        if (!rule.allowPlainNumber && !upperInput.startsWith("=")) {
            isFormulaOk = false;
            errorDetails.push(`В ячейке ${addr} нужно ввести формулу через знак =, а не готовый ответ.`);
        } else if (rule.requiredFormulaPart) {
            const hasRequired = rule.requiredFormulaPart.some(part => upperInput.includes(part.toUpperCase()));
            if (!hasRequired) {
                isFormulaOk = false;
                errorDetails.push(`В ячейке ${addr} используйте требуемый элемент: ${rule.requiredFormulaPart.join(" или ")}.`);
            }
        }

        if (isValueOk && isFormulaOk) {
            td.classList.add("cell-correct");
        } else {
            td.classList.add("cell-error");
            allCorrect = false;
            if (isFormulaOk && !isValueOk) {
                const expected = rule.expectedText !== undefined ? rule.expectedText : rule.expectedValue;
                errorDetails.push(`В ячейке ${addr} получилось «${computedVal}», а ожидалось «${expected}».`);
            }
        }
    });

    if (allCorrect) {
        failedAttempts = 0;
        document.getElementById("solution-btn").classList.add("hidden");
        if (!completedLessons.includes(lesson.id)) {
            completedLessons.push(lesson.id);
            localStorage.setItem("excel_logistics_done", JSON.stringify(completedLessons));
            updateProgress();
            const tabs = document.querySelectorAll(".lesson-tab");
            if (tabs[currentLessonIdx]) tabs[currentLessonIdx].classList.add("completed");
        }
        showSuccessWithNextButton();
    } else {
        failedAttempts++;
        if (failedAttempts >= 2) {
            document.getElementById("solution-btn").classList.remove("hidden");
        }
        showFeedback("error", "❌ Есть ошибки: " + (errorDetails[0] || "Проверьте подсвеченные красным ячейки."));
    }
}

function showSuccessWithNextButton() {
    const box = document.getElementById("feedback-box");
    box.className = "feedback-box success";
    box.innerHTML = `<span>🎉 <strong>Отлично!</strong> Задача решена верно.</span>`;

    const mod = window.COURSE_MODULES[currentModuleIdx];
    const hasNextLesson = currentLessonIdx + 1 < mod.lessons.length;
    const hasNextModule = currentModuleIdx + 1 < window.COURSE_MODULES.length;

    if (hasNextLesson || hasNextModule) {
        const nextBtn = document.createElement("button");
        nextBtn.className = "btn-primary";
        nextBtn.textContent = "Следующий урок →";
        nextBtn.onclick = () => {
            if (hasNextLesson) loadLesson(currentModuleIdx, currentLessonIdx + 1);
            else loadLesson(currentModuleIdx + 1, 0);
        };
        box.appendChild(nextBtn);
    }
}

// Экспорт текущей таблицы урока в реальный файл .xlsx
function exportCurrentSheetToXlsx() {
    if (typeof XLSX === "undefined") {
        showFeedback("error", "Библиотека экспорта Excel ещё загружается. Попробуйте через пару секунд.");
        return;
    }
    const lesson = window.COURSE_MODULES[currentModuleIdx].lessons[currentLessonIdx];
    const aoa = [];

    for (let r = 1; r <= lesson.rows; r++) {
        const rowArr = [];
        for (let c = 0; c < lesson.cols; c++) {
            const addr = `${COL_LETTERS[c]}${r}`;
            rowArr.push(sheetData[addr] !== undefined ? sheetData[addr] : "");
        }
        aoa.push(rowArr);
    }

    const ws = XLSX.utils.aoa_to_sheet(aoa);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Логистика_Практика");
    XLSX.writeFile(wb, `${lesson.id}_logistics_excel.xlsx`);
}

function showFeedback(type, text) {
    const box = document.getElementById("feedback-box");
    box.className = `feedback-box ${type}`;
    box.textContent = text;
}

function hideFeedback() {
    document.getElementById("feedback-box").className = "feedback-box hidden";
}

function updateProgress() {
    let total = 0;
    window.COURSE_MODULES.forEach(m => {
        m.lessons.forEach(l => {
            if (Object.keys(l.targets).length > 0) total++;
        });
    });
    const done = completedLessons.length;
    document.getElementById("progress-text").textContent = `Прогресс: ${done} / ${total}`;
    document.getElementById("progress-fill").style.width = total > 0 ? `${(done / total) * 100}%` : "0%";
}

function setupEventListeners() {
    const formulaInput = document.getElementById("formula-input");
    formulaInput.addEventListener("input", (e) => {
        sheetData[selectedCell] = e.target.value;
        recalculateAll();
        updateFormulaHelper(e.target.value);
        highlightReferencedCells(e.target.value);
    });

    formulaInput.addEventListener("keydown", (e) => {
        if (e.key === "F4") {
            e.preventDefault();
            toggleDollarSign(formulaInput);
            return;
        }
        // Комбинация Ctrl + D — копирование верхней формулы вниз
        if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "d") {
            e.preventDefault();
            const col = selectedCell.match(/[A-Z]+/)[0];
            const row = parseInt(selectedCell.match(/\d+/)[0], 10);
            if (row > 2 && !isCellLocked(selectedCell)) {
                const aboveAddr = `${col}${row - 1}`;
                sheetData[selectedCell] = shiftFormulaReferences(sheetData[aboveAddr], 0, 1);
                formulaInput.value = sheetData[selectedCell];
                recalculateAll();
                highlightReferencedCells(formulaInput.value);
            }
            return;
        }

        if (e.key === "Enter") {
            e.preventDefault();
            moveSelection(1, 0);
        } else if (e.key === "ArrowDown" && !formulaInput.value.startsWith("=")) {
            e.preventDefault();
            moveSelection(1, 0);
        } else if (e.key === "ArrowUp" && !formulaInput.value.startsWith("=")) {
            e.preventDefault();
            moveSelection(-1, 0);
        }
    });

    document.getElementById("module-select").addEventListener("change", (e) => {
        loadLesson(Number(e.target.value), 0);
    });

    document.getElementById("layout-btn").onclick = () => {
        document.getElementById("main-container").classList.toggle("vertical-layout");
    };

    document.getElementById("export-xlsx-btn").onclick = exportCurrentSheetToXlsx;
    document.getElementById("check-btn").onclick = checkSolution;

    document.getElementById("hint-btn").onclick = () => {
        const lesson = window.COURSE_MODULES[currentModuleIdx].lessons[currentLessonIdx];
        showFeedback("hint", "💡 Подсказка: " + lesson.hint);
    };

    document.getElementById("solution-btn").onclick = () => {
        const lesson = window.COURSE_MODULES[currentModuleIdx].lessons[currentLessonIdx];
        showFeedback("hint", "👁 Эталонное решение: " + lesson.hint);
    };

    document.getElementById("reset-btn").onclick = () => loadLesson(currentModuleIdx, currentLessonIdx);

    document.getElementById("hotkeys-btn").onclick = () => document.getElementById("hotkeys-modal").classList.remove("hidden");
    document.getElementById("close-modal").onclick = () => document.getElementById("hotkeys-modal").classList.add("hidden");
}

function moveSelection(dRow, dCol) {
    const colIdx = COL_LETTERS.indexOf(selectedCell.match(/[A-Z]+/)[0]);
    const row = parseInt(selectedCell.match(/\d+/)[0], 10);
    const lesson = window.COURSE_MODULES[currentModuleIdx].lessons[currentLessonIdx];

    const newRow = Math.max(2, Math.min(lesson.rows, row + dRow));
    const newCol = Math.max(0, Math.min(lesson.cols - 1, colIdx + dCol));
    selectCell(`${COL_LETTERS[newCol]}${newRow}`);
}
