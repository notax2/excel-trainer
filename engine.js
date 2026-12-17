let currentModuleIdx = 0;
let currentLessonIdx = 0;
let selectedCell = "A1";
let sheetData = {};
let completedLessons = JSON.parse(localStorage.getItem("excel_logistics_done") || "[]");

const COL_LETTERS = ["A", "B", "C", "D", "E", "F", "G", "H"];

document.addEventListener("DOMContentLoaded", () => {
    initModuleSelect();
    loadLesson(0, 0);
    setupEventListeners();
    updateProgress();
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
    const mod = COURSE_MODULES[modIdx];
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
    hideFeedback();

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

            td.onclick = () => selectCell(addr);
            tr.appendChild(td);
        }
        tbody.appendChild(tr);
    }
    table.appendChild(tbody);
    recalculateAll();
}

function selectCell(addr) {
    selectedCell = addr;
    document.querySelectorAll("#excel-grid td").forEach(td => {
        td.classList.toggle("selected", td.dataset.addr === addr);
    });
    document.getElementById("active-cell-label").textContent = addr;

    const lesson = COURSE_MODULES[currentModuleIdx].lessons[currentLessonIdx];
    const formulaInput = document.getElementById("formula-input");
    const isLocked = addr.endsWith("1") || (lesson.initialData[addr] !== undefined && !lesson.targets[addr]);

    formulaInput.value = sheetData[addr] !== undefined ? sheetData[addr] : "";
    formulaInput.disabled = isLocked;
    if (!isLocked) {
        formulaInput.focus();
    }
}

function splitArgs(argsStr) {
    const args = [];
    let depth = 0;
    let current = "";
    for (let ch of argsStr) {
        if (ch === "(") depth++;
        if (ch === ")") depth--;
        if ((ch === ";" || ch === ",") && depth === 0) {
            args.push(current.trim());
            current = "";
        } else {
            current += ch;
        }
    }
    if (current.trim() !== "") args.push(current.trim());
    return args;
}

function evalExpression(expr, visited) {
    let processed = expr.trim().toUpperCase();

    // Обработка процентов вида 15% -> (15/100)
    processed = processed.replace(/(\d+(?:[.,]\d+)?)%/g, (_, num) => `(${num.replace(",", ".")}/100)`);

    // Функции с диапазонами: СУММ, СРЗНАЧ, МИН, МАКС, СЧЁТ, СЧЁТЗ
    const rangeFuncs = [
        { names: ["СУММ", "SUM"], fn: (vals) => vals.reduce((a, b) => a + b, 0) },
        { names: ["СРЗНАЧ", "AVERAGE"], fn: (vals) => (vals.length ? vals.reduce((a, b) => a + b, 0) / vals.length : 0) },
        { names: ["МИН", "MIN"], fn: (vals) => (vals.length ? Math.min(...vals) : 0) },
        { names: ["МАКС", "MAX"], fn: (vals) => (vals.length ? Math.max(...vals) : 0) },
        { names: ["СЧЁТ", "СЧЕТ", "COUNT"], fn: (vals) => vals.length }
    ];

    for (let rf of rangeFuncs) {
        const pattern = new RegExp(`(?:${rf.names.join("|")})\\(\\$?([A-Z]+)\\$?(\\d+):\\$?([A-Z]+)\\$?(\\d+)\\)`, "g");
        processed = processed.replace(pattern, (_, c1, r1, c2, r2) => {
            const vals = getRangeNumericValues(`${c1}${r1}`, `${c2}${r2}`, visited);
            return rf.fn(vals);
        });
    }

    // Функция СЧЁТЗ / COUNTA (считает все непустые ячейки)
    processed = processed.replace(/(?:СЧЁТЗ|СЧЕТЗ|COUNTA)\(\$?([A-Z]+)\$?(\d+):\$?([A-Z]+)\$?(\d+)\)/g, (_, c1, r1, c2, r2) => {
        const vals = getRangeAllValues(`${c1}${r1}`, `${c2}${r2}`, visited);
        return vals.filter(v => v !== "" && v !== undefined).length;
    });

    // Функции округления: ОКРУГЛ, ОКРУГЛВВЕРХ, ОКРУГЛВНИЗ
    const roundRegex = /(ОКРУГЛВВЕРХ|ROUNDUP|ОКРУГЛВНИЗ|ROUNDDOWN|ОКРУГЛ|ROUND)\(([^()]+)\)/g;
    while (roundRegex.test(processed)) {
        processed = processed.replace(roundRegex, (_, funcName, innerArgs) => {
            const parts = splitArgs(innerArgs);
            if (parts.length < 2) return "#ЗНАЧ!";
            const numVal = evalExpression(parts[0], visited);
            const digits = parseInt(evalExpression(parts[1], visited), 10);
            if (typeof numVal !== "number" || isNaN(digits)) return "#ЗНАЧ!";
            const factor = Math.pow(10, digits);
            if (funcName === "ОКРУГЛВВЕРХ" || funcName === "ROUNDUP") {
                return Math.ceil(numVal * factor - 1e-9) / factor;
            } else if (funcName === "ОКРУГЛВНИЗ" || funcName === "ROUNDDOWN") {
                return Math.floor(numVal * factor + 1e-9) / factor;
            } else {
                return Math.round(numVal * factor) / factor;
            }
        });
    }

    // Замена десятичных запятых на точки в числах
    processed = processed.replace(/(\d+),(\d+)/g, "$1.$2");

    // Подстановка значений по адресам ячеек
    let hasTextError = false;
    processed = processed.replace(/\$?([A-Z]+)\$?(\d+)/g, (_, col, row) => {
        const refAddr = `${col}${row}`;
        const val = evaluateCell(refAddr, new Set(visited));
        if (typeof val === "string" && val.startsWith("#")) {
            hasTextError = true;
            return 0;
        }
        if (typeof val === "number") return val;
        if (val === "") return 0;
        hasTextError = true;
        return 0;
    });

    if (hasTextError) return "#ЗНАЧ!";
    if (!/^[0-9+\-*/().\s]+$/.test(processed)) return "#ИМЯ?";

    try {
        const result = Function(`"use strict"; return (${processed})`)();
        if (!isFinite(result)) return "#ДЕЛ/0!";
        return Math.round(result * 10000) / 10000;
    } catch (e) {
        return "#ЗНАЧ!";
    }
}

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

    return evalExpression(str.slice(1), visited);
}

function getRangeNumericValues(startAddr, endAddr, visited) {
    return getRangeAllValues(startAddr, endAddr, visited).filter(v => typeof v === "number");
}

function getRangeAllValues(startAddr, endAddr, visited) {
    const startCol = COL_LETTERS.indexOf(startAddr.match(/[A-Z]+/)[0]);
    const startRow = parseInt(startAddr.match(/\d+/)[0], 10);
    const endCol = COL_LETTERS.indexOf(endAddr.match(/[A-Z]+/)[0]);
    const endRow = parseInt(endAddr.match(/\d+/)[0], 10);

    const values = [];
    for (let r = Math.min(startRow, endRow); r <= Math.max(startRow, endRow); r++) {
        for (let c = Math.min(startCol, endCol); c <= Math.max(startCol, endCol); c++) {
            const val = evaluateCell(`${COL_LETTERS[c]}${r}`, new Set(visited));
            values.push(val);
        }
    }
    return values;
}

function recalculateAll() {
    document.querySelectorAll("#excel-grid td").forEach(td => {
        const addr = td.dataset.addr;
        const val = evaluateCell(addr);
        td.textContent = val;
    });
}

function checkSolution() {
    const lesson = COURSE_MODULES[currentModuleIdx].lessons[currentLessonIdx];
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
        const rawUpper = rawInput.toUpperCase();
        const computedVal = evaluateCell(addr);

        let isValueOk = false;
        if (rule.expectedText !== undefined) {
            isValueOk = String(computedVal).trim().toUpperCase() === rule.expectedText.toUpperCase();
        } else {
            isValueOk = typeof computedVal === "number" && Math.abs(computedVal - rule.expectedValue) < 0.01;
        }

        let isFormulaOk = true;
        if (!rule.allowPlainNumber && !rawUpper.startsWith("=")) {
            isFormulaOk = false;
            errorDetails.push(`В ячейке ${addr} нужно ввести формулу через знак =, а не просто число.`);
        } else if (rule.requiredFormulaPart) {
            const hasRequired = rule.requiredFormulaPart.some(part => rawUpper.includes(part.toUpperCase()));
            if (!hasRequired) {
                isFormulaOk = false;
                errorDetails.push(`В ячейке ${addr} не хватает обязательного элемента (${rule.requiredFormulaPart.join(" или ")}).`);
            }
        }

        if (isValueOk && isFormulaOk) {
            td.classList.add("cell-correct");
        } else {
            td.classList.add("cell-error");
            allCorrect = false;
            if (isFormulaOk && !isValueOk) {
                const expectedShow = rule.expectedText !== undefined ? rule.expectedText : rule.expectedValue;
                errorDetails.push(`В ячейке ${addr} получилось «${computedVal}», а ожидалось «${expectedShow}».`);
            }
        }
    });

    if (allCorrect) {
        showFeedback("success", "🎉 Отлично! Все расчёты выполнены верно. Можете переходить к следующему уроку!");
        if (!completedLessons.includes(lesson.id)) {
            completedLessons.push(lesson.id);
            localStorage.setItem("excel_logistics_done", JSON.stringify(completedLessons));
            updateProgress();
            loadLesson(currentModuleIdx, currentLessonIdx);
        }
    } else {
        showFeedback("error", "❌ Есть ошибки: " + (errorDetails[0] || "Проверьте подсвеченные красным ячейки."));
    }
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
    COURSE_MODULES.forEach(m => {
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
    });

    formulaInput.addEventListener("keydown", (e) => {
        if (e.key === "Enter") {
            const col = selectedCell.match(/[A-Z]+/)[0];
            const row = parseInt(selectedCell.match(/\d+/)[0], 10);
            const lesson = COURSE_MODULES[currentModuleIdx].lessons[currentLessonIdx];
            if (row < lesson.rows) {
                selectCell(`${col}${row + 1}`);
            }
        }
    });

    document.getElementById("module-select").addEventListener("change", (e) => {
        loadLesson(Number(e.target.value), 0);
    });

    document.getElementById("check-btn").onclick = checkSolution;
    document.getElementById("hint-btn").onclick = () => {
        const lesson = COURSE_MODULES[currentModuleIdx].lessons[currentLessonIdx];
        showFeedback("hint", "💡 Подсказка: " + lesson.hint);
    };
    document.getElementById("reset-btn").onclick = () => loadLesson(currentModuleIdx, currentLessonIdx);

    document.getElementById("hotkeys-btn").onclick = () => document.getElementById("hotkeys-modal").classList.remove("hidden");
    document.getElementById("close-modal").onclick = () => document.getElementById("hotkeys-modal").classList.add("hidden");
}
