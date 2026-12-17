let currentModuleIdx = 0;
let currentLessonIdx = 0;
let selectedCell = "A1";
let sheetData = {}; // Хранит сырые вводы пользователя (формулы или числа)
let completedLessons = JSON.parse(localStorage.getItem("excel_logistics_done") || "[]");

const COL_LETTERS = ["A", "B", "C", "D", "E", "F", "G", "H"];

// Инициализация приложения после загрузки страницы
document.addEventListener("DOMContentLoaded", () => {
    initModuleSelect();
    loadLesson(0, 0);
    setupEventListeners();
    updateProgress();
});

// Заполнение выпадающего списка модулей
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

// Загрузка выбранного модуля и урока
function loadLesson(modIdx, lessIdx) {
    currentModuleIdx = modIdx;
    currentLessonIdx = lessIdx;
    const mod = COURSE_MODULES[modIdx];
    const lesson = mod.lessons[lessIdx];

    // Обновляем вкладки уроков в левой панели
    const tabsContainer = document.getElementById("lesson-tabs");
    tabsContainer.innerHTML = "";
    mod.lessons.forEach((l, idx) => {
        const btn = document.createElement("button");
        btn.className = "lesson-tab" + (idx === lessIdx ? " active" : "") + (completedLessons.includes(l.id) ? " completed" : "");
        btn.textContent = l.tabTitle;
        btn.onclick = () => loadLesson(modIdx, idx);
        tabsContainer.appendChild(btn);
    });

    // Выводим теорию и текст задания
    document.getElementById("lesson-title").textContent = lesson.title;
    document.getElementById("lesson-theory").innerHTML = lesson.theory;
    document.getElementById("lesson-task").innerHTML = lesson.task;
    hideFeedback();

    // Инициализируем данные таблицы для текущего урока
    sheetData = {};
    lesson.headers.forEach((h, cIdx) => {
        sheetData[`${COL_LETTERS[cIdx]}1`] = h;
    });
    Object.entries(lesson.initialData).forEach(([cell, val]) => {
        sheetData[cell] = val;
    });

    renderGrid(lesson);

    // Автоматически выделяем первую целевую ячейку
    const targetKeys = Object.keys(lesson.targets);
    selectCell(targetKeys.length > 0 ? targetKeys[0] : "A2");
}

// Отрисовка сетки ячеек Excel
function renderGrid(lesson) {
    const table = document.getElementById("excel-grid");
    table.innerHTML = "";

    // Шапка с буквами столбцов (A, B, C...)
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

    // Строки таблицы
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

// Выбор активной ячейки и синхронизация со строкой формул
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

// Движок вычисления формул (поддержка русских и английских функций + ссылок с $)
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

        // Функция СУММ / SUM по диапазону (например, СУММ(D2:D4))
        expr = expr.replace(/(?:СУММ|SUM)\(\$?([A-Z]+)\$?(\d+):\$?([A-Z]+)\$?(\d+)\)/g, (_, c1, r1, c2, r2) => {
            const vals = getRangeValues(`${c1}${r1}`, `${c2}${r2}`, visited);
            return vals.reduce((acc, v) => acc + (Number(v) || 0), 0);
        });

        // Функция СРЗНАЧ / AVERAGE по диапазону
        expr = expr.replace(/(?:СРЗНАЧ|AVERAGE)\(\$?([A-Z]+)\$?(\d+):\$?([A-Z]+)\$?(\d+)\)/g, (_, c1, r1, c2, r2) => {
            const vals = getRangeValues(`${c1}${r1}`, `${c2}${r2}`, visited);
            if (vals.length === 0) return 0;
            return vals.reduce((acc, v) => acc + (Number(v) || 0), 0) / vals.length;
        });

        // Подстановка значений по ссылкам на ячейки (учитывая закрепление $)
        expr = expr.replace(/\$?([A-Z]+)\$?(\d+)/g, (_, col, row) => {
            const refAddr = `${col}${row}`;
            const val = evaluateCell(refAddr, new Set(visited));
            return typeof val === "number" ? val : 0;
        });

        // Проверка безопасности и вычисление математического выражения
        if (!/^[0-9+\-*/().\s]+$/.test(expr)) return "#ОШИБКА!";
        const result = Function(`"use strict"; return (${expr})`)();
        return Math.round(result * 10000) / 10000;
    } catch (e) {
        return "#ЗНАЧ!";
    }
}

// Получение массива числовых значений из диапазона ячеек
function getRangeValues(startAddr, endAddr, visited) {
    const startCol = COL_LETTERS.indexOf(startAddr.match(/[A-Z]+/)[0]);
    const startRow = parseInt(startAddr.match(/\d+/)[0], 10);
    const endCol = COL_LETTERS.indexOf(endAddr.match(/[A-Z]+/)[0]);
    const endRow = parseInt(endAddr.match(/\d+/)[0], 10);

    const values = [];
    for (let r = Math.min(startRow, endRow); r <= Math.max(startRow, endRow); r++) {
        for (let c = Math.min(startCol, endCol); c <= Math.max(startCol, endCol); c++) {
            const val = evaluateCell(`${COL_LETTERS[c]}${r}`, new Set(visited));
            if (typeof val === "number") values.push(val);
        }
    }
    return values;
}

// Пересчёт всей таблицы
function recalculateAll() {
    document.querySelectorAll("#excel-grid td").forEach(td => {
        const addr = td.dataset.addr;
        const val = evaluateCell(addr);
        td.textContent = val;
    });
}

// Проверка решения пользователя по эталонам урока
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
        const rawFormula = String(sheetData[addr] || "").toUpperCase();
        const computedVal = evaluateCell(addr);

        let isValueOk = Math.abs(Number(computedVal) - rule.expectedValue) < 0.01;
        let isFormulaOk = true;

        if (!rawFormula.startsWith("=")) {
            isFormulaOk = false;
            errorDetails.push(`В ячейке ${addr} нужно ввести формулу через знак =, а не просто число.`);
        } else if (rule.requiredFormulaPart) {
            const hasRequired = rule.requiredFormulaPart.some(part => rawFormula.includes(part.toUpperCase()));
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
                errorDetails.push(`В ячейке ${addr} получилось ${computedVal}, а ожидалось ${rule.expectedValue}.`);
            }
        }
    });

    if (allCorrect) {
        showFeedback("success", "🎉 Отлично! Все формулы и расчёты выполнены верно. Можете переходить к следующему уроку!");
        if (!completedLessons.includes(lesson.id)) {
            completedLessons.push(lesson.id);
            localStorage.setItem("excel_logistics_done", JSON.stringify(completedLessons));
            updateProgress();
            loadLesson(currentModuleIdx, currentLessonIdx);
        }
    } else {
        showFeedback("error", "❌ Есть ошибки: " + (errorDetails[0] || "Проверьте формулы в подсвеченных красным ячейках."));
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

// Обновление шкалы прогресса в шапке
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

// Настройка обработчиков событий (ввод формул, Enter, кнопки)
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
