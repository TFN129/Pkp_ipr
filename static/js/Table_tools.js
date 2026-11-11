/**
 * table_tools.js — универсальные инструменты для табличных списков.
 *
 * Возможности:
 *  - Скрытие/показ столбцов с сохранением в localStorage
 *  - Изменение порядка столбцов с сохранением
 *  - Сортировка через URL (клик по заголовку)
 *  - Экспорт в Excel только видимых столбцов
 *
 * Подключение:
 *   <table data-table-tools data-table-id="ipr_list"> ... </table>
 *   <button data-tt-export>Экспорт</button>
 *   <button data-tt-settings>Настроить столбцы</button>
 *   <div id="tt-settings-modal"></div>
 */
(function () {
    'use strict';

    function getTable(id) {
        return document.querySelector(`table[data-table-tools][data-table-id="${id}"]`);
    }

    function loadPrefs(id) {
        try {
            const raw = localStorage.getItem('tt_prefs_' + id);
            return raw ? JSON.parse(raw) : null;
        } catch (e) {
            return null;
        }
    }

    function savePrefs(id, prefs) {
        try {
            localStorage.setItem('tt_prefs_' + id, JSON.stringify(prefs));
        } catch (e) {}
    }

    // ---------- Применение настроек к таблице ----------

    function applyPrefs(table, prefs) {
        const ths = Array.from(table.querySelectorAll('thead th[data-col]'));
        const allCols = ths.map(th => th.dataset.col);

        // 1. Порядок: массив col-ключей в нужном порядке
        const order = (prefs && prefs.order && prefs.order.length)
            ? prefs.order.filter(c => allCols.includes(c))
                .concat(allCols.filter(c => !prefs.order.includes(c)))
            : allCols;

        // 2. Видимость
        const hidden = new Set((prefs && prefs.hidden) || []);

        // Переставляем <th>
        const thead = table.querySelector('thead tr');
        order.forEach(col => {
            const th = table.querySelector(`thead th[data-col="${col}"]`);
            if (th) thead.appendChild(th);
        });

        // Переставляем <td> в каждой строке
        table.querySelectorAll('tbody tr').forEach(tr => {
            order.forEach(col => {
                const idx = allCols.indexOf(col);
                // Найдём td по data-col
                const td = tr.querySelector(`td[data-col="${col}"]`);
                if (td) tr.appendChild(td);
            });
        });

        // Применяем скрытие
        allCols.forEach(col => {
            const visible = !hidden.has(col);
            table.querySelectorAll(`[data-col="${col}"]`).forEach(el => {
                el.style.display = visible ? '' : 'none';
            });
        });
    }

    // ---------- Модалка настроек ----------

    function openSettings(tableId) {
        const table = getTable(tableId);
        if (!table) return;

        const prefs = loadPrefs(tableId) || {};
        const hidden = new Set(prefs.hidden || []);
        const order = (prefs.order && prefs.order.length)
            ? prefs.order.filter(c => table.querySelector(`th[data-col="${c}"]`))
            : Array.from(table.querySelectorAll('thead th[data-col]')).map(th => th.dataset.col);

        const allCols = {};
        table.querySelectorAll('thead th[data-col]').forEach(th => {
            allCols[th.dataset.col] = th.dataset.label || th.textContent.trim();
        });

        // Строим модалку
        const modal = document.createElement('div');
        modal.className = 'tt-modal-backdrop';
        modal.innerHTML = `
            <div class="tt-modal">
                <div class="tt-modal-header">
                    <span>Настройка столбцов</span>
                    <button type="button" class="tt-modal-close">×</button>
                </div>
                <div class="tt-modal-body">
                    <p style="color:#666;font-size:12px;margin-top:0">
                        Порядок меняется кнопками ↑ / ↓. Галочка — видимость.
                    </p>
                    <div class="tt-cols"></div>
                </div>
                <div class="tt-modal-footer">
                    <button type="button" class="btn" data-tt-apply>Применить</button>
                    <button type="button" class="btn btn-secondary" data-tt-reset>Сбросить</button>
                </div>
            </div>
        `;
        document.body.appendChild(modal);

        function renderCols() {
            const container = modal.querySelector('.tt-cols');
            container.innerHTML = '';
            order.forEach((col, idx) => {
                const row = document.createElement('div');
                row.className = 'tt-col-row';
                row.innerHTML = `
                    <input type="checkbox" data-col-key="${col}" ${hidden.has(col) ? '' : 'checked'}>
                    <span class="tt-col-name">${allCols[col] || col}</span>
                    <button type="button" class="tt-arrow" data-move="up" data-col="${col}" ${idx === 0 ? 'disabled' : ''}>↑</button>
                    <button type="button" class="tt-arrow" data-move="down" data-col="${col}" ${idx === order.length - 1 ? 'disabled' : ''}>↓</button>
                `;
                container.appendChild(row);
            });
        }

        renderCols();

        // Обработчики
        modal.addEventListener('click', (e) => {
            if (e.target.matches('.tt-modal-close')) {
                document.body.removeChild(modal);
            }
            if (e.target.matches('[data-tt-apply]')) {
                const newHidden = [];
                modal.querySelectorAll('input[data-col-key]').forEach(cb => {
                    if (!cb.checked) newHidden.push(cb.dataset.colKey);
                });
                // Порядок пересобираем из DOM
                const newOrder = Array.from(modal.querySelectorAll('.tt-col-row'))
                    .map(r => r.querySelector('input').dataset.colKey);
                savePrefs(tableId, { hidden: newHidden, order: newOrder });
                applyPrefs(table, { hidden: newHidden, order: newOrder });
                document.body.removeChild(modal);
            }
            if (e.target.matches('[data-tt-reset]')) {
                localStorage.removeItem('tt_prefs_' + tableId);
                document.body.removeChild(modal);
                applyPrefs(table, { hidden: [], order: Object.keys(allCols) });
            }
            const moveBtn = e.target.closest('[data-move]');
            if (moveBtn) {
                const col = moveBtn.dataset.col;
                const dir = moveBtn.dataset.move;
                const idx = order.indexOf(col);
                if (idx < 0) return;
                if (dir === 'up' && idx > 0) {
                    [order[idx - 1], order[idx]] = [order[idx], order[idx - 1]];
                } else if (dir === 'down' && idx < order.length - 1) {
                    [order[idx + 1], order[idx]] = [order[idx], order[idx + 1]];
                }
                renderCols();
            }
        });
    }

    // ---------- Сортировка через URL ----------

    function currentParams() {
        return new URLSearchParams(window.location.search);
    }

    function buildUrl(newParams) {
        const params = currentParams();
        for (const [k, v] of Object.entries(newParams)) {
            if (v === null || v === undefined || v === '') {
                params.delete(k);
            } else {
                params.set(k, v);
            }
        }
        const qs = params.toString();
        return window.location.pathname + (qs ? '?' + qs : '');
    }

    function initSortable(table) {
        table.querySelectorAll('thead th[data-sortable]').forEach(th => {
            const col = th.dataset.sortable;
            const currentSort = currentParams().get('sort');
            const currentDir = currentParams().get('dir') || 'desc';
            // Индикатор текущей сортировки
            if (currentSort === col) {
                th.classList.add('tt-sorted');
                const indicator = document.createElement('span');
                indicator.className = 'tt-sort-indicator';
                indicator.textContent = currentDir === 'asc' ? ' ▲' : ' ▼';
                th.appendChild(indicator);
            }
            th.addEventListener('click', () => {
                const params = currentParams();
                const cur = params.get('sort');
                const dir = params.get('dir') || 'desc';
                let newDir = 'asc';
                if (cur === col && dir === 'asc') newDir = 'desc';
                window.location.href = buildUrl({ sort: col, dir: newDir });
            });
            th.style.cursor = 'pointer';
        });
    }

    // ---------- Экспорт в Excel только видимых столбцов ----------

    function exportExcel(tableId, exportUrl) {
        const table = getTable(tableId);
        if (!table) return;
        const visible = [];
        table.querySelectorAll('thead th[data-col]').forEach(th => {
            if (th.style.display !== 'none') {
                visible.push(th.dataset.col);
            }
        });
        // Убираем actions — нет смысла в Excel
        const cols = visible.filter(c => c !== 'actions');
        const url = buildUrl({ cols: cols.join(',') });
        // Меняем только путь на экспортный, сохраняя query
        const params = new URLSearchParams(window.location.search);
        params.set('cols', cols.join(','));
        window.location.href = exportUrl + '?' + params.toString();
    }

    // ---------- Инициализация ----------

    document.addEventListener('DOMContentLoaded', () => {
        // Применяем сохранённые настройки ко всем таблицам с data-table-tools
        document.querySelectorAll('table[data-table-tools]').forEach(table => {
            const prefs = loadPrefs(table.dataset.tableId);
            if (prefs) applyPrefs(table, prefs);
            initSortable(table);
        });

        // Кнопки
        document.querySelectorAll('[data-tt-settings]').forEach(btn => {
            btn.addEventListener('click', () => {
                openSettings(btn.dataset.ttSettings);
            });
        });
        document.querySelectorAll('[data-tt-export]').forEach(btn => {
            btn.addEventListener('click', () => {
                exportExcel(btn.dataset.ttExport, btn.dataset.ttExportUrl);
            });
        });
    });
})();