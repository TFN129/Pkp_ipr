document.addEventListener("DOMContentLoaded", function() {
    // Находим все таблицы, к которым нужно применить инструменты
    const tables = document.querySelectorAll('[data-table-tools]');
    
    tables.forEach(table => {
        const tableId = table.getAttribute('data-table-id');
        if (!tableId) return;

        // 1. Загружаем сохраненные настройки
        const prefsKey = 'tt_prefs_' + tableId + '_v2'; // Используем новый ключ
        let prefs = JSON.parse(localStorage.getItem(prefsKey)) || { hidden: [], order: [] };

        // Применяем настройки (скрываем колонки, меняем порядок)
        applyPreferences(table, prefs);

        // 2. Настройка сортировки
        const headers = table.querySelectorAll('th[data-sortable]');
        headers.forEach(header => {
            header.style.cursor = 'pointer';
            header.addEventListener('click', () => {
                const sortKey = header.getAttribute('data-sortable');
                const currentUrl = new URL(window.location.href);
                const currentSort = currentUrl.searchParams.get('sort');
                const currentDir = currentUrl.searchParams.get('dir') || 'desc';

                if (currentSort === sortKey) {
                    currentUrl.searchParams.set('dir', currentDir === 'asc' ? 'desc' : 'asc');
                } else {
                    currentUrl.searchParams.set('sort', sortKey);
                    currentUrl.searchParams.set('dir', 'asc');
                }
                window.location.href = currentUrl.toString();
            });
        });

        // Добавляем индикаторы сортировки
        const urlParams = new URLSearchParams(window.location.search);
        const currentSort = urlParams.get('sort');
        const currentDir = urlParams.get('dir') || 'desc';
        if (currentSort) {
            const activeHeader = table.querySelector(`th[data-sortable="${currentSort}"]`);
            if (activeHeader) {
                activeHeader.classList.add('tt-sorted');
                activeHeader.innerHTML += ` <span class="tt-sort-indicator">${currentDir === 'asc' ? '▲' : '▼'}</span>`;
            }
        }

        // 3. Кнопка "Настроить столбцы"
        const settingsBtns = document.querySelectorAll(`[data-tt-settings="${tableId}"]`);
        settingsBtns.forEach(btn => {
            btn.addEventListener('click', function(e) {
                e.preventDefault();
                openSettingsModal(table, tableId, prefsKey);
            });
        });

        // 4. Кнопка "Экспорт в Excel"
        const exportBtns = document.querySelectorAll(`[data-tt-export="${tableId}"]`);
        exportBtns.forEach(btn => {
            btn.addEventListener('click', function(e) {
                e.preventDefault();
                const url = btn.getAttribute('data-tt-export-url');
                if (url) {
                    const visibleCols = getVisibleColumns(table, prefs);
                    const exportUrl = new URL(url, window.location.origin);
                    
                    // Переносим текущие фильтры в URL экспорта
                    const form = document.getElementById('filter-form');
                    if (form) {
                        const formData = new FormData(form);
                        formData.forEach((value, key) => {
                            if (value) exportUrl.searchParams.set(key, value);
                        });
                    }
                    exportUrl.searchParams.set('cols', visibleCols.join(','));
                    window.location.href = exportUrl.toString();
                }
            });
        });
    });
});

// Функция применения настроек
function applyPreferences(table, prefs) {
    const headers = Array.from(table.querySelectorAll('thead th'));
    const rows = Array.from(table.querySelectorAll('tbody tr'));

    // Скрываем колонки
    headers.forEach(th => {
        const col = th.getAttribute('data-col');
        if (col && prefs.hidden.includes(col)) {
            table.querySelectorAll(`[data-col="${col}"]`).forEach(el => el.style.display = 'none');
        }
    });

    // Меняем порядок (если сохранен)
    if (prefs.order && prefs.order.length > 0) {
        const ths = Array.from(table.querySelectorAll('thead th'));
        ths.sort((a, b) => {
            const aIdx = prefs.order.indexOf(a.getAttribute('data-col'));
            const bIdx = prefs.order.indexOf(b.getAttribute('data-col'));
            return (aIdx === -1 ? 99 : aIdx) - (bIdx === -1 ? 99 : bIdx);
        });

        const trHead = table.querySelector('thead tr');
        trHead.innerHTML = '';
        ths.forEach(th => trHead.appendChild(th));

        rows.forEach(row => {
            const tds = Array.from(row.querySelectorAll('td'));
            tds.sort((a, b) => {
                const aIdx = prefs.order.indexOf(a.getAttribute('data-col'));
                const bIdx = prefs.order.indexOf(b.getAttribute('data-col'));
                return (aIdx === -1 ? 99 : aIdx) - (bIdx === -1 ? 99 : bIdx);
            });
            row.innerHTML = '';
            tds.forEach(td => row.appendChild(td));
        });
    }
}

// Функция получения видимых колонок для экспорта
function getVisibleColumns(table, prefs) {
    const ths = table.querySelectorAll('thead th');
    const visible = [];
    ths.forEach(th => {
        const col = th.getAttribute('data-col');
        if (col && !prefs.hidden.includes(col)) {
            visible.push(col);
        }
    });
    return visible;
}

// Функция открытия модального окна
function openSettingsModal(table, tableId, prefsKey) {
    // ЗАЩИТА ОТ ДУБЛИРОВАНИЯ: если окно уже открыто, ничего не делаем
    if (document.getElementById('tt-modal-backdrop')) return;

    let prefs = JSON.parse(localStorage.getItem(prefsKey)) || { hidden: [], order: [] };
    const ths = Array.from(table.querySelectorAll('thead th'));
    
    // Формируем полный список колонок
    const allCols = ths.map(th => th.getAttribute('data-col')).filter(Boolean);
    if (prefs.order.length === 0) {
        prefs.order = [...allCols];
    } else {
        allCols.forEach(col => { if (!prefs.order.includes(col)) prefs.order.push(col); });
        prefs.order = prefs.order.filter(col => allCols.includes(col));
    }

    let colsHtml = '';
    prefs.order.forEach((colKey, index) => {
        const th = ths.find(t => t.getAttribute('data-col') === colKey);
        if (!th) return;
        const label = th.getAttribute('data-label') || colKey;
        const isVisible = !prefs.hidden.includes(colKey);
        
        colsHtml += `
            <div class="tt-col-row" data-col="${colKey}">
                <input type="checkbox" ${isVisible ? 'checked' : ''} class="tt-col-visible">
                <span class="tt-col-name">${label}</span>
                <button type="button" class="tt-arrow tt-up" ${index === 0 ? 'disabled' : ''}>↑</button>
                <button type="button" class="tt-arrow tt-down" ${index === prefs.order.length - 1 ? 'disabled' : ''}>↓</button>
            </div>
        `;
    });

    // Вставляем модальное окно ПРЯМО В BODY (это гарантирует, что оно будет поверх всего)
    const modalHtml = `
        <div class="tt-modal-backdrop" id="tt-modal-backdrop">
            <div class="tt-modal">
                <div class="tt-modal-header">
                    <span>Настройка столбцов</span>
                    <button type="button" class="tt-modal-close" id="tt-modal-close">&times;</button>
                </div>
                <div class="tt-modal-body">
                    <p style="font-size:12px;color:#666;margin-top:0;">Порядок меняется кнопками ↑ / ↓. Галочка — видимость.</p>
                    <div class="tt-cols" id="tt-cols-list">
                        ${colsHtml}
                    </div>
                </div>
                <div class="tt-modal-footer">
                    <button type="button" class="btn" id="tt-modal-save">Применить</button>
                    <button type="button" class="btn btn-secondary" id="tt-modal-cancel">Сбросить</button>
                </div>
            </div>
        </div>
    `;

    document.body.insertAdjacentHTML('beforeend', modalHtml);

    const backdrop = document.getElementById('tt-modal-backdrop');
    const list = document.getElementById('tt-cols-list');

    // Закрытие окна
    const closeModal = () => backdrop.remove();
    document.getElementById('tt-modal-close').addEventListener('click', closeModal);
    document.getElementById('tt-modal-cancel').addEventListener('click', () => {
        localStorage.removeItem(prefsKey);
        closeModal();
        window.location.reload();
    });
    backdrop.addEventListener('click', (e) => {
        if (e.target === backdrop) closeModal();
    });

    // Кнопки вверх/вниз
    list.addEventListener('click', (e) => {
        if (e.target.classList.contains('tt-up')) {
            const row = e.target.closest('.tt-col-row');
            if (row.previousElementSibling) list.insertBefore(row, row.previousElementSibling);
            updateButtonsState(list);
        } else if (e.target.classList.contains('tt-down')) {
            const row = e.target.closest('.tt-col-row');
            if (row.nextElementSibling) list.insertBefore(row.nextElementSibling, row);
            updateButtonsState(list);
        }
    });

    // Кнопка "Применить"
    document.getElementById('tt-modal-save').addEventListener('click', () => {
        const newHidden = [];
        const newOrder = [];
        list.querySelectorAll('.tt-col-row').forEach(row => {
            const colKey = row.getAttribute('data-col');
            newOrder.push(colKey);
            if (!row.querySelector('.tt-col-visible').checked) {
                newHidden.push(colKey);
            }
        });
        localStorage.setItem(prefsKey, JSON.stringify({ hidden: newHidden, order: newOrder }));
        closeModal();
        window.location.reload();
    });
}

function updateButtonsState(list) {
    const rows = Array.from(list.querySelectorAll('.tt-col-row'));
    rows.forEach((row, index) => {
        row.querySelector('.tt-up').disabled = index === 0;
        row.querySelector('.tt-down').disabled = index === rows.length - 1;
    });
}