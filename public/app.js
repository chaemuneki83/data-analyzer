// ================================================================
// Discovery Data Analyzer - Main Application
// ================================================================

(function () {
    'use strict';

    // ---- State ----
    let allData = [];       // All rows from the Excel file
    let filteredData = [];  // Data after filter applied
    let headers = [];       // Column headers (cleaned)
    let rawHeaders = [];    // Column headers (raw, with newlines)
    let currentPage = 1;
    const PAGE_SIZE = 50;
    let sortCol = -1;
    let sortDir = 'asc';
    let charts = {};

    // ---- Column mapping (cleaned header -> key) ----
    const FILTER_COLUMNS = [
        {
            key: '브랜드키워드',
            match: (h) => h.includes('브랜드') && h.includes('키워드'),
            type: 'select',   // O / X
            badgeClass: 'badge-text',
            badgeLabel: '텍스트'
        },
        {
            key: '쇼핑성키워드',
            match: (h) => h.includes('쇼핑성') && h.includes('키워드'),
            type: 'select',
            badgeClass: 'badge-text',
            badgeLabel: '텍스트'
        },
        {
            key: '작년검색량',
            match: (h) => h.includes('작년') && h.includes('검색량') && !h.includes('최대') && !h.includes('월'),
            type: 'range',
            badgeClass: 'badge-number',
            badgeLabel: '숫자'
        },
        {
            key: '계절성',
            match: (h) => h === '계절성' || (h.includes('계절성') && !h.includes('월')),
            type: 'select',
            badgeClass: 'badge-text',
            badgeLabel: '텍스트'
        },
        {
            key: '계절성월',
            match: (h) => h.includes('계절성') && h.includes('월'),
            type: 'range',
            badgeClass: 'badge-number',
            badgeLabel: '숫자'
        },
        {
            key: '쿠팡해외배송비율',
            match: (h) => h.includes('쿠팡') && h.includes('해외') && h.includes('배송') && h.includes('비율'),
            type: 'range',
            badgeClass: 'badge-percent',
            badgeLabel: '비율'
        },
        {
            key: '쿠팡해외배송총리뷰수',
            match: (h) => h.includes('쿠팡') && h.includes('해외') && h.includes('배송') && h.includes('총리뷰'),
            type: 'range',
            badgeClass: 'badge-number',
            badgeLabel: '숫자'
        }
    ];

    // ---- Column index cache ----
    let colIndexMap = {}; // key -> index in headers[]

    // ---- DOM refs ----
    const $ = (sel) => document.querySelector(sel);
    const $$ = (sel) => document.querySelectorAll(sel);

    const dom = {
        dropZone: $('#dropZone'),
        fileInput: $('#fileInput'),
        uploadSection: $('#uploadSection'),
        analysisSection: $('#analysisSection'),
        fileName: $('#fileName'),
        rowCount: $('#rowCount'),
        resetBtn: $('#resetBtn'),
        filterGrid: $('#filterGrid'),
        applyFilterBtn: $('#applyFilterBtn'),
        resetFilterBtn: $('#resetFilterBtn'),
        statsOverview: $('#statsOverview'),
        tableHead: $('#tableHead'),
        tableBody: $('#tableBody'),
        filteredCount: $('#filteredCount'),
        exportBtn: $('#exportBtn'),
        pagination: $('#pagination'),
        toast: $('#toast'),
        toastMessage: $('#toastMessage'),
        dataStatus: $('#dataStatus'),
    };

    // ================================================================
    //  INIT
    // ================================================================
    function init() {
        bindEvents();
    }

    function bindEvents() {
        // Upload
        dom.dropZone.addEventListener('click', () => dom.fileInput.click());
        dom.fileInput.addEventListener('change', handleFileSelect);
        dom.dropZone.addEventListener('dragover', (e) => {
            e.preventDefault();
            dom.dropZone.classList.add('dragover');
        });
        dom.dropZone.addEventListener('dragleave', () => {
            dom.dropZone.classList.remove('dragover');
        });
        dom.dropZone.addEventListener('drop', (e) => {
            e.preventDefault();
            dom.dropZone.classList.remove('dragover');
            const file = e.dataTransfer.files[0];
            if (file) processFile(file);
        });

        // Buttons
        dom.resetBtn.addEventListener('click', resetApp);
        dom.applyFilterBtn.addEventListener('click', applyFilters);
        dom.resetFilterBtn.addEventListener('click', resetFilters);
        dom.exportBtn.addEventListener('click', exportFiltered);
    }

    // ================================================================
    //  FILE HANDLING
    // ================================================================
    function handleFileSelect(e) {
        const file = e.target.files[0];
        if (file) processFile(file);
    }

    function processFile(file) {
        if (!file.name.match(/\.xlsx?$/i)) {
            showToast('엑셀 파일(.xlsx)만 업로드 가능합니다.', 'error');
            return;
        }

        showLoading();

        const reader = new FileReader();
        reader.onload = (e) => {
            try {
                const data = new Uint8Array(e.target.result);
                const workbook = XLSX.read(data, { type: 'array' });
                const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
                const jsonData = XLSX.utils.sheet_to_json(firstSheet, { header: 1, defval: '' });

                if (jsonData.length < 2) {
                    showToast('데이터가 부족합니다. 헤더와 데이터가 포함된 파일을 업로드하세요.', 'error');
                    hideLoading();
                    return;
                }

                // Clean headers: replace newlines with empty string
                rawHeaders = jsonData[0].map(h => String(h));
                headers = rawHeaders.map(h => String(h).replace(/\n/g, '').replace(/\r/g, '').trim());

                // Map filter column indices
                colIndexMap = {};
                FILTER_COLUMNS.forEach((fc) => {
                    const idx = headers.findIndex(h => fc.match(h));
                    if (idx !== -1) {
                        colIndexMap[fc.key] = idx;
                    }
                });

                // Parse rows
                allData = [];
                for (let i = 1; i < jsonData.length; i++) {
                    const row = jsonData[i];
                    if (row.length === 0 || row.every(c => c === '')) continue;
                    allData.push(row);
                }

                filteredData = [...allData];

                // Update UI
                dom.fileName.textContent = file.name;
                dom.rowCount.textContent = `${allData.length}행`;
                dom.uploadSection.classList.add('hidden');
                dom.analysisSection.classList.remove('hidden');

                // Status
                const dot = dom.dataStatus.querySelector('.status-dot');
                const txt = dom.dataStatus.querySelector('.status-text');
                dot.classList.add('active');
                txt.textContent = `${allData.length}행 로드됨`;

                buildFilterUI();
                updateStats();
                updateCharts();
                renderTable();

                showToast(`${allData.length}개의 데이터를 성공적으로 불러왔습니다.`, 'success');
            } catch (err) {
                console.error(err);
                showToast('파일을 읽는 중 오류가 발생했습니다: ' + err.message, 'error');
            }
            hideLoading();
        };
        reader.readAsArrayBuffer(file);
    }

    // ================================================================
    //  FILTER UI
    // ================================================================
    function buildFilterUI() {
        dom.filterGrid.innerHTML = '';

        FILTER_COLUMNS.forEach((fc) => {
            const colIdx = colIndexMap[fc.key];
            if (colIdx === undefined) return;

            const card = document.createElement('div');
            card.className = 'filter-card';
            card.id = `filter-card-${fc.key}`;

            if (fc.type === 'select') {
                // Gather unique values
                const values = new Set();
                allData.forEach(row => {
                    const v = String(row[colIdx] || '').trim();
                    if (v) values.add(v);
                });
                const sortedValues = [...values].sort();

                card.innerHTML = `
                    <div class="filter-label">
                        <span class="filter-label-text">${headers[colIdx]}</span>
                        <span class="filter-label-badge ${fc.badgeClass}">${fc.badgeLabel}</span>
                    </div>
                    <select class="filter-select" id="filter-${fc.key}">
                        <option value="">전체</option>
                        ${sortedValues.map(v => `<option value="${v}">${v}</option>`).join('')}
                    </select>
                `;
            } else {
                // Range filter
                let min = Infinity, max = -Infinity;
                allData.forEach(row => {
                    const v = parseNumber(row[colIdx]);
                    if (!isNaN(v)) {
                        if (v < min) min = v;
                        if (v > max) max = v;
                    }
                });
                if (min === Infinity) { min = 0; max = 0; }

                const displayMin = fc.badgeLabel === '비율' ? formatPercent(min) : formatNumber(min);
                const displayMax = fc.badgeLabel === '비율' ? formatPercent(max) : formatNumber(max);

                card.innerHTML = `
                    <div class="filter-label">
                        <span class="filter-label-text">${headers[colIdx]}</span>
                        <span class="filter-label-badge ${fc.badgeClass}">${fc.badgeLabel}</span>
                    </div>
                    <div class="filter-inputs">
                        <input type="number" class="filter-input" id="filter-${fc.key}-min" placeholder="최소" step="any">
                        <span class="filter-separator">~</span>
                        <input type="number" class="filter-input" id="filter-${fc.key}-max" placeholder="최대" step="any">
                    </div>
                    <div class="filter-range-info">
                        <span>범위: ${displayMin}</span>
                        <span>~ ${displayMax}</span>
                    </div>
                `;
            }

            dom.filterGrid.appendChild(card);
        });

        // Attach events to highlight active filters
        dom.filterGrid.querySelectorAll('.filter-input, .filter-select').forEach(el => {
            el.addEventListener('change', () => {
                const card = el.closest('.filter-card');
                const hasValue = el.value !== '';
                if (hasValue) {
                    card.classList.add('active');
                } else {
                    // Check sibling inputs
                    const inputs = card.querySelectorAll('.filter-input, .filter-select');
                    const anyActive = [...inputs].some(inp => inp.value !== '');
                    if (!anyActive) card.classList.remove('active');
                }
            });
            el.addEventListener('input', () => {
                const card = el.closest('.filter-card');
                const inputs = card.querySelectorAll('.filter-input, .filter-select');
                const anyActive = [...inputs].some(inp => inp.value !== '');
                card.classList.toggle('active', anyActive);
            });
        });
    }

    // ================================================================
    //  FILTER LOGIC
    // ================================================================
    function applyFilters() {
        filteredData = allData.filter(row => {
            for (const fc of FILTER_COLUMNS) {
                const colIdx = colIndexMap[fc.key];
                if (colIdx === undefined) continue;

                if (fc.type === 'select') {
                    const sel = $(`#filter-${fc.key}`);
                    if (!sel) continue;
                    const val = sel.value;
                    if (val === '') continue;
                    const cellVal = String(row[colIdx] || '').trim();
                    if (cellVal !== val) return false;
                } else {
                    const minEl = $(`#filter-${fc.key}-min`);
                    const maxEl = $(`#filter-${fc.key}-max`);
                    if (!minEl || !maxEl) continue;
                    let minVal = minEl.value !== '' ? parseFloat(minEl.value) : null;
                    let maxVal = maxEl.value !== '' ? parseFloat(maxEl.value) : null;

                    if (fc.badgeLabel === '비율') {
                        if (minVal !== null) minVal = minVal / 100;
                        if (maxVal !== null) maxVal = maxVal / 100;
                    }

                    if (minVal === null && maxVal === null) continue;

                    const cellVal = parseNumber(row[colIdx]);

                    // If cell is not a number (e.g. "없음"), handle it
                    if (isNaN(cellVal)) {
                        // "없음" or non-numeric: exclude if filter is set
                        return false;
                    }

                    if (minVal !== null && cellVal < minVal) return false;
                    if (maxVal !== null && cellVal > maxVal) return false;
                }
            }
            return true;
        });

        currentPage = 1;
        sortCol = -1;
        sortDir = 'asc';
        updateStats();
        updateCharts();
        renderTable();
        showToast(`${filteredData.length}개의 결과가 필터링되었습니다.`, 'success');
    }

    function resetFilters() {
        dom.filterGrid.querySelectorAll('.filter-input').forEach(el => el.value = '');
        dom.filterGrid.querySelectorAll('.filter-select').forEach(el => el.value = '');
        dom.filterGrid.querySelectorAll('.filter-card').forEach(el => el.classList.remove('active'));

        filteredData = [...allData];
        currentPage = 1;
        sortCol = -1;
        sortDir = 'asc';
        updateStats();
        updateCharts();
        renderTable();
        showToast('필터가 초기화되었습니다.', 'success');
    }

    // ================================================================
    //  STATS
    // ================================================================
    function updateStats() {
        const total = filteredData.length;
        const brandIdx = colIndexMap['브랜드키워드'];
        const shoppingIdx = colIndexMap['쇼핑성키워드'];
        const searchVolIdx = colIndexMap['작년검색량'];
        const coupangRatioIdx = colIndexMap['쿠팡해외배송비율'];
        const coupangReviewIdx = colIndexMap['쿠팡해외배송총리뷰수'];

        // Brand keyword count
        let brandO = 0;
        if (brandIdx !== undefined) {
            brandO = filteredData.filter(r => String(r[brandIdx]).trim() === 'O').length;
        }

        // Shopping keyword count
        let shoppingO = 0;
        if (shoppingIdx !== undefined) {
            shoppingO = filteredData.filter(r => String(r[shoppingIdx]).trim() === 'O').length;
        }

        // Avg search volume
        let avgSearch = 0;
        if (searchVolIdx !== undefined) {
            const nums = filteredData.map(r => parseNumber(r[searchVolIdx])).filter(n => !isNaN(n));
            avgSearch = nums.length > 0 ? nums.reduce((a, b) => a + b, 0) / nums.length : 0;
        }

        // Avg coupang overseas ratio
        let avgCoupangRatio = 0;
        if (coupangRatioIdx !== undefined) {
            const nums = filteredData.map(r => parseNumber(r[coupangRatioIdx])).filter(n => !isNaN(n));
            avgCoupangRatio = nums.length > 0 ? nums.reduce((a, b) => a + b, 0) / nums.length : 0;
        }

        // Total coupang overseas reviews
        let totalReviews = 0;
        if (coupangReviewIdx !== undefined) {
            filteredData.forEach(r => {
                const v = parseNumber(r[coupangReviewIdx]);
                if (!isNaN(v)) totalReviews += v;
            });
        }

        dom.statsOverview.innerHTML = `
            <div class="stat-card">
                <div class="stat-label">필터된 키워드</div>
                <div class="stat-value">${formatNumber(total)}</div>
                <div class="stat-sub">전체 ${formatNumber(allData.length)}개 중</div>
            </div>
            <div class="stat-card">
                <div class="stat-label">브랜드 키워드</div>
                <div class="stat-value">${formatNumber(brandO)}</div>
                <div class="stat-sub">전체의 ${total > 0 ? ((brandO / total) * 100).toFixed(1) : 0}%</div>
            </div>
            <div class="stat-card">
                <div class="stat-label">쇼핑성 키워드</div>
                <div class="stat-value">${formatNumber(shoppingO)}</div>
                <div class="stat-sub">전체의 ${total > 0 ? ((shoppingO / total) * 100).toFixed(1) : 0}%</div>
            </div>
            <div class="stat-card">
                <div class="stat-label">평균 작년 검색량</div>
                <div class="stat-value">${formatNumber(Math.round(avgSearch))}</div>
                <div class="stat-sub">키워드당 평균</div>
            </div>
            <div class="stat-card">
                <div class="stat-label">평균 해외배송비율</div>
                <div class="stat-value">${(avgCoupangRatio * 100).toFixed(1)}%</div>
                <div class="stat-sub">총 리뷰 ${formatNumber(totalReviews)}개</div>
            </div>
        `;
    }

    // ================================================================
    //  CHARTS
    // ================================================================
    function updateCharts() {
        updateBrandChart();
        updateShoppingChart();
        updateSeasonChart();
        updateSearchVolumeChart();
    }

    function getChartColors() {
        return {
            indigo: 'rgba(99, 102, 241, 0.8)',
            cyan: 'rgba(6, 182, 212, 0.8)',
            green: 'rgba(16, 185, 129, 0.8)',
            amber: 'rgba(245, 158, 11, 0.8)',
            rose: 'rgba(244, 63, 94, 0.8)',
            purple: 'rgba(168, 85, 247, 0.8)',
            indigoBg: 'rgba(99, 102, 241, 0.15)',
            cyanBg: 'rgba(6, 182, 212, 0.15)',
        };
    }

    const chartDefaultOptions = {
        responsive: true,
        maintainAspectRatio: true,
        plugins: {
            legend: {
                labels: {
                    color: '#8892b0',
                    font: { family: 'Inter', size: 12 },
                    padding: 16,
                }
            },
            tooltip: {
                backgroundColor: '#1a1f35',
                titleColor: '#f0f2f8',
                bodyColor: '#8892b0',
                borderColor: 'rgba(99, 102, 241, 0.2)',
                borderWidth: 1,
                padding: 12,
                cornerRadius: 8,
                titleFont: { family: 'Inter', weight: '600' },
                bodyFont: { family: 'Inter' },
            }
        },
        scales: {
            x: {
                ticks: { color: '#5a6380', font: { family: 'Inter', size: 11 } },
                grid: { color: 'rgba(99, 102, 241, 0.06)' },
            },
            y: {
                ticks: { color: '#5a6380', font: { family: 'Inter', size: 11 } },
                grid: { color: 'rgba(99, 102, 241, 0.06)' },
            }
        }
    };

    function updateBrandChart() {
        const ctx = document.getElementById('brandChart');
        if (charts.brand) charts.brand.destroy();

        const idx = colIndexMap['브랜드키워드'];
        if (idx === undefined) return;

        const counts = {};
        filteredData.forEach(r => {
            const v = String(r[idx] || '').trim() || '(빈값)';
            counts[v] = (counts[v] || 0) + 1;
        });

        const c = getChartColors();
        charts.brand = new Chart(ctx, {
            type: 'doughnut',
            data: {
                labels: Object.keys(counts),
                datasets: [{
                    data: Object.values(counts),
                    backgroundColor: [c.indigo, c.rose, c.cyan, c.amber, c.purple, c.green],
                    borderColor: '#1a1f35',
                    borderWidth: 3,
                    hoverBorderWidth: 0,
                }]
            },
            options: {
                responsive: true,
                maintainAspectRatio: true,
                cutout: '65%',
                plugins: {
                    legend: chartDefaultOptions.plugins.legend,
                    tooltip: chartDefaultOptions.plugins.tooltip,
                }
            }
        });
    }

    function updateShoppingChart() {
        const ctx = document.getElementById('shoppingChart');
        if (charts.shopping) charts.shopping.destroy();

        const idx = colIndexMap['쇼핑성키워드'];
        if (idx === undefined) return;

        const counts = {};
        filteredData.forEach(r => {
            const v = String(r[idx] || '').trim() || '(빈값)';
            counts[v] = (counts[v] || 0) + 1;
        });

        const c = getChartColors();
        charts.shopping = new Chart(ctx, {
            type: 'doughnut',
            data: {
                labels: Object.keys(counts),
                datasets: [{
                    data: Object.values(counts),
                    backgroundColor: [c.cyan, c.amber, c.indigo, c.rose, c.purple, c.green],
                    borderColor: '#1a1f35',
                    borderWidth: 3,
                    hoverBorderWidth: 0,
                }]
            },
            options: {
                responsive: true,
                maintainAspectRatio: true,
                cutout: '65%',
                plugins: {
                    legend: chartDefaultOptions.plugins.legend,
                    tooltip: chartDefaultOptions.plugins.tooltip,
                }
            }
        });
    }

    function updateSeasonChart() {
        const ctx = document.getElementById('seasonChart');
        if (charts.season) charts.season.destroy();

        const idx = colIndexMap['계절성'];
        if (idx === undefined) return;

        const counts = {};
        filteredData.forEach(r => {
            const v = String(r[idx] || '').trim() || '(빈값)';
            counts[v] = (counts[v] || 0) + 1;
        });

        const c = getChartColors();
        charts.season = new Chart(ctx, {
            type: 'doughnut',
            data: {
                labels: Object.keys(counts),
                datasets: [{
                    data: Object.values(counts),
                    backgroundColor: [c.green, c.amber, c.indigo, c.rose, c.purple, c.cyan],
                    borderColor: '#1a1f35',
                    borderWidth: 3,
                    hoverBorderWidth: 0,
                }]
            },
            options: {
                responsive: true,
                maintainAspectRatio: true,
                cutout: '65%',
                plugins: {
                    legend: chartDefaultOptions.plugins.legend,
                    tooltip: chartDefaultOptions.plugins.tooltip,
                }
            }
        });
    }

    function updateSearchVolumeChart() {
        const ctx = document.getElementById('searchVolumeChart');
        if (charts.searchVolume) charts.searchVolume.destroy();

        const idx = colIndexMap['작년검색량'];
        if (idx === undefined) return;

        // Create histogram buckets
        const values = filteredData.map(r => parseNumber(r[idx])).filter(n => !isNaN(n));
        if (values.length === 0) return;

        const max = Math.max(...values);
        const bucketCount = 8;
        const bucketSize = Math.ceil(max / bucketCount);
        const buckets = [];
        const labels = [];

        for (let i = 0; i < bucketCount; i++) {
            buckets.push(0);
            const from = i * bucketSize;
            const to = (i + 1) * bucketSize;
            labels.push(`${formatCompact(from)}~${formatCompact(to)}`);
        }

        values.forEach(v => {
            let bi = Math.floor(v / bucketSize);
            if (bi >= bucketCount) bi = bucketCount - 1;
            buckets[bi]++;
        });

        const c = getChartColors();
        charts.searchVolume = new Chart(ctx, {
            type: 'bar',
            data: {
                labels: labels,
                datasets: [{
                    label: '키워드 수',
                    data: buckets,
                    backgroundColor: c.indigo,
                    borderColor: 'rgba(99, 102, 241, 1)',
                    borderWidth: 1,
                    borderRadius: 6,
                    barPercentage: 0.7,
                }]
            },
            options: {
                ...chartDefaultOptions,
                plugins: {
                    ...chartDefaultOptions.plugins,
                    legend: { display: false },
                }
            }
        });
    }

    // ================================================================
    //  TABLE RENDERING
    // ================================================================
    function renderTable() {
        // Head
        dom.tableHead.innerHTML = '';
        const tr = document.createElement('tr');
        headers.forEach((h, idx) => {
            const th = document.createElement('th');
            th.textContent = h;
            th.addEventListener('click', () => handleSort(idx));
            if (sortCol === idx) {
                th.classList.add(sortDir === 'asc' ? 'sort-asc' : 'sort-desc');
            }
            tr.appendChild(th);
        });
        dom.tableHead.appendChild(tr);

        // Sort data
        let displayData = [...filteredData];
        if (sortCol >= 0) {
            displayData.sort((a, b) => {
                let va = a[sortCol];
                let vb = b[sortCol];
                const na = parseNumber(va);
                const nb = parseNumber(vb);

                if (!isNaN(na) && !isNaN(nb)) {
                    return sortDir === 'asc' ? na - nb : nb - na;
                }

                va = String(va || '');
                vb = String(vb || '');
                return sortDir === 'asc' ? va.localeCompare(vb, 'ko') : vb.localeCompare(va, 'ko');
            });
        }

        // Pagination
        const totalPages = Math.max(1, Math.ceil(displayData.length / PAGE_SIZE));
        if (currentPage > totalPages) currentPage = totalPages;
        const start = (currentPage - 1) * PAGE_SIZE;
        const pageData = displayData.slice(start, start + PAGE_SIZE);

        // Body
        dom.tableBody.innerHTML = '';
        pageData.forEach(row => {
            const tr = document.createElement('tr');
            headers.forEach((h, idx) => {
                const td = document.createElement('td');
                const val = row[idx];

                // Apply style based on column type
                if (h.includes('키워드') && !h.includes('브랜드') && !h.includes('쇼핑성') && !h.includes('신규')) {
                    td.className = 'cell-keyword';
                    td.textContent = val || '';
                } else if (h.includes('브랜드') || h.includes('쇼핑성') || h.includes('신규')) {
                    const sv = String(val || '').trim();
                    td.className = sv === 'O' ? 'cell-brand-o' : 'cell-brand-x';
                    td.textContent = sv;
                } else if (typeof val === 'number') {
                    td.className = 'cell-number';
                    if (h.includes('비율') || h.includes('상승률')) {
                        td.className = 'cell-percent';
                        td.textContent = formatPercent(val);
                    } else {
                        td.textContent = formatNumber(val);
                    }
                } else {
                    td.textContent = val || '';
                }
                tr.appendChild(td);
            });
            dom.tableBody.appendChild(tr);
        });

        // Filtered count
        dom.filteredCount.textContent = `${formatNumber(filteredData.length)} / ${formatNumber(allData.length)}개`;

        // Pagination
        renderPagination(totalPages);
    }

    function handleSort(colIdx) {
        if (sortCol === colIdx) {
            sortDir = sortDir === 'asc' ? 'desc' : 'asc';
        } else {
            sortCol = colIdx;
            sortDir = 'asc';
        }
        renderTable();
    }

    function renderPagination(totalPages) {
        dom.pagination.innerHTML = '';
        if (totalPages <= 1) return;

        const addBtn = (text, page, disabled = false, active = false) => {
            const btn = document.createElement('button');
            btn.className = 'page-btn' + (active ? ' active' : '');
            btn.textContent = text;
            btn.disabled = disabled;
            if (!disabled && !active) {
                btn.addEventListener('click', () => {
                    currentPage = page;
                    renderTable();
                    document.getElementById('tableWrapper').scrollTop = 0;
                });
            }
            dom.pagination.appendChild(btn);
        };

        const addEllipsis = () => {
            const span = document.createElement('span');
            span.className = 'page-ellipsis';
            span.textContent = '···';
            dom.pagination.appendChild(span);
        };

        addBtn('‹', currentPage - 1, currentPage === 1);

        const range = 2;
        let startPage = Math.max(1, currentPage - range);
        let endPage = Math.min(totalPages, currentPage + range);

        if (startPage > 1) {
            addBtn('1', 1);
            if (startPage > 2) addEllipsis();
        }

        for (let i = startPage; i <= endPage; i++) {
            addBtn(String(i), i, false, i === currentPage);
        }

        if (endPage < totalPages) {
            if (endPage < totalPages - 1) addEllipsis();
            addBtn(String(totalPages), totalPages);
        }

        addBtn('›', currentPage + 1, currentPage === totalPages);
    }

    // ================================================================
    //  EXPORT
    // ================================================================
    function exportFiltered() {
        if (filteredData.length === 0) {
            showToast('내보낼 데이터가 없습니다.', 'error');
            return;
        }

        const exportData = [rawHeaders, ...filteredData];
        const ws = XLSX.utils.aoa_to_sheet(exportData);
        const wb = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(wb, ws, '필터링 결과');
        XLSX.writeFile(wb, `Discovery_분석결과_${getTimestamp()}.xlsx`);
        showToast('엑셀 파일이 다운로드되었습니다.', 'success');
    }

    // ================================================================
    //  RESET
    // ================================================================
    function resetApp() {
        allData = [];
        filteredData = [];
        headers = [];
        rawHeaders = [];
        colIndexMap = {};
        currentPage = 1;
        sortCol = -1;
        sortDir = 'asc';

        // Destroy charts
        Object.values(charts).forEach(c => c && c.destroy());
        charts = {};

        dom.analysisSection.classList.add('hidden');
        dom.uploadSection.classList.remove('hidden');
        dom.fileInput.value = '';

        const dot = dom.dataStatus.querySelector('.status-dot');
        const txt = dom.dataStatus.querySelector('.status-text');
        dot.classList.remove('active');
        txt.textContent = '데이터 없음';
    }

    // ================================================================
    //  UTILITIES
    // ================================================================
    function parseNumber(val) {
        if (typeof val === 'number') return val;
        if (!val) return NaN;
        let s = String(val).replace(/,/g, '').replace(/\s/g, '').trim();
        if (s === '' || s === '없음' || s === '-' || s === 'N/A') return NaN;

        let isPercent = false;
        if (s.endsWith('%')) {
            isPercent = true;
            s = s.slice(0, -1);
        }

        let n = Number(s);
        if (isPercent && !isNaN(n)) {
            n = n / 100;
        }
        return n;
    }

    function formatNumber(n) {
        if (typeof n !== 'number' || isNaN(n)) return '-';
        return n.toLocaleString('ko-KR');
    }

    function formatPercent(n) {
        if (typeof n !== 'number' || isNaN(n)) return '-';
        return (n * 100).toFixed(1) + '%';
    }

    function formatCompact(n) {
        if (n >= 1000000) return (n / 1000000).toFixed(1) + 'M';
        if (n >= 1000) return (n / 1000).toFixed(0) + 'K';
        return String(n);
    }

    function getTimestamp() {
        const d = new Date();
        return `${d.getFullYear()}${pad(d.getMonth() + 1)}${pad(d.getDate())}${pad(d.getHours())}${pad(d.getMinutes())}`;
    }

    function pad(n) {
        return String(n).padStart(2, '0');
    }

    function showToast(message, type = '') {
        dom.toastMessage.textContent = message;
        dom.toast.className = 'toast ' + type;
        setTimeout(() => dom.toast.classList.add('show'), 10);
        setTimeout(() => {
            dom.toast.classList.remove('show');
        }, 3000);
    }

    function showLoading() {
        const overlay = document.createElement('div');
        overlay.className = 'loading-overlay';
        overlay.id = 'loadingOverlay';
        overlay.innerHTML = '<div class="loading-spinner"></div>';
        document.body.appendChild(overlay);
    }

    function hideLoading() {
        const overlay = document.getElementById('loadingOverlay');
        if (overlay) overlay.remove();
    }

    // ================================================================
    //  BOOTSTRAP
    // ================================================================
    document.addEventListener('DOMContentLoaded', init);
})();
