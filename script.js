/**
 * Datalytics - Core Logic
 */

document.addEventListener('DOMContentLoaded', () => {
    // Initialize Lucide Icons
    lucide.createIcons();

    // App State
    const State = {
        rawDataTable: [],
        filteredData: [],
        columns: [], // { name, type, uniqueValues, min, max }
        dashboard: {
            name: "Untitled Dashboard",
            widgets: []
        },
        grid: null,
        charts: new Map(), // widgetId -> Chart instance
        activeFilters: new Map() // columnName -> { type, values }
    };

    // UI Elements
    const elements = {
        fileInput: document.getElementById('file-input'),
        btnUpload: document.getElementById('btn-upload'),
        btnPreview: document.getElementById('btn-preview'),
        btnAddChart: document.getElementById('btn-add-chart'),
        btnInsights: document.getElementById('btn-insights'),
        btnSave: document.getElementById('btn-save'),
        btnExport: document.getElementById('btn-export'),
        themeToggle: document.getElementById('theme-toggle'),
        dashboardGrid: document.getElementById('dashboard-grid'),
        emptyState: document.getElementById('empty-dashboard-state'),
        modalContainer: document.getElementById('modal-container'),
        chartWizard: document.getElementById('chart-wizard'),
        dataPreviewModal: document.getElementById('data-preview-modal'),
        insightsModal: document.getElementById('insights-modal'),
        previewTable: document.getElementById('preview-table'),
        insightsContent: document.getElementById('insights-content'),
        filtersContainer: document.getElementById('filters-container'),
        currentDatasetName: document.getElementById('current-dataset-name'),
        btnCreateChart: document.getElementById('btn-create-chart'),
        selectX: document.getElementById('select-x-axis'),
        selectY: document.getElementById('select-y-axis'),
        selectAgg: document.getElementById('select-aggregation')
    };

    // --- Initialization ---
    function init() {
        initGrid();
        setupEventListeners();
        loadFromLocalStorage();
    }

    function initGrid() {
        State.grid = GridStack.init({
            float: true,
            cellHeight: 'auto',
            margin: 10,
            column: 12
        }, elements.dashboardGrid);

        State.grid.on('change', () => {
            saveDashboardToState();
        });
    }

    // --- Data Handling ---
    async function handleFileUpload(file) {
        if (!file) return;

        const extension = file.name.split('.').pop().toLowerCase();
        State.dashboard.name = file.name.replace(/\.[^/.]+$/, "");
        elements.currentDatasetName.textContent = State.dashboard.name;

        if (extension === 'csv') {
            Papa.parse(file, {
                header: true,
                dynamicTyping: true,
                skipEmptyLines: true,
                complete: (results) => processParsedData(results.data)
            });
        } else if (extension === 'xlsx' || extension === 'xls') {
            const reader = new FileReader();
            reader.onload = (e) => {
                const data = new Uint8Array(e.target.result);
                const workbook = XLSX.read(data, { type: 'array' });
                const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
                const jsonData = XLSX.utils.sheet_to_json(firstSheet);
                processParsedData(jsonData);
            };
            reader.readAsArrayBuffer(file);
        } else if (extension === 'json') {
            const reader = new FileReader();
            reader.onload = (e) => {
                try {
                    const jsonData = JSON.parse(e.target.result);
                    processParsedData(Array.isArray(jsonData) ? jsonData : [jsonData]);
                } catch (err) {
                    alert("Invalid JSON format");
                }
            };
            reader.readAsText(file);
        }
    }

    function processParsedData(data) {
        if (!data || data.length === 0) return;

        State.rawDataTable = data;
        State.filteredData = [...data];
        analyzeColumns(data);
        updateUIOnDataLoad();
        generateFilters();
        
        // Hide empty state
        elements.emptyState.classList.add('hidden');
        
        // Auto-show preview
        showModal(elements.dataPreviewModal);
        renderPreviewTable();
    }

    function analyzeColumns(data) {
        const firstRow = data[0];
        const columns = Object.keys(firstRow);
        
        State.columns = columns.map(col => {
            const values = data.map(row => row[col]).filter(v => v !== null && v !== undefined);
            const isNumeric = values.every(v => !isNaN(Number(v)) && typeof v !== 'boolean');
            const isDate = values.some(v => !isNaN(Date.parse(v)) && typeof v === 'string' && v.length > 5);

            let type = 'categorical';
            if (isNumeric) type = 'numeric';
            else if (isDate) type = 'date';

            return {
                name: col,
                type: type,
                min: isNumeric ? Math.min(...values.map(v => Number(v))) : null,
                max: isNumeric ? Math.max(...values.map(v => Number(v))) : null,
                uniqueValues: [...new Set(values)].sort()
            };
        });

        // Update Wizard Selects
        elements.selectX.innerHTML = State.columns.map(c => `<option value="${c.name}">${c.name}</option>`).join('');
        elements.selectY.innerHTML = State.columns.filter(c => c.type === 'numeric').map(c => `<option value="${c.name}">${c.name}</option>`).join('');
    }

    // --- Dashboard & Charting ---
    function createWidget(config) {
        const id = config.id || 'widget-' + Date.now();
        const widgetHtml = `
            <div class="grid-stack-item" gs-id="${id}" gs-x="${config.x || 0}" gs-y="${config.y || 0}" gs-w="${config.w || 4}" gs-h="${config.h || 4}">
                <div class="grid-stack-item-content">
                    <div class="chart-header">
                        <span class="chart-title">${config.title || 'New Chart'}</span>
                        <div class="chart-actions">
                            <button class="icon-btn-sm btn-export-chart" title="Export PNG"><i data-lucide="download"></i></button>
                            <button class="icon-btn-sm btn-remove-chart" title="Remove"><i data-lucide="trash-2"></i></button>
                        </div>
                    </div>
                    <div class="chart-container">
                        <canvas id="canvas-${id}"></canvas>
                    </div>
                </div>
            </div>
        `;

        const node = State.grid.addWidget(widgetHtml);
        lucide.createIcons();

        // Initialize Chart
        renderChart(id, config);

        // Bind Actions
        node.querySelector('.btn-remove-chart').onclick = () => {
            State.grid.removeWidget(node);
            State.charts.delete(id);
            saveDashboardToState();
        };

        node.querySelector('.btn-export-chart').onclick = () => {
            const canvas = document.getElementById(`canvas-${id}`);
            const link = document.createElement('a');
            link.download = `${config.title || 'chart'}.png`;
            link.href = canvas.toDataURL('image/png');
            link.click();
        };

        if (!config.id) saveDashboardToState();
    }

    function renderChart(id, config) {
        const ctx = document.getElementById(`canvas-${id}`).getContext('2d');
        
        // Process data for Chart.js
        const aggregated = aggregateData(State.filteredData, config.xAxis, config.yAxis, config.aggType);
        
        // Destroy existing chart if it exists
        if (State.charts.has(id)) {
            State.charts.get(id).destroy();
        }

        const isDark = document.body.classList.contains('dark-theme');
        const textColor = isDark ? '#94a3b8' : '#64748b';
        const borderColor = isDark ? 'rgba(255,255,255,0.1)' : 'rgba(0,0,0,0.1)';

        const newChart = new Chart(ctx, {
            type: config.type,
            data: {
                labels: aggregated.labels,
                datasets: [{
                    label: `${config.aggType} of ${config.yAxis}`,
                    data: aggregated.values,
                    backgroundColor: [
                        '#3b82f6', '#8b5cf6', '#ec4899', '#f59e0b', '#10b981', '#06b6d4'
                    ],
                    borderWidth: 0,
                    borderRadius: 4
                }]
            },
            options: {
                responsive: true,
                maintainAspectRatio: false,
                plugins: {
                    legend: {
                        display: config.type === 'pie' || config.type === 'doughnut',
                        labels: { color: textColor }
                    }
                },
                scales: config.type !== 'pie' && config.type !== 'doughnut' ? {
                    y: {
                        beginAtZero: true,
                        grid: { color: borderColor },
                        ticks: { color: textColor }
                    },
                    x: {
                        grid: { display: false },
                        ticks: { color: textColor }
                    }
                } : {},
                onClick: (e, activeEls) => {
                    if (activeEls.length > 0) {
                        const index = activeEls[0].index;
                        const label = aggregated.labels[index];
                        applyCrossFilter(config.xAxis, label);
                    }
                }
            }
        });

        State.charts.set(id, newChart);
    }

    function aggregateData(data, xCol, yCol, agg) {
        const groups = {};
        data.forEach(row => {
            const key = row[xCol];
            if (!groups[key]) groups[key] = [];
            groups[key].push(Number(row[yCol]));
        });

        const labels = Object.keys(groups);
        const values = labels.map(key => {
            const vals = groups[key];
            if (agg === 'sum') return vals.reduce((a, b) => a + b, 0);
            if (agg === 'avg') return vals.reduce((a, b) => a + b, 0) / vals.length;
            if (agg === 'count') return vals.length;
            if (agg === 'max') return Math.max(...vals);
            if (agg === 'min') return Math.min(...vals);
            return 0;
        });

        return { labels, values };
    }

    // --- Filtering ---
    function generateFilters() {
        elements.filtersContainer.innerHTML = '';
        
        // Show first 5 important columns as filters
        State.columns.slice(0, 6).forEach(col => {
            const card = document.createElement('div');
            card.className = 'filter-card';
            
            let filterHtml = `
                <div class="filter-header">
                    <span>${col.name}</span>
                    <span class="filter-reset" data-col="${col.name}">Reset</span>
                </div>
            `;

            if (col.type === 'numeric') {
                filterHtml += `
                    <input type="range" class="filter-input" data-col="${col.name}" 
                        min="${col.min}" max="${col.max}" value="${col.max}" step="any">
                    <div class="range-values">
                        <span>${col.min}</span>
                        <span class="current-val">${col.max}</span>
                    </div>
                `;
            } else {
                const uniqueToShow = col.uniqueValues.slice(0, 5);
                filterHtml += `<div class="categorical-filter">`;
                uniqueToShow.forEach(val => {
                    filterHtml += `
                        <label class="filter-item">
                            <input type="checkbox" class="filter-input-check" data-col="${col.name}" data-val="${val}" checked>
                            <span>${val}</span>
                        </label>
                    `;
                });
                if (col.uniqueValues.length > 5) {
                    filterHtml += `<span class="more-items">+ ${col.uniqueValues.length - 5} more</span>`;
                }
                filterHtml += `</div>`;
            }

            card.innerHTML = filterHtml;
            elements.filtersContainer.appendChild(card);
        });

        // Add Listeners
        document.querySelectorAll('.filter-input').forEach(input => {
            input.oninput = (e) => {
                const col = e.target.dataset.col;
                const val = e.target.value;
                e.target.nextElementSibling.querySelector('.current-val').textContent = val;
                applyFilters();
            };
        });

        document.querySelectorAll('.filter-input-check').forEach(input => {
            input.onchange = () => applyFilters();
        });

        document.querySelectorAll('.filter-reset').forEach(btn => {
            btn.onclick = (e) => resetFilter(e.target.dataset.col);
        });
    }

    function applyFilters() {
        let filtered = [...State.rawDataTable];

        // Get all active filters
        const numericFilters = document.querySelectorAll('.filter-input');
        numericFilters.forEach(input => {
            const col = input.dataset.col;
            const maxVal = parseFloat(input.value);
            filtered = filtered.filter(row => row[col] <= maxVal);
        });

        const checkFilters = {};
        document.querySelectorAll('.filter-input-check').forEach(input => {
            const col = input.dataset.col;
            if (!checkFilters[col]) checkFilters[col] = [];
            if (input.checked) checkFilters[col].push(input.dataset.val);
        });

        Object.keys(checkFilters).forEach(col => {
            const allowed = checkFilters[col];
            filtered = filtered.filter(row => allowed.includes(String(row[col])));
        });

        State.filteredData = filtered;
        refreshAllCharts();
    }

    function applyCrossFilter(col, value) {
        // Find checkboxes for this column and uncheck all except 'value'
        const checks = document.querySelectorAll(`.filter-input-check[data-col="${col}"]`);
        if (checks.length > 0) {
            checks.forEach(c => {
                c.checked = (c.dataset.val === String(value));
            });
            applyFilters();
        }
    }

    function resetFilter(colName) {
        const input = document.querySelector(`.filter-input[data-col="${colName}"]`);
        if (input) {
            const colData = State.columns.find(c => c.name === colName);
            input.value = colData.max;
            input.nextElementSibling.querySelector('.current-val').textContent = colData.max;
        }
        const checks = document.querySelectorAll(`.filter-input-check[data-col="${colName}"]`);
        checks.forEach(c => c.checked = true);
        applyFilters();
    }

    function refreshAllCharts() {
        State.dashboard.widgets.forEach(w => {
            renderChart(w.id, w);
        });
    }

    // --- Smart Insights ---
    function generateInsights() {
        const insights = [];
        State.columns.filter(c => c.type === 'numeric').forEach(col => {
            const vals = State.filteredData.map(r => Number(r[col.name])).filter(v => !isNaN(v));
            if (vals.length === 0) return;

            const sum = vals.reduce((a, b) => a + b, 0);
            const avg = sum / vals.length;
            const max = Math.max(...vals);
            const min = Math.min(...vals);

            insights.push({
                title: `Analysis of ${col.name}`,
                text: `The average ${col.name} is ${avg.toFixed(2)}. The highest recorded value is ${max} and the lowest is ${min}. Total volume across ${vals.length} records is ${sum.toLocaleString()}.`
            });
        });

        elements.insightsContent.innerHTML = insights.map(i => `
            <div class="insight-card">
                <h4>${i.title}</h4>
                <p>${i.text}</p>
            </div>
        `).join('');
        
        if (insights.length === 0) {
            elements.insightsContent.innerHTML = '<p class="empty-msg">No numeric data available for insights.</p>';
        }
    }

    // --- Persistence ---
    function saveDashboardToState() {
        const widgets = [];
        const gridItems = State.grid.getGridItems();
        gridItems.forEach(item => {
            const id = item.getAttribute('gs-id');
            const widgetState = State.dashboard.widgets.find(w => w.id === id);
            if (widgetState) {
                widgets.push({
                    ...widgetState,
                    x: parseInt(item.getAttribute('gs-x')),
                    y: parseInt(item.getAttribute('gs-y')),
                    w: parseInt(item.getAttribute('gs-w')),
                    h: parseInt(item.getAttribute('gs-h'))
                });
            }
        });
        State.dashboard.widgets = widgets;
    }

    function saveToLocalStorage() {
        const data = {
            dashboard: State.dashboard,
            rawDataTable: State.rawDataTable.slice(0, 100) // Only save sample due to storage limits
        };
        localStorage.setItem('datalytics_save', JSON.stringify(data));
        alert("Dashboard saved successfully!");
    }

    function loadFromLocalStorage() {
        const saved = localStorage.getItem('datalytics_save');
        if (saved) {
            const data = JSON.parse(saved);
            State.dashboard = data.dashboard;
            if (data.rawDataTable && data.rawDataTable.length > 0) {
                State.rawDataTable = data.rawDataTable;
                State.filteredData = [...data.rawDataTable];
                analyzeColumns(State.rawDataTable);
                updateUIOnDataLoad();
                generateFilters();
                elements.emptyState.classList.add('hidden');
                
                // Recreate widgets
                State.grid.removeAll();
                State.dashboard.widgets.forEach(w => createWidget(w));
            }
        }
    }

    // --- UI Events ---
    function setupEventListeners() {
        elements.btnUpload.onclick = () => elements.fileInput.click();
        elements.fileInput.onchange = (e) => handleFileUpload(e.target.files[0]);

        elements.btnPreview.onclick = () => {
            renderPreviewTable();
            showModal(elements.dataPreviewModal);
        };

        elements.btnAddChart.onclick = () => showModal(elements.chartWizard);
        elements.btnInsights.onclick = () => {
            generateInsights();
            showModal(elements.insightsModal);
        };

        elements.btnSave.onclick = saveToLocalStorage;

        elements.btnExport.onclick = async () => {
            const { jsPDF } = window.jspdf;
            const doc = new jsPDF('l', 'mm', 'a4');
            const dashboard = document.querySelector('.grid-stack');
            
            const canvas = await html2canvas(dashboard, {
                backgroundColor: getComputedStyle(document.body).backgroundColor,
                scale: 2
            });
            
            const imgData = canvas.toDataURL('image/png');
            const imgProps = doc.getImageProperties(imgData);
            const pdfWidth = doc.internal.pageSize.getWidth();
            const pdfHeight = (imgProps.height * pdfWidth) / imgProps.width;
            
            doc.addImage(imgData, 'PNG', 0, 0, pdfWidth, pdfHeight);
            doc.save(`${State.dashboard.name}.pdf`);
        };

        elements.themeToggle.onclick = () => {
            document.body.classList.toggle('dark-theme');
            document.body.classList.toggle('light-theme');
            refreshAllCharts();
        };

        // Modal Close
        document.querySelectorAll('.close-modal').forEach(btn => {
            btn.onclick = () => hideModal();
        });

        elements.modalContainer.onclick = (e) => {
            if (e.target === elements.modalContainer) hideModal();
        };

        // Chart Wizard - Type Selection
        document.querySelectorAll('.chart-type-option').forEach(opt => {
            opt.onclick = () => {
                document.querySelectorAll('.chart-type-option').forEach(o => o.classList.remove('active'));
                opt.classList.add('active');
            };
        });

        // Create Chart from Wizard
        elements.btnCreateChart.onclick = () => {
            const type = document.querySelector('.chart-type-option.active').dataset.type;
            const xAxis = elements.selectX.value;
            const yAxis = elements.selectY.value;
            const aggType = elements.selectAgg.value;

            const config = {
                id: 'widget-' + Date.now(),
                title: `${aggType.toUpperCase()} of ${yAxis} by ${xAxis}`,
                type,
                xAxis,
                yAxis,
                aggType,
                w: type === 'pie' || type === 'doughnut' ? 3 : 6,
                h: 4
            };

            State.dashboard.widgets.push(config);
            createWidget(config);
            hideModal();
        };
    }

    function showModal(modal) {
        elements.modalContainer.classList.remove('hidden');
        document.querySelectorAll('.modal-content').forEach(m => m.classList.add('hidden'));
        modal.classList.remove('hidden');
    }

    function hideModal() {
        elements.modalContainer.classList.add('hidden');
    }

    function updateUIOnDataLoad() {
        elements.btnPreview.disabled = false;
        elements.btnAddChart.disabled = false;
        elements.btnInsights.disabled = false;
        elements.currentDatasetName.textContent = State.dashboard.name;
    }

    function renderPreviewTable() {
        const data = State.rawDataTable.slice(0, 50); // Show first 50 rows
        if (data.length === 0) return;

        const cols = Object.keys(data[0]);
        let html = `<thead><tr>${cols.map(c => `<th>${c}</th>`).join('')}</tr></thead>`;
        html += `<tbody>${data.map(row => `<tr>${cols.map(c => `<td>${row[c]}</td>`).join('')}</tr>`).join('')}</tbody>`;
        elements.previewTable.innerHTML = html;
    }

    // Run Init
    init();
});
