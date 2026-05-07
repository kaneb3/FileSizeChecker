document.addEventListener('DOMContentLoaded', () => {
    const dropZone = document.getElementById('drop-zone');
    const fileInput = document.getElementById('file-input');
    const loading = document.getElementById('loading');
    const results = document.getElementById('results');
    const resetBtn = document.getElementById('reset-btn');

    dropZone.addEventListener('click', () => fileInput.click());

    dropZone.addEventListener('dragover', (e) => {
        e.preventDefault();
        dropZone.classList.add('drag-over');
    });

    dropZone.addEventListener('dragleave', () => {
        dropZone.classList.remove('drag-over');
    });

    dropZone.addEventListener('drop', (e) => {
        e.preventDefault();
        dropZone.classList.remove('drag-over');
        const file = e.dataTransfer.files[0];
        if (file) handleFile(file);
    });

    fileInput.addEventListener('change', (e) => {
        const file = e.target.files[0];
        if (file) handleFile(file);
    });

    resetBtn.addEventListener('click', () => {
        results.classList.add('hidden');
        dropZone.classList.remove('hidden');
        fileInput.value = '';
    });

    async function handleFile(file) {
        const validExts = ['.xlsx', '.xlsm', '.xlsb'];
        const ext = file.name.substring(file.name.lastIndexOf('.')).toLowerCase();

        if (!validExts.includes(ext)) {
            alert('Please select an Excel file (.xlsx, .xlsm, or .xlsb)');
            return;
        }

        dropZone.classList.add('hidden');
        loading.classList.remove('hidden');

        try {
            const analysisResult = await ExcelAnalyzer.analyze(file);
            renderResults(analysisResult);
        } catch (err) {
            console.error('Analysis failed:', err);
            alert('Failed to analyze file. It may be corrupted or password-protected.\n\nError: ' + err.message);
            dropZone.classList.remove('hidden');
        } finally {
            loading.classList.add('hidden');
        }
    }

    function renderResults(data) {
        results.classList.remove('hidden');

        document.getElementById('file-name').textContent = data.fileName;
        document.getElementById('file-size').textContent = ExcelAnalyzer.formatBytes(data.fileSize);
        document.getElementById('file-type').textContent = data.fileType;

        renderComposition(data.composition);
        renderSheets(data.sheets);
        renderIssues(data.issues);
        renderRecommendations(data.recommendations);
    }

    function renderComposition(composition) {
        const container = document.getElementById('composition-chart');
        container.innerHTML = '';

        const entries = Object.entries(composition)
            .filter(([_, v]) => v.size > 0)
            .sort((a, b) => b[1].size - a[1].size);

        const maxSize = entries.length > 0 ? entries[0][1].size : 1;
        const totalSize = entries.reduce((sum, [_, v]) => sum + v.size, 0);

        const colors = [
            '#4f8ff7', '#a78bfa', '#34d399', '#fbbf24',
            '#f87171', '#60a5fa', '#fb923c', '#e879f9',
            '#2dd4bf', '#94a3b8'
        ];

        entries.forEach(([name, data], i) => {
            const pct = ExcelAnalyzer.getPercentage(data.size, totalSize);
            const barWidth = (data.size / maxSize) * 100;

            const row = document.createElement('div');
            row.className = 'bar-row';
            row.innerHTML = `
                <span class="bar-label">${name}</span>
                <div class="bar-track">
                    <div class="bar-fill" style="width: ${barWidth}%; background: ${colors[i % colors.length]}"></div>
                </div>
                <span class="bar-value">${ExcelAnalyzer.formatBytes(data.size)} (${pct}%)</span>
            `;
            container.appendChild(row);
        });
    }

    function renderSheets(sheets) {
        const container = document.getElementById('sheet-breakdown');
        container.innerHTML = '';

        if (sheets.length === 0) {
            container.innerHTML = '<p style="color: var(--text-muted);">No worksheets found</p>';
            return;
        }

        const maxSheetSize = Math.max(...sheets.map(s => s.size));

        sheets.forEach(sheet => {
            const card = document.createElement('div');
            card.className = 'sheet-card';

            const barWidth = maxSheetSize > 0 ? (sheet.size / maxSheetSize) * 100 : 0;

            let statsHtml = `
                <div class="sheet-stat">Size: <strong>${ExcelAnalyzer.formatBytes(sheet.size)}</strong></div>
                <div class="sheet-stat">Cells with data: <strong>${sheet.cellCount.toLocaleString()}</strong></div>
            `;

            if (sheet.dimension) {
                statsHtml += `<div class="sheet-stat">Range: <strong>${sheet.dimension.rows.toLocaleString()} rows × ${sheet.dimension.cols} cols</strong></div>`;
            }

            if (sheet.formulaCount > 0) {
                statsHtml += `<div class="sheet-stat">Formulas: <strong>${sheet.formulaCount.toLocaleString()}</strong></div>`;
            }

            if (sheet.conditionalFormatRules > 0) {
                statsHtml += `<div class="sheet-stat">CF Rules: <strong>${sheet.conditionalFormatRules.toLocaleString()}</strong></div>`;
            }

            if (sheet.mergedCells > 0) {
                statsHtml += `<div class="sheet-stat">Merged regions: <strong>${sheet.mergedCells.toLocaleString()}</strong></div>`;
            }

            if (sheet.hiddenRows > 0) {
                statsHtml += `<div class="sheet-stat">Hidden rows: <strong>${sheet.hiddenRows.toLocaleString()}</strong></div>`;
            }

            if (sheet.dataValidations > 0) {
                statsHtml += `<div class="sheet-stat">Validations: <strong>${sheet.dataValidations.toLocaleString()}</strong></div>`;
            }

            card.innerHTML = `
                <div class="sheet-card-header">
                    <h4>${escapeHtml(sheet.name)}</h4>
                    <span class="sheet-size">${ExcelAnalyzer.formatBytes(sheet.size)}</span>
                </div>
                <div class="sheet-stats">${statsHtml}</div>
                <div class="sheet-bar">
                    <div class="sheet-bar-fill" style="width: ${barWidth}%"></div>
                </div>
            `;

            container.appendChild(card);
        });
    }

    function renderIssues(issues) {
        const container = document.getElementById('issues-list');
        const noIssues = document.getElementById('no-issues');
        container.innerHTML = '';

        if (issues.length === 0) {
            container.classList.add('hidden');
            noIssues.classList.remove('hidden');
            return;
        }

        container.classList.remove('hidden');
        noIssues.classList.add('hidden');

        const icons = {
            high: '&#9888;&#65039;',
            medium: '&#9888;',
            low: '&#8505;&#65039;'
        };

        issues.forEach(issue => {
            const item = document.createElement('div');
            item.className = `issue-item severity-${issue.severity}`;
            item.innerHTML = `
                <span class="issue-icon">${icons[issue.severity]}</span>
                <div class="issue-content">
                    <div class="issue-title">${escapeHtml(issue.title)}</div>
                    <div class="issue-detail">${escapeHtml(issue.detail)}</div>
                    <span class="issue-impact">${escapeHtml(issue.impact)}</span>
                </div>
            `;
            container.appendChild(item);
        });
    }

    function renderRecommendations(recommendations) {
        const container = document.getElementById('recommendations');
        container.innerHTML = '';

        recommendations.forEach((rec, i) => {
            const item = document.createElement('div');
            item.className = 'rec-item';
            item.innerHTML = `
                <span class="rec-number">${i + 1}</span>
                <span>${escapeHtml(rec)}</span>
            `;
            container.appendChild(item);
        });
    }

    function escapeHtml(str) {
        const div = document.createElement('div');
        div.textContent = str;
        return div.innerHTML;
    }
});
