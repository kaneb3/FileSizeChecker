const ExcelAnalyzer = (() => {

    function formatBytes(bytes) {
        if (bytes === 0) return '0 B';
        const k = 1024;
        const sizes = ['B', 'KB', 'MB', 'GB'];
        const i = Math.floor(Math.log(bytes) / Math.log(k));
        return parseFloat((bytes / Math.pow(k, i)).toFixed(2)) + ' ' + sizes[i];
    }

    function getPercentage(part, total) {
        if (total === 0) return 0;
        return Math.round((part / total) * 1000) / 10;
    }

    function colLetterToIndex(col) {
        let index = 0;
        for (let i = 0; i < col.length; i++) {
            index = index * 26 + (col.charCodeAt(i) - 64);
        }
        return index;
    }

    function parseCellRef(ref) {
        const match = ref.match(/^([A-Z]+)(\d+)$/);
        if (!match) return null;
        return { col: colLetterToIndex(match[1]), row: parseInt(match[2]) };
    }

    function parseDimension(dim) {
        if (!dim) return null;
        const parts = dim.split(':');
        if (parts.length !== 2) return null;
        const start = parseCellRef(parts[0]);
        const end = parseCellRef(parts[1]);
        if (!start || !end) return null;
        return {
            startRow: start.row,
            startCol: start.col,
            endRow: end.row,
            endCol: end.col,
            rows: end.row - start.row + 1,
            cols: end.col - start.col + 1
        };
    }

    function parseZipDirectory(buffer) {
        const view = new DataView(buffer);
        const len = buffer.byteLength;

        let eocdOffset = -1;
        for (let i = len - 22; i >= Math.max(0, len - 65557); i--) {
            if (view.getUint32(i, true) === 0x06054b50) {
                eocdOffset = i;
                break;
            }
        }

        if (eocdOffset === -1) return {};

        const cdOffset = view.getUint32(eocdOffset + 16, true);
        const cdSize = view.getUint32(eocdOffset + 12, true);
        const entries = {};

        let pos = cdOffset;
        const end = cdOffset + cdSize;

        while (pos < end && pos + 46 <= len) {
            const sig = view.getUint32(pos, true);
            if (sig !== 0x02014b50) break;

            const compressedSize = view.getUint32(pos + 20, true);
            const uncompressedSize = view.getUint32(pos + 24, true);
            const nameLen = view.getUint16(pos + 28, true);
            const extraLen = view.getUint16(pos + 30, true);
            const commentLen = view.getUint16(pos + 32, true);

            const nameBytes = new Uint8Array(buffer, pos + 46, nameLen);
            const fileName = new TextDecoder().decode(nameBytes);

            entries[fileName] = { compressedSize, uncompressedSize };

            pos += 46 + nameLen + extraLen + commentLen;
        }

        return entries;
    }

    async function analyzeZipBased(file, arrayBuffer) {
        const zip = await JSZip.loadAsync(arrayBuffer);
        const zipEntries = parseZipDirectory(arrayBuffer);

        const result = {
            fileName: file.name,
            fileSize: file.size,
            fileType: file.name.endsWith('.xlsm') ? 'Macro-Enabled Workbook (.xlsm)' : 'Workbook (.xlsx)',
            composition: {},
            sheets: [],
            issues: [],
            recommendations: []
        };

        const categories = {
            'Worksheets': { size: 0, files: [] },
            'Shared Strings': { size: 0, files: [] },
            'Styles & Themes': { size: 0, files: [] },
            'Pivot Tables': { size: 0, files: [] },
            'Charts': { size: 0, files: [] },
            'Images & Media': { size: 0, files: [] },
            'VBA / Macros': { size: 0, files: [] },
            'Tables': { size: 0, files: [] },
            'External Links': { size: 0, files: [] },
            'Other': { size: 0, files: [] }
        };

        for (const [path, entry] of Object.entries(zipEntries)) {
            const compSize = entry.compressedSize;
            const lowerPath = path.toLowerCase();

            if (lowerPath.match(/xl\/worksheets\//)) {
                categories['Worksheets'].size += compSize;
                categories['Worksheets'].files.push(path);
            } else if (lowerPath.includes('sharedstrings')) {
                categories['Shared Strings'].size += compSize;
                categories['Shared Strings'].files.push(path);
            } else if (lowerPath.includes('styles') || lowerPath.includes('theme')) {
                categories['Styles & Themes'].size += compSize;
                categories['Styles & Themes'].files.push(path);
            } else if (lowerPath.includes('pivotcache') || lowerPath.includes('pivottable')) {
                categories['Pivot Tables'].size += compSize;
                categories['Pivot Tables'].files.push(path);
            } else if (lowerPath.includes('chart')) {
                categories['Charts'].size += compSize;
                categories['Charts'].files.push(path);
            } else if (lowerPath.match(/xl\/media\//) || lowerPath.includes('drawings') || lowerPath.includes('image')) {
                categories['Images & Media'].size += compSize;
                categories['Images & Media'].files.push(path);
            } else if (lowerPath.includes('vbaproject') || lowerPath.includes('vba')) {
                categories['VBA / Macros'].size += compSize;
                categories['VBA / Macros'].files.push(path);
            } else if (lowerPath.match(/xl\/tables\//)) {
                categories['Tables'].size += compSize;
                categories['Tables'].files.push(path);
            } else if (lowerPath.includes('externallink')) {
                categories['External Links'].size += compSize;
                categories['External Links'].files.push(path);
            } else {
                categories['Other'].size += compSize;
                categories['Other'].files.push(path);
            }
        }

        result.composition = categories;

        const sheetNames = await getSheetNames(zip);
        const fileEntries = [];
        zip.forEach((path, entry) => {
            if (!entry.dir) {
                fileEntries.push({ path, entry });
            }
        });

        const sheetFiles = fileEntries
            .filter(f => f.path.toLowerCase().match(/xl\/worksheets\/sheet\d+\.xml/))
            .sort((a, b) => {
                const numA = parseInt(a.path.match(/sheet(\d+)/)[1]);
                const numB = parseInt(b.path.match(/sheet(\d+)/)[1]);
                return numA - numB;
            });

        for (let i = 0; i < sheetFiles.length; i++) {
            const { path, entry } = sheetFiles[i];
            const xml = await entry.async('text');
            const zipEntry = zipEntries[path];
            const compressedSize = zipEntry ? zipEntry.compressedSize : 0;
            const sheetData = analyzeSheetXml(xml, compressedSize);
            sheetData.name = sheetNames[i] || `Sheet${i + 1}`;
            result.sheets.push(sheetData);
        }

        detectIssues(result, zipEntries);
        generateRecommendations(result);

        return result;
    }

    async function getSheetNames(zip) {
        const workbookFile = zip.file('xl/workbook.xml');
        if (!workbookFile) return [];

        const xml = await workbookFile.async('text');
        const names = [];
        const regex = /<sheet[^>]*name="([^"]*)"[^>]*\/>/gi;
        let match;
        while ((match = regex.exec(xml)) !== null) {
            names.push(match[1]);
        }
        return names;
    }

    function analyzeSheetXml(xml, compressedSize) {
        const sheet = {
            size: compressedSize,
            dimension: null,
            rowCount: 0,
            actualRowsWithData: 0,
            cellCount: 0,
            formulaCount: 0,
            conditionalFormats: 0,
            dataValidations: 0,
            mergedCells: 0,
            hyperlinks: 0,
            hiddenRows: 0,
            hiddenCols: 0
        };

        const dimMatch = xml.match(/<dimension\s+ref="([^"]+)"/i);
        if (dimMatch) {
            sheet.dimension = parseDimension(dimMatch[1]);
        }

        const rowMatches = xml.match(/<row[\s>]/gi);
        sheet.rowCount = rowMatches ? rowMatches.length : 0;

        const hiddenRowMatches = xml.match(/<row[^>]*hidden="1"[^>]*>/gi);
        sheet.hiddenRows = hiddenRowMatches ? hiddenRowMatches.length : 0;

        const colHiddenMatches = xml.match(/<col[^>]*hidden="1"[^>]*>/gi);
        sheet.hiddenCols = colHiddenMatches ? colHiddenMatches.length : 0;

        const cellMatches = xml.match(/<c[\s>]/gi);
        sheet.cellCount = cellMatches ? cellMatches.length : 0;

        const formulaMatches = xml.match(/<f[\s>]/gi);
        sheet.formulaCount = formulaMatches ? formulaMatches.length : 0;

        const cfRuleMatches = xml.match(/<cfRule[\s>]/gi);
        sheet.conditionalFormatRules = cfRuleMatches ? cfRuleMatches.length : 0;

        const dvMatches = xml.match(/<dataValidation[\s>]/gi);
        sheet.dataValidations = dvMatches ? dvMatches.length : 0;

        const mergeMatches = xml.match(/<mergeCell[\s>]/gi);
        sheet.mergedCells = mergeMatches ? mergeMatches.length : 0;

        const hlMatches = xml.match(/<hyperlink[\s>]/gi);
        sheet.hyperlinks = hlMatches ? hlMatches.length : 0;

        const rowsWithValues = xml.match(/<row[^>]*>.*?<c[\s>]/gis);
        sheet.actualRowsWithData = rowsWithValues ? rowsWithValues.length : 0;
        if (sheet.actualRowsWithData === 0 && sheet.cellCount > 0) {
            sheet.actualRowsWithData = sheet.rowCount;
        }

        return sheet;
    }

    function detectIssues(result, zipEntries) {
        const issues = result.issues;
        const totalSize = result.fileSize;

        for (const sheet of result.sheets) {
            if (sheet.dimension) {
                const declaredCells = sheet.dimension.rows * sheet.dimension.cols;
                const actualCells = sheet.cellCount;
                const usageRatio = declaredCells > 0 ? actualCells / declaredCells : 1;

                if (declaredCells > 100000 && usageRatio < 0.1) {
                    issues.push({
                        severity: 'high',
                        title: `Lost End Point: "${sheet.name}"`,
                        detail: `Declared range spans ${sheet.dimension.rows.toLocaleString()} rows \u00d7 ${sheet.dimension.cols.toLocaleString()} columns (${declaredCells.toLocaleString()} cells), but only ${actualCells.toLocaleString()} cells contain data. Excel is tracking ${getPercentage(declaredCells - actualCells, declaredCells)}% empty cells.`,
                        impact: `Sheet size: ${formatBytes(sheet.size)}`
                    });
                } else if (sheet.dimension.rows > 10000 && sheet.dimension.cols > 100 && usageRatio < 0.3) {
                    issues.push({
                        severity: 'medium',
                        title: `Possible Wasted Range: "${sheet.name}"`,
                        detail: `Range extends to row ${sheet.dimension.endRow.toLocaleString()}, column ${sheet.dimension.endCol} but only ${getPercentage(actualCells, declaredCells)}% of cells have data.`,
                        impact: `Sheet size: ${formatBytes(sheet.size)}`
                    });
                }
            }

            if (sheet.conditionalFormatRules > 50) {
                const severity = sheet.conditionalFormatRules > 200 ? 'high' : 'medium';
                issues.push({
                    severity,
                    title: `Excessive Conditional Formatting: "${sheet.name}"`,
                    detail: `${sheet.conditionalFormatRules} conditional format rules found. Large numbers of CF rules can significantly bloat file size and slow performance.`,
                    impact: `Rules count: ${sheet.conditionalFormatRules}`
                });
            }

            if (sheet.hiddenRows > 500) {
                issues.push({
                    severity: 'medium',
                    title: `Many Hidden Rows: "${sheet.name}"`,
                    detail: `${sheet.hiddenRows.toLocaleString()} hidden rows detected. Hidden rows still consume space and may indicate old data that should be removed.`,
                    impact: `Hidden rows: ${sheet.hiddenRows.toLocaleString()}`
                });
            }

            if (sheet.hiddenCols > 20) {
                issues.push({
                    severity: 'low',
                    title: `Hidden Columns: "${sheet.name}"`,
                    detail: `${sheet.hiddenCols} hidden column groups detected. These still consume space in the file.`,
                    impact: `Hidden column definitions: ${sheet.hiddenCols}`
                });
            }

            if (sheet.dataValidations > 100) {
                issues.push({
                    severity: 'low',
                    title: `Many Data Validations: "${sheet.name}"`,
                    detail: `${sheet.dataValidations} data validation rules found. Consider consolidating ranges.`,
                    impact: `Validation count: ${sheet.dataValidations}`
                });
            }

            if (sheet.mergedCells > 200) {
                issues.push({
                    severity: 'medium',
                    title: `Excessive Merged Cells: "${sheet.name}"`,
                    detail: `${sheet.mergedCells.toLocaleString()} merged cell regions. Heavy merging increases file size and can cause performance issues.`,
                    impact: `Merged regions: ${sheet.mergedCells.toLocaleString()}`
                });
            }
        }

        const sharedStringsSize = result.composition['Shared Strings'].size;
        if (sharedStringsSize > totalSize * 0.3 && sharedStringsSize > 500 * 1024) {
            issues.push({
                severity: 'high',
                title: 'Large Shared Strings Table',
                detail: `The shared strings table is ${formatBytes(sharedStringsSize)} (${getPercentage(sharedStringsSize, totalSize)}% of file). This often indicates excessive unique text values or text stored as values rather than using lookup references.`,
                impact: `Size: ${formatBytes(sharedStringsSize)}`
            });
        }

        const stylesSize = result.composition['Styles & Themes'].size;
        if (stylesSize > 1 * 1024 * 1024) {
            issues.push({
                severity: 'high',
                title: 'Bloated Styles',
                detail: `Styles and themes total ${formatBytes(stylesSize)}. This usually means excessive unique cell formats (e.g., pasting from web, unique number formats per cell). Use "Clear Formats" on cells that don't need special formatting.`,
                impact: `Size: ${formatBytes(stylesSize)}`
            });
        } else if (stylesSize > 200 * 1024) {
            issues.push({
                severity: 'medium',
                title: 'Large Styles File',
                detail: `Styles and themes are ${formatBytes(stylesSize)}. This may indicate unnecessary formatting variety across cells.`,
                impact: `Size: ${formatBytes(stylesSize)}`
            });
        }

        const pivotSize = result.composition['Pivot Tables'].size;
        if (pivotSize > totalSize * 0.25 && pivotSize > 256 * 1024) {
            issues.push({
                severity: 'medium',
                title: 'Large Pivot Table Cache',
                detail: `Pivot tables and caches total ${formatBytes(pivotSize)} (${getPercentage(pivotSize, totalSize)}% of file). Consider refreshing pivots and ensuring "Save source data with file" is unchecked if the source is accessible.`,
                impact: `Size: ${formatBytes(pivotSize)}`
            });
        }

        const mediaSize = result.composition['Images & Media'].size;
        if (mediaSize > 5 * 1024 * 1024) {
            issues.push({
                severity: 'high',
                title: 'Large Embedded Media',
                detail: `Images and media total ${formatBytes(mediaSize)}. Consider compressing images within Excel (Format Picture > Compress) or linking to external images.`,
                impact: `Size: ${formatBytes(mediaSize)}`
            });
        } else if (mediaSize > 1024 * 1024) {
            issues.push({
                severity: 'medium',
                title: 'Embedded Media',
                detail: `Images and media total ${formatBytes(mediaSize)}. Check if all images are necessary and consider compressing them.`,
                impact: `Size: ${formatBytes(mediaSize)}`
            });
        }

        const vbaSize = result.composition['VBA / Macros'].size;
        if (vbaSize > 512 * 1024) {
            issues.push({
                severity: 'medium',
                title: 'Large VBA Project',
                detail: `The VBA project is ${formatBytes(vbaSize)}. This may contain unused modules, forms, or referenced libraries.`,
                impact: `Size: ${formatBytes(vbaSize)}`
            });
        }

        const extLinksSize = result.composition['External Links'].size;
        if (extLinksSize > 0) {
            issues.push({
                severity: 'low',
                title: 'External Links Present',
                detail: `External link references found (${formatBytes(extLinksSize)}). These add to file size and can cause issues if links are broken. Consider breaking links if no longer needed.`,
                impact: `Size: ${formatBytes(extLinksSize)}`
            });
        }

        issues.sort((a, b) => {
            const order = { high: 0, medium: 1, low: 2 };
            return order[a.severity] - order[b.severity];
        });
    }

    function generateRecommendations(result) {
        const recs = result.recommendations;
        const issues = result.issues;

        const hasLostEndPoints = issues.some(i => i.title.includes('Lost End Point') || i.title.includes('Wasted Range'));
        const hasFormatting = issues.some(i => i.title.includes('Style') || i.title.includes('Formatting'));
        const hasMedia = issues.some(i => i.title.includes('Media'));
        const hasPivot = issues.some(i => i.title.includes('Pivot'));
        const hasStrings = issues.some(i => i.title.includes('Shared Strings'));
        const hasHidden = issues.some(i => i.title.includes('Hidden'));

        if (hasLostEndPoints) {
            recs.push('Select the unused area beyond your data (Ctrl+Shift+End to see the extent), then delete those rows/columns entirely (not just clearing contents). Save the file afterward.');
        }

        if (hasFormatting) {
            recs.push('Select all cells (Ctrl+A), then Home > Clear > Clear Formats on areas that don\'t need formatting. Alternatively, copy just the values to a new sheet.');
        }

        if (hasMedia) {
            recs.push('Use Format Picture > Compress Pictures to reduce image sizes. Set resolution to 150 DPI or lower for screen-only use. Delete any unnecessary images.');
        }

        if (hasPivot) {
            recs.push('In PivotTable Options, uncheck "Save source data with file" if your data source is always accessible. Then refresh and save.');
        }

        if (hasStrings) {
            recs.push('Review text-heavy columns for unnecessary duplication. Consider using data validation dropdowns or lookup codes instead of repeated long text values.');
        }

        if (hasHidden) {
            recs.push('Unhide and review hidden rows/columns/sheets. If the data is no longer needed, delete it entirely rather than hiding it.');
        }

        if (recs.length === 0) {
            recs.push('Your file appears well-structured. For further size reduction, try saving as .xlsb (Binary Workbook) which compresses more efficiently.');
            recs.push('Periodically use "Save As" to create a fresh copy \u2014 this removes undo history and orphaned metadata that accumulates over time.');
        }

        if (result.fileSize > 10 * 1024 * 1024) {
            recs.push('For very large files, consider splitting data across multiple workbooks or using a database for storage with Excel as a front-end.');
        }
    }

    async function analyzeXlsb(file, arrayBuffer) {
        const workbook = XLSX.read(arrayBuffer, { type: 'array', cellStyles: true, bookVBA: true });

        const result = {
            fileName: file.name,
            fileSize: file.size,
            fileType: 'Binary Workbook (.xlsb)',
            composition: {},
            sheets: [],
            issues: [],
            recommendations: []
        };

        const categories = {
            'Worksheets': { size: 0, files: [] },
            'Shared Strings': { size: 0, files: [] },
            'Styles & Themes': { size: 0, files: [] },
            'Other': { size: 0, files: [] }
        };

        let totalEstimatedSize = 0;
        for (const name of workbook.SheetNames) {
            const ws = workbook.Sheets[name];
            const range = XLSX.utils.decode_range(ws['!ref'] || 'A1');
            const rows = range.e.r - range.s.r + 1;
            const cols = range.e.c - range.s.c + 1;

            let cellCount = 0;
            let formulaCount = 0;
            let mergedCells = ws['!merges'] ? ws['!merges'].length : 0;

            for (const key of Object.keys(ws)) {
                if (key[0] === '!') continue;
                cellCount++;
                if (ws[key].f) formulaCount++;
            }

            const estimatedSize = Math.round((cellCount / Math.max(1, totalCellsInWorkbook(workbook))) * file.size) || Math.round(file.size / workbook.SheetNames.length);
            totalEstimatedSize += estimatedSize;

            const sheet = {
                name,
                size: estimatedSize,
                dimension: { rows, cols, startRow: range.s.r + 1, startCol: range.s.c + 1, endRow: range.e.r + 1, endCol: range.e.c + 1 },
                rowCount: rows,
                cellCount,
                formulaCount,
                conditionalFormatRules: 0,
                dataValidations: 0,
                mergedCells,
                hiddenRows: 0,
                hiddenCols: 0
            };

            const declaredCells = rows * cols;
            const usageRatio = declaredCells > 0 ? cellCount / declaredCells : 1;

            if (declaredCells > 100000 && usageRatio < 0.1) {
                result.issues.push({
                    severity: 'high',
                    title: `Lost End Point: "${name}"`,
                    detail: `Range spans ${rows.toLocaleString()} rows \u00d7 ${cols.toLocaleString()} columns (${declaredCells.toLocaleString()} cells), but only ${cellCount.toLocaleString()} cells contain data (${getPercentage(cellCount, declaredCells)}% utilization).`,
                    impact: `Estimated overhead from empty range tracking`
                });
            }

            result.sheets.push(sheet);
        }

        categories['Worksheets'].size = totalEstimatedSize;
        categories['Other'].size = Math.max(0, file.size - totalEstimatedSize);
        result.composition = categories;

        if (workbook.Workbook && workbook.Workbook.Sheets) {
            const hiddenSheets = workbook.Workbook.Sheets.filter(s => s.Hidden);
            if (hiddenSheets.length > 0) {
                result.issues.push({
                    severity: 'low',
                    title: `${hiddenSheets.length} Hidden Sheet(s)`,
                    detail: `Hidden sheets still consume file space. Review if they are still needed.`,
                    impact: `Hidden sheets: ${hiddenSheets.length}`
                });
            }
        }

        result.issues.sort((a, b) => {
            const order = { high: 0, medium: 1, low: 2 };
            return order[a.severity] - order[b.severity];
        });

        generateRecommendations(result);
        return result;
    }

    function totalCellsInWorkbook(workbook) {
        let total = 0;
        for (const name of workbook.SheetNames) {
            const ws = workbook.Sheets[name];
            for (const key of Object.keys(ws)) {
                if (key[0] !== '!') total++;
            }
        }
        return total;
    }

    async function analyze(file) {
        const arrayBuffer = await file.arrayBuffer();

        if (file.name.toLowerCase().endsWith('.xlsb')) {
            return analyzeXlsb(file, arrayBuffer);
        }

        return analyzeZipBased(file, arrayBuffer);
    }

    return { analyze, formatBytes, getPercentage };
})();
