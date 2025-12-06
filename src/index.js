// RsExcelLite v1.0.1
// Copyright (c) 2025 Rogelio Urieta Camacho (RojeruSan)
// MIT License
//
// Includes JSZip v3.10.1
// Copyright (c) 2009-2016 Stuart Knightley, David Duponchel, Franz Buchinger, António Afonso
// MIT License / GPLv3

import JSZip from 'jszip';

/**
 * RsExcelLite - Complete standalone Excel export library
 * @version 1.0.0
 * @author Rogelio Urieta Camacho (RojeruSan)
 * @license MIT
 * @description Lightweight Excel export with JSZip bundled
 */
let RsExcelLite = {
    version: '1.0.1',

    /**
     * Convert column index to Excel column letter (0 = A, 1 = B, ...)
     * @param {number} index - Column index (0-based)
     * @returns {string} Column letter
     */
    getColumnLetter(index) {
        let letter = '';
        while (index >= 0) {
            letter = String.fromCharCode(65 + (index % 26)) + letter;
            index = Math.floor(index / 26) - 1;
        }
        return letter;
    },

    /**
     * Calculate column widths based on content
     * @param {Array<Array<any>>} aoa - Array of arrays data
     * @returns {Array<number>} Array of column widths
     */
    getColumnWidths(aoa) {
        if (!aoa || aoa.length === 0) return [];
        const widths = aoa[0].map(() => 10);
        aoa.forEach(row => {
            row.forEach((cell, i) => {
                const length = String(cell ?? '').length;
                const width = Math.min(50, Math.max(8, length * 1.2 + 1));
                if (width > widths[i]) widths[i] = width;
            });
        });
        return widths;
    },

    /**
     * Export data to Excel file
     * @param {Array<Array<any>>} aoa - Array of arrays containing the data
     * @param {string} [filename='export.xlsx'] - Output filename
     * @param {string} [sheetName='Sheet1'] - Worksheet name
     * @param {Object} [options={}] - Export options
     * @param {boolean} [options.autoFit=false] - Auto-adjust column widths
     * @param {boolean} [options.enableFilters=false] - Enable auto-filter
     * @param {boolean} [options.protectSheet=false] - Protect the worksheet
     * @param {string} [options.protectPassword=''] - Password for protection
     * @returns {Promise<void>}
     */
    async exportToExcel(aoa, filename = 'export.xlsx', sheetName = 'Sheet1', options = {}) {
        try {
            // Validate data
            if (!Array.isArray(aoa)) {
                throw new Error('Data must be an array of arrays');
            }

            if (!aoa || aoa.length === 0) {
                console.warn('RsExcelLite: No data provided, creating empty sheet');
                aoa = [['']];
            }

            // Validate all rows are arrays
            for (let i = 0; i < aoa.length; i++) {
                if (!Array.isArray(aoa[i])) {
                    throw new Error(`Row ${i} is not an array`);
                }
            }

            const colCount = aoa[0].length;
            const rowCount = aoa.length;

            // Calculate column widths if autoFit is enabled
            let colsXml = '';
            if (options.autoFit && aoa.length > 0) {
                const widths = this.getColumnWidths(aoa);
                colsXml = '<cols>';
                widths.forEach((w, i) => {
                    colsXml += `<col min="${i + 1}" max="${i + 1}" width="${w.toFixed(2)}" customWidth="1"/>`;
                });
                colsXml += '</cols>';
            }

            // Generate sheetData XML - VERSIÓN SIMPLIFICADA Y COMPATIBLE
            let sheetXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
                '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"' +
                ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">';

            sheetXml += colsXml;
            sheetXml += '<sheetData>';

            // Shared strings collection
            const sharedStrings = [];
            const sharedStringsMap = new Map();

            // Generate rows and cells - USANDO MÉTODO COMPATIBLE
            for (let i = 0; i < aoa.length; i++) {
                sheetXml += `<row r="${i + 1}">`;
                for (let j = 0; j < aoa[i].length; j++) {
                    const rawValue = aoa[i][j];
                    const ref = this.getColumnLetter(j) + (i + 1);

                    if (rawValue == null || rawValue === '') {
                        // Empty cell
                        sheetXml += `<c r="${ref}"/>`;
                    } else if (typeof rawValue === 'number') {
                        // Number
                        sheetXml += `<c r="${ref}"><v>${rawValue}</v></c>`;
                    } else if (typeof rawValue === 'boolean') {
                        // Boolean - Excel uses 1 for true, 0 for false
                        sheetXml += `<c r="${ref}" t="b"><v>${rawValue ? 1 : 0}</v></c>`;
                    } else if (rawValue instanceof Date) {
                        // Date - Excel uses OLE Automation date format
                        const excelDate = 25569.0 + ((rawValue.getTime() - (rawValue.getTimezoneOffset() * 60 * 1000)) / (1000 * 60 * 60 * 24));
                        sheetXml += `<c r="${ref}" s="1"><v>${excelDate.toFixed(6)}</v></c>`;
                    } else {
                        // String - using shared strings for better compatibility
                        const strValue = String(rawValue);
                        const escapedStr = this.escapeXml(strValue);

                        // Add to shared strings if not already present
                        let stringIndex = sharedStringsMap.get(strValue);
                        if (stringIndex === undefined) {
                            stringIndex = sharedStrings.length;
                            sharedStrings.push(escapedStr);
                            sharedStringsMap.set(strValue, stringIndex);
                        }

                        sheetXml += `<c r="${ref}" t="s"><v>${stringIndex}</v></c>`;
                    }
                }
                sheetXml += '</row>';
            }

            sheetXml += '</sheetData>';

            // Add autoFilter if enabled
            if (options.enableFilters && rowCount > 0 && colCount > 0) {
                const lastCol = this.getColumnLetter(colCount - 1);
                sheetXml += `<autoFilter ref="A1:${lastCol}${rowCount}"/>`;
            }

            // Add sheet protection if enabled
            if (options.protectSheet) {
                sheetXml += `<sheetProtection`;
                if (options.protectPassword) {
                    const hash = this._generateExcelPasswordHash(options.protectPassword);
                    sheetXml += ` password="${hash}"`;
                }
                sheetXml += ` sheet="1" objects="1" scenarios="1"/>`;
            }

            sheetXml += '</worksheet>';

            // Create ZIP package
            const zip = new JSZip();

            // === [Content_Types].xml ===
            zip.file('[Content_Types].xml',
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
                '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
                '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
                '<Default Extension="xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
                '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
                '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
                '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>' +
                '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
                '</Types>'
            );

            // === Workbook ===
            zip.file('xl/workbook.xml',
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
                '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ' +
                'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
                '<workbookPr/>' +
                '<bookViews>' +
                '<workbookView/>' +
                '</bookViews>' +
                '<sheets>' +
                `<sheet name="${this.escapeXml(sheetName)}" sheetId="1" r:id="rId1"/>` +
                '</sheets>' +
                '</workbook>'
            );

            // === Worksheet ===
            zip.file('xl/worksheets/sheet1.xml', sheetXml);

            // === Shared Strings ===
            let sharedStringsXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
                '<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="' +
                sharedStrings.length + '" uniqueCount="' + sharedStrings.length + '">';

            sharedStrings.forEach(str => {
                sharedStringsXml += `<si><t>${str}</t></si>`;
            });

            sharedStringsXml += '</sst>';
            zip.file('xl/sharedStrings.xml', sharedStringsXml);

            // === Styles (basic styles including date format) ===
            zip.file('xl/styles.xml',
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
                '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
                '<fonts count="1">' +
                '<font>' +
                '<sz val="11"/>' +
                '<name val="Calibri"/>' +
                '<family val="2"/>' +
                '</font>' +
                '</fonts>' +
                '<fills count="2">' +
                '<fill>' +
                '<patternFill patternType="none"/>' +
                '</fill>' +
                '<fill>' +
                '<patternFill patternType="gray125"/>' +
                '</fill>' +
                '</fills>' +
                '<borders count="1">' +
                '<border>' +
                '<left/>' +
                '<right/>' +
                '<top/>' +
                '<bottom/>' +
                '<diagonal/>' +
                '</border>' +
                '</borders>' +
                '<cellStyleXfs count="1">' +
                '<xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>' +
                '</cellStyleXfs>' +
                '<cellXfs count="2">' +
                '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' +
                '<xf numFmtId="14" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>' +
                '</cellXfs>' +
                '<cellStyles count="1">' +
                '<cellStyle name="Normal" xfId="0" builtinId="0"/>' +
                '</cellStyles>' +
                '<dxfs count="0"/>' +
                '<tableStyles count="0" defaultTableStyle="TableStyleMedium2" defaultPivotStyle="PivotStyleMedium9"/>' +
                '</styleSheet>'
            );

            // === Relationships ===
            zip.file('xl/_rels/workbook.xml.rels',
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
                '<Relationship Id="rId1" ' +
                'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" ' +
                'Target="worksheets/sheet1.xml"/>' +
                '<Relationship Id="rId2" ' +
                'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" ' +
                'Target="sharedStrings.xml"/>' +
                '<Relationship Id="rId3" ' +
                'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" ' +
                'Target="styles.xml"/>' +
                '</Relationships>'
            );

            // === Root relationships ===
            zip.folder('_rels').file('.rels',
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
                '<Relationship ' +
                'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" ' +
                'Target="xl/workbook.xml" Id="rId1"/>' +
                '</Relationships>'
            );

            // Generate blob
            const blob = await zip.generateAsync({
                type: 'blob',
                mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
            });

            // Download file
            this._downloadFile(blob, filename);

        } catch (error) {
            console.error('RsExcelLite: Error generating Excel file:', error);
            throw error;
        }
    },

    /**
     * Generate Excel password hash
     * @param {string} password - Password
     * @returns {string} Hashed password
     * @private
     */
    _generateExcelPasswordHash(password) {
        let hash = 0;
        for (let i = 0; i < password.length; i++) {
            hash = ((hash >> 14) & 0x01) | ((hash << 1) & 0x7FFF);
            hash ^= password.charCodeAt(i);
        }
        hash ^= 0xCE4B;
        return hash.toString(16).toUpperCase().padStart(4, '0');
    },

    /**
     * Escape XML special characters
     * @param {string} text - Text to escape
     * @returns {string} Escaped text
     */
    escapeXml(text) {
        if (text == null) return '';
        return String(text)
            .replace(/&/g, '&amp;')
            .replace(/</g, '&lt;')
            .replace(/>/g, '&gt;')
            .replace(/"/g, '&quot;')
            .replace(/'/g, '&apos;');
    },

    /**
     * Trigger file download
     * @param {Blob} blob - File blob
     * @param {string} filename - Filename
     * @private
     */
    _downloadFile(blob, filename) {
        // Create download link
        const url = URL.createObjectURL(blob);
        const a = document.createElement('a');
        a.href = url;
        a.download = filename;
        a.style.display = 'none';

        // Append to document, click, and cleanup
        document.body.appendChild(a);
        a.click();

        // Cleanup
        setTimeout(() => {
            document.body.removeChild(a);
            URL.revokeObjectURL(url);
        }, 100);
    },

    /**
     * Simple export method (backward compatibility)
     * @param {Array<Array<any>>} aoa - Array of arrays containing the data
     * @param {string} [filename='export.xlsx'] - Output filename
     * @param {string} [sheetName='Sheet1'] - Worksheet name
     */
    async export(aoa, filename = 'export.xlsx', sheetName = 'Sheet1') {
        return this.exportToExcel(aoa, filename, sheetName);
    }
};

// Auto-initialize in browser environment
if (typeof window !== 'undefined') {
    window.RsExcelLite = RsExcelLite;
}

// Export for module systems
if (typeof module !== 'undefined' && module.exports) {
    module.exports = RsExcelLite;
} else if (typeof define === 'function' && define.amd) {
    define([], function() { return RsExcelLite; });
}

export default RsExcelLite;