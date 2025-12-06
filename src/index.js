// RsExcelLite v1.0.0
// Copyright (c) 2024 Rogelio Urieta Camacho (RojeruSan)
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
    version: '1.0.0',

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
     * @param {string} [options.dateFormat='yyyy-mm-dd'] - Date format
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

            // Prepare styles for dates
            const dateFormat = options.dateFormat || 'yyyy-mm-dd';
            const dateStyleId = 1;
            const hasDates = this._hasDates(aoa);

            // Generate sheetData XML
            let sheetXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
                '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"' +
                ' xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">';

            sheetXml += colsXml;
            sheetXml += '<sheetData>';

            // Generate rows and cells
            for (let i = 0; i < aoa.length; i++) {
                sheetXml += `<row r="${i + 1}">`;
                for (let j = 0; j < aoa[i].length; j++) {
                    const rawValue = aoa[i][j];
                    const ref = this.getColumnLetter(j) + (i + 1);

                    if (rawValue == null) {
                        sheetXml += `<c r="${ref}"/>`;
                    } else if (typeof rawValue === 'number') {
                        sheetXml += `<c r="${ref}"><v>${rawValue}</v></c>`;
                    } else if (typeof rawValue === 'boolean') {
                        sheetXml += `<c r="${ref}" t="b"><v>${rawValue ? 1 : 0}</v></c>`;
                    } else if (rawValue instanceof Date) {
                        // Excel date format (OLE Automation date)
                        const excelDate = 25569.0 + ((rawValue.getTime() - (rawValue.getTimezoneOffset() * 60 * 1000)) / (1000 * 60 * 60 * 24));
                        sheetXml += `<c r="${ref}" s="${dateStyleId}"><v>${excelDate.toFixed(6)}</v></c>`;
                    } else {
                        const str = this.escapeXml(String(rawValue));
                        sheetXml += `<c r="${ref}" t="inlineStr"><is><t>${str}</t></is></c>`;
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

            // [Content_Types].xml
            zip.file('[Content_Types].xml',
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
                '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
                '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
                '<Default Extension="xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
                '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
                '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
                (hasDates ? '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' : '') +
                '</Types>'
            );

            // Workbook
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

            // Worksheet
            zip.file('xl/worksheets/sheet1.xml', sheetXml);

            // Styles (only if we have dates)
            if (hasDates) {
                const formatCode = this._getExcelDateFormat(dateFormat);
                zip.file('xl/styles.xml',
                    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
                    '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
                    '<numFmts count="1">' +
                    `<numFmt numFmtId="164" formatCode="${formatCode}"/>` +
                    '</numFmts>' +
                    '<cellXfs count="2">' +
                    '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' +
                    '<xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>' +
                    '</cellXfs>' +
                    '</styleSheet>'
                );
            }

            // Relationships
            let relsXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
                '<Relationship Id="rId1" ' +
                'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" ' +
                'Target="worksheets/sheet1.xml"/>';

            if (hasDates) {
                relsXml += '<Relationship Id="rId2" ' +
                    'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" ' +
                    'Target="styles.xml"/>';
            }

            relsXml += '</Relationships>';
            zip.file('xl/_rels/workbook.xml.rels', relsXml);

            // Root relationships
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
                mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                compression: 'DEFLATE',
                compressionOptions: {
                    level: 6
                }
            });

            // Download file
            this._downloadFile(blob, filename);

        } catch (error) {
            console.error('RsExcelLite: Error generating Excel file:', error);
            throw error;
        }
    },

    /**
     * Check if data contains Date objects
     * @param {Array<Array<any>>} aoa - Data array
     * @returns {boolean}
     * @private
     */
    _hasDates(aoa) {
        for (let i = 0; i < aoa.length; i++) {
            for (let j = 0; j < aoa[i].length; j++) {
                if (aoa[i][j] instanceof Date) {
                    return true;
                }
            }
        }
        return false;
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
     * Convert date format to Excel format code
     * @param {string} format - Date format
     * @returns {string} Excel format code
     * @private
     */
    _getExcelDateFormat(format) {
        const formats = {
            'yyyy-mm-dd': 'yyyy-mm-dd',
            'dd/mm/yyyy': 'dd/mm/yyyy',
            'mm/dd/yyyy': 'mm/dd/yyyy',
            'dd-mm-yyyy': 'dd-mm-yyyy',
            'mm-dd-yyyy': 'mm-dd-yyyy',
            'yyyy/mm/dd': 'yyyy/mm/dd'
        };
        return formats[format] || 'yyyy-mm-dd';
    },

    /**
     * Escape XML special characters
     * @param {string} text - Text to escape
     * @returns {string} Escaped text
     */
    escapeXml(text) {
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
     * Export multiple sheets to Excel (basic implementation)
     * @param {Object} sheets - Object with sheet names as keys and data as values
     * @param {string} filename - Output filename
     * @param {Object} options - Export options
     * @returns {Promise<void>}
     */
    async exportMultipleSheets(sheets, filename = 'export.xlsx', options = {}) {
        if (!sheets || typeof sheets !== 'object') {
            throw new Error('Sheets must be an object with sheet names as keys');
        }

        const sheetNames = Object.keys(sheets);
        if (sheetNames.length === 0) {
            throw new Error('No sheets provided');
        }

        // For v1.0.0, export the first sheet only
        // Full multi-sheet support will be added in future versions
        const firstSheetName = sheetNames[0];
        const firstSheetData = sheets[firstSheetName];

        console.warn('RsExcelLite: Multiple sheets export is limited in v1.0.0. Exporting first sheet only.');

        return this.exportToExcel(firstSheetData, filename, firstSheetName, options);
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