// RsExcelLite v2.0.0 - CON SOPORTE PARA MÚLTIPLES HOJAS
// Copyright (c) 2025 Rogelio Urieta Camacho (RojeruSan)
// MIT License
//
// Includes JSZip v3.10.1
// Copyright (c) 2009-2016 Stuart Knightley, David Duponchel, Franz Buchinger, António Afonso
// MIT License / GPLv3

import JSZip from 'jszip';

/**
 * RsExcelLite - Complete standalone Excel export library
 * @version 2.0.0
 * @author Rogelio Urieta Camacho (RojeruSan)
 * @license MIT
 * @description Lightweight Excel export with JSZip bundled
 */
let RsExcelLite = {
    version: '2.0.0',

    // Configuración global
    config: {
        defaultFilename: 'export.xlsx',
        defaultSheetName: 'Sheet1',
        dateFormat: 14,
        currencyFormat: 44,
        maxRowsPerSheet: 1048576,
        maxColumnsPerSheet: 16384,
        logLevel: 'error',
        autoTrimSheetNames: true,
        defaultColumnWidth: 10,
        maxColumnWidth: 50,
        minColumnWidth: 8,
        maxSheetsPerWorkbook: 255
    },

    // Códigos de error
    ERROR_CODES: {
        INVALID_DATA: 'INVALID_DATA',
        EMPTY_DATA: 'EMPTY_DATA',
        INVALID_SHEET_NAME: 'INVALID_SHEET_NAME',
        ZIP_ERROR: 'ZIP_ERROR',
        DOWNLOAD_ERROR: 'DOWNLOAD_ERROR',
        MAX_ROWS_EXCEEDED: 'MAX_ROWS_EXCEEDED',
        MAX_COLUMNS_EXCEEDED: 'MAX_COLUMNS_EXCEEDED',
        INVALID_XML: 'INVALID_XML',
        MAX_SHEETS_EXCEEDED: 'MAX_SHEETS_EXCEEDED',
        DUPLICATE_SHEET_NAME: 'DUPLICATE_SHEET_NAME'
    },

    /**
     * RsExcelLiteError - Clase de error personalizada
     */
    RsExcelLiteError: class extends Error {
        constructor(message, code) {
            super(message);
            this.name = 'RsExcelLiteError';
            this.code = code;
            this.timestamp = new Date().toISOString();
        }
    },

    /**
     * Convert column index to Excel column letter (0 = A, 1 = B, ...)
     * @param {number} index - Column index (0-based)
     * @returns {string} Column letter
     */
    getColumnLetter(index) {
        if (index < 0) return '';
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

        const { defaultColumnWidth, maxColumnWidth, minColumnWidth } = this.config;

        // Encontrar el número máximo de columnas
        let maxCols = 0;
        aoa.forEach(row => {
            if (row && row.length > maxCols) maxCols = row.length;
        });

        if (maxCols === 0) return [];

        const widths = new Array(maxCols).fill(defaultColumnWidth);

        aoa.forEach(row => {
            if (!row) return;
            for (let i = 0; i < row.length; i++) {
                const cell = row[i];
                if (cell != null && cell !== '') {
                    const length = String(cell).length;
                    const width = Math.min(
                        maxColumnWidth,
                        Math.max(minColumnWidth, length * 1.2 + 1)
                    );

                    if (width > widths[i]) widths[i] = width;
                }
            }
        });

        return widths;
    },

    /**
     * Add string to shared strings collection
     * @param {Array<string>} sharedStrings - Array of shared strings
     * @param {Map<string, number>} sharedStringsMap - Map for quick lookup
     * @param {any} value - Value to add (will be converted to string)
     * @returns {number} Index of the string
     * @private
     */
    _addSharedString(sharedStrings, sharedStringsMap, value) {
        if (value == null) value = '';
        const strValue = String(value);

        // Limpiar caracteres que pueden romper XML
        const cleanValue = strValue
            .replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g, '') // Remove control chars
            .replace(/[\uFFFE\uFFFF]/g, ''); // Remove BOM chars

        // NO escapar XML aquí, se hará después
        let stringIndex = sharedStringsMap.get(cleanValue);
        if (stringIndex === undefined) {
            stringIndex = sharedStrings.length;
            sharedStrings.push(cleanValue); // NO usar escapeXml aquí
            sharedStringsMap.set(cleanValue, stringIndex);
        }
        return stringIndex;
    },

    /**
     * Generate XML for worksheet - CORREGIDO COMPLETAMENTE
     * @param {Array<Array<any>>} aoa - Data array
     * @param {Object} options - Export options
     * @param {Array} sharedStrings - Shared strings array
     * @param {Map} sharedStringsMap - Shared strings map
     * @returns {Object} XML strings and metadata
     * @private
     */
    _generateWorksheetXml(aoa, options, sharedStrings, sharedStringsMap) {
        try {
            const {
                headerRow = false,
                headerStyle = true,
                freezePane = null,
                enableFilters = false
            } = options;

            const rowCount = aoa.length;
            const colCount = rowCount > 0 ? Math.max(...aoa.map(row => row ? row.length : 0)) : 0;

            // Start worksheet XML
            let sheetXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
                '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"' +
                ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">';

            // CORRECCIÓN: <sheetViews> debe ir ANTES de <cols> cuando hay freezePane
            // Primero manejar freezePane (sheetViews)
            if (freezePane && typeof freezePane === 'string') {
                // Validar formato de celda
                const cellRegex = /^[A-Z]{1,3}[0-9]{1,7}$/i;
                if (cellRegex.test(freezePane)) {
                    const cellRef = freezePane.toUpperCase();

                    sheetXml += '<sheetViews>' +
                        '<sheetView workbookViewId="0">' +
                        `<pane xSplit="0" ySplit="1" topLeftCell="${cellRef}" ` +
                        'activePane="bottomLeft" state="frozen"/>' +
                        '</sheetView>' +
                        '</sheetViews>';
                }
            }

            // Luego generar column widths XML si autoFit está habilitado
            if (options.autoFit && rowCount > 0) {
                const widths = this.getColumnWidths(aoa);
                if (widths.length > 0) {
                    sheetXml += '<cols>';
                    widths.forEach((w, i) => {
                        sheetXml += `<col min="${i + 1}" max="${i + 1}" width="${w.toFixed(2)}" customWidth="1"/>`;
                    });
                    sheetXml += '</cols>';
                }
            }

            // Start sheet data
            sheetXml += '<sheetData>';

            // Generate rows and cells
            for (let i = 0; i < rowCount; i++) {
                const rowIndex = i + 1;
                const row = aoa[i] || [];

                // Si la fila está vacía, crear una fila con una celda vacía
                if (row.length === 0) {
                    sheetXml += `<row r="${rowIndex}"><c r="A${rowIndex}"/></row>`;
                    continue;
                }

                sheetXml += `<row r="${rowIndex}">`;

                for (let j = 0; j < row.length; j++) {
                    const rawValue = row[j];
                    const ref = this.getColumnLetter(j) + rowIndex;

                    // Determine if this is a header row with style
                    const isHeader = headerRow && i === 0;
                    let styleId = 0;

                    if (isHeader && headerStyle) {
                        styleId = 2; // Bold style for headers
                    }

                    // Handle different data types
                    if (rawValue == null || rawValue === '') {
                        // Empty cell
                        sheetXml += `<c r="${ref}"${styleId > 0 ? ` s="${styleId}"` : ''}/>`;
                    } else if (typeof rawValue === 'number') {
                        // Number - check if it's integer or decimal
                        const isInteger = Number.isInteger(rawValue);
                        const numStyleId = isInteger ? styleId : 3;
                        sheetXml += `<c r="${ref}" s="${numStyleId}"><v>${rawValue}</v></c>`;
                    } else if (typeof rawValue === 'boolean') {
                        // Boolean
                        sheetXml += `<c r="${ref}" t="b"${styleId > 0 ? ` s="${styleId}"` : ''}><v>${rawValue ? 1 : 0}</v></c>`;
                    } else if (rawValue instanceof Date) {
                        // Date - use simplified conversion
                        const excelDate = this.dateToExcel(rawValue);
                        const dateStyleId = styleId > 0 ? 2 : 1;
                        sheetXml += `<c r="${ref}" s="${dateStyleId}"><v>${excelDate}</v></c>`;
                    } else {
                        // Everything else goes to shared strings
                        const stringIndex = this._addSharedString(sharedStrings, sharedStringsMap, rawValue);
                        sheetXml += `<c r="${ref}" t="s"${styleId > 0 ? ` s="${styleId}"` : ''}><v>${stringIndex}</v></c>`;
                    }
                }
                sheetXml += '</row>';
            }

            sheetXml += '</sheetData>';

            // Add autoFilter if enabled
            if (enableFilters && rowCount > 0 && colCount > 0) {
                const lastCol = this.getColumnLetter(colCount - 1);
                sheetXml += `<autoFilter ref="A1:${lastCol}${rowCount}"/>`;
            }

            // Add sheet protection if enabled
            if (options.protectSheet) {
                let protectionXml = '<sheetProtection';

                if (options.protectPassword && options.protectPassword !== '') {
                    const hash = this._generateExcelPasswordHash(options.protectPassword);
                    protectionXml += ` password="${hash}"`;
                }

                // Configurar permisos básicos
                protectionXml += ' sheet="1"';
                protectionXml += ' selectLockedCells="1" selectUnlockedCells="1"';
                protectionXml += ' formatCells="1" objects="1" scenarios="1"';

                protectionXml += '/>';
                sheetXml += protectionXml;
            }

            sheetXml += '</worksheet>';

            // Validar XML básico
            this._validateXmlStructure(sheetXml);

            return {
                sheetXml,
                rowCount,
                colCount
            };

        } catch (error) {
            this._log('error', 'Error generating worksheet XML', error);
            throw new this.RsExcelLiteError(
                `Failed to generate worksheet XML: ${error.message}`,
                this.ERROR_CODES.INVALID_XML
            );
        }
    },

    /**
     * Validate XML structure
     * @param {string} xml - XML to validate
     * @private
     */
    _validateXmlStructure(xml) {
        // Validaciones básicas
        if (!xml.includes('<?xml')) {
            throw new Error('Missing XML declaration');
        }
        if (!xml.includes('<worksheet')) {
            throw new Error('Missing worksheet tag');
        }
        if (!xml.includes('</worksheet>')) {
            throw new Error('Unclosed worksheet tag');
        }
        if (!xml.includes('<sheetData>')) {
            throw new Error('Missing sheetData');
        }
        if (!xml.includes('</sheetData>')) {
            throw new Error('Unclosed sheetData');
        }

        // Verificar orden de elementos (crítico para Excel)
        const sheetDataIndex = xml.indexOf('<sheetData>');
        const sheetViewsIndex = xml.indexOf('<sheetViews>');
        const colsIndex = xml.indexOf('<cols>');

        // Si hay sheetViews, debe estar antes de sheetData
        if (sheetViewsIndex !== -1 && sheetDataIndex !== -1 && sheetViewsIndex > sheetDataIndex) {
            throw new Error('sheetViews must be before sheetData');
        }

        // Si hay cols, debe estar antes de sheetData
        if (colsIndex !== -1 && sheetDataIndex !== -1 && colsIndex > sheetDataIndex) {
            throw new Error('cols must be before sheetData');
        }

        // Verificar etiquetas balanceadas
        const openWorksheet = (xml.match(/<worksheet/g) || []).length;
        const closeWorksheet = (xml.match(/<\/worksheet>/g) || []).length;
        if (openWorksheet !== closeWorksheet) {
            throw new Error('Unbalanced worksheet tags');
        }

        // Verificar que no haya caracteres inválidos
        const invalidChars = /[\x00-\x08\x0B\x0C\x0E-\x1F\x7F]/;
        if (invalidChars.test(xml)) {
            throw new Error('XML contains invalid control characters');
        }
    },

    /**
     * Generate styles XML
     * @returns {string} Styles XML
     * @private
     */
    _generateStylesXml() {
        return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
    <fonts count="2">
        <font>
            <sz val="11"/>
            <name val="Calibri"/>
            <family val="2"/>
        </font>
        <font>
            <sz val="11"/>
            <name val="Calibri"/>
            <b/>
            <family val="2"/>
        </font>
    </fonts>
    <fills count="2">
        <fill>
            <patternFill patternType="none"/>
        </fill>
        <fill>
            <patternFill patternType="gray125"/>
        </fill>
    </fills>
    <borders count="1">
        <border>
            <left/>
            <right/>
            <top/>
            <bottom/>
            <diagonal/>
        </border>
    </borders>
    <cellStyleXfs count="1">
        <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
    </cellStyleXfs>
    <cellXfs count="4">
        <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
        <xf numFmtId="14" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
        <xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>
        <xf numFmtId="2" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
    </cellXfs>
    <cellStyles count="1">
        <cellStyle name="Normal" xfId="0" builtinId="0"/>
    </cellStyles>
    <dxfs count="0"/>
    <tableStyles count="0" defaultTableStyle="TableStyleMedium2" defaultPivotStyle="PivotStyleMedium9"/>
</styleSheet>`;
    },

    /**
     * Validate and sanitize sheet name
     * @param {string} name - Proposed sheet name
     * @returns {string} Validated sheet name
     * @private
     */
    _validateSheetName(name) {
        const MAX_LENGTH = 31;
        const INVALID_CHARS = /[\\/*?:[\]]/;

        if (typeof name !== 'string') {
            return 'Sheet1';
        }

        // Remove invalid characters
        let sanitized = name.replace(INVALID_CHARS, '');

        // Trim if too long
        if (sanitized.length > MAX_LENGTH) {
            sanitized = sanitized.substring(0, MAX_LENGTH);
        }

        // Ensure not empty
        if (!sanitized.trim()) {
            sanitized = 'Sheet1';
        }

        return sanitized;
    },

    /**
     * Clean data before export
     * @param {Array<Array<any>>} data - Data to clean
     * @returns {Array<Array<any>>} Cleaned data
     */
    sanitizeData(data) {
        if (!Array.isArray(data)) return [[]];

        return data.map((row, rowIndex) => {
            if (!Array.isArray(row)) return [];

            return row.map((cell, colIndex) => {
                if (cell == null) return '';

                if (typeof cell === 'string') {
                    // Limpiar caracteres de control pero mantener el texto
                    return cell
                        .replace(/[\x00-\x09\x0B\x0C\x0E-\x1F\x7F]/g, '')
                        .replace(/[\uFFFE\uFFFF]/g, '');
                }

                return cell;
            });
        });
    },

    /**
     * Export single sheet (backward compatibility)
     * @param {Array<Array<any>>} aoa - Array of arrays containing the data
     * @param {string} [filename='export.xlsx'] - Output filename
     * @param {string} [sheetName='Sheet1'] - Worksheet name
     * @param {Object} [options={}] - Export options
     * @returns {Promise<void>}
     */
    async exportToExcel(aoa, filename = 'export.xlsx', sheetName = 'Sheet1', options = {}) {
        try {
            // Validar parámetros
            if (typeof filename !== 'string' || filename.trim() === '') {
                filename = this.config.defaultFilename;
            }

            if (typeof sheetName !== 'string' || sheetName.trim() === '') {
                sheetName = this.config.defaultSheetName;
            }

            // Validar datos
            if (!Array.isArray(aoa)) {
                throw new this.RsExcelLiteError(
                    'Data must be an array of arrays',
                    this.ERROR_CODES.INVALID_DATA
                );
            }

            // Limpiar datos
            const cleanedData = this.sanitizeData(aoa);

            // Si no hay datos, crear hoja vacía
            if (cleanedData.length === 0) {
                this._log('warn', 'No data provided, creating empty sheet');
                cleanedData.push(['No data']);
            }

            // Validar límites de Excel
            if (cleanedData.length > this.config.maxRowsPerSheet) {
                throw new this.RsExcelLiteError(
                    `Maximum rows exceeded (${this.config.maxRowsPerSheet})`,
                    this.ERROR_CODES.MAX_ROWS_EXCEEDED
                );
            }

            // Validar y sanitizar nombre de hoja
            sheetName = this._validateSheetName(sheetName);

            // Preparar shared strings
            const sharedStrings = [];
            const sharedStringsMap = new Map();

            // Generar XML de la hoja con datos limpios
            const { sheetXml, rowCount, colCount } = this._generateWorksheetXml(
                cleanedData,
                options,
                sharedStrings,
                sharedStringsMap
            );

            // Crear paquete ZIP
            const zip = new JSZip();

            // === [Content_Types].xml ===
            zip.file('[Content_Types].xml',
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
                '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
                '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
                '<Default Extension="xml" ContentType="application/xml"/>' +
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

            // Ahora sí escapar XML para shared strings
            sharedStrings.forEach(str => {
                const escapedStr = this.escapeXml(str);
                sharedStringsXml += `<si><t>${escapedStr}</t></si>`;
            });

            sharedStringsXml += '</sst>';
            zip.file('xl/sharedStrings.xml', sharedStringsXml);

            // === Styles ===
            zip.file('xl/styles.xml', this._generateStylesXml());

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

            // Generar blob
            const blob = await zip.generateAsync({
                type: 'blob',
                mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                compression: 'DEFLATE'
            });

            // Descargar archivo
            await this._downloadFile(blob, filename);

            this._log('info', `Excel file generated successfully: ${filename}`);

        } catch (error) {
            this._log('error', `Error generating Excel file: ${error.message}`, error);
            console.error('Error details:', {
                message: error.message,
                code: error.code,
                dataLength: aoa ? aoa.length : 0
            });
            throw error;
        }
    },

    /**
     * Export multiple sheets to Excel
     * @param {Array<Object>} sheets - Array of sheet configurations
     * @param {string} [filename='export.xlsx'] - Output filename
     * @returns {Promise<void>}
     */
    async exportSheets(sheets, filename = 'export.xlsx') {
        try {
            if (!Array.isArray(sheets) || sheets.length === 0) {
                throw new this.RsExcelLiteError(
                    'Sheets must be a non-empty array',
                    this.ERROR_CODES.INVALID_DATA
                );
            }

            // Validar número máximo de hojas
            if (sheets.length > this.config.maxSheetsPerWorkbook) {
                throw new this.RsExcelLiteError(
                    `Maximum sheets exceeded (${this.config.maxSheetsPerWorkbook})`,
                    this.ERROR_CODES.MAX_SHEETS_EXCEEDED
                );
            }

            // Validar nombres de hojas únicos
            const sheetNames = new Set();
            sheets.forEach((sheet, index) => {
                const name = this._validateSheetName(sheet.name || `Sheet${index + 1}`);
                if (sheetNames.has(name)) {
                    throw new this.RsExcelLiteError(
                        `Duplicate sheet name: "${name}"`,
                        this.ERROR_CODES.DUPLICATE_SHEET_NAME
                    );
                }
                sheetNames.add(name);
                sheet.name = name;
            });

            // Crear paquete ZIP
            const zip = new JSZip();

            // Arrays para almacenar información de todas las hojas
            const allSharedStrings = [];
            const allSharedStringsMap = new Map();
            const worksheets = [];

            // Procesar cada hoja
            for (let i = 0; i < sheets.length; i++) {
                const sheet = sheets[i];
                const sheetIndex = i + 1;

                // Validar datos
                if (!Array.isArray(sheet.data)) {
                    sheet.data = [['']];
                }

                // Limpiar datos
                const cleanedData = this.sanitizeData(sheet.data);

                // Si no hay datos, crear hoja vacía
                if (cleanedData.length === 0) {
                    cleanedData.push(['']);
                }

                // Validar límites de Excel
                if (cleanedData.length > this.config.maxRowsPerSheet) {
                    throw new this.RsExcelLiteError(
                        `Maximum rows exceeded in sheet "${sheet.name}" (${this.config.maxRowsPerSheet})`,
                        this.ERROR_CODES.MAX_ROWS_EXCEEDED
                    );
                }

                // Generar XML de la hoja
                const { sheetXml, rowCount, colCount } = this._generateWorksheetXml(
                    cleanedData,
                    sheet.options || {},
                    allSharedStrings,
                    allSharedStringsMap
                );

                worksheets.push({
                    name: sheet.name,
                    xml: sheetXml,
                    sheetId: sheetIndex,
                    rowCount,
                    colCount
                });

                // Agregar archivo de hoja al ZIP
                zip.file(`xl/worksheets/sheet${sheetIndex}.xml`, sheetXml);
            }

            // === [Content_Types].xml ===
            let contentTypesXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
                '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
                '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
                '<Default Extension="xml" ContentType="application/xml"/>' +
                '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>';

            // Agregar referencias a todas las hojas
            for (let i = 1; i <= worksheets.length; i++) {
                contentTypesXml += `<Override PartName="/xl/worksheets/sheet${i}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`;
            }

            contentTypesXml += '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>' +
                '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
                '</Types>';

            zip.file('[Content_Types].xml', contentTypesXml);

            // === Workbook ===
            let workbookXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
                '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ' +
                'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
                '<sheets>';

            // Agregar todas las hojas al workbook
            worksheets.forEach((worksheet, index) => {
                const sheetId = index + 1;
                workbookXml += `<sheet name="${this.escapeXml(worksheet.name)}" sheetId="${sheetId}" r:id="rId${sheetId}"/>`;
            });

            workbookXml += '</sheets>' +
                '</workbook>';

            zip.file('xl/workbook.xml', workbookXml);

            // === Shared Strings ===
            let sharedStringsXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
                '<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="' +
                allSharedStrings.length + '" uniqueCount="' + allSharedStrings.length + '">';

            allSharedStrings.forEach(str => {
                const escapedStr = this.escapeXml(str);
                sharedStringsXml += `<si><t>${escapedStr}</t></si>`;
            });

            sharedStringsXml += '</sst>';
            zip.file('xl/sharedStrings.xml', sharedStringsXml);

            // === Styles ===
            zip.file('xl/styles.xml', this._generateStylesXml());

            // === Relationships (workbook.xml.rels) ===
            let workbookRelsXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">';

            // Agregar relaciones para todas las hojas
            for (let i = 1; i <= worksheets.length; i++) {
                workbookRelsXml += `<Relationship Id="rId${i}" ` +
                    'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" ' +
                    `Target="worksheets/sheet${i}.xml"/>`;
            }

            // Agregar relaciones compartidas
            workbookRelsXml += `<Relationship Id="rId${worksheets.length + 1}" ` +
                'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" ' +
                'Target="sharedStrings.xml"/>' +
                `<Relationship Id="rId${worksheets.length + 2}" ` +
                'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" ' +
                'Target="styles.xml"/>' +
                '</Relationships>';

            zip.file('xl/_rels/workbook.xml.rels', workbookRelsXml);

            // === Root relationships ===
            zip.folder('_rels').file('.rels',
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
                '<Relationship ' +
                'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" ' +
                'Target="xl/workbook.xml" Id="rId1"/>' +
                '</Relationships>'
            );

            // Generar blob
            const blob = await zip.generateAsync({
                type: 'blob',
                mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                compression: 'DEFLATE'
            });

            // Descargar archivo
            await this._downloadFile(blob, filename);

            this._log('info', `Excel file with ${worksheets.length} sheets generated: ${filename}`);

        } catch (error) {
            this._log('error', `Error generating Excel file: ${error.message}`, error);
            throw error;
        }
    },

    /**
     * Simple export method (backward compatibility)
     * @param {Array<Array<any>>} aoa - Array of arrays containing the data
     * @param {string} [filename='export.xlsx'] - Output filename
     * @param {string} [sheetName='Sheet1'] - Worksheet name
     */
    async export(aoa, filename = 'export.xlsx', sheetName = 'Sheet1') {
        return this.exportToExcel(aoa, filename, sheetName);
    },

    /**
     * Helper para crear configuración de hojas fácilmente
     * @param {string} name - Sheet name
     * @param {Array<Array<any>>} data - Sheet data
     * @param {Object} options - Sheet options
     * @returns {Object} Sheet configuration
     */
    createSheetConfig(name, data, options = {}) {
        return {
            name: name,
            data: data,
            options: options
        };
    },

    /**
     * Generate Excel password hash
     * @param {string} password - Password
     * @returns {string} Hashed password (4 caracteres hexadecimales)
     * @private
     */
    _generateExcelPasswordHash(password) {
        if (!password || typeof password !== 'string' || password === '') {
            return '';
        }

        let hash = 0;
        const chars = password.split('');

        for (let i = chars.length - 1; i >= 0; i--) {
            const charCode = chars[i].charCodeAt(0);
            hash = ((hash >> 14) & 0x01) | ((hash << 1) & 0x7FFF);
            hash ^= charCode;
        }

        hash = ((hash >> 14) & 0x01) | ((hash << 1) & 0x7FFF);
        hash ^= (password.length & 0xFF);
        hash ^= 0xCE4B;

        return (hash & 0xFFFF).toString(16).toUpperCase().padStart(4, '0');
    },

    /**
     * Escape XML special characters
     * @param {string} text - Text to escape
     * @returns {string} Escaped text
     */
    escapeXml(text) {
        if (text == null) return '';

        const str = String(text);
        return str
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
     * @returns {Promise<void>}
     * @private
     */
    async _downloadFile(blob, filename) {
        return new Promise((resolve, reject) => {
            try {
                const url = URL.createObjectURL(blob);
                const a = document.createElement('a');
                a.href = url;
                a.download = filename;
                a.style.display = 'none';

                document.body.appendChild(a);
                a.click();

                // Limpieza
                setTimeout(() => {
                    document.body.removeChild(a);
                    URL.revokeObjectURL(url);
                    resolve();
                }, 100);

            } catch (error) {
                this._log('error', `Download failed: ${error.message}`, error);
                reject(new this.RsExcelLiteError(
                    'Failed to download file',
                    this.ERROR_CODES.DOWNLOAD_ERROR
                ));
            }
        });
    },

    /**
     * Log messages
     * @param {string} level - Log level
     * @param {string} message - Message to log
     * @param {Error} [error] - Optional error object
     * @private
     */
    _log(level, message, error = null) {
        const levels = { debug: 0, info: 1, warn: 2, error: 3 };
        const currentLevel = levels[this.config.logLevel] || levels.error;
        const messageLevel = levels[level] || levels.info;

        if (messageLevel >= currentLevel) {
            const timestamp = new Date().toLocaleTimeString();
            const logMessage = `[RsExcelLite ${timestamp}] ${message}`;

            switch (level) {
                case 'debug':
                    console.debug(logMessage, error || '');
                    break;
                case 'info':
                    console.info(logMessage, error || '');
                    break;
                case 'warn':
                    console.warn(logMessage, error || '');
                    break;
                case 'error':
                    console.error(logMessage, error || '');
                    break;
            }
        }
    },

    /**
     * Convert array of objects to array of arrays - CORREGIDA
     * @param {Array<Object>} data - Array of objects
     * @param {Array<Array<string>>|Array<string>} [headers] - Custom headers como [display, property] o solo display
     * @param {Object} [options] - Conversion options
     * @returns {Array<Array<any>>}
     */
    objectsToArrays(data, headers = null, options = {}) {
        const {
            includeHeaders = true,
            fillMissing = ''
        } = options;

        if (!Array.isArray(data) || data.length === 0) {
            return includeHeaders ? [[]] : [];
        }

        let displayKeys = [];
        let propertyKeys = [];

        if (headers && Array.isArray(headers)) {
            if (headers[0] && Array.isArray(headers[0])) {
                // Formato: [['Display Name', 'propertyName'], ...]
                displayKeys = headers.map(h => h[0]);
                propertyKeys = headers.map(h => h[1] || h[0]);
            } else {
                // Formato simple: ['displayName', ...] - asume que display = property
                displayKeys = headers;
                propertyKeys = headers;
            }
        } else {
            // Sin headers personalizados
            const firstObj = data[0];
            if (!firstObj || typeof firstObj !== 'object') {
                return includeHeaders ? [[]] : [];
            }

            displayKeys = Object.keys(firstObj);
            propertyKeys = displayKeys;
        }

        const result = [];

        // Agregar encabezados si se solicita
        if (includeHeaders) {
            result.push(displayKeys);
        }

        // Agregar datos
        data.forEach(obj => {
            if (!obj || typeof obj !== 'object') {
                result.push(propertyKeys.map(() => fillMissing));
                return;
            }

            const row = propertyKeys.map(property => {
                const value = obj[property];
                return value === undefined ? fillMissing : value;
            });
            result.push(row);
        });

        return result;
    },

    /**
     * Format date for Excel
     * @param {Date|string|number} date - Date to convert
     * @returns {number} Excel date value
     */
    dateToExcel(date) {
        let jsDate;

        if (date instanceof Date) {
            jsDate = date;
        } else if (typeof date === 'string' || typeof date === 'number') {
            jsDate = new Date(date);
            if (isNaN(jsDate.getTime())) {
                jsDate = new Date();
            }
        } else {
            jsDate = new Date();
        }

        // Fórmula simplificada pero efectiva
        const excelEpoch = new Date(Date.UTC(1899, 11, 30));
        const msPerDay = 24 * 60 * 60 * 1000;

        // Excel tiene un bug que considera 1900 como año bisiesto
        const excelBug = 1;

        return ((jsDate - excelEpoch) / msPerDay) + excelBug;
    },

    /**
     * Validate sheet name
     * @param {string} name - Proposed sheet name
     * @returns {Object} Validation result
     */
    isValidSheetName(name) {
        const MAX_LENGTH = 31;
        const INVALID_CHARS = /[\\/*?:[\]]/;

        if (!name || typeof name !== 'string') {
            return { valid: false, error: 'Sheet name must be a non-empty string' };
        }

        if (name.length > MAX_LENGTH) {
            return {
                valid: false,
                error: `Sheet name cannot exceed ${MAX_LENGTH} characters`
            };
        }

        if (INVALID_CHARS.test(name)) {
            return {
                valid: false,
                error: 'Sheet name cannot contain: \\, /, *, ?, :, [, ]'
            };
        }

        if (name.trim() === '') {
            return { valid: false, error: 'Sheet name cannot be empty or whitespace' };
        }

        return { valid: true };
    },

    /**
     * Update library configuration
     * @param {Object} newConfig - New configuration values
     */
    setConfig(newConfig) {
        this.config = { ...this.config, ...newConfig };
    },

    /**
     * Get library information
     * @returns {Object} Library metadata
     */
    getInfo() {
        return {
            version: this.version,
            author: 'Rogelio Urieta Camacho (RojeruSan)',
            license: 'MIT',
            features: [
                'Excel XLSX export',
                'Auto column width',
                'Data type detection',
                'Shared strings',
                'Sheet protection',
                'Auto filters',
                'Freeze panes',
                'Header styling',
                'Multiple sheets support',
                'Custom headers mapping'
            ]
        };
    },

    /**
     * Test function to verify password hash generation
     * @param {string} password - Password to test
     * @returns {Object} Test results
     */
    testPasswordHash(password = 'test123') {
        const hash = this._generateExcelPasswordHash(password);
        return {
            password,
            hash,
            isValid: /^[0-9A-F]{4}$/.test(hash),
            length: hash.length
        };
    },

    /**
     * Test XML generation
     * @param {Array<Array<any>>} testData - Test data
     * @param {Object} options - Test options
     * @returns {Object} Test results
     */
    testXmlGeneration(testData = [['Test1', 'Test2'], ['Value1', 'Value2']], options = {}) {
        try {
            const sharedStrings = [];
            const sharedStringsMap = new Map();

            const result = this._generateWorksheetXml(
                testData,
                { ...options, headerRow: true, headerStyle: true },
                sharedStrings,
                sharedStringsMap
            );

            return {
                success: true,
                xmlLength: result.sheetXml.length,
                rowCount: result.rowCount,
                colCount: result.colCount,
                sharedStringsCount: sharedStrings.length,
                xmlPreview: result.sheetXml.substring(0, 500) + '...'
            };
        } catch (error) {
            return {
                success: false,
                error: error.message,
                stack: error.stack
            };
        }
    },

    /**
     * Test function for multiple sheets
     * @returns {Array<Object>} Test sheets configuration
     */
    testMultipleSheets() {
        const sheet1Data = [
            ['ID', 'Nombre', 'Edad'],
            [1, 'Juan', 30],
            [2, 'María', 25],
            [3, 'Carlos', 35]
        ];

        const sheet2Data = [
            ['Producto', 'Precio', 'Stock'],
            ['Laptop', 1200, 10],
            ['Mouse', 25, 50],
            ['Teclado', 45, 30]
        ];

        const sheet3Data = [
            ['Mes', 'Ventas', 'Gastos'],
            ['Enero', 5000, 3000],
            ['Febrero', 6000, 3500],
            ['Marzo', 7000, 4000]
        ];

        return [
            this.createSheetConfig('Clientes', sheet1Data, {
                autoFit: true,
                headerRow: true,
                headerStyle: true,
                freezePane: 'A2'
            }),
            this.createSheetConfig('Inventario', sheet2Data, {
                autoFit: true,
                headerRow: true,
                headerStyle: true,
                enableFilters: true
            }),
            this.createSheetConfig('Finanzas', sheet3Data, {
                autoFit: true,
                headerRow: true,
                headerStyle: true
            })
        ];
    },

    /**
     * Test objectsToArrays function
     * @returns {Object} Test results
     */
    testObjectsToArrays() {
        const testData = [
            { id: 1, nombre: 'Producto A', precio: 25.50 },
            { id: 2, nombre: 'Producto B', categoria: 'Electrónicos', precio: 30.75 },
            { id: 3, nombre: 'Producto C', precio: 15.99, stock: 150 }
        ];

        const result1 = this.objectsToArrays(testData, null, { includeHeaders: true });
        const result2 = this.objectsToArrays(testData,
            [['ID', 'id'], ['Nombre', 'nombre'], ['Precio', 'precio'], ['Categoría', 'categoria'], ['Stock', 'stock']],
            { includeHeaders: true, fillMissing: 'N/A' }
        );

        return {
            simple: {
                headers: result1[0],
                rows: result1.slice(1),
                totalRows: result1.length - 1
            },
            withCustomHeaders: {
                headers: result2[0],
                rows: result2.slice(1),
                totalRows: result2.length - 1
            },
            sampleData: testData
        };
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