# RsExcelLite v1.0.1

[![npm version](https://badge.fury.io/js/rs-excel-lite.svg)](https://badge.fury.io/js/rs-excel-lite)
[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](https://opensource.org/licenses/MIT)
[![Standalone](https://img.shields.io/badge/Standalone-Yes-green.svg)](https://github.com/RojeruSan/rs-excel-lite)

**Complete standalone Excel export library for browser with JSZip included.**

## ✨ Características

- ✅ **Completamente standalone** - JSZip incluido (~60KB minificado)
- ✅ **Cero configuración** - Solo incluye y usa
- ✅ **Ajuste automático de columnas** - Ancho inteligente de columnas
- ✅ **Auto-filtros** - Filtros con una sola opción
- ✅ **Protección de hojas** - Protección opcional con contraseña
- ✅ **Soporte para fechas** - Formato automático de fechas
- ✅ **Tipos de datos múltiples** - Texto, números, fechas, booleanos
- ✅ **Ligero y rápido** - Solo lo necesario para exportar Excel
- ✅ **Solo navegador** - No requiere Node.js

## 📦 Instalación

### NPM
```bash
npm install rs-excel-lite
```
### CDN (Recomendado)
<!-- Versión standalone completa -->
```html
<!-- Versión standalone completa (JSZip incluido) -->
<script src="https://cdn.jsdelivr.net/npm/rs-excel-lite@1.0.1/dist/rs-excel-lite.standalone.min.js"></script>
```

### Descarga directa
<a href="https://cdn.jsdelivr.net/npm/rs-excel-lite@1.0.1/dist/rs-excel-lite.standalone.min.js" target="_blank" rel="noreferrer"><span>rs-excel-lite.standalone.min.js</span></a>

## 🚀 Uso en 30 segundos
```html
<!DOCTYPE html>
<html>
<head>
    <title>Exportar Excel</title>
    <!-- Solo esta línea es necesaria -->
    <script src="https://cdn.jsdelivr.net/npm/rs-excel-lite@1.0.1/dist/rs-excel-lite.standalone.min.js"></script>
</head>
<body>
<button onclick="exportarExcel()">Exportar a Excel</button>

<script>
    function exportarExcel() {
        const datos = [
            ['Nombre', 'Edad', 'Email', 'Fecha de registro'],
            ['Juan Pérez', 30, 'juan@email.com', new Date('2024-01-15')],
            ['María López', 25, 'maria@email.com', new Date()],
            ['Carlos Ruiz', 35, 'carlos@email.com', new Date('2024-02-20')]
        ];

        // ¡Así de simple!
        RsExcelLite.exportToExcel(datos, 'empleados.xlsx');
    }
</script>
</body>
</html>
```

## 📖 API Completa
### Método principal
```javascript
/**
 * Exportar datos a archivo Excel
 * @param {Array<Array>} aoa - Array bidimensional con los datos
 * @param {string} [filename='export.xlsx'] - Nombre del archivo
 * @param {string} [sheetName='Sheet1'] - Nombre de la hoja
 * @param {Object} [options={}] - Opciones de exportación
 * @returns {Promise<void>}
 */
RsExcelLite.exportToExcel(datos, nombreArchivo, nombreHoja, opciones);
```
### Opciones disponibles

Opción	Tipo	Default	Descripción
autoFit	boolean	false	Ajustar automáticamente el ancho de columnas
enableFilters	boolean	false	Habilitar autofiltros
protectSheet	boolean	false	Proteger la hoja de cálculo
protectPassword	string	''	Contraseña para protección
dateFormat	string	'yyyy-mm-dd'	Formato de fechas

### Métodos auxiliares
```javascript
// Convertir índice a letra de columna
RsExcelLite.getColumnLetter(0);      // 'A'
RsExcelLite.getColumnLetter(25);     // 'Z'
RsExcelLite.getColumnLetter(26);     // 'AA'

// Calcular anchos de columnas
const anchos = RsExcelLite.getColumnWidths(datos);

// Escapar XML
const textoEscapado = RsExcelLite.escapeXml('Texto & especial');
```
## 📊 Ejemplos prácticos
### Ejemplo 1: Exportar tabla HTML
```javascript
function exportarTablaHTML(idTabla, nombreArchivo) {
    const tabla = document.getElementById(idTabla);
    const datos = [];
    
    // Encabezados
    const encabezados = [];
    tabla.querySelectorAll('th').forEach(th => {
        encabezados.push(th.textContent);
    });
    datos.push(encabezados);
    
    // Filas
    tabla.querySelectorAll('tbody tr').forEach(tr => {
        const fila = [];
        tr.querySelectorAll('td').forEach(td => {
            fila.push(td.textContent);
        });
        datos.push(fila);
    });
    
    RsExcelLite.exportToExcel(datos, nombreArchivo, 'Datos', {
        autoFit: true,
        enableFilters: true
    });
}
```
### Ejemplo 2: Datos con tipos mixtos
```javascript
const datosMixtos = [
    ['Producto', 'Cantidad', 'Precio', 'En stock', 'Fecha'],
    ['Laptop', 5, 1200.50, true, new Date('2024-01-15')],
    ['Mouse', 150, 25.99, true, new Date('2024-02-01')],
    ['Teclado', 0, 45.00, false, new Date('2024-03-10')]
];

RsExcelLite.exportToExcel(datosMixtos, 'inventario.xlsx', 'Inventario', {
    autoFit: true,
    enableFilters: true,
    dateFormat: 'dd/mm/yyyy'
});
```

### Ejemplo 3: Hoja protegida
```javascript
const datosConfidenciales = [
    ['ID', 'Nombre', 'Salario'],
    [1, 'Ana García', 45000],
    [2, 'Luis Martínez', 52000],
    [3, 'Sofía Rodríguez', 38000]
];

RsExcelLite.exportToExcel(datosConfidenciales, 'nomina.xlsx', 'Nómina', {
    protectSheet: true,
    protectPassword: 'clave123',
    autoFit: true
});
```

## 🔧 Builds disponibles

Archivo	Tamaño	Descripción	Uso recomendado
rs-excel-lite.standalone.min.js	~60KB	Todo incluido (JSZip + RsExcelLite)	Navegador (CDN)
rs-excel-lite.min.js	~15KB	Solo RsExcelLite	Si ya tienes JSZip
index.esm.js	~15KB	Módulo ES	Webpack/Rollup
index.cjs.js	~15KB	CommonJS	Node.js (con jsdom)

## 🌐 Compatibilidad
* Chrome 60+
* Firefox 55+
* Safari 10.1+
* Edge 79+
* iOS Safari 10.3+
* Android Chrome 60+

## 📄 Licencias
### RsExcelLite - MIT License
```text
Copyright (c) 2025 Rogelio Urieta Camacho (RojeruSan)

MIT License - Ver archivo LICENSE
```
### JSZip - MIT/GPLv3 License
```text
Copyright (c) 2009-2016 Stuart Knightley, David Duponchel, Franz Buchinger, António Afonso

Dual licensed under MIT or GPLv3 - Ver archivo LICENSE-JSZIP.md
```

## 🤝 Contribuir
* Haz fork del repositorio
* Crea una rama: git checkout -b feature/nueva-funcion
* Haz commit: git commit -am 'Añade nueva función'
* Push: git push origin feature/nueva-funcion
* Abre un Pull Request

### Hecho con ❤️ por RojeruSan

## ❤️ Donaciones
[![Donar](https://img.shields.io/badge/Donar-PayPal-00457C?logo=paypal&style=for-the-badge)](https://www.paypal.com/donate/?cmd=_s-xclick&hosted_button_id=JLWEAETTE3H28&ssrt=1764941769118)