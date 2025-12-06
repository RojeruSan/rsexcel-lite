import resolve from '@rollup/plugin-node-resolve';
import commonjs from '@rollup/plugin-commonjs';
import terser from '@rollup/plugin-terser';

const isStandalone = process.env.BUILD === 'standalone';
const isWithDeps = process.env.BUILD === 'withdeps';

// Banner con licencias
const banner = `/*!
 * RsExcelLite v1.0.0 - Complete standalone Excel export library
 * Copyright (c) 2024 Rogelio Urieta Camacho (RojeruSan)
 * MIT License
 * 
 * Includes JSZip v3.10.1
 * Copyright (c) 2009-2016 Stuart Knightley, David Duponchel, Franz Buchinger, António Afonso
 * MIT License / GPLv3
 * 
 * GitHub: https://github.com/RojeruSan/rsexcel-lite
 */`;

// Configuración base
const baseConfig = {
    input: 'src/index.js',
    plugins: [
        resolve(),
        commonjs(),
        terser({
            format: {
                comments: false,
                preamble: banner
            }
        })
    ]
};

// Configuración standalone (JSZip incluido)
const standaloneConfig = {
    ...baseConfig,
    output: [
        {
            file: 'dist/rs-excel-lite.standalone.min.js',
            format: 'umd',
            name: 'RsExcelLite',
            sourcemap: false,
            globals: {},
            banner: banner
        }
    ]
};

// Configuración con dependencias (JSZip como externo)
const withDepsConfig = {
    ...baseConfig,
    output: [
        {
            file: 'dist/rs-excel-lite.min.js',
            format: 'umd',
            name: 'RsExcelLite',
            sourcemap: false,
            globals: {
                'jszip': 'JSZip'
            },
            banner: `/*!
 * RsExcelLite v1.0.0 - Excel export library
 * Copyright (c) 2025 Rogelio Urieta Camacho (RojeruSan)
 * MIT License
 * 
 * Requires JSZip v3.10.1 or later
 * GitHub: https://github.com/RojeruSan/rsexcel-lite
 */`
        },
        {
            file: 'dist/index.esm.js',
            format: 'es',
            sourcemap: false,
            banner: `/*!
 * RsExcelLite v1.0.0 - Excel export library (ES Module)
 * Copyright (c) 2025 Rogelio Urieta Camacho (RojeruSan)
 * MIT License
 * 
 * Requires JSZip v3.10.1 or later
 * GitHub: https://github.com/RojeruSan/rsexcel-lite
 */`
        },
        {
            file: 'dist/index.cjs.js',
            format: 'cjs',
            sourcemap: false,
            banner: `/*!
 * RsExcelLite v1.0.0 - Excel export library (CommonJS)
 * Copyright (c) 2025 Rogelio Urieta Camacho (RojeruSan)
 * MIT License
 * 
 * Requires JSZip v3.10.1 or later
 * GitHub: https://github.com/RojeruSan/rsexcel-lite
 */`
        },
        {
            file: 'dist/index.umd.js',
            format: 'umd',
            name: 'RsExcelLite',
            sourcemap: false,
            globals: {
                'jszip': 'JSZip'
            },
            banner: `/*!
 * RsExcelLite v1.0.0 - Excel export library (UMD)
 * Copyright (c) 2025 Rogelio Urieta Camacho (RojeruSan)
 * MIT License
 * 
 * Requires JSZip v3.10.1 or later
 * GitHub: https://github.com/RojeruSan/rsexcel-lite
 */`
        }
    ],
    external: ['jszip']
};

// Configuración por defecto: standalone
export default isWithDeps ? withDepsConfig : standaloneConfig;