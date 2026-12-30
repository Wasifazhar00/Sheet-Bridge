import tailwindcss from '@tailwindcss/vite';
import react from '@vitejs/plugin-react';
import fs from 'fs';
import path from 'path';
import {defineConfig} from 'vite';
import {VitePWA} from 'vite-plugin-pwa';

export default defineConfig(() => {
  const isElectron = process.env.ELECTRON_BUILD === 'true';
  let appVersion = '2.1.1';
  try {
    const pkg = JSON.parse(fs.readFileSync(path.resolve(import.meta.dirname, 'package.json'), 'utf8'));
    if (pkg && typeof pkg.version === 'string') appVersion = pkg.version;
  } catch {
    // Fallback to default version
  }
  return {
    base: isElectron ? './' : '/',
    define: {
      __APP_VERSION__: JSON.stringify(appVersion),
    },
    plugins: [
      react(),
      tailwindcss(),
      VitePWA({
        disable: isElectron,
        registerType: 'autoUpdate',
        includeAssets: [
          'icon.svg',
          'apple-touch-icon.png',
          'pwa-192x192.png',
          'pwa-512x512.png',
          'pwa-maskable-512x512.png',
          'pdf.worker.min.mjs',
          'ai-pack/semantic-brain-v1.json',
        ],
        manifest: {
          id: '/',
          name: 'SheetBridge',
          short_name: 'SheetBridge',
          description:
            'Offline-first portable PDF text extractor that maps fields from flat PDFs straight into Excel master sheets.',
          theme_color: '#106C43',
          background_color: '#F6F7F9',
          display: 'standalone',
          start_url: '/',
          scope: '/',
          icons: [
            {
              src: '/pwa-192x192.png',
              sizes: '192x192',
              type: 'image/png',
              purpose: 'any',
            },
            {
              src: '/pwa-512x512.png',
              sizes: '512x512',
              type: 'image/png',
              purpose: 'any',
            },
            {
              src: '/pwa-maskable-512x512.png',
              sizes: '512x512',
              type: 'image/png',
              purpose: 'maskable',
            },
          ],
        },
        workbox: {
          globPatterns: ['**/*.{js,mjs,css,html,ico,png,svg,woff,woff2,gz}'],
          maximumFileSizeToCacheInBytes: 6 * 1024 * 1024,
          navigateFallbackDenylist: [/^\/api\//],
        },
        devOptions: {
          enabled: !isElectron,
          type: 'module',
        },
      }),
      // Copies src/assets into dist/ so root-relative URLs like
      // "/src/assets/images/..." (e.g. generate_image output) still resolve
      // in production builds. Do not remove.
      {
        name: 'copy-unbundled-src-assets',
        apply: 'build',
        closeBundle(error?: Error): void {
          if (error) {
            return;
          }
          const distDir = path.resolve(import.meta.dirname, 'dist');
          const srcAssets = path.resolve(import.meta.dirname, 'src/assets');
          const distAssets = path.resolve(distDir, 'src/assets');
          if (fs.existsSync(distDir) && fs.existsSync(srcAssets)) {
            fs.cpSync(srcAssets, distAssets, {recursive: true, force: true});
          }
          // Ensure chat screenshot attachments never ship inside dist/ or portable .exe packages
          const distChatAssets = path.resolve(distDir, 'assets/aistudio');
          if (fs.existsSync(distChatAssets)) {
            fs.rmSync(distChatAssets, {recursive: true, force: true});
          }
        },
      },
      // Always ship Mozilla's compatible legacy PDF.js worker (with ES2024/ES2025 shims) so older Edge/Chrome/Electron never fail with "a.toHex is not a function"
      {
        name: 'sync-pdfjs-legacy-worker',
        buildStart(): void {
          const rootDir = process.cwd();
          const legacySrc = path.join(rootDir, 'node_modules/pdfjs-dist/legacy/build/pdf.worker.min.mjs');
          const pubDest = path.join(rootDir, 'public/pdf.worker.min.mjs');
          if (fs.existsSync(legacySrc)) {
            const banner = `/*sb-pdfjs-compat-v1*/if(typeof Promise.withResolvers!=="function"){Promise.withResolvers=function(){let r,j;return{promise:new Promise((a,b)=>{r=a;j=b}),resolve:r,reject:j}};}if(typeof Uint8Array.prototype.toHex!=="function"){const h=Array.from({length:256},(_,i)=>i.toString(16).padStart(2,"0"));Object.defineProperty(Uint8Array.prototype,"toHex",{value:function(){let s="";for(let i=0;i<this.length;i++)s+=h[this[i]];return s},configurable:true,writable:true});}\n`;
            const body = fs.readFileSync(legacySrc, 'utf8');
            const out = banner + body;
            const prev = fs.existsSync(pubDest) ? fs.readFileSync(pubDest, 'utf8') : '';
            if (prev !== out) {
              fs.mkdirSync(path.dirname(pubDest), {recursive: true});
              fs.writeFileSync(pubDest, out, 'utf8');
            }
          }
        },
        closeBundle(error?: Error): void {
          if (error) return;
          const rootDir = process.cwd();
          const pubSrc = path.join(rootDir, 'public/pdf.worker.min.mjs');
          const distDest = path.join(rootDir, 'dist/pdf.worker.min.mjs');
          if (fs.existsSync(pubSrc) && fs.existsSync(path.dirname(distDest))) {
            fs.copyFileSync(pubSrc, distDest);
          }
        },
      },
      // Serves & bundles lightweight offline OCR worker, LSTM WASM cores, and EN+UR traineddata locally
      {
        name: 'bundle-offline-ocr',
        configureServer(server) {
          server.middlewares.use('/ocr', (req, res, next) => {
            const urlPath = (req.url || '').split('?')[0];
            const rootDir = process.cwd();
            const map: Record<string, { file: string; type: string }> = {
              '/worker.min.js': {
                file: path.join(rootDir, 'node_modules/tesseract.js/dist/worker.min.js'),
                type: 'application/javascript; charset=utf-8',
              },
              '/tesseract-core-lstm.wasm.js': {
                file: path.join(rootDir, 'node_modules/tesseract.js-core/tesseract-core-lstm.wasm.js'),
                type: 'application/javascript; charset=utf-8',
              },
              '/tesseract-core-simd-lstm.wasm.js': {
                file: path.join(rootDir, 'node_modules/tesseract.js-core/tesseract-core-simd-lstm.wasm.js'),
                type: 'application/javascript; charset=utf-8',
              },
              '/tesseract-core-relaxedsimd-lstm.wasm.js': {
                file: path.join(rootDir, 'node_modules/tesseract.js-core/tesseract-core-relaxedsimd-lstm.wasm.js'),
                type: 'application/javascript; charset=utf-8',
              },
              '/lang/eng.traineddata.gz': {
                file: path.join(rootDir, 'node_modules/@tesseract.js-data/eng/4.0.0_best_int/eng.traineddata.gz'),
                type: 'application/octet-stream',
              },
              '/lang/urd.traineddata.gz': {
                file: path.join(rootDir, 'node_modules/@tesseract.js-data/urd/4.0.0_best_int/urd.traineddata.gz'),
                type: 'application/octet-stream',
              },
            };
            const hit = map[urlPath];
            if (!hit || !fs.existsSync(hit.file)) {
              next();
              return;
            }
            res.setHeader('Content-Type', hit.type);
            res.setHeader('Cache-Control', 'public, max-age=86400');
            fs.createReadStream(hit.file).pipe(res);
          });
        },
        closeBundle(error?: Error): void {
          if (error) return;
          const rootDir = process.cwd();
          const ocrDir = path.resolve(rootDir, 'dist/ocr');
          const langDir = path.resolve(ocrDir, 'lang');
          fs.mkdirSync(langDir, {recursive: true});
          const copies: [string, string][] = [
            [path.join(rootDir, 'node_modules/tesseract.js/dist/worker.min.js'), path.join(ocrDir, 'worker.min.js')],
            [path.join(rootDir, 'node_modules/tesseract.js-core/tesseract-core-lstm.wasm.js'), path.join(ocrDir, 'tesseract-core-lstm.wasm.js')],
            [path.join(rootDir, 'node_modules/tesseract.js-core/tesseract-core-simd-lstm.wasm.js'), path.join(ocrDir, 'tesseract-core-simd-lstm.wasm.js')],
            [path.join(rootDir, 'node_modules/tesseract.js-core/tesseract-core-relaxedsimd-lstm.wasm.js'), path.join(ocrDir, 'tesseract-core-relaxedsimd-lstm.wasm.js')],
            [path.join(rootDir, 'node_modules/@tesseract.js-data/eng/4.0.0_best_int/eng.traineddata.gz'), path.join(langDir, 'eng.traineddata.gz')],
            [path.join(rootDir, 'node_modules/@tesseract.js-data/urd/4.0.0_best_int/urd.traineddata.gz'), path.join(langDir, 'urd.traineddata.gz')],
          ];
          for (const [src, dest] of copies) {
            if (fs.existsSync(src)) {
              fs.copyFileSync(src, dest);
            }
          }
        },
      },
    ],
    build: {
      target: 'es2022',
      chunkSizeWarningLimit: 1200,
      rollupOptions: {
        output: {
          manualChunks(id: string) {
            if (!id.includes('node_modules')) return undefined;
            if (id.includes('pdfjs-dist')) return 'vendor-pdfjs';
            if (id.includes('tesseract.js')) return 'vendor-ocr';
            if (id.includes('xlsx')) return 'vendor-xlsx';
            if (id.includes('jszip')) return 'vendor-jszip';
            if (id.includes('lucide-react')) return 'vendor-icons';
            if (id.includes('react-dom') || id.includes('/react/')) return 'vendor-react';
            return undefined;
          },
        },
      },
    },
    // Pre-bundle pre-installed React hook libraries at boot so lazy discovery
    // with HMR disabled cannot split React across mismatched .vite/deps hashes.
    optimizeDeps: {
      include: ['react', 'react-dom', 'react-dom/client', 'lucide-react'],
    },
    resolve: {
      dedupe: ['react', 'react-dom'],
      alias: {
        '@': path.resolve(import.meta.dirname, '.'),
      },
    },
    server: {
      // HMR is disabled in AI Studio via DISABLE_HMR env var.
      // Do not modify—file watching is disabled to prevent flickering during agent edits.
      hmr: process.env.DISABLE_HMR !== 'true',
      // Disable file watching when DISABLE_HMR is true to save CPU during agent edits.
      watch: process.env.DISABLE_HMR === 'true' ? null : {},
    },
  };
});
