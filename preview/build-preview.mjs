// Baut preview/index.html: Webpart-UI mit Testdaten (ohne SharePoint). Aufruf: node preview/build-preview.mjs
import * as esbuild from 'esbuild';
import * as sass from 'sass-embedded';
import { writeFileSync } from 'fs';
import { dirname, resolve } from 'path';
import { fileURLToPath } from 'url';
const here = dirname(fileURLToPath(import.meta.url));
const mocks = { DataverseService: 'DataverseService.ts', PowerPlatformService: 'PowerPlatformService.ts', LogService: 'LogService.ts', MoveService: 'MoveService.ts' };
const plugin = {
  name: 'spfx-preview',
  setup(build) {
    build.onResolve({ filter: /^@microsoft\/sp-http$/ }, () => ({ path: resolve(here, 'mock/sp-http.ts') }));
    build.onResolve({ filter: /^@microsoft\/sp-property-pane$/ }, () => ({ path: resolve(here, 'mock/sp-property-pane.ts') }));
    build.onResolve({ filter: /(^|\/)(DataverseService|PowerPlatformService|LogService|MoveService)$/ }, a => {
      const name = a.path.split('/').pop();
      return { path: resolve(here, 'mock', mocks[name]) };
    });
    build.onLoad({ filter: /\.module\.scss$/ }, async a => {
      const css = (await sass.compileAsync(a.path, { loadPaths: [resolve(here, '../node_modules')],
        importers: [{ findFileUrl: u => u.startsWith('~') ? new URL('file://' + resolve(here, '../node_modules', u.slice(1))) : null }] })).css
        .replace(/"\[theme:[^,]+, default: ([^\]]+)\]"/g, '$1')
        .replace(/:global\(([^)]+)\)/g, '$1');
      const classes = [...new Set([...css.matchAll(/\.([a-zA-Z][\w-]*)/g)].map(m => m[1]))];
      return { contents: `const s=document.createElement('style');s.textContent=${JSON.stringify(css)};document.head.appendChild(s);export default ${JSON.stringify(Object.fromEntries(classes.map(c => [c, c])))};`, loader: 'js' };
    });
  }
};
const r = await esbuild.build({ entryPoints: [resolve(here, 'preview-entry.tsx')], bundle: true, minify: process.env.PREVIEW_DEBUG ? false : true, write: false, format: 'iife',
  plugins: [plugin], define: { 'process.env.NODE_ENV': '"production"' }, target: 'es2019', logLevel: 'warning' });
const js = r.outputFiles[0].text.replace(/<\/script/g, '<\\/script');
writeFileSync(resolve(here, 'index.html'), `<!doctype html><html lang="de"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>Power Platform Transfer – Vorschau</title>
<style>body{margin:0;background:#fff;font-family:"Segoe UI",Arial,sans-serif}#wrap{max-width:1280px;margin:0 auto;padding:0;background:#f5f5f5;min-height:100vh}.note{background:#111b42;color:#fff;padding:8px 20px;font-size:13px}</style></head>
<body><div id="wrap"><div class="note">Vorschau mit Testdaten (600 Environments simuliert) – keine echten Aufrufe. Tipp: Quelle „PPLF Entwicklung“, Solution „Urlaubsantrag“, Ziel „PPLF Produktion“.</div><div id="root"></div></div><script>${js}</script></body></html>`);
console.log('preview/index.html geschrieben', Math.round(js.length / 1024), 'KB');
