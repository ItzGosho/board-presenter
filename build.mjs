// Bundles src/ and the PowerPoint library into app/, which GitHub Pages serves as is.
import { build } from 'esbuild';
import { createHash } from 'node:crypto';
import { copyFile, cp, mkdir, readFile, rm, writeFile } from 'node:fs/promises';

const lib = 'node_modules/@extend-ai/react-pptx';
await rm('app', { recursive: true, force: true });
await mkdir('app', { recursive: true });

const common = { bundle: true, minify: true, target: 'chrome80', legalComments: 'none', logLevel: 'info' };

// Older board browsers have no module workers, so the parser is bundled as a classic worker script.
await build({
  ...common,
  entryPoints: { parser: 'src/worker.js' },
  outdir: 'app',
  format: 'iife',
  ignoreAnnotations: true, // the library marks its worker side-effect free, which would drop it
  define: { 'import.meta.url': 'self.location.href' },
});

await build({
  ...common,
  entryPoints: { main: 'src/main.js' },
  outdir: 'app',
  format: 'esm',
  splitting: true,
  chunkNames: 'chunk-[hash]',
  plugins: [{
    name: 'classic-worker',
    setup(b) {
      b.onLoad({ filter: /react-pptx[\\/]dist[\\/]chunk-.*\.js$/ }, async ({ path }) => {
        const code = await readFile(path, 'utf8');
        let patched = code.replace(
          /new Worker\(new URL\("\.\/native-parser-worker\.js", import\.meta\.url\), \{\s*type: "module",/,
          'new Worker(new URL("app/parser.js", document.baseURI), {',
        );
        if (patched === code && code.includes('new Worker(')) throw new Error('Worker patch no longer matches ' + path);
        // The library discards the parser's own error. Keep it so the error screen can show it.
        const swallowed = /if \(failure\) throw failure;(\s*)return null;/;
        if (code.includes('new Worker(')) {
          if (!swallowed.test(patched)) throw new Error('Error patch no longer matches ' + path);
          patched = patched.replace(swallowed, 'if (failure) throw failure;$1window.presenterCause = error;$1return null;');
        }
        return { contents: patched, loader: 'js' };
      });
    },
  }],
});

await copyFile(`${lib}/dist/pptx_wasm_bg.wasm`, 'app/pptx.wasm');
await copyFile(`${lib}/LICENSE`, 'app/LICENSE-react-pptx.txt');
await cp(`${lib}/THIRD_PARTY_LICENSES`, 'app/third-party-licenses', { recursive: true });

// Stamp the file links so browsers fetch the new version instead of a saved old one.
let html = await readFile('index.html', 'utf8');
for (const file of ['app/main.js', 'app/main.css']) {
  const hash = createHash('sha256').update(await readFile(file)).digest('hex').slice(0, 8);
  html = html.replace(new RegExp(`"${file}(\\?v=\\w+)?"`), `"${file}?v=${hash}"`);
}
await writeFile('index.html', html);
