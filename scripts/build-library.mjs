import { build } from 'vite';
import { mkdir, readFile, writeFile } from 'node:fs/promises';
import { createRequire } from 'node:module';
import { dirname, join } from 'node:path';
import ts from 'typescript';

const require = createRequire(import.meta.url);
const read = path => readFile(path, 'utf8');
const html = await read('index.html');
const shell = html.slice(html.indexOf('<head>'), html.lastIndexOf('</body>') + 7)
  .replace(/<link rel="icon"[^>]*>/, '')
  .replace(/<script type="module"[^>]*><\/script>/, '');

// Bundle lazy imports into the iframe runtime so the embedding app needs no asset URLs.
const result = await build({
  configFile: false,
  publicDir: false,
  build: {
    target: 'es2022',
    write: false,
    lib: { entry: 'src/main.ts', formats: ['iife'], name: 'OwlSlide' },
    rollupOptions: { output: { inlineDynamicImports: true } },
  },
});
const output = [result].flat().flatMap(build => build.output);
const runtime = output.filter(item => item.type === 'chunk');
const styles = output.filter(item => item.fileName.endsWith('.css'));
if (runtime.length !== 1 || styles.length !== 1 || shell.includes('<script')) {
  throw new Error('Unexpected Slide bundle layout.');
}

const assets = {
  SLIDE_SHELL: shell,
  SLIDE_CSS: styles[0].source,
  SLIDE_RUNTIME: runtime[0].code,
  SLIDE_BLANK: (await readFile('public/blank.pptx')).toString('base64'),
};
const declarations = Object.entries(assets).map(([name, value]) => 'const ' + name + ' = ' + JSON.stringify(value) + ';');
const wrapper = ts.transpileModule(await read('src/library.ts'), {
  compilerOptions: { target: ts.ScriptTarget.ES2022, module: ts.ModuleKind.ESNext },
});
await mkdir('dist-lib', { recursive: true });
await writeFile('dist-lib/index.js', declarations.join('\n') + '\n' + wrapper.outputText);

const notices = [await read('public/owloffice-word-metafile-license.txt')];
for (const [name, license] of Object.entries({
  jszip: 'LICENSE.markdown', pako: 'LICENSE', lie: 'license.md', immediate: 'LICENSE.txt',
})) {
  const dir = dirname(require.resolve(name + '/package.json'));
  const notice = await read(join(dir, license));
  notices.push(name + '\n' + (name === 'jszip' ? notice.split('\nGPL version 3')[0] : notice));
}
await writeFile('dist-lib/NOTICE.txt', notices.join('\n\n'));
