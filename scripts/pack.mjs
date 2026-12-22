import { build } from 'vite';
import vue from '@vitejs/plugin-vue';
import { execFileSync } from 'node:child_process';
import { mkdir, cp, writeFile, readFile } from 'node:fs/promises';
import { resolve } from 'node:path';

const { dependencies, version } = JSON.parse(await readFile('package.json', 'utf8'));
delete dependencies.vue;
const destination = resolve('releases');
await mkdir(destination, { recursive: true });
for (const kind of ['toolbar', 'editor']) {
  const light = kind === 'toolbar';
  const outDir = resolve('.lib', kind);
  const deps = light ? { 'lucide-vue-next': dependencies['lucide-vue-next'] } : dependencies;
  const names = ['vue', ...Object.keys(deps)];
  await build({
    configFile: false,
    plugins: [vue()],
    build: {
      outDir,
      emptyOutDir: true,
      lib: {
        entry: light ? 'src/toolbar/index.ts' : 'src/office.ts',
        formats: ['es'], fileName: () => 'index.js', cssFileName: 'style'
      },
      rolldownOptions: {
        external: id => !/\.css|\/styles$/.test(id) &&
          names.some(name => id === name || id.startsWith(name + '/'))
      }
    }
  });
  const types = light ? './types/toolbar/index.d.ts' : './types/office.d.ts';
  const dir = light ? 'types/toolbar' : 'types';
  await cp('.lib/' + dir, outDir + '/' + dir, { recursive: true });
  if (!light) await cp('docs/toolbar.md', outDir + '/toolbar.md');
  await cp('LICENSE', outDir + '/LICENSE');
  const manifest = {
    license: 'SEE LICENSE IN LICENSE',
    name: 'office-web-' + kind, version, type: 'module', types, main: './index.js',
    sideEffects: ['**/*.css'], peerDependencies: { vue: '^3.5.0' }, dependencies: deps,
    exports: { '.': { types, import: './index.js' }, './style.css': './style.css' },
    private: true
  };
  await writeFile(outDir + '/package.json', JSON.stringify(manifest, null, 2) + '\n');
  await cp('docs/' + kind + '.md', outDir + '/README.md');
  execFileSync('npm', ['pack', '--ignore-scripts', '--pack-destination', destination, '--silent'], { cwd: outDir, stdio: 'inherit' });
}
