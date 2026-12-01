import { context } from 'esbuild';
import { rm } from 'node:fs/promises';
import { createRequire } from 'node:module';

const require = createRequire(import.meta.url);
const watchMode = process.argv.includes('--watch');
const production = !watchMode;

await rm('dist', { recursive: true, force: true });

// Watch mode reports through a plugin so the "ShowDocx: Watch" task's
// problemMatcher (.vscode/tasks.json) sees every rebuild start and finish and
// can map errors to files. The one-shot build keeps esbuild's own output.
const watchReporter = {
  name: 'watch-reporter',
  setup(build) {
    build.onStart(() => console.log('[watch] build started'));
    build.onEnd((result) => {
      for (const { text, location } of result.errors) {
        console.error(`✘ [ERROR] ${text}`);
        if (location) {
          console.error(`    ${location.file}:${location.line}:${location.column}:`);
        }
      }
      console.log('[watch] build finished');
    });
  },
};

// Keeps mammoth and its parser dependencies out of the startup bundle so
// activation and Visual-mode rendering never read or parse them from disk.
const externalizeMammoth = {
  name: 'externalize-mammoth',
  setup(build) {
    build.onResolve({ filter: /^mammoth$/ }, () => ({
      path: './mammoth.js',
      external: true,
    }));
  },
};

const shared = {
  bundle: true,
  logLevel: watchMode ? 'silent' : 'info',
  minify: production,
  sourcemap: watchMode,
  plugins: watchMode ? [watchReporter] : [],
};

const extensionContext = await context({
  ...shared,
  plugins: [...shared.plugins, externalizeMammoth],
  entryPoints: ['src/extension.ts'],
  outfile: 'dist/extension.js',
  platform: 'node',
  format: 'cjs',
  target: 'node18',
  supported: { 'dynamic-import': false },
  external: ['vscode'],
});

const mammothContext = await context({
  ...shared,
  plugins: [],
  entryPoints: [require.resolve('mammoth')],
  outfile: 'dist/mammoth.js',
  platform: 'node',
  format: 'cjs',
  target: 'node18',
});

const webviewContext = await context({
  ...shared,
  entryPoints: ['webview-src/main.ts'],
  outfile: 'dist/webview/main.js',
  platform: 'browser',
  format: 'iife',
  target: 'chrome114',
  assetNames: 'assets/[name]-[hash]',
  loader: {
    '.ttf': 'file',
  },
  define: {
    'process.env.NODE_ENV': JSON.stringify(production ? 'production' : 'development'),
  },
});

if (watchMode) {
  await mammothContext.rebuild();
  await mammothContext.dispose();
  await Promise.all([extensionContext.watch(), webviewContext.watch()]);
  console.log('Watching extension and webview sources...');
} else {
  await Promise.all([extensionContext.rebuild(), mammothContext.rebuild(), webviewContext.rebuild()]);
  await Promise.all([extensionContext.dispose(), mammothContext.dispose(), webviewContext.dispose()]);
}
