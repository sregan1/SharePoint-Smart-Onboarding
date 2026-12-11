'use strict';
/**
 * Test runner.  Compiles the sources and tests with the TypeScript compiler (no type check — the
 * gulp build does that), then runs them with Node's built-in test runner.
 *
 *   npm test                 run everything
 *   npm test -- <pattern>    run test files whose name contains <pattern>
 */
const fs = require('fs');
const path = require('path');
const { spawnSync } = require('child_process');
const ts = require('typescript');

const root = path.resolve(__dirname, '..');
const outDir = path.join(root, 'temp', 'tests-build');
const sources = [path.join(root, 'src', 'webparts', 'smartOnboarding'), path.join(root, 'tests')];

function walk(dir, files) {
  for (const name of fs.readdirSync(dir)) {
    const full = path.join(dir, name);
    const stat = fs.statSync(full);
    if (stat.isDirectory()) {
      if (name === 'stubs' || name === 'loc') continue;
      walk(full, files);
    } else if (/\.tsx?$/.test(name) && !/\.d\.ts$/.test(name)) {
      files.push(full);
    }
  }
  return files;
}

fs.rmSync(outDir, { recursive: true, force: true });
let count = 0;
for (const dir of sources) {
  for (const file of walk(dir, [])) {
    const rel = path.relative(root, file);
    const result = ts.transpileModule(fs.readFileSync(file, 'utf8'), {
      fileName: file,
      reportDiagnostics: true,
      compilerOptions: {
        module: ts.ModuleKind.CommonJS,
        target: ts.ScriptTarget.ES2019,
        jsx: ts.JsxEmit.React,
        esModuleInterop: true,
        sourceMap: false,
      },
    });
    if (result.diagnostics && result.diagnostics.length) {
      for (const d of result.diagnostics) console.error(ts.flattenDiagnosticMessageText(d.messageText, '\n'));
      process.exit(1);
    }
    const target = path.join(outDir, rel.replace(/\.tsx?$/, '.js'));
    fs.mkdirSync(path.dirname(target), { recursive: true });
    fs.writeFileSync(target, result.outputText);
    count++;
  }
}
console.log(`Compiled ${count} files.`);

const pattern = process.argv[2] || '';
const testFiles = walk(path.join(root, 'tests'), [])
  .filter((f) => /\.test\.tsx?$/.test(f) && f.indexOf(pattern) >= 0)
  .map((f) => path.join(outDir, path.relative(root, f).replace(/\.tsx?$/, '.js')));

if (testFiles.length === 0) {
  console.error('No test files matched.');
  process.exit(1);
}

const result = spawnSync(process.execPath, ['--require', path.join(root, 'tests', 'setup.js'), '--test', '--test-reporter=spec', ...testFiles], {
  stdio: 'inherit',
  cwd: root,
  env: Object.assign({}, process.env, { ONB_BUILD: outDir }),
});
process.exit(result.status === null ? 1 : result.status);
