import { build } from 'esbuild';
import fs from 'node:fs/promises';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const ROOT = path.resolve(__dirname, '..');
const DIST = path.join(ROOT, 'dist');

async function run() {
  await fs.mkdir(DIST, { recursive: true });

  // 1. Build office-bundle.js (for Obsidian Prism omni-viewer mode)
  await build({
    entryPoints: [path.join(ROOT, 'src', 'office-bundle-entry.js')],
    bundle: true,
    minify: true,
    format: 'iife',
    platform: 'browser',
    target: ['chrome120'],
    outfile: path.join(DIST, 'office-bundle.js'),
  });

  // 2. Build standalone MCP App singlefile HTML (dist/app.html)
  const uiRes = await build({
    entryPoints: [path.join(ROOT, 'src', 'mcp-ui.js')],
    bundle: true,
    minify: true,
    format: 'esm',
    platform: 'browser',
    target: ['chrome120'],
    write: false,
  });
  const jsCode = uiRes.outputFiles[0].text.replace(/<\/script>/gi, '<\\/script>');
  const cssCode = await fs.readFile(path.join(ROOT, 'src', 'mcp-styles.css'), 'utf8');
  const template = await fs.readFile(path.join(ROOT, 'src', 'mcp-template.html'), 'utf8');
  const finalHtml = template
    .replace('/*__INLINE_CSS__*/', () => cssCode)
    .replace('/*__INLINE_JS__*/', () => jsCode);
  await fs.writeFile(path.join(DIST, 'app.html'), finalHtml, 'utf8');

  // 3. Build standalone MCP Server (dist/server.mjs)
  await build({
    entryPoints: [path.join(ROOT, 'src', 'mcp-server.mjs')],
    bundle: true,
    minify: true,
    format: 'esm',
    platform: 'node',
    target: ['node20'],
    outfile: path.join(DIST, 'server.mjs'),
    banner: {
      js: "import { createRequire } from 'node:module'; const require = createRequire(import.meta.url);",
    },
  });

  const s1 = await fs.stat(path.join(DIST, 'office-bundle.js'));
  const s2 = await fs.stat(path.join(DIST, 'app.html'));
  const s3 = await fs.stat(path.join(DIST, 'server.mjs'));
  console.log(`Built dist/office-bundle.js: ${(s1.size / 1024 / 1024).toFixed(2)} MiB`);
  console.log(`Built dist/app.html:         ${(s2.size / 1024 / 1024).toFixed(2)} MiB`);
  console.log(`Built dist/server.mjs:       ${(s3.size / 1024).toFixed(1)} KiB`);
}

run().catch((err) => {
  console.error(err);
  process.exit(1);
});
