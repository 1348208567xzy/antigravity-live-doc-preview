import { execFileSync } from 'node:child_process';
import { existsSync } from 'node:fs';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const ROOT = path.resolve(__dirname, '..');

function parseArgs(argv) {
  let mode = '';
  let uninstall = false;
  let dryRun = false;
  for (const arg of argv) {
    if (arg.startsWith('--mode=')) mode = arg.slice('--mode='.length).trim().toLowerCase();
    else if (arg === '--uninstall') uninstall = true;
    else if (arg === '--dry-run') dryRun = true;
  }
  return { mode, uninstall, dryRun };
}

function getPluginsRoot() {
  return path.join(os.homedir(), '.gemini', 'config', 'plugins');
}

function ensureBuilt(dryRun) {
  const distBundle = path.join(ROOT, 'dist', 'office-bundle.js');
  const distHtml = path.join(ROOT, 'dist', 'app.html');
  const distSrv = path.join(ROOT, 'dist', 'server.mjs');
  if (existsSync(distBundle) && existsSync(distHtml) && existsSync(distSrv)) return;

  if (dryRun) {
    console.log('[dry-run] Would run npm install & npm run build');
    return;
  }
  const npmCmd = process.platform === 'win32' ? 'npm.cmd' : 'npm';
  if (!existsSync(path.join(ROOT, 'node_modules'))) {
    console.log('Installing dependencies...');
    execFileSync(npmCmd, ['install', '--no-audit', '--no-fund'], { cwd: ROOT, stdio: 'inherit', shell: process.platform === 'win32' });
  }
  console.log('Building preview bundles...');
  execFileSync(process.execPath, [path.join(ROOT, 'scripts', 'build.mjs')], { cwd: ROOT, stdio: 'inherit' });
}

async function copyDirRecursive(src, dst) {
  await fs.mkdir(dst, { recursive: true });
  const entries = await fs.readdir(src, { withFileTypes: true });
  for (const e of entries) {
    const s = path.join(src, e.name);
    const d = path.join(dst, e.name);
    if (e.isDirectory()) await copyDirRecursive(s, d);
    else await fs.copyFile(s, d);
  }
}

async function installPrism(pluginsRoot, dryRun) {
  const omniDir = path.join(pluginsRoot, 'obsidian-prism', 'vendor', 'omni-viewer');
  if (!existsSync(omniDir)) {
    throw new Error(`Obsidian Prism omni-viewer not found at: ${omniDir}\nInstall Obsidian Prism first, or use: node scripts/install.mjs --mode=standalone`);
  }
  ensureBuilt(dryRun);
  const files = ['omni-client.js', 'omni-server.mjs', 'workbench-page.mjs', 'workbench-i18n-tr.mjs'];
  const bakDir = path.join(omniDir, '.backup-orig');

  if (dryRun) {
    console.log(`[dry-run] Would back up originals to ${bakDir} and install patch into ${omniDir}`);
    return;
  }

  await fs.mkdir(bakDir, { recursive: true });
  for (const f of files) {
    const cur = path.join(omniDir, f);
    const bak = path.join(bakDir, f);
    if (existsSync(cur) && !existsSync(bak)) {
      await fs.copyFile(cur, bak);
    }
    await fs.copyFile(path.join(ROOT, 'prism-patch', 'omni-viewer', f), cur);
  }

  const assetsDir = path.join(omniDir, 'assets');
  const assetsSrcDir = path.join(assetsDir, 'src');
  await fs.mkdir(assetsSrcDir, { recursive: true });
  await fs.copyFile(path.join(ROOT, 'dist', 'office-bundle.js'), path.join(assetsDir, 'office-bundle.js'));
  await fs.copyFile(path.join(ROOT, 'src', 'office-bundle-entry.js'), path.join(assetsSrcDir, 'office-bundle-entry.js'));
  await fs.copyFile(path.join(ROOT, 'src', 'pptx-renderer.js'), path.join(assetsSrcDir, 'pptx-renderer.js'));

  console.log(`Installed Prism in-place preview patch into: ${omniDir}`);
  console.log('Obsidian Prism will auto-reload within a few seconds (or toggle Obsidian Prism in Customizations).');
}

async function uninstallPrism(pluginsRoot, dryRun) {
  const omniDir = path.join(pluginsRoot, 'obsidian-prism', 'vendor', 'omni-viewer');
  const bakDir = path.join(omniDir, '.backup-orig');
  if (!existsSync(bakDir)) {
    console.log('No backup found in Obsidian Prism; nothing to restore.');
    return;
  }
  if (dryRun) {
    console.log(`[dry-run] Would restore original files from ${bakDir}`);
    return;
  }
  for (const f of ['omni-client.js', 'omni-server.mjs', 'workbench-page.mjs', 'workbench-i18n-tr.mjs']) {
    const bak = path.join(bakDir, f);
    if (existsSync(bak)) await fs.copyFile(bak, path.join(omniDir, f));
  }
  await fs.rm(path.join(omniDir, 'assets', 'office-bundle.js'), { force: true });
  await fs.rm(path.join(omniDir, 'assets', 'src'), { recursive: true, force: true });
  console.log('Restored original Obsidian Prism omni-viewer files.');
}

async function installStandalone(pluginsRoot, dryRun) {
  ensureBuilt(dryRun);
  const targetDir = path.join(pluginsRoot, 'live-doc-preview');
  if (dryRun) {
    console.log(`[dry-run] Would install standalone plugin into ${targetDir}`);
    return;
  }
  await fs.mkdir(path.join(targetDir, 'dist'), { recursive: true });
  for (const f of ['plugin.json', 'mcp_config.json', 'LICENSE', 'NOTICE']) {
    await fs.copyFile(path.join(ROOT, f), path.join(targetDir, f));
  }
  await fs.copyFile(path.join(ROOT, 'dist', 'app.html'), path.join(targetDir, 'dist', 'app.html'));
  await fs.copyFile(path.join(ROOT, 'dist', 'server.mjs'), path.join(targetDir, 'dist', 'server.mjs'));
  await copyDirRecursive(path.join(ROOT, 'assets'), path.join(targetDir, 'assets'));
  await copyDirRecursive(path.join(ROOT, 'rules'), path.join(targetDir, 'rules'));
  await copyDirRecursive(path.join(ROOT, 'skills'), path.join(targetDir, 'skills'));

  console.log(`Installed standalone MCP App plugin into: ${targetDir}`);
  console.log('Open "+" -> "实时预览" in the Antigravity side pane, or ask the agent to preview any file.');
}

async function uninstallStandalone(pluginsRoot, dryRun) {
  const targetDir = path.join(pluginsRoot, 'live-doc-preview');
  if (!existsSync(targetDir)) {
    console.log('Standalone plugin directory not found.');
    return;
  }
  if (dryRun) {
    console.log(`[dry-run] Would remove ${targetDir}`);
    return;
  }
  await fs.rm(targetDir, { recursive: true, force: true });
  console.log(`Removed standalone plugin: ${targetDir}`);
}

async function main() {
  const { mode: rawMode, uninstall, dryRun } = parseArgs(process.argv.slice(2));
  const pluginsRoot = getPluginsRoot();
  const hasPrism = existsSync(path.join(pluginsRoot, 'obsidian-prism', 'vendor', 'omni-viewer'));
  const mode = rawMode || (hasPrism ? 'prism' : 'standalone');

  if (mode !== 'prism' && mode !== 'standalone') {
    throw new Error(`Unknown mode "${mode}". Use --mode=prism or --mode=standalone.`);
  }
  console.log(`Target mode: ${mode} (${uninstall ? 'uninstall' : 'install'})`);

  if (mode === 'prism') {
    if (uninstall) await uninstallPrism(pluginsRoot, dryRun);
    else await installPrism(pluginsRoot, dryRun);
  } else {
    if (uninstall) await uninstallStandalone(pluginsRoot, dryRun);
    else await installStandalone(pluginsRoot, dryRun);
  }
}

main().catch((err) => {
  console.error('[install] Error:', err?.message || err);
  process.exit(1);
});
