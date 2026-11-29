import fs from 'fs';
import path from 'path';
import { fileURLToPath } from 'url';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const rootDir = path.resolve(__dirname, '..');

const webDir = path.join(rootDir, 'web');
const coreDir = path.join(rootDir, 'core');
const androidAssetsDir = path.join(rootDir, 'android', 'app', 'src', 'main', 'assets', 'public');

function copyRecursive(src, dest) {
  if (!fs.existsSync(src)) return;
  const stats = fs.statSync(src);
  if (stats.isDirectory()) {
    if (!fs.existsSync(dest)) fs.mkdirSync(dest, { recursive: true });
    for (const child of fs.readdirSync(src)) {
      copyRecursive(path.join(src, child), path.join(dest, child));
    }
  } else {
    const parent = path.dirname(dest);
    if (!fs.existsSync(parent)) fs.mkdirSync(parent, { recursive: true });
    fs.copyFileSync(src, dest);
  }
}

console.log('🔄 Synchronizing Office Studio Web & Core engines...');
copyRecursive(coreDir, path.join(webDir, 'core'));
copyRecursive(webDir, androidAssetsDir);

const checks = [
  path.join(androidAssetsDir, 'index.html'),
  path.join(androidAssetsDir, 'core', 'spreadsheet-engine.js'),
  path.join(androidAssetsDir, 'core', 'docx-engine.js'),
  path.join(androidAssetsDir, 'core', 'pptx-engine.js'),
  path.join(androidAssetsDir, 'js', 'app.js')
];

if (checks.every((p) => fs.existsSync(p))) {
  console.log('✅ Office Studio Android assets synchronized successfully!');
} else {
  console.error('❌ Asset verification failed.');
  process.exit(1);
}
