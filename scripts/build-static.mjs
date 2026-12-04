import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const rootDir = path.resolve(__dirname, '..');
const outDir = path.join(rootDir, 'dist');

const STATIC_FILES = [
  'index.html',
  'trip-planner.js',
  'global_calendar.csv',
  'apple-touch-icon.png',
];

fs.rmSync(outDir, { recursive: true, force: true });
fs.mkdirSync(outDir, { recursive: true });

for (const relPath of STATIC_FILES) {
  const src = path.join(rootDir, relPath);
  if (fs.existsSync(src)) {
    const dest = path.join(outDir, relPath);
    fs.mkdirSync(path.dirname(dest), { recursive: true });
    fs.copyFileSync(src, dest);
  }
}

console.log(`Built static assets to ${outDir}`);
