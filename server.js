import express from 'express';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

const app = express();
const PORT = Number(process.env.PORT) || 3000;
const HOST = '0.0.0.0';

app.disable('x-powered-by');

const BLOCKED_FILES = new Set([
  '/server.js',
  '/package.json',
  '/package-lock.json',
  '/metadata.json',
  '/readme.md',
  '/.env',
  '/.env.example',
]);

app.use((req, res, next) => {
  const normalizedPath = req.path.toLowerCase();
  if (
    BLOCKED_FILES.has(normalizedPath) ||
    normalizedPath.startsWith('/node_modules') ||
    normalizedPath.includes('/.')
  ) {
    return res.status(404).send('Not Found');
  }
  return next();
});

app.use(
  express.static(__dirname, {
    dotfiles: 'deny',
    index: 'index.html',
    setHeaders: (res, filePath) => {
      if (filePath.endsWith('.csv')) {
        res.setHeader('Content-Type', 'text/csv; charset=utf-8');
      }
    },
  })
);

app.use((req, res) => {
  if (req.method === 'GET') {
    return res.sendFile(path.join(__dirname, 'index.html'));
  }
  return res.status(404).send('Not Found');
});

app.listen(PORT, HOST, () => {
  console.log(`Server listening on http://${HOST}:${PORT}`);
});
