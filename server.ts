import express from 'express';
import fs from 'fs';
import path from 'path';
import { fileURLToPath } from 'url';
import { createServer as createViteServer } from 'vite';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const RELEASE_DIR = path.resolve(__dirname, 'release');

async function startServer() {
  const app = express();
  const PORT = 3000;

  // Serve Google AdSense ads.txt directly as plain text
  app.get('/ads.txt', (_req, res) => {
    const adsTxtPath = path.resolve(__dirname, 'public', 'ads.txt');
    res.setHeader('Content-Type', 'text/plain; charset=utf-8');
    if (fs.existsSync(adsTxtPath)) {
      res.sendFile(adsTxtPath);
      return;
    }
    res.send('google.com, pub-4533899377098807, DIRECT, f08c47fec0942fa0\n');
  });

  // List available generated Windows .exe installers
  app.get('/api/installers', (_req, res) => {
    try {
      if (!fs.existsSync(RELEASE_DIR)) {
        res.json({ installers: [] });
        return;
      }
      const files = fs
        .readdirSync(RELEASE_DIR)
        .filter((f) => f.toLowerCase().endsWith('.exe'))
        .map((name) => {
          const stat = fs.statSync(path.join(RELEASE_DIR, name));
          return {
            name,
            sizeBytes: stat.size,
            sizeMb: (stat.size / (1024 * 1024)).toFixed(1),
            kind: name.toLowerCase().includes('portable') ? 'Portable Executable (.exe)' : 'Windows Setup Installer (.exe)',
          };
        });
      res.json({ installers: files });
    } catch (err) {
      res.status(500).json({ error: String(err), installers: [] });
    }
  });

  // Stream requested .exe chunk (bypasses Cloud Run 32MB single-response limit)
  app.get('/api/installers/chunk/:filename', (req, res) => {
    const safeName = path.basename(req.params.filename || '');
    if (!safeName.toLowerCase().endsWith('.exe')) {
      res.status(400).send('Invalid file type');
      return;
    }
    const fullPath = path.join(RELEASE_DIR, safeName);
    if (!fs.existsSync(fullPath)) {
      res.status(404).send('Installer not found');
      return;
    }
    const stat = fs.statSync(fullPath);
    const offset = Math.max(0, Number(req.query.offset) || 0);
    const length = Math.min(16 * 1024 * 1024, Math.max(1, Number(req.query.length) || 8 * 1024 * 1024));
    const end = Math.min(stat.size - 1, offset + length - 1);
    if (offset >= stat.size) {
      res.status(416).send('Offset out of range');
      return;
    }
    res.setHeader('Content-Type', 'application/octet-stream');
    res.setHeader('Content-Length', String(end - offset + 1));
    fs.createReadStream(fullPath, { start: offset, end }).pipe(res);
  });

  // Stream requested .exe installer
  app.get('/api/installers/download/:filename', (req, res) => {
    const safeName = path.basename(req.params.filename || '');
    if (!safeName.toLowerCase().endsWith('.exe')) {
      res.status(400).send('Invalid file type');
      return;
    }
    const fullPath = path.join(RELEASE_DIR, safeName);
    if (!fs.existsSync(fullPath)) {
      res.status(404).send('Installer not found');
      return;
    }
    res.download(fullPath, safeName);
  });

  if (process.env.NODE_ENV === 'production') {
    const distDir = path.resolve(__dirname, 'dist');
    app.use(express.static(distDir));
    app.get('*', (_req, res) => {
      res.sendFile(path.join(distDir, 'index.html'));
    });
  } else {
    const vite = await createViteServer({
      server: { middlewareMode: true, hmr: false },
      appType: 'spa',
    });
    app.use(vite.middlewares);
  }

  app.listen(PORT, '0.0.0.0', () => {
    console.log(`Ultimate Office server listening on http://0.0.0.0:${PORT}`);
  });
}

startServer();
