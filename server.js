// Small static server for the add-in files.
//   node server.js          -> https://localhost:3000 (uses the Office dev certificate, installs it the first time)
//   node server.js --http   -> http://localhost:3000  (no certificate, only for trying the task pane in a normal browser)
const http = require('http');
const https = require('https');
const fs = require('fs');
const path = require('path');

const PORT = Number(process.env.PORT) || 3000;
const ROOT = __dirname;
const TYPES = { '.html': 'text/html; charset=utf-8', '.js': 'text/javascript; charset=utf-8', '.css': 'text/css; charset=utf-8', '.png': 'image/png', '.xml': 'application/xml', '.json': 'application/json', '.pptx': 'application/vnd.openxmlformats-officedocument.presentationml.presentation', '.jpg': 'image/jpeg' };

function handler(req, res) {
  const urlPath = decodeURIComponent(req.url.split('?')[0]);
  const file = path.normalize(path.join(ROOT, urlPath === '/' ? '/src/taskpane.html' : urlPath));
  if (!file.startsWith(ROOT) || file.includes(`${path.sep}node_modules${path.sep}`)) { res.writeHead(403); return res.end(); }
  fs.readFile(file, (err, data) => {
    if (err) { res.writeHead(404); return res.end('Not found'); }
    const ext = path.extname(file).toLowerCase();
    // PowerPoint on Windows shows its default blue icon when a ribbon icon is sent as no-store,
    // so icons are cacheable; code stays no-store so edits show up right away.
    const cache = ext === '.png' ? 'public, max-age=86400' : 'no-store';
    res.writeHead(200, { 'Content-Type': TYPES[ext] || 'application/octet-stream', 'Cache-Control': cache });
    res.end(data);
  });
}

(async () => {
  if (process.argv.includes('--http')) {
    http.createServer(handler).listen(PORT, '127.0.0.1', () => console.log(`Test mode: http://localhost:${PORT}/src/taskpane.html`));
    return;
  }
  const devCerts = require('office-addin-dev-certs');
  const options = await devCerts.getHttpsServerOptions();
  https.createServer(options, handler).listen(PORT, () => console.log(`Add-in server: https://localhost:${PORT}/src/taskpane.html`));
})().catch(err => { console.error(err); process.exit(1); });
