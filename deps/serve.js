const http = require('http'), fs = require('fs'), path = require('path');
const root = path.resolve(__dirname, '..');
const T = { '.html': 'text/html', '.js': 'text/javascript', '.mjs': 'text/javascript', '.css': 'text/css', '.json': 'application/json', '.png': 'image/png', '.svg': 'image/svg+xml', '.bcmap': 'application/octet-stream', '.pfb': 'application/octet-stream', '.ttf': 'font/ttf' };
http.createServer((req, res) => {
  if (req.method === 'PUT' && req.url.startsWith('/out/')) { const n = path.basename(decodeURIComponent(req.url)); fs.mkdirSync(path.join(root, 'testfiles/out'), { recursive: true }); const ch = []; req.on('data', (c) => ch.push(c)); req.on('end', () => { fs.writeFileSync(path.join(root, 'testfiles/out', n), Buffer.concat(ch)); res.end('ok'); }); return; }
  let u = decodeURIComponent(req.url.split('?')[0]);
  let f = u.startsWith('/testfiles/') ? path.join(root, u) : path.join(root, 'web', u === '/' ? 'index.html' : u);
  if (!f.startsWith(root)) { res.writeHead(403); return res.end(); }
  fs.readFile(f, (e, d) => { if (e) { res.writeHead(404); return res.end('nf'); } res.writeHead(200, { 'Content-Type': T[path.extname(f)] || 'application/octet-stream', 'Cache-Control': 'no-store' }); res.end(d); });
}).listen(8765, () => console.log('ready http://localhost:8765'));
