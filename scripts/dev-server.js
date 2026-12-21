const http = require('node:http');
const fs = require('node:fs');
const path = require('node:path');
const handlers = { '/api/chat': require('../api/chat'), '/api/models': require('../api/models') };
const root = path.resolve(__dirname, '..');
const publicDir = path.join(root, 'public');
const mime = { '.html': 'text/html', '.js': 'application/javascript', '.css': 'text/css', '.xml': 'application/xml', '.png': 'image/png' };
const server = http.createServer(async (req, res) => {
  res.status = code => { res.statusCode = code; return res; };
  res.json = value => { res.setHeader('Content-Type', 'application/json; charset=utf-8'); res.end(JSON.stringify(value)); };
  let pathname;
  try { pathname = decodeURIComponent(new URL(req.url, 'http://localhost').pathname); } catch { return res.status(400).end(); }
  if (handlers[pathname]) {
    let size = 0; const chunks = [];
    for await (const chunk of req) {
      size += chunk.length;
      if (size > 1000000) return res.status(413).json({ error: '请求过大' });
      chunks.push(chunk);
    }
    req.body = Buffer.concat(chunks).toString('utf8');
    return handlers[pathname](req, res);
  }
  const relative = pathname === '/' ? 'taskpane.html' : pathname.replace(/^\/+/, '');
  const file = ['manifest.xml', 'manifest.dev.xml'].includes(relative) ? path.join(root, relative) : path.resolve(publicDir, relative);
  if (!(file.startsWith(publicDir + path.sep) || ['manifest.xml', 'manifest.dev.xml'].some(name => file === path.join(root, name))) || relative.split('/').some(part => part.startsWith('.'))) return res.status(404).end();
  try {
    if (!fs.statSync(file).isFile()) return res.status(404).end();
    res.setHeader('Content-Type', `${mime[path.extname(file)] || 'application/octet-stream'}; charset=utf-8`);
    fs.createReadStream(file).pipe(res);
  } catch { res.status(404).end(); }
});
if (require.main === module) server.listen(process.env.PORT || 3000, '127.0.0.1', () => console.log('Kimi in Word: http://localhost:' + (process.env.PORT || 3000)));
module.exports = server;
