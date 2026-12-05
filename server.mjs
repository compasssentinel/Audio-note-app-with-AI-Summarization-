// Optional zero-dependency server: serves the app and relays /aai/* to AssemblyAI.
// Use it if the browser cannot reach AssemblyAI directly, or to keep the
// AssemblyAI key off the device (set ASSEMBLYAI_API_KEY and leave the key blank in Settings).
//   node server.mjs            -> http://localhost:8080
//   PORT=3000 ASSEMBLYAI_API_KEY=... node server.mjs
import http from 'node:http';
import { readFile } from 'node:fs/promises';
import { extname, join, normalize } from 'node:path';
import { fileURLToPath } from 'node:url';

const ROOT = join(fileURLToPath(new URL('.', import.meta.url)), 'dist');
const PORT = Number(process.env.PORT || 8080);
const KEY = process.env.ASSEMBLYAI_API_KEY || '';
const TYPES = { '.html': 'text/html; charset=utf-8', '.js': 'text/javascript', '.svg': 'image/svg+xml', '.png': 'image/png', '.webmanifest': 'application/manifest+json' };

http
  .createServer(async (req, res) => {
    try {
      if (req.url.startsWith('/aai/')) {
        const headers = { 'content-type': req.headers['content-type'] || 'application/octet-stream' };
        headers.authorization = req.headers.authorization || KEY;
        const upstream = await fetch('https://api.assemblyai.com/' + req.url.slice(5), {
          method: req.method,
          headers,
          body: ['GET', 'HEAD'].includes(req.method) ? undefined : req,
          duplex: 'half',
        });
        res.writeHead(upstream.status, { 'content-type': upstream.headers.get('content-type') || 'application/json' });
        return res.end(Buffer.from(await upstream.arrayBuffer()));
      }
      let p = normalize(decodeURIComponent(new URL(req.url, 'http://x').pathname)).replace(/^([/\\])+/, '');
      if (!p || p.endsWith('/')) p += 'index.html';
      if (p.includes('..')) throw Object.assign(new Error('bad path'), { code: 'ENOENT' });
      const body = await readFile(join(ROOT, p));
      res.writeHead(200, { 'content-type': TYPES[extname(p)] || 'application/octet-stream' });
      res.end(body);
    } catch (e) {
      res.writeHead(e.code === 'ENOENT' ? 404 : 502, { 'content-type': 'text/plain' });
      res.end(e.code === 'ENOENT' ? 'Not found' : `Relay error: ${e.message}`);
    }
  })
  .listen(PORT, () => console.log(`Audio Notes on http://localhost:${PORT}`));
