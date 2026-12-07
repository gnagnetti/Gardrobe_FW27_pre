import express from 'express';
import fs from 'fs';
import path from 'path';
import {fileURLToPath} from 'url';
import sharp from 'sharp';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

const PORT = Number(process.env.PORT) || 3000;
const isProd = process.env.NODE_ENV === 'production';

function decodeMappedIpv4(hostname: string): string | null {
  const clean = hostname.toLowerCase().replace(/^\[|\]$/g, '');
  const dotted = clean.match(/^(?:::|(?:0+:)*)ffff:(\d+\.\d+\.\d+\.\d+)$/i);
  if (dotted?.[1]) return dotted[1];
  const hex = clean.match(/^(?:::|(?:0+:)*)ffff:([0-9a-f]{1,4}):([0-9a-f]{1,4})$/i);
  if (hex?.[1] && hex?.[2]) {
    const hi = parseInt(hex[1], 16);
    const lo = parseInt(hex[2], 16);
    return `${(hi >> 8) & 255}.${hi & 255}.${(lo >> 8) & 255}.${lo & 255}`;
  }
  return null;
}

function isBlockedIpv4(ip: string): boolean {
  const parts = ip.split('.').map(Number);
  if (parts.length !== 4 || parts.some((n) => !Number.isInteger(n) || n < 0 || n > 255)) {
    return false;
  }
  const [a, b] = parts;
  if (a === 0 || a === 10 || a === 127) return true;
  if (a === 169 && b === 254) return true;
  if (a === 172 && b >= 16 && b <= 31) return true;
  if (a === 192 && b === 168) return true;
  if (a === 100 && b >= 64 && b <= 127) return true;
  if (a >= 224) return true;
  return false;
}

function isBlockedHostname(hostname: string): boolean {
  const lower = hostname.toLowerCase().replace(/^\[|\]$/g, '').replace(/\.$/, '');
  const mappedIpv4 = decodeMappedIpv4(lower);
  const normalized = mappedIpv4 ?? (lower.startsWith('::ffff:') ? lower.slice(7) : lower);
  if (
    !normalized ||
    normalized === 'localhost' ||
    normalized.endsWith('.localhost') ||
    normalized === '::1' ||
    normalized === '::' ||
    normalized.endsWith('.local') ||
    normalized.endsWith('.internal') ||
    normalized.startsWith('fe80:') ||
    normalized.startsWith('fc') ||
    normalized.startsWith('fd') ||
    normalized.startsWith('ff')
  ) {
    return true;
  }
  if (/^(0x[0-9a-f]+|\d+)$/i.test(normalized)) {
    return true;
  }
  if (isBlockedIpv4(normalized)) {
    return true;
  }
  return false;
}

function sniffImageContentType(buf: Buffer): string | null {
  if (buf.length < 4) return null;
  if (buf[0] === 0xff && buf[1] === 0xd8 && buf[2] === 0xff) return 'image/jpeg';
  if (
    buf[0] === 0x89 &&
    buf[1] === 0x50 &&
    buf[2] === 0x4e &&
    buf[3] === 0x47
  ) {
    return 'image/png';
  }
  if (buf[0] === 0x47 && buf[1] === 0x49 && buf[2] === 0x46 && buf[3] === 0x38) {
    return 'image/gif';
  }
  if (
    buf.length >= 12 &&
    buf.subarray(0, 4).toString('ascii') === 'RIFF' &&
    buf.subarray(8, 12).toString('ascii') === 'WEBP'
  ) {
    return 'image/webp';
  }
  if (buf[0] === 0x42 && buf[1] === 0x4d) return 'image/bmp';
  return null;
}

async function fetchWithSafeRedirects(
  initialUrl: URL,
  signal: AbortSignal,
): Promise<Response | {blockedStatus: number; message: string}> {
  let currentUrl = initialUrl;
  for (let hop = 0; hop <= 5; hop++) {
    const res = await fetch(currentUrl.toString(), {
      signal,
      redirect: 'manual',
      headers: {
        'User-Agent':
          'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36',
        Accept: 'image/avif,image/webp,image/apng,image/*,*/*;q=0.8',
      },
    });
    if (res.status >= 300 && res.status < 400) {
      const location = res.headers.get('location');
      void res.body?.cancel();
      if (!location) return {blockedStatus: 502, message: 'Invalid redirect'};
      let nextUrl: URL;
      try {
        nextUrl = new URL(location, currentUrl);
      } catch {
        return {blockedStatus: 400, message: 'Invalid redirect URL'};
      }
      if (nextUrl.protocol !== 'http:' && nextUrl.protocol !== 'https:') {
        return {blockedStatus: 403, message: 'Forbidden redirect protocol'};
      }
      if (isBlockedHostname(nextUrl.hostname)) {
        return {blockedStatus: 403, message: 'Forbidden host'};
      }
      currentUrl = nextUrl;
      continue;
    }
    return res;
  }
  return {blockedStatus: 502, message: 'Too many redirects'};
}

async function startServer() {
  const app = express();

  app.get('/api/public/img', async (req, res) => {
    const rawUrl = typeof req.query.url === 'string' ? req.query.url.trim() : '';
    if (!rawUrl) {
      res.status(400).send('Missing url parameter');
      return;
    }

    let parsed: URL;
    try {
      parsed = new URL(rawUrl);
    } catch {
      res.status(400).send('Invalid url');
      return;
    }

    if (parsed.protocol !== 'http:' && parsed.protocol !== 'https:') {
      res.status(400).send('Unsupported protocol');
      return;
    }

    if (isBlockedHostname(parsed.hostname)) {
      res.status(403).send('Forbidden host');
      return;
    }

    const rawW = typeof req.query.w === 'string' ? Number(req.query.w) : NaN;
    const rawQ = typeof req.query.q === 'string' ? Number(req.query.q) : NaN;
    const targetWidth =
      Number.isFinite(rawW) && rawW > 0
        ? Math.max(64, Math.min(1600, Math.round(rawW)))
        : null;
    const targetQuality =
      Number.isFinite(rawQ) && rawQ > 0
        ? Math.max(30, Math.min(90, Math.round(rawQ)))
        : 62;

    const controller = new AbortController();
    const timer = setTimeout(() => controller.abort(), 45000);

    try {
      const result = await fetchWithSafeRedirects(parsed, controller.signal);

      if ('blockedStatus' in result) {
        res.status(result.blockedStatus).send(result.message);
        return;
      }

      const upstream = result;
      if (!upstream.ok) {
        res.status(upstream.status).send('Upstream image error');
        return;
      }

      const contentLength = Number(upstream.headers.get('content-length') || 0);
      const maxBytes = 25 * 1024 * 1024;
      if (contentLength > maxBytes) {
        res.status(413).send('Image exceeds size limit');
        return;
      }

      const headerType = (
        upstream.headers.get('content-type') || ''
      ).toLowerCase();

      if (headerType.includes('svg')) {
        res.status(415).send('Unsupported image type');
        return;
      }

      res.setHeader('X-Content-Type-Options', 'nosniff');

      if (!targetWidth && headerType.startsWith('image/') && upstream.body) {
        res.setHeader('Content-Type', headerType);
        res.setHeader('Cache-Control', 'public, max-age=86400');
        if (contentLength > 0) {
          res.setHeader('Content-Length', String(contentLength));
        }
        const reader = upstream.body.getReader();
        let total = 0;
        let clientClosed = false;
        const onClose = () => {
          clientClosed = true;
          void reader.cancel();
        };
        req.on('close', onClose);
        res.on('close', onClose);
        try {
          while (!clientClosed && !res.destroyed) {
            const {done, value} = await reader.read();
            if (done) break;
            if (value) {
              total += value.byteLength;
              if (total > maxBytes) {
                void reader.cancel();
                res.destroy();
                return;
              }
              if (!res.write(value)) {
                await new Promise<void>((resolve) => {
                  const doneWait = () => {
                    res.off('drain', doneWait);
                    res.off('close', doneWait);
                    res.off('error', doneWait);
                    resolve();
                  };
                  res.once('drain', doneWait);
                  res.once('close', doneWait);
                  res.once('error', doneWait);
                });
              }
            }
          }
        } finally {
          req.off('close', onClose);
          res.off('close', onClose);
        }
        if (!clientClosed && !res.destroyed && !res.writableEnded) {
          res.end();
        }
        return;
      }

      const arrayBuf = await upstream.arrayBuffer();
      if (arrayBuf.byteLength > maxBytes) {
        res.status(413).send('Image exceeds size limit');
        return;
      }

      const buffer = Buffer.from(arrayBuf);
      const sniffed = sniffImageContentType(buffer);
      const effectiveType = headerType.startsWith('image/')
        ? headerType
        : sniffed;
      if (!effectiveType) {
        res.status(415).send('Upstream response is not an image');
        return;
      }

      if (targetWidth) {
        try {
          const resized = await sharp(buffer, {
            failOn: 'none',
            limitInputPixels: 100_000_000,
          })
            .rotate()
            .resize({
              width: targetWidth,
              height: Math.round(targetWidth * 2),
              fit: 'inside',
              withoutEnlargement: true,
            })
            .flatten({background: '#f7f5f1'})
            .jpeg({quality: targetQuality, mozjpeg: true})
            .toBuffer();

          res.setHeader('Content-Type', 'image/jpeg');
          res.setHeader('Cache-Control', 'public, max-age=86400');
          res.setHeader('Content-Length', String(resized.length));
          res.send(resized);
          return;
        } catch {
          // Fall back to sending original image buffer if sharp decoding fails
        }
      }

      res.setHeader('Content-Type', effectiveType);
      res.setHeader('Cache-Control', 'public, max-age=86400');
      res.send(buffer);
    } catch {
      if (!res.headersSent) {
        res.status(502).send('Failed to fetch image');
      } else {
        res.destroy();
      }
    } finally {
      clearTimeout(timer);
    }
  });

  if (!isProd) {
    const {createServer: createViteServer} = await import('vite');
    const vite = await createViteServer({
      server: {middlewareMode: true},
      appType: 'spa',
    });
    app.use(vite.middlewares);
  } else {
    const distPath = path.resolve(__dirname, 'dist');
    app.use(express.static(distPath));
    app.get('*', (_req, res) => {
      const indexHtml = path.join(distPath, 'index.html');
      if (fs.existsSync(indexHtml)) {
        res.sendFile(indexHtml);
      } else {
        res.status(404).send('Build not found');
      }
    });
  }

  app.listen(PORT, '0.0.0.0', () => {
    console.log(`Garderobe server listening on http://0.0.0.0:${PORT}`);
  });
}

startServer().catch((err) => {
  console.error('Failed to start server:', err);
  process.exit(1);
});
