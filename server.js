'use strict';

/**
 * Optional zero-dependency local server for Release Tracker.
 * Enables true single-file Excel (.xlsx) read/write auto-save in macOS Safari, Firefox,
 * Chrome, and Edge — with atomic writes, CSRF token protection, Host/Origin validation,
 * and strict static-file allowlisting.
 *
 * Usage:
 *   node server.js
 *   node server.js ./path/to/MyReleaseTracker.xlsx
 *   PORT=4173 node server.js ./data/Release_Tracker.xlsx
 */

const http = require('node:http');
const fs = require('node:fs');
const path = require('node:path');
const crypto = require('node:crypto');

const ROOT = __dirname;
const HOST = '127.0.0.1';
const PORT = Number(process.env.PORT || 4173);
const MAX_BYTES = 15 * 1024 * 1024; // 15 MB

if (!Number.isInteger(PORT) || PORT < 1 || PORT > 65535) {
  console.error('Invalid PORT:', process.env.PORT);
  process.exit(1);
}

// Resolve single target Excel file from CLI arg or default ./data/Release_Tracker.xlsx
const requestedFile = process.argv[2] || path.join(ROOT, 'data', 'Release_Tracker.xlsx');
const TARGET_FILE = path.resolve(requestedFile);
if (path.extname(TARGET_FILE).toLowerCase() !== '.xlsx') {
  console.error('Target file must have an .xlsx extension:', TARGET_FILE);
  process.exit(1);
}
const TARGET_DIR = path.dirname(TARGET_FILE);
const TARGET_NAME = path.basename(TARGET_FILE);
const SCREENSHOT_DIR = path.join(TARGET_DIR, 'screenshots');
const MAX_IMAGE_BYTES = 10 * 1024 * 1024; // 10 MB

fs.mkdirSync(TARGET_DIR, { recursive: true });
fs.mkdirSync(SCREENSHOT_DIR, { recursive: true });

// Per-process CSRF token (timing-safe verified on every state-changing request)
const SESSION_TOKEN = crypto.randomBytes(32).toString('hex');

// Strict allowlist of static files (no path traversal possible)
const STATIC_FILES = new Map([
  ['/', { file: path.join(ROOT, 'index.html'), type: 'text/html; charset=utf-8' }],
  ['/index.html', { file: path.join(ROOT, 'index.html'), type: 'text/html; charset=utf-8' }],
  ['/styles.css', { file: path.join(ROOT, 'styles.css'), type: 'text/css; charset=utf-8' }],
  ['/app.js', { file: path.join(ROOT, 'app.js'), type: 'application/javascript; charset=utf-8' }],
  ['/vendor/xlsx.full.min.js', { file: path.join(ROOT, 'vendor', 'xlsx.full.min.js'), type: 'application/javascript; charset=utf-8' }]
]);

const ALLOWED_HOSTS = new Set([
  `127.0.0.1:${PORT}`,
  `localhost:${PORT}`,
  '127.0.0.1',
  'localhost'
]);

const BASE_HEADERS = {
  'Content-Security-Policy': "default-src 'self'; script-src 'self'; style-src 'self'; img-src 'self' data: blob:; connect-src 'self'; object-src 'none'; base-uri 'none'; frame-ancestors 'none'; form-action 'self'",
  'X-Content-Type-Options': 'nosniff',
  'X-Frame-Options': 'DENY',
  'Referrer-Policy': 'no-referrer',
  'Cross-Origin-Resource-Policy': 'same-origin',
  'Cache-Control': 'no-store'
};

function sendJson(res, status, obj, extraHeaders = {}) {
  const body = Buffer.from(JSON.stringify(obj), 'utf8');
  res.writeHead(status, {
    ...BASE_HEADERS,
    ...extraHeaders,
    'Content-Type': 'application/json; charset=utf-8',
    'Content-Length': body.length
  });
  res.end(body);
}

function isAllowedOrigin(req) {
  const host = String(req.headers.host || '').toLowerCase();
  if (!ALLOWED_HOSTS.has(host)) return false;

  const origin = req.headers.origin;
  if (!origin) return true; // same-origin GETs / curl may omit Origin
  try {
    const u = new URL(origin);
    return (u.hostname === '127.0.0.1' || u.hostname === 'localhost') &&
      (u.port === '' || Number(u.port) === PORT);
  } catch {
    return false;
  }
}

function verifyToken(provided) {
  if (typeof provided !== 'string' || provided.length !== SESSION_TOKEN.length) return false;
  try {
    return crypto.timingSafeEqual(Buffer.from(provided, 'utf8'), Buffer.from(SESSION_TOKEN, 'utf8'));
  } catch {
    return false;
  }
}

function hasXlsxMagic(buf) {
  return buf.length >= 4 && buf[0] === 0x50 && buf[1] === 0x4b && buf[2] === 0x03 && buf[3] === 0x04;
}

function hasPngMagic(buf) {
  return buf.length >= 8 &&
    buf[0] === 0x89 && buf[1] === 0x50 && buf[2] === 0x4e && buf[3] === 0x47 &&
    buf[4] === 0x0d && buf[5] === 0x0a && buf[6] === 0x1a && buf[7] === 0x0a;
}

const IMAGE_NAME_RE = /^T[A-Za-z0-9_-]{1,30}-\d{4,6}\.png$/;

function getFileStats() {
  try {
    const st = fs.statSync(TARGET_FILE);
    return { exists: true, size: st.size, mtime: Math.floor(st.mtimeMs) };
  } catch {
    return { exists: false, size: 0, mtime: null };
  }
}

function readBodyLimited(req, limit) {
  return new Promise((resolve, reject) => {
    const chunks = [];
    let total = 0;
    req.on('data', chunk => {
      total += chunk.length;
      if (total > limit) {
        reject(Object.assign(new Error('File exceeds 15 MB limit.'), { status: 413 }));
        req.destroy();
        return;
      }
      chunks.push(chunk);
    });
    req.on('end', () => resolve(Buffer.concat(chunks)));
    req.on('error', reject);
  });
}

function atomicWrite(targetPath, data) {
  const tmpName = `.${path.basename(targetPath)}.tmp-${process.pid}-${crypto.randomBytes(6).toString('hex')}`;
  const tmpPath = path.join(path.dirname(targetPath), tmpName);
  let fd;
  try {
    fd = fs.openSync(tmpPath, 'wx', 0o600);
    fs.writeFileSync(fd, data);
    fs.fsyncSync(fd);
    fs.closeSync(fd);
    fd = undefined;
    fs.renameSync(tmpPath, targetPath);
  } catch (err) {
    if (fd !== undefined) {
      try { fs.closeSync(fd); } catch {}
    }
    try { fs.unlinkSync(tmpPath); } catch {}
    throw err;
  }
}

const server = http.createServer(async (req, res) => {
  try {
    if (!isAllowedOrigin(req)) {
      sendJson(res, 403, { error: 'Forbidden host or origin.' });
      return;
    }

    const reqUrl = new URL(req.url || '/', `http://${HOST}:${PORT}`);
    const pathname = reqUrl.pathname;

    // Health & session metadata endpoint
    if (pathname === '/api/health' && req.method === 'GET') {
      const info = getFileStats();
      sendJson(res, 200, {
        ok: true,
        mode: 'local-server',
        fileName: TARGET_NAME,
        screenshotDir: path.basename(SCREENSHOT_DIR),
        exists: info.exists,
        size: info.size,
        mtime: info.mtime,
        token: SESSION_TOKEN
      });
      return;
    }

    // Save a pasted screenshot PNG to ./data/screenshots/
    if (pathname === '/api/images' && req.method === 'POST') {
      if (!verifyToken(String(req.headers['x-rt-token'] || ''))) {
        sendJson(res, 403, { error: 'Invalid or missing session token.' });
        return;
      }
      const rawTask = String(req.headers['x-task-id'] || '').trim().replace(/[^A-Za-z0-9_-]/g, '').slice(0, 30);
      if (!rawTask) {
        sendJson(res, 400, { error: 'Missing valid task ID for screenshot.' });
        return;
      }
      let num = Number(req.headers['x-start-num'] || 1);
      if (!Number.isInteger(num) || num < 1) num = 1;

      const buf = await readBodyLimited(req, MAX_IMAGE_BYTES);
      if (!hasPngMagic(buf)) {
        sendJson(res, 400, { error: 'Screenshot must be a valid PNG image.' });
        return;
      }

      // Check single candidate name at a time (never scan the whole folder)
      let imageId = '';
      let fileName = '';
      let targetPath = '';
      for (let i = 0; i < 1000; i++) {
        const padded = String(num).padStart(4, '0');
        imageId = `T${rawTask}-${padded}`;
        fileName = `${imageId}.png`;
        targetPath = path.join(SCREENSHOT_DIR, fileName);
        if (!fs.existsSync(targetPath)) break;
        num++;
      }
      if (!targetPath || fs.existsSync(targetPath)) {
        sendJson(res, 409, { error: 'Could not allocate a unique screenshot filename.' });
        return;
      }

      atomicWrite(targetPath, buf);
      sendJson(res, 200, { ok: true, imageId, fileName });
      return;
    }

    // Serve a screenshot PNG from ./data/screenshots/
    if (pathname.startsWith('/api/images/') && (req.method === 'GET' || req.method === 'HEAD')) {
      const fileName = pathname.slice('/api/images/'.length);
      if (!IMAGE_NAME_RE.test(fileName)) {
        sendJson(res, 400, { error: 'Invalid screenshot filename.' });
        return;
      }
      const filePath = path.join(SCREENSHOT_DIR, fileName);
      if (!fs.existsSync(filePath)) {
        sendJson(res, 404, { error: 'Screenshot not found.' });
        return;
      }
      const data = fs.readFileSync(filePath);
      res.writeHead(200, {
        ...BASE_HEADERS,
        'Content-Type': 'image/png',
        'Content-Length': data.length
      });
      if (req.method === 'HEAD') res.end();
      else res.end(data);
      return;
    }

    // Read current workbook
    if (pathname === '/api/workbook' && req.method === 'GET') {
      const info = getFileStats();
      if (!info.exists) {
        sendJson(res, 404, { error: 'Workbook does not exist yet.' });
        return;
      }
      const data = fs.readFileSync(TARGET_FILE);
      res.writeHead(200, {
        ...BASE_HEADERS,
        'Content-Type': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        'Content-Length': data.length,
        'X-File-Mtime': String(info.mtime),
        'X-File-Name': encodeURIComponent(TARGET_NAME)
      });
      res.end(data);
      return;
    }

    // Atomically write workbook
    if (pathname === '/api/workbook' && req.method === 'PUT') {
      if (!verifyToken(String(req.headers['x-rt-token'] || ''))) {
        sendJson(res, 403, { error: 'Invalid or missing session token.' });
        return;
      }

      const expectedMtime = req.headers['x-expected-mtime'];
      const current = getFileStats();
      if (expectedMtime && current.exists && String(current.mtime) !== String(expectedMtime)) {
        sendJson(res, 409, {
          error: 'Workbook was changed outside this app. Reload to merge latest changes.',
          mtime: current.mtime
        });
        return;
      }

      const buf = await readBodyLimited(req, MAX_BYTES);
      if (!hasXlsxMagic(buf)) {
        sendJson(res, 400, { error: 'Uploaded data is not a valid .xlsx Excel archive.' });
        return;
      }

      atomicWrite(TARGET_FILE, buf);
      const updated = getFileStats();
      sendJson(res, 200, { ok: true, fileName: TARGET_NAME, size: updated.size, mtime: updated.mtime });
      return;
    }

    // Static assets (strict allowlist only)
    if (req.method === 'GET' || req.method === 'HEAD') {
      const entry = STATIC_FILES.get(pathname);
      if (entry && fs.existsSync(entry.file)) {
        const data = fs.readFileSync(entry.file);
        res.writeHead(200, {
          ...BASE_HEADERS,
          'Content-Type': entry.type,
          'Content-Length': data.length
        });
        if (req.method === 'HEAD') res.end();
        else res.end(data);
        return;
      }
    }

    sendJson(res, 404, { error: 'Not found' });
  } catch (err) {
    const status = err && Number.isInteger(err.status) ? err.status : 500;
    const msg = status === 500 ? 'Internal server error' : err.message;
    if (status === 500) console.error('[ReleaseTracker]', err);
    sendJson(res, status, { error: msg });
  }
});

server.listen(PORT, HOST, () => {
  console.log('');
  console.log('Release Tracker local server running:');
  console.log(`  URL:  http://${HOST}:${PORT}`);
  console.log(`  File: ${TARGET_FILE}`);
  console.log(`  Screenshots: ${SCREENSHOT_DIR}`);
  console.log('  Works in Safari, Chrome, Edge & Firefox with single-file auto-save.');
  console.log('  Press Ctrl+C to stop.');
  console.log('');
});
