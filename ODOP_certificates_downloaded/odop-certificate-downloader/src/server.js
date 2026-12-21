import http from 'node:http';
import fs from 'node:fs/promises';
import path from 'node:path';
import { execFile } from 'node:child_process';
import { promisify } from 'node:util';
import { fileURLToPath } from 'node:url';
import { load } from 'cheerio';
import XLSX from 'xlsx';
import { PDFParse } from 'pdf-parse';
import {
  createUser,
  verifyUser,
  createSession,
  getSession,
  deleteSession,
  cleanupExpiredSessions,
} from './db.js';

const execFileAsync = promisify(execFile);
const __dirname = path.dirname(fileURLToPath(import.meta.url));
const ROOT = path.resolve(__dirname, '..');
const PUBLIC_DIR = path.join(ROOT, 'public');
const OUT_DIR = path.join(ROOT, 'output');
const SORTED_DIR = path.join(ROOT, 'output_sorted');
const PAGE_URL = 'https://swcs.rajasthan.gov.in/ODOP/OneDistOneProduct/verifyCertificate';
const PORT = Number(process.env.PORT || 3000);

const sleep = ms => new Promise(resolve => setTimeout(resolve, ms));

function cookieHeader(response, current = '') {
  const parts = current ? current.split('; ').filter(Boolean) : [];
  const list = response.headers.getSetCookie?.() ?? (response.headers.get('set-cookie') ? [response.headers.get('set-cookie')] : []);
  for (const line of list) {
    const pair = line.split(';', 1)[0];
    const key = pair.split('=', 1)[0];
    const i = parts.findIndex(x => x.startsWith(`${key}=`));
    if (i >= 0) parts[i] = pair; else parts.push(pair);
  }
  return parts.join('; ');
}

async function request(url, options = {}, cookie = '', retries = 2) {
  const headers = new Headers(options.headers || {});
  headers.set('User-Agent', 'ODOP-Certificate-Downloader/1.0 (user-provided registration numbers)');
  headers.set('Accept', 'text/html,application/pdf,application/xhtml+xml,*/*');
  if (cookie) headers.set('Cookie', cookie);
  let lastErr;
  for (let attempt = 0; attempt <= retries; attempt++) {
    try {
      const response = await fetch(url, { ...options, headers, redirect: 'follow' });
      return { response, cookie: cookieHeader(response, cookie) };
    } catch (err) {
      const detail = err.cause?.code || err.cause?.message || '';
      lastErr = new Error(detail ? `${err.message} (${detail})` : err.message);
      if (attempt < retries) await sleep(1500 * (attempt + 1));
    }
  }
  throw lastErr;
}

async function getForm() {
  const { response, cookie } = await request(PAGE_URL);
  if (!response.ok) throw new Error(`Verification page returned HTTP ${response.status}`);
  const html = await response.text();
  const $ = load(html);
  const input = $('#ApplicationNumber');
  const form = input.closest('form');
  if (!input.length || !form.length) throw new Error('Could not find the Registration Number form (#ApplicationNumber). The site may have changed.');
  const action = new URL(form.attr('action') || PAGE_URL, PAGE_URL).href;
  const method = (form.attr('method') || 'GET').toUpperCase();
  const fields = {};
  form.find('input[type="hidden"], input[type="submit"]').each((_, el) => {
    const name = $(el).attr('name');
    if (name) fields[name] = $(el).attr('value') || '';
  });
  fields.ApplicationNumber = '';
  return { action, method, fields, cookie };
}

async function findCertificate(registration, form) {
  const fields = new URLSearchParams({ ...form.fields, ApplicationNumber: registration });
  const options = form.method === 'GET'
    ? {}
    : { method: form.method, headers: { 'Content-Type': 'application/x-www-form-urlencoded' }, body: fields.toString(), referrer: PAGE_URL };
  const url = form.method === 'GET' ? `${form.action}${form.action.includes('?') ? '&' : '?'}${fields}` : form.action;
  const { response, cookie } = await request(url, options, form.cookie);
  if (!response.ok) throw new Error(`Lookup returned HTTP ${response.status}`);
  const html = await response.text();
  const $ = load(html);
  const regUpper = registration.trim().toUpperCase();
  const row = $('tr').filter((_, tr) => $(tr).text().toUpperCase().includes(regUpper)).first();
  let href = row.find('a[href]').first().attr('href');
  if (!href) href = $('a[href*="/ODOP/Certificates/"]').first().attr('href');
  if (!href) {
    const status = row.text().replace(/\s+/g, ' ').trim();
    throw new Error(status ? `No certificate link found (result: ${status})` : 'No matching result or certificate link was returned');
  }
  return { url: new URL(href, PAGE_URL).href, cookie };
}

function safeFilename(value) {
  return value.replace(/[^a-z0-9._-]+/gi, '_').replace(/^\.+|\.+$/g, '') || 'certificate';
}

async function extractDistrictAndProductFromPdf(pdfPath) {
  try {
    const data = await fs.readFile(pdfPath);
    const parser = new PDFParse({ data });
    const res = await parser.getText();
    const text = (res.text || '').replace(/\r/g, '');
    const m = text.match(/District\s+and\s+Product\s+of\s+ODOP\s+Enterprise\s+Registration\s*\n\s*([^\n]+)\s*\n\s*([^\n]+)/i);
    if (m) {
      return {
        district: m[1].replace(/\s+/g, ' ').trim(),
        product: m[2].replace(/\s+/g, ' ').trim(),
      };
    }
    return { district: '', product: '' };
  } catch {
    return { district: '', product: '' };
  }
}

async function downloadOne(registration, form) {
  const result = await findCertificate(registration, form);
  const { response } = await request(result.url, {}, result.cookie);
  if (!response.ok) throw new Error(`PDF download returned HTTP ${response.status}`);
  const type = response.headers.get('content-type') || '';
  const bytes = Buffer.from(await response.arrayBuffer());
  if (!type.includes('pdf') && bytes.subarray(0, 5).toString() !== '%PDF-') {
    throw new Error('The response was not a PDF (session may have expired or certificate unavailable)');
  }
  const filename = `${safeFilename(registration)}.pdf`;
  await fs.writeFile(path.join(OUT_DIR, filename), bytes);
  return filename;
}

const ODOP_PATTERN = /\bODOP\s*\/\s*\d{4}\s*-\s*\d{2,4}\s*\/\s*\d+\b/i;

function parseWorkbook(workbook) {
  for (const sheetName of workbook.SheetNames) {
    const matrix = XLSX.utils.sheet_to_json(workbook.Sheets[sheetName], { header: 1, defval: '' });
    if (!matrix.length) continue;

    // 1. Score every column by how many cells match the ODOP certificate number pattern
    const colCounts = new Map();
    const firstMatchRow = new Map();
    let maxCols = 0;
    for (let r = 0; r < matrix.length; r++) {
      const row = matrix[r];
      if (row.length > maxCols) maxCols = row.length;
      for (let c = 0; c < row.length; c++) {
        const text = String(row[c] ?? '').trim();
        if (ODOP_PATTERN.test(text)) {
          colCounts.set(c, (colCounts.get(c) || 0) + 1);
          if (!firstMatchRow.has(c)) firstMatchRow.set(c, r);
        }
      }
    }

    let certColIdx = -1;
    let bestCount = 0;
    for (const [colIdx, count] of colCounts.entries()) {
      if (count > bestCount) {
        bestCount = count;
        certColIdx = colIdx;
      }
    }

    // 2. Find header row (above first data match, or first row matching header keywords)
    let headerRowIdx = -1;
    if (certColIdx >= 0) {
      const limit = Math.min(firstMatchRow.get(certColIdx), 15);
      for (let r = 0; r < limit; r++) {
        const joined = matrix[r].map(v => String(v ?? '').trim()).join(' ');
        if (/odop|name|district|enterprise|reg|cert/i.test(joined)) {
          headerRowIdx = r;
          break;
        }
      }
    } else {
      for (let r = 0; r < Math.min(matrix.length, 15); r++) {
        const idx = matrix[r].findIndex(cell => {
          const h = String(cell ?? '').trim();
          return /odop\s*(certificate|reg|registration|app|application|no|number)/i.test(h)
            || /registration\s*(number|no\.?|id)/i.test(h)
            || /certificate\s*(number|no\.?|id)/i.test(h)
            || /application\s*(number|no\.?|id)/i.test(h)
            || /\b(app|ref|reg|cert)\.?\s*(no\.?|number|id)\b/i.test(h)
            || /\b(certificate|registration|application)\b/i.test(h);
        });
        if (idx >= 0) {
          headerRowIdx = r;
          certColIdx = idx;
          break;
        }
      }
    }

    // 3. Last-resort fallback: if no pattern or header matched, pick the first non-serial column with data
    if (certColIdx < 0 && maxCols > 0) {
      const serialHeader = /^(s\.?\s*no\.?|sr\.?\s*no\.?|sl\.?\s*no\.?|serial|#)$/i;
      let fallbackCol = -1;
      for (let c = 0; c < maxCols; c++) {
        const headerText = String(matrix[0]?.[c] ?? '').trim();
        if (maxCols > 1 && serialHeader.test(headerText)) continue;
        const nonEmpty = matrix.slice(1).filter(row => String(row[c] ?? '').trim() !== '').length;
        if (nonEmpty > 0) {
          fallbackCol = c;
          break;
        }
      }
      if (fallbackCol < 0) fallbackCol = 0;
      certColIdx = fallbackCol;
      headerRowIdx = matrix.length > 1 ? 0 : -1;
    }

    if (certColIdx < 0) continue;

    const headers = headerRowIdx >= 0
      ? Array.from({ length: maxCols }, (_, i) => String(matrix[headerRowIdx][i] ?? '').trim())
      : Array.from({ length: maxCols }, (_, i) => `Column ${i + 1}`);

    const findHeader = regex => headers.findIndex((h, i) => i !== certColIdx && regex.test(h));
    const nameCol = findHeader(/participant|^name$|applicant/i);
    const entCol = findHeader(/enterprise|firm|company|business/i);
    const districtCol = findHeader(/district/i);
    const productCol = findHeader(/product/i);
    const statusCol = findHeader(/status/i);

    const startRow = headerRowIdx >= 0 ? headerRowIdx + 1 : 0;
    const seen = new Set();
    const rows = [];

    for (let r = startRow; r < matrix.length; r++) {
      const row = matrix[r];
      const rawVal = String(row[certColIdx] ?? '').trim();
      if (!rawVal) continue;

      const match = rawVal.match(ODOP_PATTERN);
      const registration = match ? match[0].replace(/\s+/g, '').toUpperCase() : rawVal;
      if (bestCount > 0 && !match) continue; // skip non-ODOP cells/headers when pattern matches exist

      const key = registration.toUpperCase();
      if (seen.has(key)) continue;
      seen.add(key);

      rows.push({
        registration,
        name: nameCol >= 0 ? String(row[nameCol] ?? '').trim() : '',
        enterprise: entCol >= 0 ? String(row[entCol] ?? '').trim() : '',
        district: districtCol >= 0 ? String(row[districtCol] ?? '').trim() : '',
        product: productCol >= 0 ? String(row[productCol] ?? '').trim() : '',
        status: statusCol >= 0 ? String(row[statusCol] ?? '').trim() : '',
      });
    }

    if (rows.length) {
      return {
        sheetName,
        certColumn: headers[certColIdx] || `Column ${certColIdx + 1}`,
        rows,
      };
    }
  }
  throw new Error('Could not find any ODOP certificate numbers (like ODOP/2025-26/1310) in this workbook.');
}

function readJsonBody(req, limitBytes = 20 * 1024 * 1024) {
  return new Promise((resolve, reject) => {
    const chunks = [];
    let size = 0;
    req.on('data', chunk => {
      size += chunk.length;
      if (size > limitBytes) {
        req.destroy();
        reject(new Error('Request body too large'));
        return;
      }
      chunks.push(chunk);
    });
    req.on('end', () => {
      try {
        const text = Buffer.concat(chunks).toString('utf8');
        resolve(text ? JSON.parse(text) : {});
      } catch (err) {
        reject(new Error('Invalid JSON payload'));
      }
    });
    req.on('error', reject);
  });
}

function sendJson(res, status, data, extraHeaders = {}) {
  res.writeHead(status, { 'Content-Type': 'application/json; charset=utf-8', ...extraHeaders });
  res.end(JSON.stringify(data));
}

function parseCookies(req) {
  const raw = req.headers.cookie || '';
  const out = {};
  for (const part of raw.split(';')) {
    const idx = part.indexOf('=');
    if (idx < 0) continue;
    const key = part.slice(0, idx).trim();
    const val = part.slice(idx + 1).trim();
    if (key) out[key] = decodeURIComponent(val);
  }
  return out;
}

function getAuthSession(req) {
  const cookies = parseCookies(req);
  return getSession(cookies.odop_session);
}

function sessionCookieHeader(token, maxAgeSec = 24 * 60 * 60) {
  return `odop_session=${encodeURIComponent(token)}; HttpOnly; Path=/; SameSite=Lax; Max-Age=${maxAgeSec}`;
}

setInterval(() => {
  try { cleanupExpiredSessions(); } catch {}
}, 30 * 60 * 1000).unref();

async function listDownloadedFiles() {
  try {
    const entries = await fs.readdir(OUT_DIR);
    return entries.filter(f => f.toLowerCase().endsWith('.pdf'));
  } catch {
    return [];
  }
}

const server = http.createServer(async (req, res) => {
  const url = new URL(req.url || '/', `http://localhost:${PORT}`);

  try {
    if (req.method === 'GET' && url.pathname === '/') {
      const html = await fs.readFile(path.join(PUBLIC_DIR, 'index.html'), 'utf8');
      res.writeHead(200, { 'Content-Type': 'text/html; charset=utf-8' });
      res.end(html);
      return;
    }

    // Auth routes (public)
    if (req.method === 'GET' && url.pathname === '/api/auth/me') {
      const session = getAuthSession(req);
      if (!session) {
        sendJson(res, 401, { error: 'Not authenticated' });
        return;
      }
      sendJson(res, 200, { username: session.username, role: session.role });
      return;
    }

    if (req.method === 'POST' && url.pathname === '/api/auth/register') {
      const { username, password } = await readJsonBody(req);
      try {
        const user = createUser(username, password, 'user');
        const session = createSession(user);
        sendJson(
          res,
          201,
          { username: user.username, role: user.role },
          { 'Set-Cookie': sessionCookieHeader(session.token) }
        );
      } catch (err) {
        sendJson(res, 400, { error: err.message });
      }
      return;
    }

    if (req.method === 'POST' && url.pathname === '/api/auth/login') {
      const { username, password } = await readJsonBody(req);
      const user = verifyUser(username, password);
      if (!user) {
        sendJson(res, 401, { error: 'Invalid username or password.' });
        return;
      }
      const session = createSession(user);
      sendJson(
        res,
        200,
        { username: user.username, role: user.role },
        { 'Set-Cookie': sessionCookieHeader(session.token) }
      );
      return;
    }

    if (req.method === 'POST' && url.pathname === '/api/auth/logout') {
      const cookies = parseCookies(req);
      if (cookies.odop_session) deleteSession(cookies.odop_session);
      sendJson(res, 200, { ok: true }, { 'Set-Cookie': sessionCookieHeader('', 0) });
      return;
    }

    // Protect all API endpoints below
    if (url.pathname.startsWith('/api/')) {
      const session = getAuthSession(req);
      if (!session) {
        sendJson(res, 401, { error: 'Please log in to use this tool.' });
        return;
      }
    }

    if (req.method === 'POST' && url.pathname === '/api/upload') {
      const { filename, data } = await readJsonBody(req);
      if (!data) {
        sendJson(res, 400, { error: 'No file data received.' });
        return;
      }
      const buffer = Buffer.from(data, 'base64');
      const workbook = XLSX.read(buffer, { type: 'buffer' });
      const parsed = parseWorkbook(workbook);
      const existing = new Set(await listDownloadedFiles());
      const rows = parsed.rows.map(r => {
        const pdfName = `${safeFilename(r.registration)}.pdf`;
        return { ...r, downloaded: existing.has(pdfName), filename: existing.has(pdfName) ? pdfName : null };
      });
      sendJson(res, 200, { source: filename || 'Uploaded file', ...parsed, rows });
      return;
    }

    if (req.method === 'POST' && url.pathname === '/api/download') {
      const body = await readJsonBody(req);
      const registrations = Array.isArray(body.registrations)
        ? body.registrations.map(x => String(x || '').trim()).filter(Boolean)
        : [];
      const metaMap = new Map();
      if (Array.isArray(body.rows)) {
        for (const item of body.rows) {
          const key = String(item.registration || '').trim().toUpperCase();
          if (key) metaMap.set(key, item);
        }
      }
      const concurrency = Math.max(1, Math.min(5, Number(body.concurrency || 3)));
      const delayMs = Math.max(0, Number(body.delayMs ?? 500));

      if (!registrations.length) {
        sendJson(res, 400, { error: 'No registration numbers selected.' });
        return;
      }

      await fs.mkdir(OUT_DIR, { recursive: true });
      await fs.mkdir(SORTED_DIR, { recursive: true });
      res.writeHead(200, {
        'Content-Type': 'application/x-ndjson; charset=utf-8',
        'Cache-Control': 'no-cache',
        'Connection': 'keep-alive',
      });

      const emit = obj => {
        if (!res.writableEnded) res.write(JSON.stringify(obj) + '\n');
      };

      emit({ type: 'start', total: registrations.length, concurrency, delayMs });

      let form;
      try {
        form = await getForm();
      } catch (err) {
        emit({ type: 'error', message: `Failed to load verification page: ${err.message}` });
        res.end();
        return;
      }

      let next = 0;
      let okCount = 0;
      let failCount = 0;
      const failures = [];
      let aborted = false;
      res.on('close', () => {
        if (!res.writableEnded) aborted = true;
      });

      const existingFiles = new Set(await listDownloadedFiles());

      async function placeInSortedFolder(filename, meta) {
        const pdfPath = path.join(OUT_DIR, filename);
        const fromPdf = await extractDistrictAndProductFromPdf(pdfPath);
        const districtRaw = fromPdf.district || String(meta.district || '').trim() || 'Unknown_District';
        const productRaw = (fromPdf.product || String(meta.product || '').trim())
          .replace(/^ODOP\s*PRODUCT\s*\/\s*/i, '');
        const district = safeFilename(districtRaw);
        const product = safeFilename(productRaw || 'Unknown_Product');
        const sortedTargetDir = path.join(SORTED_DIR, district, product);
        await fs.mkdir(sortedTargetDir, { recursive: true });
        await fs.copyFile(pdfPath, path.join(sortedTargetDir, filename));
        return `${district}/${product}`;
      }

      async function worker() {
        while (next < registrations.length && !aborted) {
          const registration = registrations[next++];
          const expectedName = `${safeFilename(registration)}.pdf`;
          const meta = metaMap.get(registration.toUpperCase()) || {};

          if (existingFiles.has(expectedName)) {
            let folder = '';
            try {
              folder = await placeInSortedFolder(expectedName, meta);
            } catch {}
            okCount++;
            emit({ type: 'progress', registration, status: 'ok', filename: expectedName, skipped: true, folder });
            continue;
          }

          emit({ type: 'progress', registration, status: 'downloading' });
          try {
            const filename = await downloadOne(registration, form);
            const folder = await placeInSortedFolder(filename, meta);
            existingFiles.add(filename);
            okCount++;
            emit({ type: 'progress', registration, status: 'ok', filename, folder });
          } catch (err) {
            failCount++;
            failures.push({ registration, reason: err.message });
            emit({ type: 'progress', registration, status: 'fail', reason: err.message });
          }
          if (delayMs && !aborted) await sleep(delayMs);
        }
      }

      await Promise.all(Array.from({ length: Math.min(concurrency, registrations.length) }, worker));

      if (failures.length) {
        const report = path.join(OUT_DIR, 'failed.csv');
        await fs.writeFile(
          report,
          'registration_number,reason\n' +
            failures.map(x => `"${x.registration.replaceAll('"', '""')}","${x.reason.replaceAll('"', '""')}"`).join('\n') +
            '\n'
        );
      }

      emit({ type: 'done', ok: okCount, fail: failCount, total: registrations.length, outputDir: OUT_DIR });
      res.end();
      return;
    }

    if (req.method === 'POST' && url.pathname === '/api/sort') {
      const body = await readJsonBody(req);
      const items = Array.isArray(body.rows) ? body.rows : [];
      const existing = new Set(await listDownloadedFiles());
      if (!existing.size) {
        sendJson(res, 400, { error: 'No downloaded PDFs found in output/ yet.' });
        return;
      }
      await fs.rm(SORTED_DIR, { recursive: true, force: true });
      await fs.mkdir(SORTED_DIR, { recursive: true });
      let copied = 0;
      const summary = {};
      for (const item of items) {
        const reg = String(item.registration || '').trim();
        if (!reg) continue;
        const pdfName = `${safeFilename(reg)}.pdf`;
        if (!existing.has(pdfName)) continue;
        const district = safeFilename(String(item.district || '').trim() || 'Unknown_District');
        const productRaw = String(item.product || '').trim().replace(/^ODOP\s*PRODUCT\s*\/\s*/i, '');
        const product = safeFilename(productRaw || 'Unknown_Product');
        const targetDir = path.join(SORTED_DIR, district, product);
        await fs.mkdir(targetDir, { recursive: true });
        await fs.copyFile(path.join(OUT_DIR, pdfName), path.join(targetDir, pdfName));
        copied++;
        const key = `${district} / ${product}`;
        summary[key] = (summary[key] || 0) + 1;
      }
      sendJson(res, 200, { copied, sortedDir: SORTED_DIR, summary });
      return;
    }

    if (req.method === 'POST' && url.pathname === '/api/clear-pdfs') {
      const files = await listDownloadedFiles();
      let freedBytes = 0;
      for (const f of files) {
        try {
          const stat = await fs.stat(path.join(OUT_DIR, f));
          freedBytes += stat.size;
        } catch {}
      }
      await fs.rm(OUT_DIR, { recursive: true, force: true });
      await fs.rm(SORTED_DIR, { recursive: true, force: true });
      await fs.mkdir(OUT_DIR, { recursive: true });
      await fs.mkdir(SORTED_DIR, { recursive: true });
      sendJson(res, 200, { ok: true, deletedCount: files.length, freedBytes });
      return;
    }

    if (req.method === 'GET' && url.pathname === '/api/zip') {
      let sourceDir = SORTED_DIR;
      let zipName = 'odop_certificates_by_district_product.zip';
      try {
        const entries = await fs.readdir(SORTED_DIR);
        if (!entries.length) sourceDir = OUT_DIR;
      } catch {
        sourceDir = OUT_DIR;
      }
      try {
        await fs.access(sourceDir);
      } catch {
        sendJson(res, 400, { error: 'No downloaded PDFs found yet.' });
        return;
      }
      const zipPath = path.join(ROOT, zipName);
      await fs.rm(zipPath, { force: true });
      if (process.platform === 'win32') {
        await execFileAsync('powershell.exe', [
          '-NoProfile',
          '-Command',
          `Compress-Archive -Path '${sourceDir}\\*' -DestinationPath '${zipPath}' -Force`,
        ]);
      } else {
        try {
          await execFileAsync('zip', ['-r', '-q', zipPath, '.'], { cwd: sourceDir });
        } catch {
          const baseName = zipPath.replace(/\.zip$/i, '');
          await execFileAsync('python3', [
            '-c',
            'import shutil, sys; shutil.make_archive(sys.argv[1], "zip", sys.argv[2])',
            baseName,
            sourceDir,
          ]);
        }
      }
      const data = await fs.readFile(zipPath);
      await fs.rm(zipPath, { force: true });
      res.writeHead(200, {
        'Content-Type': 'application/zip',
        'Content-Disposition': `attachment; filename="${zipName}"`,
      });
      res.end(data);
      return;
    }

    if (req.method === 'GET' && url.pathname.startsWith('/api/file/')) {
      const name = path.basename(decodeURIComponent(url.pathname.slice('/api/file/'.length)));
      if (!name.toLowerCase().endsWith('.pdf')) {
        sendJson(res, 400, { error: 'Invalid file type.' });
        return;
      }
      const filePath = path.join(OUT_DIR, name);
      const data = await fs.readFile(filePath);
      res.writeHead(200, {
        'Content-Type': 'application/pdf',
        'Content-Disposition': `inline; filename="${name}"`,
      });
      res.end(data);
      return;
    }

    sendJson(res, 404, { error: 'Not found' });
  } catch (err) {
    sendJson(res, 500, { error: err.message || 'Internal server error' });
  }
});

server.listen(PORT, '127.0.0.1', () => {
  console.log(`ODOP Certificate Downloader UI running at http://localhost:${PORT}`);
  console.log(`PDFs will be saved to: ${OUT_DIR}`);
});
