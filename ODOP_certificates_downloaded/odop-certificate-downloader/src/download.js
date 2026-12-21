import fs from 'node:fs/promises';
import path from 'node:path';
import process from 'node:process';
import { load } from 'cheerio';
import XLSX from 'xlsx';

const PAGE_URL = 'https://swcs.rajasthan.gov.in/ODOP/OneDistOneProduct/verifyCertificate';
const DEFAULT_INPUT = '../ODOP_Applications.xlsx';
const OUT_DIR = 'output';
const concurrency = Math.max(1, Math.min(5, Number(process.env.CONCURRENCY || 3)));
const delayMs = Math.max(0, Number(process.env.DELAY_MS || 500));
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

async function request(url, options = {}, cookie = '') {
  const headers = new Headers(options.headers || {});
  headers.set('User-Agent', 'ODOP-Certificate-Downloader/1.0 (user-provided registration numbers)');
  headers.set('Accept', 'text/html,application/pdf,application/xhtml+xml,*/*');
  if (cookie) headers.set('Cookie', cookie);
  const response = await fetch(url, { ...options, headers, redirect: 'follow' });
  return { response, cookie: cookieHeader(response, cookie) };
}

async function readInput(file) {
  if (/\.xlsx?$/i.test(file)) {
    const workbook = XLSX.readFile(file);
    for (const sheetName of workbook.SheetNames) {
      const rows = XLSX.utils.sheet_to_json(workbook.Sheets[sheetName], { defval: '' });
      const headers = rows.length ? Object.keys(rows[0]) : [];
      const column = headers.find(key => key.trim().toLowerCase() === 'odop certificate no.')
        || headers.find(key => /registration\s*(number|no\.?)/i.test(key));
      if (!column) continue;
      return rows.map(row => String(row[column] ?? '').trim()).filter(Boolean);
    }
    throw new Error('Excel workbook must contain a column named "ODOP Certificate No." (or Registration Number).');
  }
  const raw = await fs.readFile(file, 'utf8');
  const seen = new Set();
  return raw.split(/\r?\n/).map(line => line.trim()).filter(line => line && !line.startsWith('#'))
    .map(line => line.split(/[\t,;]/)[0].trim().replace(/^"|"$/g, ''))
    .filter(value => value && !/^registration(number)?$/i.test(value))
    .filter(value => { const key = value.toUpperCase(); if (seen.has(key)) return false; seen.add(key); return true; });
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
  const row = $('tr').filter((_, tr) => $(tr).text().includes(registration)).first();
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

async function downloadOne(registration, form) {
  const result = await findCertificate(registration, form);
  const { response } = await request(result.url, {}, result.cookie);
  if (!response.ok) throw new Error(`PDF download returned HTTP ${response.status}`);
  const type = response.headers.get('content-type') || '';
  const bytes = Buffer.from(await response.arrayBuffer());
  if (!type.includes('pdf') && bytes.subarray(0, 5).toString() !== '%PDF-') {
    throw new Error('The response was not a PDF (the page may require a refreshed session or the certificate may be unavailable)');
  }
  const output = path.join(OUT_DIR, `${safeFilename(registration)}.pdf`);
  await fs.writeFile(output, bytes);
  return output;
}

async function main() {
  const inputFile = process.argv[2] || DEFAULT_INPUT;
  let registrations;
  try { registrations = await readInput(inputFile); }
  catch (error) { console.error(`Cannot read ${inputFile}: ${error.message}`); process.exitCode = 1; return; }
  if (!registrations.length) { console.error(`No registration numbers found in ${inputFile}.`); process.exitCode = 1; return; }
  await fs.mkdir(OUT_DIR, { recursive: true });
  console.log(`Found ${registrations.length} registration number(s); downloading with concurrency ${concurrency}.`);
  const form = await getForm();
  const failures = [];
  let next = 0;
  async function worker() {
    while (next < registrations.length) {
      const registration = registrations[next++];
      try {
        const file = await downloadOne(registration, form);
        console.log(`OK   ${registration} -> ${file}`);
      } catch (error) {
        failures.push({ registration, reason: error.message });
        console.error(`FAIL ${registration}: ${error.message}`);
      }
      if (delayMs) await sleep(delayMs);
    }
  }
  await Promise.all(Array.from({ length: Math.min(concurrency, registrations.length) }, worker));
  if (failures.length) {
    const report = path.join(OUT_DIR, 'failed.csv');
    await fs.writeFile(report, 'registration_number,reason\n' + failures.map(x => `"${x.registration.replaceAll('"', '""')}","${x.reason.replaceAll('"', '""')}"`).join('\n') + '\n');
    console.log(`Finished with ${failures.length} failure(s). See ${report}.`);
    process.exitCode = 1;
  } else console.log('All certificates downloaded successfully.');
}

main().catch(error => { console.error(error.message); process.exitCode = 1; });
