#!/usr/bin/env node

/*
Resend passwords for users listed in an .xlsx file by resetting their password
and emailing the new password (throttled to avoid Mailtrap rate limits).

Usage:
  node scripts/reset-password-and-send-from-xlsx.js "C:\\Users\\Luu\\Downloads\\user.xlsx"

Env:
  MONGO_URI (default: mongodb://localhost:27017/NNPTUD-S3)
  MAIL_DELAY_MS (default: 1200)
  MAIL_RETRIES (default: 5)
  MAIL_RETRY_DELAY_MS (default: 1200)
*/

const fs = require('fs');
const path = require('path');
const crypto = require('crypto');
const exceljs = require('exceljs');
const mongoose = require('mongoose');

const userModel = require('../schemas/users');
const { sendPasswordMail } = require('../utils/mailHandler');

function generatePassword16() {
  return crypto.randomBytes(24).toString('base64url').slice(0, 16);
}

function normalizeCellValue(v) {
  if (v === null || v === undefined) return '';
  if (typeof v === 'string') return v.trim();
  if (typeof v === 'number') return String(v).trim();
  if (typeof v === 'object') {
    if (v.result !== undefined && v.result !== null) return String(v.result).trim();
    if (typeof v.text === 'string') return v.text.trim();
  }
  return String(v).trim();
}

function isValidEmail(email) {
  return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email);
}

function sleep(ms) {
  return new Promise((resolve) => setTimeout(resolve, ms));
}

async function sendPasswordMailWithRetry(to, username, password) {
  const maxRetries = Number.parseInt(process.env.MAIL_RETRIES || '5', 10);
  let delayMs = Number.parseInt(process.env.MAIL_RETRY_DELAY_MS || '1200', 10);
  for (let attempt = 0; attempt <= maxRetries; attempt++) {
    try {
      return await sendPasswordMail(to, username, password);
    } catch (e) {
      const msg = (e && e.message) ? e.message : String(e);
      const isRateLimit = msg.includes('Too many emails per second');
      if (attempt >= maxRetries || !isRateLimit) throw e;
      await sleep(delayMs);
      delayMs = Math.min(delayMs * 2, 30000);
    }
  }
}

async function main() {
  const filePath = process.argv[2];
  if (!filePath) {
    console.error('Missing file path. Example: node scripts/reset-password-and-send-from-xlsx.js "C:\\\\path\\\\user.xlsx"');
    process.exit(2);
  }

  const resolved = path.resolve(filePath);
  if (!fs.existsSync(resolved)) {
    console.error(`File not found: ${resolved}`);
    process.exit(2);
  }

  const mongoUri = process.env.MONGO_URI || 'mongodb://localhost:27017/NNPTUD-S3';
  await mongoose.connect(mongoUri);

  try {
    const wb = new exceljs.Workbook();
    await wb.xlsx.readFile(resolved);
    const ws = wb.worksheets[0];
    if (!ws) {
      console.error('Excel file has no worksheets.');
      process.exit(2);
    }

    const headerRow = ws.getRow(1);
    const header = [];
    for (let c = 1; c <= headerRow.cellCount; c++) {
      header.push(normalizeCellValue(headerRow.getCell(c).value).toLowerCase());
    }
    const uIdx = header.indexOf('username');
    const eIdx = header.indexOf('email');
    const startRow = (uIdx >= 0 || eIdx >= 0) ? 2 : 1;

    const perMailDelayMs = Number.parseInt(process.env.MAIL_DELAY_MS || '1200', 10);
    const results = [];
    let total = 0;

    for (let r = startRow; r <= ws.rowCount; r++) {
      const row = ws.getRow(r);
      const username = normalizeCellValue(row.getCell((uIdx >= 0 ? uIdx + 1 : 1)).value);
      const email = normalizeCellValue(row.getCell((eIdx >= 0 ? eIdx + 1 : 2)).value);
      if (!username && !email) continue;
      total++;

      if (!username || !email || !isValidEmail(email)) {
        results.push({ row: r, ok: false, reason: 'invalid username/email in file' });
        continue;
      }

      const user = await userModel.findOne({ isDeleted: false, $or: [{ username }, { email: email.toLowerCase() }] });
      if (!user) {
        results.push({ row: r, ok: false, reason: 'user not found in DB' });
        continue;
      }

      const newPassword = generatePassword16();
      try {
        user.password = newPassword;
        await user.save(); // pre-save hook will hash
      } catch (e) {
        results.push({ row: r, ok: false, reason: `reset failed: ${e.message}` });
        continue;
      }

      try {
        await sendPasswordMailWithRetry(user.email, user.username, newPassword);
        if (perMailDelayMs > 0) await sleep(perMailDelayMs);
        results.push({ row: r, ok: true, userId: String(user._id), emailSent: true });
      } catch (e) {
        results.push({ row: r, ok: true, userId: String(user._id), emailSent: false, emailError: e.message });
      }
    }

    console.log(`Processed: ${total}. OK: ${results.filter(x => x.ok).length}. Failed: ${results.filter(x => !x.ok).length}.`);
    console.table(results.slice(0, 50));
    if (results.length > 50) console.log(`(Only showing first 50 results; total = ${results.length})`);
  } finally {
    await mongoose.disconnect();
  }
}

main().catch((e) => {
  console.error(e);
  process.exit(1);
});

