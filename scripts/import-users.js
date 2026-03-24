#!/usr/bin/env node

/*
Usage:
  node scripts/import-users.js "C:\\Users\\Luu\\Downloads\\user.xlsx"

Expected columns:
  username, email
Header row is optional; if missing, assumes col1=username, col2=email.

Env (SMTP):
  MAIL_HOST, MAIL_PORT, MAIL_SECURE, MAIL_USER, MAIL_PASS, MAIL_FROM

Env (Mongo):
  MONGO_URI (default: mongodb://localhost:27017/NNPTUD-S3)
*/

const fs = require('fs');
const path = require('path');
const crypto = require('crypto');
const exceljs = require('exceljs');
const mongoose = require('mongoose');

const userModel = require('../schemas/users');
const roleModel = require('../schemas/roles');
const { sendPasswordMail } = require('../utils/mailHandler');

function generatePassword16() {
  return crypto.randomBytes(24).toString('base64url').slice(0, 16);
}

function normalizeCellValue(v) {
  if (v === null || v === undefined) return '';
  if (typeof v === 'string') return v.trim();
  if (typeof v === 'number') return String(v).trim();
  if (typeof v === 'object') {
    // exceljs formula cells: { formula: '...', result: '...' }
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
    console.error('Missing file path. Example: node scripts/import-users.js "C:\\\\path\\\\user.xlsx"');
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
    let roleUser = await roleModel.findOne({
      isDeleted: false,
      name: { $regex: /^user$/i },
    });
    if (!roleUser) {
      // Auto-seed minimal USER role to unblock imports on fresh DBs.
      roleUser = await roleModel.create({
        name: 'USER',
        description: 'Default user role',
      });
      console.log('Created role:', roleUser.name);
    }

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

    const results = [];
    let totalRows = 0;
    const perMailDelayMs = Number.parseInt(process.env.MAIL_DELAY_MS || '1200', 10);

    for (let r = startRow; r <= ws.rowCount; r++) {
      const row = ws.getRow(r);
      const username = normalizeCellValue(row.getCell((uIdx >= 0 ? uIdx + 1 : 1)).value);
      const email = normalizeCellValue(row.getCell((eIdx >= 0 ? eIdx + 1 : 2)).value);

      if (!username && !email) continue;
      totalRows++;

      const errors = [];
      if (!username) errors.push('username empty');
      if (!email) errors.push('email empty');
      if (email && !isValidEmail(email)) errors.push('email invalid');

      if (errors.length === 0) {
        const exists = await userModel.exists({
          isDeleted: false,
          $or: [{ username }, { email: email.toLowerCase() }],
        });
        if (exists) errors.push('username/email exists');
      }

      if (errors.length > 0) {
        results.push({ row: r, ok: false, reason: errors.join(', ') });
        continue;
      }

      const password = generatePassword16();
      let created;
      try {
        created = new userModel({
          username,
          email,
          password,
          role: roleUser._id,
          status: true,
        });
        await created.save();
      } catch (e) {
        results.push({ row: r, ok: false, reason: `create failed: ${e.message}` });
        continue;
      }

      try {
        await sendPasswordMailWithRetry(created.email, created.username, password);
        if (perMailDelayMs > 0) await sleep(perMailDelayMs);
        results.push({ row: r, ok: true, userId: String(created._id), emailSent: true });
      } catch (e) {
        results.push({ row: r, ok: true, userId: String(created._id), emailSent: false, emailError: e.message });
      }
    }

    const createdCount = results.filter(x => x.ok).length;
    const failedCount = results.filter(x => !x.ok).length;
    const emailFailed = results.filter(x => x.ok && x.emailSent === false).length;

    console.log(`Imported rows: ${totalRows}. Created: ${createdCount}. Failed: ${failedCount}. Email failed: ${emailFailed}.`);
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
