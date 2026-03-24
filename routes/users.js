var express = require("express");
var router = express.Router();
let { CreateUserValidator, validationResult } = require('../utils/validatorHandler')
let userModel = require("../schemas/users");
let userController = require('../controllers/users')
let { CheckLogin, CheckRole } = require('../utils/authHandler')
let { uploadUserImport } = require('../utils/uploadHandler')
let exceljs = require('exceljs')
let path = require('path')
let fs = require('fs')
let crypto = require('crypto')
let roleModel = require('../schemas/roles')
let { sendPasswordMail } = require('../utils/mailHandler')

function generatePassword16() {
  // base64url gives [A-Za-z0-9_-], then truncate to 16 chars
  return crypto.randomBytes(24).toString('base64url').slice(0, 16);
}

function normalizeCellValue(v) {
  if (v === null || v === undefined) return '';
  if (typeof v === 'string') return v.trim();
  if (typeof v === 'number') return String(v).trim();
  // exceljs may return rich objects for some cell types; try common shapes
  if (typeof v === 'object') {
    // formula cells: {formula, result}
    if (v.result !== undefined && v.result !== null) return String(v.result).trim();
    if (typeof v.text === 'string') return v.text.trim();
  }
  return String(v).trim();
}

function parseSimpleCsv(content) {
  // Minimal CSV parser for "username,email" without complex quoting rules.
  // Accepts either comma or semicolon separators.
  let lines = content
    .split(/\r?\n/)
    .map(l => l.trim())
    .filter(l => l.length > 0);
  if (lines.length === 0) return { header: [], rows: [] };

  let sep = lines[0].includes(';') && !lines[0].includes(',') ? ';' : ',';
  let header = lines[0].split(sep).map(x => x.trim().toLowerCase());
  let rows = lines.slice(1).map(line => line.split(sep).map(x => x.trim()));
  return { header, rows };
}

router.get("/", CheckLogin, CheckRole("ADMIN", "MODERATOR"), async function (req, res, next) {
  let users = await userModel
    .find({ isDeleted: false })
    .populate({
      path: 'role',
      select: 'name'
    })
  res.send(users);
});

// Import users from .xlsx/.csv file.
// Expected columns: username, email (header is optional; if missing, assumes col 1=username, col 2=email).
router.post("/import", CheckLogin, CheckRole("ADMIN"), uploadUserImport.single('file'), async function (req, res, next) {
  if (!req.file) {
    res.status(400).send({ message: "file khong duoc rong" })
    return;
  }

  let filePath = path.join(__dirname, '../uploads', req.file.filename)
  let lowerName = (req.file.originalname || '').toLowerCase();
  let isCsv = (req.file.mimetype === 'text/csv') || lowerName.endsWith('.csv');

  try {
    let roleUser = await roleModel.findOne({
      isDeleted: false,
      name: { $regex: /^user$/i }
    })
    if (!roleUser) {
      res.status(400).send({ message: "role user khong ton tai (name = USER/user)" })
      return;
    }

    let rows = [];
    if (isCsv) {
      let content = fs.readFileSync(filePath, 'utf8');
      let parsed = parseSimpleCsv(content);
      let uIdx = parsed.header.indexOf('username');
      let eIdx = parsed.header.indexOf('email');
      parsed.rows.forEach((cols, i) => {
        let username = (uIdx >= 0 ? cols[uIdx] : cols[0]) || '';
        let email = (eIdx >= 0 ? cols[eIdx] : cols[1]) || '';
        rows.push({ rowNumber: i + 2, username: (username || '').trim(), email: (email || '').trim() });
      })
    } else {
      let workBook = new exceljs.Workbook()
      await workBook.xlsx.readFile(filePath)
      let worksheet = workBook.worksheets[0];
      if (!worksheet) {
        res.status(400).send({ message: "file excel khong hop le" })
        return;
      }

      // Detect header row (row 1)
      let headerRow = worksheet.getRow(1);
      let header = [];
      for (let c = 1; c <= headerRow.cellCount; c++) {
        header.push(normalizeCellValue(headerRow.getCell(c).value).toLowerCase());
      }
      let uIdx = header.indexOf('username');
      let eIdx = header.indexOf('email');
      let startIndex = (uIdx >= 0 || eIdx >= 0) ? 2 : 1;

      for (let r = startIndex; r <= worksheet.rowCount; r++) {
        let row = worksheet.getRow(r);
        let username = normalizeCellValue(row.getCell((uIdx >= 0 ? uIdx + 1 : 1)).value);
        let email = normalizeCellValue(row.getCell((eIdx >= 0 ? eIdx + 1 : 2)).value);
        if (username.length === 0 && email.length === 0) continue;
        rows.push({ rowNumber: r, username, email });
      }
    }

    let result = [];
    for (let item of rows) {
      let errors = [];
      if (!item.username) errors.push("username khong duoc de trong")
      if (!item.email) errors.push("email khong duoc de trong")
      // very lightweight email check
      if (item.email && !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(item.email)) errors.push("email sai dinh dang")

      if (errors.length === 0) {
        let exists = await userModel.exists({
          isDeleted: false,
          $or: [{ username: item.username }, { email: item.email.toLowerCase() }]
        })
        if (exists) errors.push("username hoac email da ton tai")
      }

      if (errors.length > 0) {
        result.push({ row: item.rowNumber, success: false, errors })
        continue;
      }

      let password = generatePassword16();
      let createdUser;
      try {
        createdUser = new userModel({
          username: item.username,
          email: item.email,
          password: password,
          role: roleUser._id,
          status: true,
        })
        await createdUser.save()
      } catch (e) {
        result.push({ row: item.rowNumber, success: false, errors: [e.message] })
        continue;
      }

      try {
        await sendPasswordMail(createdUser.email, createdUser.username, password);
        result.push({ row: item.rowNumber, success: true, userId: createdUser._id, emailSent: true })
      } catch (e) {
        // Account created, but email failed.
        result.push({ row: item.rowNumber, success: true, userId: createdUser._id, emailSent: false, emailError: e.message })
      }
    }

    res.send({
      total: rows.length,
      created: result.filter(r => r.success).length,
      failed: result.filter(r => !r.success).length,
      result
    })
  } catch (err) {
    res.status(400).send({ message: err.message });
  } finally {
    try { fs.unlinkSync(filePath) } catch (e) { }
  }
});

router.get("/:id",CheckLogin,CheckRole("ADMIN"), async function (req, res, next) {
  try {
    let result = await userModel
      .find({ _id: req.params.id, isDeleted: false })
    if (result.length > 0) {
      res.send(result);
    }
    else {
      res.status(404).send({ message: "id not found" });
    }
  } catch (error) {
    res.status(404).send({ message: "id not found" });
  }
});

router.post("/", CreateUserValidator, validationResult, async function (req, res, next) {
  try {
    let newItem = await userController.CreateAnUser(
      req.body.username, req.body.password, req.body.email, req.body.role
    )
    res.send(newItem);
  } catch (err) {
    res.status(400).send({ message: err.message });
  }
});

router.put("/:id", async function (req, res, next) {
  try {
    let id = req.params.id;
    let updatedItem = await
      userModel.findByIdAndUpdate(id, req.body, { new: true });

    if (!updatedItem) return res.status(404).send({ message: "id not found" });

    let populated = await userModel
      .findById(updatedItem._id)
    res.send(populated);
  } catch (err) {
    res.status(400).send({ message: err.message });
  }
});

router.delete("/:id", async function (req, res, next) {
  try {
    let id = req.params.id;
    let updatedItem = await userModel.findByIdAndUpdate(
      id,
      { isDeleted: true },
      { new: true }
    );
    if (!updatedItem) {
      return res.status(404).send({ message: "id not found" });
    }
    res.send(updatedItem);
  } catch (err) {
    res.status(400).send({ message: err.message });
  }
});

module.exports = router;
