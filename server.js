const express = require("express");
const session = require("express-session");
const path = require("path");
const fs = require("fs");
const multer = require("multer");
const Database = require("better-sqlite3");
const bcrypt = require("bcryptjs");
const ExcelJS = require("exceljs");
const dayjs = require("dayjs");
const customParseFormat = require("dayjs/plugin/customParseFormat");
dayjs.extend(customParseFormat);

const app = express();
const PORT = process.env.PORT || 3000;

// ---------- DB SETUP ----------
const db = new Database(path.join(__dirname, "school.db"));
db.pragma("journal_mode = WAL");

db.exec(`
CREATE TABLE IF NOT EXISTS users (
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  username TEXT UNIQUE NOT NULL,
  password TEXT NOT NULL,
  role TEXT NOT NULL DEFAULT 'staff'
);

CREATE TABLE IF NOT EXISTS students (
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  location TEXT NOT NULL,
  class TEXT NOT NULL,
  section TEXT NOT NULL,
  first_name TEXT NOT NULL,
  middle_name TEXT,
  last_name TEXT NOT NULL,
  house TEXT NOT NULL,
  roll_number TEXT NOT NULL,
  admission_number TEXT NOT NULL UNIQUE,
  dob TEXT NOT NULL,
  father_name TEXT NOT NULL,
  mother_name TEXT NOT NULL,
  mobile_number TEXT NOT NULL,
  address TEXT NOT NULL,
  photo TEXT,
  created_at TEXT DEFAULT CURRENT_TIMESTAMP,
  updated_at TEXT DEFAULT CURRENT_TIMESTAMP
);
`);

// seed default admin user
const existing = db.prepare("SELECT * FROM users WHERE username = ?").get("admin");
if (!existing) {
  const hash = bcrypt.hashSync("admin123", 10);
  db.prepare("INSERT INTO users (username, password, role) VALUES (?, ?, ?)").run("admin", hash, "admin");
  console.log("Default admin created -> username: admin | password: admin123");
}

// ---------- MIDDLEWARE ----------
app.use(express.json());
app.use(express.urlencoded({ extended: true }));
app.use(express.static(path.join(__dirname, "public")));
app.use("/uploads", express.static(path.join(__dirname, "uploads")));

app.use(session({
  secret: "school-secret-key-change-me",
  resave: false,
  saveUninitialized: false,
  cookie: { maxAge: 1000 * 60 * 60 * 8 }
}));

function requireAuth(req, res, next) {
  if (req.session && req.session.userId) return next();
  return res.status(401).json({ error: "Not authenticated" });
}

// ---------- FILE UPLOAD ----------
const storage = multer.diskStorage({
  destination: (req, file, cb) => cb(null, path.join(__dirname, "uploads")),
  filename: (req, file, cb) => {
    const ext = path.extname(file.originalname) || ".jpg";
    cb(null, "photo_" + Date.now() + "_" + Math.round(Math.random() * 1e6) + ext);
  }
});
const upload = multer({
  storage,
  limits: { fileSize: 5 * 1024 * 1024 },
  fileFilter: (req, file, cb) => {
    if (file.mimetype.startsWith("image/")) cb(null, true);
    else cb(new Error("Only image files are allowed"));
  }
});

const bulkUpload = multer({
  storage: multer.memoryStorage(),
  limits: { fileSize: 10 * 1024 * 1024 },
  fileFilter: (req, file, cb) => {
    const okExt = /\.(xlsx|xls)$/i.test(file.originalname);
    if (okExt) cb(null, true);
    else cb(new Error("Only .xlsx or .xls files are allowed"));
  }
});

// ---------- CONSTANTS ----------
const CLASSES = [
  "Pre Nursery", "Nursery", "Pre Primary",
  "STD I", "STD II", "STD III", "STD IV", "STD V",
  "STD VI", "STD VII", "STD VIII", "STD IX", "STD X", "STD XI", "STD XII"
];
const LOWER_SECTIONS_CLASSES = ["Pre Nursery", "Nursery", "Pre Primary", "STD I", "STD II"];
const SECTION_SET_LOWER = ["Mercury", "Mars", "Venus"];
const SECTION_SET_UPPER = ["Peace", "Faith", "Trust"];
const HOUSES = ["Atharv", "Rig", "Sam", "Yajur"];
const LOCATIONS = ["Barpali", "Dunguripali"];

function getSectionsForClass(className) {
  return LOWER_SECTIONS_CLASSES.includes(className) ? SECTION_SET_LOWER : SECTION_SET_UPPER;
}

function capitalizeName(str) {
  if (!str) return "";
  return str.trim().split(/\s+/).map(w => w.charAt(0).toUpperCase() + w.slice(1).toLowerCase()).join(" ");
}

// ---------- AUTH ROUTES ----------
app.post("/api/login", (req, res) => {
  const { username, password } = req.body;
  const user = db.prepare("SELECT * FROM users WHERE username = ?").get(username);
  if (!user || !bcrypt.compareSync(password, user.password)) {
    return res.status(401).json({ error: "Invalid username or password" });
  }
  req.session.userId = user.id;
  req.session.role = user.role;
  req.session.username = user.username;
  res.json({ success: true, role: user.role });
});

app.post("/api/logout", (req, res) => {
  req.session.destroy(() => res.json({ success: true }));
});

app.get("/api/me", (req, res) => {
  if (!req.session.userId) return res.status(401).json({ error: "Not authenticated" });
  res.json({ username: req.session.username, role: req.session.role });
});

// ---------- META ROUTES ----------
app.get("/api/meta", requireAuth, (req, res) => {
  res.json({ locations: LOCATIONS, classes: CLASSES, houses: HOUSES });
});

app.get("/api/sections", requireAuth, (req, res) => {
  const { className } = req.query;
  if (!className || !CLASSES.includes(className)) return res.status(400).json({ error: "Invalid class" });
  res.json({ sections: getSectionsForClass(className) });
});

// ---------- STUDENT ROUTES ----------
app.post("/api/students", requireAuth, upload.single("photo"), (req, res) => {
  try {
    const {
      location, class: className, section,
      firstName, middleName, lastName,
      house, rollNumber, admissionNumber,
      dob, fatherName, motherName, mobileNumber, address
    } = req.body;

    const LOWER_HOUSE_EXEMPT_CLASSES = ["Pre Nursery", "Nursery", "Pre Primary", "STD I", "STD II"];
    const required = { location, className, section, firstName, lastName, rollNumber, admissionNumber, dob, fatherName, motherName, mobileNumber, address };
    for (const [key, val] of Object.entries(required)) {
      if (!val || String(val).trim() === "") {
        if (req.file) fs.unlinkSync(req.file.path);
        return res.status(400).json({ error: `Field "${key}" is required` });
      }
    }
    let houseValue = house;
    if (LOWER_HOUSE_EXEMPT_CLASSES.includes(className)) {
      houseValue = "NA";
    } else if (!house || String(house).trim() === "") {
      if (req.file) fs.unlinkSync(req.file.path);
      return res.status(400).json({ error: `Field "house" is required` });
    }
    if (!req.file) return res.status(400).json({ error: "Student photo is required" });

    const dupRoll = db.prepare(
      "SELECT * FROM students WHERE location=? AND class=? AND section=? AND roll_number=?"
    ).get(location, className, section, rollNumber);
    if (dupRoll) {
      fs.unlinkSync(req.file.path);
      return res.status(409).json({
        error: `Roll number ${rollNumber} is already assigned to ${dupRoll.first_name} ${dupRoll.last_name} in ${className} - ${section} (${location})`
      });
    }

    const dupAdm = db.prepare("SELECT * FROM students WHERE admission_number=?").get(admissionNumber);
    if (dupAdm) {
      fs.unlinkSync(req.file.path);
      return res.status(409).json({
        error: `Admission number ${admissionNumber} is already assigned to ${dupAdm.first_name} ${dupAdm.last_name}`
      });
    }

    const stmt = db.prepare(`
      INSERT INTO students
      (location, class, section, first_name, middle_name, last_name, house, roll_number, admission_number, dob, father_name, mother_name, mobile_number, address, photo)
      VALUES (@location, @className, @section, @firstName, @middleName, @lastName, @house, @rollNumber, @admissionNumber, @dob, @fatherName, @motherName, @mobileNumber, @address, @photo)
    `);

    stmt.run({
      location, className, section,
      firstName: capitalizeName(firstName),
      middleName: middleName ? capitalizeName(middleName) : "",
      lastName: capitalizeName(lastName),
      house: houseValue, rollNumber, admissionNumber, dob,
      fatherName: capitalizeName(fatherName),
      motherName: capitalizeName(motherName),
      mobileNumber, address,
      photo: req.file.filename
    });

    res.json({ success: true });
  } catch (err) {
    console.error(err);
    if (req.file && fs.existsSync(req.file.path)) fs.unlinkSync(req.file.path);
    res.status(500).json({ error: "Server error: " + err.message });
  }
});

app.get("/api/students", requireAuth, (req, res) => {
  const { location, className, section, house } = req.query;
  let query = "SELECT * FROM students WHERE 1=1";
  const params = [];
  if (location) { query += " AND location = ?"; params.push(location); }
  if (className) { query += " AND class = ?"; params.push(className); }
  if (section) { query += " AND section = ?"; params.push(section); }
  if (house) { query += " AND house = ?"; params.push(house); }
  query += " ORDER BY location, class, section, roll_number";
  const rows = db.prepare(query).all(...params);
  res.json({ students: rows });
});

app.get("/api/students/:id", requireAuth, (req, res) => {
  const row = db.prepare("SELECT * FROM students WHERE id = ?").get(req.params.id);
  if (!row) return res.status(404).json({ error: "Student not found" });
  res.json({ student: row });
});

app.put("/api/students/:id", requireAuth, upload.single("photo"), (req, res) => {
  try {
    const id = req.params.id;
    const existing = db.prepare("SELECT * FROM students WHERE id = ?").get(id);
    if (!existing) {
      if (req.file) fs.unlinkSync(req.file.path);
      return res.status(404).json({ error: "Student not found" });
    }

    const {
      location, class: className, section,
      firstName, middleName, lastName,
      house, rollNumber, admissionNumber,
      dob, fatherName, motherName, mobileNumber, address
    } = req.body;

    const LOWER_HOUSE_EXEMPT_CLASSES_PUT = ["Pre Nursery", "Nursery", "Pre Primary", "STD I", "STD II"];
    const houseValuePut = LOWER_HOUSE_EXEMPT_CLASSES_PUT.includes(className) ? "NA" : house;

    const dupRoll = db.prepare(
      "SELECT * FROM students WHERE location=? AND class=? AND section=? AND roll_number=? AND id != ?"
    ).get(location, className, section, rollNumber, id);
    if (dupRoll) {
      if (req.file) fs.unlinkSync(req.file.path);
      return res.status(409).json({
        error: `Roll number ${rollNumber} is already assigned to ${dupRoll.first_name} ${dupRoll.last_name} in ${className} - ${section} (${location})`
      });
    }

    const dupAdm = db.prepare("SELECT * FROM students WHERE admission_number=? AND id != ?").get(admissionNumber, id);
    if (dupAdm) {
      if (req.file) fs.unlinkSync(req.file.path);
      return res.status(409).json({
        error: `Admission number ${admissionNumber} is already assigned to ${dupAdm.first_name} ${dupAdm.last_name}`
      });
    }

    let photoFilename = existing.photo;
    if (req.file) {
      if (existing.photo) {
        const oldPath = path.join(__dirname, "uploads", existing.photo);
        if (fs.existsSync(oldPath)) fs.unlinkSync(oldPath);
      }
      photoFilename = req.file.filename;
    }

    db.prepare(`
      UPDATE students SET
        location=@location, class=@className, section=@section,
        first_name=@firstName, middle_name=@middleName, last_name=@lastName,
        house=@house, roll_number=@rollNumber, admission_number=@admissionNumber,
        dob=@dob, father_name=@fatherName, mother_name=@motherName,
        mobile_number=@mobileNumber, address=@address, photo=@photo,
        updated_at=CURRENT_TIMESTAMP
      WHERE id=@id
    `).run({
      location, className, section,
      firstName: capitalizeName(firstName),
      middleName: middleName ? capitalizeName(middleName) : "",
      lastName: capitalizeName(lastName),
      house: houseValuePut, rollNumber, admissionNumber, dob,
      fatherName: capitalizeName(fatherName),
      motherName: capitalizeName(motherName),
      mobileNumber, address, photo: photoFilename, id
    });

    res.json({ success: true });
  } catch (err) {
    console.error(err);
    res.status(500).json({ error: "Server error: " + err.message });
  }
});

app.delete("/api/students/:id", requireAuth, (req, res) => {
  const existing = db.prepare("SELECT * FROM students WHERE id = ?").get(req.params.id);
  if (!existing) return res.status(404).json({ error: "Student not found" });
  if (existing.photo) {
    const p = path.join(__dirname, "uploads", existing.photo);
    if (fs.existsSync(p)) fs.unlinkSync(p);
  }
  db.prepare("DELETE FROM students WHERE id = ?").run(req.params.id);
  res.json({ success: true });
});

// ---------- EXCEL EXPORT ----------
const SECTION_SET_LOWER_VALUES = SECTION_SET_LOWER;
const SECTION_SET_UPPER_VALUES = SECTION_SET_UPPER;
const LOWER_HOUSE_EXEMPT = LOWER_SECTIONS_CLASSES;

function parseExcelDate(value) {
  if (value === null || value === undefined || value === "") return null;
  if (value instanceof Date) {
    if (isNaN(value.getTime())) return null;
    return dayjs(value).format("YYYY-MM-DD");
  }
  if (typeof value === "number") {
    const excelEpoch = new Date(Date.UTC(1899, 11, 30));
    const d = new Date(excelEpoch.getTime() + value * 86400000);
    if (isNaN(d.getTime())) return null;
    return dayjs(d).format("YYYY-MM-DD");
  }
  const str = String(value).trim();
  const formats = ["DD-MMM-YYYY", "DD/MM/YYYY", "YYYY-MM-DD", "MM/DD/YYYY", "D-M-YYYY", "D/M/YYYY"];
  for (const fmt of formats) {
    const parsed = dayjs(str, fmt, true);
    if (parsed.isValid()) return parsed.format("YYYY-MM-DD");
  }
  const fallback = dayjs(str);
  if (fallback.isValid()) return fallback.format("YYYY-MM-DD");
  return null;
}

function validateBulkRow(row, rowNumber, seenRolls, seenAdmissions) {
  const errors = [];
  const get = (key) => (row[key] !== undefined && row[key] !== null) ? String(row[key]).trim() : "";

  const location = get("Location");
  const className = get("Class");
  const section = get("Section");
  const firstName = get("First Name");
  const middleName = get("Middle Name");
  const lastName = get("Last Name");
  const house = get("House");
  const rollNumber = get("Roll Number");
  const admissionNumber = get("Admission Number");
  const dobRaw = row["Date of Birth"];
  const fatherName = get("Father's Name");
  const motherName = get("Mother's Name");
  const mobileNumber = get("Mobile Number");
  const address = get("Address");

  if (!LOCATIONS.includes(location)) errors.push(`Invalid Location "${location}". Must be one of: ${LOCATIONS.join(", ")}`);
  if (!CLASSES.includes(className)) errors.push(`Invalid Class "${className}". Must be one of the defined classes.`);

  let validSections = [];
  if (CLASSES.includes(className)) {
    validSections = getSectionsForClass(className);
    if (!validSections.includes(section)) errors.push(`Invalid Section "${section}" for class "${className}". Must be one of: ${validSections.join(", ")}`);
  }

  if (!firstName) errors.push("First Name is required");
  if (!lastName) errors.push("Last Name is required");

  const isHouseExempt = LOWER_HOUSE_EXEMPT.includes(className);
  let finalHouse = house;
  if (isHouseExempt) {
    finalHouse = "NA";
  } else {
    if (!HOUSES.includes(house)) errors.push(`Invalid House "${house}". Must be one of: ${HOUSES.join(", ")}`);
  }

  if (!rollNumber) errors.push("Roll Number is required");
  if (!admissionNumber) errors.push("Admission Number is required");

  const dobFormatted = parseExcelDate(dobRaw);
  if (!dobFormatted) errors.push(`Invalid or missing Date of Birth "${dobRaw}". Use format like 15-Mar-1995.`);

  if (!fatherName) errors.push("Father's Name is required");
  if (!motherName) errors.push("Mother's Name is required");
  if (!mobileNumber || !/^[0-9]{10,15}$/.test(mobileNumber)) errors.push(`Invalid Mobile Number "${mobileNumber}". Must be 10-15 digits.`);
  if (!address) errors.push("Address is required");

  const rollKey = `${location}|${className}|${section}|${rollNumber}`;
  if (rollNumber) {
    const existingRoll = db.prepare(
      "SELECT * FROM students WHERE location=? AND class=? AND section=? AND roll_number=?"
    ).get(location, className, section, rollNumber);
    if (existingRoll) {
      errors.push(`Roll number ${rollNumber} already assigned to ${existingRoll.first_name} ${existingRoll.last_name} in database`);
    }
    if (seenRolls.has(rollKey)) {
      errors.push(`Duplicate Roll Number ${rollNumber} within this same uploaded sheet (same class & section)`);
    }
    seenRolls.add(rollKey);
  }

  if (admissionNumber) {
    const existingAdm = db.prepare("SELECT * FROM students WHERE admission_number=?").get(admissionNumber);
    if (existingAdm) {
      errors.push(`Admission number ${admissionNumber} already assigned to ${existingAdm.first_name} ${existingAdm.last_name} in database`);
    }
    if (seenAdmissions.has(admissionNumber)) {
      errors.push(`Duplicate Admission Number ${admissionNumber} within this same uploaded sheet`);
    }
    seenAdmissions.add(admissionNumber);
  }

  return {
    rowNumber,
    valid: errors.length === 0,
    errors,
    data: {
      location, className, section,
      firstName: capitalizeName(firstName),
      middleName: middleName ? capitalizeName(middleName) : "",
      lastName: capitalizeName(lastName),
      house: finalHouse,
      rollNumber, admissionNumber,
      dob: dobFormatted || "",
      fatherName: capitalizeName(fatherName),
      motherName: capitalizeName(motherName),
      mobileNumber, address
    }
  };
}

app.get("/api/bulk-template", requireAuth, async (req, res) => {
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet("Students");
  sheet.columns = [
    { header: "Location", key: "location", width: 16 },
    { header: "Class", key: "class", width: 14 },
    { header: "Section", key: "section", width: 14 },
    { header: "First Name", key: "firstName", width: 16 },
    { header: "Middle Name", key: "middleName", width: 16 },
    { header: "Last Name", key: "lastName", width: 16 },
    { header: "House", key: "house", width: 12 },
    { header: "Roll Number", key: "rollNumber", width: 14 },
    { header: "Admission Number", key: "admissionNumber", width: 18 },
    { header: "Date of Birth", key: "dob", width: 16 },
    { header: "Father's Name", key: "fatherName", width: 20 },
    { header: "Mother's Name", key: "motherName", width: 20 },
    { header: "Mobile Number", key: "mobileNumber", width: 16 },
    { header: "Address", key: "address", width: 30 },
  ];
  sheet.getRow(1).font = { bold: true };
  sheet.addRow({
    location: "Barpali", class: "STD I", section: "Mercury",
    firstName: "Rahul", middleName: "", lastName: "Sahu",
    house: "Rig", rollNumber: "1", admissionNumber: "ADM1001",
    dob: "15-Mar-2018", fatherName: "Suresh Sahu", motherName: "Anita Sahu",
    mobileNumber: "9876543210", address: "Ward No 5, Barpali"
  });

  res.setHeader("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
  res.setHeader("Content-Disposition", `attachment; filename="bulk_upload_template.xlsx"`);
  await workbook.xlsx.write(res);
  res.end();
});

app.post("/api/bulk-validate", requireAuth, bulkUpload.single("file"), async (req, res) => {
  try {
    if (!req.file) return res.status(400).json({ error: "No file uploaded" });

    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.load(req.file.buffer);
    const sheet = workbook.worksheets[0];
    if (!sheet) return res.status(400).json({ error: "No worksheet found in file" });

    const headerRow = sheet.getRow(1).values;
    const headers = headerRow.slice(1).map(h => String(h || "").trim());

    const rows = [];
    const seenRolls = new Set();
    const seenAdmissions = new Set();

    sheet.eachRow((row, rowNumber) => {
      if (rowNumber === 1) return;
      const values = row.values;
      if (!values || values.slice(1).every(v => v === null || v === undefined || String(v).trim() === "")) return;

      const rowObj = {};
      headers.forEach((h, idx) => { rowObj[h] = values[idx + 1]; });

      const result = validateBulkRow(rowObj, rowNumber, seenRolls, seenAdmissions);
      rows.push(result);
    });

    if (rows.length === 0) return res.status(400).json({ error: "No data rows found in the uploaded file" });

    res.json({ rows });
  } catch (err) {
    console.error(err);
    res.status(500).json({ error: "Failed to process file: " + err.message });
  }
});

app.post("/api/bulk-commit", requireAuth, (req, res) => {
  try {
    const { rows } = req.body;
    if (!Array.isArray(rows) || rows.length === 0) {
      return res.status(400).json({ error: "No rows provided" });
    }

    const insertStmt = db.prepare(`
      INSERT INTO students
      (location, class, section, first_name, middle_name, last_name, house, roll_number, admission_number, dob, father_name, mother_name, mobile_number, address, photo)
      VALUES (@location, @className, @section, @firstName, @middleName, @lastName, @house, @rollNumber, @admissionNumber, @dob, @fatherName, @motherName, @mobileNumber, @address, @photo)
    `);

    const results = { inserted: 0, failed: [] };
    const runAll = db.transaction((items) => {
      for (const item of items) {
        const dupRoll = db.prepare(
          "SELECT * FROM students WHERE location=? AND class=? AND section=? AND roll_number=?"
        ).get(item.location, item.className, item.section, item.rollNumber);
        const dupAdm = db.prepare("SELECT * FROM students WHERE admission_number=?").get(item.admissionNumber);
        if (dupRoll || dupAdm) {
          results.failed.push({ rowNumber: item.rowNumber, error: dupRoll ? "Duplicate roll number found during commit" : "Duplicate admission number found during commit" });
          continue;
        }
        insertStmt.run({ ...item, photo: null });
        results.inserted++;
      }
    });

    runAll(rows);
    res.json(results);
  } catch (err) {
    console.error(err);
    res.status(500).json({ error: "Bulk commit failed: " + err.message });
  }
});

app.get("/api/export", requireAuth, async (req, res) => {
  try {
    const { location, className, section, house } = req.query;
    let query = "SELECT * FROM students WHERE 1=1";
    const params = [];
    if (location) { query += " AND location = ?"; params.push(location); }
    if (className) { query += " AND class = ?"; params.push(className); }
    if (section) { query += " AND section = ?"; params.push(section); }
    if (house) { query += " AND house = ?"; params.push(house); }
    query += " ORDER BY location, class, section, roll_number";
    const rows = db.prepare(query).all(...params);

    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet("Students");

    const columns = [
      { header: "Photo", key: "photo", width: 14 },
      { header: "Student Name", key: "student_name", width: 30 },
      { header: "Location", key: "location", width: 14 },
      { header: "Class - Section", key: "class_section", width: 22 },
      { header: "House", key: "house", width: 10 },
      { header: "Roll Number", key: "roll_number", width: 12 },
      { header: "Admission Number", key: "admission_number", width: 16 },
      { header: "Date of Birth", key: "dob", width: 14 },
      { header: "Father's Name", key: "father_name", width: 22 },
      { header: "Mother's Name", key: "mother_name", width: 22 },
      { header: "Mobile Number", key: "mobile_number", width: 16 },
      { header: "Address", key: "address", width: 30 },
    ];
    sheet.columns = columns;
    sheet.getRow(1).font = { bold: true };
    sheet.getRow(1).height = 20;

    for (let i = 0; i < rows.length; i++) {
      const s = rows[i];
      const rowIndex = i + 2;
      const fullName = [s.first_name, s.middle_name, s.last_name].filter(Boolean).join(" ");
      const dobFormatted = s.dob ? dayjs(s.dob).format("DD-MMM-YYYY") : "";

      sheet.addRow({
        photo: "",
        student_name: fullName,
        location: s.location,
        class_section: `${s.class} - ${s.section}`,
        house: s.house,
        roll_number: s.roll_number,
        admission_number: s.admission_number,
        dob: dobFormatted,
        father_name: s.father_name,
        mother_name: s.mother_name,
        mobile_number: s.mobile_number,
        address: s.address
      });
      sheet.getRow(rowIndex).height = 70;

      if (s.photo) {
        const photoPath = path.join(__dirname, "uploads", s.photo);
        if (fs.existsSync(photoPath)) {
          try {
            const ext = path.extname(s.photo).replace(".", "").toLowerCase();
            const imgExt = (ext === "jpg" || ext === "jpeg") ? "jpeg" : (ext === "png" ? "png" : "jpeg");
            const imageId = workbook.addImage({ filename: photoPath, extension: imgExt });
            sheet.addImage(imageId, {
              tl: { col: 0.1, row: rowIndex - 1 + 0.1 },
              ext: { width: 60, height: 60 }
            });
          } catch (imgErr) {
            console.error("Image embed error for", s.photo, imgErr.message);
          }
        }
      }
    }

    sheet.eachRow((row) => {
      row.eachCell((cell) => {
        cell.alignment = { vertical: "middle", horizontal: "left", wrapText: true };
      });
    });

    res.setHeader("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
    res.setHeader("Content-Disposition", `attachment; filename="students_export_${Date.now()}.xlsx"`);
    await workbook.xlsx.write(res);
    res.end();
  } catch (err) {
    console.error(err);
    res.status(500).json({ error: "Export failed: " + err.message });
  }
});

// ---------- PAGE ROUTES ----------
app.get("/", (req, res) => res.sendFile(path.join(__dirname, "public", "login.html")));
app.get("/register", (req, res) => res.sendFile(path.join(__dirname, "public", "register.html")));
app.get("/admin", (req, res) => res.sendFile(path.join(__dirname, "public", "admin.html")));
app.get("/bulk", (req, res) => res.sendFile(path.join(__dirname, "public", "bulk.html")));

app.listen(PORT, () => {
  console.log(`Server running at http://localhost:${PORT}`);
});
