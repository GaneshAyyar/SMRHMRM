const express = require("express");
const mysql = require("mysql2");
const ExcelJS = require("exceljs");
const cors = require("cors");
const fs = require("fs");
const path = require("path");

const app = express();
app.use(cors());
app.use(express.json());

app.use("/excel", express.static(path.join(__dirname, "excel")));

const db = mysql.createConnection({
  host: "localhost",
  user: "root",
  password: "Ganesh@09", 
  database: "lorry_db",
});

db.connect((err) => {
  if (err) {
    console.error("❌ MySQL connection error:", err.message);
  } else {
    console.log("✅ Connected to MySQL database");
  }
});

const excelDir = path.join(__dirname, "excel");
if (!fs.existsSync(excelDir)) fs.mkdirSync(excelDir);

const excelFile = path.join(excelDir, "lorry_data.xlsx");

app.post("/api/lorry", async (req, res) => {
  const {
    lorry_name,
    lorry_number,
    load_date,
    weight,
    bag_count,
    rate,
    from_place,
    to_place,
  } = req.body;

  const total = bag_count * rate;

  const sql =
    "INSERT INTO lorry_entries (lorry_number, lorry_name, from_place, to_place, load_date, weight, bag_count, rate, total) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)";
  db.query(
    sql,
    [
      lorry_number,
      lorry_name,
      from_place,
      to_place,
      load_date,
      weight,
      bag_count,
      rate,
      total,
    ],
    async (err, result) => {
      if (err) {
        console.error("❌ MySQL insert error:", err);
        return res.status(500).json({ message: "DB Insert Failed" });
      }
      try {
        const workbook = new ExcelJS.Workbook();
        if (fs.existsSync(excelFile)) {
          await workbook.xlsx.readFile(excelFile);
        }
        const sheetName = `${lorry_name}_${lorry_number}`;
        let sheet = workbook.getWorksheet(sheetName);
        if (!sheet) {
          sheet = workbook.addWorksheet(sheetName);
          sheet.addRow([
            "Lorry Number",
            "Lorry Name",
            "From",
            "To",
            "Date",
            "Weight",
            "Bag Count",
            "Rate",
            "Total",
          ]);
        }
        sheet.addRow([
          lorry_number,
          lorry_name,
          from_place,
          to_place,
          load_date,
          weight,
          bag_count,
          rate,
          total,
        ]);
        await workbook.xlsx.writeFile(excelFile);
        console.log(`✅ Excel updated: ${sheetName}`);
        res.json({ message: "Lorry entry saved successfully" });
      } catch (excelErr) {
        console.error("❌ Excel write error:", excelErr);
        res.status(500).json({ message: "Excel Write Failed" });
      }
    }
  );
});
const PORT = 3000;
app.listen(PORT, () => {
  console.log(`🚀 Server running at http://localhost:${PORT}`);
});
