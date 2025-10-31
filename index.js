const fs = require("fs");
const XLSX = require("xlsx");

// 1️⃣ Faylni yuklash (fs bilan)
const filePath = "./complex_orders.xlsx";

if (!fs.existsSync(filePath)) {
  console.error("❌ Excel fayli topilmadi!");
  process.exit(1);
}

// 2️⃣ Excel faylini xlsx bilan o‘qish
const workbook = XLSX.readFile(filePath);

// 3️⃣ Birinchi sheetni olish
const sheetName = workbook.SheetNames[0];
const worksheet = workbook.Sheets[sheetName];

// 4️⃣ Sheetni JSON formatga o‘tkazish
const data = XLSX.utils.sheet_to_json(worksheet);

console.log("✅ Qatorlar soni:", data.length);
console.log("Birinchi 2 ta qator:", data.slice(0, 2));