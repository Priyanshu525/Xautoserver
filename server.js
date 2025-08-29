const express = require("express");
const XLSX = require("xlsx");
const fs = require("fs");

const app = express();
const PORT = process.env.PORT || 3000;
const filePath = "./leads.xlsx";

function getNextUsername() {
  if (!fs.existsSync(filePath)) return null;

  const workbook = XLSX.readFile(filePath);
  const sheetName = workbook.SheetNames[0];
  const sheet = workbook.Sheets[sheetName];

  // Convert sheet to JSON using raw option
  let data = XLSX.utils.sheet_to_json(sheet, { header: 1 }); // header:1 returns array of arrays

  if (data.length <= 1) return null; // Only header or empty

  // Remove the header row
  const header = data.shift();

  // Get first username from first row, first column
  const username = data[0][0];
  if (!username) return null;

  // Remove that row
  data.shift();

  // Add header back
  data.unshift(header);

  // Convert back to sheet
  const newSheet = XLSX.utils.aoa_to_sheet(data);
  const newWorkbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(newWorkbook, newSheet, sheetName);
  XLSX.writeFile(newWorkbook, filePath);

  return username;
}

app.get("/get-lead", (req, res) => {
  const username = getNextUsername();
  if (!username) return res.json({ success: false, message: "No usernames left!" });
  res.json({ success: true, username });
});

app.listen(PORT, () => console.log(`Server running on port ${PORT}`));
