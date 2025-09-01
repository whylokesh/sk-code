const fs = require("fs");
const path = require("path");
const xlsx = require("xlsx");

const dirPath = path.join(__dirname, "files");
const filePath = path.join(dirPath, "data.xlsx");
const newFilePath = path.join(dirPath, "data_with_total.xlsx");

// ✅ Ensure folder exists
if (!fs.existsSync(dirPath)) {
    fs.mkdirSync(dirPath);
}

// Read workbook
const workbook = xlsx.readFile(filePath);
const sheetName = workbook.SheetNames[0];
const sheet = workbook.Sheets[sheetName];
let data = xlsx.utils.sheet_to_json(sheet);

// Step 1: Print all rows normally
console.log("All Rows:");
data.forEach((row, i) => console.log(`Row ${i + 1}:`, row));

// Step 2: Function to concat unique values from a, b, c, d
function concatColumns(row) {
    const values = [row["a"], row["b"], row["c"], row["d"]].filter(Boolean);

    // ✅ Remove duplicates while keeping order
    const uniqueValues = [...new Set(values)];

    return uniqueValues.join("");
}

// Step 3: Add new column 'total'
data = data.map((row) => ({
    ...row,
    total: concatColumns(row),
}));

console.log("\nUpdated Rows with 'total':");
console.log(data);

// Step 4: Write updated data back to Excel
const newSheet = xlsx.utils.json_to_sheet(data);
workbook.Sheets[sheetName] = newSheet;
xlsx.writeFile(workbook, newFilePath);

console.log(`\n✅ Updated file saved as: ${newFilePath}`);
