// Import xlsx
import XLSX from 'xlsx';

// Step 1: Define the new data for the "students" sheet
const studentsData = [
  { name: 'ahmad', uni: 'Harvard University' },
  { name: 'karin', uni: 'lu' },
  { name: 'ruru', uni: 'Stanford University' },
];

// Step 2: Try reading the existing workbook (or create a new one if not found)
let workbook;
try {
  workbook = XLSX.readFile('data.xlsx');
  console.log('✅ Existing workbook loaded.');
} catch (err) {
  console.log('⚠️ No existing file found. Creating a new workbook.');
  workbook = XLSX.utils.book_new();
}

// Step 3: Convert data to a worksheet
const studentSheet = XLSX.utils.json_to_sheet(studentsData);

// Step 4: Check if "students" sheet exists — replace or append
const sheetName = 'students';
const existingSheetIndex = workbook.SheetNames.indexOf(sheetName);

if (existingSheetIndex !== -1) {
  // Replace existing sheet
  workbook.Sheets[sheetName] = studentSheet;
  console.log('🔁 Updated existing "students" sheet.');
} else {
  // Add new sheet
  XLSX.utils.book_append_sheet(workbook, studentSheet, sheetName);
  console.log('🆕 Added new "students" sheet.');
}

// Step 5: Save (overwrite) the workbook
XLSX.writeFile(workbook, 'data.xlsx');
console.log('✅ File saved: data.xlsx');
