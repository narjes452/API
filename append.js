import XLSX from 'xlsx';

const file = 'data.xlsx';
const sheetName = 'students';

// Load
const wb = XLSX.readFile(file);
const ws = wb.Sheets[sheetName];

// Read as JSON (each row becomes an object)
const rows = XLSX.utils.sheet_to_json(ws, { defval: '' });

// Add new row data
// rows.push({ id: Date.now().toString(), name: 'Alice', email: 'alice@example.com' });
//rows.push({name:'Andrew',uni:'UAP'})
rows.push({name:'Majd',uni:'Vistula'});
rows.push({name:'Akarama',uni:'LIU'});

// Convert back to worksheet with the same header order
const newWs = XLSX.utils.json_to_sheet(rows, { header: [ 'name', 'uni'] });

// Replace and save
wb.Sheets[sheetName] = newWs;
XLSX.writeFile(wb, file);

console.log('Appended one row.');
