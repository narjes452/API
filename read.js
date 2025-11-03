import XLSX from 'xlsx';
import fs from 'fs';


const file = 'data.xlsx';

if(!fs.existsSync(file)){
    console.log('no excel file yet. create it in stage 2.');
process.exit(0);
}

const wb = XLSX.readFile(file);
const SheetName = wb.SheetNames[0];

const ws =wb.Sheets[SheetName];
const rows = XLSX.utils.sheet_to_json(ws,{defval:''});

console.log('sheet:',SheetName);
console.log(rows)