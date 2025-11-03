import XLSX from 'xlsx';
import fs from 'fs';


const file = 'another.xlsx';
const SheetName='students';

if(!fs.existsSync(file)){
    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.aoa_to_sheet([['id','name','email']]);
    XLSX.utils.book_append_sheet(wb,ws,SheetName);
    XLSX.writeFile(wb,file);
    console.log('created',file);
}else{
    console.log(file, 'already exists');
}
