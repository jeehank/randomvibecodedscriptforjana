const XLSX = require('xlsx');
const path = require('path');

const wb1 = XLSX.readFile(path.join(__dirname, 'Winners_with_Participants (1).xlsx'));

wb1.SheetNames.forEach(sheetName => {
    const ws = wb1.Sheets[sheetName];
    const data = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });
    // Print header row
    console.log(`Sheet: ${sheetName} - Row 0 (headers): ${JSON.stringify(data[0])}`);
    console.log(`Total rows: ${data.length}`);
    // Print first 5 rows
    for(let i = 0; i < Math.min(5, data.length); i++) {
        console.log(`  Row ${i}: ${JSON.stringify(data[i])}`);
    }
});
