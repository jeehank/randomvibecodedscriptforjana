const XLSX = require('xlsx');
const path = require('path');

const regWb = XLSX.readFile(path.join(__dirname, 'all_schools_registrations (4) (1).xlsx'));

// Check SXCS events
const ws = regWb.Sheets['SXCS'];
const data = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });
data.forEach((row, i) => {
    const val = (row[0] || '').toString().trim();
    if (val.startsWith('EVENT NAME:')) {
        console.log(`Row ${i}: ${val}`);
    }
});
