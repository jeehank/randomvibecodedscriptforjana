const XLSX = require('xlsx');
const path = require('path');

const wb = XLSX.readFile(path.join(__dirname, 'X_Uberance_2026_Winners.xlsx'));
const ws = wb.Sheets['Sheet'];
const data = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });

console.log(`Total rows: ${data.length}`);
console.log(`\nHeaders: ${JSON.stringify(data[0])}`);

// Count unique events
const events = new Set();
const schoolSet = new Set();
data.slice(1).forEach(row => {
    events.add(row[0]);
    schoolSet.add(row[2]);
});
console.log(`\nUnique events: ${events.size}`);
console.log(`Events: ${[...events].join(', ')}`);
console.log(`\nUnique schools: ${schoolSet.size}`);
console.log(`Schools: ${[...schoolSet].join(', ')}`);

// Check for empty participants
let emptyCount = 0;
data.slice(1).forEach(row => {
    if (!row[3] || row[3] === '') emptyCount++;
});
console.log(`\nRows with empty participants: ${emptyCount}`);

// Show last 20 rows
console.log(`\nLast 20 rows:`);
data.slice(-20).forEach((row, i) => {
    console.log(`  ${JSON.stringify(row)}`);
});
