const XLSX = require('xlsx');
const path = require('path');

// Read Winners with Participants - full format study
const wb1 = XLSX.readFile(path.join(__dirname, 'Winners_with_Participants (1).xlsx'));

wb1.SheetNames.forEach(sheetName => {
    const ws = wb1.Sheets[sheetName];
    console.log(`\n=== Sheet: ${sheetName} ===`);
    console.log(`Range: ${ws['!ref']}`);
    
    // Check for merges
    if (ws['!merges']) {
        console.log(`Merges:`);
        ws['!merges'].forEach(m => {
            console.log(`  ${XLSX.utils.encode_range(m)}`);
        });
    }
    
    // Print ALL data
    const data = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });
    console.log(`\nAll rows (${data.length}):`);
    data.forEach((row, i) => {
        console.log(`Row ${i}: ${JSON.stringify(row)}`);
    });
});
