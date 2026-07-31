const XLSX = require('xlsx');
const path = require('path');

// Read Winners with Participants
console.log("=== WINNERS WITH PARTICIPANTS - FORMAT STUDY ===\n");
const wb1 = XLSX.readFile(path.join(__dirname, 'Winners_with_Participants (1).xlsx'));
console.log("Sheet Names:", wb1.SheetNames);

wb1.SheetNames.forEach(sheetName => {
    const ws = wb1.Sheets[sheetName];
    console.log(`\n--- Sheet: ${sheetName} ---`);
    
    // Get range
    const range = XLSX.utils.decode_range(ws['!ref']);
    console.log(`Range: ${ws['!ref']}`);
    console.log(`Rows: ${range.e.r + 1}, Cols: ${range.e.c + 1}`);
    
    // Check for merges
    if (ws['!merges']) {
        console.log(`Merges: ${JSON.stringify(ws['!merges'].slice(0, 20))}`);
    }
    
    // Check column widths
    if (ws['!cols']) {
        console.log(`Column widths: ${JSON.stringify(ws['!cols'])}`);
    }
    
    // Print all data as JSON
    const data = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });
    console.log("\nAll data:");
    data.forEach((row, i) => {
        console.log(`Row ${i}: ${JSON.stringify(row)}`);
    });
    
    // Also check cell styles/formats
    console.log("\nCell details (first 50 cells):");
    let count = 0;
    for (let R = range.s.r; R <= Math.min(range.e.r, 30); R++) {
        for (let C = range.s.c; C <= range.e.c; C++) {
            const addr = XLSX.utils.encode_cell({ r: R, c: C });
            const cell = ws[addr];
            if (cell) {
                console.log(`  ${addr}: value="${cell.v}", type=${cell.t}, format=${cell.z || 'none'}`);
                count++;
            }
        }
    }
});

console.log("\n\n=== ALL SCHOOLS REGISTRATIONS ===\n");
const wb2 = XLSX.readFile(path.join(__dirname, 'all_schools_registrations (4) (1).xlsx'));
console.log("Sheet Names:", wb2.SheetNames);

wb2.SheetNames.forEach(sheetName => {
    const ws = wb2.Sheets[sheetName];
    console.log(`\n--- Sheet: ${sheetName} ---`);
    
    const range = XLSX.utils.decode_range(ws['!ref']);
    console.log(`Range: ${ws['!ref']}`);
    console.log(`Rows: ${range.e.r + 1}, Cols: ${range.e.c + 1}`);
    
    // Check for merges
    if (ws['!merges']) {
        console.log(`Merges (first 10): ${JSON.stringify(ws['!merges'].slice(0, 10))}`);
        console.log(`Total merges: ${ws['!merges'].length}`);
    }
    
    // Print first 30 rows
    const data = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });
    console.log(`\nTotal rows: ${data.length}`);
    console.log("\nFirst 30 rows:");
    data.slice(0, 30).forEach((row, i) => {
        console.log(`Row ${i}: ${JSON.stringify(row)}`);
    });
    
    // Print all unique values from first column to understand school names
    console.log("\n--- All unique values from columns ---");
    const headers = data[0] || [];
    console.log("Headers:", JSON.stringify(headers));
});
