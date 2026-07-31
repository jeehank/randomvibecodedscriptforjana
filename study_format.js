const XLSX = require('xlsx');
const path = require('path');

// Read Winners with Participants - full format study
console.log("=== WINNERS WITH PARTICIPANTS - COMPLETE FORMAT ===\n");
const wb1 = XLSX.readFile(path.join(__dirname, 'Winners_with_Participants (1).xlsx'));
console.log("Sheet Names:", wb1.SheetNames);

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
    
    // Column widths
    if (ws['!cols']) {
        console.log(`Cols: ${JSON.stringify(ws['!cols'])}`);
    }
    
    // Row heights
    if (ws['!rows']) {
        console.log(`Rows config: ${JSON.stringify(ws['!rows'])}`);
    }
    
    // Print ALL data
    const data = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });
    console.log(`\nAll rows (${data.length}):`);
    data.forEach((row, i) => {
        console.log(`Row ${i}: ${JSON.stringify(row)}`);
    });
});

// Read registrations - just sheet names and structure
console.log("\n\n=== ALL SCHOOLS REGISTRATIONS - SHEET NAMES ===\n");
const wb2 = XLSX.readFile(path.join(__dirname, 'all_schools_registrations (4) (1).xlsx'));
console.log("Sheet Names:", JSON.stringify(wb2.SheetNames));
console.log("Total sheets:", wb2.SheetNames.length);

// For each sheet, count events and participants
wb2.SheetNames.forEach(sheetName => {
    const ws = wb2.Sheets[sheetName];
    const data = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });
    
    // Find all events in this sheet
    const events = [];
    let totalParticipants = 0;
    data.forEach((row, i) => {
        if (row[0] && typeof row[0] === 'string' && row[0].startsWith('EVENT NAME:')) {
            events.push(row[0].replace('EVENT NAME: ', '').replace('EVENT NAME:', '').trim());
        }
        if (row[0] && typeof row[0] === 'string' && row[0] !== '' && !row[0].startsWith('EVENT NAME:') && row[0] !== 'PARTICIPANT NAME') {
            totalParticipants++;
        }
    });
    
    console.log(`\n${sheetName}: ${events.length} events, ~${totalParticipants} participants`);
    console.log(`  Events: ${events.join(', ')}`);
});
