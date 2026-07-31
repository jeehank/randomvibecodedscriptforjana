const XLSX = require('xlsx');
const path = require('path');

// ===================================================================
// 1. LOAD ALL SCHOOL REGISTRATIONS DATA
// ===================================================================
const regWb = XLSX.readFile(path.join(__dirname, 'all_schools_registrations (4) (1).xlsx'));

// Map: sheet abbreviation -> full school name (from prize data)
const sheetToSchool = {
    'AHS': 'ASHOK HALL SCHOOL',
    'BGKV': "BHAVANS GANGABUX KANORIA VIDYAMANDIR",
    'BHS': 'BIRLA HIGH SCHOOL',
    'BSS': 'THE B.S.S. SCHOOL',
    'CGHS': "CALCUTTA GIRLS' HIGH SCHOOL",
    'GDB': 'GD BIRLA',
    'LMB': 'LA MARTINIERE FOR BOYS',
    'LORETO ELLIOT': 'LORETO SCHOOL, ELLIOT ROAD',
    'LORETO ENTALLY': 'LORETO SCHOOL ENTALLY',
    'LORETO HOUSE': 'LORETO HOUSE',
    'MBSV': 'MAHADEVI BIRLA SHISHU VIHAR',
    'MHS': 'MODERN HIGH SCHOOL',
    'MHSI': 'MODERN HIGH INTERNATIONAL SCHOOL',
    'SCIS': 'SOUTH CITY INTERNATIONAL SCHOOL',
    'SJC': "ST. JOSEPH'S COLLEGE, BOWBAZAR",
    'SJS': "ST. JAMES' SCHOOL",
    'SMSS': "ST. MARY'S SHILLONG",
    'SSA': 'SRI SRI ACADEMY',
    'SXCS': "ST XAVIER'S COLLEGIATE SCHOOL",
    'SXSB': "ST XAVIER'S BURDWAN",
    'THS': 'THE HERITAGE SCHOOL',
    'VMS': 'VIVEKANANDA MISSION SCHOOL',
};

// Event name normalization map - maps variations in registration to the prize list names
const eventNormalize = {
    'X-FIFA': 'X-FIFA',
    'X-PONG BOYS': 'X-PONG (BOYS)',
    'X-PONG GIRLS': 'X-PONG (GIRLS)',
    'X-KHO BOYS': 'X-KHO KHO (BOYS)',
    'X-KHO GIRLS': 'X-KHO KHO (GIRLS)',
    'X-PULL BOYS': 'X-PULL (BOYS)',
    'X-PULL GIRLS': 'X-PULL (GIRLS)',
    'X-WICKET': 'X-WICKET',
    'X-MATE': 'X-MATE (CHESS)',
    'X-HOOP BOYS': 'X-HOOP (BASKETBALL BOYS)',
    'X-HOOP GIRLS': 'X-HOOP BASKETBALL GIRLS',
    'X-SCRIPT': 'X-SCRIPT',
    'X-SPRAY': 'X-SPRAY',
    'X-ACOUSTIC': 'X-ACOUSTIC (WESTERN MUSIC)',
    'X-PROSHNOTTOR': 'X-PROSHNOUTTOR',
    'X-AVRITTI': 'X-AVRITTI (HINDI)',
    'X-HACK': 'X-HACK',
    'X-INNOVATE': 'X INNOVATE',
    'X-PUZZLE': 'X-PUZZLE',
    'X-COOK': 'X-COOK',
    'X-PAINTING': 'X-PAINTING (SKETCHING)',
    'X-PRESS': 'X-PRESS (POSTER MAKING)',
    'X-60': 'X-60',
    'X-ACT': 'X-ACT',
    'X-RAGA': 'X-RAGA (EASTERN MUSIC)',
    'X-TRAVAGANCE': 'X-TRAVAGANCE',
    'X-QUIZITE': 'X-QUIZITE',
    'X-BID': 'X-BID-AUCTION (CRICKET)',
    'X-NEGOTIUM': 'X-NEGOTIUM',
    'X-TORKOBITORKO': 'X-TORKOBITORKO',
    'X-PIXEL': 'X-PIXEL',
    'X-HUNT': 'X-HUNT',
    'X-RAPPORTEUR': 'X-RAPPORTEUR',
    'X-CALIBRE': 'X-CALIBRE',
    'X-HIBIT': 'X-HIBIT',
    'X-HOP': 'X-HOP',
    'X-DIGI': 'X-DIGI',
    'X-KOBITA': 'X-KOBITA',
    'X-ALAAP': 'X-ALAAP',
    'X-KALA': 'X-KALA',
    'X-TEMPORE': 'X-TEMPORE',
    'X-NATAK': 'X-NATOK',
    'X-GOLPO': 'X-GOLPO',
    'X-VIBRANCE': 'X-VIBRANCE',
    'X-GOAL BOYS': 'X-GOAL (BOYS)',
    'X-GOAL GIRLS': 'X-GOAL (GIRLS)',
    'X-REEL': 'X - REELS',
};

// Parse all registration data: key = sheetName -> eventName -> [participant names]
const registrations = {};
regWb.SheetNames.forEach(sheetName => {
    const ws = regWb.Sheets[sheetName];
    const data = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });
    
    registrations[sheetName] = {};
    let currentEvent = null;
    
    data.forEach(row => {
        const val = (row[0] || '').toString().trim();
        if (val.startsWith('EVENT NAME:')) {
            currentEvent = val.replace('EVENT NAME:', '').trim();
        } else if (val && val !== 'PARTICIPANT NAME' && currentEvent) {
            if (!registrations[sheetName][currentEvent]) {
                registrations[sheetName][currentEvent] = [];
            }
            registrations[sheetName][currentEvent].push(val);
        }
    });
});

// ===================================================================
// 2. DEFINE PRIZE DATA FROM USER (corrected data)
// ===================================================================
const prizeData = [
    // SPORTS
    { event: 'X-FIFA', pos: '1st', school: 'MODERN HIGH INTERNATIONAL SCHOOL' },
    { event: 'X-FIFA', pos: '2nd', school: "ST JAMES SCHOOL" },
    
    { event: 'X-PONG (BOYS)', pos: '1st', school: 'LA MARTINIERE FOR BOYS' },
    { event: 'X-PONG (BOYS)', pos: '2nd', school: 'HERITAGE SCHOOL' },
    
    { event: 'X-PONG (GIRLS)', pos: '1st', school: 'GD BIRLA SCHOOL' },
    { event: 'X-PONG (GIRLS)', pos: '2nd', school: 'MODERN HIGH SCHOOL' },
    
    { event: 'X-KHO KHO (BOYS)', pos: '1st', school: 'HERITAGE SCHOOL' },
    
    { event: 'X-KHO KHO (GIRLS)', pos: '1st', school: 'HERITAGE SCHOOL' },
    { event: 'X-KHO KHO (GIRLS)', pos: '2nd', school: "ST XAVIER'S BURDWAN" },
    
    { event: 'X-PULL (BOYS)', pos: '1st', school: 'LA MARTINIERE FOR BOYS' },
    { event: 'X-PULL (BOYS)', pos: '2nd', school: 'SRI SRI ACADEMY' },
    
    { event: 'X-PULL (GIRLS)', pos: '1st', school: 'ASHOK HALL SCHOOL' },
    { event: 'X-PULL (GIRLS)', pos: '2nd', school: 'LORETO SCHOOL, ELLIOT ROAD' },
    
    { event: 'X-WICKET', pos: '1st', school: "ST XAVIER'S COLLEGIATE SCHOOL" },
    { event: 'X-WICKET', pos: '2nd', school: 'SOUTH CITY INTERNATIONAL SCHOOL' },
    
    { event: 'X-MATE (CHESS)', pos: '1st', school: 'LA MARTINIERE FOR BOYS', specificParticipant: 'SOHAM ROY' },
    { event: 'X-MATE (CHESS)', pos: '2nd', school: "BHAVANS GANGABUX KANORIA VIDYAMANDIR", specificParticipant: 'VENKATESH DAS' },
    { event: 'X-MATE (CHESS)', pos: '3rd', school: 'MODERN HIGH SCHOOL', specificParticipant: 'VAISHNAVI PODDAR' },
    
    { event: 'X-HOOP (BASKETBALL BOYS)', pos: '1st', school: 'LA MARTINIERE FOR BOYS' },
    { event: 'X-HOOP (BASKETBALL BOYS)', pos: '2nd', school: 'BIRLA HIGH SCHOOL' },
    
    { event: 'X-HOOP BASKETBALL GIRLS', pos: '1st', school: 'MODERN HIGH SCHOOL' },
    { event: 'X-HOOP BASKETBALL GIRLS', pos: '2nd', school: 'SRI SRI ACADEMY' },
    
    // DAY 1
    { event: 'X-SCRIPT (ENGLISH)', pos: '1st', school: 'HERITAGE SCHOOL' },
    { event: 'X-SCRIPT (ENGLISH)', pos: '2nd', school: "ST XAVIER'S BURDWAN" },
    { event: 'X-SCRIPT (ENGLISH)', pos: '3rd', school: 'VIVEKANANDA MISSION SCHOOL' },
    
    { event: 'X-SCRIPT (HINDI)', pos: '1st', school: 'MODERN HIGH SCHOOL' },
    { event: 'X-SCRIPT (HINDI)', pos: '2nd', school: 'GD BIRLA' },
    { event: 'X-SCRIPT (HINDI)', pos: '3rd', school: 'VIVEKANANDA MISSION SCHOOL' },
    
    { event: 'X-SPRAY', pos: '1st', school: "ST XAVIER'S COLLEGIATE SCHOOL" },
    { event: 'X-SPRAY', pos: '2nd', school: 'GD BIRLA' },
    { event: 'X-SPRAY', pos: '3rd', school: 'MODERN HIGH SCHOOL' },
    
    { event: 'X-ACOUSTIC (WESTERN MUSIC)', pos: '1st', school: 'LORETO HOUSE' },
    { event: 'X-ACOUSTIC (WESTERN MUSIC)', pos: '2nd', school: "ST XAVIER'S COLLEGIATE SCHOOL" },
    { event: 'X-ACOUSTIC (WESTERN MUSIC)', pos: '3rd', school: 'HERITAGE SCHOOL' },
    
    { event: 'X-PROSHNOUTTOR', pos: '1st', school: 'BALLYGUNGE SIKSHA SADAN' },
    { event: 'X-PROSHNOUTTOR', pos: '2nd', school: "BHAVAN'S GANGABUX KANORIA VIDYAMANDIR" },
    { event: 'X-PROSHNOUTTOR', pos: '3rd', school: 'CALCUTTA GIRLS HIGH SCHOOL' },
    
    { event: 'X-AVRITTI (HINDI)', pos: '1st', school: 'SRI SRI ACADEMY' },
    { event: 'X-AVRITTI (HINDI)', pos: '2nd', school: 'VIVEKANANDA MISSION SCHOOL' },
    { event: 'X-AVRITTI (HINDI)', pos: '3rd', school: "ST XAVIER'S COLLEGIATE SCHOOL" },
    
    { event: 'X-HACK', pos: '1st', school: 'LA MARTINIERE FOR BOYS' },
    { event: 'X-HACK', pos: '2nd', school: 'SRI SRI ACADEMY' },
    { event: 'X-HACK', pos: '3rd', school: "ST XAVIER'S COLLEGIATE SCHOOL + BALLYGUNGE SIKHA SADAN" },
    
    { event: 'X INNOVATE', pos: '1st', school: 'HERITAGE SCHOOL' },
    { event: 'X INNOVATE', pos: '2nd', school: 'LORETO HOUSE' },
    { event: 'X INNOVATE', pos: '3rd', school: "BHAVANS GANGABUX KANORIA VIDYAMANDIR" },
    
    { event: 'X-PUZZLE', pos: '1st', school: 'MODERN HIGH SCHOOL' },
    { event: 'X-PUZZLE', pos: '2nd', school: 'SRI SRI ACADEMY' },
    { event: 'X-PUZZLE', pos: '3rd', school: 'BALLYGUNGE SIKHA SADAN' },
    
    { event: 'X-COOK', pos: '1st', school: 'MODERN HIGH INTERNATIONAL SCHOOL' },
    { event: 'X-COOK', pos: '2nd', school: "BHAVAN'S GANGABUX KANORIA VIDYAMANDIR" },
    { event: 'X-COOK', pos: '3rd', school: 'MODERN HIGH SCHOOL' },
    
    // DAY 2
    { event: 'X-PAINTING (SKETCHING)', pos: '1st', school: 'VIVEKANANDA MISSION SCHOOL' },
    { event: 'X-PAINTING (SKETCHING)', pos: '2nd', school: 'CALCUTTA GIRLS HIGH SCHOOL' },
    { event: 'X-PAINTING (SKETCHING)', pos: '3rd', school: 'GD BIRLA' },
    
    { event: 'X-PRESS (POSTER MAKING)', pos: '1st', school: "ST XAVIER'S COLLEGIATE SCHOOL" },
    { event: 'X-PRESS (POSTER MAKING)', pos: '2nd', school: "BHAVAN'S GANGABUX KANORIA VIDYAMANDIR" },
    { event: 'X-PRESS (POSTER MAKING)', pos: '3rd', school: 'HERITAGE SCHOOL' },
    
    { event: 'X-60', pos: '1st', school: "ST XAVIER'S COLLEGIATE SCHOOL" },
    { event: 'X-60', pos: '2nd', school: 'BALLYGUNGE SIKSHA SADAN' },
    { event: 'X-60', pos: '3rd', school: 'ASHOK HALL SCHOOL + HERITAGE SCHOOL' },
    
    { event: 'X-ACT', pos: '1st', school: 'HERITAGE SCHOOL' },
    { event: 'X-ACT', pos: '2nd', school: 'MODERN HIGH SCHOOL' },
    { event: 'X-ACT', pos: '3rd', school: 'SRI SRI ACADEMY' },
    
    { event: 'X-RAGA (EASTERN MUSIC)', pos: '1st', school: "ST XAVIER'S COLLEGIATE SCHOOL" },
    { event: 'X-RAGA (EASTERN MUSIC)', pos: '2nd', school: 'MODERN HIGH SCHOOL' },
    { event: 'X-RAGA (EASTERN MUSIC)', pos: '3rd', school: 'GD BIRLA' },
    
    { event: 'X-TRAVAGANCE', pos: '1st', school: "ST. JAMES' SCHOOL" },
    { event: 'X-TRAVAGANCE', pos: '2nd', school: 'MODERN HIGH INTERNATIONAL SCHOOL' },
    { event: 'X-TRAVAGANCE', pos: '3rd', school: 'BALLYGUNGE SIKSHA SADAN' },
    
    { event: 'X-QUIZITE', pos: '1st', school: 'THE HERITAGE SCHOOL' },
    { event: 'X-QUIZITE', pos: '2nd', school: 'SRI SRI ACADEMY' },
    { event: 'X-QUIZITE', pos: '3rd', school: "BHAVANS GANGABUX KANORIA VIDYAMANDIR" },
    
    { event: 'X-BID-AUCTION (CRICKET)', pos: '1st', school: 'SRI SRI ACADEMY' },
    { event: 'X-BID-AUCTION (CRICKET)', pos: '2nd', school: "ST. JAMES' SCHOOL" },
    { event: 'X-BID-AUCTION (CRICKET)', pos: '3rd', school: 'MODERN HIGH INTERNATIONAL SCHOOL' },
    
    { event: 'X-NEGOTIUM', pos: '1st', school: 'GD BIRLA' },
    { event: 'X-NEGOTIUM', pos: '2nd', school: 'LORETO SCHOOL ENTALLY' },
    { event: 'X-NEGOTIUM', pos: '3rd', school: 'MODERN HIGH SCHOOL' },
    
    { event: 'X-TORKOBITORKO', pos: '1st', school: "BHAVANS GANGABUX KANORIA VIDYAMANDIR" },
    { event: 'X-TORKOBITORKO', pos: '2nd', school: "ST. XAVIER'S COLLEGIATE SCHOOL" },
    { event: 'X-TORKOBITORKO', pos: '3rd', school: 'LORETO HOUSE' },
    
    { event: 'X-PIXEL', pos: '1st', school: 'BALLYGUNGE SIKSHA SADAN' },
    { event: 'X-PIXEL', pos: '2nd', school: 'MAHADEVI BIRLA SHISHU VIHAR' },
    { event: 'X-PIXEL', pos: '3rd', school: "BHAVANS GANGABUX KANORIA VIDYAMANDIR" },
    
    { event: 'X-HUNT', pos: '1st', school: "CALCUTTA GIRLS' HIGH SCHOOL" },
    { event: 'X-HUNT', pos: '2nd', school: 'LORETO SCHOOL ELLIOT ROAD' },
    { event: 'X-HUNT', pos: '3rd', school: 'SRI SRI ACADEMY' },
    
    // DAY 3
    { event: 'X-RAPPORTEUR', pos: '1st', school: 'THE B.S.S. SCHOOL' },
    { event: 'X-RAPPORTEUR', pos: '2nd', school: "ST. JOSEPH'S COLLEGE, BOWBAZAR" },
    { event: 'X-RAPPORTEUR', pos: '3rd', school: "BHAVANS GANGABAUX KANORIA VIDYA MANDIR" },
    
    { event: 'X-CALIBRE', pos: '1st', school: 'SXCS' },
    { event: 'X-CALIBRE', pos: '2nd', school: 'SOUTH CITY INTERNATIONAL' },
    { event: 'X-CALIBRE', pos: '3rd', school: 'LA MARTINNIERRE FOR BOYS' },
    
    { event: 'X-HIBIT', pos: '1st', school: 'SXCS' },
    { event: 'X-HIBIT', pos: '2nd', school: 'MAHADEVI BIRLA SHISHU VIHAR' },
    { event: 'X-HIBIT', pos: '3rd', school: 'G.D. BIRLA' },
    
    { event: 'X-HOP', pos: '1st', school: 'BSS. SCHOOL' },
    { event: 'X-HOP', pos: '2nd', school: 'LORETO HOUSE' },
    
    { event: 'X-DIGI', pos: '1st', school: 'SOUTH CITY INTERNATIONAL' },
    { event: 'X-DIGI', pos: '2nd', school: 'CALCUTTA GIRLS HIGH SCHOOL' },
    { event: 'X-DIGI', pos: '3rd', school: 'G.D. BIRLA' },
    
    { event: 'X-KOBITA', pos: '1st', school: 'LORETO ENTALLY' },
    { event: 'X-KOBITA', pos: '2nd', school: 'MAHADEVI BIRLA SHISHU VIHAR' },
    { event: 'X-KOBITA', pos: '3rd', school: 'HERITAGE SCHOOL' },
    
    { event: 'X-ALAAP', pos: '1st', school: 'BHAWANS GANGABAUX KANORIA VIDYA MANDIR' },
    { event: 'X-ALAAP', pos: '2nd', school: 'THE HERITAGE SCHOOL' },
    { event: 'X-ALAAP', pos: '3rd', school: 'SXCS' },
    
    { event: 'X-KALA', pos: '1st', school: 'G.D. BIRLA' },
    { event: 'X-KALA', pos: '2nd', school: 'THE HERITAGE SCHOOL' },
    { event: 'X-KALA', pos: '3rd', school: 'SRI SRI ACADEMY' },
    
    { event: 'X-TEMPORE', pos: '1st', school: 'THE HERITAGE SCHOOL' },
    { event: 'X-TEMPORE', pos: '2nd', school: 'BHAWANS GANGABAUX KANORIA VIDYA MANDIR' },
    { event: 'X-TEMPORE', pos: '3rd', school: 'LORETO HOUSE' },
    
    { event: 'X-NATOK', pos: '1st', school: 'SXCS' },
    { event: 'X-NATOK', pos: '2nd', school: "ST. JOSEPH'S COLLEGE." },
    { event: 'X-NATOK', pos: '3rd', school: 'LORETO HOUSE' },
    
    { event: 'X-GOLPO', pos: '1st', school: 'SXCS' },
    { event: 'X-GOLPO', pos: '2nd', school: 'SRI SRI ACADEMY' },
    { event: 'X-GOLPO', pos: '3rd', school: "BHAWAN'S GANGABAUX KANORIA VIDYA MANDIR" },
    
    { event: 'X-VIBRANCE', pos: '1st', school: 'MODERN HIGH SCHOOL' },
    { event: 'X-VIBRANCE', pos: '2nd', school: 'VIVEKANANDA MISSION SCHOOL' },
    { event: 'X-VIBRANCE', pos: '3rd', school: 'SOUTH CITY INTERNATIONAL' },
    
    { event: 'X-GOAL (BOYS)', pos: '1st', school: "St. MARY'S SHILLONG" },
    { event: 'X-GOAL (BOYS)', pos: '2nd', school: 'SXCS' },
    
    { event: 'X-GOAL (GIRLS)', pos: '1st', school: 'MODERN HIGH SCHOOL' },
    { event: 'X-GOAL (GIRLS)', pos: '2nd', school: "BHAWAN'S GANGABAUX KANORIA VIDYA MANDIR" },
    
    { event: 'X - REELS', pos: '1st', school: 'ST. JAMES' },
    { event: 'X - REELS', pos: '2nd', school: 'LORETO HOUSE' },
    { event: 'X - REELS', pos: '3rd', school: 'SXCS' },
];

// ===================================================================
// 3. SCHOOL NAME NORMALIZATION 
// ===================================================================
// Map school names from prize data to registration sheet abbreviations
function findSheet(schoolName) {
    const sn = schoolName.toUpperCase().trim();
    
    // Direct matches and variations
    const schoolMap = {
        'MODERN HIGH INTERNATIONAL SCHOOL': 'MHSI',
        'ST JAMES SCHOOL': 'SJS',
        "ST. JAMES' SCHOOL": 'SJS',
        "ST. JAMES": 'SJS',
        'LA MARTINIERE FOR BOYS': 'LMB',
        'LA MARTINNIERRE FOR BOYS': 'LMB',
        'HERITAGE SCHOOL': 'THS',
        'THE HERITAGE SCHOOL': 'THS',
        'GD BIRLA SCHOOL': 'GDB',
        'GD BIRLA': 'GDB',
        'G.D. BIRLA': 'GDB',
        'MODERN HIGH SCHOOL': 'MHS',
        "ST XAVIER'S BURDWAN": 'SXSB',
        'SRI SRI ACADEMY': 'SSA',
        'ASHOK HALL SCHOOL': 'AHS',
        'LORETO SCHOOL, ELLIOT ROAD': 'LORETO ELLIOT',
        'LORETO SCHOOL ELLIOT ROAD': 'LORETO ELLIOT',
        "ST XAVIER'S COLLEGIATE SCHOOL": 'SXCS',
        "ST. XAVIER'S COLLEGIATE SCHOOL": 'SXCS',
        'SXCS': 'SXCS',
        'SOUTH CITY INTERNATIONAL SCHOOL': 'SCIS',
        'SOUTH CITY INTERNATIONAL': 'SCIS',
        "BHAVANS GANGABUX KANORIA VIDYAMANDIR": 'BGKV',
        "BHAVAN'S GANGABUX KANORIA VIDYAMANDIR": 'BGKV',
        "BHAVAN'S GANGABAUX KANORIA VIDYA MANDIR": 'BGKV',
        "BHAWANS GANGABAUX KANORIA VIDYA MANDIR": 'BGKV',
        "BHAVANS GANGABAUX KANORIA VIDYA MANDIR": 'BGKV',
        "BHAWAN'S GANGABAUX KANORIA VIDYA MANDIR": 'BGKV',
        'BIRLA HIGH SCHOOL': 'BHS',
        'LORETO HOUSE': 'LORETO HOUSE',
        'BALLYGUNGE SIKSHA SADAN': 'BSS',
        'BALLYGUNGE SIKHA SADAN': 'BSS',
        'CALCUTTA GIRLS HIGH SCHOOL': 'CGHS',
        "CALCUTTA GIRLS' HIGH SCHOOL": 'CGHS',
        'LORETO ENTALLY': 'LORETO ENTALLY',
        'LORETO SCHOOL ENTALLY': 'LORETO ENTALLY',
        'VIVEKANANDA MISSION SCHOOL': 'VMS',
        'THE B.S.S. SCHOOL': 'BSS',
        'BSS. SCHOOL': 'BSS',
        "ST. JOSEPH'S COLLEGE, BOWBAZAR": 'SJC',
        "ST. JOSEPH'S COLLEGE.": 'SJC',
        'MAHADEVI BIRLA SHISHU VIHAR': 'MBSV',
        "ST. MARY'S SHILLONG": 'SMSS',
        "St. MARY'S SHILLONG": 'SMSS',
    };
    
    return schoolMap[sn] || schoolMap[schoolName] || null;
}

// Map event names from prize data to registration event names
function findRegEvent(prizeEventName) {
    const eventMap = {
        'X-FIFA': 'X-FIFA',
        'X-PONG (BOYS)': 'X-PONG BOYS',
        'X-PONG (GIRLS)': 'X-PONG GIRLS',
        'X-KHO KHO (BOYS)': 'X-KHO BOYS',
        'X-KHO KHO (GIRLS)': 'X-KHO GIRLS',
        'X-PULL (BOYS)': 'X-PULL BOYS',
        'X-PULL (GIRLS)': 'X-PULL GIRLS',
        'X-WICKET': 'X-WICKET',
        'X-MATE (CHESS)': 'X-MATE',
        'X-HOOP (BASKETBALL BOYS)': 'X-HOOP BOYS',
        'X-HOOP BASKETBALL GIRLS': 'X-HOOP GIRLS',
        'X-SCRIPT (ENGLISH)': 'X-SCRIPT',
        'X-SCRIPT (HINDI)': 'X-SCRIPT',
        'X-SPRAY': 'X-SPRAY',
        'X-ACOUSTIC (WESTERN MUSIC)': 'X-ACOUSTIC',
        'X-PROSHNOUTTOR': 'X-PROSHNOTTOR',
        'X-AVRITTI (HINDI)': 'X-AVRITTI',
        'X-HACK': 'X-HACK',
        'X INNOVATE': 'X-INNOVATE',
        'X-PUZZLE': 'X-PUZZLE',
        'X-COOK': 'X-COOK',
        'X-PAINTING (SKETCHING)': 'X-PAINTING',
        'X-PRESS (POSTER MAKING)': 'X-PRESS',
        'X-60': 'X-60',
        'X-ACT': 'X-ACT',
        'X-RAGA (EASTERN MUSIC)': 'X-RAGA',
        'X-TRAVAGANCE': 'X-TRAVAGANCE',
        'X-QUIZITE': 'X-QUIZITE',
        'X-BID-AUCTION (CRICKET)': 'X-BID',
        'X-NEGOTIUM': 'X-NEGOTIUM',
        'X-TORKOBITORKO': 'X-TORKOBITORKO',
        'X-PIXEL': 'X-PIXEL',
        'X-HUNT': 'X-HUNT',
        'X-RAPPORTEUR': 'X-RAPPORTEUR',
        'X-CALIBRE': 'X-CALIBRE',
        'X-HIBIT': 'X-HIBIT',
        'X-HOP': 'X-HOP',
        'X-DIGI': 'X-DIGI',
        'X-KOBITA': 'X-KOBITA',
        'X-ALAAP': 'X-ALAAP',
        'X-KALA': 'X-KALA',
        'X-TEMPORE': 'X-TEMPORE',
        'X-NATOK': 'X-NATAK',
        'X-GOLPO': 'X-GOLPO',
        'X-VIBRANCE': 'X-VIBRANCE',
        'X-GOAL (BOYS)': 'X-GOAL BOYS',
        'X-GOAL (GIRLS)': 'X-GOAL GIRLS',
        'X - REELS': 'X-REEL',
    };
    return eventMap[prizeEventName] || prizeEventName;
}

// ===================================================================
// 4. BUILD THE OUTPUT DATA
// ===================================================================
const outputRows = [['Event', 'Position', 'School', 'Participant']];
const warnings = [];

prizeData.forEach(prize => {
    // Handle tied/joint prizes (school names with "+")
    const schools = prize.school.split('+').map(s => s.trim());
    
    schools.forEach(schoolName => {
        const sheetName = findSheet(schoolName);
        const regEvent = findRegEvent(prize.event);
        
        if (!sheetName) {
            warnings.push(`No sheet found for school: "${schoolName}" (event: ${prize.event})`);
            // Still add the row without participant
            outputRows.push([prize.event, prize.pos, schoolName, '']);
            return;
        }
        
        const schoolReg = registrations[sheetName];
        if (!schoolReg) {
            warnings.push(`No registration data for sheet: ${sheetName}`);
            outputRows.push([prize.event, prize.pos, schoolName, '']);
            return;
        }
        
        // Find participants for this event from this school
        let participants = schoolReg[regEvent];
        
        if (!participants || participants.length === 0) {
            warnings.push(`No participants found for event "${regEvent}" in sheet "${sheetName}" (prize event: ${prize.event})`);
            outputRows.push([prize.event, prize.pos, schoolName, '']);
            return;
        }
        
        // If specific participant mentioned (like chess), only add that person
        if (prize.specificParticipant) {
            outputRows.push([prize.event, prize.pos, schoolName, prize.specificParticipant]);
        } else {
            // Add all participants from registration
            participants.forEach(p => {
                outputRows.push([prize.event, prize.pos, schoolName, p]);
            });
        }
    });
});

// ===================================================================
// 5. CREATE EXCEL FILE
// ===================================================================
const newWb = XLSX.utils.book_new();
const newWs = XLSX.utils.aoa_to_sheet(outputRows);

// Set column widths to match original format
newWs['!cols'] = [
    { wch: 35 },  // Event
    { wch: 10 },  // Position
    { wch: 50 },  // School
    { wch: 35 },  // Participant
];

XLSX.utils.book_append_sheet(newWb, newWs, 'Sheet');

const outputFile = path.join(__dirname, 'X_Uberance_2026_Winners.xlsx');
XLSX.writeFile(newWb, outputFile);

console.log(`\n✅ Excel file created: ${outputFile}`);
console.log(`Total rows (including header): ${outputRows.length}`);
console.log(`\n⚠️  Warnings (${warnings.length}):`);
warnings.forEach(w => console.log(`  - ${w}`));

// Print some sample rows
console.log(`\nSample rows:`);
for (let i = 0; i < Math.min(20, outputRows.length); i++) {
    console.log(`  ${JSON.stringify(outputRows[i])}`);
}
