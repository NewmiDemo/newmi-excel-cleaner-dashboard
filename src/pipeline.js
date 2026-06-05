/**
 * Newmi Data Cleaner MVP - In-Browser Processing Pipeline
 * 
 * This module implements all data engineering, column fingerprinting, cleaning,
 * regex parsing, and simultaneous row explosion logic with 100% data fidelity.
 */

// Standard Care Plans List (sorted longest-first inside the module for search precision)
export const PLANS = [
    "FemCare (Menopause) Advanced", "Femcare (General Health) Optima",
    "Femcare (General Health) Basic", "FemCare (PCOS) Advanced",
    "FemCare (Menopause) Basic", "Cancer Care (Post Recovery)",
    "Cycle Restore Nutrition Care", "Total Wellness Nutrition Care",
    "Wellness - Diet Plan -12 Month", "Pregnancy Care Plan",
    "Pregnancy Care (360)", "PregCare Nutrition Program",
    "Fertility Care Plan", "Weight Management Plan",
    "FemCare (PCOS) Optima", "Femcare (General Health)",
    "FemCare (General Health)", "General Health Optima",
    "General Health Basic", "Femcare (PCOS) Basic",
    "FemCare (PCOS) Basic", "WomenLeads Care+",
    "Menopause Optima", "Preventive Care Basic",
    "Femcare (Menopause)", "FemCare (Menopause)",
    "Pregnancy care", "Pregnancy Care", "Femcare (PCOS)",
    "FemCare (PCOS)", "WomenCare 360", "Yoga 12 Month",
    "PCOS Optima", "PCOS Basic", "PCOS/PCOD", "PCOS Demo",
    "Early Parenting", "Pregcare 360", "Cervical KitW",
    "Menopause", "PregOptima", "PregBasic", "Her 360",
    "FertiCare", "PregCare", "General Health", "Yoga Plan",
    "Donot use this"
];

// Sort plans by length descending once for regular expression matching
const SORTED_PLANS = [...PLANS].sort((a, b) => b.length - a.length);
const PLAN_REGEX_STR = SORTED_PLANS.map(p => p.replace(/[-\/\\^$*+?.()|[\]{}]/g, '\\$&')).join('|');
const PLAN_PAT = new RegExp(PLAN_REGEX_STR, 'g');

// Personal email domains to filter company association
const PERSONAL_DOMAINS = new Set([
    "gmail.com", "yahoo.com", "outlook.com", "hotmail.com", "rediffmail.com", "ymail.com",
    "gamil.com", "gimal.com", "gimail.com", "gmial.com", "googlemail.com",
    "ryahoo.com", "hotmail.com", "outlook.com", "icloud.com", "rediff.com",
    "rediffmail.com", "rediffgmail.com", "rediffmailc.com", "rocketmail.com", "ymail.com",
    "indiamail.com", "mobileemail.com"
]);

// Development environment check for debug logging
const isDev = false;

export const EXCLUDED_COMPANIES = new Set([
  "newmi care demo", "wrishila_newmi", "wrishila newmi", "na", "n/a", "blank", "undefined", "null", "none"
]);

export const CANONICAL_MAP = {
  'abbott': 'Abbott',
  'abhi': 'ABHI',
  'accenture': 'Accenture',
  'accertify': 'Accertify',
  'adityabirla': 'Aditya Birla',
  'adp': 'ADP',
  'airtel': 'Airtel',
  'allstate': 'Allstate',
  'amex': 'Amex',
  'boeing': 'Boeing',
  'brillio': 'Brillio',
  'bt': 'BT',
  'careinsurance': 'Care Insurance',
  'cyient': 'Cyient',
  'dbsi': 'DBSI',
  'deloitte': 'Deloitte',
  'elililly': 'Eli Lilly',
  'epam': 'EPAM',
  'flipkart': 'Flipkart',
  'gtindus': 'GT Indus',
  'heregroup': 'Here Group',
  'hpe': 'HPE',
  'kla': 'KLA',
  'loophealth': 'Loop Health',
  'loreal': 'Loreal',
  'marsh': 'Marsh',
  'marvell': 'Marvell',
  'morningstar': 'Morning Star',
  'newmi': 'Newmi Care',
  'newmicare': 'Newmi Care',
  'pepsico': 'Pepsico',
  'phonepe': 'PhonePe',
  'pinelabs': 'Pine Labs',
  'prudent': 'Prudent',
  'quickheal': 'Quickheal',
  'realpage': 'Real Page',
  'reliance': 'Reliance',
  'sharechat': 'ShareChat',
  'siemens': 'Siemens',
  'smfg': 'SMFG',
  'stryker': 'Stryker',
  'synechron': 'Synechron',
  'target': 'Target',
  'titan': 'Titan',
  'tmdai': 'TMDAI',
  'tmgsl': 'TMGSL',
  'tmlcvbu': 'TML_CVBU',
  'tml_cvbu': 'TML_CVBU',
  'tmlevbu': 'TML_EVBU',
  'tml_evbu': 'TML_EVBU',
  'tmlpvbu': 'TML_PVBU',
  'tml_pvbu': 'TML_PVBU',
  'usl': 'USL',
  'virtusa': 'Virtusa',
  'volvo': 'Volvo',
  'wellsfargo': 'Wells Fargo',
  'westerndigital': 'Western Digital',
  'workday': 'Workday',
  'acme': 'Acme',
  'mrudulacare': 'Mrudula Care'
};

export function isExcludedCompany(co) {
  if (!co) return true;
  const normalized = String(co).trim().toLowerCase();
  
  if (normalized === "" || EXCLUDED_COMPANIES.has(normalized)) {
    return true;
  }
  
  const specificExclusions = [
    "gmail", "gamil", "gimal", "gimail", "gmial", "gmaili", "gmailll", "googlemail",
    "yahoo", "ryahoo", "hotmail", "outlook", "icloud", "rediffmail", "rediff",
    "rediffgmail", "rediffmailc", "rocketmail", "ymail", "indiamail", "mobileemail",
    "123gmail", "019gmail"
  ];
  if (specificExclusions.includes(normalized)) {
    return true;
  }

  if (normalized.endsWith("gmail")) {
    return true;
  }

  if (/(gmail|gamil|gimal|gimail|gmial|googlemail)/i.test(normalized)) {
    return true;
  }

  if (/(yahoo|ryahoo|ymail)/i.test(normalized)) {
    return true;
  }

  if (/(hotmail|outlook|icloud|rediff|rocketmail)/i.test(normalized)) {
    return true;
  }

  if (/^\d+.*?(mail|domain|g[ia]m[ia]l|yahoo|outlook|hotmail|rediff|icloud|ymail)/i.test(normalized)) {
    return true;
  }

  if (normalized.includes("@") || normalized.includes(".")) {
    return true;
  }

  return false;
}

export function getCleanCompany(co) {
  if (!co) return "";
  let val = String(co).trim();
  
  if (isExcludedCompany(val)) return "";

  const hasPlanArtifact = /(femcare|pregcare|pregnancy care|menopause|pmos|pcos|care plan|womencare|womenleads|general health|yoga plan|donot use this)/i.test(val);
  const hasColon = val.includes(':');
  
  if (hasPlanArtifact && hasColon) {
    const parts = val.split(':').map(p => p.trim());
    for (const part of parts) {
      const cleanedPart = getCleanCompany(part);
      if (cleanedPart) return cleanedPart;
    }
    return "";
  }

  const normVal = val.toLowerCase().replace(/[\s_\-]+/g, '');
  if (CANONICAL_MAP[normVal]) {
    return CANONICAL_MAP[normVal];
  }
  
  const sortedKeys = Object.keys(CANONICAL_MAP).sort((a, b) => b.length - a.length);
  for (const key of sortedKeys) {
    if (val.toLowerCase().indexOf(key) !== -1) {
      return CANONICAL_MAP[key];
    }
  }

  if (hasPlanArtifact || val.length > 25) {
    return "";
  }

  return normalizeCompanyName(val);
}

/**
 * Returns empty string if the value is undefined, null, NaN, or equivalent N/A strings.
 * Otherwise returns trimmed String.
 */
export function safeText(value) {
    if (value === undefined || value === null) return "";
    const text = String(value).trim();
    if (!text) return "";
    const upper = text.toUpperCase();
    if (["NA", "N/A", "NAN", "NONE", "NULL", "UNDEFINED"].includes(upper)) return "";
    return text;
}

export function safeMoney(value, onInvalid, onMissing) {
    if (value === undefined || value === null) {
        if (typeof onMissing === "function") onMissing();
        return 0;
    }
    if (typeof value === "number") {
        if (isNaN(value)) {
            if (typeof onInvalid === "function") onInvalid();
            return 0;
        }
        return value;
    }
    const str = String(value).trim();
    if (!str) {
        if (typeof onMissing === "function") onMissing();
        return 0;
    }
    const upper = str.toUpperCase();
    if (["NA", "N/A", "NAN", "NONE", "NULL", "UNDEFINED"].includes(upper)) {
        if (typeof onMissing === "function") onMissing();
        return 0;
    }
    const cleanStr = str.replace(/[₹,\s]/g, "");
    if (!cleanStr) {
        if (typeof onMissing === "function") onMissing();
        return 0;
    }
    const num = Number(cleanStr);
    if (isNaN(num)) {
        if (typeof onInvalid === "function") onInvalid();
        return 0;
    }
    return num;
}

/**
 * Helper to split value safely by separator, calling safeText first.
 */
export function safeSplit(value, separator) {
    const text = safeText(value);
    if (!text) return [];
    return text.split(separator).map(v => safeText(v)).filter(Boolean);
}

/**
 * Helper to split value safely by separator and keep empty elements.
 */
export function safeSplitKeepEmpty(value, separator) {
    const text = safeText(value);
    if (!text) return [""];
    return text.split(separator).map(v => safeText(v));
}

/**
 * Multi-header cell value lookup helper. Matches exact or case-insensitive trimmed headers.
 */
export function getCell(row, possibleColumnNames, defaultValue = "") {
    if (!row) return defaultValue;
    const columns = Array.isArray(possibleColumnNames) ? possibleColumnNames : [possibleColumnNames];
    for (const col of columns) {
        if (Object.prototype.hasOwnProperty.call(row, col)) {
            return safeText(row[col]);
        }
    }
    const normalizedMap = Object.create(null);
    for (const key of Object.keys(row)) {
        normalizedMap[safeText(key).toLowerCase()] = key;
    }
    for (const col of columns) {
        const key = normalizedMap[safeText(col).toLowerCase()];
        if (key !== undefined) return safeText(row[key]);
    }
    return defaultValue;
}

/**
 * Checks if an email belongs to a personal domain.
 */
export function isPersonalEmail(email) {
    const text = safeText(email);
    if (!text) return false;
    const parts = safeSplit(text, "@");
    if (parts.length < 2) return false;
    const domain = parts[parts.length - 1].toLowerCase();
    return PERSONAL_DOMAINS.has(domain);
}

/**
 * Normalizes company names.
 */
export function normalizeCompanyName(name) {
    const s = safeText(name);
    if (!s) return "";
    
    const normVal = s.toLowerCase().replace(/[\s_\-]+/g, '');
    if (CANONICAL_MAP[normVal]) {
        return CANONICAL_MAP[normVal];
    }
    
    // Capitalize first letter of each word
    return safeSplit(s, /\s+/).map(w => w.charAt(0).toUpperCase() + w.slice(1).toLowerCase()).join(" ");
}

/**
 * Date-only YYYY-MM-DD formatter.
 */
export function formatDateOnly(val) {
    if (val === undefined || val === null) return "";
    if (val instanceof Date) {
        if (!isNaN(val.getTime())) {
            return val.toISOString().split('T')[0];
        }
        return "";
    }
    const str = safeText(val);
    if (!str) return "";
    
    // Excel Serial Dates
    if (/^\d+(\.\d+)?$/.test(str)) {
        const serial = Number(str);
        const date = new Date(Math.round((serial - 25569) * 86400 * 1000));
        if (!isNaN(date.getTime())) {
            return date.toISOString().split('T')[0];
        }
    }
    
    // Standard YYYY-MM-DD match
    const dateMatch = str.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})/);
    if (dateMatch) {
        const y = dateMatch[1];
        const m = String(dateMatch[2]).padStart(2, '0');
        const d = String(dateMatch[3]).padStart(2, '0');
        return `${y}-${m}-${d}`;
    }
    
    // Try native parser
    const parsed = new Date(str);
    if (!isNaN(parsed.getTime())) {
        return parsed.toISOString().split('T')[0];
    }
    return str;
}

/**
 * Cleans NA and blank values to empty strings.
 */
export function cleanNA(val) {
    return safeText(val);
}

/**
 * Classifies clinic type based on clinic name.
 */
export function getClinicType(clinic) {
    const c = String(clinic || "").trim();
    const lower = c.toLowerCase();
    if (c === "Newmi Care" || lower === "newmi care") {
        return "B2B/Online";
    }
    if (lower.includes("newmi women & child clinic") || 
        lower.includes("newmi's women & child clinic") || 
        lower.includes("newmi’s women & child clinic")) {
        return "COCO";
    }
    return "DOCO";
}

/**
 * Identifies file type by exact column fingerprint matching.
 */
export function identifyFileType(headers) {
    const c = new Set(headers.map(h => String(h).trim()));
    
    // 1. ONLINE_CONSULTATION
    if (c.has("Doctor") && c.has("Patient Name") && c.has("Benefit Type") && c.has("Online Consultation Number")) {
        return "ONLINE_CONSULTATION";
    }
    // 2. GROUP_SESSION
    if (c.has("Expert") && c.has("Participants") && c.has("Emails") && c.has("Participant's Company Names")) {
        return "GROUP_SESSION";
    }
    // 3. PATIENT_PROFILE_PLAN
    if (c.has("Plan Name") && c.has("ID") && (c.has("Parent Family Member") || c.has("Caregiver name") || c.has("RCH ID") || c.has("Enrollment Source") || c.has("Company"))) {
        return "PATIENT_PROFILE_PLAN";
    }
    // 4. EXISTING_LAB_DATA
    if (c.has("Order Date") && c.has("SKU(s)") && c.has("Lab") && c.has("Instructions") && c.has("Discount (%)")) {
        return "EXISTING_LAB_DATA";
    }
    // 5. NEW_LAB_REPORT
    if (c.has("Home Collection Charges") && c.has("SKU") && c.has("Net Price") && c.has("Patient Registration")) {
        return "NEW_LAB_REPORT";
    }
    // 6. OFFLINE_VISIT
    if (c.has("Consultation Order") && c.has("SKU") && c.has("Net Price") && c.has("Patient Order Count")) {
        return "OFFLINE_VISIT";
    }
    return "UNKNOWN";
}

/**
 * Parses Parent Family Member relationship and name.
 */
export function parseFamily(val) {
    if (val === undefined || val === null) {
        return { type: "NA", name: "NA", id: "NA" };
    }
    const v = String(val).trim();
    const upper = v.toUpperCase();
    if (v === "" || upper === "NA" || upper === "N/A" || upper === "NAN" || upper === "NULL" || upper === "NONE") {
        return { type: "NA", name: "NA", id: "NA" };
    }
    if (v === "Merge Family Member") {
        return { type: "NA", name: "NA", id: "NA" };
    }
    if (v === "Parent Patient") {
        return { type: "Self", name: "NA", id: "NA" };
    }
    
    // Match structure using cleaned string to support strict regex
    const cleaned = v.replace(/[()]/g, "");
    const match = cleaned.match(/^(.+?)\s*((\d+))\s*-\s*(.+)$/);
    if (match) {
        return { name: match[1].trim(), id: match[2].trim(), type: match[4].trim() };
    }
    
    return { type: v, name: "NA", id: "NA" };
}

/**
 * Splitting SKU(s) using suffix-ending pattern.
 */
export function splitSKUs(raw) {
    if (!raw) return [];
    const str = String(raw).trim();
    const upper = str.toUpperCase();
    if (upper === "NA" || upper === "N/A" || upper === "NAN" || upper === "NULL" || upper === "NONE" || str === "") {
        return [];
    }
    
    // Splitting suffix exactly: \s*-\s*(Pathology|Radiology)\s*\(x(0|1|2)\)
    const regex = /\s*-\s*(Pathology|Radiology)\s*\(x(0|1|2)\)/gi;
    const matches = [];
    let match;
    regex.lastIndex = 0;
    while ((match = regex.exec(str)) !== null) {
        matches.push({
            start: match.index,
            end: regex.lastIndex,
            text: match[0]
        });
    }
    
    if (matches.length === 0) {
        return [str];
    }
    
    const parts = [];
    let lastIdx = 0;
    for (const m of matches) {
        const chunk = str.substring(lastIdx, m.end).trim();
        if (chunk) {
            parts.push(chunk);
        }
        lastIdx = m.end;
    }
    if (lastIdx < str.length) {
        const leftover = str.substring(lastIdx).trim();
        if (leftover) {
            parts.push(leftover);
        }
    }
    return parts;
}

export function isValidSKU(sku) {
    if (!sku) return false;
    const s = String(sku).trim().toLowerCase();
    const blacklist = new Set([
        "x0", "x1", "x2", "y0", "y1", "y2", 
        "(x0)", "(x1)", "(x2)", "(y0)", "(y1)", "(y2)",
        "2 hrs (x1)", "23 (x1)", "2 hrs", "23",
        "na", "n/a", "unknown", "donot use this", "none", "null"
    ]);
    if (blacklist.has(s)) return false;
    if (/^\(?[xy][0-2]\)?$/i.test(s)) return false;
    return true;
}

export function makeSafeKeyPart(value) {
    if (value === undefined || value === null) return "";
    let str = String(value).trim();
    const upper = str.toUpperCase();
    if (["", "NA", "N/A", "NAN", "NONE", "NULL", "UNDEFINED"].includes(upper)) {
        return "";
    }
    // Collapse multiple spaces
    str = str.replace(/\s+/g, " ");
    
    // Normalize date values to YYYY-MM-DD where applicable
    const testDate = formatDateOnly(str);
    if (/^\d{4}-\d{2}-\d{2}$/.test(testDate)) {
        str = testDate;
    }
    
    return str.toLowerCase();
}

export function makeBusinessKey(row, sourceGroup) {
    if (!row) return "";
    const group = String(sourceGroup).trim().toUpperCase();
    
    if (group === "ONLINE_CONSULTATION" || group === "SHEET1") {
        const patVal = row["Patient ID"] || row["Patient Name"] || "";
        return [
            row["Order ID"],
            patVal,
            row["Appointment Time"],
            row["Benefit Type"],
            row["Doctor"],
            row["Clinic"],
            row["Company Name"]
        ].map(makeSafeKeyPart).join("||");
    }
    
    if (group === "GROUP_SESSION" || group === "SHEET2") {
        return [
            row["Order ID"],
            row["Participant"],
            row["Email"],
            row["Appointment Time"],
            row["Benefit Type"],
            row["Expert"],
            row["Company Name"]
        ].map(makeSafeKeyPart).join("||");
    }
    
    if (group === "PATIENT_PROFILE_PLAN" || group === "SHEET3") {
        const idVal = row["ID"] || "";
        const emailVal = row["Email ID"] || "";
        const nameVal = row["Name"] || "";
        
        if (makeSafeKeyPart(idVal)) {
            return [
                idVal,
                row["Company Name"],
                row["Plan Name"],
                row["Care Plan Start Date"],
                row["Care Plan End Date"],
                row["Patient Type"]
            ].map(makeSafeKeyPart).join("||");
        } else if (makeSafeKeyPart(emailVal)) {
            return [
                emailVal,
                row["Company Name"],
                row["Plan Name"],
                row["Care Plan Start Date"],
                row["Care Plan End Date"]
            ].map(makeSafeKeyPart).join("||");
        } else {
            return [
                nameVal,
                row["Company Name"],
                row["Plan Name"],
                row["Care Plan Start Date"],
                row["Care Plan End Date"]
            ].map(makeSafeKeyPart).join("||");
        }
    }
    
    if (group === "EXISTING_LAB_DATA" || group === "SHEET4") {
        const patVal = row["Patient ID"] || row["Patient"] || "";
        return [
            row["Order ID"],
            patVal,
            row["Order Date"],
            row["SKU(s)"],
            row["Lab"],
            row["Clinic"]
        ].map(makeSafeKeyPart).join("||");
    }
    
    if (group === "NEW_LAB_REPORT" || group === "SHEET5") {
        const idVal = row["Patient ID"] || "";
        const emailVal = row["Patient Email"] || "";
        const nameVal = row["Patient Name"] || "";
        
        if (makeSafeKeyPart(idVal)) {
            return [
                row["Order ID"],
                row["SKU"],
                idVal,
                row["Date"],
                row["Lab"],
                row["Clinic"]
            ].map(makeSafeKeyPart).join("||");
        } else if (makeSafeKeyPart(emailVal)) {
            return [
                row["Order ID"],
                row["SKU"],
                emailVal,
                row["Date"],
                row["Lab"],
                row["Clinic"]
            ].map(makeSafeKeyPart).join("||");
        } else {
            return [
                row["Order ID"],
                row["SKU"],
                nameVal,
                row["Date"],
                row["Lab"],
                row["Clinic"]
            ].map(makeSafeKeyPart).join("||");
        }
    }
    
    if (group === "OFFLINE_VISIT" || group === "SHEET6") {
        const idVal = row["Patient ID"] || "";
        const emailVal = row["Patient Email"] || "";
        const nameVal = row["Patient Name"] || "";
        
        if (makeSafeKeyPart(idVal)) {
            return [
                row["Consultation Order"],
                row["SKU"],
                idVal,
                row["Order Date"],
                row["Doctor"],
                row["Clinic"]
            ].map(makeSafeKeyPart).join("||");
        } else if (makeSafeKeyPart(emailVal)) {
            return [
                row["Consultation Order"],
                row["SKU"],
                emailVal,
                row["Order Date"],
                row["Doctor"],
                row["Clinic"]
            ].map(makeSafeKeyPart).join("||");
        } else {
            return [
                row["Consultation Order"],
                row["SKU"],
                nameVal,
                row["Order Date"],
                row["Doctor"],
                row["Clinic"]
            ].map(makeSafeKeyPart).join("||");
        }
    }
    
    return "";
}

export function deriveCompanyFromEmail(email, knownCompanies) {
    const parts = safeSplit(email, "@");
    if (parts.length < 2) return { company: "", flag: "Company Not Inferred" };
    const domainPart = parts[1];
    const dotParts = safeSplit(domainPart, ".");
    if (dotParts.length === 0) return { company: "", flag: "Company Not Inferred" };
    const token = dotParts[0];
    if (!token) return { company: "", flag: "Company Not Inferred" };
    
    const tokenNorm = token.toLowerCase().replace(/[^a-z0-9]/g, "");
    const fallbackCompanies = ["Allstate", "Boeing", "Marsh", "Newmi Care", "BT"];
    let matchedCompany = null;
    
    if (knownCompanies) {
        for (const co of knownCompanies) {
            const coNorm = String(co).trim().toLowerCase().replace(/[^a-z0-9]/g, "");
            if (coNorm === tokenNorm) {
                matchedCompany = co;
                break;
            }
        }
    }
    
    if (!matchedCompany) {
        for (const co of fallbackCompanies) {
            const coNorm = String(co).trim().toLowerCase().replace(/[^a-z0-9]/g, "");
            if (coNorm === tokenNorm) {
                matchedCompany = co;
                break;
            }
        }
    }
    
    if (matchedCompany) {
        return { company: matchedCompany, flag: "Passed" };
    } else {
        return { company: token.toUpperCase(), flag: "Company inferred from email" };
    }
}

export function cleanAndFilterCompany(companyVal, knownCompanies) {
    if (companyVal === undefined || companyVal === null) {
        return { value: "", isDropped: false, dqFlag: "Passed", isNotActivated: false, isNaConverted: false, isNotActivatedRemoved: false };
    }
    let value = String(companyVal).trim();
    
    let isNotActivated = false;
    if (/Not Activated/i.test(value)) {
        isNotActivated = true;
    }
    value = value.replace(/\s*\(?\s*Not Activated\s*\)?/gi, "").trim();
    
    const upper = value.toUpperCase().replace(/\./g, "").trim();
    if (["", "NA", "N/A", "NAN", "NONE", "NULL", "UNDEFINED"].includes(upper) || ["NA", "N/A", "NAN", "NONE", "NULL", "UNDEFINED"].includes(value.toUpperCase())) {
        return { value: "", isDropped: false, dqFlag: "Passed", isNotActivated, isNaConverted: (value !== ""), isNotActivatedRemoved: isNotActivated };
    }
    
    const cleanedLower = value.toLowerCase().replace(/_/g, " ").trim();
    if (cleanedLower === "newmi care demo" || cleanedLower === "wrishila newmi") {
        return { value: "", isDropped: true, dqFlag: "Passed", isNotActivated, isNaConverted: false, isNotActivatedRemoved: isNotActivated };
    }
    
    if (value.includes("@")) {
        const derived = deriveCompanyFromEmail(value, knownCompanies);
        const derivedLower = derived.company.toLowerCase().replace(/_/g, " ").trim();
        if (derivedLower === "newmi care demo" || derivedLower === "wrishila newmi") {
            return { value: "", isDropped: true, dqFlag: "Passed", isNotActivated, isNaConverted: false, isNotActivatedRemoved: isNotActivated };
        }
        if (isExcludedCompany(derived.company)) {
            return { value: "", isDropped: false, dqFlag: "Company Not Inferred", isNotActivated, isNaConverted: false, isNotActivatedRemoved: isNotActivated };
        }
        const cleanCo = getCleanCompany(derived.company);
        return { value: cleanCo, isDropped: false, dqFlag: cleanCo ? derived.flag : "Company Not Inferred", isNotActivated, isNaConverted: false, isNotActivatedRemoved: isNotActivated };
    }
    
    if (isExcludedCompany(value)) {
        return { value: "", isDropped: false, dqFlag: "Passed", isNotActivated, isNaConverted: false, isNotActivatedRemoved: isNotActivated };
    }
    
    const cleanCo = getCleanCompany(value);
    return { value: cleanCo, isDropped: false, dqFlag: "Passed", isNotActivated, isNaConverted: false, isNotActivatedRemoved: isNotActivated };
}


/**
 * Sequence-based parser for new patient profile format with Enrollment Source and Company fields.
 */
export function parseEnrollmentAndCompany(enrollmentSourceStr, companyStr) {
    const rawEnrollment = String(enrollmentSourceStr || "").replace(/[()]/g, "").trim();
    const rawCompany = String(companyStr || "").trim();
    
    // regex: (.+?):\s*(Self|B2B Upload|Group Upload)(?:\s*((Not Activated)))?
    const pattern = /(.+?):\s*(Self|B2B Upload|Group Upload)(?:\s*((Not Activated)))?/gi;
    
    const matches = [];
    let match;
    pattern.lastIndex = 0;
    while ((match = pattern.exec(rawEnrollment)) !== null) {
        const planName = match[1].trim();
        const sourceVal = match[2].trim();
        const notAct = match[3] ? match[3].trim() : "";
        
        matches.push({
            planName,
            sourceVal,
            activationStatus: notAct ? "Not Activated" : "Active",
            index: match.index
        });
    }
    
    if (matches.length === 0) {
        return [];
    }
    
    const results = [];
    let lastCompanyIndex = 0;
    
    for (let i = 0; i < matches.length; i++) {
        const currentPlanName = matches[i].planName;
        const nextPlanName = (i + 1 < matches.length) ? matches[i + 1].planName : null;
        
        const anchor = currentPlanName + ":";
        let anchorIdx = rawCompany.toLowerCase().indexOf(anchor.toLowerCase(), lastCompanyIndex);
        
        let companyVal = "";
        let reviewFlag = "";
        
        if (anchorIdx !== -1) {
            const startOfCompany = anchorIdx + anchor.length;
            let endOfCompany = rawCompany.length;
            
            if (nextPlanName) {
                const nextAnchor = nextPlanName + ":";
                const nextAnchorIdx = rawCompany.toLowerCase().indexOf(nextAnchor.toLowerCase(), startOfCompany);
                if (nextAnchorIdx !== -1) {
                    endOfCompany = nextAnchorIdx;
                }
            }
            companyVal = rawCompany.substring(startOfCompany, endOfCompany).trim();
            lastCompanyIndex = endOfCompany;
        } else {
            companyVal = "";
            reviewFlag = "Company not mapped properly";
        }
        
        results.push({
            planName: currentPlanName,
            enrollmentSource: matches[i].sourceVal,
            activationStatus: matches[i].activationStatus,
            company: companyVal,
            companyName: companyVal,
            reviewFlag: reviewFlag
        });
    }
    return results;
}

/**
 * Table 1 Ingestion (ONLINE_CONSULTATION)
 */
export function processTable1(rows, fileName = "", knownCompanies = null) {
    const T1_COLS = [
        "Order ID", "Doctor", "Doctor ID", "Patient", "Patient Name", "Patient Email",
        "Patient Type", "Clinic", "Clinic ID", "Appointment Time", "Created At",
        "Company Name", "Online Consultation Number", "Benefit Type", "Status"
    ];
    
    const outputRows = [];
    const unmatchedRows = [];
    let explosionCount = 0;
    let blankIdsCount = 0;
    let blankCompaniesCount = 0;
    let droppedDemoCount = 0;
    let droppedWrishilaCount = 0;
    let droppedBlankDocoCount = 0;
    let notActivatedRemovedCount = 0;
    
    rows.forEach((row, rowIdx) => {
        if (isDev) {
            console.log("Cleaner source group:", "ONLINE_CONSULTATION");
            console.log("Current file:", fileName);
            console.log("Current row number:", rowIdx + 2);
            console.log("Available headers:", Object.keys(row || {}));
        }
        
        try {
            const base = {};
            for (const col of T1_COLS) {
                let val = getCell(row, col);
                if (col === "Appointment Time" || col === "Created At") {
                    val = formatDateOnly(val);
                }
                base[col] = val;
            }
            
            // Benefit Type cannot be NA
            if (String(base["Benefit Type"]).toUpperCase() === "NA" || String(base["Benefit Type"]).toUpperCase() === "N/A") {
                base["Benefit Type"] = "";
            }
            
            // Clinic normalizations and drops
            let clinic = String(base["Clinic"]).trim();
            let doctor = String(base["Doctor"]).trim();
            if (doctor.toLowerCase() === "dr demo" || clinic.toLowerCase() === "demo account") {
                return; // Drop
            }
            if (clinic === "Newmi Care HO") {
                clinic = "Newmi Care";
            }
            base["Clinic"] = clinic;
            base["Clinic Type (DOCO/COCO/Online)"] = getClinicType(clinic);
            
            // Clinic Type = DOCO blank row drop rule
            if (base["Clinic Type (DOCO/COCO/Online)"] === "DOCO") {
                const isAllBlank = !safeText(base["Doctor"]) &&
                                   !safeText(base["Patient Name"]) &&
                                   !safeText(base["Patient Email"]) &&
                                   !safeText(base["Clinic"]) &&
                                   !safeText(base["Clinic ID"]) &&
                                   !safeText(base["Appointment Time"]) &&
                                   !safeText(base["Benefit Type"]);
                if (isAllBlank) {
                    droppedBlankDocoCount++;
                    return; // Drop completely
                }
            }
            
            if (!base["Order ID"] && !base["Patient Name"]) {
                blankIdsCount++;
            }
            
            const rawCo = getCell(row, "Company Name");
            let companies = safeSplit(rawCo, ",");
            
            let cleanedCompanies = [];
            let rowDropped = false;
            
            for (const co of companies) {
                const cleaned = cleanAndFilterCompany(co, knownCompanies);
                if (cleaned.isNotActivatedRemoved) {
                    notActivatedRemovedCount++;
                }
                if (cleaned.isDropped) {
                    rowDropped = true;
                    if (co.includes("Newmi Care Demo")) {
                        droppedDemoCount++;
                    } else if (co.includes("Wrishila_Newmi")) {
                        droppedWrishilaCount++;
                    } else {
                        droppedDemoCount++; // fallback
                    }
                    break;
                }
                cleanedCompanies.push(cleaned);
            }
            
            if (rowDropped) {
                return; // skip the entire row from Sheet1
            }
            
            if (cleanedCompanies.length === 0) {
                cleanedCompanies = [{ value: "", dqFlag: "Passed" }];
                blankCompaniesCount++;
            } else if (cleanedCompanies.length > 1) {
                explosionCount += (cleanedCompanies.length - 1);
            }
            
            for (const item of cleanedCompanies) {
                const newRow = { ...base };
                newRow["Company Name"] = item.value;
                newRow["Source File Name"] = fileName;
                newRow["Source Row Number"] = rowIdx + 2;
                newRow["Source Group"] = "ONLINE_CONSULTATION";
                newRow["Data Quality Flag"] = item.dqFlag || "Passed";
                outputRows.push(newRow);
            }
        } catch (err) {
            unmatchedRows.push({
                "Source Sheet": "Sheet1",
                "Source Row Number": rowIdx + 2,
                "Patient Raw Text": getCell(row, "Patient"),
                "Extracted Patient ID": "",
                "Patient Name": getCell(row, "Patient Name"),
                "Email ID": getCell(row, "Patient Email"),
                "Company Name": getCell(row, "Company Name"),
                "Doctor / Expert": getCell(row, "Doctor"),
                "Service Name": getCell(row, "Benefit Type"),
                "Issue Type": `Ingestion Error: ${err.message}`,
                "Suggested Fix": "Review field values for format issues or unexpected types"
            });
        }
    });
    
    return {
        rows: outputRows,
        unmatchedRows,
        explosionCount,
        blankIdsCount,
        blankCompaniesCount,
        droppedDemoCount,
        droppedWrishilaCount,
        droppedBlankDocoCount,
        notActivatedRemovedCount
    };
}

/**
 * Table 2 Ingestion (GROUP_SESSION)
 */
export function processTable2(rows, fileName = "", knownCompanies = null) {
    const T2_COLS = [
        "Order ID", "Benefit Type", "Expert", "Clinic", "Clinic ID", 
        "Clinic Type (DOCO/COCO/Online)", "Created At", "Appointment Time"
    ];
    const outputRows = [];
    const unmatchedRows = [];
    let explosionCount = 0;
    let blankIdsCount = 0;
    let blankCompaniesCount = 0;
    let droppedDemoCount = 0;
    let droppedWrishilaCount = 0;
    let notActivatedRemovedCount = 0;
    
    rows.forEach((row, rowIdx) => {
        if (isDev) {
            console.log("Cleaner source group:", "GROUP_SESSION");
            console.log("Current file:", fileName);
            console.log("Current row number:", rowIdx + 2);
            console.log("Available headers:", Object.keys(row || {}));
        }
        
        try {
            let clinic = getCell(row, "Clinic");
            let expert = getCell(row, "Expert");
            if (expert.toLowerCase() === "dr demo" || clinic.toLowerCase() === "demo account") {
                return; // Drop
            }
            if (clinic === "Newmi Care HO") {
                clinic = "Newmi Care";
            }
            
            const base = {
                "Order ID":        getCell(row, "Order ID"),
                "Benefit Type":    (String(getCell(row, "Benefit Type")).toUpperCase() === "NA" || String(getCell(row, "Benefit Type")).toUpperCase() === "N/A") ? "" : getCell(row, "Benefit Type"),
                "Expert":          expert,
                "Clinic":          clinic,
                "Clinic ID":       getCell(row, "Clinic ID"),
                "Clinic Type (DOCO/COCO/Online)": getClinicType(clinic),
                "Created At":      formatDateOnly(getCell(row, "Created At")),
                "Appointment Time":formatDateOnly(getCell(row, "Appointment Time")),
            };
            
            if (!base["Order ID"]) {
                blankIdsCount++;
            }
            
            const rawP = getCell(row, "Participants");
            const rawE = getCell(row, "Emails");
            const rawC = getCell(row, ["Participant's Company Names", "Participant Company Names", "Company Name"]);
            
            let names = [];
            if (rawP) {
                names = safeSplit(rawP, ",");
            } else if (rawE) {
                const pat = /([A-Za-z][^:]{2,40}):/g;
                let match;
                const found = [];
                while ((match = pat.exec(rawE)) !== null) {
                    found.push(match[1].trim());
                }
                names = [...new Set(found)];
            }
            
            if (names.length === 0) {
                outputRows.push({
                    ...base,
                    "Participant": "",
                    "Email": "",
                    "Company Name": "",
                    "Source File Name": fileName,
                    "Source Row Number": rowIdx + 2,
                    "Source Group": "GROUP_SESSION",
                    "Data Quality Flag": "Missing Participant and Email"
                });
                blankCompaniesCount++;
                return;
            }
            
            if (names.length > 1) {
                explosionCount += (names.length - 1);
            }
            
            const sortedNames = [...names].sort((a, b) => b.length - a.length);
            
            function parseByNames(raw) {
                if (!raw) return {};
                const patternStr = sortedNames.map(n => n.replace(/[-\/\\^$*+?.()|[\]{}]/g, '\\$&')).join('|');
                if (!patternStr) return {};
                const pat = new RegExp(patternStr, 'g');
                
                let matches = [];
                let match;
                pat.lastIndex = 0;
                while ((match = pat.exec(raw)) !== null) {
                    matches.push({ name: match[0], index: match.index });
                }
                
                const result = {};
                for (let i = 0; i < matches.length; i++) {
                    const current = matches[i];
                    const startOfValue = current.index + current.name.length;
                    const endOfValue = (i + 1 < matches.length) ? matches[i + 1].index : raw.length;
                    let val = raw.substring(startOfValue, endOfValue).trim();
                    if (val.startsWith(':')) {
                        val = val.substring(1).trim();
                    }
                    val = val.replace(/^[,\s;]+|[,\s;]+$/g, '').trim();
                    result[current.name] = val;
                }
                return result;
            }
            
            const emailMap = parseByNames(rawE);
            const companyMap = parseByNames(rawC);
            
            for (const name of names) {
                let email = emailMap[name] || "";
                let rawCompany = companyMap[name] || "";
                
                const cleaned = cleanAndFilterCompany(rawCompany, knownCompanies);
                if (cleaned.isNotActivatedRemoved) {
                    notActivatedRemovedCount++;
                }
                if (cleaned.isDropped) {
                    if (rawCompany.includes("Newmi Care Demo")) {
                        droppedDemoCount++;
                    } else if (rawCompany.includes("Wrishila_Newmi")) {
                        droppedWrishilaCount++;
                    } else {
                        droppedDemoCount++;
                    }
                    continue; // Skip this participant row
                }
                
                let company = cleaned.value;
                if (isPersonalEmail(email)) {
                    company = "";
                }
                if (!company) {
                    blankCompaniesCount++;
                }
                outputRows.push({
                    ...base,
                    "Participant": name,
                    "Email": email,
                    "Company Name": company,
                    "Source File Name": fileName,
                    "Source Row Number": rowIdx + 2,
                    "Source Group": "GROUP_SESSION",
                    "Data Quality Flag": cleaned.dqFlag || "Passed"
                });
            }
        } catch (err) {
            unmatchedRows.push({
                "Source Sheet": "Sheet2",
                "Source Row Number": rowIdx + 2,
                "Patient Raw Text": getCell(row, "Participants"),
                "Extracted Patient ID": "",
                "Patient Name": getCell(row, "Participants"),
                "Email ID": getCell(row, "Emails"),
                "Company Name": getCell(row, ["Participant's Company Names", "Participant Company Names", "Company Name"]),
                "Doctor / Expert": getCell(row, "Expert"),
                "Service Name": getCell(row, "Benefit Type"),
                "Issue Type": `Ingestion Error: ${err.message}`,
                "Suggested Fix": "Review field values for format issues or unexpected types"
            });
        }
    });
    
    return {
        rows: outputRows,
        unmatchedRows,
        explosionCount,
        blankIdsCount,
        blankCompaniesCount,
        droppedDemoCount,
        droppedWrishilaCount,
        notActivatedRemovedCount
    };
}

/**
 * Table 3 Ingestion (PATIENT_PROFILE_PLAN - unified format)
 */
export function processTable3(rows, headers, fileName = "", knownCompanies = null) {
    const outputRows = [];
    const unmatchedRows = [];
    let explosionCount = 0;
    let blankIdsCount = 0;
    let blankCompaniesCount = 0;
    let unmatchedPlansCount = 0;
    let droppedDemoCount = 0;
    let droppedWrishilaCount = 0;
    let sheet3NaCompanyConvertedCount = 0;
    let notActivatedRemovedCount = 0;
    
    const hasEnrollmentAndCompany = headers.some(h => String(h).trim() === "Enrollment Source") && headers.some(h => String(h).trim() === "Company");
    
    for (let rowIdx = 0; rowIdx < rows.length; rowIdx++) {
        const row = rows[rowIdx];
        if (isDev) {
            console.log("Cleaner source group:", "PATIENT_PROFILE_PLAN");
            console.log("Current file:", fileName);
            console.log("Current row number:", rowIdx + 2);
            console.log("Available headers:", Object.keys(row || {}));
        }
        
        try {
            const id = getCell(row, "ID");
            if (!id) {
                blankIdsCount++;
            }
            
            let clinic = getCell(row, "Registered Clinic");
            if (clinic.toLowerCase() === "demo account") {
                continue; // Drop
            }
            if (clinic === "Newmi Care HO") {
                clinic = "Newmi Care";
            }
            
            const rel = parseFamily(getCell(row, "Parent Family Member"));
            
            const base = {
                "ID":                      id,
                "Name":                    getCell(row, "Name"),
                "Registration ID":         getCell(row, "Registration ID"),
                "Email ID":                getCell(row, "Email ID"),
                "Gender":                  getCell(row, "Gender"),
                "DOB":                     formatDateOnly(getCell(row, "DOB")),
                "Registration Date":       formatDateOnly(getCell(row, "Registration Date")),
                "Registered Clinic":       clinic,
                "Clinic ID":               getCell(row, "Clinic ID"),
                "Clinic Type (DOCO/COCO/Online)": getClinicType(clinic),
                "Patient Type":            getCell(row, "Patient Type"),
                "Trimester":               getCell(row, "Trimester"),
                "Caregiver name":          getCell(row, "Caregiver name"),
                "City":                    getCell(row, "City"),
                "Parent Family Member":    getCell(row, "Parent Family Member"),
                "Relationship Type":       rel.type,
                "Relationship Member Name":rel.name,
                "Customer ID":             getCell(row, "Customer ID"),
                "Care Plan Start Date":    formatDateOnly(getCell(row, "Care Plan Start Date")),
                "Care Plan End Date":      formatDateOnly(getCell(row, "Care Plan End Date")),
                "Status":                  getCell(row, "Status"),
                "Profile Status":          getCell(row, "Profile Status"),
                "Source File Name":        fileName,
                "Source Row Number":        rowIdx + 2,
                "Source Group":            "PATIENT_PROFILE_PLAN",
                "Review Flag":             "",
                "Data Quality Flag":       "Passed"
            };
            
            const enrollmentSource = getCell(row, "Enrollment Source");
            const companyCol = getCell(row, ["Company", "Company Name"]);
            
            if (hasEnrollmentAndCompany && enrollmentSource) {
                // New format: sequence-based Enrollment Source + Company parsing
                const parsedPlans = parseEnrollmentAndCompany(enrollmentSource, companyCol);
                if (parsedPlans.length === 0) {
                    // Keep base row with blank plan
                    outputRows.push({
                        ...base,
                        "Plan Name": "",
                        "Enrollment Source": "",
                        "Company": "",
                        "Company Name": "",
                        "Activation Status": "",
                        "Data Quality Flag": "Missing Plan Name"
                    });
                    blankCompaniesCount++;
                } else {
                    if (parsedPlans.length > 1) {
                        explosionCount += (parsedPlans.length - 1);
                    }
                    for (const p of parsedPlans) {
                        if (p.planName === "Donot use this") continue;
                        
                        const cleaned = cleanAndFilterCompany(p.companyName, knownCompanies);
                        if (cleaned.isNaConverted) sheet3NaCompanyConvertedCount++;
                        if (cleaned.isNotActivatedRemoved) notActivatedRemovedCount++;
                        if (cleaned.isDropped) {
                            if (p.companyName.includes("Newmi Care Demo")) {
                                droppedDemoCount++;
                            } else {
                                droppedWrishilaCount++;
                            }
                            continue;
                        }
                        
                        if (!cleaned.value) blankCompaniesCount++;
                        
                        let rowReviewFlag = base["Review Flag"];
                        if (p.reviewFlag) {
                            rowReviewFlag = p.reviewFlag;
                        }
                        
                        outputRows.push({
                            ...base,
                            "Plan Name": p.planName,
                            "Enrollment Source": p.enrollmentSource,
                            "Company": cleaned.value,
                            "Company Name": cleaned.value,
                            "Activation Status": cleaned.isNotActivated ? "Not Activated" : p.activationStatus,
                            "Review Flag": rowReviewFlag,
                            "Data Quality Flag": cleaned.dqFlag !== "Passed" ? cleaned.dqFlag : base["Data Quality Flag"]
                        });
                    }
                }
            } else {
                // Old simultaneous explosion
                const planRaw = getCell(row, "Plan Name");
                let plans = [];
                if (planRaw) {
                    const found = [];
                    let match;
                    PLAN_PAT.lastIndex = 0;
                    while ((match = PLAN_PAT.exec(planRaw)) !== null) {
                        if (match[0] !== "Donot use this") {
                            found.push(match[0]);
                        }
                    }
                    plans = [...new Set(found)];
                    
                    let leftovers = planRaw;
                    PLAN_PAT.lastIndex = 0;
                    leftovers = planRaw.replace(PLAN_PAT, "").trim();
                    leftovers = leftovers.replace(/[+,;\s]+/g, "").trim();
                    if (leftovers) {
                        unmatchedPlansCount++;
                    }
                }
                
                let dqFlag = "Passed";
                if (plans.length === 0) {
                    plans = [""];
                    dqFlag = "Missing Plan Name";
                }
                
                const coRaw = getCell(row, ["Company Name", "Company"]);
                let companies = safeSplit(coRaw, ",");
                
                if (companies.length === 0) {
                    companies = [""];
                }
                
                const n = Math.max(plans.length, companies.length);
                if (n > 1) {
                    explosionCount += (n - 1);
                }
                
                const paddedPlans = [...plans];
                while (paddedPlans.length < n) {
                    paddedPlans.push(paddedPlans[paddedPlans.length - 1]);
                }
                
                const paddedCompanies = [...companies];
                while (paddedCompanies.length < n) {
                    paddedCompanies.push(paddedCompanies[paddedCompanies.length - 1]);
                }
                
                for (let i = 0; i < n; i++) {
                    const co = paddedCompanies[i];
                    if (paddedPlans[i] === "Donot use this") continue;
                    
                    const cleaned = cleanAndFilterCompany(co, knownCompanies);
                    if (cleaned.isNaConverted) sheet3NaCompanyConvertedCount++;
                    if (cleaned.isNotActivatedRemoved) notActivatedRemovedCount++;
                    if (cleaned.isDropped) {
                        if (co.includes("Newmi Care Demo")) {
                            droppedDemoCount++;
                        } else {
                            droppedWrishilaCount++;
                        }
                        continue;
                    }
                    
                    if (!cleaned.value) {
                        blankCompaniesCount++;
                    }
                    outputRows.push({
                        ...base,
                        "Plan Name": paddedPlans[i],
                        "Enrollment Source": "",
                        "Company": cleaned.value,
                        "Company Name": cleaned.value,
                        "Activation Status": cleaned.isNotActivated ? "Not Activated" : "Active",
                        "Data Quality Flag": cleaned.dqFlag !== "Passed" ? cleaned.dqFlag : dqFlag
                    });
                }
            }
        } catch (err) {
            unmatchedRows.push({
                "Source Sheet": "Sheet3",
                "Source Row Number": rowIdx + 2,
                "Patient Raw Text": getCell(row, "Name"),
                "Extracted Patient ID": getCell(row, "ID"),
                "Patient Name": getCell(row, "Name"),
                "Email ID": getCell(row, "Email ID"),
                "Company Name": getCell(row, ["Company Name", "Company"]),
                "Doctor / Expert": "",
                "Service Name": getCell(row, "Plan Name"),
                "Issue Type": `Ingestion Error: ${err.message}`,
                "Suggested Fix": "Review field values for format issues or unexpected types"
            });
        }
    }
    
    return {
        rows: outputRows,
        unmatchedRows,
        explosionCount,
        blankIdsCount,
        blankCompaniesCount,
        unmatchedPlansCount,
        droppedDemoCount,
        droppedWrishilaCount,
        sheet3NaCompanyConvertedCount,
        notActivatedRemovedCount
    };
}

/**
 * Table 4 Ingestion (EXISTING_LAB_DATA)
 */
export function processTable4(rows, skuColName, fileName = "") {
    const T4_COLS = [
        "Order ID", "Order Date", "Patient", "Clinic", "Doctor",
        "Doctor ID", "Lab", "Clinic ID", "SKU(s)", "Paid Amount"
    ];
    
    const outputRows = [];
    const unmatchedRows = [];
    let explosionCount = 0;
    let blankIdsCount = 0;
    let blankCompaniesCount = 0;
    
    for (let rowIdx = 0; rowIdx < rows.length; rowIdx++) {
        const row = rows[rowIdx];
        if (isDev) {
            console.log("Cleaner source group:", "EXISTING_LAB_DATA");
            console.log("Current file:", fileName);
            console.log("Current row number:", rowIdx + 2);
            console.log("Available headers:", Object.keys(row || {}));
        }
        
        try {
            const base = {};
            for (const col of T4_COLS) {
                let val = getCell(row, col);
                if (col === "Order Date") {
                    val = formatDateOnly(val);
                }
                base[col] = val;
            }
            
            let clinic = String(base["Clinic"]).trim();
            let doctor = String(base["Doctor"]).trim();
            if (doctor.toLowerCase() === "dr demo" || clinic.toLowerCase() === "demo account") {
                continue; // Drop
            }
            if (clinic === "Newmi Care HO") {
                clinic = "Newmi Care";
            }
            base["Clinic"] = clinic;
            base["Clinic Type (DOCO/COCO/Online)"] = getClinicType(clinic);
            
            if (!base["Order ID"]) {
                blankIdsCount++;
            }
            
            const raw = getCell(row, ["SKU(s)", "SKU", skuColName]);
            const skus = splitSKUs(raw).filter(isValidSKU);
            
            let hasInvalid = false;
            let hasMissing = false;
            const rawPaid = getCell(row, "Paid Amount");
            const paidAmount = safeMoney(rawPaid, () => { hasInvalid = true; }, () => { hasMissing = true; });
            
            let baseDqFlag = "Passed";
            if (hasInvalid) {
                baseDqFlag = "Invalid Revenue Value";
            } else if (hasMissing) {
                baseDqFlag = "Missing Revenue Value";
            }
            
            if (skus.length === 0) {
                outputRows.push({
                    ...base,
                    "SKU(s)": "",
                    "Paid Amount": paidAmount,
                    "Source File Name": fileName,
                    "Source Row Number": rowIdx + 2,
                    "Source Group": "EXISTING_LAB_DATA",
                    "Data Quality Flag": baseDqFlag === "Passed" ? "Missing SKU" : baseDqFlag
                });
            } else {
                if (skus.length > 1) {
                    explosionCount += (skus.length - 1);
                }
                skus.forEach((sku, sIdx) => {
                    const newRow = { ...base };
                    newRow["SKU(s)"] = sku;
                    // Paid Amount is kept ONLY on the first exploded row. Subsequent rows have 0/blank.
                    newRow["Paid Amount"] = (sIdx === 0) ? paidAmount : 0;
                    newRow["Source File Name"] = fileName;
                    newRow["Source Row Number"] = rowIdx + 2;
                    newRow["Source Group"] = "EXISTING_LAB_DATA";
                    newRow["Data Quality Flag"] = baseDqFlag;
                    outputRows.push(newRow);
                });
            }
        } catch (err) {
            unmatchedRows.push({
                "Source Sheet": "Sheet4",
                "Source Row Number": rowIdx + 2,
                "Patient Raw Text": getCell(row, "Patient"),
                "Extracted Patient ID": "",
                "Patient Name": getCell(row, "Patient"),
                "Email ID": "",
                "Company Name": "",
                "Doctor / Expert": getCell(row, "Doctor"),
                "Service Name": getCell(row, ["SKU(s)", "SKU", skuColName]),
                "Issue Type": `Ingestion Error: ${err.message}`,
                "Suggested Fix": "Review field values for format issues or unexpected types"
            });
        }
    }
    
    return {
        rows: outputRows,
        unmatchedRows,
        explosionCount,
        blankIdsCount,
        blankCompaniesCount
    };
}

/**
 * Table 5 Ingestion (NEW_LAB_REPORT)
 */
export function processTable5(rows, fileName = "", knownCompanies = null) {
    const T5_COLS = [
        "Date", "Order ID", "SKU", "Quantity", "Net Price", "Clinic", "Clinic ID", 
        "Lab", "Doctor", "Patient Name", "Patient ID", "Patient Registration", 
        "Patient Email", "Company", "Count", "Status"
    ];
    
    const outputRows = [];
    const unmatchedRows = [];
    let explosionCount = 0;
    let blankIdsCount = 0;
    let blankCompaniesCount = 0;
    let droppedDemoCount = 0;
    let droppedWrishilaCount = 0;
    let notActivatedRemovedCount = 0;
    
    rows.forEach((row, rowIdx) => {
        try {
            let clinic = getCell(row, "Clinic");
            let doctor = getCell(row, "Doctor");
            
            const clinicLower = clinic.toLowerCase();
            const doctorLower = doctor.toLowerCase();
            if (doctorLower === "dr demo" || clinicLower === "demo account") {
                return; // Drop
            }
            if (clinic === "Newmi Care HO") {
                clinic = "Newmi Care";
            }
            
            const sku = getCell(row, ["SKU", "SKU(s)"]);
            let hasInvalid = false;
            let hasMissing = false;
            const rawNet = getCell(row, "Net Price");
            const netPrice = safeMoney(rawNet, () => { hasInvalid = true; }, () => { hasMissing = true; });
            
            let dqFlag = "Passed";
            if (hasInvalid) {
                dqFlag = "Invalid Revenue Value";
            } else if (hasMissing) {
                dqFlag = "Missing Revenue Value";
            } else if (!sku) {
                dqFlag = "Missing SKU";
            }
            
            const base = {};
            for (const col of T5_COLS) {
                let val = getCell(row, col);
                if (col === "Date") {
                    val = formatDateOnly(val);
                }
                base[col] = val;
            }
            base["Clinic"] = clinic;
            base["Clinic Type (DOCO/COCO/Online)"] = getClinicType(clinic);
            base["SKU"] = sku;
            base["Net Price"] = netPrice;
            base["Quantity"] = Number(getCell(row, "Quantity")) || 1;
            const company = getCell(row, ["Company", "Company Name"]);
            let cleaned;
            if (company) {
                cleaned = cleanAndFilterCompany(company, knownCompanies);
            } else {
                const emailVal = base["Patient Email"];
                cleaned = cleanAndFilterCompany(emailVal, knownCompanies);
            }
            if (cleaned.isNotActivatedRemoved) {
                notActivatedRemovedCount++;
            }
            
            if (cleaned.isDropped) {
                if ((company || "").includes("Newmi Care Demo") || (base["Patient Email"] || "").includes("newmicaredemo")) {
                    droppedDemoCount++;
                } else {
                    droppedWrishilaCount++;
                }
                return; // skip row
            }
            
            if (!cleaned.value) {
                if (dqFlag === "Passed") {
                    dqFlag = "Company Not Inferred";
                }
                blankCompaniesCount++;
            }
            base["Company"] = cleaned.value;
            if (cleaned.dqFlag !== "Passed" && dqFlag === "Passed") {
                dqFlag = cleaned.dqFlag;
            }
            
            if (!base["Patient ID"]) {
                blankIdsCount++;
            }
            
            outputRows.push({
                ...base,
                "Source File Name": fileName,
                "Source Row Number": rowIdx + 2,
                "Source Group": "NEW_LAB_REPORT",
                "Data Quality Flag": dqFlag
            });
        } catch (err) {
            unmatchedRows.push({
                "Source Sheet": "Sheet5",
                "Source Row Number": rowIdx + 2,
                "Patient Raw Text": getCell(row, "Patient Name"),
                "Extracted Patient ID": getCell(row, "Patient ID"),
                "Patient Name": getCell(row, "Patient Name"),
                "Email ID": getCell(row, "Patient Email"),
                "Company Name": getCell(row, "Company"),
                "Doctor / Expert": getCell(row, "Doctor"),
                "Service Name": getCell(row, ["SKU", "SKU(s)"]),
                "Issue Type": `Ingestion Error: ${err.message}`,
                "Suggested Fix": "Review field values for format issues or unexpected types"
            });
        }
    });
    
    return {
        rows: outputRows,
        unmatchedRows,
        explosionCount,
        blankIdsCount,
        blankCompaniesCount,
        droppedDemoCount,
        droppedWrishilaCount,
        notActivatedRemovedCount
    };
}

/**
 * Table 6 Ingestion (OFFLINE_VISIT)
 */
export function processTable6(rows, fileName = "", knownCompanies = null) {
    const T6_COLS = [
        "Order Date", "Consultation Order", "SKU", "Quantity", "Unit Price", "Gross Price", 
        "Discount %", "Discount Value", "Net Price", "Clinic", "Clinic ID", "Doctor", 
        "Patient Name", "Patient ID", "Patient Registration", "Patient Email", 
        "Patient Order Count", "Payment Mode", "Payment Notes", "Transaction ID", "Status", "Company"
    ];
    
    const outputRows = [];
    const unmatchedRows = [];
    let explosionCount = 0;
    let blankIdsCount = 0;
    let blankCompaniesCount = 0;
    let droppedDemoCount = 0;
    let droppedWrishilaCount = 0;
    let notActivatedRemovedCount = 0;
    
    rows.forEach((row, rowIdx) => {
        try {
            let clinic = getCell(row, "Clinic");
            let doctor = getCell(row, "Doctor");
            
            const clinicLower = clinic.toLowerCase();
            const doctorLower = doctor.toLowerCase();
            if (doctorLower === "dr demo" || clinicLower === "demo account") {
                return; // Drop
            }
            if (clinic === "Newmi Care HO") {
                clinic = "Newmi Care";
            }
            
            const sku = getCell(row, "SKU");
            let hasInvalid = false;
            let hasMissing = false;
            const rawNet = getCell(row, "Net Price");
            const netPrice = safeMoney(rawNet, () => { hasInvalid = true; }, () => { hasMissing = true; });
            
            let dqFlag = "Passed";
            if (hasInvalid) {
                dqFlag = "Invalid Revenue Value";
            } else if (hasMissing) {
                dqFlag = "Missing Revenue Value";
            } else if (!sku) {
                dqFlag = "Missing SKU";
            }
            
            let consultationOrder = getCell(row, "Consultation Order");
            if (consultationOrder) {
                const matchNum = String(consultationOrder).match(/\d+/);
                if (matchNum) {
                    consultationOrder = matchNum[0];
                }
            }
            
            const base = {};
            for (const col of T6_COLS) {
                let val = getCell(row, col);
                if (col === "Order Date") {
                    val = formatDateOnly(val);
                }
                base[col] = val;
            }
            base["Clinic"] = clinic;
            base["Clinic Type (DOCO/COCO/Online)"] = getClinicType(clinic);
            base["SKU"] = sku;
            base["Consultation Order"] = consultationOrder;
            base["Net Price"] = netPrice;
            base["Unit Price"] = safeMoney(getCell(row, "Unit Price"));
            base["Gross Price"] = safeMoney(getCell(row, "Gross Price"));
            base["Discount %"] = safeMoney(getCell(row, "Discount %"));
            base["Discount Value"] = safeMoney(getCell(row, "Discount Value"));
            base["Quantity"] = Number(getCell(row, "Quantity")) || 1;
            const company = getCell(row, ["Company", "Company Name"]);
            let cleaned;
            if (company) {
                cleaned = cleanAndFilterCompany(company, knownCompanies);
            } else {
                const emailVal = base["Patient Email"];
                cleaned = cleanAndFilterCompany(emailVal, knownCompanies);
            }
            if (cleaned.isNotActivatedRemoved) {
                notActivatedRemovedCount++;
            }
            
            if (cleaned.isDropped) {
                if ((company || "").includes("Newmi Care Demo") || (base["Patient Email"] || "").includes("newmicaredemo")) {
                    droppedDemoCount++;
                } else {
                    droppedWrishilaCount++;
                }
                return; // skip row
            }
            
            if (!cleaned.value) {
                if (dqFlag === "Passed") {
                    dqFlag = "Company Not Inferred";
                }
                blankCompaniesCount++;
            }
            base["Company"] = cleaned.value;
            if (cleaned.dqFlag !== "Passed" && dqFlag === "Passed") {
                dqFlag = cleaned.dqFlag;
            }
            
            if (!base["Patient ID"]) {
                blankIdsCount++;
            }
            
            outputRows.push({
                ...base,
                "Source File Name": fileName,
                "Source Row Number": rowIdx + 2,
                "Source Group": "OFFLINE_VISIT",
                "Data Quality Flag": dqFlag
            });
        } catch (err) {
            unmatchedRows.push({
                "Source Sheet": "Sheet6",
                "Source Row Number": rowIdx + 2,
                "Patient Raw Text": getCell(row, "Patient Name"),
                "Extracted Patient ID": getCell(row, "Patient ID"),
                "Patient Name": getCell(row, "Patient Name"),
                "Email ID": getCell(row, "Patient Email"),
                "Company Name": getCell(row, "Company"),
                "Doctor / Expert": getCell(row, "Doctor"),
                "Service Name": getCell(row, "SKU"),
                "Issue Type": `Ingestion Error: ${err.message}`,
                "Suggested Fix": "Review field values for format issues or unexpected types"
            });
        }
    });
    
    return {
        rows: outputRows,
        unmatchedRows,
        explosionCount,
        blankIdsCount,
        blankCompaniesCount,
        droppedDemoCount,
        droppedWrishilaCount,
        notActivatedRemovedCount
    };
}

/**
 * Attributes an event to exactly one plan for the patient to avoid multiplication inflation.
 */
export function attributeEventToPlan(ev, userPlans) {
    if (!userPlans || userPlans.length === 0) return null;
    if (userPlans.length === 1) return userPlans[0];
    
    const evCat = ev["Service Category"];
    
    for (const plan of userPlans) {
        const pCat = plan["Plan Category"];
        if (evCat === "Yoga & Wellness" && pCat === "Yoga & Wellness") return plan;
        if (evCat === "Diet & Nutrition" && pCat === "Diet & Nutrition") return plan;
        if (evCat === "Lab / Diagnostic" && pCat === "Pregnancy" && String(plan["Plan Name"] || "").toLowerCase().includes("preg")) return plan;
    }
    return userPlans[0];
}

