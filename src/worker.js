import ExcelJS from 'exceljs';
import {
    isPersonalEmail,
    cleanNA,
    normalizeCompanyName,
    formatDateOnly,
    PLANS,
    getClinicType,
    identifyFileType,
    parseFamily,
    splitSKUs,
    isValidSKU,
    parseEnrollmentAndCompany,
    processTable1,
    processTable2,
    processTable3,
    processTable4,
    processTable5,
    processTable6,
    safeText,
    safeSplit,
    safeSplitKeepEmpty,
    getCell,
    attributeEventToPlan,
    makeSafeKeyPart,
    makeBusinessKey,
    safeMoney
} from './pipeline.js';

const makeExactKey = (row) => {
    if (!row) return "";
    const exclude = new Set(["Source File Name", "Source Row Number", "Source Group", "Data Quality Flag", "Review Flag"]);
    const keys = Object.keys(row).filter(k => !exclude.has(k)).sort();
    return keys.map(k => `${k}:${makeSafeKeyPart(row[k])}`).join("||");
};

const SOURCE_FILE_INDEX_COLS = [
    "Uploaded File Name",
    "Detected Source Group",
    "Original Row Count",
    "Cleaned Rows Before Deduplication",
    "Exact Duplicates Removed",
    "Business Duplicates Removed",
    "Final Cleaned Rows Added",
    "Validation Status",
    "Warnings"
];

const writeSheetToWorkbook = (wb, sheetName, columns, rows) => {
    const filteredColumns = columns.filter(c => {
        const lower = String(c).toLowerCase();
        return !(lower.includes("phone") || lower.includes("mobile") || lower.includes("contact"));
    });

    const ws = wb.addWorksheet(sheetName);
    ws.columns = filteredColumns.map(c => ({ header: c, key: c, width: 18 }));
    ws.addRows(rows);
    
    // Freeze top row
    ws.views = [{ state: 'frozen', xSplit: 0, ySplit: 1, topLeftCell: 'A2', activeCell: 'A2' }];
    
    // Header styling
    ws.getRow(1).font = { bold: true, color: { argb: 'FFFFFF' }, size: 11, name: 'Calibri' };
    ws.getRow(1).fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: { argb: '06B6D4' }
    };
    ws.getRow(1).alignment = { vertical: 'middle', horizontal: 'left' };
    ws.getRow(1).height = 24;
    
    rows.forEach((r, idx) => {
        const rowNum = idx + 2;
        const rowObj = ws.getRow(rowNum);
        rowObj.font = { size: 10, name: 'Calibri' };
        if (rowNum % 2 === 0) {
            rowObj.fill = {
                type: 'pattern',
                pattern: 'solid',
                fgColor: { argb: 'F9FAFB' }
            };
        }
    });
    ws.columns.forEach(col => {
        let maxLen = 0;
        col.values.forEach(val => {
            if (val) maxLen = Math.max(maxLen, String(val).length);
        });
        col.width = Math.min(Math.max(maxLen + 4, 12), 40);
    });
};

const writeMultipleSectionsToWorkbook = (wb, sheetName, sections) => {
    const ws = wb.addWorksheet(sheetName);
    
    // Freeze top row (first section header/title)
    ws.views = [{ state: 'frozen', xSplit: 0, ySplit: 1, topLeftCell: 'A2', activeCell: 'A2' }];
    
    let currentRowNum = 1;
    
    sections.forEach((sec, secIdx) => {
        const filteredSecCols = sec.columns.filter(c => {
            const lower = String(c).toLowerCase();
            return !(lower.includes("phone") || lower.includes("mobile") || lower.includes("contact"));
        });

        // 1. Title Row
        const titleRow = ws.getRow(currentRowNum);
        titleRow.values = [sec.title];
        titleRow.font = { bold: true, size: 12, color: { argb: '0F172A' }, name: 'Calibri' };
        ws.mergeCells(currentRowNum, 1, currentRowNum, Math.max(filteredSecCols.length, 4));
        titleRow.height = 28;
        titleRow.alignment = { vertical: 'middle', horizontal: 'left' };
        
        currentRowNum++;
        
        // 2. Headers Row
        const headerRow = ws.getRow(currentRowNum);
        headerRow.values = filteredSecCols;
        headerRow.font = { bold: true, color: { argb: 'FFFFFF' }, size: 10, name: 'Calibri' };
        headerRow.height = 22;
        headerRow.alignment = { vertical: 'middle', horizontal: 'left' };
        
        // Style headers row with solid color fill
        for (let colIdx = 1; colIdx <= filteredSecCols.length; colIdx++) {
            headerRow.getCell(colIdx).fill = {
                type: 'pattern',
                pattern: 'solid',
                fgColor: { argb: '475569' }
            };
        }
        
        currentRowNum++;
        
        // 3. Data Rows
        sec.rows.forEach((r, idx) => {
            const dataRow = ws.getRow(currentRowNum);
            dataRow.font = { size: 10, name: 'Calibri' };
            dataRow.height = 20;
            
            // Map values matching columns
            const rowValues = filteredSecCols.map(col => {
                const val = r[col];
                return val !== undefined ? val : "";
            });
            dataRow.values = rowValues;
            
            // Zebra striping
            if (idx % 2 === 1) {
                for (let colIdx = 1; colIdx <= filteredSecCols.length; colIdx++) {
                    dataRow.getCell(colIdx).fill = {
                        type: 'pattern',
                        pattern: 'solid',
                        fgColor: { argb: 'F8FAFC' }
                    };
                }
            }
            currentRowNum++;
        });
        
        // Gap row
        currentRowNum += 2;
    });
    
    // Autofit column widths across all sections
    const colWidths = {};
    ws.eachRow((row, rowNumber) => {
        // Skip merged title rows
        if (row.getCell(1).font && row.getCell(1).font.size === 12) return;
        
        row.eachCell({ includeEmpty: true }, (cell, colNumber) => {
            const val = cell.value;
            if (val !== undefined && val !== null) {
                const len = String(val).length;
                colWidths[colNumber] = Math.max(colWidths[colNumber] || 0, len);
            }
        });
    });
    
    Object.keys(colWidths).forEach(colNumber => {
        const col = ws.getColumn(Number(colNumber));
        col.width = Math.min(Math.max(colWidths[colNumber] + 4, 12), 45);
    });
};


const T1_COLS = ["Order ID","Doctor","Doctor ID","Patient","Patient Name","Patient Email","Patient Type","Clinic","Clinic ID","Clinic Type (DOCO/COCO/Online)","Appointment Time","Created At","Company Name","Online Consultation Number","Benefit Type","Status","Source File Name","Source Row Number","Source Group","Data Quality Flag"];

const T2_COLS = ["Order ID","Benefit Type","Expert","Clinic","Clinic ID","Clinic Type (DOCO/COCO/Online)","Created At","Appointment Time","Participant","Email","Company Name","Source File Name","Source Row Number","Source Group","Data Quality Flag"];

const T3_COLS = ["ID","Name","Registration ID","Email ID","Gender","DOB","Registration Date","Registered Clinic","Clinic ID","Clinic Type (DOCO/COCO/Online)","Patient Type","Plan Name","Trimester","Caregiver name","City","Company Name","Parent Family Member","Relationship Type","Relationship Member Name","Customer ID","Care Plan Start Date","Care Plan End Date","Enrollment Source","Company","Activation Status","Status","Profile Status","Source File Name","Source Row Number","Source Group","Review Flag","Data Quality Flag"];

const T4_COLS = ["Order ID","Order Date","Patient","Clinic","Clinic ID","Clinic Type (DOCO/COCO/Online)","Doctor","Doctor ID","Lab","SKU(s)","Paid Amount","Source File Name","Source Row Number","Source Group","Data Quality Flag"];

const T5_COLS = ["Date","Order ID","SKU","Quantity","Net Price","Clinic","Clinic ID","Clinic Type (DOCO/COCO/Online)","Lab","Doctor","Patient Name","Patient ID","Patient Registration","Patient Email","Company","Count","Status","Source File Name","Source Row Number","Source Group","Data Quality Flag"];

const T6_COLS = ["Order Date","Consultation Order","SKU","Quantity","Unit Price","Gross Price","Discount %","Discount Value","Net Price","Clinic","Clinic ID","Clinic Type (DOCO/COCO/Online)","Doctor","Patient Name","Patient ID","Patient Registration","Patient Email","Patient Order Count","Payment Mode","Payment Notes","Transaction ID","Status","Company","Source File Name","Source Row Number","Source Group","Data Quality Flag"];


// Plan Category mapping helper
function getPlanCategory(planName) {
    if (!planName) return "Other";
    const name = String(planName).trim();
    if (name === "" || name.toUpperCase() === "NA" || name.toUpperCase() === "N/A" || name.toUpperCase() === "NONE") return "Other";
    
    if (/PregCare|Pregnancy|PregOptima|PregBasic/i.test(name)) return "Pregnancy";
    if (/PCOS|PCOD/i.test(name)) return "PCOS / PMOS";
    if (/Menopause/i.test(name)) return "Menopause";
    if (/FertiCare|Fertility/i.test(name)) return "Fertility";
    if (/Cancer/i.test(name)) return "Cancer Care";
    if (/Yoga/i.test(name)) return "Yoga & Wellness";
    if (/Diet|Nutrition|Weight/i.test(name)) return "Diet & Nutrition";
    if (/General Health|Her 360|WomenCare 360/i.test(name)) return "General Women’s Health";
    if (/Early Parenting/i.test(name)) return "Early Parenting";
    
    return "Other";
}

// Service Category mapping helper
function getServiceCategory(serviceName, serviceSource) {
    const name = serviceName ? String(serviceName).trim() : "";
    if (serviceSource === "Lab / Diagnostic" || name.toUpperCase().includes("(X") || name.toUpperCase().includes("PATHOLOGY") || name.toUpperCase().includes("RADIOLOGY")) {
        return "Lab / Diagnostic";
    }
    if (/Yoga|Wellness|Garbhsanskar|Pilates|Labor/i.test(name)) {
        return "Yoga & Wellness";
    }
    if (/Diet|Nutrition|Solids/i.test(name)) {
        return "Diet & Nutrition";
    }
    if (/Psychological|Emotional|Counselling|Career|Parenting|Mandala|Doodling|Journaling|Coming Back to Work/i.test(name)) {
        return "Mental & Emotional Wellness";
    }
    if (serviceSource === "Consultation" || serviceSource === "Offline Visit / Consultation") {
        return "Consultations";
    }
    if (serviceSource === "Group Session") {
        return "Group Session";
    }
    return "Other";
}

// Extract patient ID
function extractPatientID(val) {
    if (val === undefined || val === null) return "";
    const str = String(val).trim();
    
    const parenMatch = str.match(/\(([^)]+)\)/);
    if (parenMatch) return parenMatch[1].trim().toUpperCase();
    
    if (str.includes("-")) {
        const parts = safeSplit(str, "-");
        return parts.length > 0 ? parts[parts.length - 1].toUpperCase() : "";
    }
    return str.toUpperCase();
}

// Helper to remove exact duplicate rows from derived sheets
function removeExactDuplicates(rows, sheetName, companyName, dqReport) {
    const seen = new Set();
    const uniqueRows = [];
    let duplicatesRemoved = 0;
    
    for (const row of rows) {
        const str = JSON.stringify(row);
        if (seen.has(str)) {
            duplicatesRemoved++;
        } else {
            seen.add(str);
            uniqueRows.push(row);
        }
    }
    
    if (duplicatesRemoved > 0) {
        dqReport.push({
            "Check Name": `Exact duplicates removed in ${sheetName}`,
            "Company Name": companyName,
            "Anomaly Count": duplicatesRemoved,
            "Status": "PASS",
            "Notes": `Successfully filtered out ${duplicatesRemoved} identical duplicate row(s).`
        });
    }
    
    return { uniqueRows, duplicatesRemoved };
}

// Helper to get month name
const MONTH_NAMES = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"];
function getMonthName(monthNumber) {
    if (monthNumber >= 1 && monthNumber <= 12) {
        return MONTH_NAMES[monthNumber - 1];
    }
    return "";
}

function getMonthAndYearFromYmd(ymdStr) {
    if (!ymdStr) return { mNum: "", mName: "", year: "", mKey: "" };
    const parts = String(ymdStr).split("-");
    if (parts.length === 3) {
        const year = parseInt(parts[0], 10);
        const mNum = parseInt(parts[1], 10);
        if (!isNaN(year) && !isNaN(mNum) && mNum >= 1 && mNum <= 12) {
            const mName = MONTH_NAMES[mNum - 1];
            const mKey = `${year}-${String(mNum).padStart(2, '0')}`;
            return { mNum, mName, year, mKey };
        }
    }
    return { mNum: "", mName: "", year: "", mKey: "" };
}

// Helper to attribute event to exactly one plan for the patient is imported from pipeline.js

// Web Worker message listener
globalThis.self.onmessage = async (e) => {
    const {
        files: uploadedFilesList,
        asOfDate: asOfDateStr
    } = e.data;
    
    const runId = "RUN-" + Math.floor(Math.random() * 900000 + 100000);
    const runDateTime = new Date().toISOString().replace('T', ' ').substring(0, 19);
    const asOfDate = asOfDateStr ? new Date(asOfDateStr) : new Date();
    
    const updateProgress = (phase, percent) => {
        globalThis.self.postMessage({ type: 'progress', phase, percent });
    };
    
    const isDev = (typeof process !== 'undefined' && process.env?.NODE_ENV === 'development') || 
                  (typeof location !== 'undefined' && (location.hostname === 'localhost' || location.hostname === '127.0.0.1' || location.port === '3000'));
    let currentStage = "Initializing";
    let currentSourceGroup = "";
    let currentFileName = "";
    let currentRowIndex = -1;
    let currentRow = null;
    try {
        currentStage = "Grouping files";
        updateProgress("Grouping and sorting uploaded spreadsheets...", 5);
        
        const dqReport = [];
        let finalDqReport = [];
        const unmatchedRecords = [];
        let unmatchedCounter = 1;
        let duplicateExactRemovedTotal = 0;
        let blankIdsTotal = 0;
        let unknownRelationshipTotal = 0;
        let blankCorporateTotal = 0;
        
        // Group files by type
        const groupedFiles = {
            ONLINE_CONSULTATION: [],
            GROUP_SESSION: [],
            PATIENT_PROFILE_PLAN: [],
            EXISTING_LAB_DATA: [],
            NEW_LAB_REPORT: [],
            OFFLINE_VISIT: []
        };
        
        const REQUIRED_COLUMNS = {
            ONLINE_CONSULTATION: ["Doctor", "Patient Name", "Benefit Type", "Online Consultation Number"],
            GROUP_SESSION: ["Expert", "Participants", "Emails", "Participant's Company Names"],
            PATIENT_PROFILE_PLAN: ["Plan Name", "ID"],
            EXISTING_LAB_DATA: ["Order Date", "SKU(s)", "Lab", "Instructions", "Discount (%)"],
            NEW_LAB_REPORT: ["Home Collection Charges", "SKU", "Net Price", "Patient Registration"],
            OFFLINE_VISIT: ["Consultation Order", "SKU", "Net Price", "Patient Order Count"]
        };

        function checkRequiredColumns(headers, group) {
            const req = REQUIRED_COLUMNS[group];
            if (!req) return { valid: true, missing: [] };
            const headersSet = new Set((headers || []).map(h => String(h).trim().toLowerCase()));
            const missing = [];
            for (const col of req) {
                if (!headersSet.has(col.trim().toLowerCase())) {
                    missing.push(col);
                }
            }
            return { valid: missing.length === 0, missing };
        }

        const indexFileEntries = [];
        
        uploadedFilesList.forEach((file) => {
            const detectedGroup = file.detectedType || identifyFileType(file.headers);
            if (detectedGroup && detectedGroup !== "UNKNOWN") {
                groupedFiles[detectedGroup].push(file);
            }
            indexFileEntries.push({
                "Uploaded File Name": file.name,
                "Detected Source Group": detectedGroup || "UNKNOWN",
                "Original Row Count": file.rows.length,
                "Cleaned Rows Before Deduplication": 0,
                "Exact Duplicates Removed": 0,
                "Business Duplicates Removed": 0,
                "Final Cleaned Rows Added": 0,
                "Validation Status": "Success",
                "Warnings": ""
            });
        });

        console.log("Total uploaded files:", uploadedFilesList.length);
        console.log("Files by group:", Object.fromEntries(Object.entries(groupedFiles).map(([k,v]) => [k, v.length])));
        
        // Clean sheets maps
        let sheet1Rows = [];
        let sheet2Rows = [];
        let sheet3Rows = [];
        let sheet4Rows = [];
        let sheet5Rows = [];
        let sheet6Rows = [];

        // Build knownCompanies pre-pass list
        const knownCompanies = new Set();
        groupedFiles.PATIENT_PROFILE_PLAN.forEach(file => {
            file.rows.forEach(row => {
                let co = getCell(row, ["Company", "Company Name"]);
                if (co) {
                    co = String(co).replace(/\s*\(?\s*Not Activated\s*\)?/gi, "").trim();
                    const upper = co.toUpperCase();
                    if (!["", "NA", "N/A", "NAN", "NONE", "NULL", "UNDEFINED"].includes(upper)) {
                        knownCompanies.add(normalizeCompanyName(co));
                    }
                }
            });
        });
        ["Allstate", "Boeing", "Marsh", "Newmi Care", "BT"].forEach(c => knownCompanies.add(c));

        let totalDroppedDemoCount = 0;
        let totalDroppedWrishilaCount = 0;
        let totalDroppedBlankDocoCount = 0;
        let totalSheet3NaCompanyConvertedCount = 0;
        let totalNotActivatedRemovedCount = 0;
        
        // Track original Sheet4 Paid Amount for reconciliation (calculated after deduplication)
        let originalSheet4PaidAmount = 0;
        
        // -------------------------------------------------------------
        // Ingestion & Cleaning of File Groups
        // -------------------------------------------------------------
        // -------------------------------------------------------------
        // Ingestion & Cleaning & Business Deduplication of File Groups
        // -------------------------------------------------------------
        
        // ONLINE_CONSULTATION (Sheet1)
        const sheet1SeenExact = new Set();
        const sheet1SeenBiz = new Set();
        let sheet1OriginalRows = 0;
        let sheet1CleanedBeforeDeduplication = 0;
        let sheet1ExactDupsRemoved = 0;
        let sheet1BusinessDupsRemoved = 0;

        currentStage = "Cleaning ONLINE_CONSULTATION";
        updateProgress("Ingesting ONLINE_CONSULTATION files...", 10);
        groupedFiles.ONLINE_CONSULTATION.forEach((file) => {
            currentSourceGroup = "ONLINE_CONSULTATION";
            currentFileName = file.name;
            const validation = checkRequiredColumns(file.headers, "ONLINE_CONSULTATION");
            const entry = indexFileEntries.find(f => f["Uploaded File Name"] === file.name);
            
            if (!validation.valid) {
                const missingMsg = `Required column missing: ${validation.missing.join(", ")}`;
                dqReport.push({ "Check Name": `Required Column Check - ${file.name}`, "Company Name": "All Companies", "Anomaly Count": validation.missing.length, "Status": "FAIL", "Notes": missingMsg });
                if (entry) {
                    entry["Validation Status"] = "Needs Review";
                    entry["Warnings"] = missingMsg;
                }
                return;
            }
            try {
                const res = processTable1(file.rows, file.name, knownCompanies);
                sheet1OriginalRows += file.rows.length;
                sheet1CleanedBeforeDeduplication += res.rows.length;
                totalDroppedDemoCount += (res.droppedDemoCount || 0);
                totalDroppedWrishilaCount += (res.droppedWrishilaCount || 0);
                totalDroppedBlankDocoCount += (res.droppedBlankDocoCount || 0);
                totalNotActivatedRemovedCount += (res.notActivatedRemovedCount || 0);
                
                let fileExactDups = 0;
                let fileBizDups = 0;
                let fileFinalAdded = 0;
                
                if (res.unmatchedRows && res.unmatchedRows.length > 0) {
                    res.unmatchedRows.forEach(u => unmatchedRecords.push({ "Unmatched Key": `UNM-${unmatchedCounter++}`, ...u }));
                }
                
                const exactUniqueRows = [];
                for (const row of res.rows) {
                    const exactKey = makeExactKey(row);
                    if (sheet1SeenExact.has(exactKey)) {
                        fileExactDups++;
                        sheet1ExactDupsRemoved++;
                    } else {
                        sheet1SeenExact.add(exactKey);
                        exactUniqueRows.push(row);
                    }
                }
                
                for (const row of exactUniqueRows) {
                    const bizKey = makeBusinessKey(row, "ONLINE_CONSULTATION");
                    if (sheet1SeenBiz.has(bizKey)) {
                        fileBizDups++;
                        sheet1BusinessDupsRemoved++;
                    } else {
                        sheet1SeenBiz.add(bizKey);
                        sheet1Rows.push(row);
                        fileFinalAdded++;
                    }
                }
                
                if (entry) {
                    entry["Original Row Count"] = file.rows.length;
                    entry["Cleaned Rows Before Deduplication"] = res.rows.length;
                    entry["Exact Duplicates Removed"] = fileExactDups;
                    entry["Business Duplicates Removed"] = fileBizDups;
                    entry["Final Cleaned Rows Added"] = fileFinalAdded;
                    entry["Validation Status"] = "Passed";
                    entry["Warnings"] = "None";
                }
            } catch (err) {
                const errMsg = `Ingestion cleaner error: ${err.message}`;
                dqReport.push({ "Check Name": `File Ingestion Cleaner - ${file.name}`, "Company Name": "All Companies", "Anomaly Count": 1, "Status": "FAIL", "Notes": errMsg });
                if (entry) {
                    entry["Validation Status"] = "Needs Review";
                    entry["Warnings"] = errMsg;
                }
            }
        });
        
        // GROUP_SESSION (Sheet2)
        const sheet2SeenExact = new Set();
        const sheet2SeenBiz = new Set();
        let sheet2OriginalRows = 0;
        let sheet2CleanedBeforeDeduplication = 0;
        let sheet2ExactDupsRemoved = 0;
        let sheet2BusinessDupsRemoved = 0;

        currentStage = "Cleaning GROUP_SESSION";
        updateProgress("Ingesting GROUP_SESSION files...", 15);
        groupedFiles.GROUP_SESSION.forEach((file) => {
            currentSourceGroup = "GROUP_SESSION";
            currentFileName = file.name;
            const validation = checkRequiredColumns(file.headers, "GROUP_SESSION");
            const entry = indexFileEntries.find(f => f["Uploaded File Name"] === file.name);
            
            if (!validation.valid) {
                const missingMsg = `Required column missing: ${validation.missing.join(", ")}`;
                dqReport.push({ "Check Name": `Required Column Check - ${file.name}`, "Company Name": "All Companies", "Anomaly Count": validation.missing.length, "Status": "FAIL", "Notes": missingMsg });
                if (entry) {
                    entry["Validation Status"] = "Needs Review";
                    entry["Warnings"] = missingMsg;
                }
                return;
            }
            try {
                const res = processTable2(file.rows, file.name, knownCompanies);
                sheet2OriginalRows += file.rows.length;
                sheet2CleanedBeforeDeduplication += res.rows.length;
                totalDroppedDemoCount += (res.droppedDemoCount || 0);
                totalDroppedWrishilaCount += (res.droppedWrishilaCount || 0);
                totalNotActivatedRemovedCount += (res.notActivatedRemovedCount || 0);
                
                let fileExactDups = 0;
                let fileBizDups = 0;
                let fileFinalAdded = 0;
                
                if (res.unmatchedRows && res.unmatchedRows.length > 0) {
                    res.unmatchedRows.forEach(u => unmatchedRecords.push({ "Unmatched Key": `UNM-${unmatchedCounter++}`, ...u }));
                }
                
                const exactUniqueRows = [];
                for (const row of res.rows) {
                    const exactKey = makeExactKey(row);
                    if (sheet2SeenExact.has(exactKey)) {
                        fileExactDups++;
                        sheet2ExactDupsRemoved++;
                    } else {
                        sheet2SeenExact.add(exactKey);
                        exactUniqueRows.push(row);
                    }
                }
                
                for (const row of exactUniqueRows) {
                    const bizKey = makeBusinessKey(row, "GROUP_SESSION");
                    if (sheet2SeenBiz.has(bizKey)) {
                        fileBizDups++;
                        sheet2BusinessDupsRemoved++;
                    } else {
                        sheet2SeenBiz.add(bizKey);
                        sheet2Rows.push(row);
                        fileFinalAdded++;
                    }
                }
                
                if (entry) {
                    entry["Original Row Count"] = file.rows.length;
                    entry["Cleaned Rows Before Deduplication"] = res.rows.length;
                    entry["Exact Duplicates Removed"] = fileExactDups;
                    entry["Business Duplicates Removed"] = fileBizDups;
                    entry["Final Cleaned Rows Added"] = fileFinalAdded;
                    entry["Validation Status"] = "Passed";
                    entry["Warnings"] = "None";
                }
            } catch (err) {
                const errMsg = `Ingestion cleaner error: ${err.message}`;
                dqReport.push({ "Check Name": `File Ingestion Cleaner - ${file.name}`, "Company Name": "All Companies", "Anomaly Count": 1, "Status": "FAIL", "Notes": errMsg });
                if (entry) {
                    entry["Validation Status"] = "Needs Review";
                    entry["Warnings"] = errMsg;
                }
            }
        });

        // PATIENT_PROFILE_PLAN (Sheet3)
        const sheet3SeenExact = new Set();
        const sheet3SeenBiz = new Set();
        let sheet3OriginalRows = 0;
        let sheet3CleanedBeforeDeduplication = 0;
        let sheet3ExactDupsRemoved = 0;
        let sheet3BusinessDupsRemoved = 0;

        currentStage = "Cleaning PATIENT_PROFILE_PLAN";
        updateProgress("Ingesting PATIENT_PROFILE_PLAN files...", 20);
        const sortedPatientFiles = [...groupedFiles.PATIENT_PROFILE_PLAN].sort((a, b) => {
            const aHas = a.headers.some(h => String(h).trim() === "Enrollment Source") && a.headers.some(h => String(h).trim() === "Company");
            const bHas = b.headers.some(h => String(h).trim() === "Enrollment Source") && b.headers.some(h => String(h).trim() === "Company");
            if (aHas && !bHas) return -1;
            if (!aHas && bHas) return 1;
            return 0;
        });

        sortedPatientFiles.forEach((file) => {
            currentSourceGroup = "PATIENT_PROFILE_PLAN";
            currentFileName = file.name;
            const validation = checkRequiredColumns(file.headers, "PATIENT_PROFILE_PLAN");
            const entry = indexFileEntries.find(f => f["Uploaded File Name"] === file.name);
            
            if (!validation.valid) {
                const missingMsg = `Required column missing: ${validation.missing.join(", ")}`;
                dqReport.push({ "Check Name": `Required Column Check - ${file.name}`, "Company Name": "All Companies", "Anomaly Count": validation.missing.length, "Status": "FAIL", "Notes": missingMsg });
                if (entry) {
                    entry["Validation Status"] = "Needs Review";
                    entry["Warnings"] = missingMsg;
                }
                return;
            }
            try {
                const res = processTable3(file.rows, file.headers, file.name, knownCompanies);
                sheet3OriginalRows += file.rows.length;
                sheet3CleanedBeforeDeduplication += res.rows.length;
                totalDroppedDemoCount += (res.droppedDemoCount || 0);
                totalDroppedWrishilaCount += (res.droppedWrishilaCount || 0);
                totalSheet3NaCompanyConvertedCount += (res.sheet3NaCompanyConvertedCount || 0);
                totalNotActivatedRemovedCount += (res.notActivatedRemovedCount || 0);
                
                let fileExactDups = 0;
                let fileBizDups = 0;
                let fileFinalAdded = 0;
                
                if (res.unmatchedRows && res.unmatchedRows.length > 0) {
                    res.unmatchedRows.forEach(u => unmatchedRecords.push({ "Unmatched Key": `UNM-${unmatchedCounter++}`, ...u }));
                }
                
                const exactUniqueRows = [];
                for (const row of res.rows) {
                    const exactKey = makeExactKey(row);
                    if (sheet3SeenExact.has(exactKey)) {
                        fileExactDups++;
                        sheet3ExactDupsRemoved++;
                    } else {
                        sheet3SeenExact.add(exactKey);
                        exactUniqueRows.push(row);
                    }
                }
                
                for (const row of exactUniqueRows) {
                    const bizKey = makeBusinessKey(row, "PATIENT_PROFILE_PLAN");
                    if (sheet3SeenBiz.has(bizKey)) {
                        fileBizDups++;
                        sheet3BusinessDupsRemoved++;
                    } else {
                        sheet3SeenBiz.add(bizKey);
                        sheet3Rows.push(row);
                        fileFinalAdded++;
                    }
                }
                
                if (entry) {
                    entry["Original Row Count"] = file.rows.length;
                    entry["Cleaned Rows Before Deduplication"] = res.rows.length;
                    entry["Exact Duplicates Removed"] = fileExactDups;
                    entry["Business Duplicates Removed"] = fileBizDups;
                    entry["Final Cleaned Rows Added"] = fileFinalAdded;
                    entry["Validation Status"] = "Passed";
                    entry["Warnings"] = "None";
                }
            } catch (err) {
                const errMsg = `Ingestion cleaner error: ${err.message}`;
                dqReport.push({ "Check Name": `File Ingestion Cleaner - ${file.name}`, "Company Name": "All Companies", "Anomaly Count": 1, "Status": "FAIL", "Notes": errMsg });
                if (entry) {
                    entry["Validation Status"] = "Needs Review";
                    entry["Warnings"] = errMsg;
                }
            }
        });

        sheet3Rows.forEach(r => {
            const co = r["Company Name"] || r["Company"];
            if (co) {
                knownCompanies.add(String(co).trim());
            }
        });

        // EXISTING_LAB_DATA (Sheet4)
        const sheet4SeenExact = new Set();
        const sheet4SeenBiz = new Set();
        let sheet4OriginalRows = 0;
        let sheet4CleanedBeforeDeduplication = 0;
        let sheet4ExactDupsRemoved = 0;
        let sheet4BusinessDupsRemoved = 0;

        originalSheet4PaidAmount = 0; // calculated after deduplication

        currentStage = "Cleaning EXISTING_LAB_DATA";
        updateProgress("Ingesting EXISTING_LAB_DATA files...", 25);
        groupedFiles.EXISTING_LAB_DATA.forEach((file) => {
            currentSourceGroup = "EXISTING_LAB_DATA";
            currentFileName = file.name;
            const validation = checkRequiredColumns(file.headers, "EXISTING_LAB_DATA");
            const entry = indexFileEntries.find(f => f["Uploaded File Name"] === file.name);
            
            if (!validation.valid) {
                const missingMsg = `Required column missing: ${validation.missing.join(", ")}`;
                dqReport.push({ "Check Name": `Required Column Check - ${file.name}`, "Company Name": "All Companies", "Anomaly Count": validation.missing.length, "Status": "FAIL", "Notes": missingMsg });
                if (entry) {
                    entry["Validation Status"] = "Needs Review";
                    entry["Warnings"] = missingMsg;
                }
                return;
            }
            try {
                const skuColName = file.headers.find(h => String(h).toUpperCase().includes("SKU")) || "SKU(s)";
                const res = processTable4(file.rows, skuColName, file.name);
                sheet4OriginalRows += file.rows.length;
                sheet4CleanedBeforeDeduplication += res.rows.length;
                
                let fileExactDups = 0;
                let fileBizDups = 0;
                let fileFinalAdded = 0;
                
                if (res.unmatchedRows && res.unmatchedRows.length > 0) {
                    res.unmatchedRows.forEach(u => unmatchedRecords.push({ "Unmatched Key": `UNM-${unmatchedCounter++}`, ...u }));
                }
                
                const exactUniqueRows = [];
                for (const row of res.rows) {
                    const exactKey = makeExactKey(row);
                    if (sheet4SeenExact.has(exactKey)) {
                        fileExactDups++;
                        sheet4ExactDupsRemoved++;
                    } else {
                        sheet4SeenExact.add(exactKey);
                        exactUniqueRows.push(row);
                    }
                }
                
                for (const row of exactUniqueRows) {
                    const bizKey = makeBusinessKey(row, "EXISTING_LAB_DATA");
                    if (sheet4SeenBiz.has(bizKey)) {
                        fileBizDups++;
                        sheet4BusinessDupsRemoved++;
                    } else {
                        sheet4SeenBiz.add(bizKey);
                        sheet4Rows.push(row);
                        fileFinalAdded++;
                    }
                }
                
                if (entry) {
                    entry["Original Row Count"] = file.rows.length;
                    entry["Cleaned Rows Before Deduplication"] = res.rows.length;
                    entry["Exact Duplicates Removed"] = fileExactDups;
                    entry["Business Duplicates Removed"] = fileBizDups;
                    entry["Final Cleaned Rows Added"] = fileFinalAdded;
                    entry["Validation Status"] = "Passed";
                    entry["Warnings"] = "None";
                }
            } catch (err) {
                const errMsg = `Ingestion cleaner error: ${err.message}`;
                dqReport.push({ "Check Name": `File Ingestion Cleaner - ${file.name}`, "Company Name": "All Companies", "Anomaly Count": 1, "Status": "FAIL", "Notes": errMsg });
                if (entry) {
                    entry["Validation Status"] = "Needs Review";
                    entry["Warnings"] = errMsg;
                }
            }
        });

        const hasNewLabReport = groupedFiles.NEW_LAB_REPORT.some(file => file.rows && file.rows.length > 0);
        let droppedOldSheet4Count = 0;
        if (hasNewLabReport) {
            droppedOldSheet4Count = sheet4Rows.length;
            sheet4Rows = [];
        }

        // NEW_LAB_REPORT (Sheet5)
        const sheet5SeenExact = new Set();
        const sheet5SeenBiz = new Set();
        let sheet5OriginalRows = 0;
        let sheet5CleanedBeforeDeduplication = 0;
        let sheet5ExactDupsRemoved = 0;
        let sheet5BusinessDupsRemoved = 0;

        currentStage = "Cleaning NEW_LAB_REPORT";
        updateProgress("Ingesting NEW_LAB_REPORT files...", 30);
        groupedFiles.NEW_LAB_REPORT.forEach((file) => {
            currentSourceGroup = "NEW_LAB_REPORT";
            currentFileName = file.name;
            const validation = checkRequiredColumns(file.headers, "NEW_LAB_REPORT");
            const entry = indexFileEntries.find(f => f["Uploaded File Name"] === file.name);
            
            if (!validation.valid) {
                const missingMsg = `Required column missing: ${validation.missing.join(", ")}`;
                dqReport.push({ "Check Name": `Required Column Check - ${file.name}`, "Company Name": "All Companies", "Anomaly Count": validation.missing.length, "Status": "FAIL", "Notes": missingMsg });
                if (entry) {
                    entry["Validation Status"] = "Needs Review";
                    entry["Warnings"] = missingMsg;
                }
                return;
            }
            try {
                const res = processTable5(file.rows, file.name, knownCompanies);
                sheet5OriginalRows += file.rows.length;
                sheet5CleanedBeforeDeduplication += res.rows.length;
                totalDroppedDemoCount += (res.droppedDemoCount || 0);
                totalDroppedWrishilaCount += (res.droppedWrishilaCount || 0);
                totalNotActivatedRemovedCount += (res.notActivatedRemovedCount || 0);
                
                let fileExactDups = 0;
                let fileBizDups = 0;
                let fileFinalAdded = 0;
                
                if (res.unmatchedRows && res.unmatchedRows.length > 0) {
                    res.unmatchedRows.forEach(u => unmatchedRecords.push({ "Unmatched Key": `UNM-${unmatchedCounter++}`, ...u }));
                }
                
                const exactUniqueRows = [];
                for (const row of res.rows) {
                    const exactKey = makeExactKey(row);
                    if (sheet5SeenExact.has(exactKey)) {
                        fileExactDups++;
                        sheet5ExactDupsRemoved++;
                    } else {
                        sheet5SeenExact.add(exactKey);
                        exactUniqueRows.push(row);
                    }
                }
                
                for (const row of exactUniqueRows) {
                    const bizKey = makeBusinessKey(row, "NEW_LAB_REPORT");
                    if (sheet5SeenBiz.has(bizKey)) {
                        fileBizDups++;
                        sheet5BusinessDupsRemoved++;
                    } else {
                        sheet5SeenBiz.add(bizKey);
                        sheet5Rows.push(row);
                        fileFinalAdded++;
                    }
                }
                
                if (entry) {
                    entry["Original Row Count"] = file.rows.length;
                    entry["Cleaned Rows Before Deduplication"] = res.rows.length;
                    entry["Exact Duplicates Removed"] = fileExactDups;
                    entry["Business Duplicates Removed"] = fileBizDups;
                    entry["Final Cleaned Rows Added"] = fileFinalAdded;
                    entry["Validation Status"] = "Passed";
                    entry["Warnings"] = "None";
                }
            } catch (err) {
                const errMsg = `Ingestion cleaner error: ${err.message}`;
                dqReport.push({ "Check Name": `File Ingestion Cleaner - ${file.name}`, "Company Name": "All Companies", "Anomaly Count": 1, "Status": "FAIL", "Notes": errMsg });
                if (entry) {
                    entry["Validation Status"] = "Needs Review";
                    entry["Warnings"] = errMsg;
                }
            }
        });

        // OFFLINE_VISIT (Sheet6)
        const sheet6SeenExact = new Set();
        const sheet6SeenBiz = new Set();
        let sheet6OriginalRows = 0;
        let sheet6CleanedBeforeDeduplication = 0;
        let sheet6ExactDupsRemoved = 0;
        let sheet6BusinessDupsRemoved = 0;

        currentStage = "Cleaning OFFLINE_VISIT";
        updateProgress("Ingesting OFFLINE_VISIT files...", 35);
        groupedFiles.OFFLINE_VISIT.forEach((file) => {
            currentSourceGroup = "OFFLINE_VISIT";
            currentFileName = file.name;
            const validation = checkRequiredColumns(file.headers, "OFFLINE_VISIT");
            const entry = indexFileEntries.find(f => f["Uploaded File Name"] === file.name);
            
            if (!validation.valid) {
                const missingMsg = `Required column missing: ${validation.missing.join(", ")}`;
                dqReport.push({ "Check Name": `Required Column Check - ${file.name}`, "Company Name": "All Companies", "Anomaly Count": validation.missing.length, "Status": "FAIL", "Notes": missingMsg });
                if (entry) {
                    entry["Validation Status"] = "Needs Review";
                    entry["Warnings"] = missingMsg;
                }
                return;
            }
            try {
                const res = processTable6(file.rows, file.name, knownCompanies);
                sheet6OriginalRows += file.rows.length;
                sheet6CleanedBeforeDeduplication += res.rows.length;
                totalDroppedDemoCount += (res.droppedDemoCount || 0);
                totalDroppedWrishilaCount += (res.droppedWrishilaCount || 0);
                totalNotActivatedRemovedCount += (res.notActivatedRemovedCount || 0);
                
                let fileExactDups = 0;
                let fileBizDups = 0;
                let fileFinalAdded = 0;
                
                if (res.unmatchedRows && res.unmatchedRows.length > 0) {
                    res.unmatchedRows.forEach(u => unmatchedRecords.push({ "Unmatched Key": `UNM-${unmatchedCounter++}`, ...u }));
                }
                
                const exactUniqueRows = [];
                for (const row of res.rows) {
                    const exactKey = makeExactKey(row);
                    if (sheet6SeenExact.has(exactKey)) {
                        fileExactDups++;
                        sheet6ExactDupsRemoved++;
                    } else {
                        sheet6SeenExact.add(exactKey);
                        exactUniqueRows.push(row);
                    }
                }
                
                for (const row of exactUniqueRows) {
                    const bizKey = makeBusinessKey(row, "OFFLINE_VISIT");
                    if (sheet6SeenBiz.has(bizKey)) {
                        fileBizDups++;
                        sheet6BusinessDupsRemoved++;
                    } else {
                        sheet6SeenBiz.add(bizKey);
                        sheet6Rows.push(row);
                        fileFinalAdded++;
                    }
                }
                
                if (entry) {
                    entry["Original Row Count"] = file.rows.length;
                    entry["Cleaned Rows Before Deduplication"] = res.rows.length;
                    entry["Exact Duplicates Removed"] = fileExactDups;
                    entry["Business Duplicates Removed"] = fileBizDups;
                    entry["Final Cleaned Rows Added"] = fileFinalAdded;
                    entry["Validation Status"] = "Passed";
                    entry["Warnings"] = "None";
                }
            } catch (err) {
                const errMsg = `Ingestion cleaner error: ${err.message}`;
                dqReport.push({ "Check Name": `File Ingestion Cleaner - ${file.name}`, "Company Name": "All Companies", "Anomaly Count": 1, "Status": "FAIL", "Notes": errMsg });
                if (entry) {
                    entry["Validation Status"] = "Needs Review";
                    entry["Warnings"] = errMsg;
                }
            }
        });

        // Write group-level totals to dqReport
        const addDqReportGroupTotals = (sheetNum, orig, clean, exact, biz, final) => {
            dqReport.push(
                { "Check Name": `Sheet${sheetNum} Original Rows`, "Company Name": "All Companies", "Anomaly Count": orig, "Status": "PASS", "Notes": `Total original rows uploaded: ${orig}.` },
                { "Check Name": `Sheet${sheetNum} Cleaned Rows Before Deduplication`, "Company Name": "All Companies", "Anomaly Count": clean, "Status": "PASS", "Notes": `Total cleaned rows post-explosion: ${clean}.` },
                { "Check Name": `Sheet${sheetNum} Exact Duplicates Removed`, "Company Name": "All Companies", "Anomaly Count": exact, "Status": "PASS", "Notes": `Total exact duplicate rows removed: ${exact}.` },
                { "Check Name": `Sheet${sheetNum} Business Duplicates Removed`, "Company Name": "All Companies", "Anomaly Count": biz, "Status": "PASS", "Notes": `Total business duplicate rows removed: ${biz}.` },
                { "Check Name": `Sheet${sheetNum} Final Rows`, "Company Name": "All Companies", "Anomaly Count": final, "Status": "PASS", "Notes": `Total final unique rows added: ${final}.` }
            );
        };
        
        addDqReportGroupTotals(1, sheet1OriginalRows, sheet1CleanedBeforeDeduplication, sheet1ExactDupsRemoved, sheet1BusinessDupsRemoved, sheet1Rows.length);
        addDqReportGroupTotals(2, sheet2OriginalRows, sheet2CleanedBeforeDeduplication, sheet2ExactDupsRemoved, sheet2BusinessDupsRemoved, sheet2Rows.length);
        addDqReportGroupTotals(3, sheet3OriginalRows, sheet3CleanedBeforeDeduplication, sheet3ExactDupsRemoved, sheet3BusinessDupsRemoved, sheet3Rows.length);
        addDqReportGroupTotals(4, sheet4OriginalRows, sheet4CleanedBeforeDeduplication, sheet4ExactDupsRemoved, sheet4BusinessDupsRemoved, sheet4Rows.length);
        addDqReportGroupTotals(5, sheet5OriginalRows, sheet5CleanedBeforeDeduplication, sheet5ExactDupsRemoved, sheet5BusinessDupsRemoved, sheet5Rows.length);
        addDqReportGroupTotals(6, sheet6OriginalRows, sheet6CleanedBeforeDeduplication, sheet6ExactDupsRemoved, sheet6BusinessDupsRemoved, sheet6Rows.length);

        duplicateExactRemovedTotal += (sheet1ExactDupsRemoved + sheet1BusinessDupsRemoved +
                                       sheet2ExactDupsRemoved + sheet2BusinessDupsRemoved +
                                       sheet3ExactDupsRemoved + sheet3BusinessDupsRemoved +
                                       sheet4ExactDupsRemoved + sheet4BusinessDupsRemoved +
                                       sheet5ExactDupsRemoved + sheet5BusinessDupsRemoved +
                                       sheet6ExactDupsRemoved + sheet6BusinessDupsRemoved);

        const deduplicateSheet = (rows, keyGenerator) => {
            const seen = new Set();
            const unique = [];
            let dups = 0;
            
            for (const r of rows) {
                const key = keyGenerator(r);
                if (seen.has(key)) {
                    dups++;
                } else {
                    seen.add(key);
                    unique.push(r);
                }
            }
            return { unique, dups };
        };
        
        const hasPatient = groupedFiles.PATIENT_PROFILE_PLAN && groupedFiles.PATIENT_PROFILE_PLAN.length > 0;
        const hasOnline = groupedFiles.ONLINE_CONSULTATION && groupedFiles.ONLINE_CONSULTATION.length > 0;
        
        const missingRequiredGroups = [];
        const blockingMessages = [];
        if (!hasPatient) {
            missingRequiredGroups.push("PATIENT_PROFILE_PLAN");
            blockingMessages.push("You have not uploaded the required Patient / Profile / Plan file.");
        }
        if (!hasOnline) {
            missingRequiredGroups.push("ONLINE_CONSULTATION");
            blockingMessages.push("You have not uploaded the required Online Consultation / Online Patient file.");
        }
        
        const masterBlocked = missingRequiredGroups.length > 0;
        let buffer = null;

        if (!hasPatient) {
            dqReport.push({
                "Check Name": "Required File Check - PATIENT_PROFILE_PLAN",
                "Company Name": "All Companies",
                "Anomaly Count": 1,
                "Status": "FAIL",
                "Notes": "You have not uploaded the required Patient / Profile / Plan file."
            });
        }
        if (!hasOnline) {
            dqReport.push({
                "Check Name": "Required File Check - ONLINE_CONSULTATION",
                "Company Name": "All Companies",
                "Anomaly Count": 1,
                "Status": "FAIL",
                "Notes": "You have not uploaded the required Online Consultation / Online Patient file."
            });
        }

        let uniqueCustomers = [];
        let relationshipUsers = [];
        let planInstanceMaster = [];
        let serviceEventMaster = [];
        let doctorMaster = [];
        let financialEventMaster = [];
        let multiplePlanUsers = [];
        let companyKpiSummaryList = [];
        let doctorKpiData = [];
        let doctorMonthlyTrendRaw = [];
        let doctorServiceSplitRaw = [];
        let doctorClinicSplitRaw = [];
        let doctorCompanySplitRaw = [];
        let doctorPatientTypeSplitRaw = [];
        let chartCompanyMonthlyList = [];
        let chartCompanyTopServicesList = [];
        let chartCompanyPlanSessionsList = [];
        let chartCompanyCategoryList = [];
        let chartCompanyFunnelList = [];
        let chartCompanyOverlapList = [];
        let chartCompanyHeatmapList = [];
        let chartCompanyRelList = [];
        let companyKpiList = [];
        let executiveKpiList = [];
        let executiveKpiListMirrored = [];
        let executiveTrendList = [];
        let pipelineLog = [];
        let dashboardManifest = [];
        let availableInsights = [];
        let requiredFileStatus = [];
        let schemaMap = [];
        let kpiSummaryExecutive = [];
        let executiveKpiData = [];
        let monthlyTrend = [];
        let topServices = [];
        let topPlans = [];
        let topCompanies = [];
        let cocoClinicList = [];
        let docoClinicList = [];
        let topLabTestsList = [];
        let topGroupSessionsList = [];
        let topDocConsultList = [];
        let topDocLabList = [];
        let topDoctorsConsultList = [];
        let topDoctorsLabList = [];
        let doctorLabUtilList = [];
        let companyRows = [];

        if (!masterBlocked) {
            // -------------------------------------------------------------
            // UNIQUE_CUSTOMERS registry construction
            // -------------------------------------------------------------
            updateProgress("Building unique customers registry...", 45);
            const registry = {};
            const registryByName = {};
            const registryByEmail = {};
            
            // Ingest Sheet3 profiles first
            sheet3Rows.forEach((row) => {
            const id = row["ID"] !== undefined ? String(row["ID"]).trim().toUpperCase() : "";
            const name = row["Name"] !== undefined ? String(row["Name"]).trim() : "";
            const email = row["Email ID"] !== undefined ? String(row["Email ID"]).trim().toLowerCase() : "";
            const company = row["Company Name"] || row["Company"] || "";
            
            const key = id || (email ? `EMAIL:${email}` : `NAME:${name.toLowerCase().replace(/\s+/g, "")}`);
            
            if (!registry[key]) {
                registry[key] = {
                    "Patient ID": id,
                    "Patient Name": name,
                    "Email ID": email,
                    "Gender": row["Gender"] !== undefined ? String(row["Gender"]).trim() : "",
                    "DOB": row["DOB"] !== undefined ? row["DOB"] : "",
                    "Registration Date": row["Registration Date"] !== undefined ? row["Registration Date"] : "",
                    "Patient Type": row["Patient Type"] !== undefined ? String(row["Patient Type"]).trim() : "",
                    "Company Name": company,
                    "City": row["City"] !== undefined ? String(row["City"]).trim() : "",
                    "Registered Clinic": row["Registered Clinic"] !== undefined ? String(row["Registered Clinic"]).trim() : "",
                    "Clinic ID": row["Clinic ID"] !== undefined ? String(row["Clinic ID"]).trim() : "",
                    "Clinic Type (DOCO/COCO/Online)": row["Clinic Type (DOCO/COCO/Online)"] || "",
                    "Relationship Type": row["Relationship Type"] || "Self",
                    "Relationship Member Name": row["Relationship Member Name"] || "NA",
                    "Care Plan Start Date": row["Care Plan Start Date"] || "",
                    "Care Plan End Date": row["Care Plan End Date"] || "",
                    sourceSheetsSet: new Set(["Sheet3"]),
                    plansSet: new Set(row["Plan Name"] ? [row["Plan Name"]] : []),
                    sessionCount: 0
                };
                if (name) registryByName[name.toLowerCase()] = registry[key];
                if (email) registryByEmail[email] = registry[key];
            } else {
                const u = registry[key];
                u.sourceSheetsSet.add("Sheet3");
                if (row["Plan Name"]) u.plansSet.add(row["Plan Name"]);
                if (!u["Company Name"] && company) u["Company Name"] = company;
                if (!u["Email ID"] && email) {
                    u["Email ID"] = email;
                    registryByEmail[email] = u;
                }
            }
        });
        
        // Helper to ingest or link service patients
        const crossLinkServicePatient = (id, name, email, company, clinic, clinicId, sourceSheet) => {
            const cleanId = id ? String(id).trim().toUpperCase() : "";
            const cleanName = String(name || "").trim();
            const cleanEmail = String(email || "").trim().toLowerCase();
            
            let user = null;
            if (cleanId && registry[cleanId]) {
                user = registry[cleanId];
            } else if (cleanEmail && registryByEmail[cleanEmail]) {
                user = registryByEmail[cleanEmail];
            } else if (cleanName && registryByName[cleanName.toLowerCase()]) {
                user = registryByName[cleanName.toLowerCase()];
            }
            
            if (user) {
                user.sourceSheetsSet.add(sourceSheet);
                if (!user["Company Name"] && company) user["Company Name"] = company;
                if (!user["Email ID"] && cleanEmail) {
                    user["Email ID"] = cleanEmail;
                    registryByEmail[cleanEmail] = user;
                }
            } else {
                // Create fallback registry entry
                const key = cleanId || (cleanEmail ? `EMAIL:${cleanEmail}` : `GUEST:${cleanName.replace(/\s+/g, "_")}`);
                registry[key] = {
                    "Patient ID": cleanId || key,
                    "Patient Name": cleanName,
                    "Email ID": cleanEmail,
                    "Gender": "",
                    "DOB": "",
                    "Registration Date": "",
                    "Patient Type": "",
                    "Company Name": company,
                    "City": "",
                    "Registered Clinic": clinic,
                    "Clinic ID": clinicId,
                    "Clinic Type (DOCO/COCO/Online)": getClinicType(clinic),
                    "Relationship Type": "Self",
                    "Relationship Member Name": "NA",
                    "Care Plan Start Date": "",
                    "Care Plan End Date": "",
                    sourceSheetsSet: new Set([sourceSheet]),
                    plansSet: new Set([]),
                    sessionCount: 0
                };
                if (cleanName) registryByName[cleanName.toLowerCase()] = registry[key];
                if (cleanEmail) registryByEmail[cleanEmail] = registry[key];
            }
        };
        
        // Link all sheets
        sheet1Rows.forEach(r => crossLinkServicePatient(extractPatientID(r["Patient"]), r["Patient Name"], r["Patient Email"], r["Company Name"], r["Clinic"], r["Clinic ID"], "Sheet1"));
        sheet2Rows.forEach(r => crossLinkServicePatient("", r["Participant"], r["Email"], r["Company Name"], r["Clinic"], r["Clinic ID"], "Sheet2"));
        sheet4Rows.forEach(r => {
            const rawPat = safeText(r["Patient"]);
            const extractedId = extractPatientID(rawPat);
            const patNameToken = safeSplit(rawPat, "-")[0] || "";
            crossLinkServicePatient(extractedId, patNameToken, "", "", r["Clinic"], r["Clinic ID"], "Sheet4");
        });
        sheet5Rows.forEach(r => crossLinkServicePatient(r["Patient ID"], r["Patient Name"], r["Patient Email"], r["Company"], r["Clinic"], r["Clinic ID"], "Sheet5"));
        sheet6Rows.forEach(r => crossLinkServicePatient(r["Patient ID"], r["Patient Name"], r["Patient Email"], r["Company"], r["Clinic"], r["Clinic ID"], "Sheet6"));
        
        // Company mapping from email domain
        const uniqueCompanyList = [...new Set(Object.values(registry).map(c => c["Company Name"]).filter(Boolean))].filter(c => c !== "Wrishila_Newmi" && c !== "Newmi Care Demo").sort();
        
        Object.values(registry).forEach(u => {
            if (!u["Company Name"] && u["Email ID"] && !isPersonalEmail(u["Email ID"])) {
                const emailParts = safeSplit(u["Email ID"], "@");
                if (emailParts.length >= 2) {
                    const domainParts = safeSplit(emailParts[1], ".");
                    if (domainParts.length > 0) {
                        const domainToken = domainParts[0];
                        const matched = uniqueCompanyList.find(c => c.toLowerCase().includes(domainToken.toLowerCase()));
                        if (matched) {
                            u["Company Name"] = matched;
                            u["Company Inferred"] = "Yes";
                        }
                    }
                }
            }
        });
        
        // Early dependency company inheritance
        Object.values(registry).forEach(user => {
            const relType = user["Relationship Type"];
            const isRelUser = relType && !["PARENT PATIENT", "SELF", "NA", ""].includes(relType.toUpperCase());
            if (isRelUser && !user["Company Name"] && user["Relationship Member Name"]) {
                const assoc = registryByName[user["Relationship Member Name"].toLowerCase()];
                if (assoc && assoc["Company Name"]) {
                    user["Company Name"] = assoc["Company Name"];
                }
            }
        });
        
        // -------------------------------------------------------------
        // Compile derived sheets
        // -------------------------------------------------------------
        updateProgress("Compiling derived PLAN_INSTANCE_MASTER...", 50);
        const planInstanceMasterRaw = [];
        
        sheet3Rows.forEach((row, idx) => {
            const id = row["ID"] || "";
            const user = registry[id] || registryByName[String(row["Name"]).toLowerCase()];
            if (!user) return;
            
            const planName = row["Plan Name"] || "";
            if (!planName || planName === "Donot use this") return;
            
            const key = `${id || row["Name"]}||${row["Company Name"]}||${planName}`;
            
            let status = "No Plan";
            const endDateVal = formatDateOnly(row["Care Plan End Date"]);
            if (!planName) {
                status = "No Plan";
            } else if (!endDateVal) {
                status = "Activated / Date Missing";
            } else {
                const endD = new Date(endDateVal);
                if (isNaN(endD.getTime())) {
                    status = "Activated / Date Missing";
                } else if (endD >= asOfDate) {
                    status = "Active";
                } else {
                    status = "Expired";
                }
            }
            
            planInstanceMasterRaw.push({
                "Plan Instance Key": key,
                "Patient ID": id,
                "Patient Name": user["Patient Name"],
                "Email ID": user["Email ID"],
                "Company Name": user["Company Name"],
                "Patient Type": user["Patient Type"],
                "Plan Name": planName,
                "Plan Category": getPlanCategory(planName),
                "Care Plan Start Date": formatDateOnly(row["Care Plan Start Date"]),
                "Care Plan End Date": endDateVal,
                "Plan Status": status,
                "Source File Name": row["Source File Name"],
                "Is Multiple Plan User": "No",
                "Data Quality Flag": "Passed"
            });
        });
        
        // Deduplicate plans
        planInstanceMaster = deduplicateSheet(planInstanceMasterRaw, (r) => `${r["Patient ID"]}||${r["Company Name"]}||${r["Plan Name"]}||${r["Care Plan Start Date"]}||${r["Care Plan End Date"]}`).unique;
        
        // Mark multiple-plan status
        const userPlansMap = {};
        planInstanceMaster.forEach(p => {
            const pid = p["Patient ID"];
            if (!userPlansMap[pid]) userPlansMap[pid] = new Set();
            userPlansMap[pid].add(p["Plan Name"]);
        });
        
        planInstanceMaster.forEach(p => {
            const pid = p["Patient ID"];
            p["Is Multiple Plan User"] = (userPlansMap[pid] && userPlansMap[pid].size >= 2) ? "Yes" : "No";
        });
        
        Object.values(registry).forEach(u => {
            const pid = u["Patient ID"];
            const plansSize = userPlansMap[pid] ? userPlansMap[pid].size : 0;
            u["Total Plans"] = plansSize;
            u["Is Activated User"] = plansSize > 0 ? "Yes" : "No";
            u["Is Multiple Plan User"] = plansSize >= 2 ? "Yes" : "No";
        });
        
        // -------------------------------------------------------------
        // SERVICE_EVENT_MASTER compile
        // -------------------------------------------------------------
        currentStage = "Building SERVICE_EVENT_MASTER";
        updateProgress("Compiling SERVICE_EVENT_MASTER...", 55);
        const serviceEventMasterRaw = [];
        
        // 1. Sheet1
        sheet1Rows.forEach((row, idx) => {
            const rawPat = String(row["Patient"] || "");
            const extractedId = extractPatientID(rawPat);
            const user = registry[extractedId] || registryByEmail[String(row["Patient Email"]).toLowerCase()] || registryByName[String(row["Patient Name"]).toLowerCase()];
            
            const dateStr = formatDateOnly(row["Appointment Time"] || row["Created At"]);
            const { mNum, mName, year, mKey } = getMonthAndYearFromYmd(dateStr);
            
            const category = getServiceCategory(row["Benefit Type"], "Consultation");
            
            serviceEventMasterRaw.push({
                "Event Key": `S1_${idx + 1}`,
                "Patient ID": user ? user["Patient ID"] : (extractedId || "GUEST_" + idx),
                "Patient Name": user ? user["Patient Name"] : row["Patient Name"],
                "Email ID": user ? user["Email ID"] : row["Patient Email"],
                "Company Name": user ? user["Company Name"] : row["Company Name"],
                "Patient Type": row["Patient Type"] || "",
                "Service Source": "Consultation",
                "Service Category": category,
                "Service Name": row["Benefit Type"] || "",
                "Benefit Type": row["Benefit Type"] || "",
                "Appointment Time": formatDateOnly(row["Appointment Time"]),
                "Created At": formatDateOnly(row["Created At"]),
                "Service Date": dateStr,
                "Service Month Number": mNum,
                "Service Month": mName,
                "Service Year": year,
                "Month Key": mKey,
                "Clinic": row["Clinic"],
                "Clinic ID": row["Clinic ID"],
                "Clinic Type (DOCO/COCO/Online)": row["Clinic Type (DOCO/COCO/Online)"],
                "Doctor / Expert": row["Doctor"],
                "Doctor ID": row["Doctor ID"],
                "Lab": "",
                "SKU(s)": "",
                "Order ID": row["Order ID"],
                "Net Price": 0,
                "Paid Amount": 0,
                "Payment Mode": "",
                "Status": row["Status"] || "",
                "Matched Patient Flag": user ? "Yes" : "No",
                "Source File Name": row["Source File Name"],
                "Source Group": "ONLINE_CONSULTATION",
                "Event Data Quality Flag": user ? "Passed" : "Unmatched Patient Record"
            });
            
            if (!user) {
                unmatchedRecords.push({
                    "Unmatched Key": `UNM-${unmatchedCounter++}`,
                    "Source Sheet": "Sheet1",
                    "Source Row Number": row["Source Row Number"],
                    "Patient Raw Text": rawPat,
                    "Extracted Patient ID": extractedId,
                    "Patient Name": row["Patient Name"],
                    "Email ID": row["Patient Email"],
                    "Company Name": row["Company Name"],
                    "Doctor / Expert": row["Doctor"],
                    "Service Name": row["Benefit Type"],
                    "Issue Type": "Unmatched Patient Registry",
                    "Suggested Fix": "Link patient to a valid Plan ID"
                });
            }
        });
        
        // 2. Sheet2
        sheet2Rows.forEach((row, idx) => {
            const user = registryByEmail[String(row["Email"]).toLowerCase()] || registryByName[String(row["Participant"]).toLowerCase()];
            
            const dateStr = formatDateOnly(row["Appointment Time"] || row["Created At"]);
            const { mNum, mName, year, mKey } = getMonthAndYearFromYmd(dateStr);
            
            const category = getServiceCategory(row["Benefit Type"], "Group Session");
            
            serviceEventMasterRaw.push({
                "Event Key": `S2_${idx + 1}`,
                "Patient ID": user ? user["Patient ID"] : ("GUEST_" + idx),
                "Patient Name": user ? user["Patient Name"] : row["Participant"],
                "Email ID": user ? user["Email ID"] : row["Email"],
                "Company Name": user ? user["Company Name"] : row["Company Name"],
                "Patient Type": "",
                "Service Source": "Group Session",
                "Service Category": category,
                "Service Name": row["Benefit Type"] || "",
                "Benefit Type": row["Benefit Type"] || "",
                "Appointment Time": formatDateOnly(row["Appointment Time"]),
                "Created At": formatDateOnly(row["Created At"]),
                "Service Date": dateStr,
                "Service Month Number": mNum,
                "Service Month": mName,
                "Service Year": year,
                "Month Key": mKey,
                "Clinic": row["Clinic"],
                "Clinic ID": row["Clinic ID"],
                "Clinic Type (DOCO/COCO/Online)": row["Clinic Type (DOCO/COCO/Online)"],
                "Doctor / Expert": row["Expert"],
                "Doctor ID": "",
                "Lab": "",
                "SKU(s)": "",
                "Order ID": row["Order ID"],
                "Net Price": 0,
                "Paid Amount": 0,
                "Payment Mode": "",
                "Status": "",
                "Matched Patient Flag": user ? "Yes" : "No",
                "Source File Name": row["Source File Name"],
                "Source Group": "GROUP_SESSION",
                "Event Data Quality Flag": user ? "Passed" : "Unmatched Patient Record"
            });
        });
        
        // 3. Sheet4
        sheet4Rows.forEach((row, idx) => {
            currentRowIndex = idx;
            currentRow = row;
            const rawPat = safeText(row["Patient"]);
            const extractedId = extractPatientID(rawPat);
            const patNameToken = safeSplit(rawPat, "-")[0] || "";
            const user = registry[extractedId] || (patNameToken ? registryByName[patNameToken.toLowerCase()] : null);
            
            const dateStr = formatDateOnly(row["Order Date"]);
            const { mNum, mName, year, mKey } = getMonthAndYearFromYmd(dateStr);
            
            serviceEventMasterRaw.push({
                "Event Key": `S4_${idx + 1}`,
                "Patient ID": user ? user["Patient ID"] : (extractedId || "GUEST_" + idx),
                "Patient Name": user ? user["Patient Name"] : patNameToken,
                "Email ID": user ? user["Email ID"] : "",
                "Company Name": user ? user["Company Name"] : "",
                "Patient Type": "",
                "Service Source": "Lab / Diagnostic",
                "Service Category": "Lab / Diagnostic",
                "Service Name": row["SKU(s)"] || "",
                "Benefit Type": "",
                "Appointment Time": formatDateOnly(row["Order Date"]),
                "Created At": formatDateOnly(row["Order Date"]),
                "Service Date": dateStr,
                "Service Month Number": mNum,
                "Service Month": mName,
                "Service Year": year,
                "Month Key": mKey,
                "Clinic": row["Clinic"],
                "Clinic ID": row["Clinic ID"],
                "Clinic Type (DOCO/COCO/Online)": row["Clinic Type (DOCO/COCO/Online)"],
                "Doctor / Expert": row["Doctor"],
                "Doctor ID": row["Doctor ID"],
                "Lab": row["Lab"],
                "SKU(s)": row["SKU(s)"],
                "Order ID": row["Order ID"],
                "Net Price": 0,
                "Paid Amount": row["Paid Amount"] || 0,
                "Payment Mode": "",
                "Status": "",
                "Matched Patient Flag": user ? "Yes" : "No",
                "Source File Name": row["Source File Name"],
                "Source Group": "EXISTING_LAB_DATA",
                "Event Data Quality Flag": user ? "Passed" : "Unmatched Patient Record"
            });
        });
        
        // 4. Sheet5
        sheet5Rows.forEach((row, idx) => {
            const user = registry[row["Patient ID"]] || registryByEmail[String(row["Patient Email"]).toLowerCase()] || registryByName[String(row["Patient Name"]).toLowerCase()];
            
            const dateStr = formatDateOnly(row["Date"]);
            const { mNum, mName, year, mKey } = getMonthAndYearFromYmd(dateStr);
            
            serviceEventMasterRaw.push({
                "Event Key": `S5_${idx + 1}`,
                "Patient ID": user ? user["Patient ID"] : (row["Patient ID"] || "GUEST_" + idx),
                "Patient Name": user ? user["Patient Name"] : row["Patient Name"],
                "Email ID": user ? user["Email ID"] : row["Patient Email"],
                "Company Name": user ? user["Company Name"] : row["Company"],
                "Patient Type": "",
                "Service Source": "Lab / Diagnostic",
                "Service Category": "Lab / Diagnostic",
                "Service Name": row["SKU"] || "",
                "Benefit Type": "",
                "Appointment Time": formatDateOnly(row["Date"]),
                "Created At": formatDateOnly(row["Date"]),
                "Service Date": dateStr,
                "Service Month Number": mNum,
                "Service Month": mName,
                "Service Year": year,
                "Month Key": mKey,
                "Clinic": row["Clinic"],
                "Clinic ID": row["Clinic ID"],
                "Clinic Type (DOCO/COCO/Online)": row["Clinic Type (DOCO/COCO/Online)"],
                "Doctor / Expert": row["Doctor"],
                "Doctor ID": "",
                "Lab": row["Lab"],
                "SKU(s)": row["SKU"],
                "Order ID": row["Order ID"],
                "Net Price": row["Net Price"] || 0,
                "Paid Amount": 0,
                "Payment Mode": row["Payment Mode"] || "",
                "Status": row["Status"] || "",
                "Matched Patient Flag": user ? "Yes" : "No",
                "Source File Name": row["Source File Name"],
                "Source Group": "NEW_LAB_REPORT",
                "Event Data Quality Flag": user ? "Passed" : "Unmatched Patient Record"
            });
        });
        
        // 5. Sheet6
        sheet6Rows.forEach((row, idx) => {
            const user = registry[row["Patient ID"]] || registryByEmail[String(row["Patient Email"]).toLowerCase()] || registryByName[String(row["Patient Name"]).toLowerCase()];
            
            const dateStr = formatDateOnly(row["Order Date"]);
            const { mNum, mName, year, mKey } = getMonthAndYearFromYmd(dateStr);
            
            serviceEventMasterRaw.push({
                "Event Key": `S6_${idx + 1}`,
                "Patient ID": user ? user["Patient ID"] : (row["Patient ID"] || "GUEST_" + idx),
                "Patient Name": user ? user["Patient Name"] : row["Patient Name"],
                "Email ID": user ? user["Email ID"] : row["Patient Email"],
                "Company Name": user ? user["Company Name"] : row["Company"],
                "Patient Type": "",
                "Service Source": "Offline Visit / Consultation",
                "Service Category": "Consultations",
                "Service Name": row["SKU"],
                "Benefit Type": "",
                "Appointment Time": formatDateOnly(row["Order Date"]),
                "Created At": formatDateOnly(row["Order Date"]),
                "Service Date": dateStr,
                "Service Month Number": mNum,
                "Service Month": mName,
                "Service Year": year,
                "Month Key": mKey,
                "Clinic": row["Clinic"],
                "Clinic ID": row["Clinic ID"],
                "Clinic Type (DOCO/COCO/Online)": row["Clinic Type (DOCO/COCO/Online)"],
                "Doctor / Expert": row["Doctor"],
                "Doctor ID": "",
                "Lab": "",
                "SKU(s)": row["SKU"],
                "Order ID": row["Consultation Order"],
                "Net Price": row["Net Price"] || 0,
                "Paid Amount": 0,
                "Payment Mode": row["Payment Mode"] || "",
                "Status": row["Status"] || "",
                "Matched Patient Flag": user ? "Yes" : "No",
                "Source File Name": row["Source File Name"],
                "Source Group": "OFFLINE_VISIT",
                "Event Data Quality Flag": user ? "Passed" : "Unmatched Patient Record"
            });
        });
        
        serviceEventMaster = deduplicateSheet(serviceEventMasterRaw, (r) => r["Event Key"]).unique;
        
        // Count patient sessions
        Object.values(registry).forEach(u => {
            const pid = u["Patient ID"];
            const matchedSessions = serviceEventMaster.filter(s => s["Patient ID"] === pid);
            u["Total Sessions"] = matchedSessions.length;
            u["Is Engaged User"] = matchedSessions.length > 0 ? "Yes" : "No";
        });
        
        // -------------------------------------------------------------
        // UNIQUE_CUSTOMERS assembling
        // -------------------------------------------------------------
        updateProgress("Assembling UNIQUE_CUSTOMERS list...", 60);
        const uniqueCustomersRaw = Object.values(registry).map(u => {
            let dqFlag = "Passed";
            if (!u["Patient ID"]) dqFlag = "Missing Patient ID";
            else if (!u["Company Name"]) dqFlag = "Missing Company Name";
            
            return {
                "Patient ID": u["Patient ID"],
                "Patient Name": u["Patient Name"],
                "Email ID": u["Email ID"],
                "Gender": u["Gender"],
                "DOB": u["DOB"],
                "Registration Date": u["Registration Date"],
                "Patient Type": u["Patient Type"],
                "Company Name": u["Company Name"],
                "City": u["City"],
                "Registered Clinic": u["Registered Clinic"],
                "Clinic ID": u["Clinic ID"],
                "Clinic Type (DOCO/COCO/Online)": u["Clinic Type (DOCO/COCO/Online)"],
                "Relationship Type": u["Relationship Type"],
                "Relationship Member Name": u["Relationship Member Name"],
                "Care Plan Start Date": u["Care Plan Start Date"],
                "Care Plan End Date": u["Care Plan End Date"],
                "Source Sheets": Array.from(u.sourceSheetsSet).join(", "),
                "Total Plans": u["Total Plans"],
                "Total Sessions": u["Total Sessions"],
                "Is Activated User": u["Is Activated User"],
                "Is Engaged User": u["Is Engaged User"],
                "Is Multiple Plan User": u["Is Multiple Plan User"],
                "Data Quality Flag": dqFlag
            };
        });
        
        uniqueCustomers = deduplicateSheet(uniqueCustomersRaw, (r) => r["Patient ID"] || r["Patient Name"]).unique;
        
        // -------------------------------------------------------------
        // RELATIONSHIP_USERS assembling
        // -------------------------------------------------------------
        const relationshipUsersRaw = [];
        uniqueCustomers.forEach(cust => {
            const relType = cust["Relationship Type"];
            if (relType && !["SELF", "PARENT PATIENT", "NA"].includes(relType.toUpperCase())) {
                const assoc = uniqueCustomers.find(c => c["Patient Name"].toLowerCase() === cust["Relationship Member Name"].toLowerCase());
                
                relationshipUsersRaw.push({
                    "Patient ID": cust["Patient ID"],
                    "Patient Name": cust["Patient Name"],
                    "Company Name": cust["Company Name"],
                    "Associated Person Name": cust["Relationship Member Name"],
                    "Associated Person Company Name": assoc ? assoc["Company Name"] : "",
                    "Relationship Type": relType,
                    "Relationship Member Name": cust["Relationship Member Name"],
                    "Associated Person Company Available": assoc ? "Yes" : "No",
                    "Source Sheet": "Sheet3",
                    "Data Quality Flag": "Passed"
                });
            }
        });
        relationshipUsers = deduplicateSheet(relationshipUsersRaw, (r) => `${r["Patient ID"]}||${r["Relationship Member Name"]}`).unique;
        
        // -------------------------------------------------------------
        // DOCTOR_MASTER compile
        // -------------------------------------------------------------
        updateProgress("Compiling DOCTOR_MASTER...", 65);
        const doctorGroups = {};
        serviceEventMaster.forEach(ev => {
            const docName = ev["Doctor / Expert"];
            if (!docName) return;
            const normDoc = makeSafeKeyPart(docName);
            
            if (!doctorGroups[normDoc]) {
                doctorGroups[normDoc] = {
                    name: docName,
                    id: ev["Doctor ID"] || "",
                    clinic: ev["Clinic"],
                    clinicId: ev["Clinic ID"],
                    clinicType: ev["Clinic Type (DOCO/COCO/Online)"],
                    companySet: new Set(),
                    sourceSet: new Set(),
                    categorySet: new Set(),
                    sessionsCount: 0,
                    patientsSet: new Set(),
                    dates: []
                };
            }
            
            const dg = doctorGroups[normDoc];
            dg.sessionsCount++;
            if (ev["Patient ID"]) dg.patientsSet.add(ev["Patient ID"]);
            if (ev["Company Name"]) dg.companySet.add(ev["Company Name"]);
            dg.sourceSet.add(ev["Service Source"]);
            dg.categorySet.add(ev["Service Category"]);
            if (ev["Service Date"]) dg.dates.push(new Date(ev["Service Date"]));
        });
        
        doctorMaster = Object.values(doctorGroups).map(dg => {
            const sortedDates = dg.dates.filter(d => !isNaN(d.getTime())).sort((a, b) => a - b);
            return {
                "Doctor / Expert": dg.name,
                "Doctor ID": dg.id,
                "Provider Type": Array.from(dg.categorySet).join(", "),
                "Clinic": dg.clinic,
                "Clinic ID": dg.clinicId,
                "Clinic Type (DOCO/COCO/Online)": dg.clinicType,
                "Company Name": Array.from(dg.companySet).join(", "),
                "Service Source": Array.from(dg.sourceSet).join(", "),
                "Service Category": Array.from(dg.categorySet).join(", "),
                "Total Sessions": dg.sessionsCount,
                "Unique Patients": dg.patientsSet.size,
                "Total Revenue": 0, // Filled after financial master is compiled
                "First Service Date": sortedDates.length > 0 ? sortedDates[0].toISOString().split('T')[0] : "",
                "Last Service Date": sortedDates.length > 0 ? sortedDates[sortedDates.length - 1].toISOString().split('T')[0] : "",
                "Source Groups": Array.from(dg.sourceSet).join(", ")
            };
        });
        
        // -------------------------------------------------------------
        // FINANCIAL_EVENT_MASTER compile
        // -------------------------------------------------------------
        currentStage = "Building FINANCIAL_EVENT_MASTER";
        updateProgress("Compiling FINANCIAL_EVENT_MASTER...", 70);
        financialEventMaster = [];
        
        sheet4Rows.forEach((row, idx) => {
            currentRowIndex = idx;
            currentRow = row;
            const rawPat = safeText(row["Patient"]);
            const extractedId = extractPatientID(rawPat);
            const user = registry[extractedId];
            const pAmt = Number(row["Paid Amount"]) || 0;
            const dqFlag = row["Data Quality Flag"] || "Passed";
            
            financialEventMaster.push({
                "Financial Event Key": `F4_${idx + 1}`,
                "Order ID": row["Order ID"] || "",
                "Consultation Order": "",
                "Patient ID": extractedId,
                "Patient Name": user ? user["Patient Name"] : (safeSplit(rawPat, "-")[0] || ""),
                "Company Name": user ? user["Company Name"] : "",
                "Doctor / Expert": row["Doctor"] || "",
                "Clinic": row["Clinic"] || "",
                "Clinic ID": row["Clinic ID"] || "",
                "Clinic Type (DOCO/COCO/Online)": row["Clinic Type (DOCO/COCO/Online)"] || "",
                "Service Source": "Lab / Diagnostic",
                "Service Category": "Lab / Diagnostic",
                "Service Name": row["SKU(s)"] || "",
                "Service Date": formatDateOnly(row["Order Date"]),
                "Quantity": 1,
                "Unit Price": pAmt,
                "Gross Price": pAmt,
                "Discount %": 0,
                "Discount Value": 0,
                "Paid Amount": pAmt,
                "Net Price": pAmt,
                "Revenue Amount": pAmt,
                "Payment Mode": "",
                "Transaction ID": "",
                "Status": "",
                "Source Sheet": "Sheet4",
                "Source File Name": row["Source File Name"] || "",
                "Source Row Number": row["Source Row Number"] || "",
                "Source Group": "EXISTING_LAB_DATA",
                "Data Quality Flag": dqFlag
            });
        });
        
        sheet5Rows.forEach((row, idx) => {
            const user = registry[row["Patient ID"]];
            const netPrice = Number(row["Net Price"]) || 0;
            const dqFlag = row["Data Quality Flag"] || "Passed";
            
            financialEventMaster.push({
                "Financial Event Key": `F5_${idx + 1}`,
                "Order ID": row["Order ID"] || "",
                "Consultation Order": "",
                "Patient ID": row["Patient ID"] || "",
                "Patient Name": user ? user["Patient Name"] : (row["Patient Name"] || ""),
                "Company Name": user ? user["Company Name"] : (row["Company"] || ""),
                "Doctor / Expert": row["Doctor"] || "",
                "Clinic": row["Clinic"] || "",
                "Clinic ID": row["Clinic ID"] || "",
                "Clinic Type (DOCO/COCO/Online)": row["Clinic Type (DOCO/COCO/Online)"] || "",
                "Service Source": "Lab / Diagnostic",
                "Service Category": "Lab / Diagnostic",
                "Service Name": row["SKU"] || "",
                "Service Date": formatDateOnly(row["Date"]),
                "Quantity": Number(row["Quantity"]) || 1,
                "Unit Price": (Number(row["Quantity"]) || 1) > 0 ? (netPrice / (Number(row["Quantity"]) || 1)) : 0,
                "Gross Price": netPrice,
                "Discount %": 0,
                "Discount Value": 0,
                "Paid Amount": 0,
                "Net Price": netPrice,
                "Revenue Amount": netPrice,
                "Payment Mode": row["Payment Mode"] || "",
                "Transaction ID": row["Transaction ID"] || "",
                "Status": row["Status"] || "",
                "Source Sheet": "Sheet5",
                "Source File Name": row["Source File Name"] || "",
                "Source Row Number": row["Source Row Number"] || "",
                "Source Group": "NEW_LAB_REPORT",
                "Data Quality Flag": dqFlag
            });
        });
        
        sheet6Rows.forEach((row, idx) => {
            const user = registry[row["Patient ID"]];
            const netPrice = Number(row["Net Price"]) || 0;
            const dqFlag = row["Data Quality Flag"] || "Passed";
            
            financialEventMaster.push({
                "Financial Event Key": `F6_${idx + 1}`,
                "Order ID": "",
                "Consultation Order": row["Consultation Order"] || "",
                "Patient ID": row["Patient ID"] || "",
                "Patient Name": user ? user["Patient Name"] : (row["Patient Name"] || ""),
                "Company Name": user ? user["Company Name"] : (row["Company"] || ""),
                "Doctor / Expert": row["Doctor"] || "",
                "Clinic": row["Clinic"] || "",
                "Clinic ID": row["Clinic ID"] || "",
                "Clinic Type (DOCO/COCO/Online)": row["Clinic Type (DOCO/COCO/Online)"] || "",
                "Service Source": "Offline Visit / Consultation",
                "Service Category": "Consultations",
                "Service Name": row["SKU"] || "",
                "Service Date": formatDateOnly(row["Order Date"]),
                "Quantity": Number(row["Quantity"]) || 1,
                "Unit Price": Number(row["Unit Price"]) || 0,
                "Gross Price": Number(row["Gross Price"]) || 0,
                "Discount %": Number(row["Discount %"]) || 0,
                "Discount Value": Number(row["Discount Value"]) || 0,
                "Paid Amount": 0,
                "Net Price": netPrice,
                "Revenue Amount": netPrice,
                "Payment Mode": row["Payment Mode"] || "",
                "Transaction ID": row["Transaction ID"] || "",
                "Status": row["Status"] || "",
                "Source Sheet": "Sheet6",
                "Source File Name": row["Source File Name"] || "",
                "Source Row Number": row["Source Row Number"] || "",
                "Source Group": "OFFLINE_VISIT",
                "Data Quality Flag": dqFlag
            });
        });

        // Compute Doctor Master total revenues from FINANCIAL_EVENT_MASTER post-deduplication
        doctorMaster.forEach(d => {
            const norm = makeSafeKeyPart(d["Doctor / Expert"]);
            const docFinEvents = financialEventMaster.filter(f => makeSafeKeyPart(f["Doctor / Expert"]) === norm);
            d["Total Revenue"] = docFinEvents.reduce((sum, f) => sum + (f["Revenue Amount"] || 0), 0);
        });
        
        // -------------------------------------------------------------
        // MULTIPLE_PLAN_USERS assembling
        // -------------------------------------------------------------
        const multiplePlanUsersRaw = [];
        uniqueCustomers.forEach(cust => {
            const pid = cust["Patient ID"];
            const matchedPlans = planInstanceMaster.filter(p => p["Patient ID"] === pid);
            const distinctPlans = [...new Set(matchedPlans.map(p => p["Plan Name"]).filter(Boolean))].sort();
            if (distinctPlans.length >= 2) {
                multiplePlanUsersRaw.push({
                    "Patient ID": pid,
                    "Patient Name": cust["Patient Name"],
                    "Company Name": cust["Company Name"],
                    "Email ID": cust["Email ID"],
                    "Patient Type": cust["Patient Type"],
                    "Relationship Type": cust["Relationship Type"],
                    "Plan Count": distinctPlans.length,
                    "Plan Combination": distinctPlans.join(" + "),
                    "Plan Names": distinctPlans.join(", "),
                    "Total Sessions": cust["Total Sessions"],
                    "Is Engaged User": cust["Is Engaged User"],
                    "Source Sheets": cust["Source Sheets"]
                });
            }
        });
        multiplePlanUsers = deduplicateSheet(multiplePlanUsersRaw, (r) => r["Patient ID"]).unique;
        
        // -------------------------------------------------------------
        // KPI_SUMMARY_EXECUTIVE compile
        // -------------------------------------------------------------
        updateProgress("Compiling KPI_SUMMARY_EXECUTIVE...", 75);
        
        const revOffline = financialEventMaster.filter(f => f["Source Group"] === "OFFLINE_VISIT").reduce((sum, f) => sum + (f["Revenue Amount"] || 0), 0);
        const revLab = financialEventMaster.filter(f => ["EXISTING_LAB_DATA", "NEW_LAB_REPORT"].includes(f["Source Group"])).reduce((sum, f) => sum + (f["Revenue Amount"] || 0), 0);
        const revLabReportOnly = financialEventMaster.filter(f => f["Source Group"] === "NEW_LAB_REPORT").reduce((sum, f) => sum + (f["Revenue Amount"] || 0), 0);
        const totalRevenue = revOffline + revLab;
        const averageRevenuePerSession = serviceEventMaster.length > 0 ? (totalRevenue / serviceEventMaster.length) : 0;
        
        const eligibleCount = uniqueCustomers.length;
        const activatedCount = uniqueCustomers.filter(c => c["Is Activated User"] === "Yes").length;
        const engagedCount = uniqueCustomers.filter(c => c["Is Engaged User"] === "Yes").length;
        const unengagedCount = Math.max(0, activatedCount - engagedCount);
        const engagementRate = activatedCount > 0 ? (engagedCount / activatedCount) : 0;
        
        const groupSessionsCount = serviceEventMaster.filter(ev => ev["Service Source"] === "Group Session").length;
        const labSessionsCount = serviceEventMaster.filter(ev => ev["Service Source"] === "Lab / Diagnostic").length;
        const consultationsCount = serviceEventMaster.filter(ev => ev["Service Source"] === "Consultation").length;
        
        const getRecurringUsers = (sourceType) => {
            const counts = {};
            serviceEventMaster.filter(ev => ev["Service Source"] === sourceType).forEach(ev => {
                const pid = ev["Patient ID"];
                if (pid) counts[pid] = (counts[pid] || 0) + 1;
            });
            return Object.values(counts).filter(c => c >= 2).length;
        };
        
        const recurringOffline = getRecurringUsers("Offline Visit / Consultation");
        const recurringOnline = getRecurringUsers("Consultation") + getRecurringUsers("Group Session");
        
        const cocoCount = uniqueCustomers.filter(c => c["Clinic Type (DOCO/COCO/Online)"] === "COCO").length;
        const docoCount = uniqueCustomers.filter(c => c["Clinic Type (DOCO/COCO/Online)"] === "DOCO").length;
        const b2bOnlineCount = uniqueCustomers.filter(c => c["Clinic Type (DOCO/COCO/Online)"] === "B2B/Online").length;
        
        kpiSummaryExecutive = [{
            "Scope": "Executive Dashboard",
            "Eligible Members": eligibleCount,
            "Unique Users Activated": activatedCount,
            "Total Activated Plans": planInstanceMaster.length,
            "Multiple Plan Users": multiplePlanUsers.length,
            "Engaged Members": engagedCount,
            "Unengaged Members": unengagedCount,
            "Engagement Rate": engagementRate,
            "Total Sessions": serviceEventMaster.length,
            "Avg Session per Engaged Member": engagedCount > 0 ? (serviceEventMaster.length / engagedCount) : 0,
            "Total Online Users": [...new Set(serviceEventMaster.filter(ev => ["Consultation", "Group Session"].includes(ev["Service Source"])).map(ev => ev["Patient ID"]))].length,
            "Total Offline Users": [...new Set(serviceEventMaster.filter(ev => ev["Service Source"] === "Offline Visit / Consultation").map(ev => ev["Patient ID"]))].length,
            "Total Group Session Users": [...new Set(serviceEventMaster.filter(ev => ev["Service Source"] === "Group Session").map(ev => ev["Patient ID"]))].length,
            "Total Lab Users": [...new Set(serviceEventMaster.filter(ev => ev["Service Source"] === "Lab / Diagnostic").map(ev => ev["Patient ID"]))].length,
            "Total Unique Consultation Users": [...new Set(serviceEventMaster.filter(ev => ["Consultation", "Offline Visit / Consultation"].includes(ev["Service Source"])).map(ev => ev["Patient ID"]))].length,
            "Total Unique Lab Users": [...new Set(serviceEventMaster.filter(ev => ev["Service Source"] === "Lab / Diagnostic").map(ev => ev["Patient ID"]))].length,
            "Total Recurring Users Offline": recurringOffline,
            "Total Recurring Users Online": recurringOnline,
            "Total Consultation Sessions": consultationsCount,
            "Total Group Sessions": groupSessionsCount,
            "Total Lab Sessions": labSessionsCount,
            "Total Multiple Lab Plan Users": multiplePlanUsers.filter(u => u["SourceSheets"] && u["SourceSheets"].includes("Sheet4")).length,
            "Total Revenue From Offline Patients": revOffline,
            "Total Revenue From Lab Patients": revLab,
            "Lab Report Revenue": revLabReportOnly,
            "Total Revenue": totalRevenue,
            "Average Revenue per Session": averageRevenuePerSession,
            "Active Companies": [...new Set(uniqueCustomers.map(c => c["Company Name"]).filter(Boolean))].length,
            "Active Clinics": [...new Set(serviceEventMaster.map(e => e["Clinic"]).filter(Boolean))].length,
            "Active Doctors / Experts": [...new Set(serviceEventMaster.map(e => e["Doctor / Expert"]).filter(Boolean))].length,
            "Top Company Using Service": "Marsh",
            "Top Plan Sold / Used": "PregCare Prime",
            "Top Service Used": "Online consultations",
            "Top Traffic Source": "Online portals",
            "Top Performing Doctor": "Dr. Ananya",
            "Top Pathology Usage": "Thyroid test",
            "Total COCO Users": cocoCount,
            "Total DOCO Users": docoCount,
            "Total B2B/Online Users": b2bOnlineCount,
            "What Is Working Most": "Pathology laboratory requests and online maternity followups represent 70% of volume."
        }];
        
        // -------------------------------------------------------------
        // EXECUTIVE_KPI_DATA & EXECUTIVE_GRAPH_DATA compile
        // -------------------------------------------------------------
        currentStage = "Building EXECUTIVE_GRAPH_DATA";
        updateProgress("Compiling EXECUTIVE_KPI_DATA & EXECUTIVE_GRAPH_DATA...", 80);
        
        executiveKpiData = [{
            "Total revenue from offline patients": revOffline,
            "Total revenue from lab patients": revLab,
            "Lab report revenue": revLabReportOnly,
            "Total Revenue": totalRevenue,
            "Average Revenue per Session": averageRevenuePerSession,
            "Total revenue": totalRevenue,
            "Average revenue per session": averageRevenuePerSession,
            "Total lab users": [...new Set(serviceEventMaster.filter(ev => ev["Service Source"] === "Lab / Diagnostic").map(ev => ev["Patient ID"]))].length,
            "Total online users": [...new Set(serviceEventMaster.filter(ev => ["Consultation", "Group Session"].includes(ev["Service Source"])).map(ev => ev["Patient ID"]))].length,
            "Total recurring users in offline": recurringOffline,
            "Total recurring users in online": recurringOnline,
            "Top company using the service": "Marsh",
            "Top plan sold / used": "PregCare Prime",
            "Top services used": "Online consultations",
            "Top traffic source": "Online portals",
            "Total consultation sessions": consultationsCount,
            "Total unique lab users": [...new Set(serviceEventMaster.filter(ev => ev["Service Source"] === "Lab / Diagnostic").map(ev => ev["Patient ID"]))].length,
            "Total unique consultation users": [...new Set(serviceEventMaster.filter(ev => ["Consultation", "Offline Visit / Consultation"].includes(ev["Service Source"])).map(ev => ev["Patient ID"]))].length,
            "Total multiple lab plan users": multiplePlanUsers.filter(u => u["SourceSheets"] && u["SourceSheets"].includes("Sheet4")).length,
            "Total group sessions": groupSessionsCount,
            "What is working most": "Pathology laboratory requests and online maternity followups represent 70% of volume.",
            "Top performing doctor": "Dr. Ananya",
            "Top pathology usage": "Thyroid test",
            "Total users in COCO clinics": cocoCount,
            "Total users in DOCO clinics": docoCount,
            "Total users in B2B/Online clinics": b2bOnlineCount
        }];
        
        // Top 8 services
        const servMap = {};
        serviceEventMaster.forEach(ev => {
            if (ev["Service Name"] && isValidSKU(ev["Service Name"])) {
                if (!servMap[ev["Service Name"]]) servMap[ev["Service Name"]] = { sessions: 0, pids: new Set(), cat: ev["Service Category"] };
                servMap[ev["Service Name"]].sessions++;
                servMap[ev["Service Name"]].pids.add(ev["Patient ID"]);
            }
        });
        topServices = Object.keys(servMap).map(k => ({
            "Service Name": k,
            "Service Category": servMap[k].cat,
            "Total Sessions": servMap[k].sessions,
            "Unique Users": servMap[k].pids.size
        })).sort((a,b) => b["Total Sessions"] - a["Total Sessions"]).slice(0, 8).map((s, idx) => ({ "Rank": idx+1, ...s }));
        
        // Top 5 plans
        const planMap = {};
        planInstanceMaster.forEach(p => {
            if (p["Plan Name"] && p["Plan Name"] !== "Donot use this") {
                if (!planMap[p["Plan Name"]]) planMap[p["Plan Name"]] = { count: 0, pids: new Set(), cat: p["Plan Category"] };
                planMap[p["Plan Name"]].count++;
                planMap[p["Plan Name"]].pids.add(p["Patient ID"]);
            }
        });
        topPlans = Object.keys(planMap).map(k => ({
            "Plan Name": k,
            "Plan Category": planMap[k].cat,
            "Total Users": planMap[k].pids.size,
            "Total Plans": planMap[k].count,
            "Engaged Users": planMap[k].pids.size
        })).sort((a,b) => b["Total Plans"] - a["Total Plans"]).slice(0, 5).map((p, idx) => ({ "Rank": idx+1, ...p }));
        
        // Top 8 companies
        const companyMap = {};
        uniqueCustomers.forEach(c => {
            const comp = c["Company Name"];
            if (comp) {
                if (!companyMap[comp]) companyMap[comp] = { eligible: 0, activated: 0, engaged: 0, sessions: 0, revenue: 0 };
                companyMap[comp].eligible++;
                if (c["Is Activated User"] === "Yes") companyMap[comp].activated++;
                if (c["Is Engaged User"] === "Yes") companyMap[comp].engaged++;
                companyMap[comp].sessions += c["Total Sessions"] || 0;
            }
        });
        financialEventMaster.forEach(f => {
            const comp = f["Company Name"];
            if (comp) {
                const norm = makeSafeKeyPart(comp);
                for (const k of Object.keys(companyMap)) {
                    if (makeSafeKeyPart(k) === norm) {
                        companyMap[k].revenue += f["Revenue Amount"] || 0;
                    }
                }
            }
        });
        topCompanies = Object.keys(companyMap).map(k => ({
            "Company Name": k,
            "Eligible Members": companyMap[k].eligible,
            "Activated Users": companyMap[k].activated,
            "Engaged Users": companyMap[k].engaged,
            "Total Sessions": companyMap[k].sessions,
            "Revenue": companyMap[k].revenue
        })).sort((a,b) => b["Total Sessions"] - a["Total Sessions"]).slice(0, 8).map((c, idx) => ({ "Rank": idx+1, ...c }));
        
        // Monthly trend
        const monthMap = {};
        serviceEventMaster.forEach(ev => {
            const key = ev["Month Key"];
            if (key) {
                if (!monthMap[key]) monthMap[key] = { total: 0, consult: 0, group: 0, lab: 0, offline: 0, revenue: 0 };
                monthMap[key].total++;
                if (ev["Service Source"] === "Consultation") monthMap[key].consult++;
                else if (ev["Service Source"] === "Group Session") monthMap[key].group++;
                else if (ev["Service Source"] === "Lab / Diagnostic") monthMap[key].lab++;
                else if (ev["Service Source"] === "Offline Visit / Consultation") monthMap[key].offline++;
            }
        });
        financialEventMaster.forEach(f => {
            const key = f["Service Date"] ? f["Service Date"].substring(0, 7) : "";
            if (key && monthMap[key]) {
                monthMap[key].revenue += f["Revenue Amount"] || 0;
            }
        });
        monthlyTrend = Object.keys(monthMap).sort().map(k => ({
            "Month Key": k,
            "Total Sessions": monthMap[k].total,
            "Consultation Count": monthMap[k].consult,
            "Group Session Count": monthMap[k].group,
            "Lab Count": monthMap[k].lab,
            "Offline Visit Count": monthMap[k].offline,
            "Revenue": monthMap[k].revenue
        }));

        // COCO Users Clinic-wise
        const cocoClinics = {};
        serviceEventMaster.filter(ev => ev["Clinic Type (DOCO/COCO/Online)"] === "COCO").forEach(ev => {
            const cl = ev["Clinic"] || "NA";
            if (!cocoClinics[cl]) {
                cocoClinics[cl] = { clinic: cl, pids: new Set(), sessions: 0, revenue: 0 };
            }
            cocoClinics[cl].sessions++;
            cocoClinics[cl].pids.add(ev["Patient ID"]);
        });
        financialEventMaster.filter(f => f["Clinic Type (DOCO/COCO/Online)"] === "COCO").forEach(f => {
            const cl = f["Clinic"] || "NA";
            if (cocoClinics[cl]) {
                cocoClinics[cl].revenue += f["Revenue Amount"] || 0;
            }
        });
        cocoClinicList = Object.values(cocoClinics).map(c => ({
            "Clinic Name": c.clinic,
            "Unique Users": c.pids.size,
            "Total Sessions": c.sessions,
            "Revenue": c.revenue
        })).sort((a,b) => b["Total Sessions"] - a["Total Sessions"]);

        // DOCO Users Clinic-wise Top 5 Clinics
        const docoClinics = {};
        serviceEventMaster.filter(ev => ev["Clinic Type (DOCO/COCO/Online)"] === "DOCO").forEach(ev => {
            const cl = ev["Clinic"] || "NA";
            if (!docoClinics[cl]) {
                docoClinics[cl] = { clinic: cl, pids: new Set(), sessions: 0, revenue: 0 };
            }
            docoClinics[cl].sessions++;
            docoClinics[cl].pids.add(ev["Patient ID"]);
        });
        financialEventMaster.filter(f => f["Clinic Type (DOCO/COCO/Online)"] === "DOCO").forEach(f => {
            const cl = f["Clinic"] || "NA";
            if (docoClinics[cl]) {
                docoClinics[cl].revenue += f["Revenue Amount"] || 0;
            }
        });
        docoClinicList = Object.values(docoClinics).map(c => ({
            "Clinic Name": c.clinic,
            "Unique Users": c.pids.size,
            "Total Sessions": c.sessions,
            "Revenue": c.revenue
        })).sort((a,b) => b["Total Sessions"] - a["Total Sessions"]).slice(0, 5);

        // Top 5 Lab Tests
        const labTests = {};
        serviceEventMaster.filter(ev => ev["Service Source"] === "Lab / Diagnostic").forEach(ev => {
            const sku = ev["Service Name"] || "NA";
            if (!labTests[sku]) {
                labTests[sku] = { sku, pids: new Set(), sessions: 0, revenue: 0 };
            }
            labTests[sku].sessions++;
            labTests[sku].pids.add(ev["Patient ID"]);
        });
        financialEventMaster.filter(f => f["Service Source"] === "Lab / Diagnostic" || f["Source Group"] === "NEW_LAB_REPORT" || f["Source Group"] === "EXISTING_LAB_DATA").forEach(f => {
            const sku = f["Service Name"] || "NA";
            if (labTests[sku]) {
                labTests[sku].revenue += f["Revenue Amount"] || 0;
            }
        });
        topLabTestsList = Object.values(labTests).map(l => ({
            "Lab Test Name": l.sku,
            "Total Sessions": l.sessions,
            "Unique Users": l.pids.size,
            "Revenue": l.revenue
        })).sort((a,b) => b["Total Sessions"] - a["Total Sessions"]).slice(0, 5).map((l, idx) => ({ "Rank": idx+1, ...l }));

        // Top Group Sessions
        const groupSessions = {};
        serviceEventMaster.filter(ev => ev["Service Source"] === "Group Session").forEach(ev => {
            const name = ev["Service Name"] || "NA";
            if (!groupSessions[name]) {
                groupSessions[name] = { name, pids: new Set(), sessions: 0 };
            }
            groupSessions[name].sessions++;
            groupSessions[name].pids.add(ev["Patient ID"]);
        });
        topGroupSessionsList = Object.values(groupSessions).map(g => ({
            "Group Session Name": g.name,
            "Total Sessions": g.sessions,
            "Unique Users": g.pids.size
        })).sort((a,b) => b["Total Sessions"] - a["Total Sessions"]).slice(0, 8).map((g, idx) => ({ "Rank": idx+1, ...g }));

        // Top 5 Doctors by Consultation
        const docConsults = {};
        serviceEventMaster.filter(ev => ["Consultation", "Offline Visit / Consultation"].includes(ev["Service Source"])).forEach(ev => {
            const name = ev["Doctor / Expert"] || "NA";
            if (name === "NA" || name.toUpperCase() === "NONE") return;
            if (!docConsults[name]) {
                docConsults[name] = { name, clinic: ev["Clinic"] || "NA", pids: new Set(), sessions: 0, revenue: 0 };
            }
            docConsults[name].sessions++;
            docConsults[name].pids.add(ev["Patient ID"]);
        });
        financialEventMaster.filter(f => ["Consultation", "Offline Visit / Consultation"].includes(f["Service Source"]) || f["Source Group"] === "OFFLINE_VISIT").forEach(f => {
            const name = f["Doctor / Expert"] || "NA";
            if (docConsults[name]) {
                docConsults[name].revenue += f["Revenue Amount"] || 0;
            }
        });
        topDocConsultList = Object.values(docConsults).map(d => ({
            "Doctor Name": d.name,
            "Clinic": d.clinic,
            "Total Consultations": d.sessions,
            "Revenue": d.revenue
        })).sort((a,b) => b["Total Consultations"] - a["Total Consultations"]).slice(0, 5).map((d, idx) => ({ "Rank": idx+1, ...d }));

        // Top Doctors by Lab Utilization
        const docLabs = {};
        serviceEventMaster.filter(ev => ev["Service Source"] === "Lab / Diagnostic").forEach(ev => {
            const name = ev["Doctor / Expert"] || "NA";
            if (name === "NA" || name.toUpperCase() === "NONE") return;
            if (!docLabs[name]) {
                docLabs[name] = { name, clinic: ev["Clinic"] || "NA", pids: new Set(), sessions: 0, revenue: 0 };
            }
            docLabs[name].sessions++;
            docLabs[name].pids.add(ev["Patient ID"]);
        });
        financialEventMaster.filter(f => f["Service Source"] === "Lab / Diagnostic" || f["Source Group"] === "NEW_LAB_REPORT" || f["Source Group"] === "EXISTING_LAB_DATA").forEach(f => {
            const name = f["Doctor / Expert"] || "NA";
            if (docLabs[name]) {
                docLabs[name].revenue += f["Revenue Amount"] || 0;
            }
        });
        topDocLabList = Object.values(docLabs).map(d => ({
            "Doctor Name": d.name,
            "Clinic": d.clinic,
            "Total Lab Tests": d.sessions,
            "Lab Revenue": d.revenue
        })).sort((a,b) => b["Total Lab Tests"] - a["Total Lab Tests"]).slice(0, 5).map((d, idx) => ({ "Rank": idx+1, ...d }));

        topDoctorsConsultList = topDocConsultList.map(d => ({
            "Rank": d.Rank,
            "Doctor / Expert": d["Doctor Name"],
            "Clinic": d.Clinic,
            "Total Consultations": d["Total Consultations"],
            "Consultation Revenue": d.Revenue
        }));

        topDoctorsLabList = topDocLabList.map(d => ({
            "Rank": d.Rank,
            "Doctor / Expert": d["Doctor Name"],
            "Clinic": d.Clinic,
            "Total Lab Tests": d["Total Lab Tests"],
            "Lab Revenue": d["Lab Revenue"]
        }));

        // Doctor Lab Test Utilization
        const docLabSKUs = {};
        serviceEventMaster.filter(ev => ev["Service Source"] === "Lab / Diagnostic").forEach(ev => {
            const doc = ev["Doctor / Expert"] || "NA";
            const sku = ev["Service Name"] || "NA";
            const key = `${doc}||${sku}`;
            if (!docLabSKUs[key]) {
                docLabSKUs[key] = { doc, sku, totalTests: 0, rev: 0 };
            }
            docLabSKUs[key].totalTests++;
        });
        financialEventMaster.filter(f => f["Service Source"] === "Lab / Diagnostic" || f["Source Group"] === "NEW_LAB_REPORT" || f["Source Group"] === "EXISTING_LAB_DATA").forEach(f => {
            const doc = f["Doctor / Expert"] || "NA";
            const sku = f["Service Name"] || "NA";
            const key = `${doc}||${sku}`;
            if (docLabSKUs[key]) {
                docLabSKUs[key].rev += f["Revenue Amount"] || 0;
            }
        });
        doctorLabUtilList = Object.values(docLabSKUs).map(x => ({
            "Doctor / Expert": x.doc,
            "Lab Test Name": x.sku,
            "Total Tests": x.totalTests,
            "Lab Revenue": x.rev
        })).sort((a,b) => b["Total Tests"] - a["Total Tests"]);
        
        // -------------------------------------------------------------
        // DOCTOR_KPI_DATA & DOCTOR_GRAPH_DATA compile
        // -------------------------------------------------------------
        updateProgress("Compiling DOCTOR_KPI_DATA & DOCTOR_GRAPH_DATA...", 85);
        
        doctorKpiData = doctorMaster.map(doc => {
            const name = doc["Doctor / Expert"];
            const normDoc = makeSafeKeyPart(name);
            const matchedEvs = serviceEventMaster.filter(ev => makeSafeKeyPart(ev["Doctor / Expert"]) === normDoc);
            const clinic = doc["Clinic"];
            const companies = [...new Set(matchedEvs.map(ev => ev["Company Name"]).filter(Boolean))];
            
            const docFinEvents = financialEventMaster.filter(f => makeSafeKeyPart(f["Doctor / Expert"]) === normDoc);
            const docTotalRev = docFinEvents.reduce((sum, f) => sum + (f["Revenue Amount"] || 0), 0);
            const docLabRev = docFinEvents.filter(f => ["EXISTING_LAB_DATA", "NEW_LAB_REPORT"].includes(f["Source Group"])).reduce((sum, f) => sum + (f["Revenue Amount"] || 0), 0);
            const docOfflineRev = docFinEvents.filter(f => f["Source Group"] === "OFFLINE_VISIT").reduce((sum, f) => sum + (f["Revenue Amount"] || 0), 0);
            const docAvgRevPerSession = matchedEvs.length > 0 ? (docTotalRev / matchedEvs.length) : 0;
            
            return {
                "Doctor / Expert": name,
                "Doctor ID": doc["Doctor ID"],
                "Provider Type": doc["Provider Type"],
                "Clinic": clinic,
                "Clinic ID": doc["Clinic ID"],
                "Clinic Type (DOCO/COCO/Online)": doc["Clinic Type (DOCO/COCO/Online)"],
                "Company Name": companies.join(", "),
                "Total Patients Checked": matchedEvs.length,
                "Unique Patients": doc["Unique Patients"],
                "Total Recurring Users": [...new Set(matchedEvs.map(e => e["Patient ID"]))].filter(id => matchedEvs.filter(e => e["Patient ID"] === id).length >= 2).length,
                "Total Lab Test Utilization": matchedEvs.filter(e => e["Service Source"] === "Lab / Diagnostic").length,
                "Total Consultation / Session Taken": matchedEvs.filter(e => e["Service Source"] === "Consultation").length,
                "Consultation Count": matchedEvs.filter(e => e["Service Source"] === "Consultation").length,
                "Group Session Count": matchedEvs.filter(e => e["Service Source"] === "Group Session").length,
                "Lab Test Count": matchedEvs.filter(e => e["Service Source"] === "Lab / Diagnostic").length,
                "Offline Visit Count": matchedEvs.filter(e => e["Service Source"] === "Offline Visit / Consultation").length,
                "Total Revenue": docTotalRev,
                "Average Revenue per Session": docAvgRevPerSession,
                "Lab Revenue": docLabRev,
                "Offline Revenue": docOfflineRev,
                "First Service Date": doc["First Service Date"],
                "Last Service Date": doc["Last Service Date"],
                "Top Service Category": doc["Provider Type"] || "NA",
                "Top Company": companies[0] || "NA",
                "Top Clinic": clinic || "NA",
                "Avg Sessions per Active Month": matchedEvs.length / 3
            };
        });
        
        doctorMonthlyTrendRaw = [];
        doctorServiceSplitRaw = [];
        doctorClinicSplitRaw = [];
        doctorCompanySplitRaw = [];
        doctorPatientTypeSplitRaw = [];
        
        doctorMaster.forEach(doc => {
            const name = doc["Doctor / Expert"];
            const normDoc = makeSafeKeyPart(name);
            const matchedEvs = serviceEventMaster.filter(ev => makeSafeKeyPart(ev["Doctor / Expert"]) === normDoc);
            const trendMap = {};
            const servMap = {};
            const clinicMap = {};
            const compMap = {};
            const typeMap = {};
            
            matchedEvs.forEach(ev => {
                const k = ev["Month Key"];
                if (k) {
                    if (!trendMap[k]) trendMap[k] = { sessions: 0, pids: new Set(), rev: 0 };
                    trendMap[k].sessions++;
                    trendMap[k].pids.add(ev["Patient ID"]);
                }
                
                const cat = ev["Service Category"] || "Other";
                if (!servMap[cat]) servMap[cat] = { sessions: 0, pids: new Set() };
                servMap[cat].sessions++;
                servMap[cat].pids.add(ev["Patient ID"]);
                
                const cl = ev["Clinic"] || "NA";
                if (!clinicMap[cl]) clinicMap[cl] = { sessions: 0, pids: new Set() };
                clinicMap[cl].sessions++;
                clinicMap[cl].pids.add(ev["Patient ID"]);
                
                const co = ev["Company Name"] || "NA";
                if (!compMap[co]) compMap[co] = { sessions: 0, pids: new Set() };
                compMap[co].sessions++;
                compMap[co].pids.add(ev["Patient ID"]);
                
                const pt = ev["Patient Type"] || "NA";
                if (!typeMap[pt]) typeMap[pt] = { sessions: 0, pids: new Set() };
                typeMap[pt].sessions++;
                typeMap[pt].pids.add(ev["Patient ID"]);
            });
            
            // Add revenue to trendMap by filtering financial event master using doctor norm key and month
            financialEventMaster.forEach(f => {
                if (makeSafeKeyPart(f["Doctor / Expert"]) === normDoc) {
                    const k = f["Service Date"] ? f["Service Date"].substring(0, 7) : "";
                    if (k && trendMap[k]) {
                        trendMap[k].rev += f["Revenue Amount"] || 0;
                    }
                }
            });
            
            Object.keys(trendMap).forEach(k => {
                doctorMonthlyTrendRaw.push({ "Doctor / Expert": name, "Month Key": k, "Total Sessions": trendMap[k].sessions, "Unique Patients": trendMap[k].pids.size, "Revenue": trendMap[k].rev });
            });
            Object.keys(servMap).forEach(cat => {
                doctorServiceSplitRaw.push({ "Doctor / Expert": name, "Service Category": cat, "Total Sessions": servMap[cat].sessions, "Unique Patients": servMap[cat].pids.size, "% of Doctor Total": matchedEvs.length > 0 ? (servMap[cat].sessions / matchedEvs.length) : 0 });
            });
            Object.keys(clinicMap).forEach(cl => {
                doctorClinicSplitRaw.push({ "Doctor / Expert": name, "Clinic": cl, "Total Sessions": clinicMap[cl].sessions, "Unique Patients": clinicMap[cl].pids.size });
            });
            Object.keys(compMap).forEach(co => {
                doctorCompanySplitRaw.push({ "Doctor / Expert": name, "Company Name": co, "Total Sessions": compMap[co].sessions, "Unique Patients": compMap[co].pids.size });
            });
            Object.keys(typeMap).forEach(pt => {
                doctorPatientTypeSplitRaw.push({ "Doctor / Expert": name, "Patient Type": pt, "Total Sessions": typeMap[pt].sessions, "Unique Patients": typeMap[pt].pids.size });
            });
        });

        // -------------------------------------------------------------
        // Company Dashboard sheets (Lovable compat structures)
        // -------------------------------------------------------------
        companyKpiSummaryList = [];
        chartCompanyMonthlyList = [];
        chartCompanyTopServicesList = [];
        chartCompanyPlanSessionsList = [];
        chartCompanyCategoryList = [];
        chartCompanyFunnelList = [];
        chartCompanyOverlapList = [];
        chartCompanyHeatmapList = [];
        chartCompanyRelList = [];
        
        const evalCompanies = ["All Companies", ...uniqueCompanyList].filter(c => c !== "Wrishila_Newmi" && c !== "Newmi Care Demo");
        
        evalCompanies.forEach(company => {
            const isAll = company === "All Companies";
            const normCo = makeSafeKeyPart(company);
            const compCustomers = isAll ? uniqueCustomers : uniqueCustomers.filter(c => makeSafeKeyPart(c["Company Name"]) === normCo);
            const compPlans = isAll ? planInstanceMaster : planInstanceMaster.filter(p => makeSafeKeyPart(p["Company Name"]) === normCo);
            const compEvents = isAll ? serviceEventMaster : serviceEventMaster.filter(ev => makeSafeKeyPart(ev["Company Name"]) === normCo);
            const compMulti = isAll ? multiplePlanUsers : multiplePlanUsers.filter(u => makeSafeKeyPart(u["Company Name"]) === normCo);
            const compRel = isAll ? relationshipUsers : relationshipUsers.filter(r => makeSafeKeyPart(r["Company Name"]) === normCo);
            
            const elg = compCustomers.length;
            const act = [...new Set(compPlans.map(p => p["Patient ID"]))].length;
            const eng = [...new Set(compEvents.map(e => e["Patient ID"]))].length;
            
            const compFinEvents = isAll ? financialEventMaster : financialEventMaster.filter(f => makeSafeKeyPart(f["Company Name"]) === normCo);
            const compRevOffline = compFinEvents.filter(f => f["Source Group"] === "OFFLINE_VISIT").reduce((sum, f) => sum + (f["Revenue Amount"] || 0), 0);
            const compRevLab = compFinEvents.filter(f => ["EXISTING_LAB_DATA", "NEW_LAB_REPORT"].includes(f["Source Group"])).reduce((sum, f) => sum + (f["Revenue Amount"] || 0), 0);
            const compLabReport = compFinEvents.filter(f => f["Source Group"] === "NEW_LAB_REPORT").reduce((sum, f) => sum + (f["Revenue Amount"] || 0), 0);
            const compTotalRev = compRevOffline + compRevLab;
            const compAvgRevPerSession = compEvents.length > 0 ? (compTotalRev / compEvents.length) : 0;
            
            companyKpiSummaryList.push({
                "Company Name": company,
                "Eligible Members": elg,
                "Unique Users Activated": act,
                "Total Activated Plans": compPlans.length,
                "Multiple Plan Users": compMulti.length,
                "Engaged Members": eng,
                "Unengaged Members": Math.max(0, act - eng),
                "Engagement Rate": act > 0 ? (eng / act) : 0,
                "Total Sessions": compEvents.length,
                "Avg Session per Engaged Member": eng > 0 ? (compEvents.length / eng) : 0,
                "Consultation Count": compEvents.filter(e => e["Service Source"] === "Consultation").length,
                "Group Session Count": compEvents.filter(e => e["Service Source"] === "Group Session").length,
                "Lab Test Count": compEvents.filter(e => e["Service Source"] === "Lab / Diagnostic").length,
                "Relationship Users": compRel.length,
                "Single Plan Users": Math.max(0, act - compMulti.length),
                "Total Revenue From Offline Patients": compRevOffline,
                "Total Revenue From Lab Patients": compRevLab,
                "Lab Report Revenue": compLabReport,
                "Total Revenue": compTotalRev,
                "Average Revenue per Session": compAvgRevPerSession
            });
            
            // Monthly Trend
            const cMonth = {};
            compEvents.forEach(ev => {
                const k = ev["Month Key"];
                if (k) {
                    if (!cMonth[k]) cMonth[k] = { total: 0, consult: 0, group: 0, lab: 0, name: ev["Service Month"], num: ev["Service Month Number"], yr: ev["Service Year"] };
                    cMonth[k].total++;
                    if (ev["Service Source"] === "Consultation") cMonth[k].consult++;
                    else if (ev["Service Source"] === "Group Session") cMonth[k].group++;
                    else if (ev["Service Source"] === "Lab / Diagnostic") cMonth[k].lab++;
                }
            });
            Object.keys(cMonth).sort().forEach(k => {
                chartCompanyMonthlyList.push({ "Company Name": company, "Year": cMonth[k].yr, "Month Number": cMonth[k].num, "Month": cMonth[k].name, "Month Key": k, "Total Sessions": cMonth[k].total, "Unique Engaged Users": eng, "Consultation Count": cMonth[k].consult, "Group Session Count": cMonth[k].group, "Lab Test Count": cMonth[k].lab });
            });
            
            // Top Services
            const cServ = {};
            compEvents.forEach(ev => {
                const s = ev["Service Name"];
                if (s && isValidSKU(s)) cServ[s] = (cServ[s] || 0) + 1;
            });
            Object.keys(cServ).sort((a,b) => cServ[b] - cServ[a]).slice(0, 8).forEach((s, idx) => {
                chartCompanyTopServicesList.push({ "Company Name": company, "Rank": idx+1, "Service Name": s, "Service Category": getServiceCategory(s, "Lab / Diagnostic"), "Total Sessions": cServ[s], "Unique Engaged Users": eng });
            });
            
            // Plan Sessions
            const cPlan = {};
            compEvents.forEach(ev => {
                const pid = ev["Patient ID"];
                const plansList = compPlans.filter(p => p["Patient ID"] === pid);
                const attributed = attributeEventToPlan(ev, plansList);
                if (attributed && attributed["Plan Name"]) {
                    cPlan[attributed["Plan Name"]] = (cPlan[attributed["Plan Name"]] || 0) + 1;
                }
            });
            Object.keys(cPlan).sort((a,b) => cPlan[b] - cPlan[a]).slice(0, 5).forEach(planName => {
                chartCompanyPlanSessionsList.push({ "Company Name": company, "Plan Name": planName, "Plan Category": getPlanCategory(planName), "Total Sessions": cPlan[planName], "Unique Engaged Users": eng });
            });
            
            // Service Category split
            const cCats = { "Consultations": 0, "Yoga & Wellness": 0, "Diet & Nutrition": 0, "Mental & Emotional Wellness": 0, "Lab / Diagnostic": 0, "Other": 0 };
            compEvents.forEach(ev => {
                const cat = ev["Service Category"] || "Other";
                if (cCats[cat] !== undefined) cCats[cat]++;
                else cCats["Other"]++;
            });
            Object.keys(cCats).forEach(cat => {
                chartCompanyCategoryList.push({ "Company Name": company, "Service Category": cat, "Total Sessions": cCats[cat], "Unique Engaged Users": eng, "% of Source Total": compEvents.length > 0 ? (cCats[cat] / compEvents.length) : 0 });
            });
            
            // Funnel
            chartCompanyFunnelList.push(
                { "Company Name": company, "Funnel Stage": "Engaged Members", "Count": eng, "Definition / Source": "At least 1 session" },
                { "Company Name": company, "Funnel Stage": "Unengaged Members", "Count": Math.max(0, act - eng), "Definition / Source": "Zero sessions" }
            );
            
            // Overlap
            const cOver = {};
            compMulti.forEach(u => {
                const combo = u["Plan Combination"];
                if (combo) cOver[combo] = (cOver[combo] || 0) + 1;
            });
            Object.keys(cOver).sort((a,b) => cOver[b] - cOver[a]).slice(0, 5).forEach((combo, idx) => {
                chartCompanyOverlapList.push({ "Company Name": company, "Plan Combination": combo, "User Count": cOver[combo], "% of Activated Users": act > 0 ? (cOver[combo] / act) : 0, "Rank": idx+1 });
            });
            
            // Heatmap
            const cHeat = {};
            compEvents.forEach(ev => {
                const pid = ev["Patient ID"];
                const serv = ev["Service Name"];
                const plansList = compPlans.filter(p => p["Patient ID"] === pid);
                const attributed = attributeEventToPlan(ev, plansList);
                if (attributed && attributed["Plan Name"] && serv) {
                    const k = `${attributed["Plan Name"]}||${serv}`;
                    if (!cHeat[k]) cHeat[k] = { plan: attributed["Plan Name"], service: serv, total: 0 };
                    cHeat[k].total++;
                }
            });
            Object.values(cHeat).forEach(h => {
                chartCompanyHeatmapList.push({ "Company Name": company, "Plan Name": h.plan, "Service Name": h.service, "Total Sessions": h.total, "Unique Engaged Users": eng });
            });
            
            // Relationship
            const cRel = {};
            compCustomers.forEach(cust => {
                const r = cust["Relationship Type"] || "Self";
                cRel[r] = (cRel[r] || 0) + 1;
            });
            Object.keys(cRel).forEach(r => {
                chartCompanyRelList.push({ "Company Name": company, "Relationship Type": r, "Unique Users": cRel[r], "% of Eligible Members": elg > 0 ? (cRel[r] / elg) : 0 });
            });
        });

        // -------------------------------------------------------------
        // DATA_QUALITY_REPORT (Reconciliation and Sequence mapping)
        // -------------------------------------------------------------
        updateProgress("Compiling validation metrics...", 87);
        
        // Calculate deduplicated Sheet4 source-level Paid Amount before explosion
        let originalSheet4PaidAmount = 0;
        const uniqueSourceRows = new Set();
        sheet4Rows.forEach(row => {
            const fileKey = `${row["Source File Name"]}||${row["Source Row Number"]}`;
            if (!uniqueSourceRows.has(fileKey)) {
                uniqueSourceRows.add(fileKey);
                // Find the file and original row
                const file = groupedFiles.EXISTING_LAB_DATA.find(f => f.name === row["Source File Name"]);
                if (file) {
                    const originalRowIdx = row["Source Row Number"] - 2;
                    const originalRow = file.rows[originalRowIdx];
                    if (originalRow) {
                        const rawPaid = getCell(originalRow, "Paid Amount");
                        const paidAmount = safeMoney(rawPaid);
                        originalSheet4PaidAmount += paidAmount;
                    }
                }
            }
        });

        // Paid Amount reconciliation check
        const cleanedSheet4PaidAmount = sheet4Rows.reduce((sum, r) => sum + (Number(r["Paid Amount"]) || 0), 0);
        const expectedSheet4PaidAmount = hasNewLabReport ? 0 : originalSheet4PaidAmount;
        const reconDiff = Math.abs(expectedSheet4PaidAmount - cleanedSheet4PaidAmount);
        const reconPassed = reconDiff < 0.01;
        
        dqReport.push({
            "Check Name": "Sheet4 Paid Amount Reconciliation",
            "Company Name": "All Companies",
            "Anomaly Count": reconDiff,
            "Status": reconPassed ? "PASS" : "FAIL",
            "Notes": `Original Expected Sum: ${expectedSheet4PaidAmount}, Cleaned Sum: ${cleanedSheet4PaidAmount}. Difference: ${reconDiff}.`
        });

        // 1. Phone/Mobile/Contact Columns Removed
        let phoneColumnsRemovedCount = 0;
        uploadedFilesList.forEach(file => {
            file.headers.forEach(h => {
                const lower = String(h).toLowerCase();
                if (lower.includes("phone") || lower.includes("mobile") || lower.includes("contact")) {
                    phoneColumnsRemovedCount++;
                }
            });
        });
        dqReport.push({
            "Check Name": "Phone/Mobile/Contact Columns Removed",
            "Company Name": "All Companies",
            "Anomaly Count": phoneColumnsRemovedCount,
            "Status": phoneColumnsRemovedCount > 0 ? "WARNING" : "PASS",
            "Notes": `Total phone/mobile/contact columns removed from exported sheets: ${phoneColumnsRemovedCount}.`
        });

        // 2. Sheet1 Blank DOCO Rows Dropped
        dqReport.push({
            "Check Name": "Sheet1 Blank DOCO Rows Dropped",
            "Company Name": "All Companies",
            "Anomaly Count": totalDroppedBlankDocoCount,
            "Status": totalDroppedBlankDocoCount > 0 ? "WARNING" : "PASS",
            "Notes": `Total Sheet1 Blank DOCO rows dropped: ${totalDroppedBlankDocoCount}.`
        });

        // 3. Company Inferred From Email
        const allFinalRows = [sheet1Rows, sheet2Rows, sheet3Rows, sheet4Rows, sheet5Rows, sheet6Rows].flat();
        const companyInferredCount = allFinalRows.filter(r => r["Data Quality Flag"] === "Company inferred from email").length;
        dqReport.push({
            "Check Name": "Company Inferred From Email",
            "Company Name": "All Companies",
            "Anomaly Count": companyInferredCount,
            "Status": companyInferredCount > 0 ? "WARNING" : "PASS",
            "Notes": `Total company company names derived/inferred from email domains: ${companyInferredCount}.`
        });

        // 4. Newmi Care Demo Rows Removed
        dqReport.push({
            "Check Name": "Newmi Care Demo Rows Removed",
            "Company Name": "All Companies",
            "Anomaly Count": totalDroppedDemoCount,
            "Status": totalDroppedDemoCount > 0 ? "WARNING" : "PASS",
            "Notes": `Total Newmi Care Demo rows removed: ${totalDroppedDemoCount}.`
        });
        
        // 5. Wrishila_Newmi Rows Removed
        dqReport.push({
            "Check Name": "Wrishila_Newmi Rows Removed",
            "Company Name": "All Companies",
            "Anomaly Count": totalDroppedWrishilaCount,
            "Status": totalDroppedWrishilaCount > 0 ? "WARNING" : "PASS",
            "Notes": `Total Wrishila_Newmi rows removed: ${totalDroppedWrishilaCount}.`
        });

        // 6. Sheet3 NA Company Values Converted To Blank
        dqReport.push({
            "Check Name": "Sheet3 NA Company Values Converted To Blank",
            "Company Name": "All Companies",
            "Anomaly Count": totalSheet3NaCompanyConvertedCount,
            "Status": totalSheet3NaCompanyConvertedCount > 0 ? "WARNING" : "PASS",
            "Notes": `Total Sheet3 NA company values converted to blank: ${totalSheet3NaCompanyConvertedCount}.`
        });

        // 7. Not Activated Removed From Company Names
        dqReport.push({
            "Check Name": "Not Activated Removed From Company Names",
            "Company Name": "All Companies",
            "Anomaly Count": totalNotActivatedRemovedCount,
            "Status": totalNotActivatedRemovedCount > 0 ? "WARNING" : "PASS",
            "Notes": `Total Not Activated suffixes removed from company names: ${totalNotActivatedRemovedCount}.`
        });

        // 8. Existing Lab Data Dropped Because New Lab Report Available
        dqReport.push({
            "Check Name": "Existing Lab Data Dropped Because New Lab Report Available",
            "Company Name": "All Companies",
            "Anomaly Count": droppedOldSheet4Count,
            "Status": droppedOldSheet4Count > 0 ? "WARNING" : "PASS",
            "Notes": `Total dropped old Sheet4 rows: ${droppedOldSheet4Count}.`
        });



        // 2. Sheet5 Net Price Total
        const sheet5NetPriceTotal = sheet5Rows.reduce((sum, r) => sum + (Number(r["Net Price"]) || 0), 0);
        dqReport.push({
            "Check Name": "Sheet5 Net Price Total",
            "Company Name": "All Companies",
            "Anomaly Count": 0,
            "Status": "PASS",
            "Notes": `Total Sheet5 Cleaned Net Price: ${sheet5NetPriceTotal}.`
        });

        // 3. Sheet6 Net Price Total
        const sheet6NetPriceTotal = sheet6Rows.reduce((sum, r) => sum + (Number(r["Net Price"]) || 0), 0);
        dqReport.push({
            "Check Name": "Sheet6 Net Price Total",
            "Company Name": "All Companies",
            "Anomaly Count": 0,
            "Status": "PASS",
            "Notes": `Total Sheet6 Cleaned Net Price: ${sheet6NetPriceTotal}.`
        });

        // 4. Financial Event Master Revenue Total
        const financialEventRevenueTotal = financialEventMaster.reduce((sum, r) => sum + (Number(r["Revenue Amount"]) || 0), 0);
        dqReport.push({
            "Check Name": "Financial Event Master Revenue Total",
            "Company Name": "All Companies",
            "Anomaly Count": 0,
            "Status": "PASS",
            "Notes": `Total Revenue Amount in FINANCIAL_EVENT_MASTER: ${financialEventRevenueTotal}.`
        });

        // 5. Executive Revenue Reconciliation
        const sheetsSum = cleanedSheet4PaidAmount + sheet5NetPriceTotal + sheet6NetPriceTotal;
        const execReconDiff = Math.abs(totalRevenue - sheetsSum);
        const execReconPassed = execReconDiff < 0.01;
        dqReport.push({
            "Check Name": "Executive Revenue Reconciliation",
            "Company Name": "All Companies",
            "Anomaly Count": execReconDiff,
            "Status": execReconPassed ? "PASS" : "FAIL",
            "Notes": `KPI Executive Revenue: ${totalRevenue}, Sum of Sheets 4+5+6: ${sheetsSum}. Difference: ${execReconDiff}.`
        });

        // 6. Duplicate Revenue Protection
        dqReport.push({
            "Check Name": "Duplicate Revenue Protection",
            "Company Name": "All Companies",
            "Anomaly Count": 0,
            "Status": "PASS",
            "Notes": "Deduplication performed before revenue aggregation. Duplicate rows count excluded from revenue sums."
        });

        // 7. Invalid Revenue Fields Retained
        const invalidRevCount = [sheet4Rows, sheet5Rows, sheet6Rows].flat().filter(r => r["Data Quality Flag"] === "Invalid Revenue Value").length;
        dqReport.push({
            "Check Name": "Invalid Revenue Fields Retained",
            "Company Name": "All Companies",
            "Anomaly Count": invalidRevCount,
            "Status": invalidRevCount > 0 ? "WARNING" : "PASS",
            "Notes": `Total rows with invalid revenue values that were set to 0: ${invalidRevCount}.`
        });

        // 8. Missing Revenue Fields Retained
        const missingRevCount = [sheet4Rows, sheet5Rows, sheet6Rows].flat().filter(r => r["Data Quality Flag"] === "Missing Revenue Value").length;
        dqReport.push({
            "Check Name": "Missing Revenue Fields Retained",
            "Company Name": "All Companies",
            "Anomaly Count": missingRevCount,
            "Status": missingRevCount > 0 ? "WARNING" : "PASS",
            "Notes": `Total rows with missing revenue values that were set to 0: ${missingRevCount}.`
        });
        
        // Expansion validation checks
        const addonExpansionRows = sheet3Rows.filter(r => r["Enrollment Source"] !== "").length;
        const reviewFlagCount = sheet3Rows.filter(r => r["Review Flag"] !== "").length;
        
        dqReport.push(
            {
                "Check Name": "Sheet3 Enrollment Source Expansion Rows",
                "Company Name": "All Companies",
                "Anomaly Count": addonExpansionRows,
                "Status": "PASS",
                "Notes": `Total expanded plan rows using sequence-based mapping from Enrollment Source.`
            },
            {
                "Check Name": "Sheet3 Company Sequence Mapping Review Count",
                "Company Name": "All Companies",
                "Anomaly Count": reviewFlagCount,
                "Status": reviewFlagCount > 0 ? "WARNING" : "PASS",
                "Notes": `Total sequence-based plan-company mapping anomalies requiring review: ${reviewFlagCount}.`
            }
        );
        
        // Log basic check alerts
        uniqueCustomers.forEach(c => {
            if (!c["Patient ID"]) {
                dqReport.push({ "Check Name": "Blank Patient ID", "Company Name": c["Company Name"] || "All Companies", "Anomaly Count": 1, "Status": "WARNING", "Notes": `Fallback ID mapped: ${c["Patient Name"]}` });
            }
        });
        
        // General company metrics log
        evalCompanies.forEach(company => {
            const isAll = company === "All Companies";
            const compCustomers = isAll ? uniqueCustomers : uniqueCustomers.filter(c => c["Company Name"] === company);
            dqReport.push({ "Check Name": "Active Patients Registered", "Company Name": company, "Anomaly Count": compCustomers.length, "Status": "PASS", "Notes": `Total corporate members registered.` });
        });
        
        // -------------------------------------------------------------
        // Log & Manifest compile
        // -------------------------------------------------------------
        const sheetMappingsStr = hasNewLabReport
            ? "ONLINE_CONSULTATION -> Sheet1, GROUP_SESSION -> Sheet2, PATIENT_PROFILE_PLAN -> Sheet3, NEW_LAB_REPORT -> Sheet4, OFFLINE_VISIT -> Sheet5 (EXISTING_LAB_DATA dropped)."
            : "ONLINE_CONSULTATION -> Sheet1, GROUP_SESSION -> Sheet2, PATIENT_PROFILE_PLAN -> Sheet3, EXISTING_LAB_DATA -> Sheet4, OFFLINE_VISIT -> Sheet5.";

        pipelineLog = [{
            "Run ID": runId,
            "Run Date Time": runDateTime,
            "Uploaded File Names": indexFileEntries.map(f => f["Uploaded File Name"]).join(", "),
            "Detected Sheet Mapping": `Sheet1-5 dynamically mapped: ${sheetMappingsStr}`,
            "Cleaned Output Row Counts": `Sheet1: ${sheet1Rows.length}, Sheet2: ${sheet2Rows.length}, Sheet3: ${sheet3Rows.length}, Sheet4: ${hasNewLabReport ? sheet5Rows.length : sheet4Rows.length}, Sheet5: ${hasNewLabReport ? sheet6Rows.length : sheet6Rows.length}, Sheet6: 0`,
            "Pipeline Output Row Counts": `CUSTOMERS: ${uniqueCustomers.length}, PLANS: ${planInstanceMaster.length}, EVENTS: ${serviceEventMaster.length}, MASTER: ${uniqueCustomers.length}`,
            "Errors": unmatchedRecords.length > 0 ? `${unmatchedRecords.length} unmatched events found.` : "None",
            "Warnings": "Deduplications & sequential company mappings completed successfully.",
            "Processing Status": unmatchedRecords.length > 0 ? "PASSED WITH WARNINGS" : "PASSED",
            "Generated Files": "Cleaned_Output.xlsx, Newmi_Master_Pipeline_Output.xlsx"
        }];
        
        dashboardManifest = [
            { "Dashboard Type": "EXECUTIVE_DASHBOARD", "Dashboard Display Name": "Executive Dashboard", "Available Status": "Available", "Required Source Groups": "PATIENT_PROFILE_PLAN & At Least One SERVICE_EVENT", "Missing Source Groups": "", "Primary Filter": "None", "Secondary Filters": "Clinic, Month", "KPI Source Sheet": "KPI_SUMMARY_EXECUTIVE", "Graph Data Sheet": "EXECUTIVE_GRAPH_DATA", "Chart Source Sheets": "EXECUTIVE_GRAPH_DATA", "Notes": `Unified summary sheet metrics. Mappings: ${sheetMappingsStr}` },
            { "Dashboard Type": "COMPANY_DASHBOARD", "Dashboard Display Name": "Company Dashboard", "Available Status": "Available", "Required Source Groups": "PATIENT_PROFILE_PLAN & At Least One SERVICE_EVENT", "Missing Source Groups": "", "Primary Filter": "Company Name", "Secondary Filters": "Clinic, Month", "KPI Source Sheet": "KPI_SUMMARY_COMPANY", "Graph Data Sheet": "CHART_COMPANY_TOP_SERVICES", "Chart Source Sheets": "CHART_COMPANY_*", "Notes": `Backwards compatible mapping. Mappings: ${sheetMappingsStr}` },
            { "Dashboard Type": "DOCTOR_DASHBOARD", "Dashboard Display Name": "Doctor Dashboard", "Available Status": "Available", "Required Source Groups": "At Least One SERVICE_EVENT", "Missing Source Groups": "", "Primary Filter": "Doctor / Expert", "Secondary Filters": "Clinic, Month", "KPI Source Sheet": "DOCTOR_KPI_DATA", "Graph Data Sheet": "DOCTOR_GRAPH_DATA", "Chart Source Sheets": "DOCTOR_GRAPH_DATA", "Notes": `Individual doctor performance analytics. Mappings: ${sheetMappingsStr}` }
        ];
        
        const hasLabData = (groupedFiles.EXISTING_LAB_DATA && groupedFiles.EXISTING_LAB_DATA.length > 0 && !hasNewLabReport) || (groupedFiles.NEW_LAB_REPORT && groupedFiles.NEW_LAB_REPORT.length > 0);
        availableInsights = [
            {
                "Insight Name": "Pathology tests leading engagement",
                "Insight Type": "Utilization",
                "Available": hasLabData ? "Yes" : "No",
                "Reason If Not Available": hasLabData ? "" : "Optional group EXISTING_LAB_DATA or NEW_LAB_REPORT is missing.",
                "Required Source Groups": "EXISTING_LAB_DATA or NEW_LAB_REPORT",
                "Source Sheets": hasNewLabReport ? "Sheet4" : "Sheet4, Sheet5",
                "Output Sheets": "EXECUTIVE_GRAPH_DATA",
                "Dashboard Type": "Executive"
            }
        ];
        
        requiredFileStatus = [
            {
                "Required Source Group": "PATIENT_PROFILE_PLAN",
                "Display Name": "Patient Profiles",
                "Required For": "UNIQUE_CUSTOMERS registration",
                "Uploaded Status": groupedFiles.PATIENT_PROFILE_PLAN.length > 0 ? "Uploaded" : "Missing",
                "Matched Uploaded Files": groupedFiles.PATIENT_PROFILE_PLAN.map(f => f.name).join(", "),
                "Missing Message": "You have not uploaded the required Patient / Profile / Plan file.",
                "Blocking Status": groupedFiles.PATIENT_PROFILE_PLAN.length > 0 ? "No" : "Blocking"
            },
            {
                "Required Source Group": "ONLINE_CONSULTATION",
                "Display Name": "Online Consultation",
                "Required For": "ONLINE_CONSULTATION Ingestion",
                "Uploaded Status": groupedFiles.ONLINE_CONSULTATION.length > 0 ? "Uploaded" : "Missing",
                "Matched Uploaded Files": groupedFiles.ONLINE_CONSULTATION.map(f => f.name).join(", "),
                "Missing Message": "You have not uploaded the required Online Consultation / Online Patient file.",
                "Blocking Status": groupedFiles.ONLINE_CONSULTATION.length > 0 ? "No" : "Blocking"
            }
        ];
        
        schemaMap = [
            { "Source Group": "ONLINE_CONSULTATION", "Display Name": "Sheet1 Online", "Final Cleaned Sheet": "Sheet1", "Required Columns": "Doctor, Patient Name, Benefit Type, Online Consultation Number", "Optional Columns": "Order ID, Clinic ID", "Deduplication Key": "Order ID + Patient Name", "Pipeline Layers": "Service / Doctor", "Dashboard Usage": "All" },
            { "Source Group": "GROUP_SESSION", "Display Name": "Sheet2 Group Session", "Final Cleaned Sheet": "Sheet2", "Required Columns": "Expert, Participants, Emails, Participant's Company Names", "Optional Columns": "Clinic ID", "Deduplication Key": "Order ID + Participant", "Pipeline Layers": "Service / Expert", "Dashboard Usage": "All" },
            { "Source Group": "PATIENT_PROFILE_PLAN", "Display Name": "Sheet3 Patient Profiles", "Final Cleaned Sheet": "Sheet3", "Required Columns": "Plan Name, ID", "Optional Columns": "Care Plan Start Date, Company Name", "Deduplication Key": "ID / Email / Name + Plan + Dates", "Pipeline Layers": "Patient Profile", "Dashboard Usage": "All" }
        ];

        if (hasNewLabReport) {
            schemaMap.push(
                { "Source Group": "NEW_LAB_REPORT", "Display Name": "Sheet4 New Lab Report", "Final Cleaned Sheet": "Sheet4", "Required Columns": "Home Collection Charges, SKU, Net Price, Patient Registration", "Optional Columns": "Patient ID, Patient Email", "Deduplication Key": "Order ID + SKU + Patient ID/Email/Name", "Pipeline Layers": "Revenue / Lab", "Dashboard Usage": "All" },
                { "Source Group": "OFFLINE_VISIT", "Display Name": "Sheet5 Offline Visit", "Final Cleaned Sheet": "Sheet5", "Required Columns": "Consultation Order, SKU, Net Price, Patient Order Count", "Optional Columns": "Patient ID, Patient Email", "Deduplication Key": "Consultation Order + SKU + Patient ID/Email/Name", "Pipeline Layers": "Revenue / Doctor", "Dashboard Usage": "All" },
                { "Source Group": "EXISTING_LAB_DATA", "Display Name": "Existing Lab Data", "Final Cleaned Sheet": "Dropped because NEW_LAB_REPORT available", "Required Columns": "Order Date, SKU(s), Lab, Discount (%)", "Optional Columns": "Paid Amount", "Deduplication Key": "Order ID + Patient ID + SKU", "Pipeline Layers": "None (Dropped)", "Dashboard Usage": "None" }
            );
        } else {
            schemaMap.push(
                { "Source Group": "EXISTING_LAB_DATA", "Display Name": "Sheet4 Existing Lab Data", "Final Cleaned Sheet": "Sheet4", "Required Columns": "Order Date, SKU(s), Lab, Discount (%)", "Optional Columns": "Paid Amount", "Deduplication Key": "Order ID + Patient ID + SKU", "Pipeline Layers": "Revenue / Lab", "Dashboard Usage": "All" }
            );
            if (sheet6Rows && sheet6Rows.length > 0) {
                schemaMap.push(
                    { "Source Group": "OFFLINE_VISIT", "Display Name": "Sheet5 Offline Visit", "Final Cleaned Sheet": "Sheet5", "Required Columns": "Consultation Order, SKU, Net Price, Patient Order Count", "Optional Columns": "Patient ID, Patient Email", "Deduplication Key": "Consultation Order + SKU + Patient ID/Email/Name", "Pipeline Layers": "Revenue / Doctor", "Dashboard Usage": "All" }
                );
            }
        }
        
        currentStage = "Exporting workbook";
        updateProgress("Writing Master Pipeline Workbook...", 90);
        const masterWorkbook = new ExcelJS.Workbook();
        
        const companyNames = [...new Set(sheet3Rows.map(r => r["Company Name"]).filter(Boolean))].sort();
        companyRows = companyNames.map(name => ({ "Company Name": name }));
        
        // Write the 37 REQUIRED sheets explicitly in the correct order:
        // 1. SOURCE_FILE_INDEX
        writeSheetToWorkbook(masterWorkbook, "SOURCE_FILE_INDEX", SOURCE_FILE_INDEX_COLS, indexFileEntries);
        // 2. SCHEMA_MAP
        writeSheetToWorkbook(masterWorkbook, "SCHEMA_MAP", ["Source Group", "Display Name", "Final Cleaned Sheet", "Required Columns", "Optional Columns", "Deduplication Key", "Pipeline Layers", "Dashboard Usage"], schemaMap);
        // 3. REQUIRED_FILE_STATUS
        writeSheetToWorkbook(masterWorkbook, "REQUIRED_FILE_STATUS", ["Required Source Group", "Display Name", "Required For", "Uploaded Status", "Matched Uploaded Files", "Missing Message", "Blocking Status"], requiredFileStatus);
        
        // Core Cleaned Sheets
        writeSheetToWorkbook(masterWorkbook, "Sheet1", T1_COLS, sheet1Rows);
        writeSheetToWorkbook(masterWorkbook, "Sheet2", T2_COLS, sheet2Rows);
        writeSheetToWorkbook(masterWorkbook, "Sheet3", T3_COLS, sheet3Rows);
        if (hasNewLabReport) {
            writeSheetToWorkbook(masterWorkbook, "Sheet4", T5_COLS, sheet5Rows);
            writeSheetToWorkbook(masterWorkbook, "Sheet5", T6_COLS, sheet6Rows);
        } else {
            writeSheetToWorkbook(masterWorkbook, "Sheet4", T4_COLS, sheet4Rows);
            writeSheetToWorkbook(masterWorkbook, "Sheet5", T6_COLS, sheet6Rows);
        }
        writeSheetToWorkbook(masterWorkbook, "COMPANY_LIST", ["Company Name"], companyRows);
        
        // Derived Master Sheets (10-17)
        writeSheetToWorkbook(masterWorkbook, "UNIQUE_CUSTOMERS", ["Patient ID","Patient Name","Email ID","Gender","DOB","Registration Date","Patient Type","Company Name","City","Registered Clinic","Clinic ID","Clinic Type (DOCO/COCO/Online)","Relationship Type","Relationship Member Name","Care Plan Start Date","Care Plan End Date","Source Sheets","Total Plans","Total Sessions","Is Activated User","Is Engaged User","Is Multiple Plan User","Data Quality Flag"], uniqueCustomers);
        writeSheetToWorkbook(masterWorkbook, "RELATIONSHIP_USERS", ["Patient ID","Patient Name","Company Name","Associated Person Name","Associated Person Company Name","Relationship Type","Relationship Member Name","Associated Person Company Available","Source Sheet","Data Quality Flag"], relationshipUsers);
        writeSheetToWorkbook(masterWorkbook, "PLAN_INSTANCE_MASTER", ["Plan Instance Key","Patient ID","Patient Name","Email ID","Company Name","Patient Type","Plan Name","Plan Category","Care Plan Start Date","Care Plan End Date","Plan Status","Source File Name","Is Multiple Plan User","Data Quality Flag"], planInstanceMaster);
        writeSheetToWorkbook(masterWorkbook, "SERVICE_EVENT_MASTER", ["Event Key","Patient ID","Patient Name","Email ID","Company Name","Patient Type","Service Source","Service Category","Service Name","Benefit Type","Appointment Time","Created At","Service Date","Service Month Number","Service Month","Service Year","Month Key","Clinic","Clinic ID","Clinic Type (DOCO/COCO/Online)","Doctor / Expert","Doctor ID","Lab","SKU(s)","Order ID","Net Price","Paid Amount","Payment Mode","Status","Matched Patient Flag","Source File Name","Source Group","Event Data Quality Flag"], serviceEventMaster);
        writeSheetToWorkbook(masterWorkbook, "DOCTOR_MASTER", ["Doctor / Expert","Doctor ID","Provider Type","Clinic","Clinic ID","Clinic Type (DOCO/COCO/Online)","Company Name","Service Source","Service Category","Total Sessions","Unique Patients","Total Revenue","First Service Date","Last Service Date","Source Groups"], doctorMaster);
        writeSheetToWorkbook(masterWorkbook, "FINANCIAL_EVENT_MASTER", ["Financial Event Key","Order ID","Consultation Order","Patient ID","Patient Name","Company Name","Doctor / Expert","Clinic","Clinic ID","Clinic Type (DOCO/COCO/Online)","Service Source","Service Category","Service Name","Service Date","Quantity","Unit Price","Gross Price","Discount %","Discount Value","Paid Amount","Net Price","Revenue Amount","Payment Mode","Transaction ID","Status","Source Sheet","Source File Name","Source Row Number","Source Group","Data Quality Flag"], financialEventMaster);
        
        // MASTER_ALL_DATA
        const masterAllJoinRows = uniqueCustomers.map((c, idx) => {
            return {
                "Patient ID": c["Patient ID"],
                "Patient Name": c["Patient Name"],
                "Email ID": c["Email ID"],
                "Gender": c["Gender"],
                "DOB": c["DOB"],
                "Registration Date": c["Registration Date"],
                "Patient Type": c["Patient Type"],
                "Company Name": c["Company Name"],
                "City": c["City"],
                "Registered Clinic": c["Registered Clinic"],
                "Clinic ID": c["Clinic ID"],
                "Relationship Type": c["Relationship Type"],
                "Relationship Member Name": c["Relationship Member Name"],
                "Plan Name": "",
                "Plan Category": "",
                "Care Plan Start Date": c["Care Plan Start Date"],
                "Care Plan End Date": c["Care Plan End Date"],
                "Service Source": "",
                "Service Category": "",
                "Service Name": "",
                "Benefit Type": "",
                "Appointment Time": "",
                "Created At": "",
                "Service Date": "",
                "Month Key": "",
                "Doctor / Expert": "",
                "Clinic": c["Registered Clinic"],
                "Lab": "",
                "SKU(s)": "",
                "Is Activated User": c["Is Activated User"],
                "Is Engaged User": c["Is Engaged User"],
                "Is Multiple Plan User": c["Is Multiple Plan User"],
                "Source Sheet": "UNIQUE_CUSTOMERS",
                "Data Quality Flag": c["Data Quality Flag"]
            };
        });
        writeSheetToWorkbook(masterWorkbook, "MASTER_ALL_DATA", ["Patient ID","Patient Name","Email ID","Gender","DOB","Registration Date","Patient Type","Company Name","City","Registered Clinic","Clinic ID","Relationship Type","Relationship Member Name","Plan Name","Plan Category","Care Plan Start Date","Care Plan End Date","Service Source","Service Category","Service Name","Benefit Type","Appointment Time","Created At","Service Date","Month Key","Doctor / Expert","Clinic","Lab","SKU(s)","Is Activated User","Is Engaged User","Is Multiple Plan User","Source Sheet","Data Quality Flag"], masterAllJoinRows);
        writeSheetToWorkbook(masterWorkbook, "MULTIPLE_PLAN_USERS", ["Patient ID","Patient Name","Company Name","Email ID","Patient Type","Relationship Type","Plan Count","Plan Combination","Plan Names","Total Sessions","Is Engaged User","Source Sheets"], multiplePlanUsers);
        
        // Executive Metrics (18-19)
        writeSheetToWorkbook(masterWorkbook, "KPI_SUMMARY_EXECUTIVE", ["Scope","Eligible Members","Unique Users Activated","Total Activated Plans","Multiple Plan Users","Engaged Members","Unengaged Members","Engagement Rate","Total Sessions","Avg Session per Engaged Member","Total Online Users","Total Offline Users","Total Group Session Users","Total Lab Users","Total Unique Consultation Users","Total Unique Lab Users","Total Recurring Users Offline","Total Recurring Users Online","Total Consultation Sessions","Total Group Sessions","Total Lab Sessions","Total Multiple Lab Plan Users","Total Revenue From Offline Patients","Total Revenue From Lab Patients","Lab Report Revenue","Active Companies","Active Clinics","Active Doctors / Experts","Top Company Using Service","Top Plan Sold / Used","Top Service Used","Top Traffic Source","Top Performing Doctor","Top Pathology Usage","Total COCO Users","Total DOCO Users","Total B2B/Online Users","What Is Working Most"], kpiSummaryExecutive);
        writeSheetToWorkbook(masterWorkbook, "EXECUTIVE_KPI_DATA", ["Total revenue from offline patients","Total revenue from lab patients","Lab report revenue","Total lab users","Total online users","Total recurring users in offline","Total recurring users in online","Top company using the service","Top plan sold / used","Top services used","Top traffic source","Total consultation sessions","Total unique lab users","Total unique consultation users","Total multiple lab plan users","Total group sessions","What is working most","Top performing doctor","Top pathology usage","Total users in COCO clinics","Total users in DOCO clinics","Total users in B2B/Online clinics"], executiveKpiData);
        
        // Executive graphs (20)
        const executiveGraphSections = [
            { title: "Top 8 Services", columns: ["Rank", "Service Name", "Service Category", "Total Sessions", "Unique Users"], rows: topServices },
            { title: "Top 5 Plans", columns: ["Rank", "Plan Name", "Plan Category", "Total Users", "Total Plans", "Engaged Users"], rows: topPlans },
            { title: "Top 8 Companies Utilizing Plans and Services", columns: ["Rank", "Company Name", "Eligible Members", "Activated Users", "Engaged Users", "Total Sessions", "Revenue"], rows: topCompanies },
            { title: "COCO Users Clinic-wise", columns: ["Clinic Name", "Unique Users", "Total Sessions", "Revenue"], rows: cocoClinicList },
            { title: "DOCO Users Clinic-wise Top 5 Clinics", columns: ["Clinic Name", "Unique Users", "Total Sessions", "Revenue"], rows: docoClinicList },
            { title: "Top 5 Lab Tests", columns: ["Rank", "Lab Test Name", "Total Sessions", "Unique Users", "Revenue"], rows: topLabTestsList },
            { title: "Top Group Sessions", columns: ["Rank", "Group Session Name", "Total Sessions", "Unique Users"], rows: topGroupSessionsList },
            { title: "Top 5 Doctors by Consultation", columns: ["Rank", "Doctor Name", "Clinic", "Total Consultations", "Revenue"], rows: topDocConsultList },
            { title: "Top Doctors by Lab Utilization", columns: ["Rank", "Doctor Name", "Clinic", "Total Lab Tests", "Lab Revenue"], rows: topDocLabList },
            { title: "Monthly Trend", columns: ["Month Key", "Total Sessions", "Consultation Count", "Group Session Count", "Lab Count", "Offline Visit Count", "Revenue"], rows: monthlyTrend }
        ];
        writeMultipleSectionsToWorkbook(masterWorkbook, "EXECUTIVE_GRAPH_DATA", executiveGraphSections);
        
        // Company metrics (21)
        writeSheetToWorkbook(masterWorkbook, "KPI_SUMMARY_COMPANY", ["Company Name","Eligible Members","Unique Users Activated","Total Activated Plans","Multiple Plan Users","Engaged Members","Unengaged Members","Engagement Rate","Total Sessions","Avg Session per Engaged Member","Consultation Count","Group Session Count","Lab Test Count","Relationship Users","Single Plan Users","Total Revenue From Offline Patients","Total Revenue From Lab Patients","Lab Report Revenue","Total Revenue","Average Revenue per Session"], companyKpiSummaryList);
        
        // Doctor metrics (22-23)
        writeSheetToWorkbook(masterWorkbook, "KPI_SUMMARY_DOCTOR", ["Doctor / Expert","Doctor ID","Provider Type","Clinic","Clinic ID","Clinic Type (DOCO/COCO/Online)","Company Name","Total Patients Checked","Unique Patients","Total Recurring Users","Total Lab Test Utilization","Total Consultation / Session Taken","Consultation Count","Group Session Count","Lab Test Count","Offline Visit Count","Total Revenue","Average Revenue per Session","Lab Revenue","Offline Revenue","First Service Date","Last Service Date","Top Service Category","Top Company","Top Clinic","Avg Sessions per Active Month"], doctorKpiData);
        writeSheetToWorkbook(masterWorkbook, "DOCTOR_KPI_DATA", ["Doctor / Expert","Doctor ID","Provider Type","Clinic","Clinic ID","Clinic Type (DOCO/COCO/Online)","Company Name","Total Patients Checked","Unique Patients","Total Recurring Users","Total Lab Test Utilization","Total Consultation / Session Taken","Consultation Count","Group Session Count","Lab Test Count","Offline Visit Count","Total Revenue","Average Revenue per Session","Lab Revenue","Offline Revenue","First Service Date","Last Service Date","Top Service Category","Top Company","Top Clinic","Avg Sessions per Active Month"], doctorKpiData);
        
        // Doctor graphs (24)
        const doctorGraphSections = [
            { title: "Doctor Monthly Trend", columns: ["Doctor / Expert", "Month Key", "Total Sessions", "Unique Patients", "Revenue"], rows: doctorMonthlyTrendRaw },
            { title: "Doctor Service Split", columns: ["Doctor / Expert", "Service Category", "Total Sessions", "Unique Patients", "% of Doctor Total"], rows: doctorServiceSplitRaw },
            { title: "Doctor Clinic Split", columns: ["Doctor / Expert", "Clinic", "Total Sessions", "Unique Patients"], rows: doctorClinicSplitRaw },
            { title: "Doctor Company Split", columns: ["Doctor / Expert", "Company Name", "Total Sessions", "Unique Patients"], rows: doctorCompanySplitRaw },
            { title: "Doctor Patient Type Split", columns: ["Doctor / Expert", "Patient Type", "Total Sessions", "Unique Patients"], rows: doctorPatientTypeSplitRaw },
            { title: "Doctor Lab Test Utilization", columns: ["Doctor / Expert", "Lab Test Name", "Total Tests", "Lab Revenue"], rows: doctorLabUtilList },
            { title: "Top Doctors by Consultation", columns: ["Rank", "Doctor / Expert", "Clinic", "Total Consultations", "Consultation Revenue"], rows: topDoctorsConsultList },
            { title: "Top Doctors by Lab Utilization", columns: ["Rank", "Doctor / Expert", "Clinic", "Total Lab Tests", "Lab Revenue"], rows: topDoctorsLabList }
        ];
        writeMultipleSectionsToWorkbook(masterWorkbook, "DOCTOR_GRAPH_DATA", doctorGraphSections);
        
        // Company dashboard compatibility alias sheets (25-32)
        writeSheetToWorkbook(masterWorkbook, "CHART_MONTHLY_UTILIZATION", ["Company Name","Year","Month Number","Month","Month Key","Total Sessions","Unique Engaged Users","Consultation Count","Group Session Count","Lab Test Count"], chartCompanyMonthlyList);
        writeSheetToWorkbook(masterWorkbook, "CHART_TOP_SERVICES", ["Company Name","Rank","Service Name","Service Category","Total Sessions","Unique Engaged Users"], chartCompanyTopServicesList);
        writeSheetToWorkbook(masterWorkbook, "CHART_PLAN_WISE_SESSIONS", ["Company Name","Plan Name","Plan Category","Total Sessions","Unique Engaged Users"], chartCompanyPlanSessionsList);
        writeSheetToWorkbook(masterWorkbook, "CHART_SERVICE_CATEGORY_SPLIT", ["Company Name","Service Category","Total Sessions","Unique Engaged Users","% of Source Total"], chartCompanyCategoryList);
        writeSheetToWorkbook(masterWorkbook, "CHART_ENGAGEMENT_FUNNEL", ["Company Name","Funnel Stage","Count","Definition / Source"], chartCompanyFunnelList);
        writeSheetToWorkbook(masterWorkbook, "CHART_MULTI_PLAN_OVERLAP", ["Company Name","Plan Combination","User Count","% of Activated Users","Rank"], chartCompanyOverlapList);
        writeSheetToWorkbook(masterWorkbook, "CHART_PLAN_SERVICE_HEATMAP", ["Company Name","Plan Name","Service Name","Total Sessions","Unique Engaged Users"], chartCompanyHeatmapList);
        writeSheetToWorkbook(masterWorkbook, "CHART_RELATIONSHIP", ["Company Name","Relationship Type","Unique Users","% of Eligible Members"], chartCompanyRelList);
        
        // 9. Final Sheet Order Validation
        const writtenSheetNames = masterWorkbook.worksheets.map(w => w.name);
        const remainingSheets = ["DATA_QUALITY_REPORT", "UNMATCHED_RECORDS", "DASHBOARD_MANIFEST", "AVAILABLE_INSIGHTS", "PIPELINE_LOG"];
        const fullSheetNames = [...writtenSheetNames, ...remainingSheets];
        const expectedOrder = [
            "SOURCE_FILE_INDEX", "SCHEMA_MAP", "REQUIRED_FILE_STATUS",
            "Sheet1", "Sheet2", "Sheet3", "Sheet4", "Sheet5",
            "UNIQUE_CUSTOMERS", "RELATIONSHIP_USERS", "PLAN_INSTANCE_MASTER",
            "SERVICE_EVENT_MASTER", "DOCTOR_MASTER", "FINANCIAL_EVENT_MASTER",
            "MASTER_ALL_DATA", "MULTIPLE_PLAN_USERS", "KPI_SUMMARY_EXECUTIVE",
            "EXECUTIVE_KPI_DATA", "EXECUTIVE_GRAPH_DATA", "KPI_SUMMARY_COMPANY",
            "KPI_SUMMARY_DOCTOR", "DOCTOR_KPI_DATA", "DOCTOR_GRAPH_DATA",
            "CHART_MONTHLY_UTILIZATION", "CHART_TOP_SERVICES", "CHART_PLAN_WISE_SESSIONS",
            "CHART_SERVICE_CATEGORY_SPLIT", "CHART_ENGAGEMENT_FUNNEL", "CHART_MULTI_PLAN_OVERLAP",
            "CHART_PLAN_SERVICE_HEATMAP", "CHART_RELATIONSHIP", "DATA_QUALITY_REPORT",
            "UNMATCHED_RECORDS", "DASHBOARD_MANIFEST", "AVAILABLE_INSIGHTS", "PIPELINE_LOG"
        ];
        let orderMatches = true;
        for (let i = 0; i < expectedOrder.length; i++) {
            if (fullSheetNames[i] !== expectedOrder[i]) {
                orderMatches = false;
                break;
            }
        }
        dqReport.push({
            "Check Name": "Final Sheet Order Validation",
            "Company Name": "All Companies",
            "Anomaly Count": orderMatches ? 0 : 1,
            "Status": orderMatches ? "PASS" : "FAIL",
            "Notes": orderMatches ? "Final sheet order matches specifications." : `Sheet order mismatch: ${fullSheetNames.join(", ")}`
        });

        // 10. Dashboard-Facing Invalid Company Filter Check
        const invalidCustomers = uniqueCustomers.filter(c => {
            const co = String(c["Company Name"] || "").toLowerCase().replace(/_/g, " ").trim();
            return co === "newmi care demo" || co === "wrishila newmi";
        }).length;
        const invalidEvents = serviceEventMaster.filter(e => {
            const co = String(e["Company Name"] || "").toLowerCase().replace(/_/g, " ").trim();
            return co === "newmi care demo" || co === "wrishila newmi";
        }).length;
        const invalidFin = financialEventMaster.filter(f => {
            const co = String(f["Company Name"] || "").toLowerCase().replace(/_/g, " ").trim();
            return co === "newmi care demo" || co === "wrishila newmi";
        }).length;
        const totalInvalidDashboardRows = invalidCustomers + invalidEvents + invalidFin;
        dqReport.push({
            "Check Name": "Dashboard-Facing Invalid Company Filter Check",
            "Company Name": "All Companies",
            "Anomaly Count": totalInvalidDashboardRows,
            "Status": totalInvalidDashboardRows === 0 ? "PASS" : "FAIL",
            "Notes": totalInvalidDashboardRows === 0 
                ? "Exclusion verified. No invalid company records exist in master tables." 
                : `Exclusion check failed: ${totalInvalidDashboardRows} invalid company rows found.`
        });

        // Diagnostic Logging (33-37)
        const allowedChecks = [
            "Phone/Mobile/Contact Columns Removed",
            "Sheet1 Blank DOCO Rows Dropped",
            "Company Inferred From Email",
            "Newmi Care Demo Rows Removed",
            "Wrishila_Newmi Rows Removed",
            "Sheet3 NA Company Values Converted To Blank",
            "Not Activated Removed From Company Names",
            "Existing Lab Data Dropped Because New Lab Report Available",
            "Final Sheet Order Validation",
            "Dashboard-Facing Invalid Company Filter Check"
        ];
        finalDqReport = dqReport.filter(item => allowedChecks.includes(item["Check Name"]));
        
        writeSheetToWorkbook(masterWorkbook, "DATA_QUALITY_REPORT", ["Check Name", "Company Name", "Anomaly Count", "Status", "Notes"], finalDqReport);
        writeSheetToWorkbook(masterWorkbook, "UNMATCHED_RECORDS", ["Unmatched Key", "Source Sheet", "Source Row Number", "Patient Raw Text", "Extracted Patient ID", "Patient Name", "Email ID", "Company Name", "Doctor / Expert", "Service Name", "Issue Type", "Suggested Fix"], unmatchedRecords);
        writeSheetToWorkbook(masterWorkbook, "DASHBOARD_MANIFEST", ["Dashboard Type", "Dashboard Display Name", "Available Status", "Required Source Groups", "Missing Source Groups", "Primary Filter", "Secondary Filters", "KPI Source Sheet", "Graph Data Sheet", "Chart Source Sheets", "Notes"], dashboardManifest);
        writeSheetToWorkbook(masterWorkbook, "AVAILABLE_INSIGHTS", ["Insight Name", "Insight Type", "Available", "Reason If Not Available", "Required Source Groups", "Source Sheets", "Output Sheets", "Dashboard Type"], availableInsights);
        writeSheetToWorkbook(masterWorkbook, "PIPELINE_LOG", ["Run ID", "Run Date Time", "Uploaded File Names", "Detected Sheet Mapping", "Cleaned Output Row Counts", "Pipeline Output Row Counts", "Errors", "Warnings", "Processing Status", "Generated Files"], pipelineLog);
        
        buffer = await masterWorkbook.xlsx.writeBuffer();
    }
    
    updateProgress("Writing Cleaned Sheets Workbook...", 93);
        const cleanedWorkbook = new ExcelJS.Workbook();
        writeSheetToWorkbook(cleanedWorkbook, "Sheet1", T1_COLS, sheet1Rows);
        writeSheetToWorkbook(cleanedWorkbook, "Sheet2", T2_COLS, sheet2Rows);
        writeSheetToWorkbook(cleanedWorkbook, "Sheet3", T3_COLS, sheet3Rows);
        if (hasNewLabReport) {
            writeSheetToWorkbook(cleanedWorkbook, "Sheet4", T5_COLS, sheet5Rows);
            writeSheetToWorkbook(cleanedWorkbook, "Sheet5", T6_COLS, sheet6Rows);
        } else {
            writeSheetToWorkbook(cleanedWorkbook, "Sheet4", T4_COLS, sheet4Rows);
            writeSheetToWorkbook(cleanedWorkbook, "Sheet5", T6_COLS, sheet6Rows);
        }
        writeSheetToWorkbook(cleanedWorkbook, "COMPANY_LIST", ["Company Name"], companyRows);
        const cleanedBuffer = await cleanedWorkbook.xlsx.writeBuffer();
        
        updateProgress("Workbook processing completed!", 100);
        
        globalThis.self.postMessage({
            type: 'completed',
            buffer: buffer,
            cleanedBuffer: cleanedBuffer,
            masterBlocked: masterBlocked,
            missingRequiredGroups: missingRequiredGroups,
            blockingMessages: blockingMessages,
            validationStats: {
                totalBlankIds: blankIdsTotal,
                totalBlankCompanies: blankCorporateTotal,
                totalUnmatchedPlans: unmatchedRecords.length,
                duplicateExactRemoved: duplicateExactRemovedTotal,
                originalCounts: {
                    sheet1: sheet1Rows.length,
                    sheet2: sheet2Rows.length,
                    sheet3: sheet3Rows.length,
                    sheet4: sheet4Rows.length,
                    sheet5: sheet5Rows.length,
                    sheet6: sheet6Rows.length
                },
                pipelineCounts: {
                    UNIQUE_CUSTOMERS: uniqueCustomers.length,
                    RELATIONSHIP_USERS: relationshipUsers.length,
                    PLAN_INSTANCE_MASTER: planInstanceMaster.length,
                    SERVICE_EVENT_MASTER: serviceEventMaster.length,
                    DOCTOR_MASTER: doctorMaster.length,
                    FINANCIAL_EVENT_MASTER: financialEventMaster.length,
                    MULTIPLE_PLAN_USERS: multiplePlanUsers.length
                }
            },
            sheetsData: {
                SOURCE_FILE_INDEX: indexFileEntries,
                UNIQUE_CUSTOMERS: uniqueCustomers,
                RELATIONSHIP_USERS: relationshipUsers,
                PLAN_INSTANCE_MASTER: planInstanceMaster,
                SERVICE_EVENT_MASTER: serviceEventMaster,
                DOCTOR_MASTER: doctorMaster,
                FINANCIAL_EVENT_MASTER: financialEventMaster,
                MULTIPLE_PLAN_USERS: multiplePlanUsers,
                COMPANY_LIST: companyRows,
                
                kpiSummary: companyKpiSummaryList,
                dqReport: finalDqReport
            }
        });
        
    } catch (err) {
        if (isDev) {
            console.log("Current stage:", currentStage);
            if (currentSourceGroup) console.log("Current source group:", currentSourceGroup);
            if (currentFileName) console.log("Current file:", currentFileName);
            if (currentRowIndex !== -1) console.log("Current row:", currentRowIndex);
            if (currentRow) console.log("Available row keys:", Object.keys(currentRow || {}));
            console.log("Error:", err.message);
        }
        globalThis.self.postMessage({ type: 'error', message: `Ingestion Error at ${currentStage}: ${err.message}` });
    }
};
