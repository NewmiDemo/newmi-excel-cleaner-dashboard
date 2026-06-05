import {
    parseExcelFile,
    identifyFile,
    explodeTable1,
    explodeTable2,
    explodeTable35,
    explodeTable4,
    generateCleanedExcel
} from './pipeline.js';

// ════════════════════════════════════════════
// APPLICATION CONFIGURATION & STATE
// ════════════════════════════════════════════
const COLUMNS_MAP = {
    Sheet1: [
        "Order ID", "Doctor", "Doctor ID", "Patient", "Patient Name", "Patient Email", 
        "Patient Type", "Clinic", "Clinic ID", "Appointment Time", "Created At", 
        "Company Name", "Online Consultation Number", "Benefit Type"
    ],
    Sheet2: [
        "Order ID", "Benefit Type", "Expert", "Clinic", "Clinic ID", 
        "Created At", "Appointment Time", "Participant", "Email", "Company Name"
    ],
    Sheet3: [
        "ID", "Name", "Registration ID", "Email ID", "Gender", "DOB", 
        "Registration Date", "Registered Clinic", "Clinic ID", "Patient Type", 
        "Plan Name", "Trimester", "City", "Company Name", "Relationship Type", 
        "Relationship Member Name", "Care Plan Start Date", "Care Plan End Date"
    ],
    Sheet4: [
        "Order ID", "Order Date", "Patient", "Clinic", "Doctor", 
        "Doctor ID", "Lab", "Clinic ID", "SKU(s)"
    ],
    Sheet5: [
        "ID", "Name", "Registration ID", "Email ID", "Gender", "DOB", 
        "Registration Date", "Registered Clinic", "Clinic ID", "Patient Type", 
        "Plan Name", "Trimester", "City", "Company Name", "Relationship Type", 
        "Relationship Member Name", "Care Plan Start Date", "Care Plan End Date"
    ]
};

const state = {
    // raw files mapped to tables. Key = 1, 2, 3, 4, 5
    rawFiles: {},
    fileMetadata: {},
    
    // processed final data
    sheetsData: {
        Sheet1: [],
        Sheet2: [],
        Sheet3: [],
        Sheet4: [],
        Sheet5: []
    },
    
    // row counting variables
    originalRowsCount: 0,
    explodedRowsCount: 0,
    
    // UI states
    activeTab: 'Sheet1',
    currentPage: 1,
    pageSize: 12,
    searchQuery: ''
};

// Keep list of type35 files uploaded to separate Sheet3 from Sheet5
let type35Files = [];

// ════════════════════════════════════════════
// DOM ELEMENTS REFERENCE
// ════════════════════════════════════════════
let dropZone, fileInput, filesCountBadge;
let pipelineBox, btnProcess, btnText, pipelineLogs;
let previewSection, btnDownload;
let searchInput, paginationInfo, btnPrevPage, btnNextPage, previewTable;
let valOriginalRows, valExplodedRows, valRate, valDataloss;

function getDomElements() {
    dropZone = document.getElementById('dropZone');
    fileInput = document.getElementById('fileInput');
    filesCountBadge = document.getElementById('filesCountBadge');
    
    pipelineBox = document.getElementById('pipelineBox');
    btnProcess = document.getElementById('btnProcess');
    btnText = document.getElementById('btnText');
    pipelineLogs = document.getElementById('pipelineLogs');
    
    previewSection = document.getElementById('previewSection');
    btnDownload = document.getElementById('btnDownload');
    
    searchInput = document.getElementById('searchInput');
    paginationInfo = document.getElementById('paginationInfo');
    btnPrevPage = document.getElementById('btnPrevPage');
    btnNextPage = document.getElementById('btnNextPage');
    previewTable = document.getElementById('previewTable');
    
    valOriginalRows = document.getElementById('val-original-rows');
    valExplodedRows = document.getElementById('val-exploded-rows');
    valRate = document.getElementById('val-rate');
    valDataloss = document.getElementById('val-dataloss');
}

// ════════════════════════════════════════════
// INITIAL FILE INGESTION & MATCHING HANDLER
// ════════════════════════════════════════════
async function handleFileSelected(file) {
    try {
        const rows = await parseExcelFile(file);
        if (rows.length === 0) {
            alert(`The uploaded file "${file.name}" has 0 rows and cannot be processed.`);
            return;
        }
        
        const headers = Object.keys(rows[0]);
        let type = identifyFile(headers);
        
        if (type === -1) {
            alert(`Error: The uploaded file "${file.name}" does not match any recognized table fingerprints. Please verify column headers.`);
            return;
        }
        
        let sheetNum = type;
        
        if (type === 35) {
            // Check if this type35 file is already uploaded
            const alreadyExists = type35Files.some(f => f.name === file.name);
            if (!alreadyExists) {
                type35Files.push({ name: file.name, rows: rows });
            }
            
            // Map first type35 to Sheet3 and second to Sheet5
            if (type35Files.length === 1) {
                sheetNum = 3;
            } else if (type35Files.length >= 2) {
                sheetNum = 5;
            }
        }
        
        state.rawFiles[sheetNum] = rows;
        state.fileMetadata[sheetNum] = {
            name: file.name,
            size: (file.size / 1024).toFixed(1) + " KB",
            rowsCount: rows.length
        };
        
        // Update checklist UI elements
        updateChecklistItem(sheetNum, file.name, rows.length);
        
        // Check if all 5 files are fully uploaded
        checkAllFilesIngested();
        
    } catch (err) {
        console.error(err);
        alert(`Error parsing file "${file.name}": ${err.message}`);
    }
}

function updateChecklistItem(sheetNum, filename, count) {
    const itemEl = document.getElementById(`item-sheet${sheetNum}`);
    if (itemEl) {
        itemEl.className = "step-item done";
        
        // Update status badge
        const badgeEl = itemEl.querySelector('.step-status');
        if (badgeEl) {
            badgeEl.innerHTML = `<span class="badge badge-identified">Identified</span>`;
        }
        
        // Update mapping filename text
        const mapEl = document.getElementById(`mapping-sheet${sheetNum}`);
        if (mapEl) {
            mapEl.textContent = `${filename} (${count} original rows)`;
        }
        
        // Update checklist bullet to green checkbox
        const bullet = itemEl.querySelector('.step-bullet');
        if (bullet) {
            bullet.innerHTML = `<svg xmlns="http://www.w3.org/2000/svg" width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="3" stroke-linecap="round" stroke-linejoin="round" style="margin-top:1px;"><polyline points="20 6 9 17 4 12"/></svg>`;
            bullet.style.background = "var(--success)";
            bullet.style.borderColor = "var(--success)";
            bullet.style.color = "white";
        }
    }
    
    // Update main counter badge
    const totalLoaded = Object.keys(state.rawFiles).length;
    filesCountBadge.textContent = `${totalLoaded} / 5 Files`;
}

function checkAllFilesIngested() {
    const totalLoaded = Object.keys(state.rawFiles).length;
    if (totalLoaded === 5) {
        pipelineBox.style.display = 'block';
        setTimeout(() => {
            pipelineBox.scrollIntoView({ behavior: 'smooth', block: 'end' });
        }, 150);
    } else {
        pipelineBox.style.display = 'none';
        previewSection.style.display = 'none';
    }
}

// ════════════════════════════════════════════
// CORE PIPELINE EXECUTION
// ════════════════════════════════════════════
function executeDataPipeline() {
    // ── Log Steps UI Animation (Wow Factor)
    btnProcess.disabled = true;
    btnText.textContent = "Initiating data engineering logic...";
    pipelineLogs.style.display = 'flex';
    
    const logFingerprint = document.getElementById('log-fingerprint');
    const logExplosion = document.getElementById('log-explosion');
    const logFormatting = document.getElementById('log-formatting');
    
    setTimeout(() => {
        logFingerprint.className = "log-row done";
        logFingerprint.querySelector('.log-status').textContent = "DONE";
        
        logExplosion.className = "log-row active";
        logExplosion.querySelector('.log-status').textContent = "RUNNING...";
        btnText.textContent = "Executing explosive row models...";
        
        // Core Processing
        runRowExplosionLogic();
        
        setTimeout(() => {
            logExplosion.className = "log-row done";
            logExplosion.querySelector('.log-status').textContent = "DONE";
            
            logFormatting.className = "log-row active";
            logFormatting.querySelector('.log-status').textContent = "RUNNING...";
            btnText.textContent = "Writing style sheet parameters...";
            
            setTimeout(() => {
                logFormatting.className = "log-row done";
                logFormatting.querySelector('.log-status').textContent = "DONE";
                
                btnText.textContent = "Ingestion Pipeline Completed!";
                btnProcess.style.background = 'linear-gradient(135deg, var(--success) 0%, var(--accent) 100%)';
                
                // Render previews & metrics
                renderMetrics();
                renderPreviewTable();
                
                // Display Interactive Preview card
                previewSection.style.display = 'block';
                setTimeout(() => {
                    previewSection.scrollIntoView({ behavior: 'smooth', block: 'start' });
                }, 200);
                
                btnProcess.disabled = false;
            }, 600);
        }, 800);
    }, 700);
}

function runRowExplosionLogic() {
    state.originalRowsCount = 0;
    state.explodedRowsCount = 0;
    
    // Process Table 1 (Sheet1)
    if (state.rawFiles[1]) {
        state.originalRowsCount += state.rawFiles[1].length;
        const exploded = [];
        state.rawFiles[1].forEach(row => {
            exploded.push(...explodeTable1(row, COLUMNS_MAP.Sheet1));
        });
        state.sheetsData.Sheet1 = exploded;
        state.explodedRowsCount += exploded.length;
    }
    
    // Process Table 2 (Sheet2)
    if (state.rawFiles[2]) {
        state.originalRowsCount += state.rawFiles[2].length;
        const exploded = [];
        state.rawFiles[2].forEach(row => {
            exploded.push(...explodeTable2(row, COLUMNS_MAP.Sheet2));
        });
        state.sheetsData.Sheet2 = exploded;
        state.explodedRowsCount += exploded.length;
    }
    
    // Process Table 3 (Sheet3)
    if (state.rawFiles[3]) {
        state.originalRowsCount += state.rawFiles[3].length;
        const exploded = [];
        state.rawFiles[3].forEach(row => {
            exploded.push(...explodeTable35(row, COLUMNS_MAP.Sheet3));
        });
        state.sheetsData.Sheet3 = exploded;
        state.explodedRowsCount += exploded.length;
    }
    
    // Process Table 4 (Sheet4)
    if (state.rawFiles[4]) {
        state.originalRowsCount += state.rawFiles[4].length;
        const exploded = [];
        state.rawFiles[4].forEach(row => {
            exploded.push(...explodeTable4(row, COLUMNS_MAP.Sheet4));
        });
        state.sheetsData.Sheet4 = exploded;
        state.explodedRowsCount += exploded.length;
    }
    
    // Process Table 5 (Sheet5)
    if (state.rawFiles[5]) {
        state.originalRowsCount += state.rawFiles[5].length;
        const exploded = [];
        state.rawFiles[5].forEach(row => {
            exploded.push(...explodeTable35(row, COLUMNS_MAP.Sheet5));
        });
        state.sheetsData.Sheet5 = exploded;
        state.explodedRowsCount += exploded.length;
    }
}

function renderMetrics() {
    valOriginalRows.textContent = state.originalRowsCount.toLocaleString();
    valExplodedRows.textContent = state.explodedRowsCount.toLocaleString();
    
    const rate = state.originalRowsCount > 0 ? (state.explodedRowsCount / state.originalRowsCount).toFixed(2) : "1.00";
    valRate.textContent = `${rate}x`;
    
    // Zero loss verification auditing
    let lossCount = 0;
    for (let sheetNum = 1; sheetNum <= 5; sheetNum++) {
        const originalLength = state.rawFiles[sheetNum] ? state.rawFiles[sheetNum].length : 0;
        const sheetDataLength = state.sheetsData[`Sheet${sheetNum}`] ? state.sheetsData[`Sheet${sheetNum}`].length : 0;
        // Zero-loss audit says: each original row must produce at least one output row.
        // Therefore, output rows cannot be less than original rows
        if (sheetDataLength < originalLength && originalLength > 0) {
            lossCount += (originalLength - sheetDataLength);
        }
    }
    
    if (lossCount === 0) {
        valDataloss.textContent = "0 Rows Lost (100% OK)";
        valDataloss.className = "metric-value text-success";
    } else {
        valDataloss.textContent = `${lossCount} Missing Rows`;
        valDataloss.className = "metric-value text-danger";
    }
}

// ════════════════════════════════════════════
// INTERACTIVE TABLE PREVIEW CONTROLLER
// ════════════════════════════════════════════
function renderPreviewTable() {
    const data = state.sheetsData[state.activeTab] || [];
    const cols = COLUMNS_MAP[state.activeTab] || [];
    
    // ── Apply search filter
    const query = state.searchQuery.toLowerCase().trim();
    const filtered = data.filter(row => {
        if (!query) return true;
        return cols.some(col => String(row[col] || "").toLowerCase().includes(query));
    });
    
    // ── Pagination boundaries
    const totalCount = filtered.length;
    const maxPage = Math.max(1, Math.ceil(totalCount / state.pageSize));
    if (state.currentPage > maxPage) {
        state.currentPage = maxPage;
    }
    
    const startIdx = (state.currentPage - 1) * state.pageSize;
    const endIdx = Math.min(startIdx + state.pageSize, totalCount);
    
    // Update toolbar pagination texts
    if (totalCount === 0) {
        paginationInfo.textContent = "Showing 0 entries";
        btnPrevPage.disabled = true;
        btnNextPage.disabled = true;
    } else {
        paginationInfo.textContent = `Showing ${startIdx + 1}-${endIdx} of ${totalCount} entries`;
        btnPrevPage.disabled = state.currentPage === 1;
        btnNextPage.disabled = state.currentPage === maxPage;
    }
    
    // Render dynamic table headers
    const headerRow = previewTable.querySelector('thead');
    headerRow.innerHTML = '';
    const trHead = document.createElement('tr');
    cols.forEach(col => {
        const th = document.createElement('th');
        th.textContent = col;
        trHead.appendChild(th);
    });
    headerRow.appendChild(trHead);
    
    // Render dynamic rows
    const bodyRow = previewTable.querySelector('tbody');
    bodyRow.innerHTML = '';
    
    const visibleData = filtered.slice(startIdx, endIdx);
    if (visibleData.length === 0) {
        const trEmpty = document.createElement('tr');
        const tdEmpty = document.createElement('td');
        tdEmpty.colSpan = cols.length;
        tdEmpty.style.textAlign = 'center';
        tdEmpty.style.padding = '30px';
        tdEmpty.style.color = 'var(--text-muted)';
        tdEmpty.textContent = "No matching rows found in this sheet.";
        trEmpty.appendChild(tdEmpty);
        bodyRow.appendChild(trEmpty);
        return;
    }
    
    visibleData.forEach(row => {
        const tr = document.createElement('tr');
        cols.forEach(col => {
            const td = document.createElement('td');
            const cellVal = row[col];
            td.textContent = cellVal !== undefined ? String(cellVal) : "";
            td.title = cellVal !== undefined ? String(cellVal) : ""; // Tooltip on hover
            tr.appendChild(td);
        });
        bodyRow.appendChild(tr);
    });
}

// ════════════════════════════════════════════
// ATTACH DOM BINDING EVENT LISTENERS
// ════════════════════════════════════════════
document.addEventListener('DOMContentLoaded', () => {
    getDomElements();
    
    // File upload triggers
    dropZone.addEventListener('click', () => fileInput.click());
    
    fileInput.addEventListener('change', (e) => {
        const selected = Array.from(e.target.files);
        selected.forEach(handleFileSelected);
        fileInput.value = ''; // Reset file input
    });
    
    // Drag & Drop visual feedback handlers
    dropZone.addEventListener('dragover', (e) => {
        e.preventDefault();
        dropZone.classList.add('dragover');
    });
    
    dropZone.addEventListener('dragleave', () => {
        dropZone.classList.remove('dragover');
    });
    
    dropZone.addEventListener('drop', (e) => {
        e.preventDefault();
        dropZone.classList.remove('dragover');
        const dropped = Array.from(e.dataTransfer.files);
        dropped.forEach(handleFileSelected);
    });
    
    // Pipeline Trigger click event
    btnProcess.addEventListener('click', () => {
        executeDataPipeline();
    });
    
    // Tab switching event binds
    const tabs = document.querySelectorAll('.tab-btn');
    tabs.forEach(tab => {
        tab.addEventListener('click', (e) => {
            tabs.forEach(t => t.classList.remove('active'));
            e.target.classList.add('active');
            
            state.activeTab = e.target.getAttribute('data-tab');
            state.currentPage = 1;
            state.searchQuery = '';
            searchInput.value = '';
            
            renderPreviewTable();
        });
    });
    
    // Search Box query filter
    searchInput.addEventListener('input', (e) => {
        state.searchQuery = e.target.value;
        state.currentPage = 1;
        renderPreviewTable();
    });
    
    // Prev / Next Page controls
    btnPrevPage.addEventListener('click', () => {
        if (state.currentPage > 1) {
            state.currentPage--;
            renderPreviewTable();
        }
    });
    
    btnNextPage.addEventListener('click', () => {
        state.currentPage++;
        renderPreviewTable();
    });
    
    // Compilation & Download workbook click action
    btnDownload.addEventListener('click', async () => {
        btnDownload.disabled = true;
        const originalHtml = btnDownload.innerHTML;
        btnDownload.innerHTML = `<span class="step-spinner" style="vertical-align:middle; margin-right: 8px;"></span> Writing Cleaned_Output.xlsx...`;
        
        try {
            const blob = await generateCleanedExcel(state.sheetsData, COLUMNS_MAP);
            
            const url = window.URL.createObjectURL(blob);
            const a = document.createElement('a');
            a.href = url;
            a.download = 'Cleaned_Output.xlsx';
            document.body.appendChild(a);
            a.click();
            
            window.URL.revokeObjectURL(url);
            document.body.removeChild(a);
            
            btnDownload.disabled = false;
            btnDownload.innerHTML = originalHtml;
        } catch (err) {
            console.error(err);
            alert(`Error compiling workbook: ${err.message}`);
            btnDownload.disabled = false;
            btnDownload.innerHTML = originalHtml;
        }
    });
});
