// Global variables to store parsed sheets
let datasets = {
    cbPending: null,
    cot1: null,
    cot2: null,
    cot3: null
};

// Configurable shift owner names
let shiftNames = {
    a: "Mr. Amal",
    b: "Mr. Baiju",
    c: "Mr. Baiju"
};

// Processed dashboard data
let dashboardData = {
    cbRows: [],          // CB PENDING merged rows with deviation status
    cot3ShiftRows: [],   // COT 3 shift-classified rows
    deptTotals: {},      // Grand totals by department
    metrics: {
        total: 0,
        floor: 0,
        despatch: 0,
        deviated: 0,
        shiftA: 0,
        shiftB: 0,
        shiftC: 0
    }
};

// Map of locations for Despatch Section
const DESPATCH_LOCATIONS = ["BILL", "LOGISTICS", "PACKING"];

// Elements
const btnGenerate = document.getElementById('btn-generate');
const reportDatePicker = document.getElementById('report-date');
const badgeCb = document.getElementById('badge-cb');
const badgeCot1 = document.getElementById('badge-cot1');
const badgeCot2 = document.getElementById('badge-cot2');
const badgeCot3 = document.getElementById('badge-cot3');

// Process Individual Sheet Uploads
function handleIndivFile(inputElement, targetKey) {
    const files = inputElement.files;
    if (!files.length) return;
    processIndivFile(files[0], targetKey);
}

function processIndivFile(file, targetKey) {
    const reader = new FileReader();
    reader.onload = function(e) {
        const data = new Uint8Array(e.target.result);
        try {
            const workbook = XLSX.read(data, {
                type: 'array',
                cellDates: true,
                raw: true
            });
            
            // Extract the first sheet in the workbook
            if (workbook.SheetNames.length === 0) throw new Error("Workbook contains no sheets.");
            const sheetName = workbook.SheetNames[0];
            const rawRows = XLSX.utils.sheet_to_json(workbook.Sheets[sheetName], { defval: null });
            if (rawRows.length === 0) throw new Error(`Sheet "${sheetName}" is empty.`);
            
            // Map to dataset
            datasets[targetKey] = rawRows;
            
            // Update individual upload card UI
            const zoneIdMap = {
                'cbPending': 'cb',
                'cot1': 'cot1',
                'cot2': 'cot2',
                'cot3': 'cot3'
            };
            const shortKey = zoneIdMap[targetKey];
            const card = document.getElementById(`indiv-zone-${shortKey}`);
            const filenameEl = document.getElementById(`filename-${shortKey}`);
            
            if (card) card.classList.add('loaded');
            if (filenameEl) filenameEl.innerText = file.name;

            // Update global badge status
            const badgeIdMap = {
                'cbPending': badgeCb,
                'cot1': badgeCot1,
                'cot2': badgeCot2,
                'cot3': badgeCot3
            };
            updateBadge(badgeIdMap[targetKey], true);
            
            checkReadiness();
        } catch (err) {
            alert(`Error parsing Excel file "${file.name}": ` + err.message);
        }
    };
    reader.readAsArrayBuffer(file);
}

// Initialize individual drag and drop slots
function setupIndivDragDrop() {
    const ids = {
        'cb': 'cbPending',
        'cot1': 'cot1',
        'cot2': 'cot2',
        'cot3': 'cot3'
    };
    Object.keys(ids).forEach(key => {
        const zone = document.getElementById(`indiv-zone-${key}`);
        const fileInput = document.getElementById(`file-${key}`);
        if (!zone || !fileInput) return;
        
        ['dragenter', 'dragover'].forEach(eventName => {
            zone.addEventListener(eventName, (e) => {
                e.preventDefault();
                e.stopPropagation();
                zone.classList.add('dragover');
            }, false);
        });
        
        ['dragleave', 'drop'].forEach(eventName => {
            zone.addEventListener(eventName, (e) => {
                e.preventDefault();
                e.stopPropagation();
                zone.classList.remove('dragover');
            }, false);
        });
        
        zone.addEventListener('drop', (e) => {
            const dt = e.dataTransfer;
            const files = dt.files;
            if (files.length > 0) {
                fileInput.files = files;
                processIndivFile(files[0], ids[key]);
            }
        }, false);
    });
}

// Run setup after page load
window.addEventListener('DOMContentLoaded', () => {
    setupIndivDragDrop();
});



function updateBadge(badgeElement, loaded) {
    if (loaded) {
        badgeElement.classList.remove('missing');
        badgeElement.classList.add('loaded');
    } else {
        badgeElement.classList.remove('loaded');
        badgeElement.classList.add('missing');
    }
}

function checkReadiness() {
    const allLoaded = datasets.cbPending && datasets.cot1 && datasets.cot2 && datasets.cot3;
    if (allLoaded) {
        btnGenerate.disabled = false;
        reportDatePicker.disabled = false;
        // Auto detect reporting date
        autoDetectReportDate();
    } else {
        btnGenerate.disabled = true;
        reportDatePicker.disabled = true;
    }
}

// Clean and convert Excel JobCardNum
function normalizeJobCard(val) {
    if (val === null || val === undefined) return "";
    return String(val).replace(/M-/i, "").trim();
}

// Parse dates dynamically (handles strings, numeric, and Date instances)
function parseDate(val) {
    if (val instanceof Date) return val;
    if (typeof val === 'number') {
        // Excel serial date to JS Date
        let utc_days = Math.floor(val - 25569);
        let utc_value = utc_days * 86400;
        let date = new Date(utc_value * 1000);
        let frac = val - Math.floor(val) + 0.0000001;
        let secs = Math.floor(86400 * frac);
        date.setHours(Math.floor(secs / 3600));
        date.setMinutes(Math.floor(secs / 60) % 60);
        date.setSeconds(secs % 60);
        return date;
    }
    if (typeof val === 'string' && val.trim() !== '') {
        let d = new Date(val);
        if (!isNaN(d.getTime())) return d;
        
        // Match dd/mm/yyyy hh:mm or similar
        let parts = val.match(/^(\d{1,2})[/-](\d{1,2})[/-](\d{4})\s*(\d{1,2})?:?(\d{2})?:?(\d{2})?/);
        if (parts) {
            let day = parseInt(parts[1]);
            let month = parseInt(parts[2]) - 1;
            let year = parseInt(parts[3]);
            let hour = parts[4] ? parseInt(parts[4]) : 0;
            let min = parts[5] ? parseInt(parts[5]) : 0;
            let sec = parts[6] ? parseInt(parts[6]) : 0;
            return new Date(year, month, day, hour, min, sec);
        }
    }
    return null;
}

// Auto detect target date from matching COT 3 dispatch datetime
function autoDetectReportDate() {
    if (!datasets.cot3 || !datasets.cbPending) return;
    
    // Find unique job cards in CB PENDING
    const cbJobs = new Set(datasets.cbPending.map(r => normalizeJobCard(r.JobCardNum)).filter(x => x !== ""));
    
    // Find dispatch dates for matching jobs
    let dates = [];
    datasets.cot3.forEach(row => {
        const job = normalizeJobCard(row.JobCardNum);
        if (cbJobs.has(job) && row.ActualDispatchDateTime) {
            const d = parseDate(row.ActualDispatchDateTime);
            if (d) dates.push(d);
        }
    });

    if (dates.length > 0) {
        // Find maximum date (latest)
        const maxDate = new Date(Math.max.apply(null, dates));
        // Format to YYYY-MM-DD for picker
        const year = maxDate.getFullYear();
        const month = String(maxDate.getMonth() + 1).padStart(2, '0');
        const day = String(maxDate.getDate()).padStart(2, '0');
        reportDatePicker.value = `${year}-${month}-${day}`;
    } else {
        // Fallback to today
        const today = new Date();
        const year = today.getFullYear();
        const month = String(today.getMonth() + 1).padStart(2, '0');
        const day = String(today.getDate()).padStart(2, '0');
        reportDatePicker.value = `${year}-${month}-${day}`;
    }
}

// Calculate the deviations and run the query
btnGenerate.addEventListener('click', () => {
    processData();
    renderDashboard();
});

function processData() {
    // 1. Build lookup maps for COT sheets
    const mapCOT1 = {};
    const mapCOT2 = {};
    const mapCOT3 = {};

    datasets.cot1.forEach(r => {
        const job = normalizeJobCard(r.JobCardNum);
        if (job) mapCOT1[job] = String(r['model to opaque cutt of deviated'] || "").trim().toUpperCase();
    });

    datasets.cot2.forEach(r => {
        const job = normalizeJobCard(r.JobCardNum);
        if (job) mapCOT2[job] = String(r['model to opaque cutt of deviated'] || "").trim().toUpperCase();
    });

    datasets.cot3.forEach(r => {
        const job = normalizeJobCard(r.JobCardNum);
        if (job) mapCOT3[job] = String(r['model to opaque cutt of deviated'] || "").trim().toUpperCase();
    });

    // 2. Process CB PENDING (CB PENDING -1 and -2)
    dashboardData.cbRows = [];
    dashboardData.metrics = {
        total: 0,
        floor: 0,
        despatch: 0,
        deviated: 0,
        shiftA: 0,
        shiftB: 0,
        shiftC: 0
    };
    dashboardData.deptTotals = {};

    datasets.cbPending.forEach(row => {
        const loc = String(row.LastScanningLocation || "").trim();
        // Power Query filter: [LastScanningLocation] <> null and [LastScanningLocation] <> ""
        if (!loc) return;

        const job = normalizeJobCard(row.JobCardNum);
        const teeth = parseInt(row.TeethCount) || 0;
        
        // Calculate deviation counts
        const dev1 = mapCOT1[job] === "YES";
        const dev2 = mapCOT2[job] === "YES";
        const dev3 = mapCOT3[job] === "YES";
        
        let countYes = 0;
        if (dev1) countYes++;
        if (dev2) countYes++;
        if (dev3) countYes++;

        // Custom label: Yes (count=1), 1 (count>1), 0 (count=0)
        let customVal = 0;
        if (countYes === 1) customVal = "Yes";
        else if (countYes > 1) customVal = 1;

        // Check if despatch or production floor
        const isDespatch = DESPATCH_LOCATIONS.some(kw => loc.toUpperCase().includes(kw));

        const processedRow = {
            JobCardNum: row.JobCardNum,
            JobCardNum_Clean: job,
            TeethCount: teeth,
            LastScanningLocation: loc,
            COT1: mapCOT1[job] || "NO",
            COT2: mapCOT2[job] || "NO",
            COT3: mapCOT3[job] || "NO",
            Custom: customVal,
            IsDespatch: isDespatch
        };

        dashboardData.cbRows.push(processedRow);
        
        // Aggregate totals
        dashboardData.metrics.total += teeth;
        if (isDespatch) {
            dashboardData.metrics.despatch += teeth;
        } else {
            dashboardData.metrics.floor += teeth;
        }

        if (customVal !== 0) {
            dashboardData.metrics.deviated += teeth;
        }

        // Group by department
        if (!dashboardData.deptTotals[loc]) {
            dashboardData.deptTotals[loc] = 0;
        }
        dashboardData.deptTotals[loc] += teeth;
    });

    // 3. Process Shifts (COT 3 (2))
    // Get target date from picker
    const reportDateStr = reportDatePicker.value;
    const today = new Date(reportDateStr + 'T00:00:00');
    const yesterday = new Date(today.getTime() - 24 * 60 * 60 * 1000);

    // Shift boundary timestamps
    const aShiftStart = new Date(today.getFullYear(), today.getMonth(), today.getDate(), 6, 0, 0);
    const aShiftEnd = new Date(today.getFullYear(), today.getMonth(), today.getDate(), 9, 0, 0);
    const cShiftStart = new Date(yesterday.getFullYear(), yesterday.getMonth(), yesterday.getDate(), 23, 0, 0);
    const cShiftEnd = new Date(today.getFullYear(), today.getMonth(), today.getDate(), 6, 0, 0);

    // Create lookup mapping of JobCard -> Custom value from CB PENDING
    const cbCustomMap = {};
    const cbJobsSet = new Set();
    dashboardData.cbRows.forEach(r => {
        cbCustomMap[r.JobCardNum_Clean] = r.Custom;
        cbJobsSet.add(r.JobCardNum_Clean);
    });

    dashboardData.cot3ShiftRows = [];
    datasets.cot3.forEach(row => {
        const job = normalizeJobCard(row.JobCardNum);
        // Filter: present in CB PENDING
        if (!cbJobsSet.has(job)) return;

        // Filter: CB PENDING -1 Custom value == 0 (no deviations in model to opaque)
        if (cbCustomMap[job] !== 0) return;

        const teeth = parseInt(row.TeethCount) || 0;
        const dt = parseDate(row.ActualDispatchDateTime);
        
        if (!dt) return;

        // Classify shift
        let shiftName = "B SHIFT";
        if (dt >= aShiftStart && dt < aShiftEnd) {
            shiftName = "A SHIFT";
            dashboardData.metrics.shiftA += teeth;
        } else if (dt >= cShiftStart && dt < cShiftEnd) {
            shiftName = "C SHIFT";
            dashboardData.metrics.shiftC += teeth;
        } else {
            dashboardData.metrics.shiftB += teeth;
        }

        dashboardData.cot3ShiftRows.push({
            JobCardNum: row.JobCardNum,
            JobCardNum_Clean: job,
            TeethCount: teeth,
            ActualDispatchDateTime: dt,
            Shift: shiftName,
            LASTSCANNINGEMPLOYEE: row.LASTSCANNINGEMPLOYEE || "",
            ProductName: row.ProductName || "",
            PatientName: row.PatientName || ""
        });
    });
}

function renderDashboard() {
    // Reveal Dashboard Section
    document.getElementById('dashboard-section').style.display = 'block';
    
    // Render the Full Report
    renderFullReport();

    // Scroll to results
    document.getElementById('dashboard-section').scrollIntoView({ behavior: 'smooth' });
}

// Helpers
function escapeHtml(str) {
    if (str === null || str === undefined) return '';
    return String(str)
        .replace(/&/g, "&amp;")
        .replace(/</g, "&lt;")
        .replace(/>/g, "&gt;")
        .replace(/"/g, "&quot;")
        .replace(/'/g, "&#039;");
}

function formatDate(date) {
    if (!date) return '';
    const yyyy = date.getFullYear();
    const mm = String(date.getMonth() + 1).padStart(2, '0');
    const dd = String(date.getDate()).padStart(2, '0');
    const hh = String(date.getHours()).padStart(2, '0');
    const min = String(date.getMinutes()).padStart(2, '0');
    return `${dd}-${mm}-${yyyy} ${hh}:${min}`;
}

// Render Printable Full Report with summaries and complete detailed lists
function renderFullReport() {
    // 1. Report Date
    const reportDateStr = reportDatePicker.value;
    // Format to dd-mm-yyyy for display
    let dispDate = reportDateStr;
    if (reportDateStr) {
        const parts = reportDateStr.split('-');
        if (parts.length === 3) dispDate = `${parts[2]}.${parts[1]}.${parts[0]}`;
    }
    const subtitleEl = document.getElementById('print-report-subtitle');
    if (subtitleEl) {
        subtitleEl.innerText = `AS ON 08.30 AM - ${dispDate}`;
    }
    
    // Update shift names in case they were edited inline
    const elA = document.getElementById('print-name-shift-a');
    const elB = document.getElementById('print-name-shift-b');
    const elC = document.getElementById('print-name-shift-c');
    if (elA) elA.innerText = shiftNames.a;
    if (elB) elB.innerText = shiftNames.b;
    if (elC) elC.innerText = shiftNames.c;
    
    // 2. Department table
    const printDeptBody = document.getElementById('print-dept-table-body');
    printDeptBody.innerHTML = '';
    const sortedDepts = Object.keys(dashboardData.deptTotals).sort((a, b) => a.localeCompare(b));
    let srNo = 1;
    sortedDepts.forEach(dept => {
        const count = dashboardData.deptTotals[dept];
        printDeptBody.innerHTML += `
            <tr>
                <td style="text-align: center;">${srNo++}</td>
                <td>${escapeHtml(dept).toUpperCase()}</td>
                <td class="text-right font-bold text-blue-column">${count}</td>
            </tr>
        `;
    });

    // 3. Summary card values in printable report
    document.getElementById('print-val-total').innerText = dashboardData.metrics.total;
    document.getElementById('print-val-floor').innerText = dashboardData.metrics.floor;
    document.getElementById('print-val-despatch').innerText = dashboardData.metrics.despatch;
    document.getElementById('print-val-deviated').innerText = dashboardData.metrics.deviated;
    document.getElementById('print-val-shift-b').innerText = dashboardData.metrics.shiftB;
    document.getElementById('print-val-shift-c').innerText = dashboardData.metrics.shiftC;
    document.getElementById('print-val-shift-a').innerText = dashboardData.metrics.shiftA;

    // 4. Details: Model to Opaque Deviated
    const printTableDeviated = document.getElementById('print-table-deviated').querySelector('tbody');
    printTableDeviated.innerHTML = '';
    const devRows = dashboardData.cbRows.filter(r => r.Custom !== 0);
    document.getElementById('print-detail-deviated-count').innerText = `${devRows.length} jobs, ${dashboardData.metrics.deviated} teeth`;
    
    devRows.forEach(r => {
        printTableDeviated.innerHTML += `
            <tr>
                <td>${escapeHtml(r.JobCardNum)}</td>
                <td class="text-right font-bold">${r.TeethCount}</td>
                <td>${escapeHtml(r.LastScanningLocation)}</td>
                <td>${escapeHtml(r.COT1)}</td>
                <td>${escapeHtml(r.COT2)}</td>
                <td>${escapeHtml(r.COT3)}</td>
            </tr>
        `;
    });

    // 5. Details: Shift A
    const printTableShiftA = document.getElementById('print-table-shift-a').querySelector('tbody');
    printTableShiftA.innerHTML = '';
    const shiftARows = dashboardData.cot3ShiftRows.filter(r => r.Shift === 'A SHIFT');
    document.getElementById('print-detail-shift-a-count').innerText = `${shiftARows.length} jobs, ${dashboardData.metrics.shiftA} teeth`;
    shiftARows.forEach(r => {
        printTableShiftA.innerHTML += `
            <tr>
                <td>${escapeHtml(r.JobCardNum)}</td>
                <td class="text-right font-bold">${r.TeethCount}</td>
                <td>${escapeHtml(formatDate(r.ActualDispatchDateTime))}</td>
                <td>${escapeHtml(r.LASTSCANNINGEMPLOYEE)}</td>
                <td>${escapeHtml(r.ProductName)}</td>
            </tr>
        `;
    });

    // 6. Details: Shift B
    const printTableShiftB = document.getElementById('print-table-shift-b').querySelector('tbody');
    printTableShiftB.innerHTML = '';
    const shiftBRows = dashboardData.cot3ShiftRows.filter(r => r.Shift === 'B SHIFT');
    document.getElementById('print-detail-shift-b-count').innerText = `${shiftBRows.length} jobs, ${dashboardData.metrics.shiftB} teeth`;
    shiftBRows.forEach(r => {
        printTableShiftB.innerHTML += `
            <tr>
                <td>${escapeHtml(r.JobCardNum)}</td>
                <td class="text-right font-bold">${r.TeethCount}</td>
                <td>${escapeHtml(formatDate(r.ActualDispatchDateTime))}</td>
                <td>${escapeHtml(r.LASTSCANNINGEMPLOYEE)}</td>
                <td>${escapeHtml(r.ProductName)}</td>
            </tr>
        `;
    });

    // 7. Details: Shift C
    const printTableShiftC = document.getElementById('print-table-shift-c').querySelector('tbody');
    printTableShiftC.innerHTML = '';
    const shiftCRows = dashboardData.cot3ShiftRows.filter(r => r.Shift === 'C SHIFT');
    document.getElementById('print-detail-shift-c-count').innerText = `${shiftCRows.length} jobs, ${dashboardData.metrics.shiftC} teeth`;
    shiftCRows.forEach(r => {
        printTableShiftC.innerHTML += `
            <tr>
                <td>${escapeHtml(r.JobCardNum)}</td>
                <td class="text-right font-bold">${r.TeethCount}</td>
                <td>${escapeHtml(formatDate(r.ActualDispatchDateTime))}</td>
                <td>${escapeHtml(r.LASTSCANNINGEMPLOYEE)}</td>
                <td>${escapeHtml(r.ProductName)}</td>
            </tr>
        `;
    });

    // 8. Details: Despatch Pending
    const printTableDespatch = document.getElementById('print-table-despatch').querySelector('tbody');
    printTableDespatch.innerHTML = '';
    const despatchRows = dashboardData.cbRows.filter(r => r.IsDespatch);
    document.getElementById('print-detail-despatch-count').innerText = `${despatchRows.length} jobs, ${dashboardData.metrics.despatch} teeth`;
    despatchRows.forEach(r => {
        printTableDespatch.innerHTML += `
            <tr>
                <td>${escapeHtml(r.JobCardNum)}</td>
                <td class="text-right font-bold">${r.TeethCount}</td>
                <td>${escapeHtml(r.LastScanningLocation)}</td>
            </tr>
        `;
    });
}

// Download printable report as PNG image
function downloadReportAsImage() {
    const reportElement = document.querySelector('.full-report-paper');
    if (!reportElement) {
        alert("Report element not found.");
        return;
    }

    // Add loading indicator to button
    const btn = document.querySelector('button[onclick="downloadReportAsImage()"]');
    let originalText = "";
    if (btn) {
        originalText = btn.innerHTML;
        btn.disabled = true;
        btn.innerHTML = '<i class="fa-solid fa-spinner fa-spin"></i> Generating Image...';
    }

    // Temporarily hide the page breaks and details sections
    const elementsToHide = reportElement.querySelectorAll('.page-break, .report-details-section');
    elementsToHide.forEach(el => {
        el.style.display = 'none';
    });

    // Brief timeout to let the loader render on the button
    setTimeout(() => {
        const reportDateStr = reportDatePicker.value || new Date().toISOString().split('T')[0];
        let dispDate = reportDateStr;
        if (reportDateStr) {
            const parts = reportDateStr.split('-');
            if (parts.length === 3) {
                dispDate = `${parts[2]}-${parts[1]}-${parts[0]}`;
            }
        }
        const filename = `C&B_Pending_Report_${dispDate}.png`;

        // html2canvas configurations for high quality
        const options = {
            scale: 2, // 2x resolution for crispness
            useCORS: true,
            allowTaint: true,
            backgroundColor: '#ffffff',
            logging: false,
            windowWidth: reportElement.scrollWidth,
            windowHeight: reportElement.scrollHeight
        };

        html2canvas(reportElement, options).then(canvas => {
            const link = document.createElement('a');
            link.download = filename;
            link.href = canvas.toDataURL('image/png');
            document.body.appendChild(link);
            link.click();
            document.body.removeChild(link);

            // Restore hidden elements
            elementsToHide.forEach(el => {
                el.style.display = '';
            });

            if (btn) {
                btn.disabled = false;
                btn.innerHTML = originalText;
            }
        }).catch(err => {
            console.error("Error generating image:", err);
            alert("Error generating image: " + err.message);
            
            // Restore hidden elements in case of error
            elementsToHide.forEach(el => {
                el.style.display = '';
            });

            if (btn) {
                btn.disabled = false;
                btn.innerHTML = originalText;
            }
        });
    }, 150);
}

// Download processed report data to an Excel workbook
function downloadReportAsExcel() {
    const reportDateStr = reportDatePicker.value || new Date().toISOString().split('T')[0];
    let dispDate = reportDateStr;
    if (reportDateStr) {
        const parts = reportDateStr.split('-');
        if (parts.length === 3) {
            dispDate = `${parts[2]}-${parts[1]}-${parts[0]}`;
        }
    }
    const filename = `C&B_Pending_Report_${dispDate}.xlsx`;

    // 1. Create a new workbook
    const wb = XLSX.utils.book_new();

    // 2. Prepare Department Summary Sheet
    const deptData = [];
    const sortedDepts = Object.keys(dashboardData.deptTotals).sort((a, b) => a.localeCompare(b));
    sortedDepts.forEach(dept => {
        deptData.push({
            "Department": dept.toUpperCase(),
            "Grand Total (Teeth)": dashboardData.deptTotals[dept]
        });
    });
    // Add total row
    deptData.push({
        "Department": "GRAND TOTAL",
        "Grand Total (Teeth)": dashboardData.metrics.total
    });
    const wsDept = XLSX.utils.json_to_sheet(deptData);
    XLSX.utils.book_append_sheet(wb, wsDept, "Department Summary");

    // 3. Prepare Model to Opaque Deviations Sheet
    const devRows = dashboardData.cbRows.filter(r => r.Custom !== 0);
    const devData = devRows.map(r => ({
        "Job Card Number": r.JobCardNum,
        "Teeth Count": r.TeethCount,
        "Department": r.LastScanningLocation,
        "COT 1": r.COT1,
        "COT 2": r.COT2,
        "COT 3": r.COT3
    }));
    const wsDev = XLSX.utils.json_to_sheet(devData);
    XLSX.utils.book_append_sheet(wb, wsDev, "Model-Opaque Deviated");

    // 4. Prepare Shift Deviations Sheet
    const shiftData = dashboardData.cot3ShiftRows.map(r => ({
        "Job Card Number": r.JobCardNum,
        "Teeth Count": r.TeethCount,
        "Dispatch Date & Time": formatDate(r.ActualDispatchDateTime),
        "Shift": r.Shift,
        "Employee": r.LASTSCANNINGEMPLOYEE,
        "Product Name": r.ProductName
    }));
    const wsShifts = XLSX.utils.json_to_sheet(shiftData);
    XLSX.utils.book_append_sheet(wb, wsShifts, "Shift Deviations");

    // 5. Prepare Despatch Pending Sheet
    const despatchRows = dashboardData.cbRows.filter(r => r.IsDespatch);
    const despatchData = despatchRows.map(r => ({
        "Job Card Number": r.JobCardNum,
        "Teeth Count": r.TeethCount,
        "Department": r.LastScanningLocation
    }));
    const wsDespatch = XLSX.utils.json_to_sheet(despatchData);
    XLSX.utils.book_append_sheet(wb, wsDespatch, "Despatch Pending");

    // 6. Write and trigger download
    XLSX.writeFile(wb, filename);
}

// Copy summary report image to clipboard
function copyReportAsImage() {
    const reportElement = document.querySelector('.full-report-paper');
    if (!reportElement) {
        alert("Report element not found.");
        return;
    }

    // Add loading indicator to button
    const btn = document.querySelector('button[onclick="copyReportAsImage()"]');
    let originalText = "";
    if (btn) {
        originalText = btn.innerHTML;
        btn.disabled = true;
        btn.innerHTML = '<i class="fa-solid fa-spinner fa-spin"></i> Copying...';
    }

    // Temporarily hide the page breaks and details sections
    const elementsToHide = reportElement.querySelectorAll('.page-break, .report-details-section');
    elementsToHide.forEach(el => {
        el.style.display = 'none';
    });

    // Brief timeout to let the loader render on the button
    setTimeout(() => {
        // html2canvas configurations for high quality
        const options = {
            scale: 2, // 2x resolution for crispness
            useCORS: true,
            allowTaint: true,
            backgroundColor: '#ffffff',
            logging: false,
            windowWidth: reportElement.scrollWidth,
            windowHeight: reportElement.scrollHeight
        };

        html2canvas(reportElement, options).then(canvas => {
            canvas.toBlob(blob => {
                if (!blob) {
                    throw new Error("Failed to generate image blob.");
                }
                
                // Copy the PNG blob to the clipboard using modern Clipboard API
                navigator.clipboard.write([
                    new ClipboardItem({ 'image/png': blob })
                ]).then(() => {
                    // Restore elements
                    elementsToHide.forEach(el => {
                        el.style.display = '';
                    });

                    if (btn) {
                        btn.innerHTML = '<i class="fa-solid fa-check"></i> Image Copied!';
                        setTimeout(() => {
                            btn.disabled = false;
                            btn.innerHTML = originalText;
                        }, 2000);
                    }
                }).catch(err => {
                    throw err;
                });
            }, 'image/png');
        }).catch(err => {
            console.error("Error copying image:", err);
            alert("Error copying image: " + err.message);
            
            // Restore hidden elements in case of error
            elementsToHide.forEach(el => {
                el.style.display = '';
            });

            if (btn) {
                btn.disabled = false;
                btn.innerHTML = originalText;
            }
        });
    }, 150);
}

// Update shift owner name globally and synchronously in UI
function updateShiftName(shiftKey, newName) {
    shiftNames[shiftKey] = newName.trim();
    const el = document.getElementById(`print-name-shift-${shiftKey}`);
    if (el) {
        el.innerText = newName.trim();
    }
}


