let globalData = [];
let barChart, pieChart, lineChart;

// Tracking arrays for real-time virtual scroll chunks
let virtualPointerIndex = 0;
const STREAM_CHUNK_SIZE = 50;
let parsedHeadersCache = [];

function activateDashboardWorkspace() {
    document.getElementById('landingPage').classList.add('hidden');
    document.getElementById('workspaceApp').classList.remove('hidden');
    window.scrollTo({ top: 0, behavior: 'instant' });
}

function deactivateDashboardWorkspace() {
    document.getElementById('workspaceApp').classList.add('hidden');
    document.getElementById('landingPage').classList.remove('hidden');
    window.scrollTo({ top: 0, behavior: 'instant' });
}

document.addEventListener('DOMContentLoaded', function() {
    const fileInput = document.getElementById('fileInput');
    if (fileInput) {
        fileInput.addEventListener('change', runDataPipelineEngine);
        console.log("✅ File input event listener attached");
    } else {
        console.error("❌ File input element not found");
    }
});

function runDataPipelineEngine(e) {
    const file = e.target.files[0];
    console.log("📁 File selected:", file?.name);
    if (!file) return;

    const reader = new FileReader();
    reader.onload = function(event) {
        console.log("📖 File read successfully");
        const arrayBuffer = new Uint8Array(event.target.result);
        
        // Parse the workbook cleanly while capturing structured date structures
        const workbook = XLSX.read(arrayBuffer, { type: 'array', cellDates: true, dateNF: 'yyyy-mm-dd' });
        const targetSheet = workbook.Sheets[workbook.SheetNames[0]];
        const jsonPayload = XLSX.utils.sheet_to_json(targetSheet, { defval: "" });

        globalData = jsonPayload;
        document.getElementById('rowCountBadge').innerText = `${jsonPayload.length.toLocaleString()} Records Tracked`;
        console.log("📊 Data pipeline triggered with", jsonPayload.length, "rows");
        
        evaluateGlobalDataset(jsonPayload);
    };
    reader.readAsArrayBuffer(file);
}

function evaluateGlobalDataset(data) {
    if (!data || !data.length) return;

    console.log("📊 Data loaded successfully. Total rows:", data.length);
    const columns = Object.keys(data[0]);
    console.log("📋 Columns detected:", columns);
    parsedHeadersCache = columns;
    const detectedNumericHeaders = [];

    // Check data types dynamically to isolate numerical value sets safely
    columns.forEach(col => {
        let executionHits = 0;
        let testBoundary = Math.min(data.length, 100);
        for (let i = 0; i < testBoundary; i++) {
            let itemVal = String(data[i][col]).replace(/[\$,%\s]/g, '');
            if (itemVal !== "" && !isNaN(Number(itemVal))) {
                executionHits++;
            }
        }
        if (executionHits > testBoundary * 0.5) {
            detectedNumericHeaders.push(col);
        }
    });
    
    console.log("🔢 Numeric columns detected:", detectedNumericHeaders);

    // Run complete computational mapping sequences across 100% of rows
    let computedRevenue = 0, computedExpense = 0, computedPaid = 0, computedPending = 0;

    detectedNumericHeaders.forEach(col => {
        const normalizedString = col.toLowerCase().trim();
        
        const sumTotal = data.reduce((accumulator, currentFieldRow) => {
            let scrubbedNum = String(currentFieldRow[col]).replace(/[\$,%\s]/g, '');
            return accumulator + (Number(scrubbedNum) || 0);
        }, 0);

        if (/(revenue|sales|income|turnover|billing|collected)/.test(normalizedString)) {
            computedRevenue += sumTotal;
        } else if (/(expense|cost|purchase|payout|spending|fees)/.test(normalizedString)) {
            computedExpense += sumTotal;
        } else if (/(paid|received|settled|cleared)/.test(normalizedString)) {
            computedPaid += sumTotal;
        } else if (/(pending|due|balance|unpaid|owed|arrears)/.test(normalizedString)) {
            computedPending += sumTotal;
        }
    });

    console.log("💰 Computed Values:", { computedRevenue, computedExpense, computedPaid, computedPending });
    
    // Populate calculated results into metrics cards
    document.getElementById('totalRevenue').innerText = formatToCurrencyString(computedRevenue);
    document.getElementById('totalExpense').innerText = formatToCurrencyString(computedExpense);
    document.getElementById('paidAmount').innerText = formatToCurrencyString(computedPaid);
    document.getElementById('pendingAmount').innerText = formatToCurrencyString(computedPending);
    
    console.log("✅ Amounts displayed on dashboard");

    // Build charts using cleaned labels and custom layouts
    renderPremiumEnterpriseCharts(data, detectedNumericHeaders, columns);

    // Reset table pointer frames and start data streaming
    virtualPointerIndex = 0;
    document.getElementById('tableHeaderContainerRow').innerHTML = '';
    document.getElementById('tableBodyDataContainer').innerHTML = '';
    
    initializeTableHeader(columns);
    injectTableDataChunk();
    bindViewportScrollListener();
}

function formatToCurrencyString(num) {
    return new Intl.NumberFormat('en-US', { style: 'currency', currency: 'USD', maximumFractionDigits: 0 }).format(num);
}

// Clean date labels to prevent chart text overlapping bugs
function parseCleanLabel(value) {
    if (value instanceof Date) {
        return value.toISOString().split('T')[0];
    }
    if (typeof value === 'string' && value.includes('GMT')) {
        const parsedDate = new Date(value);
        if (!isNaN(parsedDate)) {
            return parsedDate.toISOString().split('T')[0];
        }
    }
    return String(value || "N/A");
}

function renderPremiumEnterpriseCharts(data, numericColumns, columns) {
    // Select up to 12 rows to keep chart spacing clean and readable
    const subsetMaxLimit = Math.min(data.length, 12);
    const chartDataSubset = data.slice(0, subsetMaxLimit);
    
    const heuristicLabelKey = columns.find(c => /(date|name|id|title|customer|product|month)/i.test(c)) || columns[0];
    const cleanLabels = chartDataSubset.map(row => parseCleanLabel(row[heuristicLabelKey]));
    
    const metricValueKey = numericColumns[0] || columns[1];
    const extractionValues = chartDataSubset.map(row => {
        let directValue = String(row[metricValueKey]).replace(/[\$,%\s]/g, '');
        return Number(directValue) || 0;
    });

    // Safely clear out existing active chart context maps
    if (barChart) barChart.destroy();
    if (pieChart) pieChart.destroy();
    if (lineChart) lineChart.destroy();

    const barCtx = document.getElementById('barChart').getContext('2d');
    const pieCtx = document.getElementById('pieChart').getContext('2d');
    const lineCtx = document.getElementById('lineChart').getContext('2d');

    const globalChartThemeOptions = {
        responsive: true,
        maintainAspectRatio: false,
        plugins: {
            legend: {
                display: true,
                labels: { color: '#475569', font: { family: 'Plus Jakarta Sans', size: 12, weight: '500' } }
            },
            tooltip: { padding: 12, backgroundColor: '#0f172a', titleFont: { size: 13 }, bodyFont: { size: 13 } }
        }
    };

    // 1. Bar Chart Setup (Premium Clean Corporate Look)
    barChart = new Chart(barCtx, {
        type: 'bar',
        data: {
            labels: cleanLabels,
            datasets: [{
                label: metricValueKey,
                data: extractionValues,
                backgroundColor: '#2563eb',
                hoverBackgroundColor: '#1d4ed8',
                borderRadius: 6,
                barThickness: 24
            }]
        },
        options: {
            ...globalChartThemeOptions,
            scales: {
                x: { grid: { display: false }, ticks: { color: '#64748b', maxRotation: 0, minRotation: 0 } },
                y: { grid: { color: '#f1f5f9' }, ticks: { color: '#64748b' } }
            }
        }
    });

    // 2. Pie Chart Setup (Premium High-Contrast Doughnut View)
    pieChart = new Chart(pieCtx, {
        type: 'doughnut',
        data: {
            labels: cleanLabels.slice(0, 6),
            datasets: [{
                data: extractionValues.slice(0, 6),
                backgroundColor: ['#2563eb', '#10b981', '#f59e0b', '#ef4444', '#8b5cf6', '#06b6d4'],
                borderWidth: 3,
                borderColor: '#ffffff'
            }]
        },
        options: {
            ...globalChartThemeOptions,
            plugins: {
                ...globalChartThemeOptions.plugins,
                legend: { position: 'right', labels: { color: '#475569', font: { family: 'Plus Jakarta Sans' } } }
            },
            cutout: '72%'
        }
    });

    // 3. Line Chart Setup (Crisp Macro Timeline View)
    lineChart = new Chart(lineCtx, {
        type: 'line',
        data: {
            labels: cleanLabels,
            datasets: [{
                label: metricValueKey,
                data: extractionValues,
                borderColor: '#2563eb',
                borderWidth: 3,
                pointBackgroundColor: '#2563eb',
                pointBorderColor: '#ffffff',
                pointBorderWidth: 2,
                pointRadius: 4,
                tension: 0.25,
                fill: false
            }]
        },
        options: {
            ...globalChartThemeOptions,
            scales: {
                x: { grid: { color: '#f1f5f9' }, ticks: { color: '#64748b', maxRotation: 0, minRotation: 0 } },
                y: { grid: { color: '#f1f5f9' }, ticks: { color: '#64748b' } }
            }
        }
    });
}

// Lazy Scroll Chunk Rendering Matrix for Large Datasets
function initializeTableHeader(headers) {
    const rowHeaderTarget = document.getElementById('tableHeaderContainerRow');
    headers.forEach(headerText => {
        const thElement = document.createElement('th');
        thElement.innerText = headerText;
        rowHeaderTarget.appendChild(thElement);
    });
}

function injectTableDataChunk() {
    const tbodyTarget = document.getElementById('tableBodyDataContainer');
    const maximumChunkCeiling = Math.min(virtualPointerIndex + STREAM_CHUNK_SIZE, globalData.length);
    
    for (let i = virtualPointerIndex; i < maximumChunkCeiling; i++) {
        const rowMetricsData = globalData[i];
        const trElement = document.createElement('tr');
        
        parsedHeadersCache.forEach(headerKey => {
            const tdElement = document.createElement('td');
            let innerValue = rowMetricsData[headerKey];
            
            // Format dates nicely within the table columns as well
            if (innerValue instanceof Date) {
                innerValue = innerValue.toISOString().split('T')[0];
            }
            
            tdElement.innerText = innerValue !== undefined ? innerValue : '';
            trElement.appendChild(tdElement);
        });
        tbodyTarget.appendChild(trElement);
    }
    virtualPointerIndex = maximumChunkCeiling;
}

function bindViewportScrollListener() {
    const scrollerContainerBox = document.getElementById('tableScrollViewport');
    scrollerContainerBox.onscroll = function() {
        // Automatically inject the next data chunk when the user scrolls near the bottom of the container
        if (scrollerContainerBox.scrollTop + scrollerContainerBox.clientHeight >= scrollerContainerBox.scrollHeight - 50) {
            if (virtualPointerIndex < globalData.length) {
                injectTableDataChunk();
            }
        }
    };
}

function triggerFileDownload(blob, filename) {
    // For modern browsers
    if (navigator.msSaveBlob) {
        navigator.msSaveBlob(blob, filename);
        return;
    }
    
    // Create a temporary URL for the blob
    const url = URL.createObjectURL(blob);
    
    // Create and configure the download link
    const link = document.createElement('a');
    link.href = url;
    link.download = filename;
    link.type = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
    
    // Append to body (required for Firefox)
    document.body.appendChild(link);
    
    // Trigger the download
    link.click();
    
    // Clean up
    setTimeout(() => {
        document.body.removeChild(link);
        URL.revokeObjectURL(url);
    }, 100);
}

function downloadDashboardImage() {
    if (!globalData || globalData.length === 0) {
        alert("⚠️ Please upload data first before downloading the dashboard");
        return;
    }
    
    console.log("📥 Dashboard export initiated");
    
    try {
        // Create a summary sheet with KPI metrics
        const summaryData = [
            ["FinanceOS Dashboard Report", new Date().toLocaleDateString()],
            [],
            ["Total Records", globalData.length],
            [],
            ["Revenue", document.getElementById('totalRevenue').innerText],
            ["Expense", document.getElementById('totalExpense').innerText],
            ["Paid Amount", document.getElementById('paidAmount').innerText],
            ["Pending Balance", document.getElementById('pendingAmount').innerText]
        ];
        
        // Create workbook with summary sheet
        const wb = XLSX.utils.book_new();
        const summarySheet = XLSX.utils.aoa_to_sheet(summaryData);
        XLSX.utils.book_append_sheet(wb, summarySheet, "Dashboard Summary");
        
        // Add detailed data sheet
        if (globalData.length > 0) {
            const dataSheet = XLSX.utils.json_to_sheet(globalData);
            XLSX.utils.book_append_sheet(wb, dataSheet, "Detailed Data");
        }
        
        // Generate binary string and create blob
        const wbout = XLSX.write(wb, { bookType: 'xlsx', type: 'binary' });
        const buf = new ArrayBuffer(wbout.length);
        const view = new Uint8Array(buf);
        for (let i = 0; i < wbout.length; i++) {
            view[i] = wbout.charCodeAt(i) & 0xFF;
        }
        
        const blob = new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
        
        // Trigger download
        const filename = `FinanceOS_Dashboard_${new Date().getTime()}.xlsx`;
        triggerFileDownload(blob, filename);
        
        console.log("✅ Dashboard exported successfully");
    } catch (error) {
        console.error("❌ Dashboard export failed:", error);
        alert("Failed to export dashboard. Please check the console.");
    }
}

function downloadExcelDashboard() {
    if (!globalData || globalData.length === 0) {
        alert("⚠️ Please upload data first before downloading");
        return;
    }
    
    console.log("📥 Excel export initiated");
    
    try {
        // Create a new workbook
        const wb = XLSX.utils.book_new();
        
        // Convert the data to a sheet
        const ws = XLSX.utils.json_to_sheet(globalData);
        
        // Set column widths for better visibility
        const colWidths = parsedHeadersCache.map(() => 18);
        ws['!cols'] = colWidths.map(w => ({ wch: w }));
        
        // Add the sheet to the workbook
        XLSX.utils.book_append_sheet(wb, ws, "Financial Data");
        
        // Generate binary string and create blob
        const wbout = XLSX.write(wb, { bookType: 'xlsx', type: 'binary' });
        const buf = new ArrayBuffer(wbout.length);
        const view = new Uint8Array(buf);
        for (let i = 0; i < wbout.length; i++) {
            view[i] = wbout.charCodeAt(i) & 0xFF;
        }
        
        const blob = new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
        
        // Trigger download
        const filename = `FinanceOS_Report_${new Date().getTime()}.xlsx`;
        triggerFileDownload(blob, filename);
        
        console.log("✅ Excel report exported successfully");
    } catch (error) {
        console.error("❌ Excel export failed:", error);
        alert("Failed to export report. Please check the console.");
    }
}

// 3. SECURELY ATTACH EVENT LISTENERS SAFELY ON DOM CONTENT LOAD READY
document.addEventListener("DOMContentLoaded", () => {
    const excelBtn = document.getElementById('downloadExcelBtn');
    const dashboardBtn = document.getElementById('downloadDashboardBtn');

    if (excelBtn) {
        excelBtn.addEventListener('click', downloadExcelDashboard);
    } else {
        console.warn("Element '#downloadExcelBtn' was not found in HTML.");
    }

    if (dashboardBtn) {
        dashboardBtn.addEventListener('click', downloadDashboardImage);
    } else {
        console.warn("Element '#downloadDashboardBtn' was not found in HTML.");
    }
});
function downloadStyledExcel() {
    // 1. Get your HTML table element (Replace 'myTableId' with your actual table ID)
    const table = document.getElementById('myTableId');
    
    // 2. Convert the HTML table to a SheetJS worksheet object
    const workbook = XLSX.utils.table_to_book(table);
    const sheetName = workbook.SheetNames[0];
    const worksheet = workbook.Sheets[sheetName];

    // 3. Define the styles matching your image
    const headerStyle = {
        fill: { fgColor: { rgb: "0B2447" } }, // Dark navy blue background
        font: { color: { rgb: "38BDF8" }, bold: true, name: "Segoe UI", size: 11 }, // Light blue text
        alignment: { horizontal: "center", vertical: "center" },
        border: {
            bottom: { style: "thin", color: { rgb: "1E293B" } }
        }
    };

    const dataStyleLeft = {
        font: { color: { rgb: "FFFFFF" }, name: "Segoe UI", size: 10 }, // White text
        fill: { fgColor: { rgb: "111827" } }, // Dark row background
        alignment: { horizontal: "left", vertical: "center" }
    };

    const dataStyleCenter = {
        font: { color: { rgb: "FFFFFF" }, name: "Segoe UI", size: 10 },
        fill: { fgColor: { rgb: "111827" } },
        alignment: { horizontal: "center", vertical: "center" }
    };

    // 4. Iterate over all cells to apply styles
    const range = XLSX.utils.decode_range(worksheet['!ref']);
    for (let R = range.s.r; R <= range.e.r; ++R) {
        for (let C = range.s.c; C <= range.e.c; ++C) {
            const cellAddress = XLSX.utils.encode_cell({ r: R, c: C });
            if (!worksheet[cellAddress]) continue;

            if (R === 0) {
                // Apply header style to the first row
                worksheet[cellAddress].s = headerStyle;
            } else {
                // Apply data styles (Center-align IDs, Dates, and Statuses; Left-align names)
                if (C === 0 || C === 7 || C === 8 || C === 9) {
                    worksheet[cellAddress].s = dataStyleCenter;
                } else {
                    worksheet[cellAddress].s = dataStyleLeft;
                }
                
                // Optional: Customize specific text colors based on status value (e.g., Active = Green)
                if (C === 9) { // Column J (Status)
                    const val = worksheet[cellAddress].v;
                    if (val === 'Active') {
                        worksheet[cellAddress].s = { ...dataStyleCenter, font: { color: { rgb: "4ADE80" }, bold: true } };
                    } else if (val === 'Overdue') {
                        worksheet[cellAddress].s = { ...dataStyleCenter, font: { color: { rgb: "F87171" }, bold: true } };
                    } else if (val === 'Pending') {
                        worksheet[cellAddress].s = { ...dataStyleCenter, font: { color: { rgb: "FBBF24" }, bold: true } };
                    }
                }
            }
        }
    }

    // 5. Set column widths (wch handles characters width)
    worksheet['!cols'] = [
        { wch: 15 }, // Customer ID
        { wch: 20 }, // Customer Name
        { wch: 18 }, // Loan Type
        { wch: 18 }, // Principal Amount
        { wch: 18 }, // Interest Rate
        { wch: 15 }, // Tenure
        { wch: 15 }, // EMI Amount
        { wch: 15 }, // Start Date
        { wch: 10 }, // Due Day
        { wch: 12 }, // Loan Status
        { wch: 12 }  // EMIs Paid
    ];

}