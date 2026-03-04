/*
 * Sales Command Centre JavaScript
 *
 * Provides basic XLSX import/export functionality entirely in the browser.
 * Allows users to upload an Excel workbook, view and edit sheets, then
 * download an updated version. Designed to run as a static site (e.g. on
 * GitHub Pages) without any backend dependencies.
 */

// References to DOM elements
const fileInput = document.getElementById('file-input');
const sheetSelect = document.getElementById('sheet-select');
const tableContainer = document.getElementById('table-container');
const downloadBtn = document.getElementById('download-btn');
const statusEl = document.getElementById('status');

// Loaded workbook state
let workbook = null;
let currentSheetName = null;

// Tracks which column indices should be interpreted as currency. This is
// recalculated whenever a sheet is rendered. When extracting data,
// cells in these columns will be parsed back to numbers.
let currentCurrencyColumns = [];

// Tracks the index of the column that represents a pipeline timeline. When
// detected, cells in this column will be rendered as <select> elements
// with a predefined set of timeline options. Defaults to -1 when not found.
let timelineColumnIndex = -1;

// Define the allowed timeline options. The order here dictates the order
// they will appear in the dropdown and implicitly the "urgency" if the
// user wishes to sort by this later (earlier options appear first).
const timelineOptions = [
    'This Quarter',
    'Next Quarter',
    'This Year',
    'Not Known'
];

/**
 * Convert an array of arrays into an HTML table. Each cell will be
 * contenteditable to allow simple editing in the browser.
 * @param {Array[]} data Two-dimensional array representing the sheet.
 */
function renderTable(data) {
    const table = document.createElement('table');
    const thead = document.createElement('thead');
    const tbody = document.createElement('tbody');

    // Header row if data includes header (optional; we just render everything)
    if (data.length > 0) {
        const headerRow = document.createElement('tr');
        // Determine which columns contain monetary values by inspecting
        // the header labels. A small set of keywords (e.g. "value", "gp",
        // "sales", "revenue", "potential", "total") is used for detection.
        currentCurrencyColumns = [];
        // Reset timeline detection for this sheet. Only one timeline
        // column is expected (if any). A value of -1 means not found.
        timelineColumnIndex = -1;

        // Keywords used to detect currency columns.  In addition to the
        // original set (value, gp, sales, revenue, potential, total) we
        // include terms like "sell", "estimated", "annual" and
        // "current" to catch more monetary columns (e.g. "Current Annual
        // Sell", "Estimated Annual Potential").  We avoid adding
        // keywords that might catch percentages (e.g. "gp %").  All
        // comparisons are done on lower‑cased strings.
        const currencyKeywords = [
            'value',
            'gp',
            'sales',
            'revenue',
            'potential',
            'total',
            'sell',
            'estimated',
            'annual',
            'current'
        ];

        // Keywords whose cell text should be accented to stand out on the
        // dashboard.  These typically correspond to the column and row
        // labels in a dashboard view (e.g. "move deal", "grow account",
        // "create opportunity", "priority deals", "value", "next step").
        // They are lower‑cased for easy comparison.
        const accentKeywords = [
            'move deal',
            'grow account',
            'create opportunity',
            'priority deals',
            'value',
            'next step'
        ];
        // Convert the header row into lower-case strings for easy comparison
        const headerCells = data[0].map(cell => {
            const text = (cell || '').toString().toLowerCase();
            return text;
        });
        // Detect currency and timeline columns based on header text
        headerCells.forEach((headerText, idx) => {
            if (currencyKeywords.some(keyword => headerText.includes(keyword))) {
                currentCurrencyColumns.push(idx);
            }
            if (timelineColumnIndex === -1 && headerText.includes('timeline')) {
                timelineColumnIndex = idx;
            }
        });

        data[0].forEach((cell, i) => {
            const th = document.createElement('th');
            th.textContent = cell === undefined ? '' : cell;
            // Apply accent styling if this header contains one of the
            // accent keywords (case‑insensitive). We use includes() to
            // match phrases appearing within the cell (e.g. "Move Deal:")
            // rather than requiring an exact match. Trimming ensures we
            // remove leading/trailing whitespace before comparison.
            const headerLower = String(cell || '').toLowerCase().trim();
            if (accentKeywords.some(keyword => headerLower.includes(keyword))) {
                th.classList.add('accent-cell');
            }
            headerRow.appendChild(th);
        });
        thead.appendChild(headerRow);
    }

    // Body rows (skip first if considered header)
    for (let rowIndex = 1; rowIndex < data.length; rowIndex++) {
        const row = document.createElement('tr');
        data[rowIndex].forEach((cell, colIndex) => {
            const td = document.createElement('td');
            // Timeline columns are rendered as select dropdowns rather than
            // editable text. This makes it easy to pick a standard timeline
            // value and reduces input errors. We check that the column is
            // the detected timeline column and that it is not the header row.
            if (colIndex === timelineColumnIndex) {
                // Create a select element with the pre-defined options
                const select = document.createElement('select');
                timelineOptions.forEach(optText => {
                    const opt = document.createElement('option');
                    opt.value = optText;
                    opt.textContent = optText;
                    select.appendChild(opt);
                });
                // Default the select's value to the existing cell value if possible
                const existing = cell === undefined ? '' : String(cell);
                if (timelineOptions.includes(existing)) {
                    select.value = existing;
                }
                // When the user changes the dropdown, update the sheet data
                select.addEventListener('change', () => {
                    // Reflect change into the worksheet immediately
                    updateCurrentSheet();
                });
                td.appendChild(select);
            } else {
                // For all other columns, make the cell editable. Use contenteditable
                // so that the user can type directly into the cell. For currency
                // columns we display the number with a GBP currency format.
                td.contentEditable = true;
                if (currentCurrencyColumns.includes(colIndex)) {
                    const raw = cell === undefined ? '' : cell;
                    const numeric = parseFloat(String(raw).replace(/[^0-9.-]+/g, ''));
                    if (!isNaN(numeric)) {
                        td.textContent = numeric.toLocaleString('en-GB', { style: 'currency', currency: 'GBP' });
                    } else {
                        td.textContent = raw;
                    }
                } else {
                    td.textContent = cell === undefined ? '' : cell;
                }
                // Apply accent styling if the cell text contains one of the
                // accent keywords.  We check for keyword inclusion rather than
                // exact equality so phrases like "Move Deal:" are matched.
                const cellLower = (cell === undefined ? '' : String(cell)).toLowerCase().trim();
                if (accentKeywords.some(keyword => cellLower.includes(keyword))) {
                    td.classList.add('accent-cell');
                }
                // Update the sheet whenever the user types in a cell
                td.addEventListener('input', () => {
                    updateCurrentSheet();
                });
            }
            row.appendChild(td);
        });
        tbody.appendChild(row);
    }

    table.appendChild(thead);
    table.appendChild(tbody);
    tableContainer.innerHTML = '';
    tableContainer.appendChild(table);
}

/**
 * Read the currently displayed table back into an array of arrays. This
 * converts DOM content back into raw data suitable for XLSX.
 * @returns {Array[]} Two-dimensional array of cell values.
 */
function extractTableData() {
    const table = tableContainer.querySelector('table');
    if (!table) return [];
    const rows = Array.from(table.querySelectorAll('tr'));
    return rows.map((row, rowIndex) => {
        return Array.from(row.querySelectorAll('th,td')).map((cell, colIndex) => {
            // Extract the value from either a select (for timeline columns) or the cell text.
            let val;
            const select = cell.querySelector('select');
            if (select) {
                val = select.value;
            } else {
                val = cell.textContent;
            }
            // For body rows (rowIndex > 0), convert currency-formatted strings back to numbers.
            if (rowIndex > 0 && currentCurrencyColumns.includes(colIndex)) {
                const numeric = parseFloat(val.replace(/[^0-9.-]+/g, ''));
                return isNaN(numeric) ? val : numeric;
            }
            return val;
        });
    });
}

/**
 * Display a sheet by name from the loaded workbook.
 * @param {string} sheetName Name of the sheet to display.
 */
function displaySheet(sheetName) {
    if (!workbook) return;
    const worksheet = workbook.Sheets[sheetName];
    if (!worksheet) return;
    currentSheetName = sheetName;

    // Convert worksheet to array-of-arrays. Use header row as first row.
    const data = XLSX.utils.sheet_to_json(worksheet, { header: 1 });
    renderTable(data);
    statusEl.textContent = `Viewing sheet: ${sheetName}`;
}

/**
 * Update workbook data for the current sheet using the values from the table.
 */
function updateCurrentSheet() {
    if (!workbook || !currentSheetName) return;
    const data = extractTableData();
    const worksheet = XLSX.utils.aoa_to_sheet(data);
    workbook.Sheets[currentSheetName] = worksheet;
}

// Handle file input change
fileInput.addEventListener('change', (event) => {
    const file = event.target.files[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = (e) => {
        const data = new Uint8Array(e.target.result);
        workbook = XLSX.read(data, { type: 'array' });
        statusEl.textContent = `Loaded ${file.name}`;
        // Populate sheet selector
        sheetSelect.innerHTML = '';
        workbook.SheetNames.forEach((sheetName, idx) => {
            const option = document.createElement('option');
            option.value = sheetName;
            option.textContent = sheetName;
            sheetSelect.appendChild(option);
        });
        sheetSelect.hidden = false;
        downloadBtn.hidden = false;
        // Display first sheet by default
        displaySheet(workbook.SheetNames[0]);
    };
    reader.onerror = (err) => {
        console.error(err);
        statusEl.textContent = 'Error reading file';
    };
    reader.readAsArrayBuffer(file);
});

// Handle sheet selection change
sheetSelect.addEventListener('change', (e) => {
    // Before switching, update current sheet with any edits
    updateCurrentSheet();
    const selected = e.target.value;
    displaySheet(selected);
});

// Handle download button click
downloadBtn.addEventListener('click', () => {
    if (!workbook) return;
    // Update current sheet before download
    updateCurrentSheet();
    const wbout = XLSX.write(workbook, { bookType: 'xlsx', type: 'array' });
    const blob = new Blob([wbout], { type: 'application/octet-stream' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = 'updated_workbook.xlsx';
    a.click();
    URL.revokeObjectURL(url);
    statusEl.textContent = 'Workbook downloaded';
});