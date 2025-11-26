// ============================================
// CONFIGURATION
// ============================================
const CONFIG = {
    multiDayMode: true,  // Set to false for single-day only mode
    outletName: "Mitti Cafe T2"
};

// ============================================
// CATEGORY MAPPING
// ============================================
const categoryMapping = {
    'Dine Sales': [
        'French Fries', 'Burgers', 'Sandwiches', 'Quick Meals',
        'Maggi', 'Pasta', 'Egg Dishes', 'Wrap', 'Paratha',
        'Rice Bowls', 'Breakfast', 'Combos', 'Grandwiches'
    ],
    'Chocolate+Gifting+Retail\'s': [
        'Retail Food', 'Gift Items', 'Niketan Chocolate',
        'Jus Truff Chocolates', 'Bottle'
    ],
    'savouries +Ice cream + Desserts': [
        'Quick Bites', 'Chaat', 'Desserts & Bakery', 'Ice Cream'
    ],
    'Beverage sales': [
        'Hot Beverages', 'Cold Beverages', 'Milkshake', 'Coffee'
    ]
};

// ============================================
// STATE MANAGEMENT
// ============================================
class DataStore {
    constructor() {
        this.storageKey = 'excelGeneratorData';
        this.entries = this.loadFromStorage();
    }

    loadFromStorage() {
        try {
            const data = localStorage.getItem(this.storageKey);
            return data ? JSON.parse(data) : [];
        } catch (error) {
            console.error('Error loading from storage:', error);
            return [];
        }
    }

    saveToStorage() {
        try {
            localStorage.setItem(this.storageKey, JSON.stringify(this.entries));
        } catch (error) {
            console.error('Error saving to storage:', error);
        }
    }

    addEntry(date, data, rawResponse) {
        // Check if date already exists
        const existingIndex = this.entries.findIndex(e => e.date === date);
        if (existingIndex !== -1) {
            // Update existing entry
            this.entries[existingIndex] = { date, data, rawResponse };
        } else {
            // Add new entry
            this.entries.push({ date, data, rawResponse });
        }
        // Sort entries by date
        this.entries.sort((a, b) => new Date(a.date) - new Date(b.date));
        this.saveToStorage();
    }

    deleteEntry(date) {
        this.entries = this.entries.filter(e => e.date !== date);
        this.saveToStorage();
    }

    clearAll() {
        this.entries = [];
        this.saveToStorage();
    }

    getEntries() {
        return this.entries;
    }

    getEntryCount() {
        return this.entries.length;
    }
}

// ============================================
// DATA PROCESSING
// ============================================
class DataProcessor {
    static processAPIResponse(apiResponse) {
        try {
            const data = typeof apiResponse === 'string' ? JSON.parse(apiResponse) : apiResponse;
            
            if (!data.final_result || !Array.isArray(data.final_result)) {
                throw new Error('Invalid API response: missing final_result array');
            }

            const categoryTotals = {
                'Dine Sales': 0,
                'Chocolate+Gifting+Retail\'s': 0,
                'savouries +Ice cream + Desserts': 0,
                'Beverage sales': 0
            };

            let totalItems = 0;
            const unmatchedCategories = new Set(); // Track categories that don't match any mapping

            // Process each item in final_result
            data.final_result.forEach(item => {
                const category = item[0]; // Category is the first element
                const totalAmount = parseFloat(item[5]) || 0; // Total is the 6th element (index 5)
                
                totalItems++;

                // Find which mapped category this belongs to (case-insensitive comparison)
                const categoryLower = category ? category.toLowerCase().trim() : '';
                let matched = false;
                
                for (const [mappedCategory, categories] of Object.entries(categoryMapping)) {
                    // Check if any of the mapped categories match (case-insensitive)
                    const found = categories.some(cat => 
                        cat.toLowerCase().trim() === categoryLower
                    );
                    
                    if (found) {
                        categoryTotals[mappedCategory] += totalAmount;
                        matched = true;
                        break;
                    }
                }
                
                // Track unmatched categories for debugging
                if (!matched && category) {
                    unmatchedCategories.add(category);
                }
            });
            
            // Log unmatched categories for debugging
            if (unmatchedCategories.size > 0) {
                console.log('⚠️ Unmatched categories found:', Array.from(unmatchedCategories));
                console.log('💡 These categories are not mapped and won\'t appear in any total.');
            }
            
            // Log summary for debugging
            console.log('📊 Category Totals:', {
                'Dine Sales': categoryTotals['Dine Sales'],
                'Chocolate+Gifting+Retail\'s': categoryTotals['Chocolate+Gifting+Retail\'s'],
                'Savouries+Ice cream+Desserts': categoryTotals['savouries +Ice cream + Desserts'],
                'Beverage sales': categoryTotals['Beverage sales'],
                'Total Items': totalItems
            });

            return {
                categoryTotals,
                totalItems,
                rawData: data
            };
        } catch (error) {
            throw new Error(`Failed to process API response: ${error.message}`);
        }
    }
}

// ============================================
// EXCEL GENERATION
// ============================================
class ExcelGenerator {
    static generateExcel(entries) {
        const wb = XLSX.utils.book_new();
        const wsData = this.prepareWorksheetData(entries);
        const ws = XLSX.utils.aoa_to_sheet(wsData);

        // Apply column widths
        ws['!cols'] = [
            { wch: 30 }, // Column A (labels)
            ...entries.map(() => ({ wch: 15 })), // Data columns
            ...(entries.length > 1 ? [{ wch: 15 }] : []) // MTD column if multi-day
        ];

        // Apply row heights
        ws['!rows'] = [
            { hpt: 25 }, // Row 1
            { hpt: 25 }, // Row 2
        ];

        // Apply cell styling
        this.applyStyles(ws, entries.length);

        // Merge cells for outlet name
        ws['!merges'] = [
            { s: { r: 0, c: 0 }, e: { r: 0, c: 1 } } // Merge A1:B1
        ];

        XLSX.utils.book_append_sheet(wb, ws, 'Sheet1');

        // Generate filename
        const filename = entries.length === 1 
            ? `Sales_Report_${entries[0].date}.xlsx`
            : `Sales_Report_${entries[0].date}_to_${entries[entries.length - 1].date}.xlsx`;

        // Download file
        XLSX.writeFile(wb, filename);
    }

    static prepareWorksheetData(entries) {
        const data = [];
        const dates = entries.map(e => this.formatDate(e.date));

        // Row 1: Outlet Name
        data.push(['OUTLET NAME:-', CONFIG.outletName, ...Array(entries.length - 1).fill('')]);

        // Row 2: Date headers
        const dateRow = ['Date', ...dates];
        if (entries.length > 1) {
            dateRow.push('MTD');
        }
        data.push(dateRow);

        // Row 3: Gross Sales (empty for user input)
        data.push(['Gross Sales', ...Array(entries.length).fill(''), ...(entries.length > 1 ? [''] : [])]);

        // Row 4: Net Sales (empty for user input)
        data.push(['Net Sales', ...Array(entries.length).fill(''), ...(entries.length > 1 ? [''] : [])]);

        // Row 5: Dine Sales (calculated)
        const dineRow = [' Dine Sales'];
        let dineTotal = 0;
        entries.forEach(entry => {
            const value = entry.data.categoryTotals['Dine Sales'] || 0;
            dineRow.push(value);
            dineTotal += value;
        });
        if (entries.length > 1) {
            dineRow.push(dineTotal);
        }
        data.push(dineRow);

        // Row 6: Chocolate+Gifting+Retail's (calculated)
        const chocolateRow = ['Chocolate+Gifting+Retail\'s'];
        let chocolateTotal = 0;
        entries.forEach(entry => {
            const value = entry.data.categoryTotals['Chocolate+Gifting+Retail\'s'] || 0;
            chocolateRow.push(value);
            chocolateTotal += value;
        });
        if (entries.length > 1) {
            chocolateRow.push(chocolateTotal);
        }
        data.push(chocolateRow);

        // Row 7: savouries +Ice cream + Desserts (calculated)
        const savouriesRow = ['savouries +Ice cream + Desserts'];
        let savouriesTotal = 0;
        entries.forEach(entry => {
            const value = entry.data.categoryTotals['savouries +Ice cream + Desserts'] || 0;
            savouriesRow.push(value);
            savouriesTotal += value;
        });
        if (entries.length > 1) {
            savouriesRow.push(savouriesTotal);
        }
        data.push(savouriesRow);

        // Row 8: Beverage sales (calculated)
        const beverageRow = ['Beverage sales'];
        let beverageTotal = 0;
        entries.forEach(entry => {
            const value = entry.data.categoryTotals['Beverage sales'] || 0;
            beverageRow.push(value);
            beverageTotal += value;
        });
        if (entries.length > 1) {
            beverageRow.push(beverageTotal);
        }
        data.push(beverageRow);

        // Row 9: No of Transaction (empty for user input)
        data.push(['No of Transaction', ...Array(entries.length).fill(''), ...(entries.length > 1 ? [''] : [])]);

        // Row 10: ATV (empty for user input)
        data.push(['ATV', ...Array(entries.length).fill(''), ...(entries.length > 1 ? [''] : [])]);

        return data;
    }

    static applyStyles(ws, numEntries) {
        const range = XLSX.utils.decode_range(ws['!ref']);

        // Style for all cells - add borders
        for (let R = range.s.r; R <= range.e.r; ++R) {
            for (let C = range.s.c; C <= range.e.c; ++C) {
                const cellAddress = XLSX.utils.encode_cell({ r: R, c: C });
                if (!ws[cellAddress]) ws[cellAddress] = { t: 's', v: '' };
                
                ws[cellAddress].s = {
                    border: {
                        top: { style: 'thin', color: { rgb: '000000' } },
                        bottom: { style: 'thin', color: { rgb: '000000' } },
                        left: { style: 'thin', color: { rgb: '000000' } },
                        right: { style: 'thin', color: { rgb: '000000' } }
                    },
                    alignment: { vertical: 'center', horizontal: 'left' }
                };
            }
        }

        // Column A (labels) - Light blue background
        for (let R = range.s.r; R <= range.e.r; ++R) {
            const cellAddress = XLSX.utils.encode_cell({ r: R, c: 0 });
            if (ws[cellAddress]) {
                ws[cellAddress].s = {
                    ...ws[cellAddress].s,
                    fill: { fgColor: { rgb: 'DAEEF3' } },
                    font: { bold: true },
                    alignment: { vertical: 'center', horizontal: 'left' }
                };
            }
        }

        // Row 2 (Date row) - Green background with white text
        for (let C = range.s.c; C <= range.e.c; ++C) {
            const cellAddress = XLSX.utils.encode_cell({ r: 1, c: C });
            if (ws[cellAddress]) {
                ws[cellAddress].s = {
                    ...ws[cellAddress].s,
                    fill: { fgColor: { rgb: '92D050' } },
                    font: { bold: true, color: { rgb: 'FFFFFF' } },
                    alignment: { vertical: 'center', horizontal: 'center' }
                };
            }
        }

        // Format number cells (data columns for calculated rows)
        const calculatedRows = [5, 6, 7]; // Rows 6, 7, 8 (0-indexed: 5, 6, 7)
        for (let R of calculatedRows) {
            for (let C = 1; C <= range.e.c; ++C) {
                const cellAddress = XLSX.utils.encode_cell({ r: R, c: C });
                if (ws[cellAddress] && typeof ws[cellAddress].v === 'number') {
                    ws[cellAddress].z = '0.00';
                    ws[cellAddress].s = {
                        ...ws[cellAddress].s,
                        alignment: { vertical: 'center', horizontal: 'right' }
                    };
                }
            }
        }
    }

    static formatDate(dateString) {
        const date = new Date(dateString);
        const day = String(date.getDate()).padStart(2, '0');
        const month = String(date.getMonth() + 1).padStart(2, '0');
        const year = date.getFullYear();
        return `${day}/${month}/${year}`;
    }
}

// ============================================
// UI CONTROLLER
// ============================================
class UIController {
    constructor() {
        this.dataStore = new DataStore();
        this.initializeElements();
        this.attachEventListeners();
        this.updateUI();
    }

    initializeElements() {
        this.dateInput = document.getElementById('dateInput');
        this.apiResponseInput = document.getElementById('apiResponse');
        this.addDataBtn = document.getElementById('addDataBtn');
        this.loadSampleBtn = document.getElementById('loadSampleBtn');
        this.clearAllBtn = document.getElementById('clearAllBtn');
        this.generateExcelBtn = document.getElementById('generateExcelBtn');
        this.previewTableBody = document.getElementById('previewTableBody');
        this.entriesCount = document.getElementById('entriesCount');
        this.exportInfo = document.getElementById('exportInfo');
        this.errorMessage = document.getElementById('errorMessage');
        this.successMessage = document.getElementById('successMessage');

        // Set today's date as default
        this.dateInput.valueAsDate = new Date();
    }

    attachEventListeners() {
        this.addDataBtn.addEventListener('click', () => this.handleAddData());
        this.loadSampleBtn.addEventListener('click', () => this.handleLoadSample());
        this.clearAllBtn.addEventListener('click', () => this.handleClearAll());
        this.generateExcelBtn.addEventListener('click', () => this.handleGenerateExcel());
    }

    handleLoadSample() {
        fetch('sample_data.json')
            .then(response => response.json())
            .then(data => {
                this.apiResponseInput.value = JSON.stringify(data, null, 2);
                this.showSuccess('Sample data loaded! Click "Add Data" to process it.');
            })
            .catch(error => {
                this.showError('Could not load sample data. Make sure sample_data.json is in the same folder.');
            });
    }

    handleAddData() {
        this.hideMessages();

        const date = this.dateInput.value;
        const apiResponse = this.apiResponseInput.value.trim();

        // Validation
        if (!date) {
            this.showError('Please select a date');
            return;
        }

        if (!apiResponse) {
            this.showError('Please paste the API response');
            return;
        }

        try {
            // Process the API response
            const processedData = DataProcessor.processAPIResponse(apiResponse);

            // Store the data
            this.dataStore.addEntry(date, processedData, apiResponse);

            // Update UI
            this.updateUI();

            // Clear input
            this.apiResponseInput.value = '';

            // Show success message
            this.showSuccess(`Data for ${this.formatDateForDisplay(date)} added successfully!`);

            // If not in multi-day mode, auto-generate Excel
            if (!CONFIG.multiDayMode) {
                setTimeout(() => this.handleGenerateExcel(), 500);
            }
        } catch (error) {
            this.showError(error.message);
        }
    }

    handleClearAll() {
        if (confirm('Are you sure you want to clear all stored data?')) {
            this.dataStore.clearAll();
            this.updateUI();
            this.showSuccess('All data cleared successfully');
        }
    }

    handleGenerateExcel() {
        const entries = this.dataStore.getEntries();
        if (entries.length === 0) {
            this.showError('No data available to generate Excel');
            return;
        }

        try {
            ExcelGenerator.generateExcel(entries);
            this.showSuccess('Excel file generated successfully!');
        } catch (error) {
            this.showError(`Failed to generate Excel: ${error.message}`);
        }
    }

    updateUI() {
        const entries = this.dataStore.getEntries();
        const count = entries.length;

        // Update entries count
        this.entriesCount.textContent = `${count} ${count === 1 ? 'entry' : 'entries'}`;

        // Update preview table
        this.updatePreviewTable(entries);

        // Update export section
        this.updateExportSection(count);

        // Enable/disable buttons
        this.generateExcelBtn.disabled = count === 0;
        this.clearAllBtn.disabled = count === 0;
    }

    updatePreviewTable(entries) {
        if (entries.length === 0) {
            this.previewTableBody.innerHTML = `
                <tr class="empty-state">
                    <td colspan="7">No data added yet. Add your first entry above.</td>
                </tr>
            `;
            return;
        }

        this.previewTableBody.innerHTML = entries.map(entry => `
            <tr>
                <td><strong>${this.formatDateForDisplay(entry.date)}</strong></td>
                <td>${entry.data.totalItems}</td>
                <td>${this.formatCurrency(entry.data.categoryTotals['Dine Sales'])}</td>
                <td>${this.formatCurrency(entry.data.categoryTotals['Chocolate+Gifting+Retail\'s'])}</td>
                <td>${this.formatCurrency(entry.data.categoryTotals['savouries +Ice cream + Desserts'])}</td>
                <td>${this.formatCurrency(entry.data.categoryTotals['Beverage sales'])}</td>
                <td>
                    <button class="btn btn-danger" onclick="app.deleteEntry('${entry.date}')">
                        Delete
                    </button>
                </td>
            </tr>
        `).join('');
    }

    updateExportSection(count) {
        if (count === 0) {
            this.exportInfo.textContent = 'Add data to generate an Excel report.';
        } else if (count === 1) {
            this.exportInfo.textContent = 'Ready to generate a single-day Excel report.';
        } else {
            this.exportInfo.textContent = `Ready to generate a combined report with ${count} days of data.`;
        }
    }

    deleteEntry(date) {
        if (confirm(`Are you sure you want to delete data for ${this.formatDateForDisplay(date)}?`)) {
            this.dataStore.deleteEntry(date);
            this.updateUI();
            this.showSuccess('Entry deleted successfully');
        }
    }

    formatDateForDisplay(dateString) {
        const date = new Date(dateString);
        return date.toLocaleDateString('en-GB', { 
            day: '2-digit', 
            month: 'short', 
            year: 'numeric' 
        });
    }

    formatCurrency(value) {
        return `₹${value.toFixed(2)}`;
    }

    showError(message) {
        this.errorMessage.textContent = message;
        this.errorMessage.classList.add('show');
        setTimeout(() => this.errorMessage.classList.remove('show'), 5000);
    }

    showSuccess(message) {
        this.successMessage.textContent = message;
        this.successMessage.classList.add('show');
        setTimeout(() => this.successMessage.classList.remove('show'), 5000);
    }

    hideMessages() {
        this.errorMessage.classList.remove('show');
        this.successMessage.classList.remove('show');
    }
}

// ============================================
// INITIALIZE APPLICATION
// ============================================
let app;
document.addEventListener('DOMContentLoaded', () => {
    app = new UIController();
});

