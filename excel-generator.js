/**
 * Excel Mastery - Excel File Generator
 * Uses SheetJS (xlsx) library to generate downloadable practice files
 */

// ========================================
// Practice File Data Templates
// ========================================

const practiceFiles = {
    // Beginner Modules
    'basic-formatting': {
        filename: 'BasicFormatting_Practice.xlsx',
        sheetName: 'Practice',
        data: [
            ['BASIC FORMATTING PRACTICE'],
            [''],
            ['Instructions: Practice formatting the data below using borders, alignment, and merge cells.'],
            [''],
            ['Sales Report - January 2024'],
            [''],
            ['Product', 'Week 1', 'Week 2', 'Week 3', 'Week 4', 'Total'],
            ['Laptop', 12500, 13200, 11800, 14500, '=SUM(B8:E8)'],
            ['Mouse', 2400, 2100, 2800, 2600, '=SUM(B9:E9)'],
            ['Keyboard', 3500, 3800, 3200, 3900, '=SUM(B10:E10)'],
            ['Monitor', 8200, 7500, 8800, 9100, '=SUM(B11:E11)'],
            ['Headset', 1800, 2200, 1900, 2400, '=SUM(B12:E12)'],
            [''],
            ['TASKS:'],
            ['1. Merge cells A1:F1 and center the title'],
            ['2. Merge cells A5:F5 for the subtitle'],
            ['3. Add borders to the data table (A7:F12)'],
            ['4. Right-align all number columns (B-F)'],
            ['5. Bold the header row (row 7)'],
            ['6. Apply currency format to the numbers']
        ],
        colWidths: [15, 12, 12, 12, 12, 12]
    },

    'freeze-panes': {
        filename: 'FreezePanes_Practice.xlsx',
        sheetName: 'Employee Data',
        data: [
            ['Employee ID', 'First Name', 'Last Name', 'Department', 'Position', 'Salary', 'Start Date', 'Location'],
            ['EMP001', 'John', 'Smith', 'Sales', 'Manager', 75000, '2019-03-15', 'New York'],
            ['EMP002', 'Sarah', 'Johnson', 'Marketing', 'Director', 92000, '2018-06-22', 'Chicago'],
            ['EMP003', 'Michael', 'Williams', 'IT', 'Developer', 85000, '2020-01-10', 'San Francisco'],
            ['EMP004', 'Emily', 'Brown', 'HR', 'Specialist', 58000, '2021-04-05', 'New York'],
            ['EMP005', 'David', 'Jones', 'Sales', 'Representative', 52000, '2022-02-14', 'Chicago'],
            ['EMP006', 'Lisa', 'Garcia', 'Finance', 'Analyst', 67000, '2019-08-20', 'Boston'],
            ['EMP007', 'James', 'Martinez', 'IT', 'Manager', 95000, '2017-11-30', 'San Francisco'],
            ['EMP008', 'Jennifer', 'Anderson', 'Marketing', 'Coordinator', 48000, '2023-01-08', 'New York'],
            ['EMP009', 'Robert', 'Taylor', 'Operations', 'Supervisor', 62000, '2020-07-15', 'Chicago'],
            ['EMP010', 'Amanda', 'Thomas', 'Sales', 'Associate', 45000, '2023-06-01', 'Boston'],
            ['EMP011', 'Daniel', 'Jackson', 'IT', 'Developer', 82000, '2021-03-22', 'San Francisco'],
            ['EMP012', 'Michelle', 'White', 'HR', 'Manager', 78000, '2018-09-10', 'New York'],
            ['EMP013', 'Kevin', 'Harris', 'Finance', 'Director', 105000, '2016-04-18', 'Chicago'],
            ['EMP014', 'Nicole', 'Martin', 'Marketing', 'Specialist', 55000, '2022-08-30', 'Boston'],
            ['EMP015', 'Christopher', 'Thompson', 'Sales', 'Manager', 73000, '2019-12-05', 'San Francisco'],
            [''],
            ['TASK: Freeze the top row so headers stay visible while scrolling.'],
            ['Go to View > Freeze Panes > Freeze Top Row']
        ],
        colWidths: [12, 12, 12, 12, 15, 10, 12, 14]
    },

    'fonts-colors': {
        filename: 'FontsColors_Practice.xlsx',
        sheetName: 'Practice',
        data: [
            ['PROJECT STATUS REPORT'],
            ['Q1 2024 Review'],
            [''],
            ['Project Name', 'Team Lead', 'Status', 'Budget', 'Completion'],
            ['Website Redesign', 'Alice Chen', 'Complete', 45000, '100%'],
            ['Mobile App v2', 'Bob Smith', 'In Progress', 120000, '65%'],
            ['Database Migration', 'Carol Davis', 'In Progress', 80000, '40%'],
            ['Security Audit', 'Dan Wilson', 'Not Started', 35000, '0%'],
            ['API Integration', 'Eve Johnson', 'Complete', 55000, '100%'],
            ['Training Program', 'Frank Lee', 'In Progress', 25000, '80%'],
            [''],
            ['TASKS:'],
            ['1. Format the title (row 1) with a large, bold font and dark blue color'],
            ['2. Add a light blue background to the header row (row 4)'],
            ['3. Color code the Status column:'],
            ['   - Complete = Green text with light green background'],
            ['   - In Progress = Orange text with light yellow background'],
            ['   - Not Started = Red text with light red background'],
            ['4. Bold the project names in column A'],
            ['5. Try different fonts for headers vs. data']
        ],
        colWidths: [20, 15, 15, 12, 12]
    },

    'cell-formats': {
        filename: 'CellFormats_Practice.xlsx',
        sheetName: 'Practice',
        data: [
            ['CELL FORMATTING PRACTICE'],
            [''],
            ['Practice applying different number formats to the data below.'],
            [''],
            ['Description', 'Raw Value', 'Your Formatted Result'],
            ['Price (Currency)', 1499.5, ''],
            ['Discount (Percentage)', 0.15, ''],
            ['Order Date', 45292, ''],
            ['Quantity (Number with commas)', 15000, ''],
            ['Tax Rate (Percentage, 2 decimals)', 0.0825, ''],
            ['Revenue (Currency, no decimals)', 125750.99, ''],
            ['Growth Rate (Percentage, 1 decimal)', 0.234, ''],
            ['Serial Number (Text)', '00123', ''],
            [''],
            ['TASKS:'],
            ['1. Copy values from column B to column C'],
            ['2. Apply the appropriate format to each cell in column C:'],
            ['   - Currency: £1,499.50'],
            ['   - Percentage: 15%'],
            ['   - Date: 01/15/2024 or January 15, 2024'],
            ['   - Number: 15,000'],
            ['3. Use Format Cells (Ctrl+1) for custom formats']
        ],
        colWidths: [30, 15, 25]
    },

    // Intermediate Modules
    'sum-function': {
        filename: 'SUMFunction_Practice.xlsx',
        sheetName: 'Practice',
        data: [
            ['SUM FUNCTION PRACTICE'],
            [''],
            ['Monthly Expenses Tracker'],
            [''],
            ['Category', 'January', 'February', 'March', 'Q1 Total'],
            ['Rent', 1500, 1500, 1500, ''],
            ['Utilities', 180, 210, 165, ''],
            ['Groceries', 450, 520, 480, ''],
            ['Transportation', 200, 180, 220, ''],
            ['Entertainment', 150, 200, 175, ''],
            ['Insurance', 300, 300, 300, ''],
            ['Phone/Internet', 120, 120, 120, ''],
            ['Subscriptions', 50, 65, 55, ''],
            ['Monthly Total', '', '', '', ''],
            [''],
            ['TASKS:'],
            ['1. In column E, use SUM to calculate Q1 Total for each category'],
            ['   Example: =SUM(B6:D6)'],
            ['2. In row 14, calculate Monthly Total for each month'],
            ['3. Calculate the grand total in E14'],
            ['4. Try using AutoSum (Alt+=) as a shortcut'],
            [''],
            ['BONUS: Sum non-adjacent cells'],
            ['Category A', 100, 'Category B', 250, 'Combined', ''],
            ['Hint: =SUM(B19,D19)']
        ],
        colWidths: [18, 12, 12, 12, 12]
    },

    'average-function': {
        filename: 'AVERAGEFunction_Practice.xlsx',
        sheetName: 'Practice',
        data: [
            ['AVERAGE FUNCTION PRACTICE'],
            [''],
            ['Student Grade Book - Math Class'],
            [''],
            ['Student', 'Test 1', 'Test 2', 'Test 3', 'Test 4', 'Average'],
            ['Alice', 92, 88, 95, 90, ''],
            ['Bob', 78, 82, 75, 80, ''],
            ['Carol', 95, 91, 98, 94, ''],
            ['David', 70, 68, 72, 75, ''],
            ['Emma', 85, 88, 82, 86, ''],
            ['Frank', 88, 92, 85, 90, ''],
            ['Grace', 76, 80, 78, 82, ''],
            ['Henry', 93, 89, 96, 92, ''],
            [''],
            ['Class Average', '', '', '', '', ''],
            [''],
            ['TASKS:'],
            ['1. Calculate each student\'s average in column F'],
            ['   Use: =AVERAGE(B6:E6)'],
            ['2. Calculate the class average for each test (row 15)'],
            ['3. Calculate the overall class average in F15'],
            ['4. Find the highest score using =MAX() and lowest using =MIN()'],
            [''],
            ['Highest Score:', '', 'Use =MAX(B6:E13)'],
            ['Lowest Score:', '', 'Use =MIN(B6:E13)']
        ],
        colWidths: [15, 10, 10, 10, 10, 12]
    },

    'brackets-formulas': {
        filename: 'BracketsFormulas_Practice.xlsx',
        sheetName: 'Practice',
        data: [
            ['BRACKETS IN FORMULAS - ORDER OF OPERATIONS'],
            [''],
            ['Understanding how parentheses change calculation results'],
            [''],
            ['Example 1: Basic Order of Operations'],
            ['Value A', 'Value B', 'Without ()', 'With ()', 'Formulas'],
            [10, 5, '', '', ''],
            ['', '', 'A7+B7*2', '(A7+B7)*2', 'Try both!'],
            [''],
            ['Example 2: Percentage Calculations'],
            ['Original Price', 'Markup %', 'Final Price', '', 'Formula'],
            [100, 0.2, '', '', '=A12*(1+B12)'],
            [250, 0.15, '', '', 'Calculate 15% markup'],
            [75, 0.3, '', '', 'Calculate 30% markup'],
            [''],
            ['Example 3: Complex Calculations'],
            ['Hours', 'Rate', 'Bonus', 'Tax %', 'Net Pay'],
            [40, 25, 100, 0.2, ''],
            ['', '', '', '', 'Formula: =(A18*B18+C18)*(1-D18)'],
            [''],
            ['TASKS:'],
            ['1. In C7, enter =A7+B7*2 (answer should be 20)'],
            ['2. In D7, enter =(A7+B7)*2 (answer should be 30)'],
            ['3. Calculate final prices with markup in C12:C14'],
            ['4. Calculate net pay in E18 after tax'],
            ['5. Experiment with different parentheses positions!']
        ],
        colWidths: [15, 12, 15, 15, 25]
    },

    'sumif-function': {
        filename: 'SUMIFFunction_Practice.xlsx',
        sheetName: 'Practice',
        data: [
            ['SUMIF FUNCTION PRACTICE'],
            [''],
            ['Sales Data by Region and Product'],
            [''],
            ['Region', 'Product', 'Sales', 'Quarter'],
            ['North', 'Widget A', 5200, 'Q1'],
            ['South', 'Widget B', 3800, 'Q1'],
            ['North', 'Widget A', 4100, 'Q1'],
            ['East', 'Widget C', 6200, 'Q2'],
            ['North', 'Widget B', 3500, 'Q2'],
            ['South', 'Widget A', 4800, 'Q2'],
            ['West', 'Widget C', 5500, 'Q1'],
            ['East', 'Widget A', 4200, 'Q2'],
            ['North', 'Widget C', 3900, 'Q1'],
            ['West', 'Widget B', 4100, 'Q2'],
            [''],
            ['Summary by Region', '', 'Total Sales'],
            ['North', '', ''],
            ['South', '', ''],
            ['East', '', ''],
            ['West', '', ''],
            [''],
            ['TASKS:'],
            ['1. Calculate total sales for each region in column C (rows 18-21)'],
            ['   Example: =SUMIF(A6:A15,"North",C6:C15)'],
            ['2. Create a summary by Product (Widget A, B, C)'],
            ['3. Try: =SUMIF(C6:C15,">5000") to sum sales over £5,000'],
            ['4. BONUS: Use SUMIF with cell reference for criteria']
        ],
        colWidths: [12, 12, 12, 10]
    },

    'data-validation': {
        filename: 'DataValidation_Practice.xlsx',
        sheetName: 'Data Entry Form',
        data: [
            ['DATA VALIDATION PRACTICE'],
            [''],
            ['Create a data entry form with dropdown lists and input restrictions'],
            [''],
            ['Order Entry Form'],
            [''],
            ['Field', 'Value', 'Validation Rule'],
            ['Customer Name:', '', 'Text only'],
            ['Product Category:', '', 'List: Electronics, Furniture, Clothing, Food'],
            ['Quantity:', '', 'Whole number between 1 and 100'],
            ['Unit Price:', '', 'Decimal greater than 0'],
            ['Order Date:', '', 'Date only'],
            ['Priority:', '', 'List: High, Medium, Low'],
            ['Status:', '', 'List: Pending, Processing, Shipped, Delivered'],
            [''],
            ['Dropdown List Values (for reference):'],
            [''],
            ['Categories', 'Priority', 'Status'],
            ['Electronics', 'High', 'Pending'],
            ['Furniture', 'Medium', 'Processing'],
            ['Clothing', 'Low', 'Shipped'],
            ['Food', '', 'Delivered'],
            [''],
            ['TASKS:'],
            ['1. Select B9, go to Data > Data Validation'],
            ['2. Choose "List" and enter source: Electronics,Furniture,Clothing,Food'],
            ['3. Add number validation to B10 (whole number, 1-100)'],
            ['4. Add date validation to B12'],
            ['5. Create lists for B13 and B14'],
            ['6. Try the Input Message and Error Alert tabs!']
        ],
        colWidths: [18, 20, 45]
    },

    'conditional-formatting': {
        filename: 'ConditionalFormatting_Practice.xlsx',
        sheetName: 'Practice',
        data: [
            ['CONDITIONAL FORMATTING PRACTICE'],
            [''],
            ['Apply visual formatting rules to highlight important data'],
            [''],
            ['Sales Performance Report'],
            [''],
            ['Salesperson', 'Q1 Sales', 'Q2 Sales', 'Q3 Sales', 'Q4 Sales', 'Total', 'Target', 'Status'],
            ['Alice', 28000, 32000, 35000, 38000, '', 120000, ''],
            ['Bob', 22000, 24000, 21000, 25000, '', 100000, ''],
            ['Carol', 35000, 38000, 42000, 45000, '', 150000, ''],
            ['David', 18000, 15000, 19000, 16000, '', 80000, ''],
            ['Emma', 31000, 29000, 33000, 35000, '', 130000, ''],
            ['Frank', 25000, 28000, 30000, 32000, '', 110000, ''],
            [''],
            ['TASKS:'],
            ['1. First, add SUM formulas in column F for Total'],
            ['2. Add a formula in H8: =IF(F8>=G8,"Met","Below")'],
            ['3. Apply Conditional Formatting:'],
            ['   a. Select B8:E13, apply Color Scale (green-yellow-red)'],
            ['   b. Select F8:F13, apply Data Bars'],
            ['   c. Select H8:H13, highlight "Met" in green, "Below" in red'],
            ['4. Try: Icon Sets for the Total column'],
            ['5. BONUS: Highlight entire rows based on Status'],
            ['   Use formula: =$H8="Below" and apply to A8:H8']
        ],
        colWidths: [12, 10, 10, 10, 10, 12, 10, 10]
    },

    // Advanced Modules
    'xlookup-function': {
        filename: 'XLOOKUPFunction_Practice.xlsx',
        sheetName: 'Practice',
        data: [
            ['XLOOKUP FUNCTION PRACTICE'],
            [''],
            ['Product Database'],
            [''],
            ['Product ID', 'Product Name', 'Category', 'Price', 'Stock'],
            ['P001', 'Laptop Pro', 'Electronics', 1299, 45],
            ['P002', 'Wireless Mouse', 'Electronics', 49, 200],
            ['P003', 'Ergonomic Keyboard', 'Electronics', 129, 85],
            ['P004', 'Office Chair', 'Furniture', 349, 30],
            ['P005', 'Standing Desk', 'Furniture', 599, 25],
            ['P006', 'Monitor 27"', 'Electronics', 399, 60],
            ['P007', 'Webcam HD', 'Electronics', 89, 150],
            ['P008', 'Desk Lamp', 'Furniture', 45, 100],
            [''],
            ['Product Lookup'],
            [''],
            ['Enter Product ID:', 'P003', '', '', ''],
            ['Product Name:', '', '=XLOOKUP(B17,A6:A13,B6:B13,"Not Found")'],
            ['Category:', '', 'Use XLOOKUP'],
            ['Price:', '', 'Use XLOOKUP'],
            ['Stock:', '', 'Use XLOOKUP'],
            [''],
            ['TASKS:'],
            ['1. In B18, use XLOOKUP to find the product name'],
            ['   =XLOOKUP(B17,A6:A13,B6:B13,"Not Found")'],
            ['2. Complete B19:B21 to lookup Category, Price, and Stock'],
            ['3. Change B17 to different Product IDs to test'],
            ['4. Try an invalid ID to see "Not Found" message'],
            ['5. BONUS: Return multiple columns at once:'],
            ['   =XLOOKUP(B17,A6:A13,B6:E13)']
        ],
        colWidths: [15, 20, 15, 10, 10]
    },

    'sumifs-function': {
        filename: 'SUMIFSFunction_Practice.xlsx',
        sheetName: 'Practice',
        data: [
            ['SUMIFS FUNCTION PRACTICE'],
            [''],
            ['Sales Data - Multiple Criteria'],
            [''],
            ['Date', 'Region', 'Product', 'Salesperson', 'Amount'],
            ['2024-01-15', 'North', 'Widget A', 'Alice', 5200],
            ['2024-01-18', 'South', 'Widget B', 'Bob', 3800],
            ['2024-01-22', 'North', 'Widget A', 'Alice', 4100],
            ['2024-02-05', 'East', 'Widget C', 'Carol', 6200],
            ['2024-02-10', 'North', 'Widget B', 'Alice', 3500],
            ['2024-02-14', 'South', 'Widget A', 'Bob', 4800],
            ['2024-02-20', 'North', 'Widget A', 'Carol', 4700],
            ['2024-03-01', 'East', 'Widget B', 'Alice', 5100],
            ['2024-03-08', 'North', 'Widget C', 'Bob', 3900],
            ['2024-03-15', 'South', 'Widget A', 'Carol', 5500],
            [''],
            ['Analysis with Multiple Criteria'],
            [''],
            ['Query', 'Criteria 1', 'Criteria 2', 'Result'],
            ['North + Widget A', 'Region=North', 'Product=Widget A', ''],
            ['Alice\'s Total', 'Salesperson=Alice', '', ''],
            ['Feb Sales', 'Date>=2024-02-01', 'Date<=2024-02-29', ''],
            ['South + Bob', 'Region=South', 'Salesperson=Bob', ''],
            [''],
            ['TASKS:'],
            ['1. Calculate "North + Widget A" sales in D20:'],
            ['   =SUMIFS(E6:E15,B6:B15,"North",C6:C15,"Widget A")'],
            ['2. Calculate Alice\'s total sales in D21'],
            ['3. Calculate all February sales in D22'],
            ['   Hint: Use date criteria ">=2024-02-01" and "<=2024-02-29"'],
            ['4. Complete the remaining queries'],
            ['5. Add your own multi-criteria query!']
        ],
        colWidths: [12, 12, 12, 15, 12]
    },

    'ifs-function': {
        filename: 'IFSFunction_Practice.xlsx',
        sheetName: 'Practice',
        data: [
            ['IFS FUNCTION PRACTICE'],
            [''],
            ['Grade Calculator - Convert Scores to Letter Grades'],
            [''],
            ['Student', 'Score', 'Letter Grade', 'Grade Points'],
            ['Alice', 92, '', ''],
            ['Bob', 78, '', ''],
            ['Carol', 85, '', ''],
            ['David', 55, '', ''],
            ['Emma', 96, '', ''],
            ['Frank', 67, '', ''],
            ['Grace', 73, '', ''],
            ['Henry', 88, '', ''],
            ['Ivy', 61, '', ''],
            ['Jack', 45, '', ''],
            [''],
            ['Grading Scale Reference:'],
            ['Score Range', 'Letter', 'Points'],
            ['90-100', 'A', 4.0],
            ['80-89', 'B', 3.0],
            ['70-79', 'C', 2.0],
            ['60-69', 'D', 1.0],
            ['Below 60', 'F', 0.0],
            [''],
            ['TASKS:'],
            ['1. In C6, use IFS to assign letter grades:'],
            ['   =IFS(B6>=90,"A",B6>=80,"B",B6>=70,"C",B6>=60,"D",TRUE,"F")'],
            ['2. Copy the formula down to C7:C15'],
            ['3. In D6, use IFS to assign grade points:'],
            ['   =IFS(B6>=90,4,B6>=80,3,B6>=70,2,B6>=60,1,TRUE,0)'],
            ['4. Calculate the class GPA using AVERAGE on column D'],
            ['5. Compare with nested IF: =IF(B6>=90,"A",IF(B6>=80,"B",IF(...)))']
        ],
        colWidths: [12, 10, 15, 15]
    },

    'averageif-function': {
        filename: 'AVERAGEIFFunction_Practice.xlsx',
        sheetName: 'Practice',
        data: [
            ['AVERAGEIF FUNCTION PRACTICE'],
            [''],
            ['Employee Salary Analysis'],
            [''],
            ['Employee', 'Department', 'Position', 'Years', 'Salary'],
            ['Alice Chen', 'Engineering', 'Developer', 5, 95000],
            ['Bob Smith', 'Sales', 'Representative', 3, 55000],
            ['Carol Davis', 'Engineering', 'Manager', 8, 120000],
            ['Dan Wilson', 'Marketing', 'Specialist', 4, 62000],
            ['Eve Johnson', 'Sales', 'Manager', 6, 85000],
            ['Frank Lee', 'Engineering', 'Developer', 2, 78000],
            ['Grace Kim', 'Marketing', 'Director', 10, 135000],
            ['Henry Brown', 'Sales', 'Representative', 1, 48000],
            ['Ivy Taylor', 'Engineering', 'Developer', 4, 88000],
            ['Jack Moore', 'Marketing', 'Specialist', 3, 58000],
            [''],
            ['Salary Analysis'],
            [''],
            ['Query', 'Result'],
            ['Average Engineering Salary', ''],
            ['Average Sales Salary', ''],
            ['Average Marketing Salary', ''],
            ['Average Salary (5+ Years)', ''],
            ['Average Manager Salary', ''],
            [''],
            ['TASKS:'],
            ['1. Calculate average Engineering salary in B20:'],
            ['   =AVERAGEIF(B6:B15,"Engineering",E6:E15)'],
            ['2. Complete the other department averages'],
            ['3. Calculate average salary for employees with 5+ years:'],
            ['   =AVERAGEIF(D6:D15,">=5",E6:E15)'],
            ['4. Calculate average Manager salary using Position column'],
            ['5. BONUS: Use AVERAGEIFS for multiple criteria:'],
            ['   Average salary for Engineering Developers']
        ],
        colWidths: [15, 15, 15, 8, 12]
    }
};

// ========================================
// Excel Generation Functions
// ========================================

/**
 * Download an Excel practice file
 * @param {string} moduleId - The ID of the module to generate file for
 */
function downloadExcel(moduleId) {
    const fileData = practiceFiles[moduleId];

    if (!fileData) {
        console.error('No practice file found for module:', moduleId);
        alert('Practice file not available for this module.');
        return;
    }

    try {
        // Create workbook
        const wb = XLSX.utils.book_new();

        // Create worksheet from data
        const ws = XLSX.utils.aoa_to_sheet(fileData.data);

        // Set column widths
        if (fileData.colWidths) {
            ws['!cols'] = fileData.colWidths.map(width => ({ wch: width }));
        }

        // Add worksheet to workbook
        XLSX.utils.book_append_sheet(wb, ws, fileData.sheetName);

        // Generate and download file
        XLSX.writeFile(wb, fileData.filename);

        // Show success message
        showDownloadSuccess(fileData.filename);

    } catch (error) {
        console.error('Error generating Excel file:', error);
        alert('Error generating Excel file. Please try again.');
    }
}

/**
 * Show success message after download
 * @param {string} filename - The name of the downloaded file
 */
function showDownloadSuccess(filename) {
    // Create toast notification
    const toast = document.createElement('div');
    toast.className = 'download-toast';
    toast.innerHTML = `
        <span class="toast-icon">✓</span>
        <span class="toast-message">Downloaded: ${filename}</span>
    `;

    // Add styles if not already present
    if (!document.getElementById('toast-styles')) {
        const style = document.createElement('style');
        style.id = 'toast-styles';
        style.textContent = `
            .download-toast {
                position: fixed;
                bottom: 20px;
                right: 20px;
                background: #10B981;
                color: white;
                padding: 12px 20px;
                border-radius: 8px;
                display: flex;
                align-items: center;
                gap: 10px;
                box-shadow: 0 4px 12px rgba(0,0,0,0.15);
                z-index: 10000;
                animation: slideIn 0.3s ease, fadeOut 0.3s ease 2.7s;
            }
            .toast-icon {
                font-size: 18px;
                font-weight: bold;
            }
            .toast-message {
                font-size: 14px;
            }
            @keyframes slideIn {
                from { transform: translateX(100%); opacity: 0; }
                to { transform: translateX(0); opacity: 1; }
            }
            @keyframes fadeOut {
                from { opacity: 1; }
                to { opacity: 0; }
            }
        `;
        document.head.appendChild(style);
    }

    document.body.appendChild(toast);

    // Remove toast after 3 seconds
    setTimeout(() => {
        toast.remove();
    }, 3000);
}

// ========================================
// Utility: Generate All Files (for testing)
// ========================================

/**
 * Generate all practice files at once (for testing purposes)
 */
function downloadAllPracticeFiles() {
    const moduleIds = Object.keys(practiceFiles);
    let delay = 0;

    moduleIds.forEach(moduleId => {
        setTimeout(() => {
            downloadExcel(moduleId);
        }, delay);
        delay += 500; // Stagger downloads by 500ms
    });
}

// ========================================
// Check if SheetJS is loaded
// ========================================

document.addEventListener('DOMContentLoaded', function() {
    // Check if XLSX library is available
    if (typeof XLSX === 'undefined') {
        console.warn('SheetJS library not loaded. Excel download functionality may not work.');

        // Update download buttons to show warning
        const downloadButtons = document.querySelectorAll('.btn-download');
        downloadButtons.forEach(btn => {
            btn.addEventListener('click', function(e) {
                if (typeof XLSX === 'undefined') {
                    e.preventDefault();
                    alert('Excel generation library is loading. Please try again in a moment.');
                }
            });
        });
    } else {
        console.log('SheetJS library loaded successfully. Version:', XLSX.version);
    }
});
