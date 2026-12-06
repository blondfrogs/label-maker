// Sample addresses: the example downloads, the file-format help and the test sheet.

// Sample address data - expanded format (US)
const US_SAMPLE_ADDRESSES = [
    ['Title', 'First Name', 'Last Name', 'Suffix', 'Address 1', 'Address 2', 'City', 'State', 'Postal Code', 'Country'],
    ['', 'John', 'Smith', '', '123 Main St', '', 'New York', 'NY', '10001', 'USA'],
    ['Dr.', 'Jane', 'Doe', 'PhD', '456 Oak Ave', 'Suite 200', 'Boston', 'MA', '02101', 'USA'],
    ['', 'Robert', 'Johnson', '', '789 Pine Rd', '', 'Chicago', 'IL', '60601', 'USA'],
    ['', 'Maria', 'Garcia', '', '321 Maple Dr', 'Apt 4B', 'Los Angeles', 'CA', '90001', 'USA'],
    ['Hon.', 'David', 'Lee', 'Jr.', '654 Cedar Ln', '', 'Houston', 'TX', '77001', 'USA'],
    ['', 'Sarah', 'Wilson', '', '987 Birch St', '', 'Phoenix', 'AZ', '85001', 'USA'],
    ['', 'Michael', 'Brown', '', '147 Elm Ave', 'Unit 12', 'Philadelphia', 'PA', '19101', 'USA'],
    ['', 'Emily', 'Davis', '', '258 Walnut Blvd', '', 'San Antonio', 'TX', '78201', 'USA'],
    ['', 'Christopher', 'Martinez', '', '369 Ash Ct', '', 'San Diego', 'CA', '92101', 'USA'],
    ['', 'Jessica', 'Anderson', '', '741 Oak Circle', '', 'Dallas', 'TX', '75201', 'USA']
];

// Sample address data - expanded format (UK/EU)
const UK_SAMPLE_ADDRESSES = [
    ['Title', 'First Name', 'Last Name', 'Suffix', 'Address 1', 'Address 2', 'City', 'County/Region', 'Postcode', 'Country'],
    ['', 'James', 'Smith', '', '10 Downing Street', '', 'London', '', 'SW1A 2AA', 'United Kingdom'],
    ['Dr.', 'Emma', 'Williams', 'PhD', '221B Baker Street', 'Flat 2', 'London', '', 'NW1 6XE', 'United Kingdom'],
    ['', 'Oliver', 'Brown', '', '45 High Street', '', 'Edinburgh', 'Scotland', 'EH1 1SR', 'United Kingdom'],
    ['', 'Sophie', 'Jones', '', '78 Queen Street', 'Suite 3', 'Cardiff', 'Wales', 'CF10 2GP', 'United Kingdom'],
    ['Mr.', 'William', 'Taylor', '', '23 Victoria Road', '', 'Manchester', 'Greater Manchester', 'M1 2HN', 'United Kingdom'],
    ['', 'Charlotte', 'Davies', '', '156 Castle Street', '', 'Belfast', 'Northern Ireland', 'BT1 1HE', 'United Kingdom'],
    ['', 'Harry', 'Wilson', '', '89 Church Lane', 'Unit 4', 'Birmingham', 'West Midlands', 'B1 1AA', 'United Kingdom'],
    ['', 'Amelia', 'Evans', '', '34 Park Avenue', '', 'Glasgow', 'Scotland', 'G1 1XQ', 'United Kingdom'],
    ['', 'George', 'Thomas', '', '67 Market Place', '', 'Bristol', '', 'BS1 3AE', 'United Kingdom'],
    ['', 'Isla', 'Roberts', '', '12 Abbey Road', '', 'Liverpool', 'Merseyside', 'L1 9AA', 'United Kingdom']
];

// Get sample addresses based on current region
function getSampleAddresses() {
    return currentRegion === 'US' ? US_SAMPLE_ADDRESSES : UK_SAMPLE_ADDRESSES;
}

// Update format example based on region
function updateFormatExample() {
    const formatExample = document.getElementById('formatExample');
    if (!formatExample) return;

    if (currentRegion === 'US') {
        formatExample.innerHTML = `
            <strong>Expanded format (recommended):</strong><br>
            Title,First Name,Last Name,Suffix,Address 1,Address 2,City,State,Postal Code,Country<br>
            Dr.,Jane,Doe,PhD,456 Oak Ave,Suite 200,Boston,MA,02101,USA<br><br>
            <strong>Simple format (also works):</strong><br>
            Fullname,Address,City State Zip<br>
            John Smith,123 Main St,New York NY 10001
        `;
    } else {
        formatExample.innerHTML = `
            <strong>Expanded format (recommended):</strong><br>
            Title,First Name,Last Name,Suffix,Address 1,Address 2,City,County/Region,Postcode,Country<br>
            Dr.,Emma,Williams,PhD,221B Baker Street,Flat 2,London,,NW1 6XE,United Kingdom<br><br>
            <strong>Simple format (also works):</strong><br>
            Fullname,Address,City Postcode<br>
            James Smith,10 Downing Street,London SW1A 2AA
        `;
    }
}

// Download example CSV file
function downloadExampleCSV() {
    const csvContent = getSampleAddresses().map(row => row.join(',')).join('\n');

    const blob = new Blob([csvContent], { type: 'text/csv;charset=utf-8;' });
    const link = document.createElement('a');
    const url = URL.createObjectURL(blob);

    link.setAttribute('href', url);
    link.setAttribute('download', 'example-addresses.csv');
    link.style.visibility = 'hidden';
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
    URL.revokeObjectURL(url);
}

// Download example Excel file
function downloadExampleExcel() {
    // Create a new workbook
    const wb = XLSX.utils.book_new();

    // Create worksheet from array data
    const ws = XLSX.utils.aoa_to_sheet(getSampleAddresses());

    // Set column widths for new 10-column format
    ws['!cols'] = [
        { wch: 8 },   // Title
        { wch: 15 },  // First Name
        { wch: 15 },  // Last Name
        { wch: 8 },   // Suffix
        { wch: 25 },  // Address 1
        { wch: 15 },  // Address 2
        { wch: 15 },  // City
        { wch: 8 },   // State
        { wch: 12 },  // Postal Code
        { wch: 10 }   // Country
    ];

    // Add worksheet to workbook
    XLSX.utils.book_append_sheet(wb, ws, 'Addresses');

    // Generate Excel file and trigger download
    XLSX.writeFile(wb, 'example-addresses.xlsx');
}
