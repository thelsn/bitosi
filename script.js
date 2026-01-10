let globalRows = [];
let categoryMap = new Map(); // Raw -> Default Guess

document.getElementById('scanBtn').addEventListener('click', scanFile);
document.getElementById('downloadBtn').addEventListener('click', generateCSV);

async function scanFile() {
    const fileInput = document.getElementById('upload');
    const mappingSection = document.getElementById('mappingSection');
    const tbody = document.getElementById('mappingTableBody');
    const statusDiv = document.getElementById('status');
    
    statusDiv.textContent = '';
    statusDiv.className = '';
    tbody.innerHTML = '';
    mappingSection.style.display = 'none';

    if (!fileInput.files.length) {
        showStatus('Please select a file first.', 'error');
        return;
    }

    try {
        const file = fileInput.files[0];
        const data = await file.arrayBuffer();
        const workbook = XLSX.read(data, {type: 'array'});
        const firstSheetName = workbook.SheetNames[0];
        const worksheet = workbook.Sheets[firstSheetName];
        
        globalRows = XLSX.utils.sheet_to_json(worksheet, {header: 1, defval: ""});

        if (!globalRows || globalRows.length === 0) {
            throw new Error("The file appears to be empty.");
        }

        // Scan for categories
        const foundCategories = new Set();
        let currentCategoryName = "Unknown";

        for (let i = 0; i < globalRows.length; i++) {
            const row = globalRows[i];
            // Skip empty
            if (!row || row.every(cell => !cell || cell.toString().trim() === "")) continue;

            // Detection logic (same as before)
            const firstCell = (row[0] || "").toString().trim();
            if (firstCell.includes("Discipline Category")) {
                // Look back for category name
                for (let j = i - 1; j >= 0; j--) {
                    const prevRowFirstCell = (globalRows[j][0] || "").toString().trim();
                    if (prevRowFirstCell && !prevRowFirstCell.toLowerCase().includes("south west winter series")) {
                        currentCategoryName = prevRowFirstCell;
                        foundCategories.add(currentCategoryName);
                        break;
                    }
                }
            }
        }

        if (foundCategories.size === 0) {
            showStatus("No categories found. Check file format.", "error");
            return;
        }

        // Render Mapping Table
        foundCategories.forEach(rawCat => {
            const tr = document.createElement('tr');
            
            const tdName = document.createElement('td');
            tdName.textContent = rawCat;
            
            const tdInput = document.createElement('td');
            const input = document.createElement('input');
            input.type = 'text';
            input.className = 'cat-input';
            input.dataset.raw = rawCat;
            input.value = guessCategory(rawCat); // Pre-fill with guess
            input.style.width = "95%";
            input.style.padding = "5px";
            
            tdInput.appendChild(input);
            tr.appendChild(tdName);
            tr.appendChild(tdInput);
            tbody.appendChild(tr);
        });

        mappingSection.style.display = 'block';

    } catch (err) {
        console.error(err);
        showStatus('Error scanning file: ' + err.message, 'error');
    }
}

function generateCSV() {
    try {
        // Build map from inputs
        const inputs = document.querySelectorAll('.cat-input');
        const userMap = {};
        inputs.forEach(input => {
            userMap[input.dataset.raw] = input.value.trim();
        });

        const generatedData = [];
        const targetHeader = [
            "RaceNumber", "NumberCompetitors", "CardNumbers", "MembershipNumbers", "Forenames",
            "Surnames", "Name (Free Format)", "Category", "Club", "Country", "CourseClass",
            "StartTime", "StartTimePreference", "EnvelopeNumber", "NonCompetitive", "Seeded",
            "NotUsed", "Handicap", "RegistrationNotes", "Entry System IDs", "Eligibility",
            "SocialMedia", "GenderDOB", "NotUsed", "NotUsed", "NotUsed", "NotUsed",
            "CustomField1", "CustomField2"
        ];
        generatedData.push(targetHeader);

        let currentCategoryName = "Unknown";
        let currentBlockHeaders = null;
        let raceNumberCounter = 1;

        for (let i = 0; i < globalRows.length; i++) {
            const row = globalRows[i];
            
            if (!row || row.every(cell => !cell || cell.toString().trim() === "")) continue;

            const firstCell = (row[0] || "").toString().trim();
            
            // Block Detection
            if (firstCell.includes("Discipline Category")) {
                for (let j = i - 1; j >= 0; j--) {
                    const prevRowFirstCell = (globalRows[j][0] || "").toString().trim();
                    if (prevRowFirstCell && !prevRowFirstCell.toLowerCase().includes("south west winter series")) {
                        currentCategoryName = prevRowFirstCell;
                        break;
                    }
                }
                currentBlockHeaders = null;
                continue;
            }

            // Header Detection
            const rowStr = row.map(c => c.toString()).join(" ");
            if (rowStr.includes("First Name") && rowStr.includes("Last Name")) {
                currentBlockHeaders = row.map(cell => cleanHeader(cell));
                continue;
            }

            // Data Processing
            if (currentBlockHeaders && currentCategoryName) {
                const fnIndex = currentBlockHeaders.indexOf("First Name");
                const lnIndex = currentBlockHeaders.indexOf("Last Name");
                
                if (fnIndex !== -1 && lnIndex !== -1 && row[fnIndex] && row[lnIndex]) {
                    const sourceData = {};
                    currentBlockHeaders.forEach((header, index) => {
                        sourceData[header] = row[index];
                    });
                    
                    const targetCat = userMap[currentCategoryName] || currentCategoryName;
                    const mappedRow = mapRow(sourceData, targetCat, raceNumberCounter++);
                    generatedData.push(mappedRow);
                }
            }
        }

        downloadCSV(generatedData, "converted_entries.csv");
        showStatus(`Converted ${generatedData.length - 1} entries successfully!`, 'success');
        
    } catch (err) {
        console.error(err);
        showStatus('Error generating CSV: ' + err.message, 'error');
    }
}

// Helper logic for default guesses
function guessCategory(rawCategoryName) {
    const catName = rawCategoryName.toUpperCase();
    
    let targetGender = "Open";
    
    if (catName.includes("GIRL") || catName.includes("WOMEN") || catName.includes("LADIES") || catName.includes("FEMALE")) {
        targetGender = "Female";
    }

    const ageMatch = catName.match(/U(\d+)/);
    if (ageMatch) {
        const age = parseInt(ageMatch[1], 10);
        // Map U16 (and below) to specific age category
        if (age <= 16) {
            return `${targetGender} Under ${age}`;
        }
    }

    // Map common adult categories to "Senior"
    if (catName.includes("SENIOR") || catName.includes("JUNIOR") || catName.includes("VET") || catName.includes("OPEN")) {
        return `${targetGender} Senior`;
    }

    // Capture "Women" only category without other keywords
    if (catName === "WOMEN" || catName === "WOMEN ONLY") {
        return "Female Senior";
    }

    // Default to raw category name if no specific mapping rule applies
    return rawCategoryName;

}

function cleanHeader(val) {
    if (!val) return "";
    return val.toString().replace(/^[="]+/, '').replace(/["]+$/, '').trim();
}

function cleanValue(val) {
    if (!val) return "";
    return val.toString().replace(/^[="]+/, '').replace(/["]+$/, '').trim();
}

function mapRow(source, targetCatName, raceNum) {
    const row = new Array(29).fill("");
    
    // 0: RaceNumber
    row[0] = raceNum;
    
    // 3: Member No. - REQUEST: Don't bother -> Left Empty
    row[3] = ""; 

    // 4: Forenames
    row[4] = cleanValue(source["First Name"]);
    
    // 5: Surnames
    row[5] = cleanValue(source["Last Name"]);
    
    // 7: Category
    row[7] = targetCatName; 
    
    // 8: Club
    row[8] = cleanValue(source["Club / Team Name"] || "");
    
    // 9: Country
    row[9] = cleanValue(source["Country"] || ""); 
    
    // 10: CourseClass
    row[10] = targetCatName;
    
    // 19: Entry System IDs - REQUEST: Don't bother -> Left Empty
    row[19] = ""; 

    // 22: DOB / GenderDOB
    row[22] = cleanValue(source["DOB"] || "");

    return row;
}

function downloadCSV(dataArray, filename) {
    const csvContent = dataArray.map(row => 
        row.map(cell => {
            const cellStr = (cell === null || cell === undefined) ? "" : cell.toString();
            if (cellStr.includes(",") || cellStr.includes('"') || cellStr.includes("\n")) {
                return `"${cellStr.replace(/"/g, '""')}"`;
            }
            return cellStr;
        }).join(",")
    ).join("\n");

    const blob = new Blob([csvContent], { type: 'text/csv;charset=utf-8;' });
    const link = document.createElement("a");
    if (link.download !== undefined) {
        const url = URL.createObjectURL(blob);
        link.setAttribute("href", url);
        link.setAttribute("download", filename);
        link.style.visibility = 'hidden';
        document.body.appendChild(link);
        link.click();
        document.body.removeChild(link);
    }
}

function showStatus(msg, type) {
    const el = document.getElementById('status');
    el.innerHTML = msg;
    el.className = type;
}