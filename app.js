document.addEventListener('DOMContentLoaded', () => {
    // --- UI Element Selectors ---
    const btnHowToUse = document.getElementById('btn-how-to-use');
    const btnDownloadTemplate = document.getElementById('btn-download-template');
    const modalHowToUse = document.getElementById('modal-how-to-use');
    const modalClose = document.getElementById('modal-close');
    
    const dropZone = document.getElementById('drop-zone');
    const fileInput = document.getElementById('file-input');
    const uploadStatus = document.getElementById('upload-status');
    const statusTitle = document.getElementById('status-title');
    const statusDetails = document.getElementById('status-details');
    const btnGenerate = document.getElementById('btn-generate');
    
    const resultsEmptyState = document.getElementById('results-empty-state');
    const resultsContent = document.getElementById('results-content');
    const btnExportExcel = document.getElementById('btn-export-excel');
    
    // --- Modal Logic ---
    btnHowToUse.addEventListener('click', () => {
        modalHowToUse.classList.add('show');
    });
    
    modalClose.addEventListener('click', () => {
        modalHowToUse.classList.remove('show');
    });
    
    window.addEventListener('click', (e) => {
        if (e.target === modalHowToUse) {
            modalHowToUse.classList.remove('show');
        }
    });

    // --- Excel Template Generator ---
    btnDownloadTemplate.addEventListener('click', () => {
        try {
            const wb = XLSX.utils.book_new();

            // 1. General Settings Sheet
            const generalData = [
                { "Parameter": "Start Date (YYYY-MM-DD)", "Value": "2026-08-01" },
                { "Parameter": "End Date (YYYY-MM-DD)", "Value": "2026-08-07" }
            ];
            const wsGeneral = XLSX.utils.json_to_sheet(generalData);
            XLSX.utils.book_append_sheet(wb, wsGeneral, "General Settings");

            // 2. Resources Sheet
            const resourcesData = [
                { "Resource ID": "R001", "Resource Name": "Dr. Alice Smith", "Min Hours": 20, "Max Hours": 40 },
                { "Resource ID": "R002", "Resource Name": "Dr. Bob Jones", "Min Hours": 15, "Max Hours": 30 },
                { "Resource ID": "R003", "Resource Name": "Dr. Charlie Lee", "Min Hours": 10, "Max Hours": 25 }
            ];
            const wsResources = XLSX.utils.json_to_sheet(resourcesData);
            XLSX.utils.book_append_sheet(wb, wsResources, "Resources");

            // 3. Departments Sheet
            const departmentsData = [
                { "Department ID": "D001", "Department Name": "Emergency Room", "Min Hours Required": 30, "Max Hours Allowed": 60 },
                { "Department ID": "D002", "Department Name": "Pediatrics Clinic", "Min Hours Required": 20, "Max Hours Allowed": 45 },
                { "Department ID": "D003", "Department Name": "Intensive Care Unit", "Min Hours Required": 15, "Max Hours Allowed": 40 }
            ];
            const wsDepartments = XLSX.utils.json_to_sheet(departmentsData);
            XLSX.utils.book_append_sheet(wb, wsDepartments, "Departments");

            // 4. Availability & Off-Days Sheet
            const availabilityData = [
                { "Resource ID": "R001", "Date (YYYY-MM-DD)": "2026-08-03", "Status (Available/Absent)": "Absent" },
                { "Resource ID": "R002", "Date (YYYY-MM-DD)": "2026-08-04", "Status (Available/Absent)": "Absent" },
                { "Resource ID": "R003", "Date (YYYY-MM-DD)": "2026-08-05", "Status (Available/Absent)": "Absent" }
            ];
            const wsAvailability = XLSX.utils.json_to_sheet(availabilityData);
            XLSX.utils.book_append_sheet(wb, wsAvailability, "Availability & Off-Days");

            // 5. Resource-Dept Mappings Sheet
            const mappingsData = [
                { "Resource ID": "R001", "Department ID": "D001", "Can Serve (Yes/No)": "Yes", "Min Days in Dept": 2, "Max Days in Dept": 5 },
                { "Resource ID": "R001", "Department ID": "D002", "Can Serve (Yes/No)": "Yes", "Min Days in Dept": 1, "Max Days in Dept": 3 },
                { "Resource ID": "R002", "Department ID": "D002", "Can Serve (Yes/No)": "Yes", "Min Days in Dept": 2, "Max Days in Dept": 4 },
                { "Resource ID": "R002", "Department ID": "D003", "Can Serve (Yes/No)": "Yes", "Min Days in Dept": 1, "Max Days in Dept": 3 },
                { "Resource ID": "R003", "Department ID": "D001", "Can Serve (Yes/No)": "Yes", "Min Days in Dept": 1, "Max Days in Dept": 3 },
                { "Resource ID": "R003", "Department ID": "D003", "Can Serve (Yes/No)": "Yes", "Min Days in Dept": 2, "Max Days in Dept": 5 }
            ];
            const wsMappings = XLSX.utils.json_to_sheet(mappingsData);
            XLSX.utils.book_append_sheet(wb, wsMappings, "Resource-Dept Mappings");

            // Auto-adjust column widths for readability
            [wsGeneral, wsResources, wsDepartments, wsAvailability, wsMappings].forEach(ws => {
                const range = XLSX.utils.decode_range(ws['!ref']);
                const cols = [];
                for (let C = range.s.c; C <= range.e.c; ++C) {
                    let maxLen = 10;
                    for (let R = range.s.r; R <= range.e.r; ++R) {
                        const cell = ws[XLSX.utils.encode_cell({r: R, c: C})];
                        if (cell && cell.v) {
                            maxLen = Math.max(maxLen, String(cell.v).length);
                        }
                    }
                    cols.push({ wch: maxLen + 2 });
                }
                ws['!cols'] = cols;
            });

            // Write File
            XLSX.writeFile(wb, "ChronosOpt_Scheduler_Template.xlsx");
        } catch (error) {
            console.error(error);
            alert("Error downloading template: " + error.message);
        }
    });

    // --- Drag and Drop Setup Placeholder ---
    dropZone.addEventListener('click', () => fileInput.click());
    
    dropZone.addEventListener('dragover', (e) => {
        e.preventDefault();
        dropZone.style.borderColor = 'var(--color-primary)';
        dropZone.style.backgroundColor = 'var(--color-primary-light)';
    });
    
    dropZone.addEventListener('dragleave', () => {
        dropZone.style.borderColor = 'var(--color-border)';
        dropZone.style.backgroundColor = 'transparent';
    });
    
    dropZone.addEventListener('drop', (e) => {
        e.preventDefault();
        dropZone.style.borderColor = 'var(--color-border)';
        dropZone.style.backgroundColor = 'transparent';
        
        if (e.dataTransfer.files.length) {
            fileInput.files = e.dataTransfer.files;
            handleFileSelect(e.dataTransfer.files[0]);
        }
    });
    
    fileInput.addEventListener('change', (e) => {
        if (e.target.files.length) {
            handleFileSelect(e.target.files[0]);
        }
    });
    
    function handleFileSelect(file) {
        uploadStatus.classList.remove('hidden');
        statusTitle.textContent = "Selected: " + file.name;
        statusDetails.innerHTML = "Validating contents... (Ready for Stage 2 processing)";
        uploadStatus.className = "status-panel success";
        btnGenerate.removeAttribute('disabled');
    }
});
