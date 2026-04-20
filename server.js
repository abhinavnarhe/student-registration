const express = require('express');
const XLSX = require('xlsx');
const cors = require('cors');
const fs = require('fs');
const path = require('path');

const app = express();
app.use(cors());
app.use(express.json({ limit: '50mb' }));
app.use(express.static('public'));

// ============ CONFIGURATION ============
// Use in-memory storage for Replit to avoid file locking issues
const USE_MEMORY_STORAGE = true; // Set to true for Replit, false for local
let inMemoryStudents = []; // Store data in memory

const DATA_DIR = path.join(__dirname, 'student_data');
const EXCEL_FILE = path.join(DATA_DIR, 'All_Students_Master.xlsx');

// Create directory only if using file storage
if (!USE_MEMORY_STORAGE && !fs.existsSync(DATA_DIR)) {
    fs.mkdirSync(DATA_DIR, { recursive: true });
}

// Load existing data from file if available (for persistence across restarts)
function loadExistingData() {
    if (!USE_MEMORY_STORAGE && fs.existsSync(EXCEL_FILE)) {
        try {
            const workbook = XLSX.readFile(EXCEL_FILE);
            const sheetName = workbook.SheetNames[0];
            const worksheet = workbook.Sheets[sheetName];
            inMemoryStudents = XLSX.utils.sheet_to_json(worksheet);
            console.log(`📚 Loaded ${inMemoryStudents.length} existing students`);
        } catch (err) {
            console.log('No existing data found');
        }
    }
}

// Save to file periodically (for persistence)
function saveToFile() {
    if (!USE_MEMORY_STORAGE && inMemoryStudents.length > 0) {
        try {
            const worksheet = XLSX.utils.json_to_sheet(inMemoryStudents);
            const workbook = XLSX.utils.book_new();
            XLSX.utils.book_append_sheet(workbook, worksheet, "All_Students");
            XLSX.writeFile(workbook, EXCEL_FILE);
            console.log(`💾 Saved ${inMemoryStudents.length} students to file`);
        } catch (err) {
            console.log('Error saving to file:', err.message);
        }
    }
}

// Auto-fit columns function
function autoFitColumns(worksheet) {
    if (!worksheet['!ref']) return;
    
    const range = XLSX.utils.decode_range(worksheet['!ref']);
    const colWidths = {};
    
    const headers = ["S.No", "Student Name", "Father's Name", "Address", "Pin Code",
        "Contact No", "Emergency Contact No", "Blood Group",
        "Photo File", "Signature File", "Student Folder", "Registration Date", "Registration ID"];
    
    headers.forEach((header, idx) => {
        colWidths[idx] = Math.max(header.length + 3, 15);
    });
    
    for (let row = range.s.r; row <= range.e.r; row++) {
        for (let col = range.s.c; col <= range.e.c; col++) {
            const cellAddress = XLSX.utils.encode_cell({ r: row, c: col });
            const cell = worksheet[cellAddress];
            if (cell && cell.v) {
                const cellValue = String(cell.v);
                const maxWidth = (col === 3) ? 50 : 35;
                const cellLength = Math.min(cellValue.length, maxWidth);
                colWidths[col] = Math.max(colWidths[col] || 0, cellLength + 2);
            }
        }
    }
    
    worksheet['!cols'] = [];
    for (let col = range.s.c; col <= range.e.c; col++) {
        let width = colWidths[col] || 15;
        width = Math.min(45, Math.max(12, width));
        worksheet['!cols'].push({ wch: width });
    }
    
    // Enable text wrapping
    for (let row = range.s.r; row <= range.e.r; row++) {
        for (let col = range.s.c; col <= range.e.c; col++) {
            const cellAddress = XLSX.utils.encode_cell({ r: row, c: col });
            const cell = worksheet[cellAddress];
            if (cell) {
                if (!cell.s) cell.s = {};
                cell.s.alignment = { wrapText: true, vertical: 'top', horizontal: 'left' };
            }
        }
    }
}

// Function to save student files
function saveStudentFiles(studentName, photoBuffer, signatureBuffer) {
    const safeName = studentName.replace(/[^a-zA-Z0-9]/g, '_');
    const timestamp = Date.now();
    const folderName = `${safeName}_${timestamp}`;
    const studentFolder = path.join(DATA_DIR, folderName);
    
    if (!fs.existsSync(studentFolder)) {
        fs.mkdirSync(studentFolder, { recursive: true });
    }
    
    const photoFileName = `${safeName}_photo.jpg`;
    const signatureFileName = `${safeName}_sign.jpg`;
    
    fs.writeFileSync(path.join(studentFolder, photoFileName), photoBuffer);
    fs.writeFileSync(path.join(studentFolder, signatureFileName), signatureBuffer);
    
    return { folderName, photoFileName, signatureFileName };
}

// Load existing data on startup
loadExistingData();

// API Endpoints
app.post('/api/submit', async (req, res) => {
    console.log('\n📥 New registration received');
    
    try {
        const { studentName, fatherName, address, pincode, contactNo,
                emergencyContact, bloodGroup, photoBase64, signatureBase64 } = req.body;
        
        // Validation
        if (!studentName || !fatherName || !address || !pincode || 
            !contactNo || !emergencyContact || !bloodGroup) {
            return res.status(400).json({ 
                success: false, 
                message: 'Missing required fields' 
            });
        }
        
        console.log(`👤 Student: ${studentName}`);
        
        // Convert base64 to buffers
        const photoBuffer = Buffer.from(photoBase64, 'base64');
        const signatureBuffer = Buffer.from(signatureBase64, 'base64');
        
        // Save files (optional - can skip if storage is limited)
        let savedFiles = { folderName: 'memory_only', photoFileName: 'in_memory', signatureFileName: 'in_memory' };
        try {
            savedFiles = saveStudentFiles(studentName, photoBuffer, signatureBuffer);
        } catch (fileError) {
            console.log('File save skipped (using memory only):', fileError.message);
        }
        
        // Create new student entry
        const newEntry = {
            "S.No": inMemoryStudents.length + 1,
            "Student Name": studentName,
            "Father's Name": fatherName,
            "Address": address,
            "Pin Code": pincode,
            "Contact No": contactNo,
            "Emergency Contact No": emergencyContact,
            "Blood Group": bloodGroup,
            "Photo File": savedFiles.photoFileName,
            "Signature File": savedFiles.signatureFileName,
            "Student Folder": savedFiles.folderName,
            "Registration Date": new Date().toLocaleString(),
            "Registration ID": `REG${Date.now()}${Math.floor(Math.random() * 1000)}`
        };
        
        // Add to in-memory storage
        inMemoryStudents.push(newEntry);
        
        // Save to file periodically
        saveToFile();
        
        // Generate Excel for download (in memory)
        const worksheet = XLSX.utils.json_to_sheet(inMemoryStudents);
        autoFitColumns(worksheet);
        const workbook = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(workbook, worksheet, "All_Students");
        const excelBuffer = XLSX.write(workbook, { type: 'buffer', bookType: 'xlsx' });
        
        console.log(`✅ Registered! Total students: ${inMemoryStudents.length}`);
        
        res.json({ 
            success: true, 
            message: `✅ Registration successful! Total students: ${inMemoryStudents.length}`,
            totalStudents: inMemoryStudents.length,
            excelBuffer: excelBuffer.toString('base64') // Send Excel back for download
        });
        
    } catch (error) {
        console.error('Error:', error);
        res.status(500).json({ 
            success: false, 
            message: error.message 
        });
    }
});

// Get all students
app.get('/api/students', (req, res) => {
    res.json({ 
        success: true, 
        students: inMemoryStudents, 
        total: inMemoryStudents.length 
    });
});

// Download Excel file
app.get('/api/download-excel', (req, res) => {
    try {
        if (inMemoryStudents.length === 0) {
            return res.status(404).json({ error: 'No data available' });
        }
        
        const worksheet = XLSX.utils.json_to_sheet(inMemoryStudents);
        autoFitColumns(worksheet);
        const workbook = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(workbook, worksheet, "All_Students");
        
        const excelBuffer = XLSX.write(workbook, { type: 'buffer', bookType: 'xlsx' });
        
        res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
        res.setHeader('Content-Disposition', 'attachment; filename=All_Students_Master.xlsx');
        res.send(excelBuffer);
        
    } catch (error) {
        res.status(500).json({ error: error.message });
    }
});

// Clear all data (admin only)
app.delete('/api/clear-data', (req, res) => {
    inMemoryStudents = [];
    if (!USE_MEMORY_STORAGE && fs.existsSync(EXCEL_FILE)) {
        fs.unlinkSync(EXCEL_FILE);
    }
    res.json({ success: true, message: 'All data cleared' });
});

// Health check
app.get('/health', (req, res) => {
    res.json({ 
        status: 'OK', 
        timestamp: new Date().toISOString(),
        totalStudents: inMemoryStudents.length,
        memoryStorage: USE_MEMORY_STORAGE
    });
});

const PORT = process.env.PORT || 3000;
app.listen(PORT, '0.0.0.0', () => {
    console.log(`
    ╔════════════════════════════════════════════════════════════╗
    ║     🚀 STUDENT REGISTRATION SYSTEM - REPLIT READY          ║
    ║                                                            ║
    ║   📡 Server: http://localhost:${PORT}                       ║
    ║   👥 Students Registered: ${inMemoryStudents.length}         ║
    ║   💾 Storage Mode: ${USE_MEMORY_STORAGE ? 'Memory (Fast)' : 'File'}           
    ║                                                            ║
    ║   📋 API Endpoints:                                        ║
    ║   • POST /api/submit - Register student                    ║
    ║   • GET  /api/students - View all students                 ║
    ║   • GET  /api/download-excel - Download Excel              ║
    ║   • GET  /health - Server status                           ║
    ╚════════════════════════════════════════════════════════════╝
    `);
});
