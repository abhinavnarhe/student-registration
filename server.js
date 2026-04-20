const express = require('express');
const XLSX = require('xlsx');
const nodemailer = require('nodemailer');
const cors = require('cors');
const fs = require('fs');
const path = require('path');

const app = express();
app.use(cors());
app.use(express.json({ limit: '50mb' }));
app.use(express.static('public')); // Serve static files

// ============ CONFIGURATION ============
const DATA_DIR = path.join(__dirname, 'student_data');
const EXCEL_FILE = path.join(DATA_DIR, 'All_Students_Master.xlsx');

// Create directories if they don't exist
if (!fs.existsSync(DATA_DIR)) fs.mkdirSync(DATA_DIR, { recursive: true });

// Email configuration (optional - add your credentials)
const EMAIL_USER = process.env.EMAIL_USER || '';  // Use environment variables
const EMAIL_PASS = process.env.EMAIL_PASS || '';
let transporter = null;
let emailEnabled = false;

if (EMAIL_USER && EMAIL_PASS) {
    transporter = nodemailer.createTransport({
        service: 'gmail',
        auth: { user: EMAIL_USER, pass: EMAIL_PASS }
    });
    emailEnabled = true;
}

// Function to auto-fit columns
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

function getAllStudents() {
    if (fs.existsSync(EXCEL_FILE)) {
        try {
            const workbook = XLSX.readFile(EXCEL_FILE);
            const sheetName = workbook.SheetNames[0];
            const worksheet = workbook.Sheets[sheetName];
            const data = XLSX.utils.sheet_to_json(worksheet);
            return { workbook, worksheet, data, exists: true };
        } catch (err) {
            console.log('Error reading Excel:', err.message);
        }
    }
    return { workbook: null, worksheet: null, data: [], exists: false };
}

function appendToMasterExcel(studentData, savedFiles) {
    const existing = getAllStudents();
    let allStudents = existing.data || [];
    
    const newEntry = {
        "S.No": allStudents.length + 1,
        "Student Name": studentData.studentName,
        "Father's Name": studentData.fatherName,
        "Address": studentData.address,
        "Pin Code": studentData.pincode,
        "Contact No": studentData.contactNo,
        "Emergency Contact No": studentData.emergencyContact,
        "Blood Group": studentData.bloodGroup,
        "Photo File": savedFiles.photoFileName,
        "Signature File": savedFiles.signatureFileName,
        "Student Folder": savedFiles.folderName,
        "Registration Date": new Date().toLocaleString(),
        "Registration ID": `REG${Date.now()}${Math.floor(Math.random() * 1000)}`
    };
    
    allStudents.push(newEntry);
    const worksheet = XLSX.utils.json_to_sheet(allStudents);
    autoFitColumns(worksheet);
    
    let workbook;
    if (existing.exists && existing.workbook) {
        workbook = existing.workbook;
        const sheetName = "All_Students";
        if (workbook.SheetNames.includes(sheetName)) {
            workbook.Sheets[sheetName] = worksheet;
        } else {
            XLSX.utils.book_append_sheet(workbook, worksheet, sheetName);
        }
    } else {
        workbook = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(workbook, worksheet, "All_Students");
    }
    
    XLSX.writeFile(workbook, EXCEL_FILE);
    return { totalStudents: allStudents.length, newStudent: newEntry };
}

function saveStudentFiles(studentData, photoBuffer, signatureBuffer) {
    const safeName = studentData.studentName.replace(/[^a-zA-Z0-9]/g, '_');
    const timestamp = Date.now();
    const folderName = `${safeName}_${timestamp}`;
    const studentFolder = path.join(DATA_DIR, folderName);
    
    if (!fs.existsSync(studentFolder)) fs.mkdirSync(studentFolder, { recursive: true });
    
    const photoFileName = `${safeName}_photo.jpg`;
    const signatureFileName = `${safeName}_sign.jpg`;
    
    fs.writeFileSync(path.join(studentFolder, photoFileName), photoBuffer);
    fs.writeFileSync(path.join(studentFolder, signatureFileName), signatureBuffer);
    
    return { folderName, photoFileName, signatureFileName };
}

// API Endpoints
app.post('/api/submit', async (req, res) => {
    console.log('\n📥 New registration received');
    
    try {
        const { studentName, fatherName, address, pincode, contactNo,
                emergencyContact, bloodGroup, photoBase64, signatureBase64 } = req.body;
        
        if (!studentName || !fatherName || !address || !pincode || 
            !contactNo || !emergencyContact || !bloodGroup) {
            return res.status(400).json({ success: false, message: 'Missing required fields' });
        }
        
        const photoBuffer = Buffer.from(photoBase64, 'base64');
        const signatureBuffer = Buffer.from(signatureBase64, 'base64');
        
        const savedFiles = saveStudentFiles({ studentName }, photoBuffer, signatureBuffer);
        const excelResult = appendToMasterExcel({
            studentName, fatherName, address, pincode, contactNo, emergencyContact, bloodGroup
        }, savedFiles);
        
        res.json({ 
            success: true, 
            message: `✅ Registration successful! Total students: ${excelResult.totalStudents}`,
            totalStudents: excelResult.totalStudents
        });
        
    } catch (error) {
        console.error('Error:', error);
        res.status(500).json({ success: false, message: error.message });
    }
});

app.get('/api/students', (req, res) => {
    try {
        if (fs.existsSync(EXCEL_FILE)) {
            const workbook = XLSX.readFile(EXCEL_FILE);
            const sheetName = workbook.SheetNames[0];
            const worksheet = workbook.Sheets[sheetName];
            const data = XLSX.utils.sheet_to_json(worksheet);
            res.json({ success: true, students: data, total: data.length });
        } else {
            res.json({ success: true, students: [], total: 0 });
        }
    } catch (error) {
        res.status(500).json({ success: false, message: error.message });
    }
});

app.get('/api/download-excel', (req, res) => {
    if (fs.existsSync(EXCEL_FILE)) {
        res.download(EXCEL_FILE, 'All_Students_Master.xlsx');
    } else {
        res.status(404).json({ error: 'No data available' });
    }
});

const PORT = process.env.PORT || 3000;
app.listen(PORT, () => {
    console.log(`✅ Server running on port ${PORT}`);
});