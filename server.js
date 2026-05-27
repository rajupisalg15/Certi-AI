require('dotenv').config();
const express = require('express');
const multer = require('multer');
const axios = require('axios');
const FormData = require('form-data');
const ExcelJS = require('exceljs');
const fs = require('fs');
const path = require('path');

const app = express();
const port = process.env.PORT || 3000;

app.use(express.static('public'));
app.use(express.json());

// Ensure directories exist
const uploadDir = path.join(__dirname, 'uploads');
const downloadDir = path.join(__dirname, 'downloads');
if (!fs.existsSync(uploadDir)) fs.mkdirSync(uploadDir);
if (!fs.existsSync(downloadDir)) fs.mkdirSync(downloadDir);

// Multer setup for file uploads
const storage = multer.diskStorage({
    destination: function (req, file, cb) {
        cb(null, 'uploads/');
    },
    filename: function (req, file, cb) {
        cb(null, Date.now() + path.extname(file.originalname));
    }
});
const upload = multer({ storage: storage });

// Helper to convert Google Drive shareable link to direct download link
function getDriveDownloadUrl(url) {
    const fileIdMatch = url.match(/\/d\/([a-zA-Z0-9_-]+)/) || url.match(/id=([a-zA-Z0-9_-]+)/);
    if (fileIdMatch) {
        return `https://drive.google.com/uc?id=${fileIdMatch[1]}&export=download`;
    }
    return null;
}

// Download file from Google Drive
async function downloadFromDrive(downloadUrl, dest) {
    const response = await axios({
        url: downloadUrl,
        method: 'GET',
        responseType: 'stream'
    });
    
    return new Promise((resolve, reject) => {
        const writer = fs.createWriteStream(dest);
        response.data.pipe(writer);
        let error = null;
        writer.on('error', err => {
            error = err;
            writer.close();
            reject(err);
        });
        writer.on('close', () => {
            if (!error) resolve(dest);
        });
    });
}

// Perform OCR using OCR.Space API
async function performOCR(filePath) {
    try {
        let data = new FormData();
        data.append('file', fs.createReadStream(filePath));
        data.append('apikey', process.env.OCR_API_KEY || 'helloworld');
        data.append('filetype', 'Auto'); // Auto detect language etc
        
        const response = await axios.post('https://api.ocr.space/parse/image', data, {
            headers: {
                ...data.getHeaders()
            }
        });
        
        if (response.data.IsErroredOnProcessing) {
            throw new Error('OCR API Error: ' + response.data.ErrorMessage);
        }
        
        if (response.data.ParsedResults && response.data.ParsedResults.length > 0) {
            return response.data.ParsedResults[0].ParsedText;
        }
        return '';
    } catch (err) {
        console.error('OCR Error:', err.message);
        if (err.response?.data) console.error(err.response.data);
        const detail = err.response?.data?.ErrorMessage || err.message;
        throw new Error('OCR Failed: ' + detail);
    }
}

// Basic parser heuristically built for certificates
function parseCertificateText(text, driveLink) {
    const lines = text.split(/\r?\n/).map(l => l.trim()).filter(l => l);
    const data = {
        Name_of_Student: "N/A",
        Activity_Event: "N/A",
        Details: "N/A",
        Organized_by: "N/A",
        From_Date: "N/A",
        To_Date: "N/A",
        Venue: "N/A",
        Level: "N/A",
        Google_Drive_Link: driveLink || "N/A",
        Achievement: "N/A"
    };
    
    const textLower = text.toLowerCase();
    
    // Improved date extraction to support "July 08, 2024" and "08/07/2024"
    const months = "january|february|march|april|may|june|july|august|september|october|november|december|jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec";
    const dateRegex = new RegExp(`\\b(?:\\d{1,2}[\\/\\-\\.\\s]+(?:${months})[\\/\\-\\.\\s,]+\\d{2,4}|(?:${months})[\\s\\.\\,]+\\d{1,2}[\\s\\.\\,]+\\d{2,4}|\\d{1,2}[\\/\\-\\.]\\d{1,2}[\\/\\-\\.]\\d{2,4})\\b`, 'ig');
    let dates = [];
    let match;
    while ((match = dateRegex.exec(text)) !== null) {
        dates.push(match[0].trim());
    }
    // Remove duplicates
    dates = [...new Set(dates)];
    
    if (dates.length >= 1) data.From_Date = dates[0];
    if (dates.length >= 2) data.To_Date = dates[1];
    if (dates.length === 1) data.To_Date = dates[0];

    // Iterate lines for heuristics
    for (let i = 0; i < lines.length; i++) {
        const line = lines[i];
        const lowerLine = line.toLowerCase();
        
        // Name
        if (lowerLine.includes("this is to certify that") || lowerLine.includes("awarded to") || lowerLine.includes("proudly presented to")) {
            if (i + 1 < lines.length) data.Name_of_Student = lines[i + 1].replace(/^[:\s]+/, '').trim();
        } else if (lowerLine.startsWith("mr") || lowerLine.startsWith("ms") || lowerLine.startsWith("prof") || lowerLine.startsWith("dr")) {
            if (data.Name_of_Student === "N/A") data.Name_of_Student = line;
        }
        
        // Organized by
        if (lowerLine.includes("organized by") || lowerLine.includes("conducted by") || lowerLine.includes("hosted by")) {
             let idx = Math.max(lowerLine.indexOf("organized by"), lowerLine.indexOf("conducted by"), lowerLine.indexOf("hosted by"));
             let keyphraseLen = lowerLine.includes("organized by") ? 12 : lowerLine.includes("conducted by") ? 12 : 9;
             let remainder = line.substring(idx + keyphraseLen).replace(/^[:\s]+/, '').trim();
             
             if (remainder.length > 3) data.Organized_by = remainder;
             else if (i + 1 < lines.length) data.Organized_by = lines[i+1];
        }
        
        // Venue / College
        if (lowerLine.includes("venue")) {
             let remainder = line.substring(lowerLine.indexOf("venue") + 5).replace(/^[:\s]+/, '').trim();
             if (remainder.length > 2) data.Venue = remainder;
             else if (i + 1 < lines.length) data.Venue = lines[i+1];
        } else if (lowerLine.includes("college name") || lowerLine.includes("institute name")) {
             data.Venue = line.split(/college name|institute name/i)[1].replace(/^[:\s]+/, '').trim();
        }
        
        // Level
        if (lowerLine.includes("national") || lowerLine.includes("aicte")) data.Level = "National";
        else if (lowerLine.includes("international")) data.Level = "International";
        else if (lowerLine.includes("state")) data.Level = "State";
        // removed "institute" and "university" generic match for level to avoid false positives with Organizer names.
        
        // Achievement / Role
        if (lowerLine.includes("participation") || lowerLine.includes("participated")) data.Achievement = "Participation";
        else if (lowerLine.includes("completion") || lowerLine.includes("successfully completing") || lowerLine.includes("successfully completed")) data.Achievement = "Completion";
        else if (lowerLine.includes("excellence") || lowerLine.includes("merit") || lowerLine.includes("winner")) data.Achievement = "Merit/Winner";
        else if (lowerLine.includes("coordinator")) data.Achievement = "Coordinator";

        // Dynamic Details Extractor (Line after "completing the course", "participating in", etc.)
        if (lowerLine.includes("completing the course") || lowerLine.includes("participating in") || lowerLine.includes("completion of")) {
            if (i + 1 < lines.length && !lines[i+1].toLowerCase().includes("on ") && lines[i+1].length > 4) {
                 data.Details = lines[i+1];
            }
        }
    }

    // Fallback logic for Organizer if missing: guess by organizational suffixes
    if (data.Organized_by === "N/A") {
         const orgKeywords = ["university", "institute", "college", "foundation", "limited", "inc.", "academy", "corporation"];
         let foundOrg = lines.find(l => orgKeywords.some(k => l.toLowerCase().includes(k)) && l.split(' ').length <= 6 && !l.toLowerCase().includes("certif"));
         if (foundOrg) data.Organized_by = foundOrg.replace(/[^a-zA-Z0-9\s&,-]/g, '').trim(); // clean it
    }
    
    // Activity Event
    if (textLower.includes("internship")) data.Activity_Event = "Internship";
    else if (textLower.includes("workshop")) data.Activity_Event = "Workshop";
    else if (textLower.includes("hackathon")) data.Activity_Event = "Hackathon";
    else if (textLower.includes("seminar")) data.Activity_Event = "Seminar";
    else if (textLower.includes("conference")) data.Activity_Event = "Conference";
    else if (textLower.includes("symposium")) data.Activity_Event = "Symposium";
    else if (textLower.includes("training program")) data.Activity_Event = "Training Program";
    else if (textLower.includes("course") || textLower.includes("certification")) data.Activity_Event = "Course/Certification";
    else data.Activity_Event = "Event";

    // Details - grab some context around the event
    let detailsLine = lines.find(l => l.toLowerCase().includes("on the topic") || l.toLowerCase().includes("entitled") || (l.toLowerCase().includes("leveraging") && l.length > 20));
    if (detailsLine) {
       data.Details = detailsLine;
    } else {
       // fallback details to the event type and achievement
       data.Details = `${data.Achievement} in ${data.Activity_Event}`;
    }

    return data;
}

// AI LLM Parser for highly versatile unstructured certificate extraction
async function parseWithGemini(ocrText, driveLink) {
    try {
        const prompt = `You are a data extractor. Analyze the following unstructured text from a certificate (which may contain messy OCR errors).
Extract the following fields accurately:
- Name_of_Student
- Activity_Event (e.g. Internship, Workshop, Hackathon)
- Details (A short context on what the event was about or reason for the certificate)
- Organized_by (The organization/college strictly conducting it)
- From_Date (Extract starting date if available)
- To_Date (Extract ending date if available)
- Venue (If it is a software/tech course like Cisco, Infosys, IBM, Coursera, or mentions "virtual", strictly output "Online". Otherwise, extract College Name or City)
- Level (e.g. National, International, Institute, Department, State)
- Achievement (e.g. Completion, Participation, Merit, Excellence)
- Domain (The broad field, e.g. IT & Software, Engineering, Soft Skills, Business)
- Proficiency (Beginner, Intermediate, or Advanced based on the course difficulty/context)

If any specific data is completely missing or unclear, strictly return "N/A" for that field.

Return ONLY a valid JSON object with the exact keys described above. Nothing else.

Certificate Raw Text:
${ocrText}`;

        let response;
        let attempt = 0;
        const maxRetries = 5;
        
        while (attempt <= maxRetries) {
            try {
                response = await axios.post(
                    `https://generativelanguage.googleapis.com/v1beta/models/gemini-flash-latest:generateContent?key=${process.env.GEMINI_API_KEY}`,
                    {
                        "contents": [{"parts":[{"text": prompt}]}]
                    },
                    {
                        headers: { "Content-Type": "application/json" }
                    }
                );
                break; // Exit loop on success
            } catch (err) {
                const msg = err.response?.data?.error?.message || "";
                if (msg.includes("high demand") || err.response?.status === 503 || err.response?.status === 429) {
                    if (attempt === maxRetries) throw err;
                    
                    const waitTime = Math.pow(2, attempt + 1) * 1000; // 2s, 4s, 8s, 16s...
                    console.log(`Gemini is experiencing high demand (Attempt ${attempt + 1}). Retrying in ${waitTime/1000}s...`);
                    await new Promise(resolve => setTimeout(resolve, waitTime));
                    attempt++;
                } else {
                    throw err; // Real error (like bad format), so we stop trying
                }
            }
        }

        const responseText = response.data.candidates[0].content.parts[0].text;
        
        // Strip markdown code blocks if any
        let cleanText = responseText.replace(/```json/gi, '').replace(/```/g, '').trim();
        let jsonData = JSON.parse(cleanText);
        
        jsonData.Google_Drive_Link = driveLink || "N/A";
        
        // ensure all fields exist
        const fields = ["Name_of_Student", "Activity_Event", "Details", "Organized_by", "From_Date", "To_Date", "Venue", "Level", "Google_Drive_Link", "Achievement", "Domain", "Proficiency"];
        fields.forEach(f => {
            if (!jsonData[f]) jsonData[f] = "N/A";
        });
        
        return jsonData;
        
    } catch (err) {
        console.error("Gemini API Error:", err.message);
        if (err.response?.data) console.error(err.response.data);
        
        const detailedMsg = err.response?.data?.error?.message || err.message;
        throw new Error('AI Parsing failed: ' + detailedMsg);
    }
}

// Write to Excel File
async function ensureExcelExistsAndAppendRow(parsedData) {
    const excelPath = path.join(downloadDir, 'certificates.xlsx');
    const workbook = new ExcelJS.Workbook();
    let worksheet;
    
    if (fs.existsSync(excelPath)) {
        await workbook.xlsx.readFile(excelPath);
        worksheet = workbook.getWorksheet(1);
    } else {
        worksheet = workbook.addWorksheet('Certificates');
        worksheet.columns = [
            { header: 'Sl. No.', key: 'Sl_No', width: 8 },
            { header: 'Name of Student', key: 'Name_of_Student', width: 25 },
            { header: 'Activity / Event', key: 'Activity_Event', width: 20 },
            { header: 'Details', key: 'Details', width: 35 },
            { header: 'Organized by', key: 'Organized_by', width: 25 },
            { header: 'From Date', key: 'From_Date', width: 12 },
            { header: 'To Date', key: 'To_Date', width: 12 },
            { header: 'Venue', key: 'Venue', width: 20 },
            { header: 'Level\n(State/National/International)', key: 'Level', width: 20 },
            { header: '(Google Drive Link)', key: 'Google_Drive_Link', width: 15 },
            { header: 'Achievement', key: 'Achievement', width: 20 },
            { header: 'Domain', key: 'Domain', width: 20 },
            { header: 'Proficiency', key: 'Proficiency', width: 15 }
        ];
        
        // Header Row Styling & Borders
        const headerRow = worksheet.getRow(1);
        headerRow.font = { bold: true, name: 'Times New Roman' };
        headerRow.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
        headerRow.height = 40;
        
        headerRow.eachCell({ includeEmpty: true }, function(cell, colNumber) {
            cell.border = {
                top: {style:'medium'},
                left: {style:'medium'},
                bottom: {style:'medium'},
                right: {style:'medium'}
            };
        });
        
        // Purple Background for Achievement header (11th column)
        const achievementCell = worksheet.getCell('K1');
        achievementCell.fill = {
            type: 'pattern',
            pattern: 'solid',
            fgColor: { argb: 'FF5E35B1' } // Purple color
        };
        achievementCell.font = { bold: true, color: { argb: 'FFFFFFFF' }, name: 'Times New Roman' };
    }
    
    // Sl. No. Calculation
    let slNo = worksheet.rowCount; // If 1 header row exists, rowCount is 1, so next is 1.

    const rowArray = [
        slNo,
        parsedData.Name_of_Student,
        parsedData.Activity_Event,
        parsedData.Details,
        parsedData.Organized_by,
        parsedData.From_Date,
        parsedData.To_Date,
        parsedData.Venue,
        parsedData.Level,
        parsedData.Google_Drive_Link,
        parsedData.Achievement,
        parsedData.Domain,
        parsedData.Proficiency
    ];
    
    const addedRow = worksheet.addRow(rowArray);
    
    // Explicitly enforce row height and text wrapping
    addedRow.height = 35;
    addedRow.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
    addedRow.font = { name: 'Times New Roman' };
    
    // Apply borders to all appended cells
    addedRow.eachCell({ includeEmpty: true }, function(cell, colNumber) {
        cell.border = {
            top: {style:'thin'},
            left: {style:'medium'},
            bottom: {style:'thin'},
            right: {style:'medium'}
        };
        // Explicitly set google drive link as hyperlink
        if (colNumber === 10 && cell.value !== 'N/A') {
             cell.value = { text: cell.value, hyperlink: cell.value };
             cell.font = { color: { argb: 'FF0000FF' }, underline: true, name: 'Times New Roman' };
        }
    });

    await workbook.xlsx.writeFile(excelPath);
}

// Processing Endpoint
app.post('/api/extract', upload.single('image'), async (req, res) => {
    try {
        let filePath = null;
        let driveLink = req.body.driveLink;
        
        if (req.file) {
            filePath = req.file.path;
        } else if (driveLink) {
            const downloadUrl = getDriveDownloadUrl(driveLink);
            if (!downloadUrl) {
                return res.status(400).json({ error: 'Invalid Google Drive link provided.' });
            }
            filePath = path.join(uploadDir, `drive_${Date.now()}.jpg`);
            await downloadFromDrive(downloadUrl, filePath);
        } else {
            return res.status(400).json({ error: 'Please provide either an image file or a Google Drive link.' });
        }
        
        // Note: Free OCR.space API limits file size (usually to 1MB or 5MB)
        // Check file size and warn if it's too big, but we'll let it pass to API for simplicity
        
        let ocrText = await performOCR(filePath);
        
        console.log("=== RAW OCR TEXT ===");
        console.log(ocrText);
        console.log("====================");
        
        // Cleanup local file after OCR if necessary, but we'll leave it in uploads for now
        // if(fs.existsSync(filePath)) fs.unlinkSync(filePath);
        
        if (!ocrText) {
            return res.status(500).json({ error: 'OCR failed to extract any text from the image.'});
        }
        
        let parsedData;
        if (process.env.GEMINI_API_KEY) {
            console.log("Using Gemini AI for parsing...");
            parsedData = await parseWithGemini(ocrText, driveLink);
        } else {
            console.log("Using localized fallback Regex parser...");
            parsedData = parseCertificateText(ocrText, driveLink);
        }
        
        await ensureExcelExistsAndAppendRow(parsedData);
        
        res.json({
            message: 'Successfully extracted data and appended to Excel file.',
            data: parsedData,
            rawText: ocrText
        });
        
    } catch (error) {
        console.error(error);
        res.status(500).json({ error: error.message || 'An internal server error occurred.' });
    }
});

// Download Excel Endpoint
app.get('/api/download-excel', (req, res) => {
    const excelPath = path.join(downloadDir, 'certificates.xlsx');
    if (fs.existsSync(excelPath)) {
        res.download(excelPath, 'certificates.xlsx');
    } else {
        res.status(404).send('Excel file not found. Process a certificate first.');
    }
});

// Get All Records Endpoint
app.get('/api/records', async (req, res) => {
    try {
        const excelPath = path.join(downloadDir, 'certificates.xlsx');
        if (!fs.existsSync(excelPath)) {
            return res.json([]);
        }

        const workbook = new ExcelJS.Workbook();
        await workbook.xlsx.readFile(excelPath);
        const worksheet = workbook.getWorksheet(1);
        
        const records = [];
        worksheet.eachRow((row, rowNumber) => {
            if (rowNumber > 1) { // Skip header
                const record = {
                    Sl_No: row.getCell(1).value,
                    Name_of_Student: row.getCell(2).value,
                    Activity_Event: row.getCell(3).value,
                    Details: row.getCell(4).value,
                    Organized_by: row.getCell(5).value,
                    From_Date: row.getCell(6).value,
                    To_Date: row.getCell(7).value,
                    Venue: row.getCell(8).value,
                    Level: row.getCell(9).value,
                    Google_Drive_Link: typeof row.getCell(10).value === 'object' ? row.getCell(10).value.text : row.getCell(10).value,
                    Achievement: row.getCell(11).value,
                    Domain: row.getCell(12).value || 'N/A',
                    Proficiency: row.getCell(13).value || 'N/A'
                };
                records.push(record);
            }
        });
        
        res.json(records);
    } catch (error) {
        console.error(error);
        res.status(500).json({ error: 'Failed to retrieve records.' });
    }
});

app.listen(port, () => {
    console.log(`Server listening on port ${port}`);
});
