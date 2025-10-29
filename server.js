const express = require('express');
const multer = require('multer');
const xlsx = require('xlsx');
const cors = require('cors');
const archiver = require('archiver');
const { processItemIds } = require('./mainServer.js');

const app = express();
const port = 3000;

// Multer setup for handling file uploads in memory
const upload = multer({ storage: multer.memoryStorage() });

// Middleware
app.use(cors()); // Enable Cross-Origin Resource Sharing
app.use(express.json()); // for parsing application/json
app.use(express.urlencoded({ extended: true })); // for parsing application/x-www-form-urlencoded

/**
 * A shared processing function to be used by both endpoints.
 * It takes item IDs, runs the main logic, and sends a zip file back.
 */
async function handleProcessing(req, res, itemIds) {
    if (!itemIds || itemIds.length === 0) {
        return res.status(400).json({ error: 'No item IDs provided.' });
    }

    try {
        console.log(`Processing ${itemIds.length} items...`);
        const { sql75, sql91, excelWorkbook } = await processItemIds(itemIds);

        // Set headers for zip file download
        res.setHeader('Content-Type', 'application/zip');
        res.setHeader('Content-Disposition', 'attachment; filename=CostTypeChangeFiles.zip');

        const archive = archiver('zip', {
            zlib: { level: 9 } // Sets the compression level.
        });

        // Good practice to catch warnings (e.g. stat failures and other non-blocking errors)
        archive.on('warning', function(err) {
            if (err.code === 'ENOENT') {
                console.warn('Archiver warning: ', err);
            } else {
                throw err;
            }
        });

        // Good practice to catch this error explicitly
        archive.on('error', function(err) {
            throw err;
        });

        // Pipe archive data to the response
        archive.pipe(res);

        // Append SQL files from string
        if (sql91.length > 0) {
            archive.append(sql91.join('\n\n'), { name: 'SQLInsert91.sql' });
        }
        if (sql75.length > 0) {
            archive.append(sql75.join('\n\n'), { name: 'SQLInsert75.sql' });
        }

        // Append Excel file from workbook object
        if (excelWorkbook) {
            const excelBuffer = xlsx.write(excelWorkbook, { type: 'buffer', bookType: 'xlsx' });
            archive.append(excelBuffer, { name: 'InventoryAndJobData.xlsx' });
        }

        // Finalize the archive (this sends the response)
        await archive.finalize();

    } catch (error) {
        console.error('An error occurred during processing:', error);
        res.status(500).json({ error: 'An internal server error occurred.' });
    }
}

// Endpoint for text input
app.post('/api/process-text', (req, res) => {
    const { itemIds } = req.body; // Expects a body like { "itemIds": "id1,id2,id3" }
    const items = itemIds ? itemIds.split(',').map(id => id.trim()).filter(id => id) : [];
    handleProcessing(req, res, items);
});

// Endpoint for file upload
app.post('/api/process-file', upload.single('itemFile'), (req, res) => {
    if (!req.file) {
        return res.status(400).json({ error: 'No file uploaded.' });
    }

    const workbook = xlsx.read(req.file.buffer, { type: 'buffer' });
    const sheetName = workbook.SheetNames[0];
    const sheet = workbook.Sheets[sheetName];
    const items = [];
    for (let cell in sheet) {
        if (cell.startsWith('A') && cell !== 'A1') {
            items.push(String(sheet[cell].v));
        }
    }
    handleProcessing(req, res, items);
});

app.listen(port, () => {
    console.log(`Server listening at http://localhost:${port}`);
});


