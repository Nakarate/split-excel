import { NextResponse } from 'next/server';
import { google } from 'googleapis';
import * as XLSX from 'xlsx';

// Define the expected type for a single row of Excel data
interface ExcelRecord extends Record<string, any> {}

// ใช้ไฟล์ Service Account Key ในรูทของโปรเจกต์
const SERVICE_ACCOUNT_KEY_FILE = './service-account.json'; 

// *** CONFIGURATION ***
// !!! REMINDER: Replace 'YOUR_GOOGLE_SHEET_ID' with your actual Sheet ID !!!
const SPREADSHEET_ID = 'YOUR_GOOGLE_SHEET_ID'; 
const SHEET_NAME = 'Orders'; 
const START_COLUMN_TO_UPDATE = 'E'; // e.g., 'E' for the 5th column
const CONFIG = {
    keyColumn: 'Product ID',
    sourceValueColumn: 'Price',
};

export async function POST(req: Request) {
    try {
        const body = await req.json();
        
        // 1. Read Excel data
        const excelBuffer = Buffer.from(body.fileData, 'base64');
        const workbook = XLSX.read(excelBuffer, { type: 'buffer' });
        
        // Explicitly cast the output to the defined ExcelRecord[] type
        const excelData: ExcelRecord[] = XLSX.utils.sheet_to_json(workbook.Sheets[workbook.SheetNames[0]]);

        // --- 1. Create Lookup Map ---
        // item is now correctly typed as ExcelRecord
        const priceLookupMap = excelData.reduce((map, item) => {
            // TypeScript can now safely access properties based on the interface
            const key = item[CONFIG.keyColumn];
            const value = item[CONFIG.sourceValueColumn];
            if (key !== undefined && key !== null && key !== "") {
                map[String(key)] = value;
            }
            return map;
        }, {} as Record<string, any>); // Map uses string keys for lookup

        // --- 2. Google Sheets API Auth ---
        const auth = new google.auth.GoogleAuth({
            keyFile: SERVICE_ACCOUNT_KEY_FILE,
            scopes: ['https://www.googleapis.com/auth/spreadsheets'],
        });
        
        // ** FIX: Pass the GoogleAuth instance directly to google.sheets() **
        // This resolves the TypeScript error (ts(2769))
        const sheets = google.sheets({ version: 'v4', auth });

        // --- 3. Read Destination Data (Key Column) ---
        // Assume key column is A, starting at row 2 (to skip header)
        const keyRange = `${SHEET_NAME}!A2:A`; 
        const response = await sheets.spreadsheets.values.get({
            spreadsheetId: SPREADSHEET_ID,
            range: keyRange,
        });

        const googleSheetKeys = response.data.values || [];
        const valuesToUpdate: string[][] = [];

        // --- 4. Prepare New Values Array ---
        // Loop through keys found in Google Sheet and look up the price
        googleSheetKeys.forEach((row, index) => {
            // Keys from Sheets API are always an array of strings
            const key = String(row[0]); 
            
            // Lookup the price using the key from the sheet
            const price = priceLookupMap[key] !== undefined ? String(priceLookupMap[key]) : 'N/A';
            
            // Each element in valuesToUpdate must be an array representing a row
            valuesToUpdate.push([price]); 
        });

        // --- 5. Perform Update ---
        // The range starts from row 2 (header excluded)
        const updateRange = `${SHEET_NAME}!${START_COLUMN_TO_UPDATE}2`; 

        await sheets.spreadsheets.values.update({
            spreadsheetId: SPREADSHEET_ID,
            range: updateRange,
            valueInputOption: 'USER_ENTERED', // Apply formatting and data validation
            requestBody: {
                values: valuesToUpdate,
            },
        });

        return NextResponse.json({ 
            success: true, 
            updatedRows: valuesToUpdate.length, 
            range: updateRange 
        });

    } catch (error) {
        console.error("Google Sheet Update Error:", error);
        
        return NextResponse.json({ 
            message: 'Failed to update Google Sheet.', 
            error: (error as Error).message,
            // Optionally add error details if needed
        }, { status: 500 });
    }
}