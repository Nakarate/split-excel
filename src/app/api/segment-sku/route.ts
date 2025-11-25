// /app/api/segment-sku/route.ts

import { NextRequest, NextResponse } from 'next/server';
import { segmentSku } from '@/utils/segmentSku'; // ตรวจสอบ path
import ExcelJS from 'exceljs'; 

// กำหนด Index ของคอลัมน์ SKU ที่เราต้องการ (คอลัมน์ D = Index 3)
const SKU_COLUMN_INDEX = 3; 
const HEADER_ROW_INDEX = 0; // ใน rawData array แถว Header คือ Index 0 (แถวแรกที่อ่านได้)

export async function POST(req: NextRequest) {
    try {
        const formData = await req.formData();
        const file = formData.get('file') as File | null;

        if (!file) { return NextResponse.json({ error: 'No file uploaded.' }, { status: 400 }); }

        // อ่านไฟล์เป็น Array Buffer สำหรับไฟล์ไบนารี (.xlsx)
        const fileBuffer = await file.arrayBuffer();

        const workbook = new ExcelJS.Workbook();
        await workbook.xlsx.load(fileBuffer); 

        const worksheet = workbook.getWorksheet(1);
        if (!worksheet) { return NextResponse.json({ error: 'File contains no worksheets.' }, { status: 400 }); }

        const rawData: string[][] = [];
        
        // วนลูปอ่านข้อมูลทุกแถวอย่างปลอดภัย
        worksheet.eachRow((row, rowNumber) => {
            const values = row.values;
            
            // FIX: ตรวจสอบให้แน่ใจว่า 'row.values' เป็น Array และไม่ว่าง
            if (!Array.isArray(values) || values.length === 0) {
                return; 
            }

            // ใช้ .slice(1) เพื่อตัดค่า Index 0 (ตามรูปแบบ ExcelJS)
            const rowValues = values.slice(1).map((cellOrValue) => { 
                // แปลงค่าเซลล์เป็น string อย่างปลอดภัย
                // ใช้ String() เพื่อจัดการกับค่า Date, Number, หรือ Object ที่อาจอยู่ใน cell.value
                const value = (cellOrValue && typeof cellOrValue === 'object' && 'value' in cellOrValue) 
                              ? cellOrValue.value 
                              : cellOrValue;

                return (String(value || '')).trim();
            });

            rawData.push(rowValues); 
        });

        if (rawData.length < 2) { 
            return NextResponse.json({ error: 'File is empty or contains only header row.' }, { status: 400 });
        }

        const headers = rawData[HEADER_ROW_INDEX] || [];

        if (headers.length <= SKU_COLUMN_INDEX) {
            // ถ้าไม่พบ Col D ให้แสดงข้อความ error ที่ชัดเจน
            return NextResponse.json({ error: `File is missing Column D (Index ${SKU_COLUMN_INDEX}). Please check the file format.` }, { status: 400 });
        }

        const dataRows = rawData.slice(1); // ข้ามแถว Header
        
        // ประมวลผลการแยก SKU
        const segmentedData = dataRows.map((row: string[], index) => {
            const sku_th = row[SKU_COLUMN_INDEX] || ''; 
            const { productName, packagingDetail } = segmentSku(sku_th);
            
            // สร้าง object ที่มีข้อมูลคอลัมน์เดิม (ใช้ Header ที่อ่านได้เป็นชื่อคอลัมน์)
            const resultRow: Record<string, any> = {
                ...row.reduce((acc, val, i) => ({ ...acc, [headers[i] || `Col_${i}`]: val }), {}),
                sku_th_original: sku_th, 
                productName,
                packagingDetail,
                row_index: index + 2,
            };

            return resultRow;
        });

        return NextResponse.json({ success: true, segmentedData, headers });

    } catch (error) {
        console.error("SKU Segmentation API Error:", error);
        return NextResponse.json({ error: `Internal Server Error: ${error instanceof Error ? error.message : "Invalid Excel file format."}` }, { status: 500 });
    }
}