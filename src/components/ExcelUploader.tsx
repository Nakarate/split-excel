"use client";

import React, { useState, useCallback, useMemo, memo } from 'react';
import ExcelJS from 'exceljs';

interface RowData {
  itemId: number | string;
  productNameTh: string;
  productVolume: string; // คอลัมน์สำหรับปริมาณและหน่วยวัด
}

// Helper: Map ตัวอักษรคอลัมน์เป็น Index ของ ExcelJS (A=1, B=2, C=3, ...)
const columnMap: { [key: string]: number } = {
  'A': 1, 'B': 2, 'C': 3, 'D': 4, 'E': 5, 'F': 6, 'G': 7,
  'H': 8, 'I': 9, 'J': 10, 'K': 11, 'L': 12, 'M': 13, 'N': 14,
  'O': 15, 'P': 16, 'Q': 17, 'R': 18, 'S': 19, 'T': 20, 'U': 21,
  'V': 22, 'W': 23, 'X': 24, 'Y': 25, 'Z': 26,
};
const columnLetters = Object.keys(columnMap);

const ExcelUploader: React.FC = memo(() => {
  const [data, setData] = useState<RowData[]>([]);
  const [fileName, setFileName] = useState<string>('');
  const [loading, setLoading] = useState<boolean>(false);
  const [error, setError] = useState<string | null>(null);

  // สถานะสำหรับเก็บการแมปคอลัมน์ที่ผู้ใช้เลือก
  const [selectedColumns, setSelectedColumns] = useState({
    itemIdCol: 'B',      // Default: คอลัมน์ B สำหรับ Item ID
    productNameCol: 'C', // Default: คอลัมน์ C สำหรับ Product Name (TH)
  });

  // ใช้ useMemo เพื่อคำนวณ Index ของคอลัมน์ที่เลือก
  const itemIdIndex = useMemo(() => columnMap[selectedColumns.itemIdCol], [selectedColumns.itemIdCol]);
  const fullProductNameIndex = useMemo(() => columnMap[selectedColumns.productNameCol], [selectedColumns.productNameCol]);

  // Handler สำหรับการเปลี่ยน Dropdown
  const handleColumnSelect = (field: 'itemIdCol' | 'productNameCol', letter: string) => {
    setSelectedColumns(prev => ({ ...prev, [field]: letter }));
    // เคลียร์ข้อมูลที่แสดงผลเมื่อมีการเปลี่ยนการเลือกคอลัมน์
    setData([]);
    setError(null);
  };

  /**
   * ฟังก์ชันสำหรับแยกชื่อสินค้าและปริมาณ
   */
  const separateVolume = (fullProductName: string) => {
    const trimmedName = fullProductName.trim();
    let productName = trimmedName;
    let volume = '';

    // Regex 1: Complex Volume (แข็งแกร่งที่สุด)
    const complexVolumeRegex = /(\s*(\d+[\.]?\d*)[\s\/+\-\*xX\d]*?\s*(ก\.?|กรัม|มล\.?|ml|ล\.?|ลิตร|กก\.?|kg|G|KG|ชิ้น|ea|pack|แพ็ค|ถุง|ซอง|กล่อง|มม\.?|ฟอง|ขวด|กป\.?|ลัง|ห่อ)\s*.*)$/i;
    
    // Regex 2: Simple Price Per Unit (เช่น กกละ, ตัวละ, แพ็คละ)
    const perUnitRegex = /(\s*(กก\.?ละ|ตัวละ|แพ็คละ|ชิ้นละ|ถุงละ|ซองละ)\s*)$/i; 

    // ขั้นตอนที่ 1: ตรวจสอบ Complex Volume
    let match = trimmedName.match(complexVolumeRegex);
    
    if (match) {
        volume = match[0].trim();
        productName = trimmedName.replace(complexVolumeRegex, '').trim();
    } else {
        // ขั้นตอนที่ 2: ถ้าไม่เจอ Complex Volume ให้ตรวจสอบ Simple Price Per Unit
        match = trimmedName.match(perUnitRegex);
        if (match) {
            volume = match[0].trim();
            productName = trimmedName.replace(perUnitRegex, '').trim();
        }
    }
    
    return {
        productName: productName,
        volume: volume
    };
  };

  /**
   * ฟังก์ชันสำหรับอ่านไฟล์ Excel
   */
  const readExcelFile = useCallback(async (file: File) => {
    setLoading(true);
    setError(null);
    setData([]);

    if (!itemIdIndex || !fullProductNameIndex) {
        setError('กรุณาเลือกคอลัมน์ Item ID และ Product Name ให้ถูกต้อง');
        setLoading(false);
        return;
    }
    
    try {
      const workbook = new ExcelJS.Workbook();
      const buffer = await file.arrayBuffer();
      await workbook.xlsx.load(buffer);

      const worksheet = workbook.worksheets[0];
      if (!worksheet) {
        throw new Error('ไม่พบ Worksheet ในไฟล์');
      }

      const rawExtractedData: RowData[] = [];
      
      worksheet.eachRow((row, rowNumber) => {
        if (rowNumber > 1) { // ข้ามแถว Header
          const rowValues = row.values as (string | number | Date)[]; 
          
          // ใช้ Index ที่เลือกจาก State
          const itemIdCell = rowValues[itemIdIndex];
          const itemId = itemIdCell !== undefined && itemIdCell !== null 
            ? String(itemIdCell).trim()
            : '';

          // ใช้ Index ที่เลือกจาก State
          const fullProductNameCell = rowValues[fullProductNameIndex];
          const fullProductName = fullProductNameCell !== undefined && fullProductNameCell !== null 
            ? String(fullProductNameCell).trim()
            : '';
          
          if (itemId && fullProductName) { 
            const separated = separateVolume(fullProductName);

            rawExtractedData.push({
              itemId: itemId,
              productNameTh: separated.productName, 
              productVolume: separated.volume,      
            });
          }
        }
      });

      // ==========================================================
      // 🚀 ขั้นตอนการแสดงผล: แสดงผลทั้งหมด (ไม่มีการตัดข้อมูลซ้ำ)
      // ==========================================================
      setData(rawExtractedData); // 🔴 ลบ Deduplication Logic ออกแล้ว
      setFileName(file.name);
    } catch (err) {
      console.error('Error reading Excel file:', err);
      setError(`เกิดข้อผิดพลาดในการอ่านไฟล์: ${err instanceof Error ? err.message : 'Unknown error'}`);
    } finally {
      setLoading(false);
    }
  }, [itemIdIndex, fullProductNameIndex]); // Dependencies

  /**
   * Handler เมื่อผู้ใช้เลือกไฟล์
   */
  const handleFileChange = (event: React.ChangeEvent<HTMLInputElement>) => {
    const file = event.target.files?.[0];
    if (file) {
      if (file.type === 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' || file.name.endsWith('.xlsx')) {
        readExcelFile(file);
      } else {
        setError('กรุณาเลือกไฟล์ .xlsx ที่ถูกต้องเท่านั้น');
        setData([]);
        setFileName('');
      }
    }
  };

  return (
    <div style={{ padding: '20px', border: '1px solid #ccc', borderRadius: '8px', fontFamily: 'Arial, sans-serif' }}>
      <h2>📤 อัปโหลดไฟล์ Excel (.xlsx) และกำหนดคอลัมน์</h2>

      {/* ส่วนควบคุมการเลือกคอลัมน์ */}
      <div style={{ marginBottom: '20px', padding: '15px', border: '1px solid #eee', borderRadius: '6px' }}>
        <p style={{ fontWeight: 'bold', margin: '0 0 10px 0' }}>เลือกคอลัมน์ที่จะอ่าน:</p>
        <div style={{ display: 'flex', gap: '20px' }}>
          <div>
            <label htmlFor="itemIdCol" style={{ display: 'block', marginBottom: '5px' }}>
              1. คอลัมน์ **Item ID** (Source)
            </label>
            <select
              id="itemIdCol"
              value={selectedColumns.itemIdCol}
              onChange={(e) => handleColumnSelect('itemIdCol', e.target.value)}
              style={{ padding: '8px', borderRadius: '4px', border: '1px solid #ccc' }}
            >
              {columnLetters.map(letter => (
                <option key={letter} value={letter}>
                  {letter}
                </option>
              ))}
            </select>
          </div>
          <div>
            <label htmlFor="productNameCol" style={{ display: 'block', marginBottom: '5px' }}>
              2. คอลัมน์ **Product Name (TH)** (Source)
            </label>
            <select
              id="productNameCol"
              value={selectedColumns.productNameCol}
              onChange={(e) => handleColumnSelect('productNameCol', e.target.value)}
              style={{ padding: '8px', borderRadius: '4px', border: '1px solid #ccc' }}
            >
              {columnLetters.map(letter => (
                <option key={letter} value={letter}>
                  {letter}
                </option>
              ))}
            </select>
          </div>
        </div>
      </div>
      {/* สิ้นสุดส่วนควบคุมการเลือกคอลัมน์ */}

      <input
        type="file"
        accept=".xlsx"
        onChange={handleFileChange}
        disabled={loading}
      />
      
      {loading && <p style={{ color: '#007bff' }}>⏳ กำลังอ่านไฟล์...</p>}
      {error && <p style={{ color: 'red', fontWeight: 'bold' }}>🛑 {error}</p>}
      
      {data.length > 0 && (
        <div style={{ marginTop: '20px' }}>
          <h3>✅ ข้อมูลที่อ่านได้ทั้งหมดจากไฟล์: **{fileName}**</h3>
          <p>จำนวนรายการทั้งหมด: **{data.length}**</p>
          
          <table style={{ borderCollapse: 'collapse', width: '100%', marginTop: '10px' }}>
            <thead>
              <tr style={{ backgroundColor: '#f2f2f2' }}>
                <th style={{ border: '1px solid #ddd', padding: '10px', textAlign: 'left' }}>Item ID ({selectedColumns.itemIdCol})</th>
                <th style={{ border: '1px solid #ddd', padding: '10px', textAlign: 'left' }}>Product Name (TH)</th>
                <th style={{ border: '1px solid #ddd', padding: '10px', textAlign: 'left' }}>ปริมาณ/หน่วยวัด</th>
              </tr>
            </thead>
            <tbody>
              {data.map((row, index) => (
                <tr key={index} style={{ backgroundColor: index % 2 === 0 ? '#ffffff' : '#f9f9f9' }}>
                  <td style={{ border: '1px solid #ddd', padding: '10px', fontWeight: 'bold', color: 'black' }}>{row.itemId}</td>
                  <td style={{ border: '1px solid #ddd', padding: '10px', fontWeight: 'bold', color: 'black' }}>{row.productNameTh}</td>
                  <td style={{ border: '1px solid #ddd', padding: '10px', fontWeight: 'bold', color: '#007bff' }}>{row.productVolume || '-'}</td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      )}
    </div>
  );
});

export default ExcelUploader;