// src/components/FileToFileMapper.tsx
'use client'; 
import React, { useState, useCallback } from 'react';
import { useDropzone } from 'react-dropzone';
import * as XLSX from 'xlsx';

// TypeScript Interface สำหรับข้อมูลไฟล์ Excel
interface ExcelRecord extends Record<string, any> {}

// CONFIGURATION
const CONFIG = {
  keyColumn: 'Product ID', 
  sourceValueColumn: 'Price', 
  destinationNewColumn: 'Calculated Price' 
};

export default function FileToFileMapperPOC() {
  const [files, setFiles] = useState<{ name: string; type: string; json: ExcelRecord[] }[]>([]);
  const [outputData, setOutputData] = useState<ExcelRecord[] | null>(null);
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState<string | null>(null);

  // Helper: Reads the first sheet of an Excel file into a JSON array
  const readExcelFile = (file: File): Promise<ExcelRecord[]> => {
    return new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = (e) => {
        try {
          const data = new Uint8Array(e.target!.result as ArrayBuffer);
          const workbook = XLSX.read(data, { type: 'array' });
          const firstSheetName = workbook.SheetNames[0];
          const worksheet = workbook.Sheets[firstSheetName];
          const json: ExcelRecord[] = XLSX.utils.sheet_to_json(worksheet);
          resolve(json);
        } catch (err) {
          reject(new Error(`Error reading ${file.name}: Check if it's a valid Excel file.`));
        }
      };
      reader.onerror = () => reject(new Error(`File read error for ${file.name}`));
      reader.readAsArrayBuffer(file);
    });
  };

  const onDrop = useCallback(async (acceptedFiles: File[]) => {
    if (acceptedFiles.length !== 2) {
      setError("Please drop exactly **two** files: Source and Destination.");
      return;
    }
    setError(null);
    setLoading(true);
    setFiles([]);

    try {
      const sourceData = await readExcelFile(acceptedFiles[0]);
      const destinationData = await readExcelFile(acceptedFiles[1]);

      setFiles([
        { name: acceptedFiles[0].name, type: 'Source', json: sourceData },
        { name: acceptedFiles[1].name, type: 'Destination', json: destinationData }
      ]);
    } catch (err) {
      setError((err as Error).message);
    } finally {
      setLoading(false);
    }
  }, []);

  const { getRootProps, getInputProps } = useDropzone({ onDrop });

  // CORE MAPPING LOGIC
  const handleMapData = () => {
    if (files.length !== 2) return;
    setLoading(true);

    const sourceFile = files.find(f => f.type === 'Source');
    const destinationFile = files.find(f => f.type === 'Destination');

    if (!sourceFile || !destinationFile) return;

    // 1. Create Lookup Map
    const priceLookupMap = sourceFile.json.reduce((map, item) => {
      const key = item[CONFIG.keyColumn];
      const value = item[CONFIG.sourceValueColumn];
      if (key !== undefined) map[key] = value;
      return map;
    }, {} as Record<string, any>); // Map from string key to any value

    // 2. Update Destination Data
    const updatedData = destinationFile.json.map(record => {
      const key = record[CONFIG.keyColumn];
      const mappedValue = priceLookupMap[key];

      if (mappedValue !== undefined) {
        record[CONFIG.destinationNewColumn] = mappedValue;
      } else {
        record[CONFIG.destinationNewColumn] = 'NOT FOUND';
      }
      return record;
    });

    setOutputData(updatedData);
    setLoading(false);
  };

  const handleDownload = () => {
    if (!outputData) return;
    const newWorksheet = XLSX.utils.json_to_sheet(outputData);
    const newWorkbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(newWorkbook, newWorksheet, "Updated Data");
    XLSX.writeFile(newWorkbook, `Mapped_File_Output_${Date.now()}.xlsx`);
  };

  return (
    <div style={{ padding: 20, maxWidth: 800, margin: 'auto' }}>
      <h1>POC 1: Excel File-to-File Mapper (TS App Router)</h1>
      {/* ... ส่วน UI อื่นๆ เหมือนเดิม ... */}
      <div {...getRootProps()} style={{ border: '2px dashed #0070f3', padding: 30, textAlign: 'center', marginBottom: 20, cursor: 'pointer' }}>
        <input {...getInputProps()} />
        <p>Drop **Source File (1)** and **Destination File (2)** here.</p>
      </div>
      {loading && <p>Processing...</p>}
      {error && <p style={{ color: 'red' }}>Error: {error}</p>}

      {files.length === 2 && (
        <>
          <p>✅ Files Loaded: **Source:** {files[0].name} | **Destination:** {files[1].name}</p>
          <button 
            onClick={handleMapData} 
            disabled={loading}
            style={{ padding: '10px 20px', marginRight: 10, backgroundColor: '#0070f3', color: 'white', border: 'none' }}
          >
            2. Run Mapping
          </button>
        </>
      )}

      {outputData && (
        <button onClick={handleDownload} style={{ padding: '10px 20px', backgroundColor: 'green', color: 'white', border: 'none' }}>
          3. Download Updated File
        </button>
      )}

      {/* ... Preview UI ... */}
    </div>
  );
}