// /app/segment/page.tsx (ใช้โค้ดเดิม)

'use client';

import { useState, useMemo } from 'react';
import { SegmentedSkuResult } from '@/utils/segmentSku'; // ตรวจสอบ path

// ... (Interface และ State Definitions เหมือนเดิม) ...
interface ResultRow extends SegmentedSkuResult {
    sku_th_original: string;
    row_index: number;
    [key: string]: any; 
}
interface ApiData {
    segmentedData: ResultRow[];
    headers: string[];
}


export default function SegmentPage() {
    const [file, setFile] = useState<File | null>(null);
    const [results, setResults] = useState<ResultRow[]>([]);
    const [headers, setHeaders] = useState<string[]>([]);
    const [loading, setLoading] = useState(false);
    const [error, setError] = useState<string | null>(null);

    const handleFileChange = (event: React.ChangeEvent<HTMLInputElement>) => {
        if (event.target.files && event.target.files.length > 0) {
            setFile(event.target.files[0]);
            setError(null);
            setResults([]);
            setHeaders([]);
        } else {
            setFile(null);
        }
    };

    const handleUpload = async (event: React.FormEvent) => {
        event.preventDefault();
        if (!file) {
            setError('กรุณาเลือกไฟล์ CSV/Excel.');
            return;
        }

        setLoading(true);
        setError(null);
        setResults([]);
        setHeaders([]);

        const formData = new FormData();
        formData.append('file', file);

        try {
            const response = await fetch('/api/segment-sku', {
                method: 'POST',
                body: formData,
            });

            if (!response.ok) {
                const errorData = await response.json();
                throw new Error(errorData.error || 'การประมวลผลล้มเหลว.');
            }

            const data: ApiData = await response.json();
            setResults(data.segmentedData || []);
            setHeaders(data.headers || []);
        } catch (err: any) {
            setError(err.message || 'เกิดข้อผิดพลาดขณะส่งไฟล์.');
        } finally {
            setLoading(false);
        }
    };
    
    // คอลัมน์ที่ต้องการแสดงผลจากไฟล์เดิม (คอลัมน์ A ถึง D)
    const displayHeaders = useMemo(() => {
        if (headers.length === 0) return [];
        // แสดงคอลัมน์ A, B, C, D
        return headers.slice(0, 4); 
    }, [headers]);


    return (
        <div className="p-8 max-w-7xl mx-auto">
            <h1 className="text-3xl font-bold mb-6">เครื่องมือแยก SKU (Product Segmentation)</h1>
            <p className="mb-4">อัปโหลดไฟล์ **Excel (.xlsx)** หรือ CSV ที่มีข้อมูล SKU ใน **คอลัมน์ D**</p>
            
            <form onSubmit={handleUpload} className="mb-8 p-6 border rounded-lg shadow-md bg-white">
                <div className="flex items-center space-x-4">
                    <input
                        type="file"
                        // รับทั้ง XLSX และ CSV
                        accept=".csv, application/vnd.openxmlformats-officedocument.spreadsheetml.sheet, application/vnd.ms-excel"
                        onChange={handleFileChange}
                        className="file:mr-4 file:py-2 file:px-4 file:rounded-full file:border-0 file:text-sm file:font-semibold file:bg-blue-50 file:text-blue-700 hover:file:bg-blue-100"
                    />
                    <button
                        type="submit"
                        disabled={!file || loading}
                        className={`px-6 py-2 rounded-full text-white font-semibold transition duration-150 
                            ${!file || loading ? 'bg-gray-400' : 'bg-green-600 hover:bg-green-700'}`}
                    >
                        {loading ? 'กำลังประมวลผล...' : 'อัปโหลดและแยกข้อมูล'}
                    </button>
                </div>
                {file && <p className="mt-2 text-sm text-gray-500">ไฟล์ที่เลือก: **{file.name}**</p>}
                {error && <p className="mt-4 text-red-600 font-medium">❌ ข้อผิดพลาด: {error}</p>}
            </form>
            
            <hr className="my-8" />

            {results.length > 0 && (
                <div className="mt-8">
                    <h2 className="text-2xl font-semibold mb-4">✅ ผลลัพธ์ ({results.length} รายการ)</h2>
                    <div className="overflow-x-auto border rounded-lg">
                        <table className="min-w-full divide-y divide-gray-200">
                            <thead className="bg-gray-50">
                                <tr>
                                    {displayHeaders.map((header, index) => (
                                        <th key={header} className="px-6 py-3 text-left text-xs font-medium text-gray-500 uppercase tracking-wider">
                                            {header} {index === 3 ? '(SKU/D)' : ''} {/* คอลัมน์ D */}
                                        </th>
                                    ))}
                                    <th className="px-6 py-3 text-left text-xs font-medium text-gray-500 uppercase tracking-wider">Product Name</th>
                                    <th className="px-6 py-3 text-left text-xs font-medium text-gray-500 uppercase tracking-wider">Packaging/Size Detail</th>
                                </tr>
                            </thead>
                            <tbody className="bg-white divide-y divide-gray-200 text-sm">
                                {results.slice(0, 50).map((row, index) => (
                                    <tr key={index}>
                                        {displayHeaders.map(header => (
                                            <td key={header} className="px-6 py-4 whitespace-nowrap text-gray-900">
                                                {row[header]}
                                            </td>
                                        ))}
                                        <td className="px-6 py-4 whitespace-nowrap text-green-700 font-medium">{row.productName}</td>
                                        <td className="px-6 py-4 whitespace-nowrap text-blue-700">{row.packagingDetail}</td>
                                    </tr>
                                ))}
                            </tbody>
                        </table>
                    </div>
                </div>
            )}
        </div>
    );
}