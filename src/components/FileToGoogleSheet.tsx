// src/components/FileToGoogleSheet.tsx
'use client';
import React, { useState, useCallback } from 'react';
import { useDropzone } from 'react-dropzone';

export default function FileToGoogleSheetPOC() {
    const [file, setFile] = useState<File | null>(null);
    const [loading, setLoading] = useState(false);
    const [status, setStatus] = useState('');
    const [error, setError] = useState<string | null>(null);

    // Helper: Reads Excel file into Base64 string for API transfer
    const readExcelAsBase64 = (file: File): Promise<string> => {
        return new Promise((resolve, reject) => {
            const reader = new FileReader();
            reader.onload = (e) => {
                const base64String = (e.target!.result as string).split(',')[1];
                resolve(base64String);
            };
            reader.onerror = () => reject(new Error("File read error."));
            reader.readAsDataURL(file);
        });
    };

    const onDrop = useCallback((acceptedFiles: File[]) => {
        if (acceptedFiles.length !== 1) {
            setError("Please drop exactly **one** Source File.");
            return;
        }
        setError(null);
        setFile(acceptedFiles[0]);
        setStatus(`File selected: ${acceptedFiles[0].name}`);
    }, []);

    const { getRootProps, getInputProps } = useDropzone({ onDrop });

    const handleUpdateSheet = async () => {
        if (!file) {
            alert("Please select a file first.");
            return;
        }
        setLoading(true);
        setError(null);
        setStatus('Reading file and preparing for API call...');

        try {
            const base64Data = await readExcelAsBase64(file);

            setStatus('Sending data to Next.js API Route for Google Sheet update...');
            const response = await fetch('/api/update-sheet', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({ fileData: base64Data, fileName: file.name }),
            });

            const result = await response.json();

            if (!response.ok) {
                throw new Error(result.error || result.message || 'API call failed');
            }

            setStatus(`✅ Success! ${result.updatedRows} rows updated in range ${result.range}. Check your Google Sheet.`);

        } catch (err) {
            setError((err as Error).message);
            setStatus('Update failed.');
        } finally {
            setLoading(false);
        }
    };

    return (
        <div style={{ padding: 20, maxWidth: 800, margin: 'auto' }}>
            <h1>POC 2: Excel File-to-Google Sheet Updater (TS App Router)</h1>
            {/* ... UI ... */}
            <div {...getRootProps()} style={{ border: '2px dashed #ff9900', padding: 30, textAlign: 'center', marginBottom: 20, cursor: 'pointer' }}>
                <input {...getInputProps()} />
                <p>Drag 'n' drop **Source Excel File** here.</p>
            </div>

            <p>Current Status: **{status}**</p>

            {file && (
                <button 
                onClick={handleUpdateSheet} 
                disabled={loading}
                style={{ padding: '10px 20px', backgroundColor: '#ff9900', color: 'white', border: 'none' }}
                >
                {loading ? 'Processing...' : '1. Upload & Update Google Sheet'}
                </button>
            )}

            {error && <p style={{ color: 'red', marginTop: 10 }}>Error: {error}</p>}
        </div>
    );
}