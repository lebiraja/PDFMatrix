import React, { useState } from 'react';
import * as XLSX from 'xlsx';
import { getDocument, GlobalWorkerOptions } from 'pdfjs-dist';
import type { TextItem } from 'pdfjs-dist/types/src/display/api';

// Set worker path
GlobalWorkerOptions.workerSrc = '/pdf.worker.min.mjs';

interface TableData {
  pageNumber: number;
  rows: string[][];
}

interface ExtractedTextItem {
  str: string;
  transform: number[];
  width: number;
  height: number;
}

const PdfToExcel: React.FC = () => {
  const [file, setFile] = useState<File | null>(null);
  const [tables, setTables] = useState<TableData[]>([]);
  const [isConverting, setIsConverting] = useState(false);
  const [isExtracting, setIsExtracting] = useState(false);
  const [conversionProgress, setConversionProgress] = useState(0);
  const [extractionMode, setExtractionMode] = useState<'auto' | 'table' | 'text'>('auto');

  const handleFileSelect = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const selectedFile = e.target.files?.[0];
    if (!selectedFile) return;

    if (selectedFile.type !== 'application/pdf') {
      alert('Please select a PDF file');
      return;
    }

    setFile(selectedFile);
    setTables([]);
    setIsExtracting(true);

    try {
      const arrayBuffer = await selectedFile.arrayBuffer();
      const pdf = await getDocument({ data: arrayBuffer }).promise;

      const extractedTables: TableData[] = [];

      for (let i = 1; i <= pdf.numPages; i++) {
        const page = await pdf.getPage(i);
        const textContent = await page.getTextContent();

        // Extract text items with position info
        const items: ExtractedTextItem[] = textContent.items
          .filter((item): item is TextItem => 'str' in item && item.str.trim() !== '')
          .map((item) => ({
            str: item.str,
            transform: item.transform,
            width: item.width,
            height: item.height,
          }));

        // Group items by Y position (rows)
        const rows = groupItemsByRows(items);

        if (rows.length > 0) {
          extractedTables.push({
            pageNumber: i,
            rows: rows,
          });
        }
      }

      setTables(extractedTables);
    } catch (error) {
      console.error('Error extracting data:', error);
      alert('Error reading PDF. Please try again.');
    } finally {
      setIsExtracting(false);
    }
  };

  const groupItemsByRows = (items: ExtractedTextItem[]): string[][] => {
    if (items.length === 0) return [];

    // Sort items by Y position (descending - PDF coordinates are bottom-up)
    const sortedItems = [...items].sort((a, b) => b.transform[5] - a.transform[5]);

    const rows: { y: number; items: ExtractedTextItem[] }[] = [];
    const threshold = 5; // Y position tolerance for same row

    for (const item of sortedItems) {
      const y = item.transform[5];
      let foundRow = rows.find(row => Math.abs(row.y - y) < threshold);

      if (foundRow) {
        foundRow.items.push(item);
      } else {
        rows.push({ y, items: [item] });
      }
    }

    // Sort items within each row by X position
    return rows.map(row => {
      row.items.sort((a, b) => a.transform[4] - b.transform[4]);
      return row.items.map(item => item.str);
    });
  };

  const convertToExcel = async () => {
    if (!file || tables.length === 0) {
      alert('Please select a PDF file first');
      return;
    }

    setIsConverting(true);
    setConversionProgress(10);

    try {
      // Create workbook
      const workbook = XLSX.utils.book_new();

      setConversionProgress(30);

      // Add each page as a sheet
      for (let i = 0; i < tables.length; i++) {
        const table = tables[i];
        const sheetName = tables.length === 1 ? 'Data' : `Page ${table.pageNumber}`;

        // Create worksheet from rows
        const worksheet = XLSX.utils.aoa_to_sheet(table.rows);

        // Auto-size columns
        const colWidths = table.rows.reduce((acc: number[], row) => {
          row.forEach((cell, i) => {
            const len = cell.length;
            acc[i] = Math.max(acc[i] || 10, Math.min(len + 2, 50));
          });
          return acc;
        }, []);

        worksheet['!cols'] = colWidths.map(w => ({ wch: w }));

        XLSX.utils.book_append_sheet(workbook, worksheet, sheetName);

        setConversionProgress(30 + Math.floor(((i + 1) / tables.length) * 50));
      }

      setConversionProgress(85);

      // Generate Excel file
      const excelBuffer = XLSX.write(workbook, { bookType: 'xlsx', type: 'array' });
      const blob = new Blob([excelBuffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });

      setConversionProgress(95);

      // Download
      const url = URL.createObjectURL(blob);
      const link = document.createElement('a');
      link.href = url;
      link.download = file.name.replace('.pdf', '.xlsx');
      link.click();
      setTimeout(() => URL.revokeObjectURL(url), 100);

      setConversionProgress(100);
      alert('Successfully converted to Excel!');
    } catch (error) {
      console.error('Error converting to Excel:', error);
      alert('Error converting file. Please try again.');
    } finally {
      setIsConverting(false);
      setConversionProgress(0);
    }
  };

  const clearFile = () => {
    setFile(null);
    setTables([]);
    setConversionProgress(0);
  };

  const totalRows = tables.reduce((sum, table) => sum + table.rows.length, 0);
  const previewTable = tables[0];

  return (
    <div className="min-h-screen bg-transparent p-4 sm:p-6 lg:p-8">
      <div className="max-w-6xl mx-auto">
        <div className="bg-gradient-to-br from-gray-900 to-black rounded-2xl shadow-2xl border border-green-500/20 p-6 sm:p-8">
          <div className="text-center mb-6 pb-4 border-b border-green-500/20">
            <h1 className="text-3xl font-bold mb-2 flex items-center justify-center gap-3">
              <span className="text-4xl">📊</span>
              <span className="bg-gradient-to-r from-green-400 to-emerald-400 bg-clip-text text-transparent">
                PDF to Excel
              </span>
            </h1>
            <p className="text-gray-400 text-sm">
              Extract tables and data from PDF to Excel (.xlsx)
            </p>
          </div>

          {/* File Upload */}
          <div className="mb-6">
            <label className="block mb-2 text-sm font-medium text-green-400">
              Select PDF File
            </label>
            <input
              type="file"
              accept=".pdf,application/pdf"
              onChange={handleFileSelect}
              className="block w-full text-sm text-gray-400
                file:mr-4 file:py-2 file:px-4
                file:rounded-lg file:border-0
                file:text-sm file:font-semibold
                file:bg-gradient-to-r file:from-green-500 file:to-emerald-600 file:text-black file:shadow-lg file:shadow-green-500/30
                hover:file:from-green-400 hover:file:to-emerald-500
                cursor-pointer"
            />
          </div>

          {/* Selected File Info */}
          {file && (
            <div className="mb-6 p-4 bg-gradient-to-br from-gray-800/50 to-black/50 rounded-xl border border-green-500/30">
              <div className="flex items-center justify-between">
                <div className="flex items-center gap-3">
                  <span className="text-3xl">📄</span>
                  <div>
                    <p className="text-green-400 font-medium">{file.name}</p>
                    <p className="text-gray-400 text-sm">
                      {(file.size / 1024).toFixed(2)} KB
                      {tables.length > 0 && (
                        <> • {tables.length} page(s) • {totalRows} row(s) extracted</>
                      )}
                    </p>
                  </div>
                </div>
                <button
                  onClick={clearFile}
                  className="px-3 py-1 bg-red-600 text-white rounded-lg text-sm hover:bg-red-700 transition-colors"
                >
                  Remove
                </button>
              </div>
            </div>
          )}

          {/* Extracting Indicator */}
          {isExtracting && (
            <div className="mb-6 text-center text-gray-400">
              <svg className="animate-spin h-8 w-8 mx-auto mb-2 text-green-500" viewBox="0 0 24 24">
                <circle className="opacity-25" cx="12" cy="12" r="10" stroke="currentColor" strokeWidth="4" fill="none" />
                <path className="opacity-75" fill="currentColor" d="M4 12a8 8 0 018-8V0C5.373 0 0 5.373 0 12h4zm2 5.291A7.962 7.962 0 014 12H0c0 3.042 1.135 5.824 3 7.938l3-2.647z" />
              </svg>
              Extracting data from PDF...
            </div>
          )}

          {/* Extraction Options */}
          {tables.length > 0 && (
            <div className="mb-6 p-4 bg-gradient-to-br from-gray-800/50 to-black/50 rounded-xl border border-green-500/30">
              <h3 className="text-lg font-semibold text-green-400 mb-4">Extraction Mode</h3>

              <div className="flex gap-4">
                <label className="flex items-center gap-2 cursor-pointer">
                  <input
                    type="radio"
                    name="mode"
                    checked={extractionMode === 'auto'}
                    onChange={() => setExtractionMode('auto')}
                    className="accent-green-500"
                  />
                  <span className="text-gray-300">Auto-detect</span>
                </label>
                <label className="flex items-center gap-2 cursor-pointer">
                  <input
                    type="radio"
                    name="mode"
                    checked={extractionMode === 'table'}
                    onChange={() => setExtractionMode('table')}
                    className="accent-green-500"
                  />
                  <span className="text-gray-300">Table focused</span>
                </label>
                <label className="flex items-center gap-2 cursor-pointer">
                  <input
                    type="radio"
                    name="mode"
                    checked={extractionMode === 'text'}
                    onChange={() => setExtractionMode('text')}
                    className="accent-green-500"
                  />
                  <span className="text-gray-300">All text</span>
                </label>
              </div>
            </div>
          )}

          {/* Data Preview */}
          {previewTable && previewTable.rows.length > 0 && (
            <div className="mb-6">
              <h3 className="text-lg font-semibold text-green-400 mb-3">
                Data Preview (Page {previewTable.pageNumber})
              </h3>
              <div className="overflow-x-auto rounded-xl border border-green-500/30">
                <table className="w-full text-sm">
                  <tbody>
                    {previewTable.rows.slice(0, 10).map((row, i) => (
                      <tr key={i} className={`border-b border-gray-700/50 ${i === 0 ? 'bg-green-500/20' : 'hover:bg-gray-800/50'}`}>
                        {row.map((cell, j) => (
                          <td key={j} className={`px-4 py-2 ${i === 0 ? 'text-green-400 font-semibold' : 'text-gray-300'}`}>
                            {cell}
                          </td>
                        ))}
                      </tr>
                    ))}
                  </tbody>
                </table>
                {previewTable.rows.length > 10 && (
                  <div className="px-4 py-2 text-center text-gray-400 text-sm bg-gray-800/50">
                    Showing 10 of {previewTable.rows.length} rows
                  </div>
                )}
              </div>
            </div>
          )}

          {/* Progress Bar */}
          {isConverting && (
            <div className="mb-6">
              <div className="flex justify-between text-sm text-gray-400 mb-2">
                <span>Converting to Excel...</span>
                <span>{conversionProgress}%</span>
              </div>
              <div className="w-full bg-gray-700 rounded-full h-2">
                <div
                  className="bg-gradient-to-r from-green-500 to-emerald-500 h-2 rounded-full transition-all duration-300"
                  style={{ width: `${conversionProgress}%` }}
                />
              </div>
            </div>
          )}

          {/* Convert Button */}
          <button
            onClick={convertToExcel}
            disabled={!file || tables.length === 0 || isConverting || isExtracting}
            className="w-full px-6 py-3 bg-gradient-to-r from-green-500 to-emerald-600 text-black font-bold rounded-xl
              hover:from-green-400 hover:to-emerald-500 disabled:from-gray-700 disabled:to-gray-800 disabled:text-gray-500 disabled:cursor-not-allowed
              transition-colors shadow-lg shadow-green-500/30 hover:shadow-xl"
          >
            {isConverting ? (
              <span className="flex items-center justify-center gap-2">
                <svg className="animate-spin h-5 w-5" viewBox="0 0 24 24">
                  <circle className="opacity-25" cx="12" cy="12" r="10" stroke="currentColor" strokeWidth="4" fill="none" />
                  <path className="opacity-75" fill="currentColor" d="M4 12a8 8 0 018-8V0C5.373 0 0 5.373 0 12h4zm2 5.291A7.962 7.962 0 014 12H0c0 3.042 1.135 5.824 3 7.938l3-2.647z" />
                </svg>
                Converting to Excel...
              </span>
            ) : (
              '📊 Convert to Excel (.xlsx)'
            )}
          </button>

          {/* Info Section */}
          <div className="mt-6 p-4 bg-gradient-to-br from-green-500/10 to-emerald-500/10 rounded-xl border border-green-500/30">
            <h3 className="text-sm font-semibold text-green-400 mb-2">📖 How to use:</h3>
            <ol className="text-sm text-gray-300 space-y-1 list-decimal list-inside">
              <li>Select a PDF file containing tables or data</li>
              <li>Wait for data extraction to complete</li>
              <li>Preview the extracted data</li>
              <li>Click "Convert to Excel" to download</li>
            </ol>
            <div className="mt-3 p-3 bg-yellow-500/10 rounded-lg border border-yellow-500/30">
              <p className="text-sm text-yellow-400">
                <strong>Tip:</strong> For best results, use PDFs with clearly formatted tables. The extraction algorithm groups text by position to detect table structure.
              </p>
            </div>
          </div>
        </div>
      </div>
    </div>
  );
};

export default PdfToExcel;
