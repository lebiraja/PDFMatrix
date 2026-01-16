import React, { useState } from 'react';
import * as XLSX from 'xlsx';
import { jsPDF } from 'jspdf';
import autoTable from 'jspdf-autotable';

interface SheetData {
  name: string;
  data: string[][];
  headers: string[];
}

const ExcelToPdf: React.FC = () => {
  const [file, setFile] = useState<File | null>(null);
  const [sheets, setSheets] = useState<SheetData[]>([]);
  const [selectedSheet, setSelectedSheet] = useState<string>('');
  const [isConverting, setIsConverting] = useState(false);
  const [orientation, setOrientation] = useState<'portrait' | 'landscape'>('landscape');
  const [fontSize, setFontSize] = useState(10);

  const handleFileSelect = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const selectedFile = e.target.files?.[0];
    if (!selectedFile) return;

    const validTypes = [
      'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      'application/vnd.ms-excel',
      'text/csv',
    ];

    if (!validTypes.includes(selectedFile.type) &&
        !selectedFile.name.match(/\.(xlsx|xls|csv)$/i)) {
      alert('Please select a valid Excel file (.xlsx, .xls) or CSV');
      return;
    }

    setFile(selectedFile);

    try {
      const arrayBuffer = await selectedFile.arrayBuffer();
      const workbook = XLSX.read(arrayBuffer, { type: 'array' });

      const sheetsData: SheetData[] = workbook.SheetNames.map(sheetName => {
        const worksheet = workbook.Sheets[sheetName];
        const jsonData = XLSX.utils.sheet_to_json<string[]>(worksheet, { header: 1 });

        // Get headers (first row) and data (rest)
        const headers = jsonData[0] || [];
        const data = jsonData.slice(1);

        return {
          name: sheetName,
          headers: headers.map(h => String(h || '')),
          data: data.map(row =>
            Array.isArray(row) ? row.map(cell => String(cell ?? '')) : []
          ),
        };
      });

      setSheets(sheetsData);
      setSelectedSheet(sheetsData[0]?.name || '');
    } catch (error) {
      console.error('Error reading Excel file:', error);
      alert('Error reading file. Please try again.');
    }
  };

  const convertToPdf = async () => {
    if (!file || sheets.length === 0) {
      alert('Please select an Excel file first');
      return;
    }

    setIsConverting(true);

    try {
      const pdf = new jsPDF({
        orientation: orientation,
        unit: 'mm',
        format: 'a4',
      });

      // Process selected sheet or all sheets
      const sheetsToProcess = selectedSheet === 'all'
        ? sheets
        : sheets.filter(s => s.name === selectedSheet);

      sheetsToProcess.forEach((sheet, index) => {
        if (index > 0) {
          pdf.addPage();
        }

        // Add sheet name as title
        pdf.setFontSize(14);
        pdf.setTextColor(0, 128, 0);
        pdf.text(sheet.name, 14, 15);

        // Create table using autoTable
        autoTable(pdf, {
          head: sheet.headers.length > 0 ? [sheet.headers] : undefined,
          body: sheet.data,
          startY: 22,
          theme: 'grid',
          headStyles: {
            fillColor: [34, 197, 94],
            textColor: [0, 0, 0],
            fontStyle: 'bold',
            fontSize: fontSize,
          },
          styles: {
            fontSize: fontSize,
            cellPadding: 2,
            overflow: 'linebreak',
            textColor: [0, 0, 0],
          },
          columnStyles: {
            0: { cellWidth: 'auto' },
          },
          margin: { left: 10, right: 10 },
        });
      });

      // Download PDF
      const fileName = file.name.replace(/\.(xlsx?|xls|csv)$/i, '') + '.pdf';
      pdf.save(fileName);

      alert('Successfully converted to PDF!');
    } catch (error) {
      console.error('Error converting to PDF:', error);
      alert('Error converting file. Please try again.');
    } finally {
      setIsConverting(false);
    }
  };

  const clearFile = () => {
    setFile(null);
    setSheets([]);
    setSelectedSheet('');
  };

  const currentSheet = sheets.find(s => s.name === selectedSheet);

  return (
    <div className="min-h-screen bg-transparent p-4 sm:p-6 lg:p-8">
      <div className="max-w-6xl mx-auto">
        <div className="bg-gradient-to-br from-gray-900 to-black rounded-2xl shadow-2xl border border-green-500/20 p-6 sm:p-8">
          <div className="text-center mb-6 pb-4 border-b border-green-500/20">
            <h1 className="text-3xl font-bold mb-2 flex items-center justify-center gap-3">
              <span className="text-4xl">📊</span>
              <span className="bg-gradient-to-r from-green-400 to-emerald-400 bg-clip-text text-transparent">
                Excel to PDF
              </span>
            </h1>
            <p className="text-gray-400 text-sm">
              Convert Excel spreadsheets (.xlsx, .xls, .csv) to PDF
            </p>
          </div>

          {/* File Upload */}
          <div className="mb-6">
            <label className="block mb-2 text-sm font-medium text-green-400">
              Select Excel File
            </label>
            <input
              type="file"
              accept=".xlsx,.xls,.csv,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,application/vnd.ms-excel,text/csv"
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
                  <span className="text-3xl">📊</span>
                  <div>
                    <p className="text-green-400 font-medium">{file.name}</p>
                    <p className="text-gray-400 text-sm">
                      {(file.size / 1024).toFixed(2)} KB • {sheets.length} sheet(s)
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

          {/* Settings */}
          {sheets.length > 0 && (
            <div className="mb-6 p-6 bg-gradient-to-br from-gray-800/50 to-black/50 rounded-xl border border-green-500/30">
              <h3 className="text-lg font-semibold text-green-400 mb-4">PDF Settings</h3>

              <div className="grid grid-cols-1 md:grid-cols-3 gap-6">
                {/* Sheet Selection */}
                <div>
                  <label className="block mb-2 text-sm font-medium text-green-400">
                    Sheet to Convert
                  </label>
                  <select
                    value={selectedSheet}
                    onChange={(e) => setSelectedSheet(e.target.value)}
                    className="w-full px-3 py-2 bg-gray-800/50 border border-green-500/30 rounded-lg text-white"
                  >
                    <option value="all">All Sheets</option>
                    {sheets.map(sheet => (
                      <option key={sheet.name} value={sheet.name}>
                        {sheet.name}
                      </option>
                    ))}
                  </select>
                </div>

                {/* Orientation */}
                <div>
                  <label className="block mb-2 text-sm font-medium text-green-400">
                    Orientation
                  </label>
                  <select
                    value={orientation}
                    onChange={(e) => setOrientation(e.target.value as 'portrait' | 'landscape')}
                    className="w-full px-3 py-2 bg-gray-800/50 border border-green-500/30 rounded-lg text-white"
                  >
                    <option value="portrait">Portrait</option>
                    <option value="landscape">Landscape</option>
                  </select>
                </div>

                {/* Font Size */}
                <div>
                  <label className="block mb-2 text-sm font-medium text-green-400">
                    Font Size: {fontSize}pt
                  </label>
                  <input
                    type="range"
                    min="6"
                    max="14"
                    value={fontSize}
                    onChange={(e) => setFontSize(parseInt(e.target.value))}
                    className="w-full accent-green-500"
                  />
                </div>
              </div>
            </div>
          )}

          {/* Preview Table */}
          {currentSheet && currentSheet.data.length > 0 && (
            <div className="mb-6">
              <h3 className="text-lg font-semibold text-green-400 mb-3">
                Preview: {currentSheet.name}
              </h3>
              <div className="overflow-x-auto rounded-xl border border-green-500/30">
                <table className="w-full text-sm">
                  <thead>
                    <tr className="bg-green-500/20">
                      {currentSheet.headers.map((header, i) => (
                        <th key={i} className="px-4 py-2 text-left text-green-400 font-semibold border-b border-green-500/30">
                          {header || `Column ${i + 1}`}
                        </th>
                      ))}
                    </tr>
                  </thead>
                  <tbody>
                    {currentSheet.data.slice(0, 10).map((row, i) => (
                      <tr key={i} className="border-b border-gray-700/50 hover:bg-gray-800/50">
                        {row.map((cell, j) => (
                          <td key={j} className="px-4 py-2 text-gray-300">
                            {cell}
                          </td>
                        ))}
                      </tr>
                    ))}
                  </tbody>
                </table>
                {currentSheet.data.length > 10 && (
                  <div className="px-4 py-2 text-center text-gray-400 text-sm bg-gray-800/50">
                    Showing 10 of {currentSheet.data.length} rows
                  </div>
                )}
              </div>
            </div>
          )}

          {/* Convert Button */}
          <button
            onClick={convertToPdf}
            disabled={!file || sheets.length === 0 || isConverting}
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
                Converting to PDF...
              </span>
            ) : (
              '📄 Convert to PDF'
            )}
          </button>

          {/* Info Section */}
          <div className="mt-6 p-4 bg-gradient-to-br from-green-500/10 to-emerald-500/10 rounded-xl border border-green-500/30">
            <h3 className="text-sm font-semibold text-green-400 mb-2">📖 How to use:</h3>
            <ol className="text-sm text-gray-300 space-y-1 list-decimal list-inside">
              <li>Select an Excel file (.xlsx, .xls) or CSV</li>
              <li>Choose which sheet(s) to convert</li>
              <li>Adjust orientation and font size</li>
              <li>Click "Convert to PDF" to download</li>
            </ol>
          </div>
        </div>
      </div>
    </div>
  );
};

export default ExcelToPdf;
