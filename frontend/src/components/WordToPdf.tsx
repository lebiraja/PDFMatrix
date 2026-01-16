import React, { useState, useRef } from 'react';
import { renderAsync } from 'docx-preview';
import html2canvas from 'html2canvas';
import { jsPDF } from 'jspdf';

interface ConversionSettings {
  pageSize: 'A4' | 'Letter' | 'Legal';
  orientation: 'portrait' | 'landscape';
  margin: number;
  quality: 'standard' | 'high' | 'maximum';
}

const WordToPdf: React.FC = () => {
  const [file, setFile] = useState<File | null>(null);
  const [isConverting, setIsConverting] = useState(false);
  const [isRendering, setIsRendering] = useState(false);
  const [conversionProgress, setConversionProgress] = useState(0);
  const [isPreviewReady, setIsPreviewReady] = useState(false);
  const [settings, setSettings] = useState<ConversionSettings>({
    pageSize: 'A4',
    orientation: 'portrait',
    margin: 10,
    quality: 'high',
  });

  const previewContainerRef = useRef<HTMLDivElement>(null);

  // Page size dimensions in mm
  const pageSizes = {
    A4: { width: 210, height: 297 },
    Letter: { width: 216, height: 279 },
    Legal: { width: 216, height: 356 },
  };

  // Quality settings (scale factor)
  const qualityScales = {
    standard: 1.5,
    high: 2,
    maximum: 3,
  };

  const handleFileSelect = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const selectedFile = e.target.files?.[0];
    if (!selectedFile) return;

    // Check file extension and MIME type
    const fileName = selectedFile.name.toLowerCase();
    const isDocx = fileName.endsWith('.docx');
    const isDoc = fileName.endsWith('.doc');
    const validMimeTypes = [
      'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      'application/msword',
    ];

    if (!isDocx && !isDoc && !validMimeTypes.includes(selectedFile.type)) {
      alert('Please select a valid Word document (.docx or .doc)');
      return;
    }

    // Check if it's .doc (old format)
    if (isDoc && !isDocx) {
      alert('Old .doc format is not fully supported. Please convert to .docx first for best results.');
    }

    setFile(selectedFile);
    setIsPreviewReady(false);
    setConversionProgress(0);

    // Small delay to ensure ref is mounted
    await new Promise(resolve => setTimeout(resolve, 100));

    // Render preview
    await renderDocxPreview(selectedFile);
  };

  const renderDocxPreview = async (docFile: File) => {
    if (!previewContainerRef.current) {
      console.error('Preview container ref not ready');
      // Retry after a short delay
      await new Promise(resolve => setTimeout(resolve, 200));
      if (!previewContainerRef.current) {
        alert('Error: Preview container not ready. Please try again.');
        return;
      }
    }

    setIsRendering(true);

    try {
      const arrayBuffer = await docFile.arrayBuffer();

      // Clear previous content
      previewContainerRef.current.innerHTML = '';

      // Render the DOCX using docx-preview
      await renderAsync(arrayBuffer, previewContainerRef.current, undefined, {
        className: 'docx-preview',
        inWrapper: true,
        ignoreWidth: false,
        ignoreHeight: false,
        ignoreFonts: false,
        breakPages: true,
        ignoreLastRenderedPageBreak: false,
        experimental: true,
        trimXmlDeclaration: true,
        useBase64URL: true,
        renderHeaders: true,
        renderFooters: true,
        renderFootnotes: true,
        renderEndnotes: true,
      });

      setIsPreviewReady(true);
    } catch (error) {
      console.error('Error rendering document preview:', error);
      alert('Error rendering document. The file may be corrupted or in an unsupported format.');
      setIsPreviewReady(false);
    } finally {
      setIsRendering(false);
    }
  };

  const convertToPdf = async () => {
    if (!file || !previewContainerRef.current) {
      alert('Please select a Word document first');
      return;
    }

    setIsConverting(true);
    setConversionProgress(5);

    try {
      // Get page dimensions
      const pageSize = pageSizes[settings.pageSize];
      const [pageWidth, pageHeight] = settings.orientation === 'portrait'
        ? [pageSize.width, pageSize.height]
        : [pageSize.height, pageSize.width];

      // Create hidden container for rendering
      const hiddenContainer = document.createElement('div');
      hiddenContainer.style.position = 'absolute';
      hiddenContainer.style.left = '-9999px';
      hiddenContainer.style.top = '0';
      hiddenContainer.style.width = `${pageWidth}mm`;
      hiddenContainer.style.background = 'white';
      document.body.appendChild(hiddenContainer);

      setConversionProgress(10);

      // Re-render document in hidden container for clean capture
      const arrayBuffer = await file.arrayBuffer();
      await renderAsync(arrayBuffer, hiddenContainer, undefined, {
        className: 'docx-pdf-render',
        inWrapper: false,
        ignoreWidth: false,
        ignoreHeight: true, // Let content flow naturally
        ignoreFonts: false,
        breakPages: true,
        ignoreLastRenderedPageBreak: false,
        experimental: true,
        trimXmlDeclaration: true,
        useBase64URL: true,
        renderHeaders: true,
        renderFooters: true,
        renderFootnotes: true,
        renderEndnotes: true,
      });

      // Add custom styles for PDF rendering
      const style = document.createElement('style');
      style.textContent = `
        .docx-pdf-render {
          font-family: 'Times New Roman', Times, serif;
          color: black;
          background: white;
          padding: ${settings.margin}mm;
          box-sizing: border-box;
        }
        .docx-pdf-render * {
          max-width: 100%;
        }
        .docx-pdf-render img {
          max-width: 100%;
          height: auto;
        }
        .docx-pdf-render table {
          border-collapse: collapse;
          width: 100%;
        }
        .docx-pdf-render td, .docx-pdf-render th {
          border: 1px solid #000;
          padding: 4px 8px;
        }
      `;
      hiddenContainer.appendChild(style);

      // Wait for fonts and images to load
      await new Promise(resolve => setTimeout(resolve, 500));

      setConversionProgress(30);

      // Get all page wrappers or the main content
      const pageWrappers = hiddenContainer.querySelectorAll('.docx-wrapper, section');
      const elementsToCapture = pageWrappers.length > 0
        ? Array.from(pageWrappers)
        : [hiddenContainer];

      // Create PDF
      const pdf = new jsPDF({
        orientation: settings.orientation,
        unit: 'mm',
        format: settings.pageSize.toLowerCase() as 'a4' | 'letter' | 'legal',
      });

      const scale = qualityScales[settings.quality];
      const pdfPageWidth = pageWidth - (settings.margin * 2);
      const pdfPageHeight = pageHeight - (settings.margin * 2);

      for (let i = 0; i < elementsToCapture.length; i++) {
        const element = elementsToCapture[i] as HTMLElement;

        setConversionProgress(30 + Math.floor((i / elementsToCapture.length) * 50));

        // Capture element as canvas
        const canvas = await html2canvas(element, {
          scale: scale,
          useCORS: true,
          logging: false,
          backgroundColor: '#ffffff',
          windowWidth: pageWidth * 3.78, // mm to pixels at 96 DPI
        });

        const imgWidth = pdfPageWidth;
        const imgHeight = (canvas.height * imgWidth) / canvas.width;

        // Handle content that spans multiple pages
        let heightLeft = imgHeight;
        let pageNum = 0;

        while (heightLeft > 0) {
          if (i > 0 || pageNum > 0) {
            pdf.addPage();
          }

          const sourceY = pageNum * pdfPageHeight * (canvas.width / imgWidth);
          const sourceHeight = Math.min(pdfPageHeight * (canvas.width / imgWidth), canvas.height - sourceY);

          if (sourceHeight > 0) {
            // Create a cropped canvas for this page section
            const pageCanvas = document.createElement('canvas');
            pageCanvas.width = canvas.width;
            pageCanvas.height = sourceHeight;
            const ctx = pageCanvas.getContext('2d');
            if (ctx) {
              ctx.drawImage(canvas, 0, sourceY, canvas.width, sourceHeight, 0, 0, canvas.width, sourceHeight);
              const pageImgData = pageCanvas.toDataURL('image/jpeg', 0.95);
              const pageImgHeight = (sourceHeight * imgWidth) / canvas.width;
              pdf.addImage(pageImgData, 'JPEG', settings.margin, settings.margin, imgWidth, pageImgHeight);
            }
          }

          heightLeft -= pdfPageHeight;
          pageNum++;
        }
      }

      setConversionProgress(90);

      // Clean up
      document.body.removeChild(hiddenContainer);

      // Download PDF
      const fileName = file.name.replace(/\.(docx?|doc)$/i, '') + '.pdf';
      pdf.save(fileName);

      setConversionProgress(100);
      alert('Successfully converted to PDF!');
    } catch (error) {
      console.error('Error converting to PDF:', error);
      alert('Error converting document. Please try again.');
    } finally {
      setIsConverting(false);
      setConversionProgress(0);
    }
  };

  const clearFile = () => {
    setFile(null);
    setIsPreviewReady(false);
    setConversionProgress(0);
    if (previewContainerRef.current) {
      previewContainerRef.current.innerHTML = '';
    }
  };

  return (
    <div className="min-h-screen bg-transparent p-4 sm:p-6 lg:p-8">
      <div className="max-w-6xl mx-auto">
        <div className="bg-gradient-to-br from-gray-900 to-black rounded-2xl shadow-2xl border border-green-500/20 p-6 sm:p-8">
          <div className="text-center mb-6 pb-4 border-b border-green-500/20">
            <h1 className="text-3xl font-bold mb-2 flex items-center justify-center gap-3">
              <span className="text-4xl">📝</span>
              <span className="bg-gradient-to-r from-green-400 to-emerald-400 bg-clip-text text-transparent">
                Word to PDF
              </span>
            </h1>
            <p className="text-gray-400 text-sm">
              Convert Word documents to PDF with full formatting preservation
            </p>
          </div>

          {/* File Upload */}
          <div className="mb-6">
            <label className="block mb-2 text-sm font-medium text-green-400">
              Select Word Document
            </label>
            <input
              type="file"
              accept=".docx,.doc,application/vnd.openxmlformats-officedocument.wordprocessingml.document,application/msword"
              onChange={handleFileSelect}
              className="block w-full text-sm text-gray-400
                file:mr-4 file:py-2 file:px-4
                file:rounded-lg file:border-0
                file:text-sm file:font-semibold
                file:bg-gradient-to-r file:from-green-500 file:to-emerald-600 file:text-black file:shadow-lg file:shadow-green-500/30
                hover:file:from-green-400 hover:file:to-emerald-500
                cursor-pointer"
            />
            <p className="mt-2 text-xs text-gray-500">
              Supports .docx files with images, tables, lists, headers, footers, and formatting
            </p>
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

          {/* PDF Settings */}
          {file && isPreviewReady && (
            <div className="mb-6 p-6 bg-gradient-to-br from-gray-800/50 to-black/50 rounded-xl border border-green-500/30">
              <h3 className="text-lg font-semibold text-green-400 mb-4">PDF Settings</h3>

              <div className="grid grid-cols-1 md:grid-cols-4 gap-4">
                {/* Page Size */}
                <div>
                  <label className="block mb-2 text-sm font-medium text-green-400">
                    Page Size
                  </label>
                  <select
                    value={settings.pageSize}
                    onChange={(e) => setSettings(s => ({ ...s, pageSize: e.target.value as 'A4' | 'Letter' | 'Legal' }))}
                    className="w-full px-3 py-2 bg-gray-800/50 border border-green-500/30 rounded-lg text-white"
                  >
                    <option value="A4">A4</option>
                    <option value="Letter">Letter</option>
                    <option value="Legal">Legal</option>
                  </select>
                </div>

                {/* Orientation */}
                <div>
                  <label className="block mb-2 text-sm font-medium text-green-400">
                    Orientation
                  </label>
                  <select
                    value={settings.orientation}
                    onChange={(e) => setSettings(s => ({ ...s, orientation: e.target.value as 'portrait' | 'landscape' }))}
                    className="w-full px-3 py-2 bg-gray-800/50 border border-green-500/30 rounded-lg text-white"
                  >
                    <option value="portrait">Portrait</option>
                    <option value="landscape">Landscape</option>
                  </select>
                </div>

                {/* Quality */}
                <div>
                  <label className="block mb-2 text-sm font-medium text-green-400">
                    Quality
                  </label>
                  <select
                    value={settings.quality}
                    onChange={(e) => setSettings(s => ({ ...s, quality: e.target.value as 'standard' | 'high' | 'maximum' }))}
                    className="w-full px-3 py-2 bg-gray-800/50 border border-green-500/30 rounded-lg text-white"
                  >
                    <option value="standard">Standard</option>
                    <option value="high">High (Recommended)</option>
                    <option value="maximum">Maximum</option>
                  </select>
                </div>

                {/* Margin */}
                <div>
                  <label className="block mb-2 text-sm font-medium text-green-400">
                    Margin: {settings.margin}mm
                  </label>
                  <input
                    type="range"
                    min="5"
                    max="25"
                    value={settings.margin}
                    onChange={(e) => setSettings(s => ({ ...s, margin: parseInt(e.target.value) }))}
                    className="w-full accent-green-500"
                  />
                </div>
              </div>
            </div>
          )}

          {/* Rendering Indicator */}
          {isRendering && (
            <div className="mb-6 text-center text-gray-400">
              <svg className="animate-spin h-8 w-8 mx-auto mb-2 text-green-500" viewBox="0 0 24 24">
                <circle className="opacity-25" cx="12" cy="12" r="10" stroke="currentColor" strokeWidth="4" fill="none" />
                <path className="opacity-75" fill="currentColor" d="M4 12a8 8 0 018-8V0C5.373 0 0 5.373 0 12h4zm2 5.291A7.962 7.962 0 014 12H0c0 3.042 1.135 5.824 3 7.938l3-2.647z" />
              </svg>
              Rendering document preview...
            </div>
          )}

          {/* Document Preview */}
          {file && (
            <div className="mb-6">
              <h3 className="text-lg font-semibold text-green-400 mb-3">
                Document Preview
              </h3>
              <div
                ref={previewContainerRef}
                className="bg-white rounded-xl overflow-auto max-h-[600px] shadow-inner"
                style={{
                  minHeight: isPreviewReady ? 'auto' : '200px',
                }}
              />
              <style>{`
                .docx-preview {
                  padding: 20px;
                }
                .docx-preview .docx-wrapper {
                  background: white;
                  padding: 20px;
                  box-shadow: 0 2px 10px rgba(0,0,0,0.1);
                  margin-bottom: 20px;
                }
                .docx-preview img {
                  max-width: 100%;
                }
                .docx-preview table {
                  border-collapse: collapse;
                }
                .docx-preview td, .docx-preview th {
                  border: 1px solid #ccc;
                  padding: 4px 8px;
                }
              `}</style>
            </div>
          )}

          {/* Progress Bar */}
          {isConverting && (
            <div className="mb-6">
              <div className="flex justify-between text-sm text-gray-400 mb-2">
                <span>Converting to PDF...</span>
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
            onClick={convertToPdf}
            disabled={!file || !isPreviewReady || isConverting || isRendering}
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

          {/* Features Info */}
          <div className="mt-6 p-4 bg-gradient-to-br from-green-500/10 to-emerald-500/10 rounded-xl border border-green-500/30">
            <h3 className="text-sm font-semibold text-green-400 mb-2">✨ Supported Features:</h3>
            <div className="grid grid-cols-2 md:grid-cols-4 gap-2 text-sm text-gray-300">
              <div className="flex items-center gap-2">
                <span className="text-green-400">✓</span> Text formatting
              </div>
              <div className="flex items-center gap-2">
                <span className="text-green-400">✓</span> Images
              </div>
              <div className="flex items-center gap-2">
                <span className="text-green-400">✓</span> Tables
              </div>
              <div className="flex items-center gap-2">
                <span className="text-green-400">✓</span> Lists
              </div>
              <div className="flex items-center gap-2">
                <span className="text-green-400">✓</span> Headers/Footers
              </div>
              <div className="flex items-center gap-2">
                <span className="text-green-400">✓</span> Page breaks
              </div>
              <div className="flex items-center gap-2">
                <span className="text-green-400">✓</span> Fonts & Styles
              </div>
              <div className="flex items-center gap-2">
                <span className="text-green-400">✓</span> Footnotes
              </div>
            </div>
          </div>
        </div>
      </div>
    </div>
  );
};

export default WordToPdf;
