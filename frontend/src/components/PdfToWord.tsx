import React, { useState, useRef } from 'react';
import {
  Document,
  Packer,
  Paragraph,
  TextRun,
  ImageRun,
  HeadingLevel,
  AlignmentType,
  PageBreak,
} from 'docx';
import { getDocument, GlobalWorkerOptions } from 'pdfjs-dist';
import type { TextItem } from 'pdfjs-dist/types/src/display/api';

// Set worker path
GlobalWorkerOptions.workerSrc = '/pdf.worker.min.mjs';

interface ExtractedElement {
  type: 'text' | 'image' | 'heading' | 'list' | 'table';
  content: string;
  x: number;
  y: number;
  width: number;
  height: number;
  fontSize?: number;
  fontName?: string;
  isBold?: boolean;
  isItalic?: boolean;
  color?: string;
  imageData?: string;
  listType?: 'bullet' | 'number';
  tableData?: string[][];
}

interface ExtractedPage {
  pageNumber: number;
  width: number;
  height: number;
  elements: ExtractedElement[];
  imageDataUrl?: string;
}

interface ConversionSettings {
  preserveLayout: boolean;
  includeImages: boolean;
  detectHeadings: boolean;
  detectTables: boolean;
  detectLists: boolean;
}

const PdfToWord: React.FC = () => {
  const [file, setFile] = useState<File | null>(null);
  const [pages, setPages] = useState<ExtractedPage[]>([]);
  const [isConverting, setIsConverting] = useState(false);
  const [isExtracting, setIsExtracting] = useState(false);
  const [conversionProgress, setConversionProgress] = useState(0);
  const [settings, setSettings] = useState<ConversionSettings>({
    preserveLayout: true,
    includeImages: true,
    detectHeadings: true,
    detectTables: true,
    detectLists: true,
  });

  const canvasRef = useRef<HTMLCanvasElement>(null);

  const handleFileSelect = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const selectedFile = e.target.files?.[0];
    if (!selectedFile) return;

    if (selectedFile.type !== 'application/pdf') {
      alert('Please select a PDF file');
      return;
    }

    setFile(selectedFile);
    setPages([]);
    setIsExtracting(true);
    setConversionProgress(0);

    try {
      const arrayBuffer = await selectedFile.arrayBuffer();
      const pdf = await getDocument({ data: arrayBuffer }).promise;

      const extractedPages: ExtractedPage[] = [];

      for (let i = 1; i <= pdf.numPages; i++) {
        setConversionProgress(Math.floor((i / pdf.numPages) * 50));

        const page = await pdf.getPage(i);
        const viewport = page.getViewport({ scale: 2 });
        const textContent = await page.getTextContent();

        // Create canvas for image extraction
        const canvas = document.createElement('canvas');
        canvas.width = viewport.width;
        canvas.height = viewport.height;
        const context = canvas.getContext('2d');

        if (context) {
          // Render page to canvas for image capture
          await page.render({
            canvasContext: context,
            viewport: viewport,
            canvas: canvas,
          } as never).promise;
        }

        // Extract text elements with positioning
        const elements: ExtractedElement[] = [];

        // Group text items by line (similar Y position)
        const textItems = textContent.items
          .filter((item): item is TextItem => 'str' in item && item.str.trim() !== '');

        // Sort by Y position (top to bottom), then X position (left to right)
        const sortedItems = [...textItems].sort((a, b) => {
          const yDiff = b.transform[5] - a.transform[5]; // PDF Y is bottom-up
          if (Math.abs(yDiff) < 5) {
            return a.transform[4] - b.transform[4];
          }
          return yDiff;
        });

        // Group items into lines
        const lines: TextItem[][] = [];
        let currentLine: TextItem[] = [];
        let currentY = sortedItems[0]?.transform[5] ?? 0;

        for (const item of sortedItems) {
          const itemY = item.transform[5];
          if (Math.abs(currentY - itemY) > 10) {
            if (currentLine.length > 0) {
              lines.push(currentLine);
            }
            currentLine = [item];
            currentY = itemY;
          } else {
            currentLine.push(item);
          }
        }
        if (currentLine.length > 0) {
          lines.push(currentLine);
        }

        // Process each line
        for (const line of lines) {
          const lineText = line.map(item => item.str).join(' ');
          const firstItem = line[0];

          // Detect font size for heading detection
          const fontSize = Math.abs(firstItem.transform[0]) || 12;
          const fontName = firstItem.fontName || '';
          const isBold = fontName.toLowerCase().includes('bold');
          const isItalic = fontName.toLowerCase().includes('italic') || fontName.toLowerCase().includes('oblique');

          // Detect if this is a heading based on font size
          let type: 'text' | 'heading' = 'text';
          if (settings.detectHeadings && fontSize > 14) {
            type = 'heading';
          }

          // Detect list items
          const isListItem = settings.detectLists && (
            lineText.match(/^[\u2022\u2023\u25E6\u2043\u2219•●○◦▪▫-]\s/) ||
            lineText.match(/^\d+[.)]\s/)
          );

          elements.push({
            type: isListItem ? 'list' : type,
            content: lineText,
            x: firstItem.transform[4],
            y: firstItem.transform[5],
            width: line.reduce((sum, item) => sum + item.width, 0),
            height: fontSize,
            fontSize: fontSize,
            fontName: fontName,
            isBold: isBold,
            isItalic: isItalic,
            listType: isListItem ? (lineText.match(/^\d/) ? 'number' : 'bullet') : undefined,
          });
        }

        // Capture page as image for preview and optional inclusion
        const imageDataUrl = canvas.toDataURL('image/jpeg', 0.8);

        extractedPages.push({
          pageNumber: i,
          width: viewport.width,
          height: viewport.height,
          elements: elements,
          imageDataUrl: settings.includeImages ? imageDataUrl : undefined,
        });
      }

      setPages(extractedPages);
      setConversionProgress(50);
    } catch (error) {
      console.error('Error extracting PDF content:', error);
      alert('Error reading PDF. Please try again.');
    } finally {
      setIsExtracting(false);
    }
  };

  const convertToWord = async () => {
    if (!file || pages.length === 0) {
      alert('Please select a PDF file first');
      return;
    }

    setIsConverting(true);
    setConversionProgress(55);

    try {
      const children: Paragraph[] = [];

      // Process each page
      for (let pageIndex = 0; pageIndex < pages.length; pageIndex++) {
        const page = pages[pageIndex];
        setConversionProgress(55 + Math.floor((pageIndex / pages.length) * 35));

        // Add page break between pages (except first)
        if (pageIndex > 0) {
          children.push(
            new Paragraph({
              children: [new PageBreak()],
            })
          );
        }

        // If layout preservation with images is enabled, add page as image PLUS text below
        if (settings.preserveLayout && settings.includeImages && page.imageDataUrl) {
          try {
            // Convert base64 to buffer
            const base64Data = page.imageDataUrl.split(',')[1];
            const imageBuffer = Uint8Array.from(atob(base64Data), c => c.charCodeAt(0));

            children.push(
              new Paragraph({
                children: [
                  new ImageRun({
                    data: imageBuffer,
                    transformation: {
                      width: 595, // A4 width in points
                      height: Math.round((595 * page.height) / page.width),
                    },
                    type: 'jpg',
                  }),
                ],
                alignment: AlignmentType.CENTER,
              })
            );

            // Also add text content as a hidden/searchable layer after the image
            // This makes the document both visually correct AND has editable text
            children.push(
              new Paragraph({
                children: [
                  new TextRun({
                    text: `--- Page ${page.pageNumber} Text Content ---`,
                    bold: true,
                    size: 24,
                  }),
                ],
                spacing: { before: 400, after: 200 },
              })
            );

            // Add text elements from this page
            for (const element of page.elements) {
              children.push(
                new Paragraph({
                  children: [
                    new TextRun({
                      text: element.content,
                      bold: element.isBold,
                      italics: element.isItalic,
                      size: (element.fontSize || 12) * 2,
                    }),
                  ],
                  spacing: { after: 60 },
                })
              );
            }
          } catch (imgError) {
            console.error('Error adding image:', imgError);
          }
        } else {
          // Text-only output mode
          for (const element of page.elements) {
            if (element.type === 'heading') {
              // Determine heading level based on font size
              let headingLevel: (typeof HeadingLevel)[keyof typeof HeadingLevel] = HeadingLevel.HEADING_1;
              if (element.fontSize && element.fontSize < 18) {
                headingLevel = HeadingLevel.HEADING_2;
              }
              if (element.fontSize && element.fontSize < 15) {
                headingLevel = HeadingLevel.HEADING_3;
              }

              children.push(
                new Paragraph({
                  text: element.content,
                  heading: headingLevel,
                  spacing: { before: 240, after: 120 },
                })
              );
            } else if (element.type === 'list') {
              children.push(
                new Paragraph({
                  children: [
                    new TextRun({
                      text: element.content,
                      bold: element.isBold,
                      italics: element.isItalic,
                      size: (element.fontSize || 12) * 2,
                    }),
                  ],
                  bullet: element.listType === 'bullet' ? { level: 0 } : undefined,
                  numbering: element.listType === 'number' ? { reference: 'default-numbering', level: 0 } : undefined,
                  spacing: { after: 60 },
                })
              );
            } else {
              // Regular paragraph
              children.push(
                new Paragraph({
                  children: [
                    new TextRun({
                      text: element.content,
                      bold: element.isBold,
                      italics: element.isItalic,
                      size: (element.fontSize || 12) * 2,
                    }),
                  ],
                  spacing: { after: 120 },
                })
              );
            }
          }
        }
      }

      setConversionProgress(92);

      // Create document
      const doc = new Document({
        sections: [
          {
            properties: {
              page: {
                margin: {
                  top: 720, // 0.5 inch
                  right: 720,
                  bottom: 720,
                  left: 720,
                },
              },
            },
            children: children,
          },
        ],
        numbering: {
          config: [
            {
              reference: 'default-numbering',
              levels: [
                {
                  level: 0,
                  format: 'decimal',
                  text: '%1.',
                  alignment: AlignmentType.START,
                },
              ],
            },
          ],
        },
      });

      // Generate DOCX
      const buffer = await Packer.toBlob(doc);

      setConversionProgress(98);

      // Download
      const url = URL.createObjectURL(buffer);
      const link = document.createElement('a');
      link.href = url;
      link.download = file.name.replace('.pdf', '.docx');
      link.click();
      setTimeout(() => URL.revokeObjectURL(url), 100);

      setConversionProgress(100);
      alert('Successfully converted to Word document!');
    } catch (error) {
      console.error('Error converting to Word:', error);
      alert('Error converting file. Please try again.');
    } finally {
      setIsConverting(false);
      setConversionProgress(0);
    }
  };

  const clearFile = () => {
    setFile(null);
    setPages([]);
    setConversionProgress(0);
  };

  const totalElements = pages.reduce((sum, page) => sum + page.elements.length, 0);

  return (
    <div className="min-h-screen bg-transparent p-4 sm:p-6 lg:p-8">
      <div className="max-w-6xl mx-auto">
        <div className="bg-gradient-to-br from-gray-900 to-black rounded-2xl shadow-2xl border border-green-500/20 p-6 sm:p-8">
          <div className="text-center mb-6 pb-4 border-b border-green-500/20">
            <h1 className="text-3xl font-bold mb-2 flex items-center justify-center gap-3">
              <span className="text-4xl">📄</span>
              <span className="bg-gradient-to-r from-green-400 to-emerald-400 bg-clip-text text-transparent">
                PDF to Word
              </span>
            </h1>
            <p className="text-gray-400 text-sm">
              Convert PDF documents to editable Word files with layout preservation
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
                      {pages.length > 0 && (
                        <> • {pages.length} page(s) • {totalElements} text elements</>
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
              Analyzing PDF structure and extracting content...
            </div>
          )}

          {/* Conversion Options */}
          {pages.length > 0 && !isExtracting && (
            <div className="mb-6 p-6 bg-gradient-to-br from-gray-800/50 to-black/50 rounded-xl border border-green-500/30">
              <h3 className="text-lg font-semibold text-green-400 mb-4">Conversion Options</h3>

              <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
                <label className="flex items-center gap-3 cursor-pointer p-3 rounded-lg hover:bg-gray-800/50 border border-transparent hover:border-green-500/30">
                  <input
                    type="checkbox"
                    checked={settings.preserveLayout}
                    onChange={(e) => setSettings(s => ({ ...s, preserveLayout: e.target.checked }))}
                    className="w-5 h-5 accent-green-500"
                  />
                  <div>
                    <p className="text-white font-medium">Preserve Layout</p>
                    <p className="text-xs text-gray-400">Keep original page layout using images</p>
                  </div>
                </label>

                <label className="flex items-center gap-3 cursor-pointer p-3 rounded-lg hover:bg-gray-800/50 border border-transparent hover:border-green-500/30">
                  <input
                    type="checkbox"
                    checked={settings.includeImages}
                    onChange={(e) => setSettings(s => ({ ...s, includeImages: e.target.checked }))}
                    className="w-5 h-5 accent-green-500"
                  />
                  <div>
                    <p className="text-white font-medium">Include Page Images</p>
                    <p className="text-xs text-gray-400">Embed page visuals in the document</p>
                  </div>
                </label>

                <label className="flex items-center gap-3 cursor-pointer p-3 rounded-lg hover:bg-gray-800/50 border border-transparent hover:border-green-500/30">
                  <input
                    type="checkbox"
                    checked={settings.detectHeadings}
                    onChange={(e) => setSettings(s => ({ ...s, detectHeadings: e.target.checked }))}
                    className="w-5 h-5 accent-green-500"
                  />
                  <div>
                    <p className="text-white font-medium">Detect Headings</p>
                    <p className="text-xs text-gray-400">Auto-detect titles based on font size</p>
                  </div>
                </label>

                <label className="flex items-center gap-3 cursor-pointer p-3 rounded-lg hover:bg-gray-800/50 border border-transparent hover:border-green-500/30">
                  <input
                    type="checkbox"
                    checked={settings.detectLists}
                    onChange={(e) => setSettings(s => ({ ...s, detectLists: e.target.checked }))}
                    className="w-5 h-5 accent-green-500"
                  />
                  <div>
                    <p className="text-white font-medium">Detect Lists</p>
                    <p className="text-xs text-gray-400">Convert bullet and numbered lists</p>
                  </div>
                </label>
              </div>

              <div className="mt-4 p-3 bg-blue-500/10 rounded-lg border border-blue-500/30">
                <p className="text-sm text-blue-400">
                  <strong>Tip:</strong> For best results with complex PDFs, enable "Preserve Layout" to maintain the exact visual appearance. Disable it for editable text-only output.
                </p>
              </div>
            </div>
          )}

          {/* Page Preview */}
          {pages.length > 0 && !isExtracting && (
            <div className="mb-6">
              <h3 className="text-lg font-semibold text-green-400 mb-3">
                Document Preview ({pages.length} pages)
              </h3>
              <div className="grid grid-cols-2 md:grid-cols-3 lg:grid-cols-4 gap-4">
                {pages.slice(0, 8).map((page) => (
                  <div
                    key={page.pageNumber}
                    className="bg-white rounded-lg overflow-hidden border border-green-500/30 shadow-lg"
                  >
                    {page.imageDataUrl ? (
                      <img
                        src={page.imageDataUrl}
                        alt={`Page ${page.pageNumber}`}
                        className="w-full h-32 object-contain bg-gray-100"
                      />
                    ) : (
                      <div className="w-full h-32 flex items-center justify-center bg-gray-100 text-gray-400">
                        <span className="text-2xl">📄</span>
                      </div>
                    )}
                    <div className="p-2 bg-gray-900 text-center">
                      <span className="text-xs text-gray-400">Page {page.pageNumber}</span>
                      <span className="text-xs text-gray-500 ml-2">({page.elements.length} elements)</span>
                    </div>
                  </div>
                ))}
                {pages.length > 8 && (
                  <div className="flex items-center justify-center p-4 bg-gray-800/50 rounded-lg border border-green-500/30">
                    <span className="text-gray-400">+{pages.length - 8} more pages</span>
                  </div>
                )}
              </div>
            </div>
          )}

          {/* Progress Bar */}
          {(isExtracting || isConverting) && (
            <div className="mb-6">
              <div className="flex justify-between text-sm text-gray-400 mb-2">
                <span>{isExtracting ? 'Analyzing PDF...' : 'Creating Word document...'}</span>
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
            onClick={convertToWord}
            disabled={!file || pages.length === 0 || isConverting || isExtracting}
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
                Converting to Word...
              </span>
            ) : (
              '📝 Convert to Word (.docx)'
            )}
          </button>

          {/* Features Info */}
          <div className="mt-6 p-4 bg-gradient-to-br from-green-500/10 to-emerald-500/10 rounded-xl border border-green-500/30">
            <h3 className="text-sm font-semibold text-green-400 mb-2">✨ Conversion Features:</h3>
            <div className="grid grid-cols-2 md:grid-cols-3 gap-2 text-sm text-gray-300">
              <div className="flex items-center gap-2">
                <span className="text-green-400">✓</span> Layout preservation
              </div>
              <div className="flex items-center gap-2">
                <span className="text-green-400">✓</span> Text extraction
              </div>
              <div className="flex items-center gap-2">
                <span className="text-green-400">✓</span> Heading detection
              </div>
              <div className="flex items-center gap-2">
                <span className="text-green-400">✓</span> List formatting
              </div>
              <div className="flex items-center gap-2">
                <span className="text-green-400">✓</span> Font styles
              </div>
              <div className="flex items-center gap-2">
                <span className="text-green-400">✓</span> Page images
              </div>
            </div>
          </div>

          <canvas ref={canvasRef} style={{ display: 'none' }} />
        </div>
      </div>
    </div>
  );
};

export default PdfToWord;
