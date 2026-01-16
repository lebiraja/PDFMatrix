import React, { useState } from 'react';
import html2canvas from 'html2canvas';
import { jsPDF } from 'jspdf';

type PageSize = 'A4' | 'Letter' | 'Legal' | 'A3';
type Orientation = 'portrait' | 'landscape';

const HtmlToPdf: React.FC = () => {
  const [htmlContent, setHtmlContent] = useState<string>('');
  const [url, setUrl] = useState<string>('');
  const [isConverting, setIsConverting] = useState(false);
  const [conversionProgress, setConversionProgress] = useState(0);
  const [pageSize, setPageSize] = useState<PageSize>('A4');
  const [orientation, setOrientation] = useState<Orientation>('portrait');
  const [inputMode, setInputMode] = useState<'html' | 'url'>('html');
  const [margin, setMargin] = useState(10);

  const sampleHtml = `<!DOCTYPE html>
<html>
<head>
  <style>
    body { font-family: Arial, sans-serif; padding: 20px; }
    h1 { color: #22c55e; }
    p { line-height: 1.6; }
    .highlight { background: #dcfce7; padding: 10px; border-radius: 5px; }
  </style>
</head>
<body>
  <h1>Hello, PDF!</h1>
  <p>This is a sample HTML document that will be converted to PDF.</p>
  <div class="highlight">
    <p>You can include styled content, lists, and more!</p>
  </div>
  <ul>
    <li>Item 1</li>
    <li>Item 2</li>
    <li>Item 3</li>
  </ul>
</body>
</html>`;

  const convertToPdf = async () => {
    if (inputMode === 'html' && !htmlContent.trim()) {
      alert('Please enter HTML content');
      return;
    }

    if (inputMode === 'url' && !url.trim()) {
      alert('Please enter a URL');
      return;
    }

    setIsConverting(true);
    setConversionProgress(10);

    try {
      let contentToRender = htmlContent;

      if (inputMode === 'url') {
        // For URL mode, we'll create an iframe approach
        // Note: Due to CORS, this has limitations
        setConversionProgress(20);

        try {
          // Try to fetch the URL content (will work for same-origin or CORS-enabled sites)
          const response = await fetch(url, { mode: 'cors' });
          contentToRender = await response.text();
        } catch (error) {
          alert('Cannot fetch URL due to CORS restrictions. Please paste the HTML content directly or use a same-origin URL.');
          setIsConverting(false);
          setConversionProgress(0);
          return;
        }
      }

      setConversionProgress(30);

      // Create a container for rendering
      const container = document.createElement('div');
      container.innerHTML = contentToRender;
      container.style.position = 'absolute';
      container.style.left = '-9999px';
      container.style.top = '0';
      container.style.width = orientation === 'portrait' ? '210mm' : '297mm';
      container.style.backgroundColor = 'white';
      container.style.padding = `${margin}mm`;
      container.style.boxSizing = 'border-box';
      document.body.appendChild(container);

      setConversionProgress(50);

      // Render to canvas
      const canvas = await html2canvas(container, {
        scale: 2,
        useCORS: true,
        logging: false,
        backgroundColor: '#ffffff',
        windowWidth: orientation === 'portrait' ? 794 : 1123, // A4 at 96 DPI
        windowHeight: orientation === 'portrait' ? 1123 : 794,
      });

      setConversionProgress(70);

      // Get page dimensions
      const pageSizes: Record<PageSize, [number, number]> = {
        A4: [210, 297],
        Letter: [216, 279],
        Legal: [216, 356],
        A3: [297, 420],
      };

      const [width, height] = orientation === 'portrait'
        ? pageSizes[pageSize]
        : [pageSizes[pageSize][1], pageSizes[pageSize][0]];

      // Create PDF
      const pdf = new jsPDF({
        orientation: orientation,
        unit: 'mm',
        format: pageSize.toLowerCase() as 'a4' | 'letter' | 'legal' | 'a3',
      });

      const imgData = canvas.toDataURL('image/jpeg', 0.95);
      const imgWidth = width - margin * 2;
      const imgHeight = (canvas.height * imgWidth) / canvas.width;

      // Handle multi-page content
      const pageHeight = height - margin * 2;
      let heightLeft = imgHeight;
      let position = margin;
      let page = 0;

      while (heightLeft > 0) {
        if (page > 0) {
          pdf.addPage();
        }

        pdf.addImage(
          imgData,
          'JPEG',
          margin,
          position - page * pageHeight,
          imgWidth,
          imgHeight
        );

        heightLeft -= pageHeight;
        page++;
      }

      setConversionProgress(90);

      // Clean up
      document.body.removeChild(container);

      // Download PDF
      const fileName = inputMode === 'url'
        ? new URL(url).hostname.replace(/\./g, '_') + '.pdf'
        : 'html-to-pdf.pdf';
      pdf.save(fileName);

      setConversionProgress(100);
      alert('Successfully converted to PDF!');
    } catch (error) {
      console.error('Error converting to PDF:', error);
      alert('Error converting to PDF. Please check your HTML content and try again.');
    } finally {
      setIsConverting(false);
      setConversionProgress(0);
    }
  };

  return (
    <div className="min-h-screen bg-transparent p-4 sm:p-6 lg:p-8">
      <div className="max-w-4xl mx-auto">
        <div className="bg-gradient-to-br from-gray-900 to-black rounded-2xl shadow-2xl border border-green-500/20 p-6 sm:p-8">
          <div className="text-center mb-6 pb-4 border-b border-green-500/20">
            <h1 className="text-3xl font-bold mb-2 flex items-center justify-center gap-3">
              <span className="text-4xl">🌐</span>
              <span className="bg-gradient-to-r from-green-400 to-emerald-400 bg-clip-text text-transparent">
                HTML to PDF
              </span>
            </h1>
            <p className="text-gray-400 text-sm">
              Convert HTML content or web pages to PDF
            </p>
          </div>

          {/* Input Mode Toggle */}
          <div className="mb-6 flex gap-2">
            <button
              onClick={() => setInputMode('html')}
              className={`flex-1 py-2 px-4 rounded-lg font-medium transition-colors ${
                inputMode === 'html'
                  ? 'bg-green-500 text-black'
                  : 'bg-gray-800 text-gray-400 hover:bg-gray-700'
              }`}
            >
              📝 HTML Code
            </button>
            <button
              onClick={() => setInputMode('url')}
              className={`flex-1 py-2 px-4 rounded-lg font-medium transition-colors ${
                inputMode === 'url'
                  ? 'bg-green-500 text-black'
                  : 'bg-gray-800 text-gray-400 hover:bg-gray-700'
              }`}
            >
              🔗 URL
            </button>
          </div>

          {/* HTML Input */}
          {inputMode === 'html' && (
            <div className="mb-6">
              <div className="flex justify-between items-center mb-2">
                <label className="text-sm font-medium text-green-400">
                  HTML Content
                </label>
                <button
                  onClick={() => setHtmlContent(sampleHtml)}
                  className="text-xs text-green-400 hover:text-green-300 underline"
                >
                  Load Sample
                </button>
              </div>
              <textarea
                value={htmlContent}
                onChange={(e) => setHtmlContent(e.target.value)}
                placeholder="Paste your HTML code here..."
                className="w-full h-64 px-4 py-3 bg-gray-800/50 border border-green-500/30 rounded-xl text-white font-mono text-sm focus:outline-none focus:border-green-500 resize-none"
              />
            </div>
          )}

          {/* URL Input */}
          {inputMode === 'url' && (
            <div className="mb-6">
              <label className="block mb-2 text-sm font-medium text-green-400">
                Website URL
              </label>
              <input
                type="url"
                value={url}
                onChange={(e) => setUrl(e.target.value)}
                placeholder="https://example.com"
                className="w-full px-4 py-3 bg-gray-800/50 border border-green-500/30 rounded-xl text-white focus:outline-none focus:border-green-500"
              />
              <p className="mt-2 text-xs text-yellow-400">
                Note: Due to browser security (CORS), only URLs that allow cross-origin requests will work.
              </p>
            </div>
          )}

          {/* PDF Settings */}
          <div className="mb-6 p-6 bg-gradient-to-br from-gray-800/50 to-black/50 rounded-xl border border-green-500/30">
            <h3 className="text-lg font-semibold text-green-400 mb-4">PDF Settings</h3>

            <div className="grid grid-cols-1 md:grid-cols-3 gap-6">
              {/* Page Size */}
              <div>
                <label className="block mb-2 text-sm font-medium text-green-400">
                  Page Size
                </label>
                <select
                  value={pageSize}
                  onChange={(e) => setPageSize(e.target.value as PageSize)}
                  className="w-full px-3 py-2 bg-gray-800/50 border border-green-500/30 rounded-lg text-white"
                >
                  <option value="A4">A4</option>
                  <option value="Letter">Letter</option>
                  <option value="Legal">Legal</option>
                  <option value="A3">A3</option>
                </select>
              </div>

              {/* Orientation */}
              <div>
                <label className="block mb-2 text-sm font-medium text-green-400">
                  Orientation
                </label>
                <select
                  value={orientation}
                  onChange={(e) => setOrientation(e.target.value as Orientation)}
                  className="w-full px-3 py-2 bg-gray-800/50 border border-green-500/30 rounded-lg text-white"
                >
                  <option value="portrait">Portrait</option>
                  <option value="landscape">Landscape</option>
                </select>
              </div>

              {/* Margin */}
              <div>
                <label className="block mb-2 text-sm font-medium text-green-400">
                  Margin: {margin}mm
                </label>
                <input
                  type="range"
                  min="0"
                  max="30"
                  value={margin}
                  onChange={(e) => setMargin(parseInt(e.target.value))}
                  className="w-full accent-green-500"
                />
              </div>
            </div>
          </div>

          {/* Preview */}
          {inputMode === 'html' && htmlContent && (
            <div className="mb-6">
              <h3 className="text-lg font-semibold text-green-400 mb-3">Preview</h3>
              <div
                className="p-4 bg-white rounded-xl max-h-64 overflow-y-auto"
                dangerouslySetInnerHTML={{ __html: htmlContent }}
              />
            </div>
          )}

          {/* Progress Bar */}
          {isConverting && (
            <div className="mb-6">
              <div className="flex justify-between text-sm text-gray-400 mb-2">
                <span>Converting...</span>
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
            disabled={isConverting || (inputMode === 'html' && !htmlContent) || (inputMode === 'url' && !url)}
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
              <li>Choose input mode: HTML code or URL</li>
              <li>Enter your HTML content or paste a URL</li>
              <li>Configure page size, orientation, and margins</li>
              <li>Click "Convert to PDF" to download</li>
            </ol>
          </div>
        </div>
      </div>
    </div>
  );
};

export default HtmlToPdf;
