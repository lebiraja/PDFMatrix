import React, { useState } from 'react';
import PptxGenJS from 'pptxgenjs';
import { getDocument, GlobalWorkerOptions } from 'pdfjs-dist';

// Set worker path
GlobalWorkerOptions.workerSrc = '/pdf.worker.min.mjs';

interface SlidePreview {
  pageNumber: number;
  imageUrl: string;
}

const PdfToPowerPoint: React.FC = () => {
  const [file, setFile] = useState<File | null>(null);
  const [slides, setSlides] = useState<SlidePreview[]>([]);
  const [isConverting, setIsConverting] = useState(false);
  const [isExtracting, setIsExtracting] = useState(false);
  const [conversionProgress, setConversionProgress] = useState(0);
  const [slideLayout, setSlideLayout] = useState<'LAYOUT_WIDE' | 'LAYOUT_16x9' | 'LAYOUT_4x3'>('LAYOUT_WIDE');

  const handleFileSelect = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const selectedFile = e.target.files?.[0];
    if (!selectedFile) return;

    if (selectedFile.type !== 'application/pdf') {
      alert('Please select a PDF file');
      return;
    }

    setFile(selectedFile);
    setSlides([]);
    setIsExtracting(true);

    try {
      const arrayBuffer = await selectedFile.arrayBuffer();
      const pdf = await getDocument({ data: arrayBuffer }).promise;

      const slideImages: SlidePreview[] = [];

      for (let i = 1; i <= pdf.numPages; i++) {
        const page = await pdf.getPage(i);
        const viewport = page.getViewport({ scale: 1.5 });

        // Create canvas for rendering
        const canvas = document.createElement('canvas');
        canvas.width = viewport.width;
        canvas.height = viewport.height;

        const context = canvas.getContext('2d');
        if (!context) continue;

        await page.render({
          canvasContext: context,
          viewport: viewport,
          canvas: canvas,
        } as never).promise;

        const imageUrl = canvas.toDataURL('image/jpeg', 0.9);
        slideImages.push({
          pageNumber: i,
          imageUrl: imageUrl,
        });
      }

      setSlides(slideImages);
    } catch (error) {
      console.error('Error extracting pages:', error);
      alert('Error reading PDF. Please try again.');
    } finally {
      setIsExtracting(false);
    }
  };

  const convertToPowerPoint = async () => {
    if (!file || slides.length === 0) {
      alert('Please select a PDF file first');
      return;
    }

    setIsConverting(true);
    setConversionProgress(10);

    try {
      // Create presentation
      const pptx = new PptxGenJS();

      // Set layout
      pptx.layout = slideLayout;

      // Set presentation properties
      pptx.author = 'PDFMatrix';
      pptx.title = file.name.replace('.pdf', '');
      pptx.subject = 'Converted from PDF';

      setConversionProgress(20);

      // Add each page as a slide
      for (let i = 0; i < slides.length; i++) {
        const slideData = slides[i];
        const slide = pptx.addSlide();

        // Add the page image as background
        slide.addImage({
          data: slideData.imageUrl,
          x: 0,
          y: 0,
          w: '100%',
          h: '100%',
          sizing: { type: 'contain', w: '100%', h: '100%' },
        });

        // Add slide number
        slide.addText(`${i + 1}`, {
          x: 9.5,
          y: 5.2,
          w: 0.5,
          h: 0.3,
          fontSize: 10,
          color: '666666',
          align: 'right',
        });

        setConversionProgress(20 + Math.floor(((i + 1) / slides.length) * 60));
      }

      setConversionProgress(85);

      // Generate PowerPoint file
      const pptxData = await pptx.write({ outputType: 'blob' });

      setConversionProgress(95);

      // Download
      const url = URL.createObjectURL(pptxData as Blob);
      const link = document.createElement('a');
      link.href = url;
      link.download = file.name.replace('.pdf', '.pptx');
      link.click();
      setTimeout(() => URL.revokeObjectURL(url), 100);

      setConversionProgress(100);
      alert('Successfully converted to PowerPoint!');
    } catch (error) {
      console.error('Error converting to PowerPoint:', error);
      alert('Error converting file. Please try again.');
    } finally {
      setIsConverting(false);
      setConversionProgress(0);
    }
  };

  const clearFile = () => {
    // Clean up blob URLs
    slides.forEach(slide => {
      if (slide.imageUrl.startsWith('blob:')) {
        URL.revokeObjectURL(slide.imageUrl);
      }
    });
    setFile(null);
    setSlides([]);
    setConversionProgress(0);
  };

  return (
    <div className="min-h-screen bg-transparent p-4 sm:p-6 lg:p-8">
      <div className="max-w-4xl mx-auto">
        <div className="bg-gradient-to-br from-gray-900 to-black rounded-2xl shadow-2xl border border-green-500/20 p-6 sm:p-8">
          <div className="text-center mb-6 pb-4 border-b border-green-500/20">
            <h1 className="text-3xl font-bold mb-2 flex items-center justify-center gap-3">
              <span className="text-4xl">📽️</span>
              <span className="bg-gradient-to-r from-green-400 to-emerald-400 bg-clip-text text-transparent">
                PDF to PowerPoint
              </span>
            </h1>
            <p className="text-gray-400 text-sm">
              Convert PDF pages to PowerPoint slides (.pptx)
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
                      {slides.length > 0 && <> • {slides.length} slide(s)</>}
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
              Rendering PDF pages...
            </div>
          )}

          {/* Slide Layout Options */}
          {slides.length > 0 && (
            <div className="mb-6 p-4 bg-gradient-to-br from-gray-800/50 to-black/50 rounded-xl border border-green-500/30">
              <h3 className="text-lg font-semibold text-green-400 mb-4">Slide Layout</h3>

              <div className="flex gap-4 flex-wrap">
                <label className="flex items-center gap-2 cursor-pointer">
                  <input
                    type="radio"
                    name="layout"
                    checked={slideLayout === 'LAYOUT_WIDE'}
                    onChange={() => setSlideLayout('LAYOUT_WIDE')}
                    className="accent-green-500"
                  />
                  <span className="text-gray-300">Widescreen (13.33" x 7.5")</span>
                </label>
                <label className="flex items-center gap-2 cursor-pointer">
                  <input
                    type="radio"
                    name="layout"
                    checked={slideLayout === 'LAYOUT_16x9'}
                    onChange={() => setSlideLayout('LAYOUT_16x9')}
                    className="accent-green-500"
                  />
                  <span className="text-gray-300">16:9</span>
                </label>
                <label className="flex items-center gap-2 cursor-pointer">
                  <input
                    type="radio"
                    name="layout"
                    checked={slideLayout === 'LAYOUT_4x3'}
                    onChange={() => setSlideLayout('LAYOUT_4x3')}
                    className="accent-green-500"
                  />
                  <span className="text-gray-300">4:3 (Standard)</span>
                </label>
              </div>
            </div>
          )}

          {/* Slide Preview */}
          {slides.length > 0 && (
            <div className="mb-6">
              <h3 className="text-lg font-semibold text-green-400 mb-3">
                Slide Preview ({slides.length} slides)
              </h3>
              <div className="grid grid-cols-2 md:grid-cols-3 lg:grid-cols-4 gap-4">
                {slides.map((slide) => (
                  <div
                    key={slide.pageNumber}
                    className="bg-gray-800/50 rounded-lg overflow-hidden border border-green-500/30"
                  >
                    <img
                      src={slide.imageUrl}
                      alt={`Slide ${slide.pageNumber}`}
                      className="w-full h-24 object-contain bg-white"
                    />
                    <div className="p-2 text-center">
                      <span className="text-xs text-gray-400">Slide {slide.pageNumber}</span>
                    </div>
                  </div>
                ))}
              </div>
            </div>
          )}

          {/* Progress Bar */}
          {isConverting && (
            <div className="mb-6">
              <div className="flex justify-between text-sm text-gray-400 mb-2">
                <span>Creating PowerPoint...</span>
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
            onClick={convertToPowerPoint}
            disabled={!file || slides.length === 0 || isConverting || isExtracting}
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
                Converting to PowerPoint...
              </span>
            ) : (
              '📽️ Convert to PowerPoint (.pptx)'
            )}
          </button>

          {/* Info Section */}
          <div className="mt-6 p-4 bg-gradient-to-br from-green-500/10 to-emerald-500/10 rounded-xl border border-green-500/30">
            <h3 className="text-sm font-semibold text-green-400 mb-2">📖 How to use:</h3>
            <ol className="text-sm text-gray-300 space-y-1 list-decimal list-inside">
              <li>Select a PDF file to convert</li>
              <li>Wait for pages to be rendered</li>
              <li>Choose your preferred slide layout</li>
              <li>Click "Convert to PowerPoint" to download</li>
            </ol>
            <div className="mt-3 p-3 bg-blue-500/10 rounded-lg border border-blue-500/30">
              <p className="text-sm text-blue-400">
                <strong>How it works:</strong> Each PDF page is converted to a high-quality image and added as a slide. This preserves the exact visual appearance of your PDF.
              </p>
            </div>
          </div>
        </div>
      </div>
    </div>
  );
};

export default PdfToPowerPoint;
